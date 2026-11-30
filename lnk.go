//go:build windows

// Package lnk creates and reads Windows shortcut (.lnk) files through the
// shell's IShellLink COM interface, with no WScript and no third-party
// bindings.
//
// Write replaces the whole shortcut; it is not a partial update. Typed
// fields use their zero value for "absent": no hotkey, no icon (the shell
// then shows the target's own icon), and a normal window state. Targets
// without a file system path (URLs, some UWP app shortcuts) read back with
// an empty TargetPath.
//
// Example:
//
//	shortcut := lnk.Shortcut{
//	    TargetPath:       `C:\Windows\System32\notepad.exe`,
//	    Description:      "Notepad Shortcut",
//	    Hotkey:           lnk.Hotkey{Key: lnk.KeyT, Modifiers: lnk.ModAlt | lnk.ModControl},
//	    WorkingDirectory: `C:\Windows\System32`,
//	}
//	err := lnk.Write("notepad.lnk", shortcut)
//
//	shortcut, err := lnk.Read("notepad.lnk")
package lnk

import (
	"errors"
	"fmt"
	"path/filepath"
	"strings"
)

// DefaultIcon is the icon v1 of this package used to force on every
// shortcut. Assign it to Shortcut.Icon explicitly if you want it.
var DefaultIcon = Icon{Path: `%SystemRoot%\System32\SHELL32.dll`, Index: 0}

// Icon selects a shortcut icon: a file plus an index into it. The zero
// Icon leaves the icon unset and the shell shows the target's own icon.
type Icon struct {
	Path  string
	Index int
}

// WindowState is the initial window state of the launched target. Write
// treats the zero value as WindowStateNormal and passes any other value
// through to the shell, which normalizes it to one of Normal, Maximized
// or Minimized (probed: every other value stores back as Normal). Read
// reports the stored value as is.
type WindowState int32

const (
	WindowStateNormal    WindowState = 1 // SW_SHOWNORMAL
	WindowStateMaximized WindowState = 3 // SW_SHOWMAXIMIZED
	WindowStateMinimized WindowState = 7 // SW_SHOWMINNOACTIVE
)

var (
	ErrEmptyPath        = errors.New("lnk: path cannot be empty")
	ErrInvalidExtension = errors.New("lnk: path must have .lnk extension")
	ErrEmptyTargetPath  = errors.New("lnk: TargetPath cannot be empty")
	ErrInvalidHotkey    = errors.New("lnk: invalid Hotkey")
	ErrCOMApartment     = errors.New("lnk: COM already initialized with a different concurrency model")
)

// Shortcut holds the properties of a .lnk file.
// TargetPath is required by Write; all other fields are optional.
type Shortcut struct {
	TargetPath       string
	Arguments        string
	Description      string
	WorkingDirectory string

	// The zero Hotkey is no hotkey. Write normalizes a Hotkey without a
	// key to none; Hotkey.String renders the canonical display form.
	Hotkey Hotkey

	// The zero Icon leaves the icon unset (the shell shows the target's
	// own icon). Use DefaultIcon for v1's forced default.
	Icon Icon

	// The zero WindowState means a normal window; other values pass
	// through to Windows as is.
	WindowState WindowState
}

// Read returns the shortcut at path. A missing file satisfies fs.ErrNotExist.
func Read(path string) (Shortcut, error) {
	var sc Shortcut
	if err := validatePath(path); err != nil {
		return sc, err
	}

	a, err := newShellLink()
	if err != nil {
		return sc, err
	}
	defer a.Close()

	if err := a.pf.load(path); err != nil {
		return sc, fmt.Errorf("lnk: failed to load %q: %w", path, err)
	}

	if sc.TargetPath, err = a.sl.getPath(); err != nil {
		return sc, fmt.Errorf("lnk: failed to get TargetPath: %w", err)
	}
	if sc.Arguments, err = a.sl.getString(a.sl.vtbl.getArguments); err != nil {
		return sc, fmt.Errorf("lnk: failed to get Arguments: %w", err)
	}
	if sc.Description, err = a.sl.getString(a.sl.vtbl.getDescription); err != nil {
		return sc, fmt.Errorf("lnk: failed to get Description: %w", err)
	}
	w, err := a.sl.getHotkey()
	if err != nil {
		return sc, fmt.Errorf("lnk: failed to get Hotkey: %w", err)
	}
	sc.Hotkey = hotkeyFromWord(w)

	iconPath, iconIndex, err := a.sl.getIconLocation()
	if err != nil {
		return sc, fmt.Errorf("lnk: failed to get Icon: %w", err)
	}
	sc.Icon = Icon{Path: iconPath, Index: int(iconIndex)}

	showCmd, err := a.sl.getShowCmd()
	if err != nil {
		return sc, fmt.Errorf("lnk: failed to get WindowState: %w", err)
	}
	sc.WindowState = WindowState(showCmd)

	if sc.WorkingDirectory, err = a.sl.getString(a.sl.vtbl.getWorkingDirectory); err != nil {
		return sc, fmt.Errorf("lnk: failed to get WorkingDirectory: %w", err)
	}
	return sc, nil
}

// Write creates or replaces the .lnk at path. Every field is written:
// empty optional fields clear previous values, the zero Icon leaves the
// icon unset, the zero WindowState writes a normal window, and the zero
// Hotkey writes no hotkey. ErrEmptyTargetPath is returned when TargetPath
// is blank; ErrInvalidHotkey when Hotkey.Key does not fit the hotkey WORD.
func Write(path string, sc Shortcut) error {
	if err := validatePath(path); err != nil {
		return err
	}
	if strings.TrimSpace(sc.TargetPath) == "" {
		return ErrEmptyTargetPath
	}
	// The hotkey WORD stores the key in its low byte; higher codes would
	// silently corrupt the modifier byte.
	if sc.Hotkey.Key > 0xFF {
		return fmt.Errorf("%w: Key %#04X does not fit the hotkey WORD", ErrInvalidHotkey, uint16(sc.Hotkey.Key))
	}
	hotkey := sc.Hotkey
	if hotkey.Key == 0 {
		hotkey = Hotkey{}
	}
	showCmd := sc.WindowState
	if showCmd == 0 {
		showCmd = WindowStateNormal
	}

	a, err := newShellLink()
	if err != nil {
		return err
	}
	defer a.Close()

	sl := a.sl
	if err := sl.setString(sl.vtbl.setPath, sc.TargetPath); err != nil {
		return fmt.Errorf("lnk: failed to set TargetPath: %w", err)
	}
	if err := sl.setString(sl.vtbl.setArguments, sc.Arguments); err != nil {
		return fmt.Errorf("lnk: failed to set Arguments: %w", err)
	}
	if err := sl.setString(sl.vtbl.setDescription, sc.Description); err != nil {
		return fmt.Errorf("lnk: failed to set Description: %w", err)
	}
	if err := sl.setHotkey(hotkeyWord(hotkey)); err != nil {
		return fmt.Errorf("lnk: failed to set Hotkey: %w", err)
	}
	if err := sl.setIconLocation(sc.Icon.Path, int32(sc.Icon.Index)); err != nil {
		return fmt.Errorf("lnk: failed to set Icon: %w", err)
	}
	if err := sl.setShowCmd(int32(showCmd)); err != nil {
		return fmt.Errorf("lnk: failed to set WindowState: %w", err)
	}
	if err := sl.setString(sl.vtbl.setWorkingDirectory, sc.WorkingDirectory); err != nil {
		return fmt.Errorf("lnk: failed to set WorkingDirectory: %w", err)
	}

	if err := a.pf.save(path); err != nil {
		return fmt.Errorf("lnk: failed to save %q: %w", path, err)
	}
	return nil
}

func validatePath(path string) error {
	if strings.TrimSpace(path) == "" {
		return ErrEmptyPath
	}
	// Ext, not a suffix check, so dir.lnk/file and x.lnk.bak are rejected.
	if !strings.EqualFold(filepath.Ext(path), ".lnk") {
		return ErrInvalidExtension
	}
	return nil
}
