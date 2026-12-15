//go:build windows

// Package lnk creates and reads Windows shortcut (.lnk) files through the
// shell's IShellLink COM interface, with no WScript and no third-party
// bindings.
//
// [Read] and [Write] are safe for concurrent use. [Write] replaces the whole
// shortcut rather than performing a partial update. Typed fields use their
// zero value for "absent": no hotkey, no icon (the shell then shows the
// target's own icon), and a normal window state. Targets without a file
// system path (URLs, some UWP app shortcuts) read back with an empty
// TargetPath.
package lnk

import (
	"errors"
	"fmt"
	"path/filepath"
	"strings"
	"syscall"
)

// Sentinel errors returned by [Read], [Write], and [ParseHotkey]. All work
// with [errors.Is].
var (
	// ErrEmptyPath reports an empty or whitespace-only shortcut path.
	ErrEmptyPath = errors.New("lnk: path cannot be empty")
	// ErrInvalidExtension reports a shortcut path whose extension is not .lnk.
	ErrInvalidExtension = errors.New("lnk: path must have .lnk extension")
	// ErrEmptyTargetPath reports a Shortcut with an empty or whitespace-only TargetPath.
	ErrEmptyTargetPath = errors.New("lnk: TargetPath cannot be empty")
	// ErrInvalidHotkey reports a Hotkey.Key above 0xFF or a hotkey string
	// that ParseHotkey cannot parse.
	ErrInvalidHotkey = errors.New("lnk: invalid Hotkey")
	// ErrCOMApartment reports that the calling goroutine's OS thread already
	// initialized COM as multi-threaded (MTA); Read and Write require a
	// single-threaded apartment (STA). Run the call on a fresh goroutine.
	ErrCOMApartment = errors.New("lnk: COM already initialized with a different concurrency model")
)

// Shortcut holds the properties of a .lnk file.
// TargetPath is required by [Write]; all other fields are optional.
type Shortcut struct {
	// TargetPath is the target executable or file path. Required by Write.
	// Read preserves environment variables (such as %SystemRoot%) verbatim,
	// and returns "" for targets without a file system path.
	TargetPath       string
	Arguments        string
	Description      string
	WorkingDirectory string

	Hotkey Hotkey

	// Use DefaultIcon for v1's forced default; zero leaves the icon unset.
	Icon Icon

	WindowState WindowState
}

// Icon selects a shortcut icon: a file plus an index into it. Non-negative
// Index values are 0-based icon indices; negative values denote Windows
// resource IDs. The zero Icon leaves the icon unset and the shell shows the
// target's own icon; [Read] and [Write] treat an Icon with an empty Path as
// unset regardless of Index.
type Icon struct {
	Path  string
	Index int
}

// DefaultIcon is the icon v1 of this package used to force on every
// shortcut. Assign it to Shortcut.Icon explicitly if you want it.
var DefaultIcon = Icon{Path: `%SystemRoot%\System32\SHELL32.dll`, Index: 0}

// WindowState is the initial window state of the launched target. [Write]
// treats the zero value as [WindowStateNormal] and passes any other value
// through to the shell, which normalizes unsupported values to
// [WindowStateNormal]. [Read] reports the stored value as is.
type WindowState int32

const (
	WindowStateNormal    WindowState = syscall.SW_SHOWNORMAL
	WindowStateMaximized WindowState = syscall.SW_SHOWMAXIMIZED
	// The .lnk format (MS-SHLLINK) uses SW_SHOWMINNOACTIVE (7) for minimized
	// shortcuts; Windows normalizes SW_SHOWMINIMIZED (2) back to normal.
	WindowStateMinimized WindowState = syscall.SW_SHOWMINNOACTIVE
)

// Read returns the shortcut at path. Relative and forward-slash paths are
// accepted, and Read is safe for concurrent use.
//
// Invalid paths return [ErrEmptyPath] or [ErrInvalidExtension]; COM apartment
// conflicts return [ErrCOMApartment]; missing files and permission failures
// satisfy [io/fs.ErrNotExist] and [io/fs.ErrPermission], and FACILITY_WIN32
// COM errors unwrap to [syscall.Errno].
func Read(path string) (Shortcut, error) {
	if err := validatePath(path); err != nil {
		return Shortcut{}, err
	}
	pathUTF16, err := persistPathUTF16(path)
	if err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to load %q: %w", path, err)
	}

	a, err := newCOMApartment()
	if err != nil {
		return Shortcut{}, err
	}
	defer a.close()

	if err := a.pf.load(pathUTF16); err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to load %q: %w", path, err)
	}

	var sc Shortcut
	sl := a.sl
	buf := make([]uint16, strBufLen)
	if sc.TargetPath, err = sl.getPath(buf); err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get TargetPath: %w", err)
	}
	if sc.Arguments, err = sl.getString(sl.vtbl.getArguments, buf); err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get Arguments: %w", err)
	}
	if sc.Description, err = sl.getString(sl.vtbl.getDescription, buf); err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get Description: %w", err)
	}
	if sc.WorkingDirectory, err = sl.getString(sl.vtbl.getWorkingDirectory, buf); err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get WorkingDirectory: %w", err)
	}
	w, err := sl.getHotkey()
	if err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get Hotkey: %w", err)
	}
	sc.Hotkey = hotkeyFromWord(w)

	iconPath, iconIndex, err := sl.getIconLocation(buf)
	if err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get Icon: %w", err)
	}
	if iconPath != "" {
		sc.Icon = Icon{Path: iconPath, Index: int(iconIndex)}
	}

	showCmd, err := sl.getShowCmd()
	if err != nil {
		return Shortcut{}, fmt.Errorf("lnk: failed to get WindowState: %w", err)
	}
	sc.WindowState = WindowState(showCmd)
	return sc, nil
}

// Write creates or replaces the .lnk at path. Relative and forward-slash
// paths are accepted, and Write is safe for concurrent use. Every field is
// written: empty optional fields clear previous values, a zero or pathless
// [Icon] leaves the icon unset, the zero [WindowState] writes a normal
// window, and a zero or keyless [Hotkey] writes no hotkey.
//
// Write returns [ErrEmptyPath] or [ErrInvalidExtension] for invalid paths,
// [ErrEmptyTargetPath] when TargetPath is blank, [ErrInvalidHotkey] when
// Hotkey.Key does not fit the hotkey WORD, and [ErrCOMApartment] on MTA
// threads. Missing parent directories and permission failures satisfy
// [io/fs.ErrNotExist] and [io/fs.ErrPermission], and FACILITY_WIN32 COM
// errors unwrap to [syscall.Errno].
func Write(path string, sc Shortcut) error {
	if err := validatePath(path); err != nil {
		return err
	}
	if strings.TrimSpace(sc.TargetPath) == "" {
		return ErrEmptyTargetPath
	}
	hkWord, err := sc.Hotkey.word()
	if err != nil {
		return err
	}
	icon := sc.Icon
	if icon.Path == "" {
		icon = Icon{}
	}
	showCmd := sc.WindowState
	if showCmd == 0 {
		showCmd = WindowStateNormal
	}
	pathUTF16, err := persistPathUTF16(path)
	if err != nil {
		return fmt.Errorf("lnk: failed to save %q: %w", path, err)
	}
	var convErr error
	toUTF16 := func(field, s string) *uint16 {
		if convErr != nil {
			return nil
		}
		p, err := syscall.UTF16PtrFromString(s)
		if err != nil {
			convErr = fmt.Errorf("lnk: failed to set %s: value contains NUL: %w", field, err)
		}
		return p
	}
	targetUTF16 := toUTF16("TargetPath", sc.TargetPath)
	argsUTF16 := toUTF16("Arguments", sc.Arguments)
	descUTF16 := toUTF16("Description", sc.Description)
	workDirUTF16 := toUTF16("WorkingDirectory", sc.WorkingDirectory)
	iconPathUTF16 := toUTF16("Icon", icon.Path)
	if convErr != nil {
		return convErr
	}

	a, err := newCOMApartment()
	if err != nil {
		return err
	}
	defer a.close()

	sl := a.sl
	if err := sl.setString(sl.vtbl.setPath, targetUTF16); err != nil {
		return fmt.Errorf("lnk: failed to set TargetPath: %w", err)
	}
	if err := sl.setString(sl.vtbl.setArguments, argsUTF16); err != nil {
		return fmt.Errorf("lnk: failed to set Arguments: %w", err)
	}
	if err := sl.setString(sl.vtbl.setDescription, descUTF16); err != nil {
		return fmt.Errorf("lnk: failed to set Description: %w", err)
	}
	if err := sl.setString(sl.vtbl.setWorkingDirectory, workDirUTF16); err != nil {
		return fmt.Errorf("lnk: failed to set WorkingDirectory: %w", err)
	}
	if err := sl.setHotkey(hkWord); err != nil {
		return fmt.Errorf("lnk: failed to set Hotkey: %w", err)
	}
	if err := sl.setIconLocation(iconPathUTF16, int32(icon.Index)); err != nil {
		return fmt.Errorf("lnk: failed to set Icon: %w", err)
	}
	if err := sl.setShowCmd(int32(showCmd)); err != nil {
		return fmt.Errorf("lnk: failed to set WindowState: %w", err)
	}

	if err := a.pf.save(pathUTF16); err != nil {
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

// persistPathUTF16 prepares path before COM is touched so bad paths fail
// without initializing COM. IPersistFile expects absolute backslash paths,
// but \\?\ verbatim paths must bypass filepath.Abs to avoid mangling.
// Check NUL up front so both normal and \\?\ paths report the same error
// before filepath.Abs fails with bare EINVAL.
func persistPathUTF16(path string) (*uint16, error) {
	if strings.IndexByte(path, 0) >= 0 {
		return nil, fmt.Errorf("path contains NUL: %w", syscall.EINVAL)
	}
	if !strings.HasPrefix(path, `\\?\`) {
		var err error
		if path, err = filepath.Abs(path); err != nil {
			return nil, err
		}
	}
	return syscall.UTF16PtrFromString(path)
}
