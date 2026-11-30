//go:build windows

package lnk

import (
	"errors"
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"sync"
	"testing"
)

// roundTrip writes sc to a fresh temp .lnk and reads it back.
func roundTrip(t *testing.T, sc Shortcut) Shortcut {
	t.Helper()
	path := filepath.Join(t.TempDir(), "t.lnk")
	if err := Write(path, sc); err != nil {
		t.Fatalf("Write() failed: %v", err)
	}
	got, err := Read(path)
	if err != nil {
		t.Fatalf("Read() failed: %v", err)
	}
	return got
}

// bareWant is what a shortcut carrying only a target round-trips to.
func bareWant(target string) Shortcut {
	return Shortcut{TargetPath: target, WindowState: WindowStateNormal}
}

const notepadPath = `C:\Windows\System32\notepad.exe`

// Round-trip semantics of Write and Read.

func TestRoundTrip(t *testing.T) {
	want := Shortcut{
		TargetPath:       `C:\Windows\System32\notepad.exe`,
		Arguments:        "test.txt",
		Description:      "Test Shortcut",
		Hotkey:           Hotkey{Key: KeyT, Modifiers: ModAlt | ModControl}, // Canonical form.
		WorkingDirectory: `C:\Windows\System32`,
		WindowState:      WindowStateNormal,
		Icon:             DefaultIcon,
	}
	if got := roundTrip(t, want); got != want {
		t.Errorf("Shortcut mismatch:\nWant: %+v\nGot:  %+v", want, got)
	}
}

func TestWriteDefaults(t *testing.T) {
	target := `C:\Windows\System32\notepad.exe`
	if got := roundTrip(t, Shortcut{TargetPath: target}); got != bareWant(target) {
		t.Errorf("got %+v, want %+v", got, bareWant(target))
	}
}

func TestWriteReplaces(t *testing.T) {
	path := filepath.Join(t.TempDir(), "replace.lnk")
	target := `C:\Windows\System32\notepad.exe`
	first := Shortcut{
		TargetPath:       target,
		Arguments:        "a.txt",
		Description:      "old",
		Hotkey:           Hotkey{Key: KeyM, Modifiers: ModControl | ModAlt},
		WorkingDirectory: `C:\Windows\System32`,
		WindowState:      WindowStateNormal,
		Icon:             Icon{Path: "shell32.dll", Index: 3},
	}
	if err := Write(path, first); err != nil {
		t.Fatalf("Write(first) failed: %v", err)
	}
	// Read back before replacing: this pins the non-zero icon index
	// path through GetIconLocation.
	if got, err := Read(path); err != nil {
		t.Fatalf("Read(first) failed: %v", err)
	} else if got != first {
		t.Errorf("first round-trip:\ngot  %+v\nwant %+v", got, first)
	}
	// Write replaces the whole shortcut: every field of first is gone.
	if err := Write(path, Shortcut{TargetPath: target}); err != nil {
		t.Fatalf("Write(replace) failed: %v", err)
	}
	got, err := Read(path)
	if err != nil {
		t.Fatalf("Read() failed: %v", err)
	}
	if want := bareWant(target); got != want {
		t.Errorf("got %+v, want %+v", got, want)
	}
}

// Field semantics.

func TestHotkeyZeroNormalized(t *testing.T) {
	// A keyless hotkey with modifiers set is still no hotkey.
	got := roundTrip(t, Shortcut{TargetPath: notepadPath, Hotkey: Hotkey{Modifiers: ModAlt | ModControl}})
	if got.Hotkey != (Hotkey{}) {
		t.Errorf("got Hotkey %+v, want zero", got.Hotkey)
	}
}

// TestHotkeyLosslessVK is the regression test for the v1 string codec,
// which silently dropped hotkeys outside A-Z, 0-9 and F1-F24.
func TestHotkeyLosslessVK(t *testing.T) {
	tests := []struct {
		name    string
		hotkey  Hotkey
		display string
	}{
		{"insert", Hotkey{Key: KeyInsert, Modifiers: ModControl | ModAlt}, "Alt+Ctrl+Insert"},
		{"delete", Hotkey{Key: KeyDelete, Modifiers: ModShift}, "Shift+Delete"},
		{"raw key", Hotkey{Key: VirtualKey(0x99), Modifiers: 0xFF}, "Alt+Ctrl+Shift+Ext+Mod0xF0+VK_0x99"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got := roundTrip(t, Shortcut{TargetPath: notepadPath, Hotkey: tt.hotkey})
			if got.Hotkey != tt.hotkey {
				t.Errorf("got Hotkey %+v, want %+v", got.Hotkey, tt.hotkey)
			}
			if got.Hotkey.String() != tt.display {
				t.Errorf("String() = %q, want %q", got.Hotkey.String(), tt.display)
			}
		})
	}
}

func TestIconZeroSemantics(t *testing.T) {
	// The zero Icon leaves the icon unset; the shell shows the target's own.
	got := roundTrip(t, Shortcut{TargetPath: notepadPath})
	if got.Icon != (Icon{}) {
		t.Errorf("got Icon %+v, want zero (no icon)", got.Icon)
	}
	got = roundTrip(t, Shortcut{TargetPath: notepadPath, Icon: DefaultIcon})
	if got.Icon != DefaultIcon {
		t.Errorf("got Icon %+v, want %+v", got.Icon, DefaultIcon)
	}
}

func TestWindowStateSemantics(t *testing.T) {
	got := roundTrip(t, Shortcut{TargetPath: notepadPath})
	if got.WindowState != WindowStateNormal {
		t.Errorf("got WindowState %d, want %d (normal)", got.WindowState, WindowStateNormal)
	}
	// Other values pass through to the shell, which normalizes them to
	// 1/3/7 (the only ShowCmd values the .lnk format defines).
	got = roundTrip(t, Shortcut{TargetPath: notepadPath, WindowState: 2})
	if got.WindowState != WindowStateNormal {
		t.Errorf("got WindowState %d, want %d (shell-normalized)", got.WindowState, WindowStateNormal)
	}
}

// The hotkey string codec.

func TestHotkeyCodec(t *testing.T) {
	tests := []struct{ in, want string }{
		{"", ""},
		{"Alt+Ctrl+T", "Alt+Ctrl+T"},
		{"Ctrl+Alt+M", "Alt+Ctrl+M"},
		{"ctrl+alt+shift+a", "Alt+Ctrl+Shift+A"},
		{"Shift+Alt+F5", "Alt+Shift+F5"},
		{"Shift+Ctrl+B", "Ctrl+Shift+B"},
		{"Shift+Ctrl+Alt+F12", "Alt+Ctrl+Shift+F12"},
		{"Ctrl+Alt+9", "Alt+Ctrl+9"},
		{"F7", "F7"},
		{"control+alt+pageup", "Alt+Ctrl+PageUp"},
		{"alt+ctrl+ext+insert", "Alt+Ctrl+Ext+Insert"},
		{"Alt+Ctrl+Mod0xF0+VK_0x99", "Alt+Ctrl+Mod0xF0+VK_0x99"},
		{"ctrl+alt+shift+delete", "Alt+Ctrl+Shift+Delete"},
	}
	for _, tt := range tests {
		h, err := ParseHotkey(tt.in)
		if err != nil {
			t.Errorf("ParseHotkey(%q) failed: %v", tt.in, err)
			continue
		}
		if got := h.String(); got != tt.want {
			t.Errorf("ParseHotkey(%q).String() = %q, want %q", tt.in, got, tt.want)
		}
	}
}

// TestHotkeyCodecSymmetry pins the codec over its whole domain: every WORD
// with a key round-trips through String and ParseHotkey unchanged.
func TestHotkeyCodecSymmetry(t *testing.T) {
	for w := 0; w <= 0xFFFF; w++ {
		h := hotkeyFromWord(uint16(w))
		if h.Key == 0 {
			continue // keyless words are no hotkey
		}
		rt, err := ParseHotkey(h.String())
		if err != nil {
			t.Fatalf("w=0x%04X: String() = %q: %v", w, h.String(), err)
		}
		if rt != h {
			t.Fatalf("w=0x%04X: ParseHotkey(String()) = %+v, want %+v", w, rt, h)
		}
		if got := hotkeyWord(h); got != uint16(w) {
			t.Fatalf("w=0x%04X: hotkeyWord() = 0x%04X", w, got)
		}
	}
}

func TestParseHotkeyInvalid(t *testing.T) {
	for _, s := range []string{
		"Ctrl+Alt",     // no key
		"Ctrl++T",      // empty token
		"+Ctrl+T",      // leading separator
		"Ctrl+Alt+T+X", // two keys
		"Ctrl+Alt+Bad", // unknown key
		"Ctrl+Alt+F25", // F-key out of range
		"Ctrl+Alt+F0",  // F-key zero
		"Ctrl+Alt+Foo", // multi-letter non-key
		"Alt+VK_0x00",  // VK zero is no key
		"Alt+VK_0x100", // VK beyond the hotkey WORD's low byte
		"Ctrl+Mod0xZZ", // malformed hex
		"Ctrl+Mod0x",   // truncated escape
		"Ctrl+Alt+ ",   // whitespace-only token
	} {
		if _, err := ParseHotkey(s); !errors.Is(err, ErrInvalidHotkey) {
			t.Errorf("ParseHotkey(%q) = %v, want ErrInvalidHotkey", s, err)
		}
	}
}

// Argument validation.

func TestValidatePath(t *testing.T) {
	tests := []struct {
		name    string
		path    string
		wantErr error
	}{
		{"valid", "shortcut.lnk", nil},
		{"uppercase extension", "shortcut.LNK", nil},
		{"empty", "", ErrEmptyPath},
		{"whitespace only", "   ", ErrEmptyPath},
		{"no extension", "shortcut", ErrInvalidExtension},
		{"wrong extension", "shortcut.exe", ErrInvalidExtension},
		{"suffix in directory", "dir.lnk/file", ErrInvalidExtension},
		{"double extension", "x.lnk.bak", ErrInvalidExtension},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			if err := validatePath(tt.path); !errors.Is(err, tt.wantErr) {
				t.Errorf("validatePath(%q) error = %v, want %v", tt.path, err, tt.wantErr)
			}
		})
	}
}

func TestWriteEmptyTargetPath(t *testing.T) {
	path := filepath.Join(t.TempDir(), "test.lnk")
	for _, target := range []string{"", "   "} {
		if err := Write(path, Shortcut{TargetPath: target}); !errors.Is(err, ErrEmptyTargetPath) {
			t.Errorf("Write(TargetPath=%q) = %v, want ErrEmptyTargetPath", target, err)
		}
	}
}

func TestWriteInvalidHotkeyWord(t *testing.T) {
	err := Write(filepath.Join(t.TempDir(), "t.lnk"),
		Shortcut{TargetPath: notepadPath, Hotkey: Hotkey{Key: VirtualKey(0x100)}})
	if !errors.Is(err, ErrInvalidHotkey) {
		t.Errorf("Write(Key=0x100) = %v, want ErrInvalidHotkey", err)
	}
}

// Error surfaces and edge content.

func TestReadNonexistentFile(t *testing.T) {
	_, err := Read(filepath.Join(t.TempDir(), "missing.lnk"))
	if !errors.Is(err, fs.ErrNotExist) {
		t.Fatalf("Read() error = %v, want fs.ErrNotExist", err)
	}
}

func TestWriteMissingDirectory(t *testing.T) {
	path := filepath.Join(t.TempDir(), "no-such-dir", "x.lnk")
	err := Write(path, Shortcut{TargetPath: notepadPath})
	if !errors.Is(err, fs.ErrNotExist) {
		t.Errorf("Write(missing dir) = %v, want fs.ErrNotExist", err)
	}
}

func TestReadNotALnkFile(t *testing.T) {
	path := filepath.Join(t.TempDir(), "garbage.lnk")
	if err := os.WriteFile(path, []byte("this is not a shortcut"), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := Read(path); err == nil {
		t.Error("Read(garbage) = nil error, want error")
	}
}

// TestNulByte covers the value and path codecs: a NUL cannot appear
// inside a Windows path string, so it is rejected instead of being
// silently truncated at the first NUL.
func TestNulByte(t *testing.T) {
	err := Write(filepath.Join(t.TempDir(), "t.lnk"), Shortcut{TargetPath: "a\x00b"})
	if err == nil {
		t.Errorf(`Write(TargetPath %q) = nil error, want error`, "a\x00b")
	}
	if _, err := Read(filepath.Join(t.TempDir(), "a\x00b.lnk")); err == nil {
		t.Error("Read(path with NUL) = nil error, want error")
	}
}

// TestUnicodeLosslessWrite pins v2's lossless UTF-16 write: v1 went
// through the system ANSI code page and replaced characters outside it
// with '?'.
func TestUnicodeLosslessWrite(t *testing.T) {
	in := Shortcut{
		TargetPath:  notepadPath,
		Arguments:   `D:\资料 文档\笔记.txt`,
		Description: "快捷方式 – ünïcødé ✓",
		WindowState: WindowStateNormal, // the zero state stores as 1
	}
	if got := roundTrip(t, in); got != in {
		t.Errorf("got %+v, want %+v", got, in)
	}
}

// Concurrency and the COM layer.

func TestConcurrentAccess(t *testing.T) {
	dir := t.TempDir()
	const n = 8
	errs := make(chan error, n)
	var wg sync.WaitGroup
	for i := 0; i < n; i++ {
		wg.Add(1)
		go func(i int) {
			defer wg.Done()
			path := filepath.Join(dir, "c"+strconv.Itoa(i)+".lnk")
			if err := Write(path, Shortcut{
				TargetPath:  notepadPath,
				Description: "concurrent " + strconv.Itoa(i),
			}); err != nil {
				errs <- err
				return
			}
			got, err := Read(path)
			if err != nil {
				errs <- err
				return
			}
			// A Shell-singleton regression would cross descriptions here.
			if want := "concurrent " + strconv.Itoa(i); got.Description != want {
				errs <- fmt.Errorf("c%d: description %q crossed goroutines", i, got.Description)
			}
		}(i)
	}
	wg.Wait()
	close(errs)
	for err := range errs {
		t.Error(err)
	}
}

// TestComErrorIs pins the HRESULT identities comError exposes. The
// FACILITY_STORAGE pair never triggers on this machine's files —
// IPersistFile::Load returns the FACILITY_WIN32 form — so only this
// table reaches that branch.
func TestComErrorIs(t *testing.T) {
	tests := []struct {
		hr       uint32
		notExist bool
	}{
		{0x80070002, true},  // HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)
		{0x80070003, true},  // HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)
		{0x80030002, true},  // STG_E_FILENOTFOUND
		{0x80030003, true},  // STG_E_PATHNOTFOUND
		{0x80004005, false}, // E_FAIL
		{0x80070005, false}, // E_ACCESSDENIED
		{0x80010106, false}, // RPC_E_CHANGED_MODE (own sentinel)
	}
	for _, tt := range tests {
		err := &comError{hr: tt.hr}
		if got := errors.Is(err, fs.ErrNotExist); got != tt.notExist {
			t.Errorf("errors.Is(comError(0x%08X), fs.ErrNotExist) = %v, want %v",
				tt.hr, got, tt.notExist)
		}
	}

	// Success codes are not errors, not even S_FALSE.
	if err := hresultErr(0); err != nil {
		t.Errorf("hresultErr(S_OK) = %v, want nil", err)
	}
	if err := hresultErr(sFalse); err != nil {
		t.Errorf("hresultErr(S_FALSE) = %v, want nil", err)
	}
	if err := hresultErr(0x80004005); err == nil {
		t.Error("hresultErr(E_FAIL) = nil, want error")
	}
}

func TestMTAApartmentConflict(t *testing.T) {
	runtime.LockOSThread()
	defer runtime.UnlockOSThread()

	// Initialize this thread as MTA; Read/Write require STA.
	hr, _, _ := coInitializeEx.Call(0, 0)
	if int32(hr) < 0 {
		t.Fatalf("CoInitializeEx(MTA) failed: 0x%08X", uint32(hr))
	}
	defer coUninitialize.Call()

	path := filepath.Join(t.TempDir(), "conflict.lnk")
	err := Write(path, Shortcut{TargetPath: notepadPath})
	if !errors.Is(err, ErrCOMApartment) {
		t.Errorf("Write on MTA thread = %v, want ErrCOMApartment", err)
	}
	if _, err := Read(path); !errors.Is(err, ErrCOMApartment) {
		t.Errorf("Read on MTA thread = %v, want ErrCOMApartment", err)
	}
}
