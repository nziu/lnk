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
	"strings"
	"sync"
	"syscall"
	"testing"
)

const notepadPath = `C:\Windows\System32\notepad.exe`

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

// Zero WindowState writes as WindowStateNormal, so a target-only shortcut
// reads back with it set.
func bareWant(target string) Shortcut {
	return Shortcut{TargetPath: target, WindowState: WindowStateNormal}
}

// Round-trip semantics of Write and Read.

func TestRoundTrip(t *testing.T) {
	want := Shortcut{
		TargetPath:       notepadPath,
		Arguments:        "test.txt",
		Description:      "Test Shortcut",
		Hotkey:           Hotkey{Key: KeyT, Modifiers: ModAlt | ModControl},
		WorkingDirectory: `C:\Windows\System32`,
		WindowState:      WindowStateNormal,
		Icon:             DefaultIcon,
	}
	if got := roundTrip(t, want); got != want {
		t.Errorf("Shortcut mismatch:\nWant: %+v\nGot:  %+v", want, got)
	}
}

func TestWriteDefaults(t *testing.T) {
	if got := roundTrip(t, Shortcut{TargetPath: notepadPath}); got != bareWant(notepadPath) {
		t.Errorf("got %+v, want %+v", got, bareWant(notepadPath))
	}
}

func TestWriteReplaces(t *testing.T) {
	path := filepath.Join(t.TempDir(), "replace.lnk")
	first := Shortcut{
		TargetPath:       notepadPath,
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
	if err := Write(path, Shortcut{TargetPath: notepadPath}); err != nil {
		t.Fatalf("Write(replace) failed: %v", err)
	}
	got, err := Read(path)
	if err != nil {
		t.Fatalf("Read() failed: %v", err)
	}
	if want := bareWant(notepadPath); got != want {
		t.Errorf("got %+v, want %+v", got, want)
	}
}

// Field semantics.

func TestHotkeyZeroNormalized(t *testing.T) {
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

func TestIconSemantics(t *testing.T) {
	neg := Icon{Path: `%SystemRoot%\System32\SHELL32.dll`, Index: -154}
	tests := []struct {
		name string
		in   Icon
		want Icon
	}{
		{"zero", Icon{}, Icon{}},
		{"pathless normalized", Icon{Index: 3}, Icon{}},
		{"default", DefaultIcon, DefaultIcon},
		// Negative indices denote Windows resource IDs and must round-trip.
		{"negative resource id", neg, neg},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got := roundTrip(t, Shortcut{TargetPath: notepadPath, Icon: tt.in})
			if got.Icon != tt.want {
				t.Errorf("got Icon %+v, want %+v", got.Icon, tt.want)
			}
		})
	}
}

func TestWindowStateSemantics(t *testing.T) {
	tests := []struct {
		name string
		in   WindowState
		want WindowState
	}{
		{"zero defaults to normal", 0, WindowStateNormal},
		{"normal", WindowStateNormal, WindowStateNormal},
		{"maximized", WindowStateMaximized, WindowStateMaximized},
		{"minimized", WindowStateMinimized, WindowStateMinimized},
		// SW_SHOWMINIMIZED (2) is not in the .lnk ShowCmd set (1/3/7); the
		// shell normalizes unsupported values back to WindowStateNormal.
		{"shell-normalized", 2, WindowStateNormal},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got := roundTrip(t, Shortcut{TargetPath: notepadPath, WindowState: tt.in})
			if got.WindowState != tt.want {
				t.Errorf("got WindowState %d, want %d", got.WindowState, tt.want)
			}
		})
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

func TestHotkeyCodecSymmetry(t *testing.T) {
	for w := 0; w <= 0xFFFF; w++ {
		h := hotkeyFromWord(uint16(w))
		if w&0xFF == 0 {
			if h != (Hotkey{}) {
				t.Fatalf("w=0x%04X: hotkeyFromWord() = %+v, want zero", w, h)
			}
			continue
		}
		rt, err := ParseHotkey(h.String())
		if err != nil {
			t.Fatalf("w=0x%04X: String() = %q: %v", w, h.String(), err)
		}
		if rt != h {
			t.Fatalf("w=0x%04X: ParseHotkey(String()) = %+v, want %+v", w, rt, h)
		}
		got, err := h.word()
		if err != nil {
			t.Fatalf("w=0x%04X: word() failed: %v", w, err)
		}
		if got != uint16(w) {
			t.Fatalf("w=0x%04X: word() = 0x%04X", w, got)
		}
	}
}

func TestParseHotkeyInvalid(t *testing.T) {
	for _, s := range []string{
		"Ctrl+Alt",         // no key
		"Ctrl++T",          // empty token
		"+Ctrl+T",          // leading separator
		"Ctrl+Alt+T+X",     // two keys
		"Ctrl+Alt+Bad",     // unknown key
		"Ctrl+Alt+F25",     // F-key out of range
		"Ctrl+Alt+F0",      // F-key zero
		"Ctrl+Alt+F01",     // F-key leading zero
		"Ctrl+Alt+Foo",     // multi-letter non-key
		"Alt+VK_0x00",      // VK zero is no key
		"Alt+VK_0x1",       // single-digit VK escape
		"Alt+VK_0x0041",    // overlong VK escape
		"Alt+VK_0x100",     // VK beyond the hotkey WORD's low byte
		"Ctrl+Mod0xZZ",     // malformed hex
		"Ctrl+Mod0x",       // truncated escape
		"Ctrl+Mod0x00+T",   // zero modifier escape
		"Ctrl+Mod0x1+T",    // single-digit modifier escape
		"Ctrl+Mod0x0010+T", // overlong modifier escape
		"T+Ctrl",           // modifier after key
		"Alt+T+Ctrl",       // key before modifier
		"Ctrl+Ctrl+T",      // duplicate modifier
		"Ctrl+Control+T",   // duplicate modifier via alias
		"Ctrl+Mod0x02+T",   // overlapping modifier bit
		"Ctrl+Alt+ ",       // whitespace-only token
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

func TestWriteReadOnlyPermission(t *testing.T) {
	path := filepath.Join(t.TempDir(), "readonly.lnk")
	if err := Write(path, Shortcut{TargetPath: notepadPath}); err != nil {
		t.Fatalf("Write(initial) failed: %v", err)
	}
	if err := os.Chmod(path, 0o444); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = os.Chmod(path, 0o644) })

	err := Write(path, Shortcut{TargetPath: notepadPath, Description: "overwrite"})
	if !errors.Is(err, fs.ErrPermission) {
		t.Errorf("Write(read-only) = %v, want fs.ErrPermission", err)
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

// NUL cannot appear in a Win32 UTF-16 C string; reject it instead of
// letting the OS silently truncate the path or property at the first NUL.
func TestNulByte(t *testing.T) {
	type errCase struct {
		name string
		err  error
	}
	dir := t.TempDir()
	validPath := filepath.Join(dir, "t.lnk")
	nulPath := filepath.Join(dir, "a\x00b.lnk")
	_, readErr := Read(nulPath)
	cases := []errCase{
		{"Write TargetPath", Write(validPath, Shortcut{TargetPath: "a\x00b"})},
		{"Write Arguments", Write(validPath, Shortcut{TargetPath: notepadPath, Arguments: "a\x00b"})},
		{"Write Description", Write(validPath, Shortcut{TargetPath: notepadPath, Description: "a\x00b"})},
		{"Write WorkingDirectory", Write(validPath, Shortcut{TargetPath: notepadPath, WorkingDirectory: "a\x00b"})},
		{"Write Icon.Path", Write(validPath, Shortcut{TargetPath: notepadPath, Icon: Icon{Path: "a\x00b"}})},
		{"Write path", Write(nulPath, Shortcut{TargetPath: notepadPath})},
		{"Read path", readErr},
	}
	if filepath.IsAbs(dir) && !strings.HasPrefix(dir, `\\`) {
		verbatimNul := `\\?\` + nulPath
		_, verbatimReadErr := Read(verbatimNul)
		cases = append(cases,
			errCase{"Write verbatim path", Write(verbatimNul, Shortcut{TargetPath: notepadPath})},
			errCase{"Read verbatim path", verbatimReadErr},
		)
	}
	for _, tc := range cases {
		if tc.err == nil || !errors.Is(tc.err, syscall.EINVAL) || !strings.Contains(tc.err.Error(), "NUL") {
			t.Errorf("%s = %v, want NUL / EINVAL error", tc.name, tc.err)
		}
	}
}

// TestTargetPathEnvVar pins SLGP_RAWPATH: environment variables in
// TargetPath round-trip verbatim instead of being expanded on Read.
func TestTargetPathEnvVar(t *testing.T) {
	const envTarget = `%SystemRoot%\System32\notepad.exe`
	if got := roundTrip(t, Shortcut{TargetPath: envTarget}); got != bareWant(envTarget) {
		t.Errorf("got %+v, want %+v", got, bareWant(envTarget))
	}
}

// TestNonFilesystemTarget exercises GetPath returning S_FALSE for targets
// without a file system path (e.g. URLs): Read must report an empty
// TargetPath while preserving the remaining shortcut properties.
func TestNonFilesystemTarget(t *testing.T) {
	got := roundTrip(t, Shortcut{
		TargetPath:  "https://example.com",
		Description: "Web Link",
	})
	want := Shortcut{
		TargetPath:  "",
		Description: "Web Link",
		WindowState: WindowStateNormal,
	}
	if got != want {
		t.Errorf("got %+v, want %+v", got, want)
	}
}

// TestLongArguments verifies that Read grows its UTF-16 buffer past
// strBufLen instead of silently truncating long Arguments (or splitting a
// surrogate pair at the buffer boundary).
func TestLongArguments(t *testing.T) {
	tests := []struct {
		name string
		args string
	}{
		{"boundary strBufLen-1", strings.Repeat("a", strBufLen-1)},
		{"past initial buffer", strings.Repeat("b", 5000)},
		{"multiple doublings", strings.Repeat("c", 10000)},
		{"surrogate pair at boundary", strings.Repeat("d", strBufLen-2) + "😀"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got := roundTrip(t, Shortcut{TargetPath: notepadPath, Arguments: tt.args})
			if got.Arguments != tt.args {
				t.Errorf("Arguments length = %d, want %d", len(got.Arguments), len(tt.args))
			}
		})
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
		WindowState: WindowStateNormal, // explicit so got == in (zero writes as WindowStateNormal)
	}
	if got := roundTrip(t, in); got != in {
		t.Errorf("got %+v, want %+v", got, in)
	}
}

func TestRelativeAndForwardSlashPaths(t *testing.T) {
	dir := t.TempDir()
	if err := os.Mkdir(filepath.Join(dir, "sub"), 0o755); err != nil {
		t.Fatal(err)
	}
	orig, err := os.Getwd()
	if err != nil {
		t.Fatal(err)
	}
	if err := os.Chdir(dir); err != nil {
		t.Fatal(err)
	}
	defer func() {
		if err := os.Chdir(orig); err != nil {
			t.Errorf("restore working directory: %v", err)
		}
	}()

	want := bareWant(notepadPath)
	paths := []string{
		"rel.lnk",
		"sub/fwd.lnk",
		filepath.ToSlash(filepath.Join(dir, "abs_fwd.lnk")),
	}
	if filepath.IsAbs(dir) && !strings.HasPrefix(dir, `\\`) {
		paths = append(paths, `\\?\`+filepath.Join(dir, "verbatim.lnk"))
	}
	for _, p := range paths {
		if err := Write(p, Shortcut{TargetPath: notepadPath}); err != nil {
			t.Fatalf("Write(%q) failed: %v", p, err)
		}
		got, err := Read(p)
		if err != nil {
			t.Fatalf("Read(%q) failed: %v", p, err)
		}
		if got != want {
			t.Errorf("path %q: got %+v, want %+v", p, got, want)
		}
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

// Standard local files only trigger the FACILITY_WIN32 form from
// IPersistFile::Load, so this table is the only path exercising the
// FACILITY_STORAGE branches in comError.Is.
func TestCOMErrorIs(t *testing.T) {
	tests := []struct {
		hr       uint32
		notExist bool
		perm     bool
		errno    syscall.Errno
	}{
		{0x80070002, true, false, syscall.ERROR_FILE_NOT_FOUND}, // HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)
		{0x80070003, true, false, syscall.ERROR_PATH_NOT_FOUND}, // HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)
		{0x80070005, false, true, syscall.ERROR_ACCESS_DENIED},  // E_ACCESSDENIED
		{0x80070000, false, false, 0},                           // zero low word must not unwrap to Errno(0)
		{0x80030002, true, false, 0},                            // STG_E_FILENOTFOUND
		{0x80030003, true, false, 0},                            // STG_E_PATHNOTFOUND
		{0x80030005, false, true, 0},                            // STG_E_ACCESSDENIED
		{0x80004005, false, false, 0},                           // E_FAIL
		{0x80010106, false, false, 0},                           // RPC_E_CHANGED_MODE (own sentinel)
	}
	for _, tt := range tests {
		err := &comError{hr: tt.hr}
		if got := errors.Is(err, fs.ErrNotExist); got != tt.notExist {
			t.Errorf("errors.Is(comError(0x%08X), fs.ErrNotExist) = %v, want %v",
				tt.hr, got, tt.notExist)
		}
		if got := errors.Is(err, fs.ErrPermission); got != tt.perm {
			t.Errorf("errors.Is(comError(0x%08X), fs.ErrPermission) = %v, want %v",
				tt.hr, got, tt.perm)
		}
		var gotErrno syscall.Errno
		if ok := errors.As(err, &gotErrno); ok != (tt.errno != 0) || gotErrno != tt.errno {
			t.Errorf("errors.As(comError(0x%08X), &errno) = (%v, %d), want (%v, %d)",
				tt.hr, ok, gotErrno, tt.errno != 0, tt.errno)
		}
	}

	// S_FALSE (1) is a non-zero COM success code and must not become an error.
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

func TestCOMMessageWithInserts(t *testing.T) {
	// HRESULT_FROM_WIN32(ERROR_BAD_EXE_FORMAT): message template contains %1.
	// Without FORMAT_MESSAGE_IGNORE_INSERTS, FormatMessageW fails (or crashes)
	// when Arguments is NULL.
	msg := comMessage(0x800700C1)
	if msg == "" || msg == "unknown error" {
		t.Errorf("comMessage(0x800700C1) = %q, want formatted system message", msg)
	}
	if errMsg := (&comError{hr: 0x80070002}).Error(); strings.HasPrefix(errMsg, "lnk: ") {
		t.Errorf("comError.Error() = %q, should not carry outer package prefix", errMsg)
	}
}

func TestMTAApartmentConflict(t *testing.T) {
	runtime.LockOSThread()
	defer runtime.UnlockOSThread()

	// COINIT_MULTITHREADED (0) conflicts with the STA apartment Read/Write require.
	hr, _, _ := coInitializeEx.Call(0, 0)
	if int32(hr) < 0 {
		t.Fatalf("CoInitializeEx(MTA) failed: 0x%08X", uint32(hr))
	}
	defer coUninitialize.Call()

	dir := t.TempDir()
	path := filepath.Join(dir, "conflict.lnk")
	err := Write(path, Shortcut{TargetPath: notepadPath})
	if !errors.Is(err, ErrCOMApartment) {
		t.Errorf("Write on MTA thread = %v, want ErrCOMApartment", err)
	}
	if _, err := Read(path); !errors.Is(err, ErrCOMApartment) {
		t.Errorf("Read on MTA thread = %v, want ErrCOMApartment", err)
	}

	// Verify on an MTA thread that invalid inputs fail before COM is ever initialized.
	nulPath := filepath.Join(dir, "a\x00b.lnk")
	_, readNulErr := Read(nulPath)
	for _, tc := range []struct {
		name string
		err  error
	}{
		{"Write(NUL path)", Write(nulPath, Shortcut{TargetPath: notepadPath})},
		{"Read(NUL path)", readNulErr},
		{"Write(NUL TargetPath)", Write(path, Shortcut{TargetPath: "a\x00b"})},
		{"Write(NUL Icon.Path)", Write(path, Shortcut{TargetPath: notepadPath, Icon: Icon{Path: "a\x00b"}})},
	} {
		if !errors.Is(tc.err, syscall.EINVAL) {
			t.Errorf("%s on MTA thread = %v, want syscall.EINVAL before COM init", tc.name, tc.err)
		}
	}
}

func TestSTAApartmentReuse(t *testing.T) {
	runtime.LockOSThread()
	defer runtime.UnlockOSThread()

	// Initialize STA without COINIT_DISABLE_OLE1DDE to exercise the S_FALSE
	// path in comApartment.init and confirm CoUninitialize stays balanced.
	hr, _, _ := coInitializeEx.Call(0, coinitApartmentThreaded)
	if int32(hr) < 0 {
		t.Fatalf("CoInitializeEx(STA) failed: 0x%08X", uint32(hr))
	}
	defer coUninitialize.Call()

	want := bareWant(notepadPath)
	if got := roundTrip(t, Shortcut{TargetPath: notepadPath}); got != want {
		t.Errorf("roundTrip on STA thread = %+v, want %+v", got, want)
	}

	// Host thread's STA apartment must still be initialized (S_FALSE, not S_OK).
	hr, _, _ = coInitializeEx.Call(0, coinitApartmentThreaded)
	if int32(hr) < 0 {
		t.Fatalf("post-call CoInitializeEx(STA) failed: 0x%08X", uint32(hr))
	}
	defer coUninitialize.Call()
	if uint32(hr) != sFalse {
		t.Errorf("post-call CoInitializeEx(STA) = 0x%08X, want S_FALSE (0x%08X)", uint32(hr), sFalse)
	}
}
