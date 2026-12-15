//go:build windows

package lnk

// Direct COM bindings for IShellLinkW and IPersistFile. Everything here
// uses raw syscalls on ole32.dll/kernel32.dll, so the package has no
// third-party dependencies.
//
// The vtable structs mirror the ABI slot order of their interfaces. That
// order was cross-checked against generated windows-rs metadata and against
// a live ShellLink object; a misplaced field corrupts every call after it.
//
// All pointer-to-uintptr conversions are written directly in syscall.SyscallN
// (unsafe.Pointer rule 4 / //go:uintptrkeepalive) and syscall.LazyProc.Call
// (//go:uintptrescapes) argument lists so the compiler keeps the referenced
// objects alive across the call. Do not introduce Go wrapper functions that
// accept pre-converted uintptr pointers, as ordinary functions lack these
// compiler directives.

import (
	"fmt"
	"io/fs"
	"runtime"
	"strings"
	"syscall"
	"unsafe"
)

const (
	coinitApartmentThreaded = 0x2
	// Skips the obsolete OLE1/DDE setup, as recommended by the Win32 COM
	// docs; a no-op when the host thread already initialized COM.
	coinitDisableOLE1DDE = 0x4
	clsctxInprocServer   = 0x1
	stgmRead             = 0x0
	// SLGP_RAWPATH preserves environment variables (e.g. %SystemRoot%)
	// verbatim instead of expanding them on Read.
	slgpRawPath = 0x4
	// Initial buffer size for string getters (well past MAX_PATH for GetPath
	// and GetIconLocation). getString grows up to maxStrBufLen if Windows
	// fills the buffer (e.g. long Arguments); MS-SHLLINK StringData counts
	// are uint16 (max 65535 + NUL).
	strBufLen    = 4096
	maxStrBufLen = 65536

	sOK    = 0x0
	sFalse = 0x1
	// RPC_E_CHANGED_MODE: not STA; must not call CoUninitialize.
	rpcEChangedMode  = 0x80010106
	facilityWin32    = 0x80070000
	stgEFileNotFound = 0x80030002
	stgEPathNotFound = 0x80030003
	stgEAccessDenied = 0x80030005
)

var (
	ole32            = syscall.NewLazyDLL("ole32.dll")
	coInitializeEx   = ole32.NewProc("CoInitializeEx")
	coUninitialize   = ole32.NewProc("CoUninitialize")
	coCreateInstance = ole32.NewProc("CoCreateInstance")

	kernel32       = syscall.NewLazyDLL("kernel32.dll")
	formatMessageW = kernel32.NewProc("FormatMessageW")
)

var (
	// {00021401-0000-0000-C000-000000000046}
	clsidShellLink = syscall.GUID{Data1: 0x00021401, Data2: 0x0000, Data3: 0x0000, Data4: [8]byte{0xC0, 0, 0, 0, 0, 0, 0, 0x46}}
	// {000214F9-0000-0000-C000-000000000046}
	iidIShellLinkW = syscall.GUID{Data1: 0x000214F9, Data2: 0x0000, Data3: 0x0000, Data4: [8]byte{0xC0, 0, 0, 0, 0, 0, 0, 0x46}}
	// {0000010B-0000-0000-C000-000000000046}
	iidIPersistFile = syscall.GUID{Data1: 0x0000010B, Data2: 0x0000, Data3: 0x0000, Data4: [8]byte{0xC0, 0, 0, 0, 0, 0, 0, 0x46}}
)

// comApartment pins COM to one OS thread so close can CoUninitialize
// safely, and owns both interface references.
type comApartment struct {
	sl *shellLink
	pf *persistFile
	// Set on S_OK/S_FALSE so close does not CoUninit a failed init.
	coInitialized bool
	// Held with LockOSThread so repeated close is a no-op.
	threadLocked bool
}

// newCOMApartment pins the goroutine to an OS thread before initializing STA
// COM so CoUninitialize in close is guaranteed to run on the same thread.
func newCOMApartment() (*comApartment, error) {
	a := &comApartment{threadLocked: true}
	runtime.LockOSThread()
	if err := a.init(); err != nil {
		a.close()
		return nil, err
	}
	return a, nil
}

func (a *comApartment) init() error {
	hr, _, _ := coInitializeEx.Call(0, coinitApartmentThreaded|coinitDisableOLE1DDE)
	switch uint32(hr) {
	case sOK:
	case sFalse:
		// S_FALSE: already initialized; the init count still increments,
		// so close must pair it with CoUninitialize.
	case rpcEChangedMode:
		// The host thread already uses the MTA; we must not CoUninitialize.
		return ErrCOMApartment
	default:
		if err := hresultErr(hr); err != nil {
			return fmt.Errorf("lnk: failed to initialize COM: %w", err)
		}
		return fmt.Errorf("lnk: CoInitializeEx returned unexpected HRESULT 0x%08X", uint32(hr))
	}
	a.coInitialized = true

	var sl *shellLink
	hr, _, _ = coCreateInstance.Call(
		uintptr(unsafe.Pointer(&clsidShellLink)), 0, clsctxInprocServer,
		uintptr(unsafe.Pointer(&iidIShellLinkW)), uintptr(unsafe.Pointer(&sl)))
	if err := hresultErr(hr); err != nil {
		return fmt.Errorf("lnk: failed to create ShellLink object: %w", err)
	}
	// Attach before QueryInterface so close releases sl if it fails.
	a.sl = sl

	var pf *persistFile
	if err := sl.queryInterface(&iidIPersistFile, unsafe.Pointer(&pf)); err != nil {
		return fmt.Errorf("lnk: failed to get IPersistFile: %w", err)
	}
	a.pf = pf
	return nil
}

// close tears down in reverse dependency order: COM interfaces must be
// released before CoUninitialize, and CoUninitialize must run before
// unlocking the OS thread. Safe to call repeatedly.
func (a *comApartment) close() {
	if a.pf != nil {
		a.pf.release()
		a.pf = nil
	}
	if a.sl != nil {
		a.sl.release()
		a.sl = nil
	}
	if a.coInitialized {
		coUninitialize.Call()
		a.coInitialized = false
	}
	if a.threadLocked {
		runtime.UnlockOSThread()
		a.threadLocked = false
	}
}

type shellLinkVtbl struct {
	queryInterface, addRef, release          uintptr // 0-2
	getPath, getIDList, setIDList            uintptr // 3-5
	getDescription, setDescription           uintptr // 6-7
	getWorkingDirectory, setWorkingDirectory uintptr // 8-9
	getArguments, setArguments               uintptr // 10-11
	getHotkey, setHotkey                     uintptr // 12-13
	getShowCmd, setShowCmd                   uintptr // 14-15
	getIconLocation, setIconLocation         uintptr // 16-17
	setRelativePath, resolve, setPath        uintptr // 18-20
}

// shellLink wraps a raw IShellLinkW COM interface pointer: an object's
// first word is its vtable pointer, matching this one-field struct.
type shellLink struct{ vtbl *shellLinkVtbl }

func (sl *shellLink) queryInterface(iid *syscall.GUID, out unsafe.Pointer) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.queryInterface,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(iid)), uintptr(out))
	return hresultErr(hr)
}

func (sl *shellLink) release() {
	syscall.SyscallN(sl.vtbl.release, uintptr(unsafe.Pointer(sl)))
}

// getPath calls GetPath with SLGP_RAWPATH into buf. S_FALSE means the target
// has no file system path (IDList-only or URL targets); the result is "".
func (sl *shellLink) getPath(buf []uint16) (string, error) {
	// Zeroed WIN32_FIND_DATAW (592 bytes, 4-byte aligned); passing NULL for
	// pfd is undocumented. Do not use syscall.Win32finddata: its FileName
	// and AlternateFileName are each 1 uint16 short (588 bytes total).
	var fd [592 / 4]uint32
	clear(buf)
	hr, _, _ := syscall.SyscallN(sl.vtbl.getPath,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&buf[0])), uintptr(len(buf)),
		uintptr(unsafe.Pointer(&fd)), slgpRawPath)
	if err := hresultErr(hr); err != nil {
		return "", err
	}
	if uint32(hr) == sFalse {
		return "", nil
	}
	return syscall.UTF16ToString(buf), nil
}

// growBuf returns a larger buffer when buf was filled to capacity (meaning
// Windows may have truncated the string at len(buf)-1 UTF-16 code units).
func growBuf(buf []uint16) ([]uint16, bool) {
	if len(buf) < 2 || buf[len(buf)-2] == 0 || len(buf) >= maxStrBufLen {
		return nil, false
	}
	next := len(buf) * 2
	if next > maxStrBufLen {
		next = maxStrBufLen
	}
	return make([]uint16, next), true
}

// getString factors out the shared (LPWSTR, int) vtable call used by
// multiple IShellLinkW getters. buf is cleared before each call so stale
// data from a previous field cannot leak if a getter leaves buf untouched.
func (sl *shellLink) getString(fn uintptr, buf []uint16) (string, error) {
	for {
		clear(buf)
		hr, _, _ := syscall.SyscallN(fn,
			uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&buf[0])), uintptr(len(buf)))
		if err := hresultErr(hr); err != nil {
			return "", err
		}
		if next, ok := growBuf(buf); ok {
			buf = next
			continue
		}
		return syscall.UTF16ToString(buf), nil
	}
}

// setString factors out the shared (LPCWSTR) vtable call used by multiple
// IShellLinkW setters.
func (sl *shellLink) setString(fn uintptr, p *uint16) error {
	hr, _, _ := syscall.SyscallN(fn, uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(p)))
	return hresultErr(hr)
}

func (sl *shellLink) getHotkey() (uint16, error) {
	var w uint16
	hr, _, _ := syscall.SyscallN(sl.vtbl.getHotkey, uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&w)))
	if err := hresultErr(hr); err != nil {
		return 0, err
	}
	return w, nil
}

func (sl *shellLink) setHotkey(w uint16) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.setHotkey, uintptr(unsafe.Pointer(sl)), uintptr(w))
	return hresultErr(hr)
}

func (sl *shellLink) getShowCmd() (int32, error) {
	var cmd int32
	hr, _, _ := syscall.SyscallN(sl.vtbl.getShowCmd, uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&cmd)))
	if err := hresultErr(hr); err != nil {
		return 0, err
	}
	return cmd, nil
}

func (sl *shellLink) setShowCmd(cmd int32) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.setShowCmd, uintptr(unsafe.Pointer(sl)), uintptr(cmd))
	return hresultErr(hr)
}

func (sl *shellLink) getIconLocation(buf []uint16) (string, int32, error) {
	clear(buf)
	var index int32
	hr, _, _ := syscall.SyscallN(sl.vtbl.getIconLocation,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&buf[0])), uintptr(len(buf)),
		uintptr(unsafe.Pointer(&index)))
	if err := hresultErr(hr); err != nil {
		return "", 0, err
	}
	return syscall.UTF16ToString(buf), index, nil
}

func (sl *shellLink) setIconLocation(p *uint16, index int32) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.setIconLocation,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(p)), uintptr(index))
	return hresultErr(hr)
}

type persistFileVtbl struct {
	queryInterface, addRef, release, getClassID    uintptr // 0-3
	isDirty, load, save, saveCompleted, getCurFile uintptr // 4-8
}

// persistFile wraps a raw IPersistFile COM interface pointer: an object's
// first word is its vtable pointer, matching this one-field struct.
type persistFile struct{ vtbl *persistFileVtbl }

func (pf *persistFile) release() {
	syscall.SyscallN(pf.vtbl.release, uintptr(unsafe.Pointer(pf)))
}

// load uses STGM_READ so IPersistFile::Load fails on missing files instead
// of creating them.
func (pf *persistFile) load(p *uint16) error {
	hr, _, _ := syscall.SyscallN(pf.vtbl.load,
		uintptr(unsafe.Pointer(pf)), uintptr(unsafe.Pointer(p)), stgmRead)
	return hresultErr(hr)
}

func (pf *persistFile) save(p *uint16) error {
	// Either fRemember value would do — nothing queries the remembered
	// file — but TRUE keeps v1's Save semantics.
	hr, _, _ := syscall.SyscallN(pf.vtbl.save, uintptr(unsafe.Pointer(pf)), uintptr(unsafe.Pointer(p)), 1)
	return hresultErr(hr)
}

type comError struct{ hr uint32 }

// hresultErr maps a failed HRESULT to an error. Any non-negative HRESULT
// (S_OK, S_FALSE, ...) is success; callers interpret S_FALSE case by case.
func hresultErr(hr uintptr) error {
	if int32(hr) >= 0 {
		return nil
	}
	return &comError{hr: uint32(hr)}
}

func (e *comError) Error() string {
	return fmt.Sprintf("COM call failed: %s (0x%08X)", comMessage(e.hr), e.hr)
}

// Unwrap exposes the underlying Win32 syscall.Errno for FACILITY_WIN32
// HRESULTs (0x8007xxxx), letting errors.Is match fs.ErrNotExist,
// fs.ErrPermission, fs.ErrExist, etc. via the standard library. A zero low
// word (0x80070000) is excluded so it does not unwrap to syscall.Errno(0).
func (e *comError) Unwrap() error {
	if e.hr&0xFFFF0000 == facilityWin32 && e.hr&0xFFFF != 0 {
		return syscall.Errno(e.hr & 0xFFFF)
	}
	return nil
}

// Is maps FACILITY_STORAGE HRESULTs that have no Win32 Errno counterpart:
// STG_E_FILENOTFOUND / STG_E_PATHNOTFOUND satisfy fs.ErrNotExist and
// STG_E_ACCESSDENIED satisfies fs.ErrPermission.
func (e *comError) Is(target error) bool {
	switch e.hr {
	case stgEFileNotFound, stgEPathNotFound:
		return target == fs.ErrNotExist
	case stgEAccessDenied:
		return target == fs.ErrPermission
	}
	return false
}

func comMessage(hr uint32) string {
	const (
		// IGNORE_INSERTS prevents FormatMessageW from failing or crashing on
		// templates containing %1..%n when Arguments is NULL.
		flags     = syscall.FORMAT_MESSAGE_FROM_SYSTEM | syscall.FORMAT_MESSAGE_IGNORE_INSERTS
		msgBufLen = 512
	)
	buf := make([]uint16, msgBufLen)
	n, _, _ := formatMessageW.Call(flags, 0,
		uintptr(hr), 0, uintptr(unsafe.Pointer(&buf[0])), msgBufLen, 0)
	length := uint32(n)
	if length == 0 || length > msgBufLen {
		return "unknown error"
	}
	return strings.TrimSpace(syscall.UTF16ToString(buf[:length]))
}
