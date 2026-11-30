//go:build windows

package lnk

// Direct COM bindings for IShellLinkW and IPersistFile. Everything here
// uses raw syscalls on ole32.dll/kernel32.dll, so the package has no
// third-party dependencies.
//
// The vtable structs mirror the ABI slot order of their interfaces. That
// order was cross-checked against generated windows-rs metadata and against
// a live ShellLink object; a misplaced field corrupts every call after it.

import (
	"fmt"
	"io/fs"
	"runtime"
	"strings"
	"syscall"
	"unsafe"
)

var (
	ole32            = syscall.NewLazyDLL("ole32.dll")
	coInitializeEx   = ole32.NewProc("CoInitializeEx")
	coUninitialize   = ole32.NewProc("CoUninitialize")
	coCreateInstance = ole32.NewProc("CoCreateInstance")

	kernel32       = syscall.NewLazyDLL("kernel32.dll")
	formatMessageW = kernel32.NewProc("FormatMessageW")
)

// guid matches the Windows GUID layout.
type guid struct {
	data1        uint32
	data2, data3 uint16
	data4        [8]byte
}

var (
	// {00021401-0000-0000-C000-000000000046}
	clsidShellLink = guid{0x00021401, 0x0000, 0x0000, [8]byte{0xC0, 0, 0, 0, 0, 0, 0, 0x46}}
	// {000214F9-0000-0000-C000-000000000046}
	iidIShellLinkW = guid{0x000214F9, 0x0000, 0x0000, [8]byte{0xC0, 0, 0, 0, 0, 0, 0, 0x46}}
	// {0000010B-0000-0000-C000-000000000046}
	iidIPersistFile = guid{0x0000010B, 0x0000, 0x0000, [8]byte{0xC0, 0, 0, 0, 0, 0, 0, 0x46}}
)

const (
	coinitApartmentThreaded = 0x2
	// Skips the obsolete OLE1/DDE setup, as recommended by the Win32 COM
	// docs; a no-op when the host thread already initialized COM.
	coinitDisableOle1Dde = 0x4
	clsctxInprocServer   = 0x1
	stgmRead             = 0x0
	// GetPath returns the raw stored string without conversion.
	slgpRawPath = 0x4
	sFalse      = 0x1
	// RPC_E_CHANGED_MODE: not STA; must not call CoUninitialize.
	rpcEChangedMode = 0x80010106
	// One buffer size for every string getter, generous beyond any
	// stored property.
	strBufLen = 4096
)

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

type persistFileVtbl struct {
	queryInterface, addRef, release, getClassID    uintptr // 0-3
	isDirty, load, save, saveCompleted, getCurFile uintptr // 4-8
}

// shellLink and persistFile wrap raw COM interface pointers: an object's
// first word is its vtable pointer, matching these one-field structs.
type shellLink struct{ vtbl *shellLinkVtbl }
type persistFile struct{ vtbl *persistFileVtbl }

// hresultErr maps a failed HRESULT to an error. Any non-negative HRESULT
// (S_OK, S_FALSE, ...) is success; callers interpret S_FALSE case by case.
func hresultErr(hr uintptr) error {
	if int32(hr) >= 0 {
		return nil
	}
	return &comError{hr: uint32(hr)}
}

// comError is a failed COM call, rendered with the system message.
type comError struct{ hr uint32 }

func (e *comError) Error() string {
	return fmt.Sprintf("lnk: COM call failed: %s (0x%08X)", comMessage(e.hr), e.hr)
}

// Is reports the error's identity for errors.Is: the four "not found"
// HRESULTs — ERROR_FILE_NOT_FOUND and ERROR_PATH_NOT_FOUND through
// FACILITY_WIN32, STG_E_FILENOTFOUND and STG_E_PATHNOTFOUND through
// FACILITY_STORAGE — satisfy fs.ErrNotExist.
func (e *comError) Is(target error) bool {
	switch e.hr {
	case 0x80070002, 0x80070003, 0x80030002, 0x80030003:
		return target == fs.ErrNotExist
	}
	return false
}

// comMessage looks up the system text for an HRESULT.
func comMessage(hr uint32) string {
	const (
		formatMessageFromSystem = 0x1000
		msgBufLen               = 512
	)
	buf := make([]uint16, msgBufLen)
	n, _, _ := formatMessageW.Call(formatMessageFromSystem, 0,
		uintptr(hr), 0, uintptr(unsafe.Pointer(&buf[0])), msgBufLen, 0)
	if n == 0 || n > msgBufLen {
		return "unknown error"
	}
	return strings.TrimSpace(syscall.UTF16ToString(buf[:n]))
}

// comApartment pins COM to one OS thread so Close can CoUninitialize
// safely, and owns both interface references.
type comApartment struct {
	sl *shellLink
	pf *persistFile
	// Set on S_OK/S_FALSE so Close does not CoUninit a failed init.
	coInitialized bool
	// Held with LockOSThread so repeated Close is a no-op.
	threadLocked bool
}

// newShellLink initializes COM on the current thread (STA) and creates an
// empty ShellLink object with its IPersistFile interface.
func newShellLink() (*comApartment, error) {
	a := &comApartment{threadLocked: true}
	runtime.LockOSThread()
	if err := a.init(); err != nil {
		a.Close()
		return nil, err
	}
	return a, nil
}

func (a *comApartment) init() error {
	hr, _, _ := coInitializeEx.Call(0, coinitApartmentThreaded|coinitDisableOle1Dde)
	switch uint32(hr) {
	case 0:
		// S_OK: we created the apartment.
	case sFalse:
		// S_FALSE: already initialized; the init count still increments,
		// so Close must pair it with CoUninitialize.
	case rpcEChangedMode:
		// The host thread already uses the MTA; we must not CoUninitialize.
		return ErrCOMApartment
	default:
		if int32(hr) < 0 {
			return fmt.Errorf("lnk: failed to initialize COM: %w", hresultErr(hr))
		}
		return fmt.Errorf("lnk: CoInitializeEx returned unexpected HRESULT 0x%08X", uint32(hr))
	}
	a.coInitialized = true

	var sl *shellLink
	hr, _, _ = coCreateInstance.Call(
		uintptr(unsafe.Pointer(&clsidShellLink)), 0, clsctxInprocServer,
		uintptr(unsafe.Pointer(&iidIShellLinkW)), uintptr(unsafe.Pointer(&sl)))
	if int32(hr) < 0 {
		return fmt.Errorf("lnk: failed to create ShellLink object: %w", hresultErr(hr))
	}

	var pf *persistFile
	if err := sl.queryInterface(&iidIPersistFile, unsafe.Pointer(&pf)); err != nil {
		sl.release() // the CoCreateInstance reference must not leak
		return fmt.Errorf("lnk: failed to get IPersistFile: %w", err)
	}
	a.sl, a.pf = sl, pf
	return nil
}

// Close releases both interfaces and the COM initialization. It is safe to
// call repeatedly.
func (a *comApartment) Close() {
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

// queryInterface fills out with the interface for iid via slot 0.
func (sl *shellLink) queryInterface(iid *guid, out unsafe.Pointer) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.queryInterface,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(iid)), uintptr(out))
	runtime.KeepAlive(sl)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}

// release drops one reference via slot 2.
func (sl *shellLink) release() {
	syscall.SyscallN(sl.vtbl.release, uintptr(unsafe.Pointer(sl)))
	runtime.KeepAlive(sl)
}

func (pf *persistFile) release() {
	syscall.SyscallN(pf.vtbl.release, uintptr(unsafe.Pointer(pf)))
	runtime.KeepAlive(pf)
}

// setString calls a (LPCWSTR) setter. The fn parameter picks the vtable
// slot: several setters share this signature.
func (sl *shellLink) setString(fn uintptr, s string) error {
	p, err := syscall.UTF16PtrFromString(s)
	if err != nil {
		return fmt.Errorf("lnk: value contains NUL: %w", err)
	}
	hr, _, _ := syscall.SyscallN(fn, uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(p)))
	runtime.KeepAlive(sl)
	runtime.KeepAlive(p)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}

// getString calls a (LPWSTR, int) getter. The fn parameter picks the
// vtable slot: several getters share this signature.
func (sl *shellLink) getString(fn uintptr) (string, error) {
	buf := make([]uint16, strBufLen)
	hr, _, _ := syscall.SyscallN(fn,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&buf[0])), strBufLen)
	runtime.KeepAlive(sl)
	runtime.KeepAlive(buf)
	if int32(hr) < 0 {
		return "", hresultErr(hr)
	}
	return syscall.UTF16ToString(buf), nil
}

// getPath calls GetPath with SLGP_RAWPATH. S_FALSE means the target has no
// file system path (IDList-only or URL targets); the result is "".
func (sl *shellLink) getPath() (string, error) {
	// Zeroed WIN32_FIND_DATAW; passing NULL for pfd is undocumented.
	var fd [592]byte
	buf := make([]uint16, strBufLen)
	hr, _, _ := syscall.SyscallN(sl.vtbl.getPath,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&buf[0])), strBufLen,
		uintptr(unsafe.Pointer(&fd[0])), slgpRawPath)
	runtime.KeepAlive(sl)
	runtime.KeepAlive(buf)
	if int32(hr) < 0 {
		return "", hresultErr(hr)
	}
	return syscall.UTF16ToString(buf), nil
}

func (sl *shellLink) setHotkey(w uint16) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.setHotkey, uintptr(unsafe.Pointer(sl)), uintptr(w))
	runtime.KeepAlive(sl)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}

func (sl *shellLink) getHotkey() (uint16, error) {
	var w uint16
	hr, _, _ := syscall.SyscallN(sl.vtbl.getHotkey, uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&w)))
	runtime.KeepAlive(sl)
	if int32(hr) < 0 {
		return 0, hresultErr(hr)
	}
	return w, nil
}

func (sl *shellLink) setShowCmd(cmd int32) error {
	hr, _, _ := syscall.SyscallN(sl.vtbl.setShowCmd, uintptr(unsafe.Pointer(sl)), uintptr(cmd))
	runtime.KeepAlive(sl)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}

func (sl *shellLink) getShowCmd() (int32, error) {
	var cmd int32
	hr, _, _ := syscall.SyscallN(sl.vtbl.getShowCmd, uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&cmd)))
	runtime.KeepAlive(sl)
	if int32(hr) < 0 {
		return 0, hresultErr(hr)
	}
	return cmd, nil
}

func (sl *shellLink) setIconLocation(path string, index int32) error {
	p, err := syscall.UTF16PtrFromString(path)
	if err != nil {
		return fmt.Errorf("lnk: value contains NUL: %w", err)
	}
	hr, _, _ := syscall.SyscallN(sl.vtbl.setIconLocation,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(p)), uintptr(index))
	runtime.KeepAlive(sl)
	runtime.KeepAlive(p)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}

func (sl *shellLink) getIconLocation() (string, int32, error) {
	buf := make([]uint16, strBufLen)
	var index int32
	hr, _, _ := syscall.SyscallN(sl.vtbl.getIconLocation,
		uintptr(unsafe.Pointer(sl)), uintptr(unsafe.Pointer(&buf[0])), strBufLen,
		uintptr(unsafe.Pointer(&index)))
	runtime.KeepAlive(sl)
	runtime.KeepAlive(buf)
	if int32(hr) < 0 {
		return "", 0, hresultErr(hr)
	}
	return syscall.UTF16ToString(buf), index, nil
}

// load opens path read-only via IPersistFile::Load. It never creates the
// file; a missing path maps to fs.ErrNotExist.
func (pf *persistFile) load(path string) error {
	p, err := syscall.UTF16PtrFromString(path)
	if err != nil {
		return fmt.Errorf("lnk: %w", err)
	}
	hr, _, _ := syscall.SyscallN(pf.vtbl.load,
		uintptr(unsafe.Pointer(pf)), uintptr(unsafe.Pointer(p)), stgmRead)
	runtime.KeepAlive(pf)
	runtime.KeepAlive(p)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}

// save writes the shortcut to path, replacing any existing file.
func (pf *persistFile) save(path string) error {
	p, err := syscall.UTF16PtrFromString(path)
	if err != nil {
		return fmt.Errorf("lnk: %w", err)
	}
	// Either fRemember value would do — nothing queries the remembered
	// file — but TRUE keeps v1's Save semantics.
	hr, _, _ := syscall.SyscallN(pf.vtbl.save, uintptr(unsafe.Pointer(pf)), uintptr(unsafe.Pointer(p)), 1)
	runtime.KeepAlive(pf)
	runtime.KeepAlive(p)
	if int32(hr) < 0 {
		return hresultErr(hr)
	}
	return nil
}
