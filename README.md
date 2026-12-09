# lnk

[![Go Reference](https://pkg.go.dev/badge/github.com/nziu/lnk/v2.svg)](https://pkg.go.dev/github.com/nziu/lnk/v2)

Create and read Windows shortcut (`.lnk`) files in Go. Windows only, Go 1.21+.

Talks to the shell's `IShellLink` COM interface through raw syscalls: no
cgo, no WScript, no third-party dependencies — it works even where Windows
Script Host is disabled, and stores all strings as UTF-16 directly.

Read and Write are safe for concurrent use.

```bash
go get github.com/nziu/lnk/v2
```

## Quick Start

```go
package main

import (
	"fmt"
	"log"

	lnk "github.com/nziu/lnk/v2"
)

func main() {
	shortcut := lnk.Shortcut{
		TargetPath:       `C:\Windows\System32\notepad.exe`,
		Description:      "Notepad Shortcut",
		Hotkey:           lnk.Hotkey{Key: lnk.KeyT, Modifiers: lnk.ModAlt | lnk.ModControl},
		WorkingDirectory: `C:\Windows\System32`,
	}

	if err := lnk.Write("notepad.lnk", shortcut); err != nil {
		log.Fatalf("Failed to create shortcut: %v", err)
	}

	shortcut, err := lnk.Read("notepad.lnk")
	if err != nil {
		log.Fatalf("Failed to read shortcut: %v", err)
	}
	fmt.Println(shortcut.Hotkey) // Alt+Ctrl+T
}
```

`Write` replaces the whole shortcut; it is not a partial update. Typed
fields use their zero value for "absent": a `Shortcut` with only
`TargetPath` set is a plain, icon-less, normal-window shortcut with no
hotkey — the shell then shows the target's own icon.

`Read` and `Write` accept relative and forward-slash paths. `TargetPath`
preserves environment variables (such as `%SystemRoot%`) verbatim on read,
and targets without a file system path (URLs, some UWP app shortcuts) read
back with an empty `TargetPath`.

## Errors

Sentinel and OS errors work with `errors.Is` (and `FACILITY_WIN32` COM errors
unwrap to `syscall.Errno` for `errors.As`):

- `ErrEmptyPath`, `ErrInvalidExtension`, `ErrEmptyTargetPath` — invalid arguments.
- `ErrInvalidHotkey` — a `Hotkey.Key` that does not fit the hotkey WORD, or a string `ParseHotkey` cannot parse.
- `ErrCOMApartment` — the calling goroutine's thread already initialized COM as multi-threaded; run the call from a goroutine that has not.
- `fs.ErrNotExist` — reading a missing file, or saving into a missing directory.
- `fs.ErrPermission` — permission denied when reading or saving a shortcut.

## Migrating from v1

| v1                          | v2                                                       |
| --------------------------- | -------------------------------------------------------- |
| `Hotkey: "Ctrl+Alt+T"`      | `Hotkey{Key: KeyT, Modifiers: ModControl \| ModAlt}` or `ParseHotkey("Ctrl+Alt+T")` |
| `IconLocation: "shell.dll"` | `Icon{Path: "shell.dll"}`                                 |
| `IconLocation: "a.dll,2"`   | `Icon{Path: "a.dll", Index: 2}`                           |
| `WindowStyle: "3"`          | `WindowStateMaximized`                                    |
| empty `IconLocation`        | zero `Icon` — **v1 forced its default icon, v2 leaves it unset**; use `DefaultIcon` for the old behavior |
| `DefaultIconLocation`       | `DefaultIcon`                                             |

Behavior beyond the field mapping:

- Hotkeys round-trip any virtual key losslessly; v1's string codec
  silently dropped keys outside A-Z, 0-9 and F1-F24.
- Files written by v1 read back with `Hotkey{Key: VirtualKey(0x05)}`
  on an empty hotkey where v1 showed `""` — that WORD is what WSH
  actually stored; v2 reports it faithfully.
- Writing is lossless: v1 converted strings through the system ANSI code
  page and replaced characters outside it with `?`; this version stores
  UTF-16 directly, so Unicode survives regardless of locale.
- `Read` returns an error for a file that is not a valid shortcut; v1
  silently returned an empty `Shortcut`.

Full API reference: <https://pkg.go.dev/github.com/nziu/lnk/v2>.

## License

MIT — see [LICENSE](LICENSE).
