//go:build windows

package lnk_test

import (
	"fmt"
	"log"

	lnk "github.com/nziu/lnk/v2"
)

// The file-writing examples are compile-checked documentation; they are
// not executed, because they create real files. ExampleHotkey_String is
// executed and its output verified.

func Example() {
	shortcut := lnk.Shortcut{
		TargetPath:       `C:\Windows\System32\notepad.exe`,
		Description:      "Notepad Shortcut",
		Hotkey:           lnk.Hotkey{Key: lnk.KeyT, Modifiers: lnk.ModAlt | lnk.ModControl},
		WorkingDirectory: `C:\Windows\System32`,
	}
	if err := lnk.Write("notepad.lnk", shortcut); err != nil {
		log.Fatal(err)
	}

	got, err := lnk.Read("notepad.lnk")
	if err != nil {
		log.Fatal(err)
	}
	fmt.Println(got.Hotkey) // Alt+Ctrl+T
}

func ExampleWrite() {
	shortcut := lnk.Shortcut{
		TargetPath:       `C:\Windows\System32\notepad.exe`,
		Description:      "Notepad Shortcut",
		Hotkey:           lnk.Hotkey{Key: lnk.KeyT, Modifiers: lnk.ModAlt | lnk.ModControl},
		WorkingDirectory: `C:\Windows\System32`,
	}
	if err := lnk.Write("notepad.lnk", shortcut); err != nil {
		log.Fatal(err)
	}
}

func ExampleRead() {
	shortcut, err := lnk.Read("notepad.lnk")
	if err != nil {
		log.Fatal(err)
	}
	// The hotkey reads back in the canonical display form.
	fmt.Println(shortcut.Hotkey)
}

func ExampleParseHotkey() {
	hotkey, err := lnk.ParseHotkey("Ctrl+Alt+T")
	if err != nil {
		log.Fatal(err)
	}
	if err := lnk.Write("notepad.lnk", lnk.Shortcut{
		TargetPath: `C:\Windows\System32\notepad.exe`,
		Hotkey:     hotkey,
	}); err != nil {
		log.Fatal(err)
	}
}

func ExampleHotkey_String() {
	hotkey := lnk.Hotkey{Key: lnk.KeyT, Modifiers: lnk.ModAlt | lnk.ModControl}
	fmt.Println(hotkey)
	// Output: Alt+Ctrl+T
}
