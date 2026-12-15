//go:build windows

package lnk

import (
	"fmt"
	"strconv"
	"strings"
)

// Hotkey is a shortcut hotkey: a virtual key plus optional modifier flags.
// The zero Hotkey is no hotkey. [Write] treats a Hotkey whose Key is zero as
// no hotkey, regardless of Modifiers.
type Hotkey struct {
	Key       VirtualKey
	Modifiers HotkeyModifiers
}

// ParseHotkey parses the string form produced by [Hotkey.String], so the
// codec round-trips over its whole domain: modifier tokens are
// case-insensitive, unique, and may appear in any order before the key
// ("control" is accepted for [ModControl], and non-zero two-digit "Mod0xNN"
// escapes raw modifier bits), and the final key token names a Key* constant
// or a non-zero two-digit byte "VK_0xNN". The empty string is the zero
// [Hotkey]. Anything else fails with [ErrInvalidHotkey].
func ParseHotkey(s string) (Hotkey, error) {
	if s == "" {
		return Hotkey{}, nil
	}
	var (
		mods HotkeyModifiers
		key  VirtualKey
	)
	for _, part := range strings.Split(s, "+") {
		if key != 0 {
			return Hotkey{}, fmt.Errorf("%w: %q", ErrInvalidHotkey, s)
		}
		tok := strings.ToLower(strings.TrimSpace(part))
		var mod HotkeyModifiers
		switch tok {
		case "":
			return Hotkey{}, fmt.Errorf("%w: %q", ErrInvalidHotkey, s)
		case "alt":
			mod = ModAlt
		case "ctrl", "control":
			mod = ModControl
		case "shift":
			mod = ModShift
		case "ext":
			mod = ModExtended
		default:
			if m, ok := parseHexByte(tok, "mod0x"); ok {
				mod = HotkeyModifiers(m)
			} else {
				vk, ok := parseKey(tok)
				if !ok {
					return Hotkey{}, fmt.Errorf("%w: %q", ErrInvalidHotkey, s)
				}
				key = vk
				continue
			}
		}
		if mods&mod != 0 {
			return Hotkey{}, fmt.Errorf("%w: %q", ErrInvalidHotkey, s)
		}
		mods |= mod
	}
	if key == 0 {
		return Hotkey{}, fmt.Errorf("%w: %q", ErrInvalidHotkey, s)
	}
	return Hotkey{Key: key, Modifiers: mods}, nil
}

// String renders the canonical display form, with modifiers in a fixed
// Alt+Ctrl+Shift+Ext order followed by the key name — the same order the
// historical WScript output used. A Hotkey with Key == 0 renders as "".
// Key codes the Key* constants do not name render as VK_0xNN; modifier bits
// above [ModExtended] render as Mod0xNN.
func (h Hotkey) String() string {
	if h.Key == 0 {
		return ""
	}
	var b strings.Builder
	if h.Modifiers&ModAlt != 0 {
		b.WriteString("Alt+")
	}
	if h.Modifiers&ModControl != 0 {
		b.WriteString("Ctrl+")
	}
	if h.Modifiers&ModShift != 0 {
		b.WriteString("Shift+")
	}
	if h.Modifiers&ModExtended != 0 {
		b.WriteString("Ext+")
	}
	if rest := h.Modifiers & 0xF0; rest != 0 {
		fmt.Fprintf(&b, "Mod0x%02X+", rest)
	}
	b.WriteString(h.Key.String())
	return b.String()
}

// word packs h into IShellLink's hotkey WORD (high byte modifiers, low byte
// VK). Rejecting Key > 0xFF prevents high bits from corrupting the modifier
// byte; clearing modifiers when Key == 0 avoids storing a keyless WORD.
func (h Hotkey) word() (uint16, error) {
	if h.Key > 0xFF {
		return 0, fmt.Errorf("%w: Key %#04X does not fit the hotkey WORD", ErrInvalidHotkey, uint16(h.Key))
	}
	if h.Key == 0 {
		return 0, nil
	}
	return uint16(h.Modifiers)<<8 | uint16(h.Key), nil
}

// hotkeyFromWord drops dangling modifier bits when the low byte (VK) is 0
// to preserve the keyless == zero Hotkey invariant.
func hotkeyFromWord(w uint16) Hotkey {
	if w&0xFF == 0 {
		return Hotkey{}
	}
	return Hotkey{Key: VirtualKey(w & 0xFF), Modifiers: HotkeyModifiers(w >> 8)}
}

// HotkeyModifiers are the HOTKEYF_* flags Windows stores in the high byte
// of the hotkey WORD.
type HotkeyModifiers uint8

const (
	ModShift    HotkeyModifiers = 0x01 // HOTKEYF_SHIFT
	ModControl  HotkeyModifiers = 0x02 // HOTKEYF_CONTROL
	ModAlt      HotkeyModifiers = 0x04 // HOTKEYF_ALT
	ModExtended HotkeyModifiers = 0x08 // HOTKEYF_EXT
)

// VirtualKey is a Windows virtual-key code. Any non-zero byte value
// (0x01..0xFF) fits the .lnk hotkey WORD, so shortcuts written by other
// tools round-trip losslessly even for codes the Key* constants below do
// not name. Values above 0xFF are rejected by [Write] and [ParseHotkey]
// with [ErrInvalidHotkey].
type VirtualKey uint16

const (
	KeyPageUp   VirtualKey = 0x21 // VK_PRIOR
	KeyPageDown VirtualKey = 0x22 // VK_NEXT
	KeyEnd      VirtualKey = 0x23
	KeyHome     VirtualKey = 0x24
	KeyLeft     VirtualKey = 0x25
	KeyUp       VirtualKey = 0x26
	KeyRight    VirtualKey = 0x27
	KeyDown     VirtualKey = 0x28
	KeyInsert   VirtualKey = 0x2D
	KeyDelete   VirtualKey = 0x2E
	Key0        VirtualKey = 0x30
	Key1        VirtualKey = 0x31
	Key2        VirtualKey = 0x32
	Key3        VirtualKey = 0x33
	Key4        VirtualKey = 0x34
	Key5        VirtualKey = 0x35
	Key6        VirtualKey = 0x36
	Key7        VirtualKey = 0x37
	Key8        VirtualKey = 0x38
	Key9        VirtualKey = 0x39
	KeyA        VirtualKey = 0x41
	KeyB        VirtualKey = 0x42
	KeyC        VirtualKey = 0x43
	KeyD        VirtualKey = 0x44
	KeyE        VirtualKey = 0x45
	KeyF        VirtualKey = 0x46
	KeyG        VirtualKey = 0x47
	KeyH        VirtualKey = 0x48
	KeyI        VirtualKey = 0x49
	KeyJ        VirtualKey = 0x4A
	KeyK        VirtualKey = 0x4B
	KeyL        VirtualKey = 0x4C
	KeyM        VirtualKey = 0x4D
	KeyN        VirtualKey = 0x4E
	KeyO        VirtualKey = 0x4F
	KeyP        VirtualKey = 0x50
	KeyQ        VirtualKey = 0x51
	KeyR        VirtualKey = 0x52
	KeyS        VirtualKey = 0x53
	KeyT        VirtualKey = 0x54
	KeyU        VirtualKey = 0x55
	KeyV        VirtualKey = 0x56
	KeyW        VirtualKey = 0x57
	KeyX        VirtualKey = 0x58
	KeyY        VirtualKey = 0x59
	KeyZ        VirtualKey = 0x5A
	KeyF1       VirtualKey = 0x70
	KeyF2       VirtualKey = 0x71
	KeyF3       VirtualKey = 0x72
	KeyF4       VirtualKey = 0x73
	KeyF5       VirtualKey = 0x74
	KeyF6       VirtualKey = 0x75
	KeyF7       VirtualKey = 0x76
	KeyF8       VirtualKey = 0x77
	KeyF9       VirtualKey = 0x78
	KeyF10      VirtualKey = 0x79
	KeyF11      VirtualKey = 0x7A
	KeyF12      VirtualKey = 0x7B
	KeyF13      VirtualKey = 0x7C
	KeyF14      VirtualKey = 0x7D
	KeyF15      VirtualKey = 0x7E
	KeyF16      VirtualKey = 0x7F
	KeyF17      VirtualKey = 0x80
	KeyF18      VirtualKey = 0x81
	KeyF19      VirtualKey = 0x82
	KeyF20      VirtualKey = 0x83
	KeyF21      VirtualKey = 0x84
	KeyF22      VirtualKey = 0x85
	KeyF23      VirtualKey = 0x86
	KeyF24      VirtualKey = 0x87
)

// String names the key: "A".."Z", "0".."9", "F1".."F24", the names of the
// navigation Key* constants, or "VK_0xNN" for anything else.
func (k VirtualKey) String() string {
	switch {
	case k >= KeyA && k <= KeyZ, k >= Key0 && k <= Key9:
		return string(rune(k))
	case k >= KeyF1 && k <= KeyF24:
		return "F" + strconv.Itoa(int(k-KeyF1)+1)
	}
	for _, nk := range namedKeys {
		if k == nk.key {
			return nk.name
		}
	}
	return fmt.Sprintf("VK_0x%02X", uint16(k))
}

var namedKeys = [...]struct {
	key  VirtualKey
	name string
}{
	{KeyPageUp, "PageUp"},
	{KeyPageDown, "PageDown"},
	{KeyEnd, "End"},
	{KeyHome, "Home"},
	{KeyLeft, "Left"},
	{KeyUp, "Up"},
	{KeyRight, "Right"},
	{KeyDown, "Down"},
	{KeyInsert, "Insert"},
	{KeyDelete, "Delete"},
}

// parseHexByte parses a non-zero two-digit hex byte escape ("mod0xNN" or
// "vk_0xNN") so ParseHotkey stays the exact inverse of String (0x00 is
// rejected because String never emits it and 0 denotes absence).
func parseHexByte(tok, prefix string) (uint8, bool) {
	hex, ok := strings.CutPrefix(tok, prefix)
	if !ok || len(hex) != 2 {
		return 0, false
	}
	v, err := strconv.ParseUint(hex, 16, 8)
	if err != nil || v == 0 {
		return 0, false
	}
	return uint8(v), true
}

func parseKey(tok string) (VirtualKey, bool) {
	if v, ok := parseHexByte(tok, "vk_0x"); ok {
		return VirtualKey(v), true
	}
	if len(tok) == 1 {
		// tok is already lowercased; letter VK codes are the uppercase ones.
		switch c := tok[0]; {
		case c >= 'a' && c <= 'z':
			return VirtualKey(c - 'a' + 'A'), true
		case c >= '0' && c <= '9':
			return VirtualKey(c), true
		}
		return 0, false
	}
	if len(tok) > 1 && tok[0] == 'f' && tok[1] >= '1' && tok[1] <= '9' {
		if d, err := strconv.Atoi(tok[1:]); err == nil && d >= 1 && d <= 24 {
			return KeyF1 + VirtualKey(d-1), true
		}
	}
	for _, nk := range namedKeys {
		if strings.EqualFold(tok, nk.name) {
			return nk.key, true
		}
	}
	return 0, false
}
