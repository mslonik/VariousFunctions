#Requires AutoHotkey v2.0
; Core: settings, switching functions on and off, window layout, text logic.
; Nothing in this file shows a window or sends keys, so the tests can check all of it.

; Shared objects, filled in at startup by VariousFunctions.ahk
class App {
	static name := "VariousFunctions"
	static version := ""
	static settings := ""	; Settings
	static manager := ""	; FeatureManager
}

; ================================================================ SETTINGS
class Settings {
	static FLAGS := "Menu memory"	; INI section with the YES / NO choices, the same as in v1

	__New(path) {
		this.path := path
	}

	GetFlag(key) => IniRead(this.path, Settings.FLAGS, key, "NO") = "YES"
	SetFlag(key, on) => this.SetText(Settings.FLAGS, key, on ? "YES" : "NO")

	GetText(section, key, default := "") => IniRead(this.path, section, key, default)

	SetText(section, key, value) {
		SplitPath(this.path, , &dir)
		DirCreate(dir)
		IniWrite(value, this.path, section, key)
	}

	; Copies an older settings file, but only if there are no settings yet. Returns true if copied.
	ImportFrom(oldPath) {
		if FileExist(this.path) || !FileExist(oldPath)
			return false
		SplitPath(this.path, , &dir)
		DirCreate(dir)
		FileCopy(oldPath, this.path)
		return true
	}
}

; ================================================================ ONE FUNCTION OF THE PROGRAM
; Fields are described at the top of Functions.ahk.
class Feature {
	static REQUIRED := ["id", "group", "label", "iniKey"]
	static OPTIONAL := Map("help", "", "hotkeys", [], "hotstrings", [], "context", "", "onEnable", "", "onDisable", "", "configure", "")

	__New(spec) {
		for name in Feature.REQUIRED {
			if !spec.HasOwnProp(name)
				throw ValueError("Feature: field '" name "' is missing")
			this.%name% := spec.%name%
		}
		for name, default in Feature.OPTIONAL
			this.%name% := spec.HasOwnProp(name) ? spec.%name% : default
		for name in spec.OwnProps()
			if !this.HasOwnProp(name)
				throw ValueError("Feature " spec.id ": unknown field '" name "'")

		this.enabled := false
		this.callbacks := []
		for pair in this.hotkeys
			this.callbacks.Push(Feature.IgnoreArguments(pair[2]))
	}

	; Lets hotkey actions be plain functions without parameters.
	static IgnoreArguments(action) => (*) => action()

	Enable() {
		if this.enabled
			return
		try {
			this.BindKeys(true)
			if this.onEnable
				this.onEnable.Call()
		} catch as e {
			this.BindKeys(false)
			throw e
		}
		this.enabled := true
	}

	Disable() {
		if !this.enabled
			return
		this.enabled := false
		this.BindKeys(false)
		if this.onDisable
			this.onDisable.Call()
	}

	; "$" = keyboard hook. Without it Windows handles the hotkey: keys sent by the program itself would
	; trigger it, and an InputHook would see the key before the hotkey runs. "~" and "a & b" always use the hook.
	static WithHook(key) => key ~= "^[*^+!#<>]*~| & " ? key : "$" key

	; The context is always set before and cleared after, for "on" and for "off".
	BindKeys(on) {
		try {
			if this.context
				this.context.Call()
			for i, pair in this.hotkeys {
				if on
					Hotkey(Feature.WithHook(pair[1]), this.callbacks[i], "On")
				else
					try Hotkey(Feature.WithHook(pair[1]), "Off")	; it may not exist if enabling failed
			}
			for pair in this.hotstrings {
				if on
					Hotstring(pair[1], pair[2], "On")
				else
					try Hotstring(pair[1], , "Off")
			}
		} finally
			HotIf()
	}
}

; ================================================================ ALL FUNCTIONS TOGETHER
class FeatureManager {
	__New(settings) {
		this.settings := settings
		this.isStarting := false	; true while functions are enabled at startup, so they can stay quiet
		this.features := []
		this.byId := Map()
		this.iniKeys := Map()
	}

	Add(item) {
		if this.byId.Has(item.id)
			throw ValueError("Two features have the same id: " item.id)
		if this.iniKeys.Has(item.iniKey)
			throw ValueError("Two features have the same iniKey: " item.iniKey)
		this.features.Push(item)
		this.byId[item.id] := item
		this.iniKeys[item.iniKey] := true
	}

	Get(id) => this.byId[id]

	; Enables what was enabled last time. Returns the error messages, one per failed function.
	StartEnabled() {
		errors := []
		this.isStarting := true
		for item in this.features {
			if !this.settings.GetFlag(item.iniKey)
				continue
			try
				item.Enable()
			catch as e
				errors.Push(item.label ": " e.Message)
		}
		this.isStarting := false
		return errors
	}

	; Used by the checkboxes: switches the function and remembers the choice.
	SetEnabled(id, on) {
		item := this.Get(id)
		if on
			item.Enable()
		else
			item.Disable()
		this.settings.SetFlag(item.iniKey, on)
	}
}

; ================================================================ WINDOW LAYOUT
; Calculates the position of every group and row, so new functions need no coordinates.
ComputeLayout(groups, features) {
	static MARGIN := 8, TOP := 64, COLUMN_W := 240, ROW_H := 28, HEADER_H := 24, FOOTER_H := 8
	result := {groups: Map(), items: Map(), width: 0, height: 0}
	members := Map()
	for group in groups
		members[group.name] := []
	for item in features {
		if !members.Has(item.group)
			throw ValueError("Feature " item.id ": unknown group '" item.group "'")
		members[item.group].Push(item)
	}
	columnBottom := Map()
	for group in groups {
		if !members[group.name].Length
			continue
		x := MARGIN + (group.column - 1) * (COLUMN_W + MARGIN)
		y := columnBottom.Get(group.column, TOP)
		h := HEADER_H + members[group.name].Length * ROW_H + FOOTER_H
		result.groups[group.name] := {x: x, y: y, w: COLUMN_W, h: h}
		for i, item in members[group.name]
			result.items[item.id] := {x: x + 12, y: y + HEADER_H + (i - 1) * ROW_H, w: COLUMN_W - 24, h: ROW_H - 4}
		columnBottom[group.column] := y + h + MARGIN
		result.width := Max(result.width, x + COLUMN_W + MARGIN)
		result.height := Max(result.height, y + h + MARGIN)
	}
	return result
}

; ================================================================ DESCRIPTIONS FOR README
FunctionsAsMarkdown(groups, features) {
	result := ""
	for group in groups {
		section := ""
		for item in features
			if (item.group = group.name) {
				text := RegExReplace(item.help, "([\\*_<\[``|])", "\$1")	; signs with a meaning in Markdown
				text := RegExReplace(text, "(?<!`n)`n(?!`n)", "  `n")	; two spaces keep the end of line
				label := StrReplace(StrReplace(item.label, "&", "&amp;"), "<", "&lt;")
				; a row with a border; the description appears after a click on the label
				section .= '<tr><td width="1000"><details><summary><b>' label "</b></summary>`n`n" text "`n`n</details></td></tr>`n"
			}
		if (section != "")
			result .= "### " group.name "`n`n<table>`n" section "</table>`n`n"
	}
	return result
}

; ================================================================ CHANGE CASE
; Every press on the same text gives the next form: DOG HOUSE -> Dog House -> dog house -> DOG HOUSE ...
; A press that would change nothing is skipped. Other text starts from capitals again.
class CaseCycle {
	static FORMS := [StrUpper, CapitalizeWords, StrLower]

	last := {text: "", place: "", form: 0}

	; place: anything that identifies where the text is, for example the window
	Next(text, place := "") {
		form := (text == this.last.text && place = this.last.place) ? this.last.form : 0
		loop CaseCycle.FORMS.Length {
			form := Mod(form, CaseCycle.FORMS.Length) + 1
			changeForm := CaseCycle.FORMS[form]
			result := changeForm(text)
			if !(result == text)
				break
		}
		this.last := {text: result, place: place, form: form}
		return result
	}
}

; good MORNING -> Good Morning. Apostrophes and digits belong to a word: Don't, 3rd.
CapitalizeWords(text) {
	result := "", insideWord := false
	loop parse text {
		result .= insideWord ? StrLower(A_LoopField) : StrUpper(A_LoopField)
		insideWord := IsLetter(A_LoopField) || A_LoopField ~= "[\d'’]"
	}
	return result
}

IsLetter(char) => IsUpper(char, "Locale") || IsLower(char, "Locale")
HasLetters(text) => !(StrUpper(text) == StrLower(text))
; ================================================================ BRACKETS
WrapInBrackets(opening, text := "") {
	static closing := Map("(", ")", "[", "]", "{", "}", '"', '"', "'", "'")
	return opening text closing[opening]
}

; ================================================================ TRANSLATION
UriEncode(text) {
	if (text = "")
		return ""
	bytes := Buffer(StrPut(text, "UTF-8"))
	StrPut(text, bytes, "UTF-8")
	result := ""
	loop bytes.Size - 1 {	; without the terminating zero
		code := NumGet(bytes, A_Index - 1, "UChar")
		result .= RegExMatch(Chr(code), "^[A-Za-z0-9_.~-]$") ? Chr(code) : Format("%{:02X}", code)
	}
	return result
}

; Reads the answer of Google Translate. Returns {text, alternatives}.
ParseTranslation(json) {
	data := JsonParse(json)
	if !(data is Array && data.Length && data[1] is Array)
		throw ValueError("Unexpected answer from the translation service")
	text := ""
	for sentence in data[1]
		if (sentence is Array && sentence.Length)
			text .= sentence[1]
	alternatives := ""
	if (data.Length > 1 && data[2] is Array)
		for entry in data[2] {
			words := ""
			for word in entry[2]
				words .= (words = "" ? "" : ", ") word
			alternatives .= (alternatives = "" ? "" : "`n") entry[1] ": " words
		}
	return {text: text, alternatives: alternatives}
}

; Small JSON reader: object -> Map, array -> Array, null -> "".
JsonParse(json) {
	pos := 1
	value := ReadValue()
	SkipSpaces()
	if (pos <= StrLen(json))
		Fail()
	return value

	Fail() {
		throw ValueError("Invalid JSON at character " pos)
	}
	SkipSpaces() {
		while (pos <= StrLen(json) && InStr(" `t`r`n", Peek()))
			pos++
	}
	Peek() => SubStr(json, pos, 1)
	Expect(char) {
		SkipSpaces()
		if !(Peek() == char)
			Fail()
		pos++
	}
	; True (and moves on) if the next character is the given one.
	Accept(char) {
		SkipSpaces()
		if !(Peek() == char)
			return false
		pos++
		return true
	}
	ReadValue() {
		SkipSpaces()
		switch Peek() {
			case "[": return ReadArray()
			case "{": return ReadObject()
			case '"': return ReadString()
		}
		if !RegExMatch(json, "\G(?:(true)|(false)|(null)|-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)", &m, pos)
			Fail()
		pos += m.Len
		return m[1] ? true : m[2] ? false : m[3] ? "" : Number(m[0])
	}
	ReadArray() {
		result := []
		Expect("[")
		if Accept("]")
			return result
		loop
			result.Push(ReadValue())
		until !Accept(",")
		Expect("]")
		return result
	}
	ReadObject() {
		result := Map()
		Expect("{")
		if Accept("}")
			return result
		loop {
			SkipSpaces()
			key := ReadString()
			Expect(":")
			result[key] := ReadValue()
		} until !Accept(",")
		Expect("}")
		return result
	}
	ReadString() {
		static escapes := Map("n", "`n", "r", "`r", "t", "`t", "b", "`b", "f", "`f", '"', '"', "\", "\", "/", "/")
		if !RegExMatch(json, 's)\G"((?:[^"\\]|\\.)*+)"', &m, pos)
			Fail()
		pos += m.Len
		raw := m[1], result := "", at := 1
		while (found := InStr(raw, "\", , at)) {
			result .= SubStr(raw, at, found - at)
			code := SubStr(raw, found + 1, 1)
			if (code == "u") {
				result .= Chr("0x" SubStr(raw, found + 2, 4))
				at := found + 6
			} else {
				if !escapes.Has(code)
					Fail()
				result .= escapes[code]
				at := found + 2
			}
		}
		return result SubStr(raw, at)
	}
}

; ================================================================ WATCHERS (called many times per second)
; Tells when a switch, for example Capslock, was turned on or off.
class ToggleWatch {
	reported := ""	; "" = not known yet
	previous := ""

	; Returns "on", "off" or "". The new state must be seen twice, because other scripts
	; can switch Capslock off and on again for a moment while they type.
	Check(state) {
		isStable := state = this.previous
		this.previous := state
		if (this.reported = "") {
			this.reported := state
			return ""
		}
		if (!isStable || state = this.reported)
			return ""
		this.reported := state
		return state ? "on" : "off"
	}
}

; Tells when the mouse pointer has rested for the given time after a movement.
class RestWatch {
	static TREMBLE := 3	; pixels: smaller movements do not count

	__New(milliseconds) {
		this.milliseconds := milliseconds
		this.isWaiting := false
		this.isKnown := false
	}

	; now: time in milliseconds. isBusy: the user is clicking or typing, which cancels the waiting.
	; Returns true once for every stop.
	Check(x, y, now, isBusy := false) {
		if !this.isKnown {	; the position at the start is not a movement
			this.x := x, this.y := y, this.isKnown := true
			return false
		}
		if (Max(Abs(x - this.x), Abs(y - this.y)) >= RestWatch.TREMBLE)
			this.x := x, this.y := y, this.since := now, this.isWaiting := true
		if isBusy
			this.isWaiting := false
		if (!this.isWaiting || now - this.since < this.milliseconds)
			return false
		this.isWaiting := false
		return true
	}
}

; ================================================================ OTHER LOGIC
; Command line that opens the links, or "" if there are none.
BuildBrowserCommand(browser, links) {
	command := ""
	for link in links {
		link := Trim(link)
		if (link != "" && link != "ERROR")	; v1 could save the word ERROR
			command .= ' "' link '"'
	}
	return command = "" ? "" : browser command
}

; Browsers for "Open tabs in Browser". The window with links shows one dot for each.
; name: also the key in section [ChooseBrowser]; window: class of the browser window.
GetBrowsers() => [
	{name: "Chrome", exe: "chrome.exe", window: "Chrome_WidgetWin_1"},
	{name: "Edge", exe: "msedge.exe", window: "Chrome_WidgetWin_1"},
	{name: "Firefox", exe: "firefox.exe", window: "MozillaWindowClass"}
]

SavedBrowser(settings) {
	for browser in GetBrowsers()
		if (settings.GetText("ChooseBrowser", browser.name) = "1")
			return browser
	return GetBrowsers()[1]
}

SaveBrowser(settings, name) {
	for browser in GetBrowsers()
		settings.SetText("ChooseBrowser", browser.name, browser.name = name ? 1 : 0)
}

; Name of a keyboard in English, for example "Polish (Poland)". layout: number used by Windows (HKL).
KeyboardName(layout) {
	name := Buffer(200, 0)
	if !DllCall("GetLocaleInfoW", "UInt", layout & 0xFFFF, "UInt", 0x72, "Ptr", name, "Int", 100)	; LOCALE_SENGLISHDISPLAYNAME
		return Format("unknown (0x{:04X})", layout & 0xFFFF)
	return StrGet(name)
}

KeyboardMessage(before, after, wanted) {
	text := "Keyboard before: " before "`nKeyboard now: " after
	if (after != wanted)
		return text "`n`nThe keyboard could not be changed to " wanted "."
	return before = after ? text "`n`nThis keyboard was already active." : text
}

; current: transparency 0-255 or "" (not set). step: percent, for example -10.
; Stays between 10 % and 100 %, so a window never disappears completely.
NextTransparency(current, step) {
	percent := current = "" ? 100 : Round(current / 25.5) * 10
	percent := Min(100, Max(10, percent + step))
	return {percent: percent, alpha: percent = 100 ? "Off" : Round(percent * 2.55)}
}

BackupFileName(fullName, timestamp) {
	SplitPath(fullName, , , &extension, &nameNoExt)
	return nameNoExt "_" timestamp "." extension
}

FirstExisting(paths) {
	for path in paths
		if FileExist(path)
			return path
	return paths[1]
}

; Saves open Word documents and copies the changed ones to a backup folder.
class WordAutosave {
	__New() {
		this.sizes := Map()	; full name -> size of the last copy
	}

	; Returns the number of copies made.
	BackupAll(documents, folder) {
		try
			DirCreate(folder)
		catch
			throw OSError("Cannot create the backup folder: " folder)
		copies := 0
		for doc in documents {
			fullName := doc.FullName
			if (doc.Path = "" || doc.ReadOnly || !FileExist(fullName))	; new, read-only or online document
				continue
			doc.Save()
			size := FileGetSize(fullName)
			if (this.sizes.Get(fullName, -1) = size)
				continue
			FileCopy(fullName, RTrim(folder, "\") "\" BackupFileName(fullName, FormatTime(, "yyyyMMddHHmmss")))
			this.sizes[fullName] := size
			copies++
		}
		return copies
	}
}
