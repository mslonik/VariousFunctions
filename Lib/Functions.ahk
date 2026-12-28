#Requires AutoHotkey v2.0
; ================================================================ HOW TO ADD A FUNCTION
; 1. Write the action as a plain function in this file (or in a new file in Lib, included in VariousFunctions.ahk).
; 2. Add one Feature({...}) entry to GetFeatures().
; The checkbox, the ⓘ button, saving the choice and switching on / off then work by themselves.
;
; Fields of an entry:
;   id          unique name, used only in the code
;   group       name from GetGroups(), decides where the checkbox appears
;   label       text of the checkbox
;   iniKey      unique name in the settings file; do not change it later, or users lose their choice
;   help        text shown by the ⓘ button and in README.md; after a change run tools\UpdateReadme.ahk
; Optional:
;   hotkeys     [[key, action], ...]; the action is a function without parameters
;   hotstrings  [[trigger, replacement], ...]
;   context     where hotkeys work, for example InPaint; without it they work everywhere
;   onEnable    extra action when the function is switched on (also at startup)
;   onDisable   extra action when the function is switched off
;   configure   action of the ⓘ button, used instead of help
;
; Hotkey signs: ^ Ctrl, + Shift, ! Alt, # Win, ~ the key also keeps its normal meaning.

GetGroups() => [
	{name: "General", column: 1},
	{name: "Capitalization switcher", column: 1},
	{name: "Foot switch", column: 2},
	{name: "Google translate", column: 2},
	{name: "Power PC shortcuts", column: 2},
	{name: "MS Word functions", column: 3},
	{name: "Run . . .", column: 3},
	{name: "Window modifiers", column: 3}
]

GetFeatures() {
	features := []
	Add(spec) => features.Push(Feature(spec))

	; ------------------------------------------------ General
	Add({id: "Paint", group: "General", label: "Automate Paint", iniKey: "AutomatePaint",
		help: "In Paint (Polish or English):`nF2: rotate image right`nF3: resize image to 800 px`nF4: choose red rectangle`nF5: save as`nF6: crop to selection`n?: show these shortcuts",
		context: InPaint,
		hotkeys: [["F2", PaintRotate], ["F3", PaintResize], ["F4", PaintRedRectangle], ["F5", PaintSaveAs], ["F6", PaintCrop], ["+/", ShowPaintHelp]]})
	Add({id: "BrowserTabs", group: "General", label: "Browser tab switcher", iniKey: "Browser Win Switcher",
		help: "Switch tabs in the browser (and in Total Commander), by pressing Xbutton1 and Xbutton2.",
		hotkeys: [["XButton1", () => SwitchBrowserTab("^+{Tab}")], ["XButton2", () => SwitchBrowserTab("^{Tab}")]]})
	Add({id: "OpenTabs", group: "General", label: "Open tabs in Browser", iniKey: "Browser",
		help: "Opens up to 10 saved links in Chrome, Edge or Firefox, when this function is switched on and at every start of the program. Click ⓘ to choose the browser and type the links.",
		configure: ShowOpenTabsWindow, onEnable: OpenSavedTabs})
	Add({id: "Brackets", group: "General", label: "Parenthesis watcher", iniKey: "Parenthesis",
		help: 'After pressing { [ ( " or `' the closing sign } ] ) " or `' also appears and the caret stays between them. Right after a letter `' stays single, as in don`'t.`n`nTo put existing text in brackets, select it with Shift + arrows (also with Ctrl, Home, End) and press the opening sign.',
		hotkeys: [["(", () => TypeBrackets("(")], ["[", () => TypeBrackets("[")], ["{", () => TypeBrackets("{")], ['"', () => TypeBrackets('"')], ["'", () => TypeBrackets("'")]],
		onEnable: () => (SelectionWatcher.Use(), LastTyped.Start()), onDisable: () => (LastTyped.Stop(), SelectionWatcher.Release())})
	Add({id: "Keyboard", group: "General", label: "US keyboard", iniKey: "Set English Keyboard",
		help: "On: English (US) keyboard. Off: Polish programmer keyboard (AltGr + key to get diacritic).`n`nA message shows which keyboard was active before and which one is active now.",
		onEnable: () => SetKeyboard(0x0409), onDisable: () => SetKeyboard(0x0415)})
	Add({id: "RightClick", group: "General", label: "Right-click context menu", iniKey: "AltGr",
		help: "Redirects AltGr -> context menu`n(only in English keyboard layout).",
		hotkeys: [["RAlt", () => Send("{AppsKey}")]]})
	Add({id: "Volume", group: "General", label: "Volume Up and Down", iniKey: "Volume Up & Down",
		help: "Turn the volume up and down, by moving the mouse wheel over the taskbar.",
		context: OverTaskbar,
		hotkeys: [["WheelUp", () => Send("{Volume_Up}")], ["WheelDown", () => Send("{Volume_Down}")]]})
	Add({id: "CapsLockBeep", group: "General", label: "Capslock beep", iniKey: "Capslock beep",
		help: "A high beep when Capslock is switched on, a low beep when it is switched off.`n`nWindows has a similar function: Settings, Ease of Access, Keyboard, Use Toggle Keys. Switch it off there, otherwise you will hear both.`n`nThere is no beep when the Capslock key changes the size of letters (section Capitalization switcher), because it does not switch Capslock then.",
		onEnable: () => CapsLockBeep.Start(), onDisable: () => CapsLockBeep.Stop()})

	; ------------------------------------------------ Capitalization switcher
	caseHelp := "Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.`n`n1st press: ALL CAPITALS, Good morning -> GOOD MORNING`n2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning`n3rd press: small letters, Good Morning -> good morning`nNext press: from the beginning. A press that would change nothing is skipped.`n`nThe text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.`n`n"
	Add({id: "CaseCapsLock", group: "Capitalization switcher", label: "Capslock", iniKey: "Capitalize Capslock",
		help: caseHelp "Key: Capslock. It does not switch capital letters on while this function is active.",
		context: NotInWord, hotkeys: [["CapsLock", ChangeCase]]})
	Add({id: "CaseShiftF3", group: "Capitalization switcher", label: "Shift + F3", iniKey: "Capitalize Shift",
		help: caseHelp "Key: Shift + F3.",
		context: NotInWord, hotkeys: [["+F3", ChangeCase]]})
	Add({id: "CaseTab", group: "Capitalization switcher", label: "Tab (after selecting)", iniKey: "Capitalize Tab",
		help: caseHelp "Key: Tab, but only right after you select text with Shift + arrows (also with Ctrl, Home, End). Otherwise it is a normal Tab.",
		context: AfterSelecting, hotkeys: [["Tab", ChangeCase]],
		onEnable: () => SelectionWatcher.Use(), onDisable: () => SelectionWatcher.Release()})

	; ------------------------------------------------ Foot switch
	Add({id: "F13", group: "Foot switch", label: "F13", iniKey: "F13",
		help: "Switch windows in the taskbar, by pressing F13.",
		hotkeys: [["F13", FootSwitchTaskbar]]})
	Add({id: "F14", group: "Foot switch", label: "F14", iniKey: "F14",
		help: "Immediately resets the hotstring recognizer, by pressing F14.",
		hotkeys: [["F14", FootSwitchReset]]})
	Add({id: "F15", group: "Foot switch", label: "F15", iniKey: "F15",
		help: "Make a beep sound, by pressing F15.",
		hotkeys: [["F15", () => SoundBeep(2000, 200)]]})

	; ------------------------------------------------ Google translate
	Add({id: "TranslateToPolish", group: "Google translate", label: "English → Polish", iniKey: "ENtoPL",
		help: "Translate from English to Polish, by selecting text and pressing Win + Ctrl + t.`n`nThe selected text is sent to Google.",
		hotkeys: [["#^t", () => TranslateSelection("en", "pl")]]})
	Add({id: "TranslateToEnglish", group: "Google translate", label: "Polish → English", iniKey: "PLtoEN",
		help: "Translate from Polish to English, by selecting text and pressing Win + t.`n`nThe selected text is sent to Google.",
		hotkeys: [["#t", () => TranslateSelection("pl", "en")]]})

	; ------------------------------------------------ Power PC shortcuts
	Add({id: "Suspend", group: "Power PC shortcuts", label: "Suspend (Ctrl + Shift + F1)", iniKey: "Suspend",
		help: "Suspend, by pressing Ctrl + Shift + F1. You will be asked to confirm.",
		hotkeys: [["^+F1", AskSuspend]]})
	Add({id: "Reboot", group: "Power PC shortcuts", label: "Reboot (Ctrl + Shift + F2)", iniKey: "Reboot",
		help: "Reboot, by pressing Ctrl + Volume Up or Ctrl + Shift + F2. You will be asked to confirm.",
		hotkeys: [["^Volume_Up", AskReboot], ["^+F2", AskReboot]]})
	Add({id: "Shutdown", group: "Power PC shortcuts", label: "Shutdown (Ctrl + Shift + F3)", iniKey: "Shutdown",
		help: "Shut down, by pressing Ctrl + Volume Mute or Ctrl + Shift + F3. You will be asked to confirm.",
		hotkeys: [["^Volume_Mute", AskShutdown], ["^+F3", AskShutdown]]})

	; ------------------------------------------------ MS Word functions
	Add({id: "Autosave", group: "MS Word functions", label: "Autosave", iniKey: "Autosave",
		help: "Every 10 minutes saves the open Word documents and copies the changed ones to the backup folder. The folder is AutosaveFolder in section [Paths] of the settings file, by default " Autosave.DEFAULT_FOLDER ".",
		onEnable: () => Autosave.Start(), onDisable: () => Autosave.Stop()})

	; ------------------------------------------------ Run . . .
	Add({id: "RunKeePass", group: "Run . . .", label: "KeePass", iniKey: "KeePass",
		help: "Run KeePass 2, by pressing Ctrl + Shift + k.",
		hotkeys: [["^+k", () => RunProgram("KeePass", [A_ProgramFiles " (x86)\KeePass Password Safe 2\KeePass.exe", A_ProgramFiles "\KeePass Password Safe 2\KeePass.exe"])]]})
	Add({id: "RunWord", group: "Run . . .", label: "MS Word", iniKey: "Microsoft Word",
		help: "Run Microsoft Word, by pressing Media_Next → Multimedia keys.",
		hotkeys: [["Media_Next", () => RunProgram("Word", ["WINWORD.EXE"])]]})
	Add({id: "RunPaint", group: "Run . . .", label: "Paint", iniKey: "Paint",
		help: "Run Paint, by pressing Media_Play_Pause → Multimedia keys.",
		hotkeys: [["Media_Play_Pause", () => RunProgram("Paint", ["mspaint.exe"])]]})
	Add({id: "RunTotalCommander", group: "Run . . .", label: "Total Commander", iniKey: "Total Commander",
		help: "Run Total Commander, by pressing Media_Prev → Multimedia keys.",
		hotkeys: [["Media_Prev", () => RunProgram("TotalCommander", ["C:\Program Files\totalcmd\TOTALCMD64.EXE", "C:\totalcmd\TOTALCMD64.EXE"])]]})
	Add({id: "PrintScreen", group: "Run . . .", label: "Print Screen", iniKey: "Print Screen",
		help: "Take a picture of a part of the screen, by pressing PrintScreen.",
		hotkeys: [["PrintScreen", () => Send("#+s")]]})

	; ------------------------------------------------ Window modifiers
	Add({id: "WindowSwitcher", group: "Window modifiers", label: "Switcher", iniKey: "Window Switcher",
		help: "Switches between windows by pressing Left Win key and Left Alt key, then you can move between windows by using ← → ↑ ↓",
		hotkeys: [["LWin & LAlt", SwitchWindow], ["LAlt & LWin", SwitchWindow]]})
	Add({id: "AlwaysOnTop", group: "Window modifiers", label: "Always on top", iniKey: "Always on top",
		help: "Toggle window parameter always on top, by pressing Ctrl + Win + F8.",
		hotkeys: [["^#F8", ToggleAlwaysOnTop]]})
	Add({id: "TransparencyMouse", group: "Window modifiers", label: "Transparency switcher: mouse", iniKey: "Transparency Mouse",
		help: "Change transparency of the window under the mouse cursor in steps of 10 %, by moving the mouse wheel and holding Ctrl + Win.",
		hotkeys: [["^#WheelDown", () => StepTransparency(-10)], ["^#WheelUp", () => StepTransparency(10)]]})
	Add({id: "TransparencyKeys", group: "Window modifiers", label: "Transparency switcher: keys", iniKey: "Transparency",
		help: "Toggle half transparency of the window, by pressing Ctrl + Win + F9.",
		hotkeys: [["^#F9", ToggleTransparency]]})
	leftClick := Autoclick("Left", 3000)
	Add({id: "AutoclickLeft", group: "Window modifiers", label: "Autoclick left mouse button", iniKey: "Autoclick",
		help: "Left click 3 seconds after the mouse pointer stops. One click for every stop.`n`nA click or a key pressed during this time cancels it.",
		onEnable: () => leftClick.Start(), onDisable: () => leftClick.Stop()})
	rightClick := Autoclick("Right", 1000)
	Add({id: "AutoclickRight", group: "Window modifiers", label: "Autoclick right mouse button", iniKey: "Autoclick right",
		help: "Right click 1 second after the mouse pointer stops. One click for every stop.`n`nA click or a key pressed during this time cancels it. It does not click on an open menu.`n`nTogether with Autoclick left mouse button: the right click comes first and cancels the left one. When a menu is open, only the left button clicks, so you can choose a command.",
		onEnable: () => rightClick.Start(), onDisable: () => rightClick.Stop()})
	return features
}

; ================================================================ CONTEXTS (where hotkeys work)
NotInWord() => HotIfWinNotActive("ahk_exe WINWORD.EXE")
InPaint() => HotIfWinActive("ahk_class MSPaintApp")
OverTaskbar() => HotIf(IsMouseOverTaskbar)
AfterSelecting() => HotIf(IsTextJustSelected)

; HotIf recognizes these conditions by the function itself, so they must stay named functions.
IsTextJustSelected(*) => SelectionWatcher.IsFresh() && !WinActive("ahk_exe WINWORD.EXE")
IsMouseOverTaskbar(*) {
	MouseGetPos(, , &window)
	return window && WinExist("ahk_class Shell_TrayWnd ahk_id " window)
}

; ================================================================ HELPERS
ShowTip(text, milliseconds := 1000) {
	if CaretGetPos(&x, &y)
		ToolTip(text, x, y - 20)
	else
		ToolTip(text)
	SetTimer(HideTip, -milliseconds)
}

HideTip() => ToolTip()

; Returns the selected text and leaves the clipboard as it was.
CopySelection(seconds := 0.5) {
	saved := ClipboardAll()
	A_Clipboard := ""
	Send("^c")
	text := ClipWait(seconds) && !IsWholeLineCopied() ? A_Clipboard : ""
	A_Clipboard := saved
	return text
}

; Some editors copy the whole line when nothing is selected, and mark it in the clipboard:
; Notepad++ and other Scintilla editors with one format, VS Code with a note in its own data.
IsWholeLineCopied() {
	static scintilla := DllCall("RegisterClipboardFormat", "Str", "MSDEVLineSelect", "UInt")
	static chromium := DllCall("RegisterClipboardFormat", "Str", "Chromium Web Custom MIME Data Format", "UInt")
	if DllCall("IsClipboardFormatAvailable", "UInt", scintilla)
		return true
	if !DllCall("IsClipboardFormatAvailable", "UInt", chromium)
		return false
	data := ClipboardAll(), pos := 0
	while (pos + 8 <= data.Size && id := NumGet(data, pos, "UInt")) {	; blocks: format id, size, data
		size := NumGet(data, pos + 4, "UInt"), pos += 8
		if (id = chromium) {
			loop size // 2	; zeros would end the text too early
				if !NumGet(data, at := pos + (A_Index - 1) * 2, "UShort")
					NumPut("UShort", 32, data, at)
			return InStr(StrGet(data.Ptr + pos, size // 2, "UTF-16"), '"isFromEmptySelection":true') > 0
		}
		pos += size
	}
	return false
}

; Puts text in place of the selection and leaves the clipboard as it was.
PasteText(text) {
	saved := ClipboardAll()
	A_Clipboard := text
	Send("^v")
	Sleep(200)	; the program needs time to read the clipboard
	A_Clipboard := saved
}

; Remembers that text was selected with the keyboard a moment ago. Any other key or a click ends it.
; Functions that need it call Use() when enabled and Release() when disabled.
class SelectionWatcher {
	static window := 0	; window with the selection, 0 = none
	static users := 0
	static keys := ""
	static hook := ""

	static Use() {
		if this.users++
			return
		if !this.keys {
			hotkeys := [["~LButton", () => (this.Forget(), LastTyped.Forget())]]
			for modifiers in ["~+", "~^+"]
				for key in ["Left", "Right", "Up", "Down", "Home", "End"]
					hotkeys.Push([modifiers key, () => this.Mark()])
			this.keys := Feature({id: "SelectionWatcher", group: "", label: "", iniKey: "", hotkeys: hotkeys})
		}
		this.keys.Enable()
	}

	static Release() {
		if --this.users
			return
		this.keys.Disable()
		this.Forget()
	}

	static IsFresh() => this.window && this.window = WinExist("A")

	static Mark() {
		this.window := WinExist("A")
		if !this.hook {
			this.hook := InputHook("V L0")
			this.hook.KeyOpt("{All}", "+N")
			this.hook.KeyOpt("{LShift}{RShift}{LCtrl}{RCtrl}", "-N")
			this.hook.OnKeyDown := (hook, vk, *) => this.IsSelectingKey(vk) ? 0 : this.Forget()
		}
		this.hook.Start()
	}

	; End, Home and arrows (codes 0x23 - 0x28) select only together with Shift
	static IsSelectingKey(vk) => vk >= 0x23 && vk <= 0x28 && GetKeyState("Shift")

	static Forget() {
		this.window := 0
		if this.hook
			this.hook.Stop()
	}
}

; The path comes from section [Paths] of the settings, or is the first existing default.
RunProgram(name, defaultPaths) {
	path := App.settings.GetText("Paths", name, FirstExisting(defaultPaths))
	ShowTip("[" A_ThisHotkey "] Run " name, 3000)
	try
		Run(path)
	catch
		MsgBox("Cannot run " name ":`n" path "`n`nSet the right path in the settings file:`n" App.settings.path "`n`n[Paths]`n" name "=...", App.name, "Icon!")
}

; ================================================================ GENERAL
ToggleAlwaysOnTop() {
	if !(window := WinExist("A"))
		return
	WinSetAlwaysOnTop(-1, window)
	isOnTop := WinGetExStyle(window) & 0x8	; WS_EX_TOPMOST: the real state of this window
	MsgBox("Always on top is now " (isOnTop ? "ON" : "OFF") " for the window:`n" WinGetTitle(window), App.name, "0x1000")
}

SwitchBrowserTab(keys) {
	browser := "ahk_class Chrome_WidgetWin_1"
	if (WinActive(browser) || WinActive("ahk_class TTOTAL_CMD"))
		Send(keys)
	else if WinExist(browser)
		WinActivate(browser)
	else
		RunProgram("Chrome", ["chrome.exe"])
}

OpenSavedTabs() {
	links := []
	loop 10
		links.Push(App.settings.GetText("OpenTabs", "Tab" A_Index))
	browser := SavedBrowser(App.settings)
	command := BuildBrowserCommand(browser.exe, links)
	if (command = "") {
		TrayTip("No links are saved. Click ⓘ next to `"Open tabs in Browser`".", App.name)
		return
	}
	try
		Run(command)
	catch
		throw Error(browser.exe " wasn't found.")
	SetTimer(() => MaximizeBrowser(browser), -1)	; do not hold up the start of the program
}

MaximizeBrowser(browser) {
	if (window := WinWait("ahk_class " browser.window " ahk_exe " browser.exe, , 10))
		WinMaximize(window)
}

; Knows the last typed character, only this one. Any key that is not a character (arrow, Backspace, Ctrl + C ...),
; a click or another window clears it, because then the character before the cursor is unknown.
class LastTyped {
	static character := ""
	static window := 0
	static hook := ""

	static Start() {
		if !this.hook {
			this.hook := InputHook("V L0")
			this.hook.KeyOpt("{All}", "+N")
			this.hook.KeyOpt("{LShift}{RShift}{LCtrl}{RCtrl}{LAlt}{RAlt}{CapsLock}", "-N")	; needed to type a character
			this.hook.OnKeyDown := (*) => this.Forget()	; runs before OnChar
			this.hook.OnChar := (hook, character) => (this.character := character, this.window := WinExist("A"))
		}
		this.Forget()
		this.hook.Start()
	}

	static Stop() {
		this.hook.Stop()
		this.Forget()
	}

	static Forget() => this.character := ""

	static IsLetter() => this.character != "" && IsLetter(SubStr(this.character, -1)) && this.window = WinExist("A")
}

; Types brackets in pairs. Text selected with the keyboard just before is put inside them.
TypeBrackets(opening) {
	selected := SelectionWatcher.IsFresh() ? CopySelection() : ""
	SelectionWatcher.Forget()
	if (opening = "'" && selected = "" && LastTyped.IsLetter()) {	; don't
		SendText("'")
		return
	}
	SendText(StrReplace(WrapInBrackets(opening, selected), "`r"))
	if (selected = "")
		Send("{Left}")
	ShowTip("Parenthesis watcher (" App.name ")")
}
; Switches the keyboard and tells what happened: a message after a click, a notification at startup.
SetKeyboard(language) {
	result := SwitchKeyboard(language)
	text := KeyboardMessage(KeyboardName(result.before), KeyboardName(result.after), KeyboardName(language))
	if App.manager.isStarting
		TrayTip(text, App.name, "Iconi")
	else
		SetTimer(() => MsgBox(text, App.name, "Iconi 0x1000"), -1)	; later, so the choice is saved first
}

; Returns {before, after}: the keyboard of the active window.
SwitchKeyboard(language) {
	before := ActiveKeyboard()
	layout := DllCall("LoadKeyboardLayout", "Str", Format("{:08x}", language), "UInt", 0, "Ptr")
	if !layout
		throw OSError("Cannot load the keyboard: " KeyboardName(language))
	value := Buffer(A_PtrSize)
	NumPut("Ptr", layout, value)
	DllCall("SystemParametersInfo", "UInt", 0x5A, "UInt", 0, "Ptr", value, "UInt", 2)	; SPI_SETDEFAULTINPUTLANG
	for window in WinGetList()
		try PostMessage(0x50, 0, layout, , window)	; WM_INPUTLANGCHANGEREQUEST
	; Windows of this program ignore that message. It matters, because the one with the checkbox is in front,
	; and Windows gives its keyboard to every window activated later.
	DllCall("ActivateKeyboardLayout", "Ptr", layout, "UInt", 0)
	loop 20 {	; other programs need a moment
		after := ActiveKeyboard()
		if ((after & 0xFFFF) = language)
			break
		Sleep(50)
	}
	return {before: before, after: after}
}

ActiveKeyboard() {
	threadId := DllCall("GetWindowThreadProcessId", "Ptr", WinExist("A"), "Ptr", 0, "UInt")
	return DllCall("GetKeyboardLayout", "UInt", threadId, "Ptr")
}

; Beeps at every change of Capslock, also when another program changes it.
class CapsLockBeep {
	static ON := 1500, OFF := 500	; tones in Hz
	static play := (tone, milliseconds) => SoundBeep(tone, milliseconds)	; replaced by the tests
	static timer := () => CapsLockBeep.Check()
	static watch := ""

	static Start() {
		this.watch := ToggleWatch()
		this.Check()
		SetTimer(this.timer, 50)
	}

	static Stop() => SetTimer(this.timer, 0)

	static Check() {
		change := this.watch.Check(GetKeyState("CapsLock", "T"))
		if (change != "")
			this.play.Call(change = "on" ? this.ON : this.OFF, 120)
	}
}

SwitchWindow() {
	Critical("On")
	Send("{Ctrl Down}{LAlt Down}{Tab}")
	Sleep(100)	; sometimes windows do not switch quickly enough
	Send("{Blind}{LAlt Up}{Ctrl Up}")
}

; ---------------------------------------------------------------- Paint
; Finds a control of Paint by its Polish or English name and clicks it.
PaintClick(paint, type, polish, english) => PaintFind(paint, type, polish, english).Click()

PaintFind(paint, type, polish, english) {
	element := paint.WaitElement([{Type: type, Name: polish}, {Type: type, Name: english}], 3000)
	if !element
		throw TargetError("Cannot find in Paint: " english)
	return element
}

; Runs the steps in the active Paint window and reports a missing control.
AutomatePaint(steps) {
	try
		steps(UIA.ElementFromHandle(WinExist("A")))
	catch as e
		ShowTip(e.Message, 3000)
}

PaintRotate() => AutomatePaint(PaintRotateSteps)
PaintRotateSteps(paint) {
	PaintClick(paint, "SplitButton", "Obróć", "Rotate")
	PaintClick(paint, "MenuItem", "Obrót w prawo o 90°", "Rotate right 90°")
}

PaintResize() => AutomatePaint(PaintResizeSteps)
PaintResizeSteps(paint) {
	PaintClick(paint, "Button", "Zmień rozmiar", "Resize")
	PaintClick(paint, "RadioButton", "Piksele", "Pixels")
	PaintFind(paint, "Edit", "Zmień rozmiar w poziomie", "Resize Horizontal").Value := "800"
	PaintClick(paint, "Button", "OK", "OK")
}

PaintRedRectangle() => AutomatePaint(PaintRedRectangleSteps)
PaintRedRectangleSteps(paint) {
	PaintClick(paint, "Button", "Kształty", "Shapes")
	PaintClick(paint, "ListItem", "Zaokrąglony prostokąt", "Rounded rectangle")
	Sleep(50)
	PaintClick(paint, "Button", "Edytuj kolory", "Edit colors")
	PaintFind(paint, "Edit", "Odc.:", "Hue:").Value := "0"
	PaintFind(paint, "Edit", "Nas.:", "Sat:").Value := "240"
	PaintFind(paint, "Edit", "Jaskr.:", "Lum:").Value := "120"
	PaintFind(paint, "Edit", "Czerw.:", "Red:").Value := "255"
	PaintClick(paint, "Button", "OK", "OK")
}

PaintSaveAs() => AutomatePaint(PaintSaveAsSteps)
PaintSaveAsSteps(paint) {
	PaintClick(paint, "Button", "Karta Plik", "File tab")
	PaintClick(paint, "SplitButton", "Zapisz jako", "Save as")
}

PaintCrop() => AutomatePaint((paint) => PaintClick(paint, "Button", "Przytnij", "Crop"))

; ================================================================ CAPITALIZATION SWITCHER
; Changes the selected text, or the word before the cursor. The result can be changed again at once:
; selected text stays selected, and after a word the cursor stays where it was.
ChangeCase() {
	static cycle := CaseCycle()
	text := CopySelection()
	isWord := text = ""
	if isWord {
		Send("^+{Left}")
		text := CopySelection()
	}
	if !HasLetters(text) {
		if (isWord && text != "")
			Send("{Right}")	; undo the selection
		return
	}
	SelectionWatcher.Forget()
	PasteText(cycle.Next(text, WinExist("A")))
	if !isWord {
		Send("+{Left " StrLen(StrReplace(text, "`r`n", "`n")) "}")
		if SelectionWatcher.users
			SelectionWatcher.Mark()
	}
	ShowTip("Capitalization switcher (" App.name ")")
}
; ================================================================ FOOT SWITCH
FootSwitchTaskbar() {
	Send("#t")
	SoundBeep(1000, 200)
}

FootSwitchReset() {
	Hotstring("Reset")
	SoundBeep(1500, 200)
	ShowTip("[" A_ThisHotkey "] reset of AutoHotkey string recognizer", 2000)
}

; ================================================================ GOOGLE TRANSLATE
TranslateSelection(from, to) {
	text := CopySelection()
	if (Trim(text, " `t`r`n") = "") {
		ShowTip("Select the text to translate first.", 2000)
		return
	}
	try
		result := GoogleTranslate(text, from, to)
	catch as e {
		; Google sometimes refuses this service (status 429), but its web page still works
		if (MsgBox("Translation failed:`n" e.Message "`n`nOpen the text in Google Translate in the browser?", App.name, "YesNo Icon!") = "Yes")
			Run("https://translate.google.com/?op=translate&sl=" from "&tl=" to "&text=" UriEncode(text))
		return
	}
	message := result.text (result.alternatives = "" ? "" : "`n`n" result.alternatives)
	if (MsgBox(message "`n`nCopy the translation to the clipboard?", App.name, "YesNo") = "Yes")
		A_Clipboard := result.text
}

GoogleTranslate(text, from, to) {
	request := ComObject("WinHttp.WinHttpRequest.5.1")
	request.SetTimeouts(5000, 5000, 5000, 10000)
	request.Open("POST", "https://translate.googleapis.com/translate_a/single?client=gtx&sl=" from "&tl=" to "&hl=" to "&dt=t&dt=bd&ie=UTF-8&oe=UTF-8", false)
	request.SetRequestHeader("Content-Type", "application/x-www-form-urlencoded;charset=utf-8")
	request.Send("q=" UriEncode(text))
	if (request.Status != 200)
		throw Error("The service answered with status " request.Status)
	return ParseTranslation(request.ResponseText)
}

; ================================================================ POWER PC
AskSuspend() => Power.Ask("Suspend", "Suspend the computer now?")
AskReboot() => Power.Ask("Reboot", "Restart the computer now?")
AskShutdown() => Power.Ask("Shutdown", "Shut down the computer now?")

class Power {
	static actions := {	; replaced by the tests
		Suspend: () => DllCall("PowrProf\SetSuspendState", "Int", 0, "Int", 0, "Int", 0),
		Reboot: () => Shutdown(2),
		Shutdown: () => Shutdown(1 + 8)
	}
	static isAsking := false

	; Nothing happens without a click on "Yes". "No" is the default button.
	static Ask(action, question) {
		if this.isAsking	; the hotkey was pressed again while the question is open
			return
		this.isAsking := true
		answer := MsgBox(question, App.name, "YesNo Icon! Default2 0x1000")	; always on top
		this.isAsking := false
		if (answer = "Yes")
			this.actions.%action%.Call()
	}
}
; ================================================================ TRANSPARENCY
StepTransparency(step) {
	MouseGetPos(, , &window)	; the wheel belongs to the window under the cursor, active or not
	if (!window || WinGetClass(window) ~= "^(Shell_TrayWnd|Shell_SecondaryTrayWnd|Progman|WorkerW)$")	; taskbar and desktop
		return
	next := NextTransparency(WinGetTransparent(window), step)
	WinSetTransparent(next.alpha, window)
	ToolTip("Window visibility: " next.percent " %")
	SetTimer(HideTip, -500)
}

ToggleTransparency() {
	if !(window := WinExist("A"))
		return
	current := WinGetTransparent(window)
	makeTransparent := current = "" || current = 255
	WinSetTransparent(makeTransparent ? 125 : "Off", window)
	ToolTip("This window is now " (makeTransparent ? "semi-transparent" : "opaque"))
	SetTimer(HideTip, -2000)
}

; ================================================================ AUTOCLICK
class Autoclick {
	static click := (button) => Click(button)	; replaced by the tests

	__New(button, milliseconds) {
		this.button := button
		this.milliseconds := milliseconds
		this.timer := () => this.Check()
	}

	Start() {
		InstallKeybdHook()	; without it A_TimeIdleKeyboard also counts the mouse
		this.watch := RestWatch(this.milliseconds)
		SetTimer(this.timer, 50)
	}

	Stop() => SetTimer(this.timer, 0)

	Check() {
		CoordMode("Mouse", "Screen")
		MouseGetPos(&x, &y)
		if !this.watch.Check(x, y, A_TickCount, Autoclick.IsUserBusy())
			return
		if (this.button = "Right" && WinExist("ahk_class #32768"))	; an open menu
			return
		Autoclick.click.Call(this.button)
	}

	; A mouse button or a key was pressed since the last check
	static IsUserBusy() {
		isBusy := A_TimeIdleKeyboard < 60
		for button in [1, 2, 4, 5, 6]	; left, right, middle, X1, X2
			if DllCall("GetAsyncKeyState", "Int", button, "Short") & 0x8001
				isBusy := true
		return isBusy
	}
}

; ================================================================ WORD
; AutoHotkey v2 needs .Item(n) for the lists of Word.
WordDocuments(word) {
	documents := []
	loop word.Documents.Count
		documents.Push(word.Documents.Item(A_Index))
	return documents
}

class Autosave {
	static DEFAULT_FOLDER := "C:\temp1\KopiaZapasowaPlikowWord"
	static INTERVAL := 10 * 60 * 1000
	static RETRY := 5000	; Word does not answer while, for example, a dialog is open
	static MAX_RETRIES := 5
	static worker := WordAutosave()
	static timer := () => Autosave.Run()
	static retries := 0

	static Start() {
		TrayTip("Word autosave is on.", App.name, "Iconi")
		SetTimer(this.timer, this.INTERVAL)
		this.Run()
	}

	static Stop() {
		SetTimer(this.timer, 0)
		TrayTip("Word autosave is off.", App.name, "Iconi")
	}

	static Run() {
		next := this.INTERVAL
		if WinExist("ahk_class OpusApp") {
			try {
				word := ComObjActive("Word.Application")
				this.worker.BackupAll(WordDocuments(word), App.settings.GetText("Paths", "AutosaveFolder", this.DEFAULT_FOLDER))
				this.retries := 0
			} catch as e {
				if (this.retries++ < this.MAX_RETRIES)
					next := this.RETRY
				else {
					this.retries := 0
					TrayTip("Word autosave failed: " e.Message, App.name, "Icon!")
				}
			}
		}
		SetTimer(this.timer, next)
	}
}
