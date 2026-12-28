#Requires AutoHotkey v2.0
; ================================================================ HOW TO ADD A FUNCTION
; 1. Write the action as a plain function in this file (or in a new file in Lib, included in VariousFunctions.ahk).
; 2. Add one Feature({...}) entry to GetFeatures().
; The checkbox, the "?" button, saving the choice and switching on / off then work by themselves.
;
; Fields of an entry:
;   id          unique name, used only in the code
;   group       name from GetGroups(), decides where the checkbox appears
;   label       text of the checkbox
;   iniKey      unique name in the settings file; do not change it later, or users lose their choice
;   help        text shown by the "?" button
; Optional:
;   hotkeys     [[key, action], ...]; the action is a function without parameters
;   hotstrings  [[trigger, replacement], ...]
;   context     where hotkeys work, for example InWord; without it they work everywhere
;   onEnable    extra action when the function is switched on (also at startup)
;   onDisable   extra action when the function is switched off
;   configure   action of the "?" button, used instead of help
;
; Hotkey signs: ^ Ctrl, + Shift, ! Alt, # Win, ~ the key also keeps its normal meaning.

GetGroups() => [
	{name: "General", column: 1},
	{name: "Capitalization switcher", column: 1},
	{name: "Foot switch", column: 2},
	{name: "Google translate", column: 2},
	{name: "Power PC", column: 2},
	{name: "Transparency switcher", column: 2},
	{name: "Functions in MS Word", column: 3},
	{name: "Run . . .", column: 4}
]

GetFeatures() {
	features := []
	Add(spec) => features.Push(Feature(spec))

	; ------------------------------------------------ General
	Add({id: "AlwaysOnTop", group: "General", label: "Always on top", iniKey: "Always on top",
		help: "Toggle window parameter always on top, by pressing {Ctrl} + {Windows} + {F8}.",
		hotkeys: [["^#F8", ToggleAlwaysOnTop]]})
	Add({id: "Paint", group: "General", label: "Automate Paint", iniKey: "AutomatePaint",
		help: "In Paint (Polish or English):`n{F2}: rotate image right`n{F3}: resize image to 800 px`n{F4}: choose red rectangle`n{F5}: save as`n{F6}: crop to selection`n?: show these shortcuts",
		context: InPaint,
		hotkeys: [["F2", PaintRotate], ["F3", PaintResize], ["F4", PaintRedRectangle], ["F5", PaintSaveAs], ["F6", PaintCrop], ["+/", ShowPaintHelp]]})
	Add({id: "BrowserTabs", group: "General", label: "Browser tab switcher", iniKey: "Browser Win Switcher",
		help: "Switch tabs in the browser (and in Total Commander), by pressing {Xbutton1} and {Xbutton2}.",
		hotkeys: [["XButton1", () => SwitchBrowserTab("^+{Tab}")], ["XButton2", () => SwitchBrowserTab("^{Tab}")]]})
	Add({id: "OpenTabs", group: "General", label: "Open tabs in Browser", iniKey: "Browser",
		configure: ShowOpenTabsWindow, onEnable: OpenSavedTabs})
	Add({id: "Brackets", group: "General", label: "Parenthesis watcher", iniKey: "Parenthesis",
		help: 'After pressing { [ ( or " the closing sign } ] ) or " also appears and the caret stays between them.`n`nTo put existing text in brackets, select it with {Shift} + {←} or {→} (also with {Ctrl}) and press the opening sign.',
		hotkeys: [["(", () => BracketWatcher.Type("(")], ["[", () => BracketWatcher.Type("[")], ["{", () => BracketWatcher.Type("{")], ['"', () => BracketWatcher.Type('"')],
			["~+Left", () => BracketWatcher.SelectionStarted()], ["~+Right", () => BracketWatcher.SelectionStarted()],
			["~^+Left", () => BracketWatcher.SelectionStarted()], ["~^+Right", () => BracketWatcher.SelectionStarted()],
			["~LButton", () => BracketWatcher.Forget()]],
		onDisable: () => BracketWatcher.Forget()})
	Add({id: "Keyboard", group: "General", label: "US keyboard", iniKey: "Set English Keyboard",
		help: "On: English (US) keyboard. Off: Polish keyboard.`n`nA message shows which keyboard was active before and which one is active now.",
		onEnable: () => SetKeyboard(0x0409), onDisable: () => SetKeyboard(0x0415)})
	Add({id: "RightClick", group: "General", label: "Right-click context menu", iniKey: "AltGr",
		help: "Redirects AltGr -> context menu`n(only in English keyboard layout).",
		hotkeys: [["RAlt", () => Send("{AppsKey}")]]})
	Add({id: "Volume", group: "General", label: "Volume Up and Down", iniKey: "Volume Up & Down",
		help: "Turn the volume up and down, by moving the mouse wheel over the taskbar.",
		context: OverTaskbar,
		hotkeys: [["WheelUp", () => Send("{Volume_Up}")], ["WheelDown", () => Send("{Volume_Down}")]]})
	Add({id: "WindowSwitcher", group: "General", label: "Window switcher", iniKey: "Window Switcher",
		help: "Switches between windows by pressing {Left Windows} key and {Left Alt} key, then you can move between windows by using ← → ↑ ↓",
		hotkeys: [["LWin & LAlt", SwitchWindow], ["LAlt & LWin", SwitchWindow]]})

	; ------------------------------------------------ Capitalization switcher
	caseHelp := " to change capitalization of the letters.`n`nEXAMPLES:`nDog is jumping -> DOG IS JUMPING`nDog -> DOG`nDOG IS JUMPING -> dog is jumping`nDOG -> dog`ndog is jumping -> Dog is jumping`ndog -> Dog`n`nIt works everywhere except Word, because Word already has this function."
	Add({id: "CaseCapsLock", group: "Capitalization switcher", label: "Capslock", iniKey: "Capitalize Capslock",
		help: "Press {Capslock}" caseHelp, context: NotInWord, hotkeys: [["CapsLock", ChangeCase]]})
	Add({id: "CaseShiftF3", group: "Capitalization switcher", label: "Shift + F3", iniKey: "Capitalize Shift",
		help: "Press {Shift} + {F3}" caseHelp, context: NotInWord, hotkeys: [["+F3", ChangeCase]]})

	; ------------------------------------------------ Foot switch
	Add({id: "F13", group: "Foot switch", label: "F13", iniKey: "F13",
		help: "Switch windows in the taskbar, by pressing {F13}.",
		hotkeys: [["F13", FootSwitchTaskbar]]})
	Add({id: "F14", group: "Foot switch", label: "F14", iniKey: "F14",
		help: "Immediately resets the hotstring recognizer, by pressing {F14}.",
		hotkeys: [["F14", FootSwitchReset]]})
	Add({id: "F15", group: "Foot switch", label: "F15", iniKey: "F15",
		help: "Make a beep sound, by pressing {F15}.",
		hotkeys: [["F15", () => SoundBeep(2000, 200)]]})

	; ------------------------------------------------ Google translate
	Add({id: "TranslateToPolish", group: "Google translate", label: "English → Polish", iniKey: "ENtoPL",
		help: "Translate from English to Polish, by selecting text and pressing {Win} + {Ctrl} + t.`n`nThe selected text is sent to Google.",
		hotkeys: [["#^t", () => TranslateSelection("en", "pl")]]})
	Add({id: "TranslateToEnglish", group: "Google translate", label: "Polish → English", iniKey: "PLtoEN",
		help: "Translate from Polish to English, by selecting text and pressing {Win} + t.`n`nThe selected text is sent to Google.",
		hotkeys: [["#t", () => TranslateSelection("pl", "en")]]})

	; ------------------------------------------------ Power PC
	Add({id: "Suspend", group: "Power PC", label: "Suspend", iniKey: "Suspend",
		help: "Suspend, by pressing {Ctrl} + {Shift} + {F1}.",
		hotkeys: [["^+F1", () => DllCall("PowrProf\SetSuspendState", "Int", 0, "Int", 0, "Int", 0)]]})
	Add({id: "Reboot", group: "Power PC", label: "Reboot", iniKey: "Reboot",
		help: "Reboot, by pressing {Ctrl} + {Volume Up} or {Ctrl} + {Shift} + {F2}. You will be asked to confirm.",
		hotkeys: [["^Volume_Up", RebootPC], ["^+F2", RebootPC]]})
	Add({id: "Shutdown", group: "Power PC", label: "Shutdown", iniKey: "Shutdown",
		help: "Shut down, by pressing {Ctrl} + {Volume Mute} or {Ctrl} + {Shift} + {F3}. You will be asked to confirm.",
		hotkeys: [["^Volume_Mute", ShutdownPC], ["^+F3", ShutdownPC]]})

	; ------------------------------------------------ Transparency switcher
	Add({id: "TransparencyMouse", group: "Transparency switcher", label: "Mouse", iniKey: "Transparency Mouse",
		help: "Change window transparency in steps of 10 %, by moving the mouse wheel and holding {Ctrl} + {Shift}.",
		hotkeys: [["^+WheelDown", () => StepTransparency(-10)], ["^+WheelUp", () => StepTransparency(10)]]})
	Add({id: "TransparencyKeys", group: "Transparency switcher", label: "Keys", iniKey: "Transparency",
		help: "Toggle half transparency of the window, by pressing {Ctrl} + {Windows} + {F9}.",
		hotkeys: [["^#F9", ToggleTransparency]]})

	; ------------------------------------------------ Functions in MS Word
	Add({id: "AlignLeft", group: "Functions in MS Word", label: "Align Left", iniKey: "Align Left",
		help: "Align your content with the left margin, by pressing {Ctrl} + {Shift} + l.",
		context: InWord, hotkeys: [["^+l", () => Send("^l")]]})
	Add({id: "ApplyStyles", group: "Functions in MS Word", label: "Apply styles", iniKey: "Apply Styles",
		help: "Open and close the Apply Styles window, by pressing {Ctrl} + {Shift} + s.",
		context: InWord, hotkeys: [["^+s", WithWord(WordToggleApplyStyles)]]})
	Add({id: "Autosave", group: "Functions in MS Word", label: "Autosave", iniKey: "Autosave",
		help: "Every 10 minutes saves the open Word documents and copies the changed ones to the backup folder. The folder is AutosaveFolder in section [Paths] of the settings file, by default " Autosave.DEFAULT_FOLDER ".",
		onEnable: () => Autosave.Start(), onDisable: () => Autosave.Stop()})
	Add({id: "DeleteLine", group: "Functions in MS Word", label: "Delete Line", iniKey: "Delete Line",
		help: "Delete whole text line, by pressing {Ctrl} + l.",
		context: InWord, hotkeys: [["^l", WithWord(WordDeleteLine)]]})
	Add({id: "HideText", group: "Functions in MS Word", label: "Hide text", iniKey: "Hidetext",
		help: "Hide or unhide selected text, by pressing {Ctrl} + {Shift} + h.",
		context: InWord, hotkeys: [["^+h", WithWord(WordToggleHidden)]]})
	Add({id: "ShowHidden", group: "Functions in MS Word", label: "Show hidden text", iniKey: "Showtext",
		help: "Show or hide hidden text and non-printing characters, by pressing {Ctrl} + *.",
		context: InWord, hotkeys: [["^*", WithWord(WordToggleShowHidden)]]})
	Add({id: "MoveLine", group: "Functions in MS Word", label: "Line up and down", iniKey: "LineUp",
		help: "Alt + ↑: move the current paragraph up by one line.`nAlt + ↓: move the current paragraph down by one line.",
		context: InWord, hotkeys: [["!Up", WithWord(WordMoveUp)], ["!Down", WithWord(WordMoveDown)]]})
	Add({id: "Hyperlink", group: "Functions in MS Word", label: "Hyperlink", iniKey: "Hyperlink",
		help: "Add hyperlink to selected text, by pressing {Ctrl} + k.",
		context: InWord, hotkeys: [["^k", WithWord(WordInsertHyperlink)]]})
	Add({id: "OpenPath", group: "Functions in MS Word", label: "Open and show path", iniKey: "Open and Show Path",
		help: 'Show the full path of the document on its title bar and open the "Open" window, by pressing {Ctrl} + o. Press {Esc} to close it.',
		context: InWord, hotkeys: [["^o", OpenAndShowPath]]})
	Add({id: "Strikethrough", group: "Functions in MS Word", label: "Strikethrough text", iniKey: "Strikethrough Text",
		help: "Strike selected text through, by pressing {Ctrl} + {Shift} + x.",
		context: InWord, hotkeys: [["^+x", WithWord(WordToggleStrikethrough)]]})
	Add({id: "Table", group: "Functions in MS Word", label: "Table", iniKey: "Table",
		help: 'Type "tabela" and press {Tab}: you receive | | |. Press {Enter} and Word makes a table.',
		context: InWord, hotstrings: [[":*:tabela`t", "| | |"]]})

	; ------------------------------------------------ Run . . .
	Add({id: "RunKeePass", group: "Run . . .", label: "KeePass", iniKey: "KeePass",
		help: "Run KeePass 2, by pressing {Ctrl} + {Shift} + k.",
		hotkeys: [["^+k", () => RunProgram("KeePass", [A_ProgramFiles " (x86)\KeePass Password Safe 2\KeePass.exe", A_ProgramFiles "\KeePass Password Safe 2\KeePass.exe"])]]})
	Add({id: "RunWord", group: "Run . . .", label: "MS Word", iniKey: "Microsoft Word",
		help: "Run Microsoft Word, by pressing {Media_Next} → Multimedia keys.",
		hotkeys: [["Media_Next", () => RunProgram("Word", ["WINWORD.EXE"])]]})
	Add({id: "RunPaint", group: "Run . . .", label: "Paint", iniKey: "Paint",
		help: "Run Paint, by pressing {Media_Play_Pause} → Multimedia keys.",
		hotkeys: [["Media_Play_Pause", () => RunProgram("Paint", ["mspaint.exe"])]]})
	Add({id: "RunTotalCommander", group: "Run . . .", label: "Total Commander", iniKey: "Total Commander",
		help: "Run Total Commander, by pressing {Media_Prev} → Multimedia keys.",
		hotkeys: [["Media_Prev", () => RunProgram("TotalCommander", ["C:\Program Files\totalcmd\TOTALCMD64.EXE", "C:\totalcmd\TOTALCMD64.EXE"])]]})
	Add({id: "PrintScreen", group: "Run . . .", label: "Print Screen", iniKey: "Print Screen",
		help: "Take a picture of a part of the screen, by pressing {PrintScreen}.",
		hotkeys: [["PrintScreen", () => Send("#+s")]]})

	return features
}

; ================================================================ CONTEXTS (where hotkeys work)
InWord() => HotIfWinActive("ahk_exe WINWORD.EXE")
NotInWord() => HotIfWinNotActive("ahk_exe WINWORD.EXE")
InPaint() => HotIfWinActive("ahk_class MSPaintApp")
OverTaskbar() => HotIf(IsMouseOverTaskbar)

; HotIf recognizes this condition by the function itself, so it must stay a named function.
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
	text := ClipWait(seconds) ? A_Clipboard : ""
	A_Clipboard := saved
	return text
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
		TrayTip("No links are saved. Click ? next to `"Open tabs in Browser`".", App.name)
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

; Types brackets in pairs. Text selected with the keyboard just before is put inside them.
class BracketWatcher {
	static window := 0	; window with a fresh selection, 0 = none
	static watcher := ""

	static SelectionStarted() {
		this.window := WinExist("A")
		if !this.watcher {
			this.watcher := InputHook("V L0")
			this.watcher.KeyOpt("{All}", "+N")
			this.watcher.KeyOpt("{LShift}{RShift}{LCtrl}{RCtrl}{Left}{Right}{vk25}{vk27}", "-N")	; arrows by name and by code
			this.watcher.OnKeyDown := (*) => this.Forget()	; any other key: the selection is gone
		}
		this.watcher.Start()
	}

	static Forget() {
		this.window := 0
		if this.watcher
			this.watcher.Stop()
	}

	static Type(opening) {
		selected := this.window && this.window = WinExist("A") ? CopySelection() : ""
		this.Forget()
		SendText(StrReplace(WrapInBrackets(opening, selected), "`r"))
		if (selected = "")
			Send("{Left}")
		ShowTip("Parenthesis watcher (" App.name ")")
	}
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
ChangeCase() {
	text := CopySelection()
	if (text = "") {	; nothing selected: take the word at the caret
		Send("^{Left}^+{Right}")
		text := CopySelection()
	}
	if (text = "")
		return
	SendText(StrReplace(NextCase(text), "`r"))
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
RebootPC() => ConfirmPower("Restart the computer now?", 2)
ShutdownPC() => ConfirmPower("Shut down the computer now?", 1 + 8)

ConfirmPower(question, flags) {
	static isAsking := false
	if isAsking	; the hotkey was pressed again while the question is open
		return
	isAsking := true
	answer := MsgBox(question, App.name, "YesNo Icon! Default2 0x1000")	; "No" is the default, always on top
	isAsking := false
	if (answer = "Yes")
		Shutdown(flags)
}

; ================================================================ TRANSPARENCY
StepTransparency(step) {
	if !(window := WinExist("A"))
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

; ================================================================ WORD
; Makes a hotkey action from a function that needs Word: WithWord(F) calls F(word).
WithWord(action) => () => RunInWord(action)

RunInWord(action) {
	try
		action(ComObjActive("Word.Application"))
	catch as e
		ShowTip("Word: " e.Message, 3000)
}

WordToggleApplyStyles(word) {
	if word.TaskPanes.Item(17).Visible	; wdTaskPaneApplyStyles
		word.CommandBars.Item("Apply styles").Visible := false
	else
		word.TaskPanes.Item(17).Visible := true
}

WordDeleteLine(word) {
	word.Selection.HomeKey(5)	; wdLine
	word.Selection.EndKey(5, 1)	; wdLine, wdExtend
	word.Selection.Delete(1, 1)	; wdCharacter
}

WordToggleHidden(word) {
	font := word.Selection.Font
	font.Hidden := font.Hidden = 0 ? -1 : 0
}

WordToggleShowHidden(word) {
	view := word.ActiveWindow.View
	show := view.ShowAll ? 0 : -1
	for name in ["ShowAll", "ShowTabs", "ShowSpaces", "ShowParagraphs", "ShowHyphens", "ShowObjectAnchors", "ShowHiddenText"]
		view.%name% := show
}

WordMoveUp(word) => WordMoveParagraph(word, "MoveUp")
WordMoveDown(word) => WordMoveParagraph(word, "MoveDown")
WordMoveParagraph(word, direction) {
	word.Selection.Paragraphs.Item(1).Range.Select()
	word.Selection.Cut()
	word.Selection.%direction%(5, 1)	; wdLine
	word.Selection.PasteAndFormat(16)	; wdFormatOriginalFormatting
}

WordInsertHyperlink(word) => word.Dialogs.Item(925).Show()	; wdDialogInsertHyperlink

WordToggleStrikethrough(word) {
	font := word.Selection.Font
	font.StrikeThrough := font.StrikeThrough = 0 ? -1 : 0
}

WordShowPath(word) {
	if word.Documents.Count
		word.ActiveWindow.Caption := word.ActiveDocument.FullName
}

; AutoHotkey v2 needs .Item(n) for the lists of Word.
WordDocuments(word) {
	documents := []
	loop word.Documents.Count
		documents.Push(word.Documents.Item(A_Index))
	return documents
}

; The "Open" window appears even if the path cannot be shown.
OpenAndShowPath() {
	RunInWord(WordShowPath)
	Send("^o")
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
