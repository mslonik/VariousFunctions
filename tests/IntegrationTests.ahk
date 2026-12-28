#Requires AutoHotkey v2.0
#SingleInstance Off
#Warn All, StdOut
; Integration tests: use real windows, Paint, Word and the internet.
; Without arguments all groups run. To run only some: IntegrationTests.ahk TypingTests WordTests
; Do not touch the keyboard or mouse while they run. Start them like RunTests.ahk.
; Word and Paint are started as separate instances and closed without saving.

#Include TestFramework.ahk
#Include ..\Lib\UIA.ahk
#Include ..\Lib\Core.ahk
#Include ..\Lib\Functions.ahk
#Include ..\Lib\Gui.ahk

global WORK_DIR := A_Temp "\VariousFunctionsIntegration_" ProcessExist()
App.settings := Settings(WORK_DIR "\test.ini")
testGroups := []
for testGroup in [WindowTests, PowerTests, TypingTests, KeyboardTests, CapsLockTests, AutoclickTests, TransparencyWindowTests, PaintTests, WordTests, TranslateTests]
	if (!A_Args.Length || IsRequested(testGroup.Prototype.__Class))
		testGroups.Push(testGroup)
failed := TestRunner.Run(testGroups*)
try DirDelete(WORK_DIR, true)
ExitApp(failed)

IsRequested(name) {
	for argument in A_Args
		if (argument = name)
			return true
	return false
}

class WindowTests {
	Test_main_window_shows_every_function() {
		manager := FeatureManager(App.settings)
		for item in GetFeatures()
			manager.Add(item)
		window := MainWindow(manager, GetGroups())
		Assert.Equal(window.checkboxes.Count, manager.features.Length)
		window.gui.Destroy()
	}

	; The window was created before the icon was set, so it had the icon of AutoHotkey
	Test_window_has_the_icon_of_the_program() {
		Icon(window, size) => SendMessage(0x7F, size, 0, window)	; WM_GETICON: 0 = title bar, 1 = taskbar
		TraySetIcon("*")
		plain := Gui(), window := MainWindow(FeatureManager(App.settings), GetGroups())
		try {
			for name, size in Map("title bar", 0, "taskbar", 1)
				Assert.True(Icon(window.gui, size) && Icon(window.gui, size) != Icon(plain, size), name " has the default icon")
			Assert.True(InStr(A_IconFile, "vh.ico"), "tray icon")
		} finally
			plain.Destroy(), window.gui.Destroy()
	}

	Test_every_label_fits() {
		manager := FeatureManager(App.settings)
		for item in GetFeatures()
			manager.Add(item)
		window := MainWindow(manager, GetGroups()), tooLong := ""
		for id, checkbox in window.checkboxes {
			SendMessage(0x1601, 0, ideal := Buffer(8, 0), checkbox)	; BCM_GETIDEALSIZE, in pixels of the screen
			WinGetPos(, , &width, , checkbox)
			if (NumGet(ideal, 0, "Int") > width)
				tooLong .= checkbox.Text " (" NumGet(ideal, 0, "Int") " > " width ") "
		}
		window.gui.Destroy()
		Assert.Equal(tooLong, "")
	}

	Test_title_shows_the_shortcut() {
		window := MainWindow(FeatureManager(App.settings), GetGroups())
		Assert.Equal(window.gui.Title, "Various Functions (Win + Ctrl + V, toggle)")
		window.gui.Destroy()
	}

	Test_shortcut_shows_and_hides_the_window() {
		window := MainWindow(FeatureManager(App.settings), GetGroups())
		IsVisible() => DllCall("IsWindowVisible", "Ptr", window.gui.Hwnd)
		window.ShowOrHide()
		Assert.True(IsVisible(), "first press")
		window.ShowOrHide()
		Assert.False(IsVisible(), "second press")
		window.ShowOrHide(), window.gui.Minimize(), window.ShowOrHide()
		Assert.True(IsVisible() && WinGetMinMax(window.gui) != -1, "a minimized window comes back")
		window.gui.Destroy()
	}
}

; Suspend, Reboot and Shutdown. The real actions are replaced, so nothing can happen to the computer.
class PowerTests {
	Setup() {
		this.done := ""
		this.saved := Power.actions
		Power.actions := {Suspend: () => this.done .= "Suspend", Reboot: () => this.done .= "Reboot", Shutdown: () => this.done .= "Shutdown"}
	}
	Teardown() => Power.actions := this.saved

	static YES := 6, NO := 7	; numbers of the buttons in Windows

	; Runs every hotkey action of the function and answers the question. Returns the number of questions.
	Run(id, answer) {
		questions := 0
		Reply() {
			if (box := WinExist("ahk_class #32770 ahk_pid " ProcessExist())) {
				SetTimer(, 0), questions++
				PostMessage(0x111, answer, 0, , box)	; WM_COMMAND
			}
		}
		for item in GetFeatures()
			if (item.id = id)
				for action in item.callbacks {
					SetTimer(Reply, 100)
					action()
					SetTimer(Reply, 0)
				}
		return questions
	}

	Test_no_means_no() {
		for id in ["Suspend", "Reboot", "Shutdown"]
			Assert.True(this.Run(id, PowerTests.NO) > 0, id " did not ask")
		Assert.Equal(this.done, "")
	}
	Test_yes_does_it() {
		this.Run("Suspend", PowerTests.YES)
		Assert.Equal(this.done, "Suspend")
	}
}

; Real keys in a real text field
class TypingTests {
	Setup() {
		this.gui := Gui("+AlwaysOnTop", "VariousFunctions test")
		this.edit := this.gui.Add("Edit", "w400 r5")
		this.gui.Show()
		WinWaitActive(this.gui, , 3)
		this.edit.Focus()
		this.saved := ClipboardAll()
		A_Clipboard := "clipboard before"
	}
	Teardown() {
		SelectionWatcher.Forget()
		A_Clipboard := this.saved
		this.gui.Destroy()
	}
	Test_change_case_of_word_before_cursor() {
		this.edit.Value := "say łódź"
		Send("^{End}")
		for expected in ["say ŁÓDŹ", "say Łódź", "say łódź", "say ŁÓDŹ"] {
			ChangeCase(), Sleep(100)
			Assert.Equal(this.edit.Value, expected, "press " A_Index)
		}
		Assert.Equal(EditGetSelectedText(this.edit), "", "nothing stays selected")
		Assert.Equal(A_Clipboard, "clipboard before", "clipboard")
	}

	Test_change_case_of_selected_text() {
		this.edit.Value := "xx good`r`nmorning"
		Send("^{End}+{Left 12}"), Sleep(100)
		for expected in ["GOOD`r`nMORNING", "Good`r`nMorning", "good`r`nmorning"] {
			ChangeCase(), Sleep(100)
			Assert.Equal(EditGetSelectedText(this.edit), expected, "selected after press " A_Index)
			Assert.Equal(this.edit.Value, "xx " StrReplace(expected, "`r"))
		}
	}

	Test_change_case_with_nothing_to_change() {
		this.edit.Value := "a 123"
		Send("^{End}")
		ChangeCase(), Send("x"), Sleep(100)
		Assert.Equal(this.edit.Value, "a 123x")
	}

	; Tab changes case only right after selecting with Shift + arrows
	Test_tab_key() {
		tab := this.FeatureById("CaseTab")
		tab.Enable()
		try {
			this.edit.Opt("+WantTab"), this.edit.Value := "say dog"
			Send("^{End}")
			this.Press("LControl", "LShift", "Left"), Sleep(100)
			for expected in ["say DOG", "say Dog", "say dog"] {
				this.Press("Tab"), Sleep(900)
				Assert.Equal(this.edit.Value, expected, "press " A_Index)
			}
			this.Press("End"), Sleep(100), this.Press("Tab"), Sleep(300)
			Assert.Equal(this.edit.Value, "say dog`t", "normal Tab")
		} finally
			tab.Disable()
	}

	FeatureById(id) {
		for item in GetFeatures()
			if (item.id = id)
				return item
	}
	; The bracket actions are called directly, because other running programs can swallow simulated hotkeys.
	Test_brackets_are_typed_in_pairs() {
		TypeBrackets("("), Send("x"), TypeBrackets("["), Sleep(200)
		Assert.Equal(this.edit.Value, "(x[])")
		Assert.Equal(A_Clipboard, "clipboard before", "clipboard")
	}

	SelectLastWord() {
		Send("{End}^+{Left}"), Sleep(100)
		SelectionWatcher.Mark()
	}

	Test_brackets_wrap_selected_text() {
		this.edit.Value := "say word"
		this.SelectLastWord()
		TypeBrackets("("), Sleep(200)
		Assert.Equal(this.edit.Value, "say (word)")
		Assert.Equal(A_Clipboard, "clipboard before", "clipboard")
	}

	; Whole path from the key to the text. Keys sent this way look physical to AutoHotkey.
	Test_brackets_wrap_selected_text_with_real_hotkeys() {
		brackets := this.FeatureById("Brackets")
		brackets.Enable()
		try {
			for arrow, expected in Map("Left", "say (word)", "Right", "(say )word") {
				this.edit.Value := "say word"
				Send(arrow = "Left" ? "^{End}" : "^{Home}")
				this.Press("LControl", "LShift", arrow), Sleep(100)
				this.Press("LShift", "9"), Sleep(500)
				Assert.Equal(this.edit.Value, expected)
			}
		} finally
			brackets.Disable()
	}

	; An apostrophe right after a letter is a single sign, elsewhere a pair
	Test_apostrophe() {
		brackets := this.FeatureById("Brackets")
		brackets.Enable()
		try {
			for example in [{keys: ["d", "o", "n", "'", "t"], text: "don't"}, {keys: ["'", "a"], text: "'a'"}, {keys: ["a", "Space", "'"], text: "a ''"}
				, {keys: ["a", "Left", "'"], text: "''a"}, {keys: ["7", "'"], text: "7''"}] {
				this.edit.Value := "", SelectionWatcher.Forget(), LastTyped.Forget()
				for key in example.keys
					this.Press(key), Sleep(60)
				Sleep(200)
				Assert.Equal(this.edit.Value, example.text)
			}
			; selected text is always wrapped
			this.edit.Value := "say word", Send("^{End}")
			this.Press("LControl", "LShift", "Left"), Sleep(100), this.Press("'"), Sleep(400)
			Assert.Equal(this.edit.Value, "say 'word'")
		} finally
			brackets.Disable()
	}

	; Capital letter with either Shift key, and Shift pressed and released before the letter
	Test_apostrophe_after_capital_letter() {
		brackets := this.FeatureById("Brackets")
		brackets.Enable()
		try {
			for name, shift in Map("left", ["LShift", "i"], "right", ["RShift", "i"]) {
				this.edit.Value := "", LastTyped.Forget()
				this.Press(shift*), Sleep(120), this.Press("'"), Sleep(60), this.Press("m"), Sleep(200)
				Assert.Equal(this.edit.Value, "I'm", name " Shift")
			}
			this.edit.Value := "", LastTyped.Forget()
			this.Press("i"), Sleep(60), this.Press("LShift"), Sleep(120), this.Press("'"), Sleep(200)
			Assert.Equal(StrLen(this.edit.Value), 2, "Shift alone does not clear the letter: " this.edit.Value)
		} finally
			brackets.Disable()
	}

	; Holds down all keys in order, then releases them in reverse order.
	Press(keys*) {
		for key in keys
			this.KeyEvent(key, 0)
		loop keys.Length
			this.KeyEvent(keys[keys.Length - A_Index + 1], 2)
	}
	KeyEvent(key, flags) {
		sc := GetKeySC(key)
		DllCall("keybd_event", "UChar", GetKeyVK(key), "UChar", sc & 0xFF, "UInt", flags | (sc & 0x100 ? 1 : 0), "Ptr", 0)
		Sleep(30)
	}

	Test_old_selection_is_not_inserted_again() {
		this.edit.Value := "word"
		this.SelectLastWord()
		Send("{End}"), Sleep(100)
		Assert.Equal(SelectionWatcher.window, 0, "any other key ends the selection")
		TypeBrackets("("), Sleep(200)
		Assert.Equal(this.edit.Value, "word()")
	}
}
; Switches the keyboard of all windows and restores it at the end.
class KeyboardTests {
	Setup() {
		this.start := ActiveKeyboard()
		this.gui := Gui("+AlwaysOnTop", "VariousFunctions test")
		this.gui.Add("Edit", "w200")
		this.other := Gui(, "VariousFunctions test 2")
		this.other.Add("Edit", "w200")
		this.gui.Show(), WinWaitActive(this.gui, , 3)
	}
	Teardown() {
		SwitchKeyboard(this.start & 0xFFFF)
		this.gui.Destroy(), this.other.Destroy()
	}
	; The window in front did not switch, and then it changed the others back
	Test_window_in_front_switches_and_stays_switched() {
		for language in [0x0409, 0x0415, 0x0409] {
			result := SwitchKeyboard(language)
			Assert.Equal(result.after & 0xFFFF, language, "reported")
			Run("notepad.exe", , , &pid)
			WinWaitActive("ahk_pid " pid, , 5), Sleep(200)
			inNewWindow := ActiveKeyboard() & 0xFFFF
			ProcessClose(pid)
			WinActivate(this.gui), WinWaitActive(this.gui, , 3)
			Assert.Equal(inNewWindow, language, "in the next window")
		}
	}
}

; Capslock is switched for a moment and restored.
class CapsLockTests {
	Test_two_different_beeps() {
		played := "", before := GetKeyState("CapsLock", "T"), saved := CapsLockBeep.play
		CapsLockBeep.play := (tone, *) => played .= tone "|"
		for item in GetFeatures()
			if (item.id = "CapsLockBeep")
				beep := item
		try {
			beep.Enable(), Sleep(200)
			SetCapsLockState(!before), Sleep(300), SetCapsLockState(before), Sleep(300)
			on := CapsLockBeep.ON "|", off := CapsLockBeep.OFF "|"
			Assert.Equal(played, before ? off on : on off)
			Assert.False(on = off, "the beeps must be different")
			beep.Disable()
			SetCapsLockState(!before), Sleep(200), SetCapsLockState(before), Sleep(200)
			Assert.Equal(played, before ? off on : on off, "silent when switched off")
		} finally
			beep.Disable(), SetCapsLockState(before), CapsLockBeep.play := saved
	}
}

class AutoclickTests {
	; Times from the table of functions. The detection of clicks and keys is off, because a running copy
	; of the program can click at the same moment, and that would cancel the click.
	Test_left_click_after_three_seconds() => this.WithoutDetection(() => this.Check(this.FromTable("AutoclickLeft"), "Left", 2500, 900))
	Test_right_click_after_one_second() => this.WithoutDetection(() => this.Check(this.FromTable("AutoclickRight"), "Right", 700, 600))
	; With the detection: moving the mouse must not count as a key or a click
	Test_mouse_movement_does_not_cancel() {
		short := Autoclick("Left", 800)
		this.Check({Enable: (*) => short.Start(), Disable: (*) => short.Stop()}, "Left", 500, 600)
	}

	WithoutDetection(test) {
		original := Autoclick.GetOwnPropDesc("IsUserBusy")
		Autoclick.DefineProp("IsUserBusy", {Call: (*) => false})
		try
			test()
		finally
			Autoclick.DefineProp("IsUserBusy", original)
	}
	FromTable(id) {
		for item in GetFeatures()
			if (item.id = id)
				return item
	}

	; No click after the first time, exactly one after the second.
	; Clicks are recorded, not done: a running copy of the program may be clicking too.
	Check(auto, button, early, later) {
		CoordMode("Mouse", "Screen"), MouseGetPos(&oldX, &oldY)
		clicks := "", saved := Autoclick.click
		Autoclick.click := (button) => clicks .= button "|"
		window := Gui("+AlwaysOnTop", "VF autoclick")
		try {
			window.Show("x200 y200 w300 h200"), WinGetPos(&x, &y, , , window)
			auto.Enable(), Sleep(150)
			MouseMove(x + 150, y + 120, 0), Sleep(early)
			Assert.Equal(clicks, "", "too early")
			Sleep(later)
			Assert.Equal(clicks, button "|")
		} finally
			auto.Disable(), Autoclick.click := saved, window.Destroy(), MouseMove(oldX, oldY, 0)
	}
}

class TransparencyWindowTests {
	; The wheel works on the window under the cursor, also when another window is active
	Test_wheel_changes_the_window_under_the_cursor() {
		CoordMode("Mouse", "Screen"), MouseGetPos(&oldX, &oldY)
		target := Gui("+AlwaysOnTop", "VF target"), active := Gui("+AlwaysOnTop", "VF active")
		try {
			target.Show("x100 y100 w200 h150"), active.Show("x500 y100 w200 h150"), WinWaitActive(active, , 3)
			WinGetPos(&x, &y, &w, &h, target)
			MouseMove(x + w // 2, y + h // 2, 0), Sleep(50)
			for item in GetFeatures()
				if (item.id = "TransparencyMouse")
					wheel := item
			wheel.Enable()
			PressKey(key, flags) => DllCall("keybd_event", "UChar", GetKeyVK(key), "UChar", GetKeySC(key) & 0xFF, "UInt", flags | (GetKeySC(key) & 0x100 ? 1 : 0), "Ptr", 0)
			PressKey("LControl", 0), PressKey("LWin", 0), Sleep(50)
			loop 2
				DllCall("mouse_event", "UInt", 0x800, "UInt", 0, "UInt", 0, "Int", -120, "Ptr", 0), Sleep(150)
			PressKey("LWin", 2), PressKey("LControl", 2), Sleep(200)
			wheel.Disable()
			Assert.True(WinActive(active), "the Start menu must not open")
			Assert.Equal(WinGetTransparent(target), 204, "under the cursor")
			Assert.Equal(WinGetTransparent(active), "", "active window")
		} finally
			MouseMove(oldX, oldY, 0), target.Destroy(), active.Destroy()
	}
	Test_each_window_has_its_own_state() {
		first := Gui(, "VF test 1"), second := Gui(, "VF test 2")
		try {
			first.Show("w200 h100"), WinWaitActive(first, , 3)
			ToggleTransparency()
			second.Show("w200 h100"), WinWaitActive(second, , 3)
			ToggleTransparency()
			Assert.Equal(WinGetTransparent(first), 125)
			Assert.Equal(WinGetTransparent(second), 125)
			ToggleTransparency()
			Assert.Equal(WinGetTransparent(second), "")
		} finally
			first.Destroy(), second.Destroy()
	}
}

class PaintTests {
	Setup() {
		Run("mspaint.exe", , , &pid)
		this.pid := pid
		window := WinWait("ahk_class MSPaintApp ahk_pid " pid, , 10)
		WinActivate(window), WinWaitActive(window, , 3), Sleep(1000)
		this.paint := UIA.ElementFromHandle(window)
	}
	Teardown() {
		ProcessClose(this.pid)
		ProcessWaitClose(this.pid, 5)
	}

	ImageSize() {
		for text in this.paint.FindElements({Type: "Text"})
			if RegExMatch(text.Name, "(\d+) × (\d+)", &m)
				return m
		throw Error("image size not found")
	}

	Test_resize_and_rotate() {
		PaintResizeSteps(this.paint), Sleep(500)
		before := this.ImageSize()
		Assert.Equal(before[1], "800", "width")
		PaintRotateSteps(this.paint), Sleep(500)
		after := this.ImageSize()
		Assert.Equal(after[1] "x" after[2], before[2] "x" before[1], "rotated")
	}
	Test_red_rectangle() {
		PaintRedRectangleSteps(this.paint), Sleep(300)
		Assert.False(this.paint.ElementExist({Type: "Edit", Name: "Red:"}), "color window should be closed")
	}
	Test_save_as() {
		PaintSaveAsSteps(this.paint)
		Assert.True(WinWait("ahk_class #32770 ahk_pid " this.pid, , 5), "save window")
	}
	Test_missing_control_is_reported() => Assert.Throws(() => PaintFind(this.paint, "Button", "Nie ma", "No such button"), "No such button")
}

class WordTests {
	static word := ""	; one instance for the whole group, starting Word is slow
	static Finish() => WordTests.word ? WordTests.word.Quit(0) : 0
	Setup() {
		if !WordTests.word
			WordTests.word := ComObject("Word.Application")
		this.word := WordTests.word
		this.doc := this.word.Documents.Add()
	}
	Teardown() {
		try this.doc.Close(0)
	}
	Test_backup_skips_unsaved_document() => Assert.Equal(WordAutosave().BackupAll(WordDocuments(this.word), WORK_DIR), 0)
	Test_backup_of_saved_document() {
		folder := WORK_DIR
		DirCreate(folder)
		this.doc.SaveAs2(folder "\test " A_TickCount ".docx")
		Assert.Equal(WordAutosave().BackupAll(WordDocuments(this.word), folder "\backup"), 1)
	}
}

class TranslateTests {
	Test_english_to_polish() => Assert.Equal(StrLower(GoogleTranslate("dog", "en", "pl").text), "pies")
	Test_polish_sentences() {
		result := GoogleTranslate("Lubię żółwie. Mam dwa koty & psa.", "pl", "en").text
		Assert.True(InStr(result, "turtles") && InStr(result, "&") && InStr(result, "dog"), result)
	}
}
