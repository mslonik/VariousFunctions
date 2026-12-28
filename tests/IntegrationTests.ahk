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
for testGroup in [WindowTests, TypingTests, KeyboardTests, TransparencyWindowTests, PaintTests, WordTests, TranslateTests]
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
		BracketWatcher.Forget()
		A_Clipboard := this.saved
		this.gui.Destroy()
	}
	Test_change_case_of_word_at_caret() {
		this.edit.Value := "łódź"
		Send("{End}")
		for expected in ["Łódź", "ŁÓDŹ", "łódź"] {
			ChangeCase(), Sleep(200)
			Assert.Equal(this.edit.Value, expected)
		}
		Assert.Equal(A_Clipboard, "clipboard before", "clipboard")
	}

	Test_change_case_of_selected_lines() {
		this.edit.Value := "one`r`ntwo"
		Send("^a")
		ChangeCase(), Sleep(200)
		Assert.Equal(this.edit.Value, "One`nTwo")
	}

	; The bracket actions are called directly, because other running programs can swallow simulated hotkeys.
	Test_brackets_are_typed_in_pairs() {
		BracketWatcher.Type("("), Send("x"), BracketWatcher.Type("["), Sleep(200)
		Assert.Equal(this.edit.Value, "(x[])")
		Assert.Equal(A_Clipboard, "clipboard before", "clipboard")
	}

	SelectLastWord() {
		Send("{End}^+{Left}"), Sleep(100)
		BracketWatcher.SelectionStarted()
	}

	Test_brackets_wrap_selected_text() {
		this.edit.Value := "say word"
		this.SelectLastWord()
		BracketWatcher.Type("("), Sleep(200)
		Assert.Equal(this.edit.Value, "say (word)")
		Assert.Equal(A_Clipboard, "clipboard before", "clipboard")
	}

	; Whole path from the key to the text. Keys sent this way look physical to AutoHotkey.
	Test_brackets_wrap_selected_text_with_real_hotkeys() {
		for item in GetFeatures()
			if (item.id = "Brackets")
				brackets := item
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
		Assert.Equal(BracketWatcher.window, 0, "any other key ends the selection")
		BracketWatcher.Type("("), Sleep(200)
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

class TransparencyWindowTests {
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
		this.doc.Content.Text := "First line`rSecond line`rThird line"
		this.word.Selection.HomeKey(6)	; start of the document
		this.saved := ClipboardAll()
	}
	Teardown() {
		A_Clipboard := this.saved
		try this.doc.Close(0)
	}
	Text() => RTrim(this.doc.Content.Text, "`r")

	Test_delete_line() {
		WordDeleteLine(this.word)
		Assert.False(InStr(this.Text(), "First"))
		Assert.True(InStr(this.Text(), "Second line"))
	}
	Test_move_line_down_and_up() {
		WordMoveDown(this.word)
		Assert.Equal(this.Text(), "Second line`rFirst line`rThird line")
		this.word.Selection.MoveUp(5, 1)
		WordMoveUp(this.word)
		Assert.Equal(this.Text(), "First line`rSecond line`rThird line")
	}
	Test_hide_text_toggles() {
		this.word.Selection.EndKey(5, 1)
		WordToggleHidden(this.word)
		Assert.Equal(this.word.Selection.Font.Hidden, -1)
		WordToggleHidden(this.word)
		Assert.Equal(this.word.Selection.Font.Hidden, 0)
	}
	Test_strikethrough_toggles() {
		this.word.Selection.EndKey(5, 1)
		WordToggleStrikethrough(this.word)
		Assert.Equal(this.word.Selection.Font.StrikeThrough, -1)
		WordToggleStrikethrough(this.word)
		Assert.Equal(this.word.Selection.Font.StrikeThrough, 0)
	}
	Test_show_hidden_toggles() {
		view := this.word.ActiveWindow.View
		before := view.ShowAll
		WordToggleShowHidden(this.word)
		Assert.False(view.ShowAll = before)
		WordToggleShowHidden(this.word)
		Assert.Equal(view.ShowAll, before)
	}
	Test_path_on_title_bar() {
		WordShowPath(this.word)
		Assert.Equal(this.word.ActiveWindow.Caption, this.doc.FullName)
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
