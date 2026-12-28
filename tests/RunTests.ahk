#Requires AutoHotkey v2.0
#SingleInstance Force
#Warn All, StdOut
; Unit tests. Run from a terminal:
;   "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe" /ErrorStdOut=utf-8 tests\RunTests.ahk | more
; The exit code is the number of failed tests.

#Include TestFramework.ahk
#Include ..\Lib\UIA.ahk
#Include ..\Lib\Core.ahk
#Include ..\Lib\Functions.ahk
#Include ..\Lib\Gui.ahk

ExitApp(TestRunner.Run(
	SettingsTests, FeatureTests, FeatureManagerTests, FeatureTableTests, LayoutTests
	, CaseTests, BracketTests, TranslationTests, BrowserTests, KeyboardTests, MarkdownTests, ToggleWatchTests, RestWatchTests, TransparencyTests, AutosaveTests, PathTests))

; ---------------------------------------------------------------- helpers
class TempDir {
	__New() {
		this.path := A_Temp "\VariousFunctionsTests_" A_TickCount "_" Random(1, 1000000)
		DirCreate(this.path)
	}
	Remove() => DirDelete(this.path, true)
}

; Presses a key so that hotkeys of this script react to it.
PressKey(keys) {
	SendLevel(1)
	SendEvent(keys)
	SendLevel(0)
	Sleep(60)
}

NewFeature(overrides := {}) {
	spec := {id: "Sample", group: "G1", label: "Sample", iniKey: "Sample key", help: "Help"}
	for name, value in overrides.OwnProps()
		spec.%name% := value
	return Feature(spec)
}

; ---------------------------------------------------------------- settings
class SettingsTests {
	Setup() {
		this.dir := TempDir()
		this.settings := Settings(this.dir.path "\sub\test.ini")
	}
	Teardown() => this.dir.Remove()

	Test_missing_flag_is_off() => Assert.False(this.settings.GetFlag("Anything"))

	Test_flag_is_written_and_read_back() {
		this.settings.SetFlag("Volume Up & Down", true)
		Assert.True(this.settings.GetFlag("Volume Up & Down"))
		this.settings.SetFlag("Volume Up & Down", false)
		Assert.False(this.settings.GetFlag("Volume Up & Down"))
	}

	Test_v1_ini_format_is_understood() {
		DirCreate(this.dir.path "\sub")
		FileAppend("[Menu memory]`r`nAltGr=YES`r`nPaint=NO`r`n", this.settings.path, "UTF-16")
		Assert.True(this.settings.GetFlag("AltGr"))
		Assert.False(this.settings.GetFlag("Paint"))
	}

	; v1 showed "ERROR" when a value was missing
	Test_missing_text_gives_default() {
		Assert.Equal(this.settings.GetText("OpenTabs", "Tab1"), "")
		Assert.Equal(this.settings.GetText("Paths", "X", "C:\x"), "C:\x")
	}

	Test_polish_letters_survive() {
		this.settings.SetText("Paths", "Folder", "C:\Zażółć\")
		Assert.Equal(this.settings.GetText("Paths", "Folder"), "C:\Zażółć\")
	}

	Test_old_ini_is_imported_once() {
		old := this.dir.path "\old.ini"
		FileAppend("[Menu memory]`r`nAltGr=YES`r`n", old, "UTF-16")
		Assert.True(this.settings.ImportFrom(old))
		Assert.True(this.settings.GetFlag("AltGr"))
		this.settings.SetFlag("AltGr", false)
		Assert.False(this.settings.ImportFrom(old), "second import must be skipped")
		Assert.False(this.settings.GetFlag("AltGr"))
	}

	Test_import_without_old_file_does_nothing() => Assert.False(this.settings.ImportFrom(this.dir.path "\none.ini"))
}

; ---------------------------------------------------------------- one feature (real hotkeys, on F24)
class FeatureTests {
	Setup() {
		this.count := 0
		this.features := []
	}
	Teardown() {
		for item in this.features
			item.Disable()
	}
	Make(overrides) {
		item := NewFeature(overrides)
		this.features.Push(item)
		return item
	}
	Counter() => () => this.count++

	Test_hotkey_works_only_while_enabled() {
		item := this.Make({hotkeys: [["F24", this.Counter()]]})
		item.Enable(), PressKey("{F24}")
		Assert.Equal(this.count, 1, "enabled")
		item.Disable(), PressKey("{F24}")
		Assert.Equal(this.count, 1, "disabled")
		item.Enable(), PressKey("{F24}")
		Assert.Equal(this.count, 2, "enabled again")
	}

	; Without the keyboard hook a function could trigger itself or another function,
	; and the parenthesis watcher lost the selection (it saw the key before the hotkey ran).
	Test_keys_sent_by_the_program_do_not_trigger_hotkeys() {
		item := this.Make({hotkeys: [["F24", this.Counter()]]})
		item.Enable()
		SendEvent("{F24}"), Sleep(100)
		Assert.Equal(this.count, 0)
	}

	; v1: CapsLock, Shift+F3, Align Left, Delete Line and Hide text could not be switched off
	Test_hotkey_with_context_can_be_switched_off() {
		item := this.Make({hotkeys: [["F24", this.Counter()]], context: () => HotIfWinNotActive("no such window")})
		item.Enable(), PressKey("{F24}")
		Assert.Equal(this.count, 1, "enabled")
		item.Disable(), PressKey("{F24}")
		Assert.Equal(this.count, 1, "disabled")
	}

	; v1: hotkeys enabled after CapsLock did not work in Word
	Test_context_does_not_leak_to_next_feature() {
		first := this.Make({id: "First", hotkeys: [["F23", () => 0]], context: () => HotIfWinActive("no such window")})
		second := this.Make({id: "Second", hotkeys: [["F24", this.Counter()]]})
		first.Enable(), second.Enable(), PressKey("{F24}")
		Assert.Equal(this.count, 1)
	}

	Test_same_key_in_two_contexts() {
		inContext := this.Make({id: "A", hotkeys: [["F24", () => this.count += 10]], context: () => HotIfWinActive("no such window")})
		everywhere := this.Make({id: "B", hotkeys: [["F24", this.Counter()]]})
		inContext.Enable(), everywhere.Enable(), PressKey("{F24}")
		Assert.Equal(this.count, 1)
		inContext.Disable(), PressKey("{F24}")
		Assert.Equal(this.count, 2, "the other feature must stay on")
	}

	Test_onEnable_and_onDisable_run_once() {
		calls := ""
		item := this.Make({onEnable: () => calls .= "+", onDisable: () => calls .= "-"})
		item.Disable(), item.Enable(), item.Enable(), item.Disable(), item.Disable()
		Assert.Equal(calls, "+-")
	}

	Test_failed_enable_leaves_feature_off() {
		item := this.Make({hotkeys: [["F24", this.Counter()], ["NoSuchKey", this.Counter()]]})
		Assert.Throws(() => item.Enable())
		Assert.False(item.enabled)
		PressKey("{F24}")
		Assert.Equal(this.count, 0, "no half-enabled feature")
	}

	Test_required_field_is_checked() => Assert.Throws(() => Feature({id: "X"}), "group")

	Test_misspelled_field_is_reported() => Assert.Throws(() => NewFeature({hotkey: []}), "hotkey")
}

; ---------------------------------------------------------------- all features together
class FeatureManagerTests {
	Setup() {
		this.dir := TempDir()
		this.settings := Settings(this.dir.path "\test.ini")
		this.manager := FeatureManager(this.settings)
		this.log := ""
	}
	Teardown() => this.dir.Remove()
	Make(id, iniKey, extra := {}) {
		spec := {id: id, iniKey: iniKey, onEnable: () => this.log .= "+" id, onDisable: () => this.log .= "-" id}
		for name, value in extra.OwnProps()
			spec.%name% := value
		return NewFeature(spec)
	}

	Test_choice_is_saved_and_restored() {
		this.manager.Add(this.Make("A", "Key A"))
		this.manager.SetEnabled("A", true)
		later := FeatureManager(this.settings)
		later.Add(this.Make("A", "Key A"))
		later.StartEnabled()
		Assert.True(later.Get("A").enabled)
		Assert.Equal(this.log, "+A+A")
	}

	Test_start_does_not_touch_disabled_features() {
		this.manager.Add(this.Make("A", "Key A"))
		this.manager.StartEnabled()
		Assert.Equal(this.log, "")
		Assert.False(FileExist(this.settings.path), "start must not rewrite settings")
	}

	; Lets a function be quiet at startup and show messages only after a click
	Test_functions_know_that_the_program_is_starting() {
		seen := []
		this.manager.Add(this.Make("A", "Key A", {onEnable: () => seen.Push(this.manager.isStarting)}))
		this.settings.SetFlag("Key A", true)
		this.manager.StartEnabled()
		this.manager.SetEnabled("A", false), this.manager.SetEnabled("A", true)
		Assert.True(seen[1])
		Assert.False(seen[2])
	}

	Test_one_broken_feature_does_not_stop_the_others() {
		this.manager.Add(this.Make("Bad", "Key bad", {onEnable: () => ThrowError("boom")}))
		this.manager.Add(this.Make("Good", "Key good"))
		this.settings.SetFlag("Key bad", true), this.settings.SetFlag("Key good", true)
		errors := this.manager.StartEnabled()
		Assert.True(this.manager.Get("Good").enabled)
		Assert.Equal(errors.Length, 1)
		Assert.True(InStr(errors[1], "boom"))
	}

	Test_duplicate_id_is_rejected() {
		this.manager.Add(this.Make("A", "Key A"))
		Assert.Throws(() => this.manager.Add(this.Make("A", "Key B")), "id")
	}

	; A shared key makes two checkboxes follow one setting (v1: Strikethrough)
	Test_duplicate_ini_key_is_rejected() {
		this.manager.Add(this.Make("A", "Key A"))
		Assert.Throws(() => this.manager.Add(this.Make("B", "Key A")), "iniKey")
	}
}

ThrowError(message) {
	throw Error(message)
}

; ---------------------------------------------------------------- the real table of functions
class FeatureTableTests {
	Test_table_is_valid() {
		manager := FeatureManager(Settings(A_Temp "\not_used.ini"))
		for item in GetFeatures()
			manager.Add(item)
		Assert.True(manager.features.Length >= 31, "a function is missing")
	}

	Test_every_group_exists() {
		names := Map()
		for group in GetGroups()
			names[group.name] := true
		for item in GetFeatures()
			Assert.True(names.Has(item.group), item.id " uses unknown group " item.group)
	}

	Test_window_modifiers_group() {
		labels := ""
		for item in GetFeatures()
			if (item.group = "Window modifiers")
				labels .= item.label "|"
		Assert.Equal(labels, "Switcher|Always on top|Transparency switcher: mouse|Transparency switcher: keys|Autoclick left mouse button|Autoclick right mouse button|")
	}

	Test_names_of_groups_and_functions() {
		groups := "", labels := ""
		for group in GetGroups()
			groups .= group.name "|"
		for item in GetFeatures()
			if (item.group = "Power PC shortcuts")
				labels .= item.label "|"
		Assert.True(InStr(groups, "|Power PC shortcuts|MS Word functions|"), groups)
		Assert.Equal(labels, "Suspend (Ctrl + Shift + F1)|Reboot (Ctrl + Shift + F2)|Shutdown (Ctrl + Shift + F3)|")
	}

	; All shortcuts of this group use the same keys
	Test_window_modifiers_use_ctrl_and_win() {
		for item in GetFeatures()
			if (item.group = "Window modifiers" && item.id != "WindowSwitcher" && item.hotkeys.Length) {
				for pair in item.hotkeys
					Assert.Equal(SubStr(pair[1], 1, 2), "^#", item.id)
				Assert.True(InStr(item.help, "Ctrl + Win"), item.id)
			}
	}

	Test_the_key_is_called_Win() {
		for item in GetFeatures()
			Assert.False(RegExMatch(item.help, "\+ Windows|Windows (\+|key\b)"), item.id)	; Windows is the system, Win is the key
	}

	Test_every_function_has_a_description() {
		for item in GetFeatures()
			Assert.True(item.help != "", item.id " has no help")
	}

	Test_key_names_in_descriptions_have_no_brackets() {
		for item in GetFeatures()
			Assert.False(RegExMatch(item.help, "\{[A-Za-z][^{}]*\}", &m), item.id ": " (m ? m[0] : ""))
	}

	; If this fails, run tools\UpdateReadme.ahk
	Test_readme_has_the_same_descriptions() {
		readme := StrReplace(FileRead(A_ScriptDir "\..\README.md", "UTF-8"), "`r")
		Assert.True(InStr(readme, FunctionsAsMarkdown(GetGroups(), GetFeatures()), true), "README.md is out of date")
	}

	Test_every_hotkey_can_be_registered() {
		for item in GetFeatures() {
			try
				item.BindKeys(true)
			catch as e
				throw Error(item.id ": " e.Message)
			finally
				item.BindKeys(false)
		}
	}

	Test_no_hotkey_is_used_twice() {
		seen := Map()
		for item in GetFeatures()
			for pair in item.hotkeys {
				key := NormalizeHotkey(pair[1])
				Assert.False(seen.Has(key), key " used by " item.id " and " (seen.Has(key) ? seen[key] : ""))
				seen[key] := item.id
			}
	}

	Test_v1_settings_keep_working() {
		keys := Map()
		for item in GetFeatures()
			keys[item.iniKey] := true
		for key in ["Always on top", "AutomatePaint", "Browser Win Switcher", "Browser", "Parenthesis"
			, "Set English Keyboard", "AltGr", "Volume Up & Down", "Window Switcher", "Capitalize Capslock"
			, "Capitalize Shift", "F13", "F14", "F15", "ENtoPL", "PLtoEN", "Suspend", "Reboot", "Shutdown"
			, "Transparency", "Autosave", "KeePass", "Microsoft Word", "Paint", "Total Commander", "Print Screen"]
			Assert.True(keys.Has(key), "missing: " key)
	}
}

; Same hotkey written in another order of modifiers gives the same text.
NormalizeHotkey(key) {
	RegExMatch(key, "^([~$*^+!#]*)(.+)$", &m)
	result := ""
	for modifier in ["^", "+", "!", "#"]
		result .= InStr(m[1], modifier) ? modifier : ""
	return result StrLower(m[2])
}

; ---------------------------------------------------------------- window layout
class LayoutTests {
	Test_real_table_has_no_overlaps() {
		layout := ComputeLayout(GetGroups(), GetFeatures())
		boxes := []
		for name, box in layout.groups
			boxes.Push(box)
		for i, a in boxes
			for j, b in boxes
				if (i < j)
					Assert.False(a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h, "groups overlap")
		for item in GetFeatures() {
			row := layout.items[item.id], box := layout.groups[item.group]
			Assert.True(row.y >= box.y && row.y + row.h <= box.y + box.h && row.x >= box.x && row.x + row.w <= box.x + box.w, item.id " outside its group")
		}
	}

	Test_new_function_makes_its_group_taller() {
		groups := [{name: "G1", column: 1}, {name: "G2", column: 1}]
		one := ComputeLayout(groups, [NewFeature(), NewFeature({id: "Z", group: "G2"})])
		two := ComputeLayout(groups, [NewFeature(), NewFeature({id: "New"}), NewFeature({id: "Z", group: "G2"})])
		Assert.True(two.groups["G1"].h > one.groups["G1"].h, "taller")
		Assert.True(two.groups["G2"].y > one.groups["G2"].y, "next group moves down")
		Assert.True(two.height > one.height, "window grows")
	}

	Test_unknown_group_is_reported() => Assert.Throws(() => ComputeLayout([{name: "G1", column: 1}], [NewFeature({group: "Nope"})]), "Nope")
}

; ---------------------------------------------------------------- change case
class CaseTests {
	; Presses the key several times on the same text and checks the result of every press.
	Check(text, expected*) {
		cycle := CaseCycle()
		for result in expected {
			text := cycle.Next(text)
			Assert.Equal(text, result, "press " A_Index)
		}
	}
	Test_word() => this.Check("Dog", "DOG", "Dog", "dog", "DOG")
	Test_sentence() => this.Check("good morning", "GOOD MORNING", "Good Morning", "good morning", "GOOD MORNING")
	Test_mixed_letters() => this.Check("gOOd mORNing", "GOOD MORNING", "Good Morning", "good morning")
	Test_polish_letters() => this.Check("łódź żółw", "ŁÓDŹ ŻÓŁW", "Łódź Żółw", "łódź żółw")
	Test_press_without_effect_is_skipped() => this.Check("DOG", "Dog", "dog", "DOG")
	Test_one_letter() => this.Check("a", "A", "a", "A")
	Test_many_lines() => this.Check("one two`r`nthree", "ONE TWO`r`nTHREE", "One Two`r`nThree", "one two`r`nthree")
	Test_beginning_of_word() => this.Check("don't (dog) biało-czerwony 3rd", "DON'T (DOG) BIAŁO-CZERWONY 3RD", "Don't (Dog) Biało-Czerwony 3rd")
	Test_text_without_letters_is_unchanged() => this.Check("123 - ?", "123 - ?", "123 - ?")

	Test_other_text_starts_from_capitals() {
		cycle := CaseCycle()
		cycle.Next("Dog"), cycle.Next("DOG")
		Assert.Equal(cycle.Next("Cat"), "CAT")
	}
	Test_other_window_starts_from_capitals() {
		cycle := CaseCycle()
		cycle.Next("Dog", 1), cycle.Next("DOG", 1)
		Assert.Equal(cycle.Next("Dog", 2), "DOG")
	}
}
; ---------------------------------------------------------------- brackets
class BracketTests {
	Test_pairs() {
		Assert.Equal(WrapInBrackets("("), "()")
		Assert.Equal(WrapInBrackets("["), "[]")
		Assert.Equal(WrapInBrackets("{"), "{}")
		Assert.Equal(WrapInBrackets('"'), '""')
		Assert.Equal(WrapInBrackets("'"), "''")
	}
	Test_every_pair_has_a_hotkey() {
		for item in GetFeatures()
			if (item.id = "Brackets") {
				keys := ""
				for pair in item.hotkeys
					keys .= pair[1]
				Assert.Equal(keys, "([{`"'")
			}
	}
	Test_selected_text_is_kept_literally() => Assert.Equal(WrapInBrackets("(", "a+b^c!{x}#"), "(a+b^c!{x}#)")
}

; ---------------------------------------------------------------- translation
class TranslationTests {
	Test_uri_encoding() {
		Assert.Equal(UriEncode("a b&c=d+e%"), "a%20b%26c%3Dd%2Be%25")
		Assert.Equal(UriEncode("żółw"), "%C5%BC%C3%B3%C5%82w")
		Assert.Equal(UriEncode(""), "")
	}

	Test_json_values() {
		value := JsonParse('{"a": [1, -2.5, "x\"\\\n\u017c", true, false, null], "b": {}, "c": []}')
		Assert.Equal(value["a"].Length, 6)
		Assert.Equal(value["a"][2], -2.5)
		Assert.Equal(value["a"][3], 'x"\`nż')
		Assert.Equal(value["a"][6], "")
		Assert.Equal(value["c"].Length, 0)
	}

	Test_broken_json_is_reported() {
		Assert.Throws(() => JsonParse("[1, 2"))
		Assert.Throws(() => JsonParse("<html>"))
		Assert.Throws(() => JsonParse("[1] x"))
	}

	Test_sentences_are_joined() {
		result := ParseTranslation('[[["Pierwsze. ","First. ",null,null,1],["Drugie.","Second.",null,null,1]],null,"en"]')
		Assert.Equal(result.text, "Pierwsze. Drugie.")
		Assert.Equal(result.alternatives, "")
	}

	Test_word_alternatives_are_listed() {
		result := ParseTranslation('[[["pies","dog",null,null,10]],[["noun",["pies","psisko"],[],"dog",1],["verb",["tropić"]]],"en"]')
		Assert.Equal(result.text, "pies")
		Assert.Equal(result.alternatives, "noun: pies, psisko`nverb: tropić")
	}

	Test_unexpected_answer_is_reported() => Assert.Throws(() => ParseTranslation('{"error": 1}'))
}

; ---------------------------------------------------------------- open tabs
class BrowserTests {
	Setup() {
		this.dir := TempDir()
		this.settings := Settings(this.dir.path "\test.ini")
	}
	Teardown() => this.dir.Remove()

	Test_chrome_is_the_default() => Assert.Equal(SavedBrowser(this.settings).exe, "chrome.exe")
	Test_every_browser_can_be_saved_and_read_back() {
		for browser in GetBrowsers() {
			SaveBrowser(this.settings, browser.name)
			Assert.Equal(SavedBrowser(this.settings).name, browser.name)
		}
	}
	Test_firefox_is_available() {
		SaveBrowser(this.settings, "Firefox")
		Assert.Equal(SavedBrowser(this.settings).exe, "firefox.exe")
		Assert.Equal(this.settings.GetText("ChooseBrowser", "Chrome"), "0", "other browsers are cleared")
	}
	Test_older_settings_keep_working() {
		this.settings.SetText("ChooseBrowser", "Chrome", 0), this.settings.SetText("ChooseBrowser", "Edge", 1)
		Assert.Equal(SavedBrowser(this.settings).exe, "msedge.exe")
	}
	Test_empty_links_are_skipped() => Assert.Equal(BuildBrowserCommand("chrome.exe", ["https://a.pl", "", "  ", "b.pl"]), 'chrome.exe "https://a.pl" "b.pl"')
	Test_v1_error_values_are_skipped() => Assert.Equal(BuildBrowserCommand("chrome.exe", ["ERROR", "ERROR"]), "")
	Test_no_links_no_command() => Assert.Equal(BuildBrowserCommand("chrome.exe", []), "")
}

; ---------------------------------------------------------------- keyboard
class KeyboardTests {
	Test_message_shows_before_and_now() {
		text := KeyboardMessage("Polish", "English", "English")
		Assert.True(InStr(text, "before: Polish") && InStr(text, "now: English"), text)
		Assert.False(InStr(text, "not"), text)
	}
	Test_message_reports_failure() => Assert.True(InStr(KeyboardMessage("Polish", "Polish", "English"), "could not be changed to English"))
	Test_message_when_nothing_had_to_change() => Assert.True(InStr(KeyboardMessage("English", "English", "English"), "already active"))
	Test_keyboard_names() {
		Assert.True(InStr(KeyboardName(0x04090409), "English"))
		Assert.True(InStr(KeyboardName(0x04150415), "Polish"))
	}
}

; ---------------------------------------------------------------- Capslock beep
class ToggleWatchTests {
	Check(states, expected) {
		watch := ToggleWatch(), result := ""
		for state in states
			result .= watch.Check(state) "|"
		Assert.Equal(result, expected)
	}
	Test_state_at_start_is_silent() => this.Check([1, 1, 1], "|||")
	Test_on_and_off_are_reported_once() => this.Check([0, 1, 1, 1, 0, 0, 0], "||on|||off||")
	; Other scripts switch Capslock off and on for a moment while they type
	Test_short_flash_is_ignored() => this.Check([1, 0, 1, 1, 0, 1], "||||||")
}

; ---------------------------------------------------------------- Autoclick
class RestWatchTests {
	Setup() => this.watch := RestWatch(3000)
	; Checks with the cursor at x for some time, every 100 ms. Returns the number of clicks.
	Stay(x, from, to, isBusy := false) {
		clicks := 0
		while (from <= to)
			clicks += this.watch.Check(x, 0, from, isBusy), from += 100
		return clicks
	}

	Test_no_click_before_the_first_move() => Assert.Equal(this.Stay(10, 0, 9000), 0)
	Test_one_click_after_three_seconds() {
		this.Stay(10, 0, 500)
		Assert.Equal(this.Stay(50, 600, 3500), 0, "too early")
		Assert.Equal(this.Stay(50, 3600, 20000), 1, "exactly one")
	}
	Test_every_stop_gives_a_click() {
		this.Stay(10, 0, 500)
		Assert.Equal(this.Stay(50, 600, 5000) + this.Stay(90, 5100, 9000), 2)
	}
	Test_movement_starts_the_time_again() {
		this.Stay(10, 0, 500), this.Stay(50, 600, 3000)
		Assert.Equal(this.Stay(90, 3100, 6000), 0)
		Assert.Equal(this.Stay(90, 6100, 6100), 1)
	}
	Test_trembling_is_not_movement() {
		this.Stay(10, 0, 500)
		Assert.Equal(this.Stay(50, 600, 2000) + this.Stay(51, 2100, 3700), 1, "still counts")
		Assert.Equal(this.Stay(50, 3800, 9000), 0, "no second click")
	}
	Test_click_or_key_of_the_user_cancels() {
		this.Stay(10, 0, 500), this.Stay(50, 600, 1000), this.Stay(50, 1100, 1100, true)
		Assert.Equal(this.Stay(50, 1200, 9000), 0)
		Assert.Equal(this.Stay(90, 9100, 12100), 1, "works again after the next move")
	}
}

; ---------------------------------------------------------------- README
class MarkdownTests {
	Test_every_function_is_a_collapsed_row_of_a_table() {
		text := FunctionsAsMarkdown([{name: "Empty", column: 1}, {name: "G1", column: 1}], [NewFeature({label: "One", help: "First`nSecond`n`nThird"}), NewFeature({id: "B", label: "A & B", help: "Fourth"})])
		Assert.Equal(text, "### G1`n`n<table>`n"
			. "<tr><td width=`"1000`"><details><summary><b>One</b></summary>`n`nFirst  `nSecond`n`nThird`n`n</details></td></tr>`n"
			. "<tr><td width=`"1000`"><details><summary><b>A &amp; B</b></summary>`n`nFourth`n`n</details></td></tr>`n"
			. "</table>`n`n")
	}
	Test_special_signs_are_kept() {
		text := FunctionsAsMarkdown([{name: "G1", column: 1}], [NewFeature({help: "a * b < c [ ( _"})])
		Assert.True(InStr(text, "a \* b \< c \[ ( \_"), text)
	}
}

; ---------------------------------------------------------------- transparency
class TransparencyTests {
	Test_step_down_from_opaque() => Assert.Equal(NextTransparency("", -10).percent, 90)
	Test_never_fully_invisible() {
		Assert.Equal(NextTransparency(26, -10).percent, 10)
		Assert.True(NextTransparency(0, -10).alpha > 0)
	}
	Test_never_above_opaque() {
		Assert.Equal(NextTransparency(255, 10).percent, 100)
		Assert.Equal(NextTransparency(255, 10).alpha, "Off")
	}
	Test_steps_go_down_and_back_up() {
		alpha := ""
		loop 9
			alpha := NextTransparency(alpha, -10).alpha
		loop 8
			alpha := NextTransparency(alpha, 10).alpha
		Assert.Equal(NextTransparency(alpha, 10).percent, 100)
	}
}

; ---------------------------------------------------------------- autosave
class FakeDocument {
	__New(path, name, readOnly := false) {
		this.Path := path, this.FullName := path = "" ? name : path "\" name, this.ReadOnly := readOnly, this.saves := 0
	}
	Save() => this.saves++
}

class AutosaveTests {
	Setup() {
		this.dir := TempDir()
		this.target := this.dir.path "\backup"
		this.autosave := WordAutosave()
	}
	Teardown() => this.dir.Remove()
	Document(name, content := "text") {
		FileAppend(content, this.dir.path "\" name)
		return FakeDocument(this.dir.path, name)
	}
	CountBackups() {
		count := 0
		loop files this.target "\*.*"
			count++
		return count
	}

	Test_copy_name() => Assert.Equal(BackupFileName("C:\a\My.report.docx", "20260102030405"), "My.report_20260102030405.docx")

	Test_document_is_saved_and_copied() {
		doc := this.Document("a.docx")
		Assert.Equal(this.autosave.BackupAll([doc], this.target), 1)
		Assert.Equal(doc.saves, 1)
		Assert.Equal(this.CountBackups(), 1)
	}

	Test_unchanged_document_is_not_copied_again() {
		doc := this.Document("a.docx")
		this.autosave.BackupAll([doc], this.target)
		Assert.Equal(this.autosave.BackupAll([doc], this.target), 0)
		FileAppend("more", doc.FullName)
		Sleep(1100)	; the copy name contains seconds
		Assert.Equal(this.autosave.BackupAll([doc], this.target), 1)
	}

	; v1 stopped at the first new, never saved document
	Test_new_document_does_not_stop_the_others() {
		Assert.Equal(this.autosave.BackupAll([FakeDocument("", "Document1"), this.Document("b.docx")], this.target), 1)
	}

	Test_read_only_and_online_documents_are_left_alone() {
		readOnly := this.Document("r.docx"), readOnly.ReadOnly := true
		online := FakeDocument("https://x.sharepoint.com", "o.docx")
		Assert.Equal(this.autosave.BackupAll([readOnly, online], this.target), 0)
		Assert.Equal(readOnly.saves + online.saves, 0)
	}

	; v1 saved the documents again every 5 seconds
	Test_wrong_folder_is_reported_before_saving() {
		doc := this.Document("a.docx")
		FileAppend("", this.dir.path "\file")
		Assert.Throws(() => this.autosave.BackupAll([doc], this.dir.path "\file\backup"), "folder")
		Assert.Equal(doc.saves, 0)
	}
}

; ---------------------------------------------------------------- program paths
class PathTests {
	Test_first_existing_path_is_used() => Assert.Equal(FirstExisting(["C:\no\such.exe", A_ComSpec]), A_ComSpec)
	Test_without_existing_path_first_is_used() => Assert.Equal(FirstExisting(["C:\no\1.exe", "C:\no\2.exe"]), "C:\no\1.exe")
}
