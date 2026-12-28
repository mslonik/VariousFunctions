# **VariousFunctions**
Collection of small AutoHotkey functions. Configurable on/off.

Requires [AutoHotkey 2.0](https://www.autohotkey.com/) or later. The last version for AutoHotkey 1.1 is in the Git history (1.2.0).

> :bulb: **Tip:** Open GUI window by pressing *{Shift}+{Win}+v* and close it by *{Esc}.*


___

## Short descriptions for each functions:

### Always on Top
 	Toggle window parameter always on top, by pressing {Ctrl} + {Windows} + {F8}.

### Automate Paint
	Rotate image in Paint App by pressing {F2}, 
	resize image in Paint App by pressing {F3}, 
	choose red rectangle in Paint App by pressing {F4}, 
	"save as" in Paint App by pressing {F5}, 
	crop to selection by pressing {F6}, show these shortcuts by pressing {?}.
	Works with Polish and English Paint of Windows 10.

### Chrome tab switcher
	Switch tabs in Google Chrome Browser, by pressing {Xbutton1} and {Xbutton2}

### Open tabs in Chrome 
	Click "ⓘ" symbol and type up to 10 links in edit controls to open in Chrome, Edge or Firefox. 
	You can edit them at any time from here.

### Parenthesis watcher
	After pressing { [ ( or " the closing sign } ] ) or " also appears and the caret stays between them.
	To put existing text in brackets, select it with {Shift} + arrows (also with {Ctrl}, {Home}, {End}) and press the opening sign.

### US Keyboard Switcher
	Change keyboard settings (from Polish keyboard to English keyboard).
	A message shows which keyboard was active before and which one is active now.

### Right-click context menu
	Redirect AltGr -> context menu (only in English keyboardLayout).

### Volume Up and Down
	Turn the volume up and down, by moving a mouse wheel. Works only when a caret is over the system tray.

### Window Switcher 
	Switch between windows by pressing {Left Windows} key and {Left Alt} key,
	then you can move between windows by using ← → ↑ ↓. 

### Capitalization Switcher
	Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.
	Keys: {CAPSLOCK}, {Shift} + {F3} or {Tab}. Each key has its own checkbox.
	{Tab} works only right after selecting text with {Shift} + arrows (also with {Ctrl}, {Home}, {End}). Otherwise it is a normal {Tab}.

		1st press: Good morning -> GOOD MORNING
		2nd press: GOOD MORNING -> Good Morning
		3rd press: Good Morning -> good morning
		Next press: from the beginning. A press that would change nothing is skipped.

	The text stays selected, so you can press the key again.
	It does not work in Word, because Word already has its own {Shift} + {F3}.
### Foot switch 
	- F13 - Switch windows in the system tray, by pressing {F13}.
	- F14 - Immediately reset the hotstring recognizer, by pressing {F14}.
	- F15 - Make a beep sound, by pressing {F15}.

### Translate EN → PL and PL → EN
	- Translate from English to Polish, by selecting text and pressing {Win} + {Ctrl} + t.
	- Translate from Polish to English, by selecting text and pressing {Win} + t.
	- The selected text is sent to Google. The translation is copied to the clipboard only if you confirm.
	
### Power PC 
|Function     |Shortcut                                               |
|:---         |:---                                                   |
|Suspend      |{Ctrl} + {shift} + F1                                  |
|Reboot (asks first)  |{Ctrl} + {Volume Up} or {Ctrl} + {Shift} + {F2}        |
|Shutdown (asks first)|{Ctrl} + {Volume Mute} or {Ctrl} + {Shift} + {F3}      |

### Transparency switcher
	- Mouse - Toggle window tranparency, by moving mouse wheel and pressing {Ctrl}+{Shift}.
	- Key - Toggle window transparency by pressing {Ctr} + {Windows} + {F9}.

### Functions in Microsoft Word
- Autosave - Every 10 minutes saves the open Word documents and copies the changed ones to `C:\temp1\KopiaZapasowaPlikowWord` (see Settings to change it).
### Run...
|Application                                     | Shortcut                                |
| :---                                           | :---                                   |
|KeePass                                         |{Shift} + {Ctrl} + k                     |
|Microsoft Word                                  |{Media_Next} → Multimedia keys           |
|Paint                                           |{Media_Play_Pause} → Multimedia keys     |
|Total Commander                                 |{Media_Prev} → Multimedia keys           |
|[PrintScreen](https://support.microsoft.com/pl-pl/help/4488540/how-to-take-and-annotate-screenshots-on-windows-10)         |{PrintScreen} key             |

___

## Settings
The choices are saved in `%AppData%\VariousFunctions\VariousFunctions.ini` (tray menu: *Open settings file*). At the first start, settings of version 1.x are copied from `VariousFunctions.ini` next to the script.

If a program is installed in another place, add its path in this file. All entries are optional:

```ini
[Paths]
KeePass=C:\Program Files\KeePass Password Safe 2\KeePass.exe
Word=WINWORD.EXE
Paint=mspaint.exe
TotalCommander=C:\totalcmd\TOTALCMD64.EXE
Chrome=chrome.exe
AutosaveFolder=C:\temp1\KopiaZapasowaPlikowWord
```

## For developers
|File                    |Content                                                        |
|:---                    |:---                                                           |
|`VariousFunctions.ahk`  |Start of the program and tray menu                             |
|`Lib\Functions.ahk`     |Table of all functions and what they do                        |
|`Lib\Gui.ahk`           |Windows                                                        |
|`Lib\Core.ahk`          |Settings, switching functions on and off, layout, text logic   |
|`Lib\UIA.ahk`           |External library: [UIA-v2](https://github.com/Descolada/UIA-v2), commit `2846a9b`, MIT licence |
|`tests\`                |Unit tests, integration tests, manual checklist                |

### Adding a function
Everything happens in `Lib\Functions.ahk`. Write the action, then add one entry to `GetFeatures()`:

```autohotkey
Add({id: "PasteDate", group: "General", label: "Paste date", iniKey: "Paste date",
	help: "Type today's date, by pressing {Ctrl} + {Win} + d.",
	hotkeys: [["^#d", () => SendText(FormatTime(, "yyyy-MM-dd"))]]})
```

The checkbox, the ⓘ button, saving the choice and switching the hotkey on and off then work by themselves. All possible fields are described at the top of the file.

### Running the tests
```
"C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe" /ErrorStdOut=utf-8 tests\RunTests.ahk | more
"C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe" /ErrorStdOut=utf-8 tests\IntegrationTests.ahk | more
```
The unit tests take a few seconds. The integration tests open Paint and Word, so leave the keyboard and mouse alone while they run.
