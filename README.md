# **VariousFunctions**
Collection of small AutoHotkey functions. Configurable on/off.

Requires [AutoHotkey 2.0](https://www.autohotkey.com/) or later. The last version for AutoHotkey 1.1 is in the Git history (1.2.0).

> :bulb: **Tip:** Press *Win + Ctrl + V* to show the window. Press it again, or *Esc*, to hide it.

![Main window](images/main-window.png)


___

## Description of functions
The same texts appear after a click on the ⓘ buttons.

<!-- descriptions: start, made by tools\UpdateReadme.ahk -->

### General

#### Automate Paint
In Paint (Polish or English):  
F2: rotate image right  
F3: resize image to 800 px  
F4: choose red rectangle  
F5: save as  
F6: crop to selection  
?: show these shortcuts

#### Browser tab switcher
Switch tabs in the browser (and in Total Commander), by pressing Xbutton1 and Xbutton2.

#### Open tabs in Browser
Opens up to 10 saved links in Chrome, Edge or Firefox, when this function is switched on and at every start of the program. Click ⓘ to choose the browser and type the links.

#### Parenthesis watcher
After pressing { \[ ( " or ' the closing sign } ] ) " or ' also appears and the caret stays between them. Right after a letter ' stays single, as in don't.

To put existing text in brackets, select it with Shift + arrows (also with Ctrl, Home, End) and press the opening sign.

#### US keyboard
On: English (US) keyboard. Off: Polish programmer keyboard (AltGr + key to get diacritic).

A message shows which keyboard was active before and which one is active now.

#### Right-click context menu
Redirects AltGr -> context menu  
(only in English keyboard layout).

#### Volume Up and Down
Turn the volume up and down, by moving the mouse wheel over the taskbar.

### Capitalization switcher

#### Capslock
Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.

1st press: ALL CAPITALS, Good morning -> GOOD MORNING  
2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning  
3rd press: small letters, Good Morning -> good morning  
Next press: from the beginning. A press that would change nothing is skipped.

The text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.

Key: Capslock. It does not switch capital letters on while this function is active.

#### Shift + F3
Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.

1st press: ALL CAPITALS, Good morning -> GOOD MORNING  
2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning  
3rd press: small letters, Good Morning -> good morning  
Next press: from the beginning. A press that would change nothing is skipped.

The text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.

Key: Shift + F3.

#### Tab (after selecting)
Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.

1st press: ALL CAPITALS, Good morning -> GOOD MORNING  
2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning  
3rd press: small letters, Good Morning -> good morning  
Next press: from the beginning. A press that would change nothing is skipped.

The text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.

Key: Tab, but only right after you select text with Shift + arrows (also with Ctrl, Home, End). Otherwise it is a normal Tab.

### Foot switch

#### F13
Switch windows in the taskbar, by pressing F13.

#### F14
Immediately resets the hotstring recognizer, by pressing F14.

#### F15
Make a beep sound, by pressing F15.

### Google translate

#### English → Polish
Translate from English to Polish, by selecting text and pressing Win + Ctrl + t.

The selected text is sent to Google.

#### Polish → English
Translate from Polish to English, by selecting text and pressing Win + t.

The selected text is sent to Google.

### Power PC shortcuts

#### Suspend (Ctrl + Shift + F1)
Suspend, by pressing Ctrl + Shift + F1. You will be asked to confirm.

#### Reboot (Ctrl + Shift + F2)
Reboot, by pressing Ctrl + Volume Up or Ctrl + Shift + F2. You will be asked to confirm.

#### Shutdown (Ctrl + Shift + F3)
Shut down, by pressing Ctrl + Volume Mute or Ctrl + Shift + F3. You will be asked to confirm.

### MS Word functions

#### Autosave
Every 10 minutes saves the open Word documents and copies the changed ones to the backup folder. The folder is AutosaveFolder in section \[Paths] of the settings file, by default C:\\temp1\\KopiaZapasowaPlikowWord.

### Run . . .

#### KeePass
Run KeePass 2, by pressing Ctrl + Shift + k.

#### MS Word
Run Microsoft Word, by pressing Media\_Next → Multimedia keys.

#### Paint
Run Paint, by pressing Media\_Play\_Pause → Multimedia keys.

#### Total Commander
Run Total Commander, by pressing Media\_Prev → Multimedia keys.

#### Print Screen
Take a picture of a part of the screen, by pressing PrintScreen.

### Window modifiers

#### Switcher
Switches between windows by pressing Left Win key and Left Alt key, then you can move between windows by using ← → ↑ ↓

#### Always on top
Toggle window parameter always on top, by pressing Ctrl + Win + F8.

#### Transparency switcher: mouse
Change transparency of the window under the mouse cursor in steps of 10 %, by moving the mouse wheel and holding Ctrl + Win.

#### Transparency switcher: keys
Toggle half transparency of the window, by pressing Ctrl + Win + F9.

<!-- descriptions: end -->

Example of a description window:

![Description of the Tab key](images/description.png)

Browser and links of *Open tabs in Browser*:

![Open tabs in Browser](images/open-tabs.png)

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
|`tools\UpdateReadme.ahk`|Copies the descriptions of functions to this file              |

### Adding a function
Everything happens in `Lib\Functions.ahk`. Write the action, then add one entry to `GetFeatures()`:

```autohotkey
Add({id: "PasteDate", group: "General", label: "Paste date", iniKey: "Paste date",
	help: "Type today's date, by pressing Ctrl + Win + d.",
	hotkeys: [["^#d", () => SendText(FormatTime(, "yyyy-MM-dd"))]]})
```

The checkbox, the ⓘ button, saving the choice and switching the hotkey on and off then work by themselves. All possible fields are described at the top of the file. At the end run `tools\UpdateReadme.ahk`, which copies the new description to this README.

### Running the tests
```
"C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe" /ErrorStdOut=utf-8 tests\RunTests.ahk | more
"C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe" /ErrorStdOut=utf-8 tests\IntegrationTests.ahk | more
```
The unit tests take a few seconds. The integration tests open Paint and Word, so leave the keyboard and mouse alone while they run.
