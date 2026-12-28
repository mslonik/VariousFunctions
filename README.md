# **VariousFunctions**
Collection of small AutoHotkey functions. Configurable on/off.

> :bulb: **Tip:** Press *Win + Ctrl + V* to show the window. Press it again, or *Esc*, to hide it.

![Main window](images/main-window.png)

___

## Requirements
- Windows 10 or later
- [AutoHotkey](https://www.autohotkey.com/) v2.0 or later, installed. It is not needed for the executable, see [below](#how-to-make-an-executable-exe).

Some functions also need their program: Microsoft Word, Paint, KeePass 2, Total Commander or a browser.

The old version for AutoHotkey 1.1 is in the branch [ahk-v1](https://github.com/mslonik/VariousFunctions/tree/ahk-v1).

## How to start
1. Download this repository (*Code*, *Download ZIP*) and unpack it, or clone it.
2. Double-click `VariousFunctions.ahk`. Its icon appears in the system tray.
3. Press *Win + Ctrl + V* and choose your functions.

___

## Description of functions
Click a name to see its description. The same texts appear after a click on the ⓘ buttons in the program.

<!-- descriptions: start, made by tools\UpdateReadme.ahk -->

### General

<table>
<tr><td width="1000"><details><summary><b>Automate Paint</b></summary>

In Paint (Polish or English):  
F2: rotate image right  
F3: resize image to 800 px  
F4: choose red rectangle  
F5: save as  
F6: crop to selection  
?: show these shortcuts

</details></td></tr>
<tr><td width="1000"><details><summary><b>Browser tab switcher</b></summary>

Switch tabs in the browser (and in Total Commander), by pressing Xbutton1 and Xbutton2.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Open tabs in Browser</b></summary>

Opens up to 10 saved links in Chrome, Edge or Firefox, when this function is switched on and at every start of the program. Click ⓘ to choose the browser and type the links.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Parenthesis watcher</b></summary>

After pressing { \[ ( " or ' the closing sign } ] ) " or ' also appears and the caret stays between them. Right after a letter ' stays single, as in don't.

To put existing text in brackets, select it with Shift + arrows (also with Ctrl, Home, End) and press the opening sign.

</details></td></tr>
<tr><td width="1000"><details><summary><b>US keyboard</b></summary>

On: English (US) keyboard. Off: Polish programmer keyboard (AltGr + key to get diacritic).

A message shows which keyboard was active before and which one is active now.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Right-click context menu</b></summary>

Redirects AltGr -> context menu  
(only in English keyboard layout).

</details></td></tr>
<tr><td width="1000"><details><summary><b>Volume Up and Down</b></summary>

Turn the volume up and down, by moving the mouse wheel over the taskbar.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Capslock beep</b></summary>

A high beep when Capslock is switched on, a low beep when it is switched off.

Windows has a similar function: Settings, Ease of Access, Keyboard, Use Toggle Keys. Switch it off there, otherwise you will hear both.

There is no beep when the Capslock key changes the size of letters (section Capitalization switcher), because it does not switch Capslock then.

</details></td></tr>
</table>

### Capitalization switcher

<table>
<tr><td width="1000"><details><summary><b>Capslock</b></summary>

Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.

1st press: ALL CAPITALS, Good morning -> GOOD MORNING  
2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning  
3rd press: small letters, Good Morning -> good morning  
Next press: from the beginning. A press that would change nothing is skipped.

The text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.

Key: Capslock. It does not switch capital letters on while this function is active.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Shift + F3</b></summary>

Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.

1st press: ALL CAPITALS, Good morning -> GOOD MORNING  
2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning  
3rd press: small letters, Good Morning -> good morning  
Next press: from the beginning. A press that would change nothing is skipped.

The text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.

Key: Shift + F3.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Tab (after selecting)</b></summary>

Changes the size of letters in the selected text. If nothing is selected, it changes the word just before the cursor.

1st press: ALL CAPITALS, Good morning -> GOOD MORNING  
2nd press: Capital At The Beginning Of Each Word, GOOD MORNING -> Good Morning  
3rd press: small letters, Good Morning -> good morning  
Next press: from the beginning. A press that would change nothing is skipped.

The text stays selected, so you can press the key again. It does not work in Word, which has its own Shift + F3.

Key: Tab, but only right after you select text with Shift + arrows (also with Ctrl, Home, End). Otherwise it is a normal Tab.

</details></td></tr>
</table>

### Foot switch

<table>
<tr><td width="1000"><details><summary><b>F13</b></summary>

Switch windows in the taskbar, by pressing F13.

</details></td></tr>
<tr><td width="1000"><details><summary><b>F14</b></summary>

Immediately resets the hotstring recognizer, by pressing F14.

</details></td></tr>
<tr><td width="1000"><details><summary><b>F15</b></summary>

Make a beep sound, by pressing F15.

</details></td></tr>
</table>

### Google translate

<table>
<tr><td width="1000"><details><summary><b>English → Polish</b></summary>

Translate from English to Polish, by selecting text and pressing Win + Ctrl + t.

The selected text is sent to Google.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Polish → English</b></summary>

Translate from Polish to English, by selecting text and pressing Win + t.

The selected text is sent to Google.

</details></td></tr>
</table>

### Power PC shortcuts

<table>
<tr><td width="1000"><details><summary><b>Suspend (Ctrl + Shift + F1)</b></summary>

Suspend, by pressing Ctrl + Shift + F1. You will be asked to confirm.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Reboot (Ctrl + Shift + F2)</b></summary>

Reboot, by pressing Ctrl + Volume Up or Ctrl + Shift + F2. You will be asked to confirm.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Shutdown (Ctrl + Shift + F3)</b></summary>

Shut down, by pressing Ctrl + Volume Mute or Ctrl + Shift + F3. You will be asked to confirm.

</details></td></tr>
</table>

### MS Word functions

<table>
<tr><td width="1000"><details><summary><b>Autosave</b></summary>

Every 10 minutes saves the open Word documents and copies the changed ones to the backup folder. The folder is AutosaveFolder in section \[Paths] of the settings file, by default C:\\temp1\\KopiaZapasowaPlikowWord.

</details></td></tr>
</table>

### Run . . .

<table>
<tr><td width="1000"><details><summary><b>KeePass</b></summary>

Run KeePass 2, by pressing Ctrl + Shift + k.

</details></td></tr>
<tr><td width="1000"><details><summary><b>MS Word</b></summary>

Run Microsoft Word, by pressing Media\_Next → Multimedia keys.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Paint</b></summary>

Run Paint, by pressing Media\_Play\_Pause → Multimedia keys.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Total Commander</b></summary>

Run Total Commander, by pressing Media\_Prev → Multimedia keys.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Print Screen</b></summary>

Take a picture of a part of the screen, by pressing PrintScreen.

</details></td></tr>
</table>

### Window modifiers

<table>
<tr><td width="1000"><details><summary><b>Switcher</b></summary>

Switches between windows by pressing Left Win key and Left Alt key, then you can move between windows by using ← → ↑ ↓

</details></td></tr>
<tr><td width="1000"><details><summary><b>Always on top</b></summary>

Toggle window parameter always on top, by pressing Ctrl + Win + F8.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Transparency switcher: mouse</b></summary>

Change transparency of the window under the mouse cursor in steps of 10 %, by moving the mouse wheel and holding Ctrl + Win.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Transparency switcher: keys</b></summary>

Toggle half transparency of the window, by pressing Ctrl + Win + F9.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Autoclick left mouse button</b></summary>

Left click 3 seconds after the mouse pointer stops. One click for every stop.

A click or a key pressed during this time cancels it.

</details></td></tr>
<tr><td width="1000"><details><summary><b>Autoclick right mouse button</b></summary>

Right click 1 second after the mouse pointer stops. One click for every stop.

A click or a key pressed during this time cancels it. It does not click on an open menu.

Together with Autoclick left mouse button: the right click comes first and cancels the left one. When a menu is open, only the left button clicks, so you can choose a command.

</details></td></tr>
</table>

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

## How to make an executable (.exe)
The executable is one file. It works without AutoHotkey and without the other files of this repository.

1. Open *AutoHotkey Dash* from the Start menu and click *Compile*. If the compiler Ahk2Exe is not installed yet, AutoHotkey offers to download it.
2. *Source*: choose `VariousFunctions.ahk`.
3. *Base File*: choose version 2.0 or later, `AutoHotkey64.exe` (U64).
4. Leave the icon empty, the script sets it by itself.
5. Click *Convert*. `VariousFunctions.exe` appears next to the script.

The same from the command line, in the folder of the script:

```
"C:\Program Files\AutoHotkey\Compiler\Ahk2Exe.exe" /in VariousFunctions.ahk /base "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe"
```

If Windows blocks writing in this folder (Controlled Folder Access), add for example `/out "%TEMP%\VariousFunctions.exe"`.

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
