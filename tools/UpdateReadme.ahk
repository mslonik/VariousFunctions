#Requires AutoHotkey v2.0
#SingleInstance Force
; Copies the descriptions of all functions (the same as under the ⓘ buttons) to README.md.
; Optional argument: another file to write, README.md is then not changed.

#Include ..\Lib\UIA.ahk
#Include ..\Lib\Core.ahk
#Include ..\Lib\Functions.ahk
#Include ..\Lib\Gui.ahk

START_MARK := "<!-- descriptions: start, made by tools\UpdateReadme.ahk -->`n"
END_MARK := "<!-- descriptions: end -->"

readme := A_ScriptDir "\..\README.md"
target := A_Args.Length ? A_Args[1] : readme
text := StrReplace(FileRead(readme, "UTF-8"), "`r")
from := InStr(text, START_MARK), to := InStr(text, END_MARK)
if !(from && to) {
	MsgBox("The marks around the descriptions are missing in README.md.", , "Icon!")
	ExitApp(1)
}
text := SubStr(text, 1, from + StrLen(START_MARK) - 1) "`n" FunctionsAsMarkdown(GetGroups(), GetFeatures()) SubStr(text, to)
try {
	output := FileOpen(target, "w `n", "UTF-8-RAW")
	output.Write(text)
	output.Close()
} catch {
	; for example Controlled Folder Access in Windows
	A_Clipboard := text
	MsgBox("Windows does not let AutoHotkey write to README.md.`n`nThe new content is in the clipboard: open README.md, select all and paste.", , "Icon!")
	ExitApp(1)
}