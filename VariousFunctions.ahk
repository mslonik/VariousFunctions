#Requires AutoHotkey v2.0
#SingleInstance Force
; VariousFunctions - entry point. Where to find the code:
;   Lib\Functions.ahk  table of all functions and what they do  <- add new functions here
;   Lib\Gui.ahk        windows
;   Lib\Core.ahk       settings, switching on / off, layout, text logic
;   Lib\UIA.ahk        external library (UI Automation), see UIA-LICENSE.txt
;   tests\RunTests.ahk unit tests
;   tools\UpdateReadme.ahk copies descriptions of functions to README.md

; Each @Ahk2Exe-Let line reads the line directly above it, so keep these pairs together
global AppVersion			:= "2.2.0"
;@Ahk2Exe-Let vAppVersion=%A_PriorLine~U)^(.+"){1}(.+)".*$~$2%
global AppIcon				:= "vh.ico"
;@Ahk2Exe-Let vAppIcon=%A_PriorLine~U)^(.+"){1}(.+)".*$~$2%
;@Ahk2Exe-SetMainIcon  %U_vAppIcon%
;@Ahk2Exe-SetCopyright GNU GPL 3.x
;@Ahk2Exe-SetDescription Advanced tool for various functions management.
;@Ahk2Exe-SetProductName Original script name: %A_ScriptName%
;@Ahk2Exe-Set OriginalScriptlocation, https://github.com/mslonik/VariousFunctions
;@Ahk2Exe-SetCompanyName  http://mslonik.pl
;@Ahk2Exe-SetFileVersion %U_vAppVersion%

#Include Lib\UIA.ahk
#Include Lib\Core.ahk
#Include Lib\Functions.ahk
#Include Lib\Gui.ahk

KeyHistory(500)	; long key history on purpose, for debugging other scripts
Persistent()
Main()

Main() {
	App.version := AppVersion
	; %AppData%, because Windows can block AutoHotkey from writing in Documents (Controlled Folder Access)
	App.settings := Settings(A_AppData "\VariousFunctions\VariousFunctions.ini")
	App.settings.ImportFrom(A_ScriptDir "\VariousFunctions.ini")	; settings of version 1.x
	App.manager := FeatureManager(App.settings)
	for item in GetFeatures()
		App.manager.Add(item)

	window := MainWindow(App.manager, GetGroups())
	BuildTrayMenu(window)
	Hotkey("$^#v", (*) => window.ShowOrHide())

	errors := ""
	for message in App.manager.StartEnabled()
		errors .= message "`n"
	if (errors != "")
		MsgBox("These functions could not be started:`n`n" errors, App.name, "Icon!")
}

BuildTrayMenu(window) {
	if !A_IsCompiled
		try TraySetIcon(A_ScriptDir "\" AppIcon)
	A_IconTip := App.name " " App.version
	menuItems := A_TrayMenu
	menuItems.Delete()
	menuItems.Add("Choose functions", (*) => window.Show())
	menuItems.Add("Open settings file", (*) => OpenSettingsFile())
	menuItems.Add()
	menuItems.AddStandard()
	menuItems.Default := "Choose functions"
}

OpenSettingsFile() {
	if FileExist(App.settings.path)
		Run('notepad.exe "' App.settings.path '"')
	else
		MsgBox("There are no saved settings yet.", App.name)
}
