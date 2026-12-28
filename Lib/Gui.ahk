#Requires AutoHotkey v2.0
; All windows of the program. The main window builds itself from GetGroups() and the feature list,
; so a new function needs no change in this file.

; ================================================================ MAIN WINDOW
class MainWindow {
	__New(manager, groups) {
		this.manager := manager
		this.checkboxes := Map()
		layout := ComputeLayout(groups, manager.features)

		SetProgramIcon()	; before the window is created, because a window takes the icon that is set at that moment
		this.gui := Gui(, "Various Functions (Win + Ctrl + V, toggle)")
		this.gui.SetFont("s9", "Segoe UI")
		this.gui.OnEvent("Escape", (*) => this.gui.Hide())
		try this.gui.Add("Picture", "x8 y8 w47 h47", ProgramIcon())
		this.gui.Add("Text", "x64 y24 w300", "CHOOSE YOUR FUNCTIONS")
		this.gui.Add("Button", "x" layout.width - 108 " y16 w100 h32", "About").OnEvent("Click", (*) => ShowAbout())

		for group in groups
			if layout.groups.Has(group.name)
				this.gui.Add("GroupBox", MainWindow.Position(layout.groups[group.name]), group.name)
		for item in manager.features
			this.AddRow(item, layout.items[item.id])
		this.size := "w" layout.width " h" layout.height
	}

	static Position(box) => "x" box.x " y" box.y " w" box.w " h" box.h

	AddRow(item, row) {
		checkbox := this.gui.Add("CheckBox", MainWindow.Position({x: row.x, y: row.y, w: row.w - 28, h: row.h}), item.label)
		checkbox.OnEvent("Click", (*) => this.Toggle(item))
		this.checkboxes[item.id] := checkbox
		button := this.gui.Add("Button", MainWindow.Position({x: row.x + row.w - 24, y: row.y, w: 24, h: row.h}), "ⓘ")
		button.OnEvent("Click", (*) => item.configure ? item.configure.Call() : MsgBox(item.help, item.label, "Owner" this.gui.Hwnd))
	}

	Toggle(item) {
		checkbox := this.checkboxes[item.id]
		try
			this.manager.SetEnabled(item.id, checkbox.Value)
		catch as e
			MsgBox(item.label ":`n" e.Message, App.name, "Icon!")
		checkbox.Value := item.enabled
	}

	; For the keyboard shortcut: the same keys show and hide the window.
	ShowOrHide() {
		isVisible := DllCall("IsWindowVisible", "Ptr", this.gui.Hwnd) && !DllCall("IsIconic", "Ptr", this.gui.Hwnd)
		if isVisible
			this.gui.Hide()
		else
			this.Show()
	}

	Show() {
		for item in this.manager.features
			this.checkboxes[item.id].Value := item.enabled
		this.gui.Show(this.size)
	}
}

; The executable contains the icon, the script has it in a file.
ProgramIcon() {
	if A_IsCompiled
		return A_ScriptFullPath
	SplitPath(A_LineFile, , &lib)
	return lib "\..\vh.ico"
}

; Icon in the tray, on title bars and on the taskbar
SetProgramIcon() {
	if !A_IsCompiled	; the executable uses its own icon
		try TraySetIcon(ProgramIcon())
}

ShowAbout() => MsgBox("Authors:`nMaciej Słojewski, Hanna Ziętak, Jakub Masiak, Kasandra Krajewska`n`nInterface Author:`nKasandra Krajewska`n`nVersion: " App.version, App.name)

; ================================================================ OPEN TABS: BROWSER AND LINKS
ShowOpenTabsWindow() {
	static window := ""
	if window {
		window.Show()
		return
	}
	window := Gui(, "Open tabs in Browser")
	window.SetFont("s9", "Segoe UI")
	window.OnEvent("Escape", (*) => window.Hide())
	saved := SavedBrowser(App.settings).name
	dots := Map()
	for browser in GetBrowsers()
		dots[browser.name] := window.Add("Radio", (A_Index = 1 ? "x8 y12" : "x+20 yp") (browser.name = saved ? " Checked" : ""), browser.name)
	window.Add("Text", "x8 y40", 'Type up to 10 links and click "Save".')
	edits := []
	loop 10 {
		link := App.settings.GetText("OpenTabs", "Tab" A_Index)
		edits.Push(window.Add("Edit", "x8 y" (32 + A_Index * 32) " w302 h21", link = "ERROR" ? "" : link))
	}
	window.Add("Button", "x230 y390 w80 h23 Default", "&Save").OnEvent("Click", (*) => Save())
	window.Show("w318 h421")

	Save() {
		try {
			for name, dot in dots
				if dot.Value
					SaveBrowser(App.settings, name)
			for i, field in edits
				App.settings.SetText("OpenTabs", "Tab" i, field.Value)
			window.Hide()
		} catch as e
			MsgBox("The settings were not saved:`n" e.Message, App.name, "Icon!")
	}
}

; ================================================================ PAINT SHORTCUTS
ShowPaintHelp() {
	static window := ""
	if !window {
		window := Gui("+AlwaysOnTop", "Shortcuts hints for MS Paint")
		window.SetFont("s11", "Arial")
		window.OnEvent("Escape", (*) => window.Hide())
		for line in ["F2: Right image rotation", "F3: Change image size to 800 px", "F4: Choose red rectangle", "F5: Save as", "F6: Crop to selection"]
			window.Add("Text", , line)
	}
	window.Show("w350")
}
