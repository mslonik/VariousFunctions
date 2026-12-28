#Requires AutoHotkey v2.0
; Minimal test runner. Every method of a test class whose name starts with "Test" is one test.

class Assert {
	static Equal(actual, expected, note := "") {
		if !(actual == expected)	; case-sensitive
			throw Error((note = "" ? "" : note ": ") "expected [" String(expected) "], got [" String(actual) "]", -1)
	}

	static True(value, note := "expected true") {
		if !value
			throw Error(note, -1)
	}

	static False(value, note := "expected false") {
		if value
			throw Error(note, -1)
	}

	; Checks that fn throws, and that the message contains the given text.
	static Throws(fn, messagePart := "") {
		try
			fn()
		catch as e {
			if (messagePart != "" && !InStr(e.Message, messagePart))
				throw Error("error message [" e.Message "] does not contain [" messagePart "]", -1)
			return
		}
		throw Error("expected an error, none was thrown", -1)
	}
}

class TestRunner {
	; Runs all tests, prints the results and returns the number of failures.
	static Run(testClasses*) {
		OnError((e, *) => (this.Print("ERROR in a hotkey or timer: " e.Message " (line " e.Line ")"), 1))	; print, do not block with a window
		passed := 0, failures := 0
		for testClass in testClasses {
			for name in testClass.Prototype.OwnProps() {
				if (SubStr(name, 1, 4) != "Test")
					continue
				instance := testClass()
				try {
					if HasMethod(instance, "Setup")
						instance.Setup()
					instance.%name%()
					passed++
					this.Print("ok    " testClass.Prototype.__Class "." name)
				} catch as e {
					failures++
					this.Print("FAIL  " testClass.Prototype.__Class "." name " - " e.Message)
				}
				if HasMethod(instance, "Teardown")
					try instance.Teardown()
			}
			if HasMethod(testClass, "Finish")	; once, after the last test of the class
				testClass.Finish()
		}
		this.Print("`n" passed " passed, " failures " failed")
		return failures
	}

	static Print(text) {
		try FileAppend(text "`n", "*", "UTF-8")
	}
}
