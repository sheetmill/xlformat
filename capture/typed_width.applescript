-- Type entries into cells of a workbook capture/typed_width.py built (argument 1, a path inside
-- Excel's container), save it as an xlsx copy (argument 2, inside the container, argument 3 the
-- copy's file name) and close it. From the fourth argument on, three an entry: the sheet, the cell
-- and the text, typed with real keystrokes (System Events) and ended with Return. Before each entry
-- Excel must be the frontmost process, and after it the cell must hold something; otherwise the run
-- stops with an error. Alerts and AutoComplete are off while it runs and as before at every exit,
-- errors included; on an error the workbook is closed without saving. Opens only the workbook it is
-- given; no clipboard.
--
-- Output: the number of entries typed.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlCopyName to item 3 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		set xlComplete to enable autocomplete
		set display alerts to false
		set enable autocomplete to false
		try
			activate
			open workbook workbook file name xlPath
			activate object workbook xlName
		on error xlMessage number xlNumber
			set display alerts to true
			set enable autocomplete to xlComplete
			error xlMessage number xlNumber
		end try
	end tell
	delay 1
	set typed to 0
	set xlSheet to ""
	try
		repeat with k from 4 to ((count of argv) - 2) by 3
			set xlCell to item (k + 1) of argv
			set xlText to item (k + 2) of argv
			tell application "Microsoft Excel"
				if xlSheet is not item k of argv then
					set xlSheet to item k of argv
					activate object worksheet xlSheet of active workbook
				end if
				select range xlCell of active sheet
			end tell
			delay 0.2
			tell application "System Events"
				set xlFront to name of first process whose frontmost is true
				if xlFront is not "Microsoft Excel" then error "the frontmost process is " & xlFront
				keystroke xlText
				delay 0.05
				key code 36
			end tell
			delay 0.4
			tell application "Microsoft Excel" to set xlHeld to formula of range xlCell of active sheet
			if (xlHeld as text) is "" then error xlSheet & "!" & xlCell & " is empty after typing " & xlText
			set typed to typed + 1
		end repeat
		tell application "Microsoft Excel"
			save workbook as active workbook filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
			set enable autocomplete to xlComplete
		end tell
	on error xlMessage number xlNumber
		try
			tell application "System Events"
				set xlFront to name of first process whose frontmost is true
				if xlFront is "Microsoft Excel" then key code 53
			end tell
		end try
		tell application "Microsoft Excel"
			repeat with xlOpen in {xlName, xlCopyName}
				try
					close workbook (xlOpen as text) saving no
				end try
			end repeat
			set display alerts to true
			set enable autocomplete to xlComplete
		end tell
		error xlMessage number xlNumber
	end try
	return typed as text
end run
