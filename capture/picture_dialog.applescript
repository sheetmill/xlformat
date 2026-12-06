-- Open a workbook capture/picture_anchor.py built (argument 1, a path inside Excel's container),
-- run its "do:" arguments as statements of Excel's AppleScript dictionary on it (sizes, hidden
-- columns and rows), insert a picture for each "pic:CELL|PATH" argument as a person does (the
-- cell selected, Insert > Picture > Place over Cells > Picture from File..., the file dialog's
-- Go to Folder (Command-Shift-G) with the picture's path typed, Return, then Return to insert:
-- the picture at its own size), save it as an xlsx copy (argument 2, inside the container,
-- argument 3 the copy's file name) and close it. Before every key Excel must be the frontmost
-- process, or the script stops. Needs Accessibility for System Events. The workbook is found by
-- its name; the copy is closed without saving again, and on an error Escape is pressed twice and
-- whichever of the two is open is closed without saving. Alerts are off while it runs and back on
-- at every exit, errors included. Opens only the workbook it is given; no clipboard.
--
-- Output: one line per picture: the picture's left position, top, width and height as Excel
-- kept them, separated by spaces.
on checkFront()
	tell application "System Events" to set frontName to name of first process whose frontmost is true
	if frontName is not "Microsoft Excel" then error "stopped: the frontmost process is " & frontName
end checkFront

on sendKeys(theText)
	checkFront()
	tell application "System Events" to keystroke theText
end sendKeys

on sendReturn()
	checkFront()
	tell application "System Events" to key code 36
end sendReturn

on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlCopyName to item 3 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			activate object xlWb
			activate
		on error xlMessage number xlNumber
			set display alerts to true
			error xlMessage number xlNumber
		end try
	end tell
	set out to {}
	try
		repeat with k from 4 to count of argv
			set arg to item k of argv
			if arg starts with "do:" then
				run script ("tell application \"Microsoft Excel\" to " & (text 4 thru -1 of arg))
			else
				set AppleScript's text item delimiters to "|"
				set parts to text items of (text 5 thru -1 of arg)
				set AppleScript's text item delimiters to ""
				set xlCell to item 1 of parts
				set img to item 2 of parts
				tell application "Microsoft Excel"
					activate
					select range xlCell of active sheet
					set nBefore to count of shapes of active sheet
				end tell
				delay 0.5
				checkFront()
				tell application "System Events" to tell process "Microsoft Excel"
					set sub to menu 1 of menu item "Place over Cells" of menu 1 of menu item "Picture" of menu "Insert" of menu bar 1
					click menu item "Picture from File..." of sub
				end tell
				delay 2
				checkFront()
				tell application "System Events" to keystroke "g" using {command down, shift down}
				delay 1
				sendKeys(img)
				delay 1
				sendReturn()
				delay 1
				sendReturn()
				delay 2
				tell application "Microsoft Excel"
					if (count of shapes of active sheet) is not nBefore + 1 then error "no picture inserted at " & xlCell
					set p to shape (nBefore + 1) of active sheet
					set end of out to ((left position of p) as text) & " " & ((top of p) as text) & " " & ((width of p) as text) & " " & ((height of p) as text)
				end tell
			end if
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error xlMessage number xlNumber
		try
			tell application "System Events" to key code 53
			delay 0.5
			tell application "System Events" to key code 53
		end try
		tell application "Microsoft Excel"
			repeat with xlOpen in {xlName, xlCopyName}
				try
					close workbook (xlOpen as text) saving no
				end try
			end repeat
			set display alerts to true
		end tell
		error xlMessage number xlNumber
	end try
	set AppleScript's text item delimiters to linefeed
	set text_out to out as text
	set AppleScript's text item delimiters to ""
	return text_out
end run
