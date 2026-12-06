-- Open a workbook capture/picture_anchor.py built (argument 1, a path inside Excel's container),
-- run its "do:" arguments as statements of Excel's AppleScript dictionary on it (sizes, hidden
-- columns and rows), insert a picture (argument 4, a path inside the container) for each "pic:"
-- argument ("pic:CELL|DX|DY|WIDTH|HEIGHT", points), save it as an xlsx copy (argument 2, inside
-- the container, argument 3 the copy's file name) and close it. Each picture is made embedded at
-- the cell's left position plus DX and its top plus DY; its aspect ratio is unlocked and its
-- width and height set. The workbook is found by its name and made the active one; the copy is
-- closed without saving again, and on an error whichever of the two is open is closed without
-- saving. Alerts are off while it runs and back on at every exit, errors included. Opens only
-- the workbook it is given; no clipboard.
--
-- Output: one line per picture: the cell's left position and top, then the picture's left
-- position, top, width and height as Excel kept them, separated by spaces.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlCopyName to item 3 of argv
	set img to item 4 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			activate object xlWb
		on error xlMessage number xlNumber
			set display alerts to true
			error xlMessage number xlNumber
		end try
	end tell
	set out to {}
	try
		repeat with k from 5 to count of argv
			set arg to item k of argv
			if arg starts with "do:" then
				run script ("tell application \"Microsoft Excel\" to " & (text 4 thru -1 of arg))
			else
				set AppleScript's text item delimiters to "|"
				set parts to text items of (text 5 thru -1 of arg)
				set AppleScript's text item delimiters to ""
				set xlCell to item 1 of parts
				set dx to (item 2 of parts) as real
				set dy to (item 3 of parts) as real
				set w to (item 4 of parts) as real
				set h to (item 5 of parts) as real
				tell application "Microsoft Excel"
					set c to range xlCell of active sheet
					set cl to left position of c
					set ct to top of c
					set p to make new picture at active sheet with properties {file name:img, link to file:false, save with document:true, left position:(cl + dx), top:(ct + dy)}
					set lock aspect ratio of p to false
					set width of p to w
					set height of p to h
					set end of out to (cl as text) & " " & (ct as text) & " " & ((left position of p) as text) & " " & ((top of p) as text) & " " & ((width of p) as text) & " " & ((height of p) as text)
				end tell
			end if
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error xlMessage number xlNumber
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
