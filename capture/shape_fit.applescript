-- Open a workbook capture/shape_fit.py built (argument 1, a path inside Excel's container), set
-- "resize shape to fit text" on every shape of its first sheet, save it as an xlsx copy
-- (argument 2, inside the container, argument 3 the copy's file name) and close it. The workbook
-- is found by its name; the copy is closed without saving again, and on an error whichever of the
-- two is open is closed without saving. Alerts are off while it runs and back on at every exit,
-- errors included. Opens only the workbook it is given; no clipboard.
--
-- Output: the number of shapes fitted.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlCopyName to item 3 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
		on error xlMessage number xlNumber
			set display alerts to true
			error xlMessage number xlNumber
		end try
	end tell
	try
		tell application "Microsoft Excel"
			set xlShapes to every shape of worksheet 1 of xlWb
			repeat with xlShape in xlShapes
				set wordart auto size of shape text frame of xlShape to shape to fit text
			end repeat
			set xlCount to count of xlShapes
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
	return xlCount as text
end run
