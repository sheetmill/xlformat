-- Open a workbook capture/row_fit.py built, turn wrap on in sheet wrap_set and save a copy.
-- Argument 1 is the workbook's path (inside Excel's container), argument 2 its file name,
-- argument 3 the copy's path (inside the container), argument 4 the copy's file name, the
-- workbook's name once saved, and argument 5 the range of wrap_set whose wrap is turned on, or
-- "-" for a workbook without that sheet.
-- The workbook is found by its name, never as the active one; the copy is saved as an xlsx and
-- closed without saving again, and on an error whichever of the two is open is closed without
-- saving. Alerts are off while the workbook is open and back on at every exit, errors included.
-- Opens only the workbook it is given; no clipboard.
--
-- Output: the copy's name.
on run argv
	set xlPath to item 1 of argv
	set xlName to item 2 of argv
	set xlCopy to item 3 of argv
	set xlCopyName to item 4 of argv
	set xlRange to item 5 of argv
	tell application "Microsoft Excel"
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			if xlRange is not "-" then
				set xlWs to worksheet "wrap_set" of xlWb
				set wrap text of range xlRange of xlWs to true
			end if
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		on error xlMessage number xlNumber
			repeat with xlOpen in {xlName, xlCopyName}
				try
					close workbook (xlOpen as text) saving no
				end try
			end repeat
			set display alerts to true
			error xlMessage number xlNumber
		end try
	end tell
	return xlCopyName
end run
