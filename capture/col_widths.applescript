-- Set column widths in Column Width dialog units and save a copy: one workbook (argument 1, a
-- path inside Excel's container, argument 2 its file name) that capture/col_widths.py built.
-- Argument 3 is the copy's path (inside the container), argument 4 the widths, one a column from
-- column B, separated by commas, argument 5 the copy's file name, the workbook's name once
-- saved. The workbook is found by its name, never as the active one; the copy is saved as an
-- xlsx and closed without saving again, and on an error whichever of the two is open is closed
-- without saving. Alerts are off while the workbook is open and back on at every exit, errors
-- included. Opens only the workbook it is given; no clipboard.
--
-- Output: fields separated by ASCII 31: each column's width as Excel reads it back, in units.
on run argv
	set xlPath to item 1 of argv
	set xlName to item 2 of argv
	set xlCopy to item 3 of argv
	set xlCopyName to item 5 of argv
	set AppleScript's text item delimiters to ","
	set xlWidths to text items of (item 4 of argv)
	set AppleScript's text item delimiters to ""
	set US to ASCII character 31
	set xlLetters to {"B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO"}
	tell application "Microsoft Excel"
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			set xlWs to worksheet 1 of xlWb
			set xlOut to {}
			repeat with k from 1 to count of xlWidths
				set xlLetter to item k of xlLetters
				set xlRange to range (xlLetter & ":" & xlLetter) of xlWs
				set column width of xlRange to ((item k of xlWidths) as real)
				set end of xlOut to (column width of range (xlLetter & "1") of xlWs) as text
			end repeat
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
	set AppleScript's text item delimiters to US
	set xlText to xlOut as text
	set AppleScript's text item delimiters to ""
	return xlText
end run
