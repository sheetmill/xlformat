-- Wrapped cells at set widths and the columns AutoFit gives them: one workbook (argument 1, a
-- path inside Excel's container, argument 2 its file name) that capture/wrap_fit.py built, with
-- case k (from 1) in row k and column k + 1 of sheet "fit". Argument 3 holds each case's column
-- width in dialog units, separated by commas; argument 4 is the address of the cases' columns
-- (such as "B:EZ"); argument 5 the cases' cells (such as "B1:DK114"), whose wrap is turned on
-- once the widths are set, or "-" to leave the cells as they are. The workbook is found by its
-- name, never as the active one, and closed without saving, on an error too. Alerts are off while the workbook is open and back on at every exit,
-- errors included. Opens only the workbook it is given; no clipboard.
--
-- Output: four groups separated by ASCII 30, fields by ASCII 31: each row's height after the
-- widths are set, each column's width in units and in points after AutoFit, and each row's
-- height after AutoFit.
on run argv
	set xlPath to item 1 of argv
	set xlName to item 2 of argv
	set AppleScript's text item delimiters to ","
	set xlWidths to text items of (item 3 of argv)
	set AppleScript's text item delimiters to ""
	set xlColumns to item 4 of argv
	set xlCells to item 5 of argv
	set US to ASCII character 31
	set RS to ASCII character 30
	tell application "Microsoft Excel"
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlWb to workbook xlName
			set xlWs to worksheet "fit" of xlWb
			set n to count of xlWidths
			repeat with k from 1 to n
				set column width of column (k + 1) of xlWs to ((item k of xlWidths) as real)
			end repeat
			if xlCells is not "-" then
				set wrap text of range xlCells of xlWs to true
			end if
			set xlRows to {}
			repeat with k from 1 to n
				set end of xlRows to (row height of row k of xlWs) as text
			end repeat
			autofit columns of range xlColumns of xlWs
			set xlUnits to {}
			set xlPoints to {}
			set xlAfter to {}
			repeat with k from 1 to n
				set end of xlUnits to (column width of column (k + 1) of xlWs) as text
				set end of xlPoints to (width of column (k + 1) of xlWs) as text
				set end of xlAfter to (row height of row k of xlWs) as text
			end repeat
			close workbook xlName saving no
			set display alerts to true
		on error xlMessage number xlNumber
			try
				close workbook xlName saving no
			end try
			set display alerts to true
			error xlMessage number xlNumber
		end try
	end tell
	set AppleScript's text item delimiters to US
	set xlText to (xlRows as text) & RS & (xlUnits as text) & RS & (xlPoints as text) & RS & (xlAfter as text)
	set AppleScript's text item delimiters to ""
	return xlText
end run
