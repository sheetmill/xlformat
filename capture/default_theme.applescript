-- Make a new workbook in Excel, try to draw a text box holding "AVATAR WAVY" on its first sheet,
-- save the workbook as an xlsx (argument 1, a path inside Excel's container) and close it by the
-- saved copy's name (the made workbook's reference does not survive the save). Alerts
-- are off while it runs and back on at every exit, errors included. Touches only the workbook it
-- makes; no clipboard.
--
-- Output: "ok" and, when the text box could not be made or given text, the reason.
on run argv
	set xlPath to item 1 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlNote to ""
	tell application "Microsoft Excel"
		set display alerts to false
		try
			set xlWb to make new workbook
		on error xlMessage number xlNumber
			set display alerts to true
			error xlMessage number xlNumber
		end try
		try
			set xlBox to make new shape textbox at active sheet of xlWb with properties {left position:20, top:20, width:200, height:60}
			try
				set content of text range of text frame of xlBox to "AVATAR WAVY"
			on error xlMessage
				set xlNote to " text: " & xlMessage
			end try
		on error xlMessage
			set xlNote to " box: " & xlMessage
		end try
		try
			save workbook as xlWb filename xlPath file format workbook normal file format
			close workbook xlName saving no
		on error xlMessage number xlNumber
			try
				close workbook xlName saving no
			end try
			try
				close xlWb saving no
			end try
			set display alerts to true
			error xlMessage number xlNumber
		end try
		set display alerts to true
	end tell
	return "ok" & xlNote
end run
