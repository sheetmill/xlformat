-- Read the plot area of the only chart of a workbook capture/chart_axis.py built (argument 1, a
-- path inside Excel's container), then close the workbook without saving. Alerts are off while
-- it runs and back on at every exit, errors included. Opens only the workbook it is given; no
-- clipboard.
--
-- Output: the inside left, top, width and height of the plot area in points, a line each.
on run argv
	set xlPath to item 1 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set xlPlot to plot area object of chart of chart object 1 of worksheet 1 of workbook xlName
			set xlOut to {inside left of xlPlot, inside top of xlPlot, inside width of xlPlot, inside height of xlPlot}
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
	set AppleScript's text item delimiters to linefeed
	return xlOut as text
end run
