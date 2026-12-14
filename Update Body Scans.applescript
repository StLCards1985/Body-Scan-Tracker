-- Source for "Update Body Scans.app", compiled by "Install on Mac.command".
-- Runs the update without a Terminal window and only shows a message on problems.

on run
	set appDir to POSIX path of (path to application support folder from user domain) & "Body Scan Tracker/"
	set updateScript to quoted form of (appDir & "update_body_scans.sh")
	set output to do shell script "/bin/bash " & updateScript & " 2>&1; echo \"EXIT=$?\""

	set exitCode to 2
	set messageLines to {}
	repeat with outputLine in paragraphs of output
		set outputLine to outputLine as text
		if outputLine starts with "EXIT=" then
			set exitCode to (text 6 thru -1 of outputLine) as integer
		else if outputLine is not "" and outputLine does not start with "IMPORTED" and outputLine does not start with "Updated " then
			set end of messageLines to outputLine
		end if
	end repeat

	set AppleScript's text item delimiters to return
	set details to messageLines as text
	set AppleScript's text item delimiters to ""

	if exitCode is 1 then
		display dialog "The workbook was updated, but some PDFs were skipped:" & return & return & details with title "Body Scan Tracker" buttons {"OK"} default button 1 with icon caution
	else if exitCode is not 0 then
		display dialog "The workbook was not updated." & return & return & details with title "Body Scan Tracker" buttons {"OK"} default button 1 with icon stop
	end if
end run
