-- EDL Cleaner: drop Pro Tools text exports onto the app (or double-click it to pick files).
-- Each export is cleaned, sorted and saved as <name>_cleaned.xlsx next to the original.

on run
	set theFiles to choose file with prompt "Choose Pro Tools text export(s)" with multiple selections allowed
	my processFiles(theFiles)
end run

on open theFiles
	my processFiles(theFiles)
end open

on processFiles(theFiles)
	set cleaner to (POSIX path of (path to me)) & "Contents/Resources/edl-cleaner"
	set outPaths to {}
	set problems to {}
	
	repeat with f in theFiles
		set inPath to POSIX path of (f as alias)
		try
			set outPath to do shell script quoted form of cleaner & " --quiet " & quoted form of inPath
			set end of outPaths to outPath
		on error errMsg
			set end of problems to errMsg
		end try
	end repeat
	
	if (count of outPaths) > 0 then
		set cmd to "open -R"
		repeat with p in outPaths
			set cmd to cmd & " " & quoted form of (p as text)
		end repeat
		do shell script cmd
	end if
	
	if (count of problems) > 0 then
		set AppleScript's text item delimiters to return
		set msg to (problems as text)
		set AppleScript's text item delimiters to ""
		display dialog msg with title "EDL Cleaner" buttons {"OK"} default button "OK" with icon caution
	end if
end processFiles
