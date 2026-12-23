-- usage: osascript word_refresh.applescript DOC.docx DOCNAME [OUT.pdf]
-- Fields first (figure and table numbers), then the table of contents and the lists, so the page
-- numbers are right. It touches only the document DOCNAME: your other open documents stay as they are.
on run argv
	set docPath to item 1 of argv
	set docName to item 2 of argv
	with timeout of 180 seconds
		tell application "Microsoft Word"
			set oldAlerts to display alerts
			set display alerts to alerts none
			try
				-- Word can refuse the first command while it is still starting: try once more
				try
					open (POSIX file docPath)
				on error
					delay 5
					open (POSIX file docPath)
				end try
				set waited to 0
				repeat until exists document docName
					if waited > 60 then error "Word did not open the file under its own name. Either Word had to repair it (then an unsaved copy is open in Word, close it), or Word is stuck or shows a dialog: save your work, quit Word and try again."
					delay 1
					set waited to waited + 1
				end repeat
				delay 2
				set d to document docName
				set n to count of fields of d
				repeat with i from 1 to n
					try
						update field (field i of d)
					end try
				end repeat
				repeat with i from 1 to (count of tables of contents of d)
					update table of contents i of d
				end repeat
				repeat with i from 1 to (count of tables of figures of d)
					update table of figures i of d
				end repeat
				-- after long updates Word can be busy: look the document up again
				set waited to 0
				repeat
					try
						set d to document docName
						save d
						exit repeat
					on error errText
						if waited > 60 then error errText
						delay 3
						set waited to waited + 3
					end try
				end repeat
				if (count of argv) > 2 then save as d file name (item 3 of argv) file format format PDF
				close d saving no
				set display alerts to oldAlerts
			on error errText
				try
					close document docName saving no
				end try
				set display alerts to oldAlerts
				error errText
			end try
		end tell
	end timeout
	return n as text
end run
