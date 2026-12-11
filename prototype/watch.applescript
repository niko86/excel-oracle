on run
	set log_ to ""
	set lastSeen to ""
	repeat with i from 1 to 120
		delay 0.5
		tell application "System Events"
			if exists process "Microsoft Excel" then
				tell process "Microsoft Excel"
					set snap to ""
					repeat with w in windows
						set snap to snap & "[" & (name of w as text) & "|" & ((value of attribute "AXSubrole" of w) as text) & "]"
						try
							repeat with t in static texts of w
								set snap to snap & " T:" & ((value of t) as text)
							end repeat
						end try
						try
							repeat with b in buttons of w
								set snap to snap & " B:" & ((name of b) as text)
							end repeat
						end try
						set snap to snap & linefeed
					end repeat
					if snap is not lastSeen then
						set log_ to log_ & "t=" & (i / 2) & "s" & linefeed & snap
						set lastSeen to snap
					end if
					if snap contains "probe" and snap does not contain "AXDialog" and i > 20 then exit repeat
				end tell
			end if
		end tell
	end repeat
	return log_
end run
