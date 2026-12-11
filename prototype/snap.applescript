on run
	tell application "System Events"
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
			return snap
		end tell
	end tell
end run
