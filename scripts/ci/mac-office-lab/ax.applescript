-- 用法：osascript ax.applescript "Microsoft Word" tabs|tree|addins
on run argv
	set appName to item 1 of argv
	set mode to item 2 of argv
	set out to ""
	tell application "System Events"
		if not (exists process appName) then return "no process " & appName
		tell process appName
			set frontmost to true
			set out to out & "windows: " & (count of windows) & linefeed
			repeat with w in windows
				set out to out & "  window: " & (my txt(name of w)) & linefeed
			end repeat
			if (count of windows) is 0 then return out
			if mode is "tabs" then
				repeat with w in windows
					try
						repeat with g in tab groups of w
							repeat with r in radio buttons of g
								set out to out & "    tab: " & (my txt(name of r)) & " | " & (my txt(description of r)) & " | " & (my txt(value of r)) & linefeed
							end repeat
						end repeat
					on error m
						set out to out & "    err " & m & linefeed
					end try
				end repeat
				return out
			end if
			if mode is "addins" then
				try
					set hits to {}
					repeat with e in (entire contents of window 1)
						try
							set d to (my txt(name of e)) & " " & (my txt(description of e))
							if d contains "Add-ins" or d contains "加载项" or d contains "アドイン" then
								set out to out & "    hit: " & (role of e as text) & " | " & d & linefeed
								if (role of e as text) is in {"AXButton", "AXMenuButton", "AXPopUpButton", "AXCheckBox"} then
									click e
									return out & "    clicked"
								end if
							end if
						end try
					end repeat
				on error m
					set out to out & "    err " & m & linefeed
				end try
				return out
			end if
			repeat with w in windows
				set out to out & "-- " & (my txt(name of w)) & linefeed
				try
					repeat with e in (entire contents of w)
						try
							set d to (my txt(name of e)) & " | " & (my txt(description of e)) & " | " & (my txt(value of e))
							if d is not " |  | " then set out to out & "    " & (role of e as text) & " | " & d & linefeed
						end try
					end repeat
				on error m
					set out to out & "    err " & m & linefeed
				end try
			end repeat
		end tell
	end tell
	return out
end run
on txt(v)
	try
		if v is missing value then return ""
		return v as text
	on error
		return "?"
	end try
end txt
