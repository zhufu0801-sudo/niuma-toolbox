-- 列出菜单栏“Insert”“Tools”里的项，和“Insert > Add-ins”下面每一项能不能点；第二个参数是 open 时点“My Add-ins…”。
on run argv
	set out to ""
	set doOpen to false
	if (count of argv) > 1 then set doOpen to ((item 2 of argv) is "open")
	tell application "System Events" to tell process (item 1 of argv)
		repeat with m in {"Insert", "Tools"}
			try
				set out to out & (m as text) & ": "
				repeat with mi in (menu items of menu 1 of menu bar item (m as text) of menu bar 1)
					try
						set out to out & (name of mi as text) & " | "
					end try
				end repeat
				set out to out & linefeed
			end try
		end repeat
		try
			set out to out & "Insert > Add-ins: "
			repeat with mi in (menu items of menu 1 of menu item "Add-ins" of menu 1 of menu bar item "Insert" of menu bar 1)
				set nm to ""
				try
					set nm to name of mi as text
				end try
				set en to "?"
				try
					set en to enabled of mi as text
				end try
				set out to out & nm & "[" & en & "] | "
				if doOpen and (nm starts with "My Add-ins") and en is "true" then
					click mi
					return out & linefeed & "clicked " & nm
				end if
			end repeat
		on error errText
			set out to out & "no such menu: " & errText
		end try
	end tell
	return out
end run
