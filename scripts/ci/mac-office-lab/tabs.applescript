-- 只列顶部的栏和有没有工具箱的字样
on run argv
	set out to ""
	tell application "System Events" to tell process (item 1 of argv)
		repeat with w in windows
			set out to out & "WINDOW " & (name of w as text) & linefeed
			repeat with g in (tab groups of w)
				repeat with b in (radio buttons of g)
					try
						set out to out & (name of b as text) & "[" & (value of b as text) & "] "
					end try
				end repeat
				set out to out & linefeed
			end repeat
		end repeat
	end tell
	return out
end run
