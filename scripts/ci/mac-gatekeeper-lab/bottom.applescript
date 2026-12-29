-- 把“系统设置”右边那一栏滚到最下面（“安全性”那一段在最下面）。
property bars_ : {}
on walk(e, d)
	if d > 12 then return
	set kids to {}
	tell application "System Events"
		try
			set kids to UI elements of e
		end try
	end tell
	repeat with k in kids
		set r to ""
		tell application "System Events"
			try
				set r to role of k as text
			end try
		end tell
		if r is "AXScrollArea" then
			set end of bars_ to contents of k
		else if r is not in {"AXStaticText", "AXButton", "AXImage", "AXOutline"} then
			my walk(k, d + 1)
		end if
	end repeat
end walk
on run
	set bars_ to {}
	set out to ""
	tell application "System Events" to set w to window 1 of process "System Settings"
	my walk(w, 0)
	repeat with a in bars_
		tell application "System Events"
			set p to {0, 0}
			set z to {0, 0}
			try
				set p to position of a
				set z to size of a
			end try
			repeat with sb in (scroll bars of a)
				try
					if (value of attribute "AXOrientation" of sb) is "AXVerticalOrientation" and (item 1 of z) > 300 then
						set value of sb to 1.0
						delay 1
						set out to out & "scrolled " & (item 1 of p) & "," & (item 2 of p) & " " & (item 1 of z) & "x" & (item 2 of z) & " now " & (value of sb as text) & linefeed
					end if
				on error m
					set out to out & "scroll: " & m & linefeed
				end try
			end repeat
		end tell
	end repeat
	return "scroll areas: " & (count of bars_) & linefeed & out
end run
