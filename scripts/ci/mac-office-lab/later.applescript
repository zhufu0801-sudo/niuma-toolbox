-- 订阅介绍页：先按“Skip to read-only mode”，再在“Wait! Before you go.”小窗里按下面那个“Try later”。
-- 小窗里的按钮没有名字，上面那个是“Start 1-month free trial”：按位置认，正好两个时只按靠下的那个。
property found : {}
on collect(e, d)
	if d > 8 then return
	tell application "System Events"
		set kids to {}
		try
			set kids to UI elements of e
		end try
	end tell
	repeat with k in kids
		tell application "System Events"
			set r to ""
			try
				set r to role of k as text
			end try
			if r is "AXButton" then
				try
					set p to position of k
					set s to size of k
					set end of found to {contents of k, item 2 of p, item 2 of s, item 1 of s}
				end try
			end if
		end tell
		my collect(k, d + 1)
	end repeat
end collect
on run argv
	set out to ""
	set pname to item 1 of argv
	tell application "System Events" to tell process pname
		repeat with w in windows
			try
				repeat with b in (buttons of w)
					if (name of b as text) contains "Skip to read-only" then
						click b
						set out to out & "skip pressed; "
						exit repeat
					end if
				end repeat
			end try
		end repeat
	end tell
	if out is "" then return "no subscription page"
	repeat 12 times
		delay 1
		set sh to missing value
		tell application "System Events" to tell process pname
			repeat with i from 1 to (count of windows)
				try
					if exists sheet 1 of window i then set sh to sheet 1 of window i
				end try
			end repeat
		end tell
		if sh is not missing value then
			delay 2
			set found to {}
			my collect(sh, 0)
			repeat with f in found
				set out to out & "button y=" & (item 2 of f) & " h=" & (item 3 of f) & " w=" & (item 4 of f) & "; "
			end repeat
			if (count of found) is 2 then
				set a to item 1 of found
				set b to item 2 of found
				if (item 2 of b) > (item 2 of a) then
					set t to item 1 of b
				else
					set t to item 1 of a
				end if
				tell application "System Events" to click t
				return out & "later pressed"
			end if
			return out & "not two buttons, nothing pressed"
		end if
	end repeat
	return out & "no small window"
end run
