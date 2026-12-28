-- 订阅介绍页：先按“Skip to read-only mode”，再在“Wait! Before you go.”小窗里按下面那个“Try later”。
-- 上面那个是“Start 1-month free trial”：按位置认，只按最下面的，绝不按它。
on run argv
	set out to ""
	tell application "System Events" to tell process (item 1 of argv)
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
			delay 3
			try
				if (count of sheets of w) > 0 then
					set best to missing value
					set bestY to 0
					set n to 0
					repeat with b in (buttons of scroll area 1 of group 1 of sheet 1 of w)
						set n to n + 1
						set y to item 2 of (position of b)
						set h to item 2 of (size of b)
						set out to out & "button y=" & y & " h=" & h & "; "
						if y > bestY then
							set bestY to y
							set best to b
						end if
					end repeat
					if n = 2 and best is not missing value then
						click best
						set out to out & "later pressed"
						return out
					end if
				end if
			end try
		end repeat
	end tell
	return out
end run
