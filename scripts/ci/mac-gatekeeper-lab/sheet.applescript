-- 系统设置里弹出的小窗（sheet）：列出上面的字和按钮；第一个参数不空时，按名字正好是它的按钮。
on run argv
	set want to ""
	if (count of argv) > 0 then set want to item 1 of argv
	set out to ""
	tell application "System Events"
		if not (exists process "System Settings") then return "no System Settings"
		tell process "System Settings"
			repeat with w in windows
				set ss to {}
				try
					set ss to sheets of w
				end try
				repeat with s in ss
					set out to out & "SHEET" & linefeed
					set every_ to {}
					try
						set every_ to entire contents of s
					end try
					repeat with e in every_
						set r to ""
						set n to ""
						set v to ""
						try
							set r to role of e as text
						end try
						if r is in {"AXButton", "AXStaticText", "AXHeading"} then
							try
								set n to name of e as text
							end try
							try
								set v to value of e as text
							end try
							if n is "missing value" then set n to ""
							if v is "missing value" then set v to ""
							set out to out & r & " | " & n & " | " & v & linefeed
							if want is not "" and r is "AXButton" and n is want then
								click e
								return out & "pressed " & n
							end if
						end if
					end repeat
				end repeat
			end repeat
		end tell
	end tell
	return out & "nothing pressed"
end run
