-- 系统设置 → 隐私与安全性：找提到这个文件的那行字，取它后面的第一个按钮（就是“仍要打开”），滚到看得见。
-- 不靠按钮上的字来认，系统是哪种语言都一样。第二个参数是 press 时按下它。
property items_ : {}
on walk(e, d)
	if d > 18 then return
	if (count of items_) > 1200 then return
	set kids to {}
	tell application "System Events"
		try
			set kids to UI elements of e
		end try
	end tell
	repeat with k in kids
		set r to ""
		set n to ""
		set v to ""
		tell application "System Events"
			try
				set r to role of k as text
			end try
			if r is in {"AXStaticText", "AXButton", "AXHeading", "AXLink"} then
				try
					set n to name of k as text
				end try
				try
					set v to value of k as text
				end try
			end if
		end tell
		if n is "missing value" then set n to ""
		if v is "missing value" then set v to ""
		if r is in {"AXStaticText", "AXButton", "AXHeading", "AXLink"} then set end of items_ to {contents of k, r, n, v}
		my walk(k, d + 1)
	end repeat
end walk
on run argv
	set fileWord to item 1 of argv
	set doPress to false
	if (count of argv) > 1 then set doPress to ((item 2 of argv) is "press")
	set items_ to {}
	set ws to {}
	tell application "System Events"
		if not (exists process "System Settings") then return "no System Settings"
		set ws to windows of process "System Settings"
	end tell
	repeat with w in ws
		my walk(contents of w, 0)
	end repeat
	set out to "elements: " & (count of items_) & linefeed
	set at_ to 0
	repeat with i from 1 to (count of items_)
		set g to item i of items_
		if (item 2 of g) is not "AXButton" and (((item 3 of g) contains fileWord) or ((item 4 of g) contains fileWord)) then
			set at_ to i
			set out to out & "text: " & (item 3 of g) & " " & (item 4 of g) & linefeed
			exit repeat
		end if
	end repeat
	if at_ is 0 then
		repeat with i from 1 to (count of items_)
			set g to item i of items_
			set out to out & (item 2 of g) & " | " & (item 3 of g) & " | " & (item 4 of g) & linefeed
		end repeat
		return out & "NOT FOUND"
	end if
	repeat with i from (at_ + 1) to (count of items_)
		set g to item i of items_
		if (item 2 of g) is "AXButton" then
			set b to item 1 of g
			set lbl to item 3 of g
			if lbl is "" then set lbl to item 4 of g
			set p to {0, 0}
			tell application "System Events"
				try
					perform action "AXScrollToVisible" of b
				end try
				delay 1
				try
					set p to position of b
				end try
			end tell
			set out to out & "button: " & lbl & linefeed & "at: " & (item 1 of p) & "," & (item 2 of p) & linefeed
			if doPress then
				tell application "System Events"
					try
						perform action "AXPress" of b
					on error
						click b
					end try
				end tell
				set out to out & "pressed" & linefeed
			end if
			return out
		end if
	end repeat
	return out & "no button after the text"
end run
