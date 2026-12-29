-- 没激活、第一次打开时挡在前面的几样，一样一样过，直到看见顶上那排标签：
--   订阅页：按“Skip to read-only mode”
--   “Wait! Before you go.”小窗：两个没名字的按钮，只按下面窄的那个（Try later）；上面宽的是开始试用，不按
--   微软的隐私说明：选“No…”（不发送可选数据），再按 Next / Accept / Done
-- 说到试用、订阅、付款的窗口里，只按“以后再说”一类的按钮。不登录，不激活。
property found : {}
property seen : ""
property goOn : {"Next", "Accept", "Done", "Continue", "Got it", "OK", "Start Using Word", "Start Using Excel", "Start Using PowerPoint"}
property notNow : {"Not now", "No thanks", "Skip", "Later", "Maybe later", "Try later", "Close"}
property money : {"trial", "subscri", "purchase", "payment", "billing", "Buy "}

on collect(e, d)
	if d > 9 then return
	set kids to {}
	tell application "System Events"
		try
			set kids to UI elements of e
		end try
	end tell
	repeat with k in kids
		set r to ""
		set n to ""
		set py to 0
		set sw to 0
		tell application "System Events"
			try
				set r to role of k as text
			end try
			if r is in {"AXButton", "AXRadioButton", "AXCheckBox"} then
				try
					set n to name of k as text
				end try
				try
					set py to item 2 of (get position of k)
					set sw to item 1 of (get size of k)
				end try
			else if r is in {"AXStaticText", "AXHeading"} then
				try
					set seen to seen & " " & (name of k as text)
				end try
				try
					set seen to seen & " " & (value of k as text)
				end try
			end if
		end tell
		if n is "missing value" then set n to ""
		if r is in {"AXButton", "AXRadioButton", "AXCheckBox"} then set end of found to {contents of k, r, n, py, sw}
		if (count of found) < 60 then my collect(k, d + 1)
	end repeat
end collect

on handle(c)
	set found to {}
	set seen to ""
	delay 1
	my collect(c, 0)
	set moneyTalk to false
	repeat with m in money
		if seen contains (m as text) then set moneyTalk to true
	end repeat
	set msg to ""
	if not moneyTalk then
		repeat with f in found
			set g to contents of f
			set n to item 3 of g
			if (item 2 of g) is "AXRadioButton" and ((n starts with "No,") or (n starts with "No ") or (n is "No") or (n contains "don't send") or (n contains "don’t send")) then
				tell application "System Events" to click (item 1 of g)
				set msg to msg & "chose [" & n & "] "
				delay 1
				exit repeat
			end if
		end repeat
		repeat with nm in goOn
			repeat with f in found
				set g to contents of f
				if (item 2 of g) is "AXButton" and (item 3 of g) is (nm as text) then
					tell application "System Events" to click (item 1 of g)
					return msg & "pressed [" & (nm as text) & "]"
				end if
			end repeat
		end repeat
	end if
	repeat with nm in notNow
		repeat with f in found
			set g to contents of f
			if (item 2 of g) is "AXButton" and (item 3 of g) is (nm as text) then
				tell application "System Events" to click (item 1 of g)
				return msg & "pressed [" & (nm as text) & "]"
			end if
		end repeat
	end repeat
	set unnamed to {}
	set total to 0
	repeat with f in found
		set g to contents of f
		if (item 2 of g) is "AXButton" then
			set total to total + 1
			if (item 3 of g) is "" then set end of unnamed to g
		end if
	end repeat
	if total is 2 and (count of unnamed) is 2 then
		set a to item 1 of unnamed
		set b to item 2 of unnamed
		if (item 4 of b) < (item 4 of a) then
			set t to a
			set a to b
			set b to t
		end if
		if (item 5 of b) < (item 5 of a) then
			tell application "System Events" to click (item 1 of b)
			return msg & "pressed the lower, narrower of two unnamed buttons (y=" & (item 4 of b) & " w=" & (item 5 of b) & ", upper w=" & (item 5 of a) & ")"
		end if
	end if
	set names to ""
	repeat with f in found
		set g to contents of f
		set names to names & (item 2 of g) & ":" & (item 3 of g) & ", "
	end repeat
	if (length of seen) > 200 then set seen to text 1 thru 200 of seen
	return "?" & msg & " buttons: " & names & " text: " & seen
end handle

on isReady(pname)
	tell application "System Events" to tell process pname
		repeat with w in windows
			try
				if (count of sheets of w) is 0 then
					repeat with g in (tab groups of w)
						if (count of radio buttons of g) > 3 then return true
					end repeat
				end if
			end try
		end repeat
	end tell
	return false
end isReady

on run argv
	set pname to item 1 of argv
	repeat with pass_ from 1 to 16
		set did to ""
		tell application "System Events"
			if not (exists process pname) then
				log "no process"
				return "no process"
			end if
		end tell
		tell application "System Events" to tell process pname
			repeat with w in windows
				try
					repeat with b in (buttons of w)
						if (name of b as text) contains "Skip to read-only" then
							click b
							set did to "pressed [Skip to read-only mode]"
							exit repeat
						end if
					end repeat
				end try
				if did is not "" then exit repeat
			end repeat
		end tell
		if did is "" then
			set boxes to {}
			tell application "System Events" to tell process pname
				repeat with i from 1 to (count of windows)
					try
						repeat with j from 1 to (count of sheets of window i)
							set end of boxes to (sheet j of window i)
						end repeat
					end try
				end repeat
				repeat with i from 1 to (count of windows)
					set sr to ""
					set ds to ""
					try
						set sr to subrole of window i as text
					end try
					try
						set ds to description of window i as text
					end try
					if sr is "AXDialog" or sr is "AXSystemDialog" or ds is "dialog" then set end of boxes to (window i)
				end repeat
			end tell
			repeat with bx in boxes
				set res to my handle(contents of bx)
				if res does not start with "?" then
					set did to res
					exit repeat
				else
					log ("pass " & pass_ & " saw " & res)
				end if
			end repeat
		end if
		if did is not "" then
			log ("pass " & pass_ & " " & did)
			delay 3
		else
			if my isReady(pname) then
				log ("pass " & pass_ & " ready")
				return "ready"
			end if
			delay 2
		end if
	end repeat
	return "gave up"
end run
