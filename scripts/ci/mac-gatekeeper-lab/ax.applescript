-- 用法：osascript ax.applescript "Microsoft Word" tree [层数]          列出所有窗口里的控件
--       osascript ax.applescript "Microsoft Word" press "Skip|Not now"   按名字里带这些字的按钮（只按第一个）
--       osascript ax.applescript "CoreServicesUIAgent" pressb "Done|完成"  只按名字正好是这些字的按钮
property out : ""
property hit : false
property exact : false
on run argv
	set appName to item 1 of argv
	set mode to item 2 of argv
	set maxDepth to 14
	set words_ to {}
	set exact to (mode is "pressb")
	if mode is "press" or mode is "pressb" then
		set AppleScript's text item delimiters to "|"
		set words_ to text items of (item 3 of argv)
		set AppleScript's text item delimiters to ""
	else if (count of argv) > 2 then
		set maxDepth to (item 3 of argv) as integer
	end if
	set out to ""
	set hit to false
	tell application "System Events"
		if not (exists process appName) then return "no process " & appName
		set p to process appName
		set out to "windows: " & (count of windows of p) & linefeed
		repeat with w in windows of p
			my walk(w, 0, maxDepth, words_)
			if hit then return out
		end repeat
	end tell
	return out
end run
on txt(v)
	try
		if v is missing value then return ""
		set s to v as text
		if (length of s) > 90 then set s to (text 1 thru 90 of s) & "..."
		return s
	on error
		return "?"
	end try
end txt
on walk(e, d, maxDepth, words_)
	if hit then return
	set r to ""
	set n to ""
	set ds to ""
	set v to ""
	tell application "System Events"
		try
			set r to role of e as text
		end try
		try
			set n to my txt(name of e)
		end try
		try
			set ds to my txt(description of e)
		end try
		try
			set v to my txt(value of e)
		end try
	end tell
	set pad to ""
	repeat d times
		set pad to pad & " "
	end repeat
	set lineText to pad & r & " | " & n & " | " & ds & " | " & v
	if words_ is {} then
		set out to out & lineText & linefeed
	else if exact then
		if r is "AXButton" and (n is in words_) then
			set out to out & "press " & lineText & linefeed
			tell application "System Events"
				try
					perform action "AXPress" of e
				on error
					click e
				end try
			end tell
			set hit to true
			return
		end if
	else if r is in {"AXButton", "AXLink", "AXRadioButton", "AXMenuButton", "AXCheckBox", "AXMenuItem", "AXPopUpButton", "AXCell", "AXStaticText"} then
		repeat with k in words_
			ignoring case
				if (n contains (k as text)) or (ds contains (k as text)) then
					set out to out & "press " & lineText & linefeed
					tell application "System Events"
						try
							perform action "AXPress" of e
						on error
							click e
						end try
					end tell
					set hit to true
					return
				end if
			end ignoring
		end repeat
	end if
	if d < maxDepth then
		set kids to {}
		tell application "System Events"
			try
				set kids to UI elements of e
			end try
		end tell
		repeat with k in kids
			my walk(k, d + 1, maxDepth, words_)
			if hit then return
		end repeat
	end if
end walk
