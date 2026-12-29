-- 现在屏幕上有哪些程序开着窗口（看是谁弹的提示）
on run
	set out to ""
	tell application "System Events"
		repeat with p in (every process whose background only is false)
			try
				set n to name of p as text
				set c to count of windows of p
				if c > 0 then
					set out to out & n & ": "
					repeat with w in windows of p
						set t to ""
						try
							set t to name of w as text
						end try
						set out to out & "[" & t & "] "
					end repeat
					set out to out & linefeed
				end if
			end try
		end repeat
		repeat with n in {"CoreServicesUIAgent", "SecurityAgent", "UserNotificationCenter"}
			try
				if exists process (n as text) then set out to out & (n as text) & " windows: " & (count of windows of process (n as text)) & linefeed
			end try
		end repeat
	end tell
	return out
end run
