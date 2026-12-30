#!/bin/bash
# 第七轮：装 WPS、过第一次打开的画面（同意金山的条款；不登录、不试用、不付款）、装下载页的工具箱、看那一栏出不出来。
set -uo pipefail
cd "$(dirname "$0")/../../.."
ROOT="$(pwd)"; LAB="$ROOT/scripts/ci/mac-wps-lab"; ED="$1"; N=0; A="$(uname -m)"
say(){ echo "== $(date +%H:%M:%S) $*"; }
lim(){ perl -e 'alarm shift; exec @ARGV' "$@" 2>&1; }
shot(){ N=$((N+1)); screencapture -x -t png /tmp/s.png 2>&1; sips -Z 1600 -s format jpeg -s formatOptions 45 /tmp/s.png --out /tmp/s2.jpg >/dev/null 2>&1; echo "@@SHOT-BEGIN $(printf %03d $N)-$1.jpg@@"; base64 -b 120 -i /tmp/s2.jpg; echo "@@SHOT-END@@"; echo "-- $1"; ui ocr /tmp/s.png | head -${2:-60}; }
hit(){ screencapture -x -t png /tmp/s.png; local r; r="$(ui find /tmp/s.png "$1" | head -1)"; [ -n "$r" ] || { echo "not on screen: $1"; return 1; }; echo "click $r"; /tmp/ui click ${r%% *} $(echo "$r" | cut -d' ' -f2); }
asked(){ echo "requests: $(grep -c . /tmp/requests.log 2>/dev/null)"; cut -c1-150 /tmp/requests.log 2>/dev/null | sort -u -k2,3 | head -${1:-25}; : > /tmp/requests.log; }
ui(){ perl -e 'alarm shift; exec @ARGV' 40 /tmp/ui "$@" 2>/dev/null; }
ax(){ lim 60 osascript "$LAB/ax.applescript" wpsoffice "$@" | cut -c1-200; }
# 金山的第一次打开画面：勾上条款（用户 12-30 同意了），点 Start Now。不点登录。
agree(){ local r; r="$(lim 30 osascript -e 'tell application "System Events" to tell process "wpsoffice"' -e 'set frontmost to true' -e 'repeat with w in windows' -e 'repeat with c in checkboxes of w' -e 'if (name of c) contains "I have read" or (name of c) contains "已阅读" then' -e 'set {x, y} to position of c' -e 'set {cw, ch} to size of c' -e 'return ((x + 9) as integer as text) & " " & ((y + ch / 2) as integer as text)' -e 'end if' -e 'end repeat' -e 'end repeat' -e 'end tell')"; echo "checkbox at $r"; case "$r" in [0-9]*\ [0-9]*) /tmp/ui click $r;; *) return;; esac; sleep 2; shot agree-1 20; hit 'Start Now|开始使用|立即体验'; sleep 15; }
mkdir -p /tmp/lab
swiftc -O "$LAB/ui.swift" -o /tmp/ui && echo ui-ok
defaults write com.apple.dock autohide -bool true; defaults write com.apple.dock autohide-delay -float 1000; killall Dock
brew install jakehilborn/jakehilborn/displayplacer >/dev/null 2>&1; ID=$(displayplacer list 2>/dev/null | awk '/Persistent screen id/{print $4;exit}'); displayplacer "id:$ID res:1920x1080 scaling:off" 2>&1 | head -2
say "download WPS ($ED)"
if [ "$ED" = cn ]; then V=12.1.30324; [ "$A" = arm64 ] && S=bcc843fdbd0193bfde4d4b9825cd92fa2537806798e6273e1a30bef5bd801c2b || S=2074faf3f99d6aafe8888a49403922c33ab12bb3e4d8c40ea18e8c41c99f351a
  U="https://package.mac.wpscdn.cn/mac_wps_pkg/$V/WPS_Office_$V(30324)_$([ "$A" = arm64 ] && echo arm64 || echo x64).dmg"
else S=""; U="https://wdl1.pcfg.cache.wpscdn.com/wpsdl/macwpsoffice/download/installer/i18n/WPSOffice_$([ "$A" = arm64 ] && echo arm64 || echo x64)_0024.31300027.dmg"; fi
curl -fsSL --globoff -o /tmp/wps.dmg "$U"; ls -la /tmp/wps.dmg; H=$(shasum -a 256 /tmp/wps.dmg | cut -d' ' -f1); echo "sha256 $H"; [ -z "$S" ] || [ "$S" = "$H" ] || { echo "checksum differs"; exit 1; }
yes | hdiutil attach -nobrowse -mountpoint /tmp/wpsmnt /tmp/wps.dmg 2>/dev/null | head -c 3000 | head -20; ls -la /tmp/wpsmnt
cp -R /tmp/wpsmnt/wpsoffice.app /Applications/ && hdiutil detach /tmp/wpsmnt >/dev/null; rm -f /tmp/wps.dmg
codesign -dv --verbose=2 /Applications/wpsoffice.app 2>&1 | grep -E "Identifier|Authority|Team"; spctl -a -vv /Applications/wpsoffice.app 2>&1 | head -4
P=/Applications/wpsoffice.app/Contents/Info.plist; for k in CFBundleIdentifier CFBundleShortVersionString CFBundleExecutable; do /usr/libexec/PlistBuddy -c "Print $k" $P; done
ls /Applications/wpsoffice.app/Contents /Applications/wpsoffice.app/Contents/SharedSupport 2>/dev/null | head -30
find /Applications/wpsoffice.app \( -iname '*jsaddon*' -o -iname '*jsapi*' -o -iname 'oem.ini' -o -iname '*wpsjs*' -o -iname '*cef*framework*' \) | head -20

say "toolbox from the download page"
curl -fsSL -o /tmp/tb.zip https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS.zip; mkdir -p /tmp/tb && unzip -q /tmp/tb.zip -d /tmp/tb; T=/tmp/tb/OfficeToolbox-0.17.0-macOS
for f in windows mac-install open-document studio; do cp "$LAB/fix/$f.mjs" "$T/app/lib/$f.mjs"; done   # 换上修好的四个文件
bash "$T/install.command" </dev/null 2>&1 | tail -12
APP=$(plutil -extract ProgramArguments json -o - ~/Library/LaunchAgents/com.officetoolbox.server.plist); echo "$APP"
SRV=$(echo "$APP" | python3 -c 'import json,sys;print([x for x in json.load(sys.stdin) if x.endswith("server.mjs")][0])'); cd "$(dirname "$SRV")"
launchctl bootout gui/$(id -u)/com.officetoolbox.server; sleep 2
nohup node --import "$LAB/log-requests.mjs" server.mjs > /tmp/server.log 2>&1 & sleep 4; curl -s http://127.0.0.1:39127/api/health | cut -c1-200; echo; : > /tmp/requests.log
cp "$LAB/docs.mjs" ./lab-docs.mjs; node lab-docs.mjs; rm lab-docs.mjs; cp "$LAB/plain.xlsx" /tmp/lab/plain.xlsx; cp "$LAB/plain.pptx" /tmp/lab/plain.pptx; ls -la /tmp/lab; cd "$ROOT"
where(){ find ~/Library/Containers ~/Library/Group\ Containers ~/.kingsoft -maxdepth 7 \( -name 'publish.xml*' -o -name jsaddons \) 2>/dev/null; ls -d ~/Library/Containers/*ingsoft* 2>/dev/null; }

# 登录窗口只关掉，不登录；挡路的提示点 OK。
clean(){ lim 40 osascript -e 'tell application "System Events" to tell process "wpsoffice"' -e 'set frontmost to true' -e 'set r to ""' -e 'repeat 3 times' -e 'repeat with w in (get windows)' -e 'try' -e 'set n to name of w as text' -e 'if n contains "Login" or n contains "登录" or n contains "Sign In" then' -e 'click (first button of w whose description is "close button")' -e 'set r to r & "closed " & n & "; "' -e 'delay 2' -e 'else if exists (button "OK" of w) then' -e 'click button "OK" of w' -e 'set r to r & "ok; "' -e 'delay 1' -e 'end if' -e 'end try' -e 'end repeat' -e 'end repeat' -e 'return r' -e 'end tell'; }
wins(){ lim 20 osascript -e 'tell application "System Events" to tell process "wpsoffice" to get name of windows'; }
quit(){ lim 10 osascript -e 'tell application "System Events" to tell process "wpsoffice"' -e 'set frontmost to true' -e 'keystroke "q" using command down' -e 'end tell'; sleep 5; pkill -x wpsoffice; pkill -f promecef; sleep 3; }
look(){ open -a /Applications/wpsoffice.app "/tmp/lab/$1"; sleep 16; clean; sleep 5; wins; shot "$2-$1"; asked; }
where
J=$(ls -d ~/Library/Containers/com.kingsoft.wpsoffice.mac{,.global}/Data/.kingsoft/wps/jsaddons 2>/dev/null | head -1); ls -la "$J"
say "first start, right after the install"
sleep 8; ax tree 3 | grep -q "Start Now" || { open -a /Applications/wpsoffice.app; sleep 15; }
agree; clean; sleep 5; wins; shot first; asked
# 登录窗口关掉；“信任这个加载项吗”点 OK（就是我们自己的办公工具箱）；直到那一栏出现。
settle(){ local i; for i in $(seq 1 14); do r="$(clean)"; [ -z "$r" ] || echo "clean: $r"; screencapture -x -t png /tmp/s.png
    if [ -n "$(ui find /tmp/s.png 'trust or not|是否信任' | head -1)" ]; then echo "trust dialog at round $i"; shot "trust-$1-$i" 0; hit '^(OK|确定|信任)$'
    elif [ -n "$(ui find /tmp/s.png '^(办公工具箱|Office Toolbox)$|WPS A.?I? *办公工具箱' | head -1)" ]; then echo "tab at round $i"; return; fi; sleep 4; done; echo "no tab: $1"; }
one(){ say "$1"; open -a /Applications/wpsoffice.app "/tmp/lab/$1"; sleep 14; settle "$1"; shot "b-$1"; asked; hit '^办公工具箱$' || hit '办公工具箱$'; sleep 8; shot "tab-$1"; hit '打开工具箱|开工具箱' && { sleep 15; shot "pane-$1"; }; asked; }
pkill -f 'Problem Reporter'; defaults write com.apple.CrashReporter DialogType none
for f in weekly.docx plain.xlsx plain.pptx; do one $f; done
tail -5 /tmp/server.log
exit 0
