#!/bin/bash
# 第二轮：没激活的 Word 一打开就是微软的订阅介绍页。看它有没有“跳过 / 只查看”，跳过以后标签能不能出来。不点试用、不登录、不付款。
set -uo pipefail
cd "$(dirname "$0")/../../.."
ROOT="$(pwd)"; N=0; LAB="$ROOT/scripts/ci/mac-office-lab"
say(){ echo "== $(date +%H:%M:%S) $*"; }
shot(){ N=$((N+1)); local f=/tmp/shot.jpg; screencapture -x -t jpg $f 2>&1 || { echo "no shot"; return; }; sips -Z 1600 -s format jpeg -s formatOptions 45 $f --out /tmp/shot2.jpg >/dev/null 2>&1; echo "@@SHOT-BEGIN $(printf %03d $N)-$1.jpg@@"; base64 -b 120 -i /tmp/shot2.jpg; echo "@@SHOT-END@@"; }
lim(){ perl -e 'alarm shift; exec @ARGV' "$@"; }
tree(){ lim "${2:-60}" osascript "$LAB/ax.applescript" "$1" tree 2>&1 | head -${3:-200}; }
press(){ lim 60 osascript "$LAB/ax.applescript" "$1" press "$2" 2>&1 | head -4; }
quitapp(){ (lim 8 osascript -e "tell application \"$1\" to quit saving no" 2>&1); sleep 2; if pgrep -x "$1" >/dev/null; then echo "$1 did not quit, ending the copy this lab started"; pkill -x "$1"; sleep 2; fi; }
W="Microsoft Word"

say "screen"; defaults write com.apple.dock autohide -bool true; defaults write com.apple.dock autohide-delay -float 1000; killall Dock; system_profiler SPDisplaysDataType | tail -12
brew install jakehilborn/jakehilborn/displayplacer >/dev/null 2>&1; displayplacer list 2>/dev/null | head -60
ID=$(displayplacer list 2>/dev/null | awk '/Persistent screen id/{print $4;exit}'); for r in 1920x1200 1920x1080 1680x1050 1440x900; do displayplacer "id:$ID res:$r scaling:off" 2>&1 && { echo "now $r"; break; }; done
say "download Word"; curl -fsSL -o /tmp/word.pkg "https://go.microsoft.com/fwlink/?linkid=525134"; sudo installer -pkg /tmp/word.pkg -target / | tail -1; rm -f /tmp/word.pkg
defaults write com.microsoft.Word kSubUIAppCompletedFirstRunSetup1507 -bool true
defaults write com.microsoft.office DiagnosticDataTypePreference -string ZeroDiagnosticData
defaults write com.microsoft.office kFREIntelligenceServicesConsentV2Key -bool true
defaults write com.microsoft.autoupdate2 HowToCheck -string Manual
defaults write com.microsoft.autoupdate2 AcknowledgedDataCollectionPolicy -string RequiredDataOnly

say "first start"; open -a "$W"; sleep 14; shot first; tree "$W" 60 260
say "ways out of the subscription page"; osascript -e 'tell application "System Events" to key code 53'; sleep 3; shot after-esc
press "$W" "Skip|Not now|No thanks|Maybe later|Continue without|View only|Continue for free|Close this"; sleep 5; shot after-skip; tree "$W" 60 260
say "menus"; lim 40 osascript -e "tell application \"System Events\" to tell process \"$W\" to get {name of menu items of menu 1 of menu bar item \"File\" of menu bar 1, enabled of menu items of menu 1 of menu bar item \"File\" of menu bar 1}" 2>&1 | cut -c1-900
quitapp "$W"

say "toolbox"; node "$LAB/setup.mjs" 2>&1 | grep -v "^[.+*-]" | tail -4
sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "$ROOT/generated/office-cert.pem" && echo trusted
nohup node server.mjs > /tmp/server.log 2>&1 &
sleep 4; curl -s -o /dev/null -w 'https %{http_code}\n' https://localhost:39128/office/taskpane.html

try(){ say "$1"; open -a "$W" "$2"; sleep 12; shot "$1-a"; press "$W" "Skip|Not now|No thanks|Maybe later|Continue without|View only|Continue for free|Close this"; sleep 10; shot "$1-b"; tree "$W" 60 ${3:-160}; lim 10 osascript -e "tell application \"$W\" to get name of documents" 2>&1; }
try plain-before /tmp/lab-test.docx
quitapp "$W"
try helper /tmp/lab-start.docx 260
open -a "$W" /tmp/lab-test.docx; sleep 8; shot helper-then-test; tree "$W" 60 160
quitapp "$W"
try plain-after-helper /tmp/lab-test.docx 60
press "$W" "Add-ins"; sleep 5; shot addins; tree "$W" 60 260
say "server log"; tail -30 /tmp/server.log
ls -laR ~/Library/Containers/com.microsoft.Word/Data/Library/Application\ Support/Microsoft/Office/16.0/Wef 2>/dev/null | head -60
exit 0
