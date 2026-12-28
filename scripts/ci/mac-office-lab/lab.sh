#!/bin/bash
# 第一轮：只装 Word，先弄清楚画面长什么样、标签怎么出来。
set -uo pipefail
cd "$(dirname "$0")/../../.."
ROOT="$(pwd)"; N=0; LAB="$ROOT/scripts/ci/mac-office-lab"
say(){ echo "== $(date +%H:%M:%S) $*"; }
shot(){ N=$((N+1)); local f=/tmp/shot.jpg; screencapture -x -t jpg $f 2>&1 || { echo "no shot"; return; }; sips -Z 1400 -s format jpeg -s formatOptions 45 $f --out /tmp/shot2.jpg >/dev/null 2>&1; echo "@@SHOT-BEGIN $(printf %03d $N)-$1.jpg@@"; base64 -b 120 -i /tmp/shot2.jpg; echo "@@SHOT-END@@"; }
ax(){ perl -e 'alarm shift; exec @ARGV' "${3:-40}" osascript "$LAB/ax.applescript" "$1" "$2" 2>&1 | head -${4:-120}; }
quitapp(){ osascript -e "tell application \"$1\" to quit saving no" 2>&1 & local p=$!; for i in 1 2 3 4 5 6 7 8 9 10; do sleep 1; pgrep -x "$1" >/dev/null || break; done; kill $p 2>/dev/null; if pgrep -x "$1" >/dev/null; then echo "$1 did not quit, killing the copy this lab started"; pkill -x "$1"; sleep 2; fi; }

say "machine"; sw_vers; uname -m
say "download Word"; curl -fsSL -o /tmp/word.pkg "https://go.microsoft.com/fwlink/?linkid=525134"; ls -la /tmp/word.pkg; pkgutil --check-signature /tmp/word.pkg | head -4
say "install"; sudo installer -pkg /tmp/word.pkg -target / | tail -3; ls -d /Applications/Microsoft*; defaults read "/Applications/Microsoft Word.app/Contents/Info" CFBundleShortVersionString

# 首次启动的介绍页：用微软写给管理员的设置关掉
defaults write com.microsoft.Word kSubUIAppCompletedFirstRunSetup1507 -bool true
defaults write com.microsoft.Word SendAllTelemetryEnabled -bool false
defaults write com.microsoft.office DiagnosticDataTypePreference -string ZeroDiagnosticData
defaults write com.microsoft.office kFREIntelligenceServicesConsentV2Key -bool true
defaults write com.microsoft.autoupdate2 HowToCheck -string Manual

say "first start of Word"; open -a "Microsoft Word"; sleep 15; shot word-first; ax "Microsoft Word" tree; sleep 10; shot word-first-25s
quitapp "Microsoft Word"; ls ~/Library/Containers | grep -i microsoft

say "toolbox: cert, manifest, server"
node "$LAB/setup.mjs"
sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "$ROOT/generated/office-cert.pem" && echo trusted
nohup node server.mjs > /tmp/server.log 2>&1 &
sleep 5; curl -s -o /dev/null -w 'https %{http_code}\n' https://localhost:39128/office/taskpane.html
ls -la ~/Library/Containers/com.microsoft.Word/Data/Documents/wef

try(){ # 名字 文件
  say "$1"; open -a "Microsoft Word" "$2"; for s in 6 14 25; do sleep $([ $s = 6 ] && echo 6 || ([ $s = 14 ] && echo 8 || echo 11)); shot "$1-${s}s"; ax "Microsoft Word" tabs; done; }
cp test/fixtures/*.docx /tmp/ 2>/dev/null; ls /tmp/*.docx
try plain-before /tmp/lab-test.docx
quitapp "Microsoft Word"
try helper /tmp/lab-start.docx
ax "Microsoft Word" tree 60 200
open -a "Microsoft Word" /tmp/lab-test.docx; sleep 8; shot helper-then-test; ax "Microsoft Word" tabs
quitapp "Microsoft Word"
try plain-after-helper /tmp/lab-test.docx
say "Home > Add-ins"; ax "Microsoft Word" addins 60 200; sleep 4; shot addins-menu; ax "Microsoft Word" tree 60 250
say "server log"; tail -40 /tmp/server.log; tail -20 generated/server.log 2>/dev/null
log show --last 10m --predicate 'process == "Microsoft Word" AND (eventMessage CONTAINS[c] "wef" OR eventMessage CONTAINS[c] "addin")' --style compact 2>/dev/null | head -40
exit 0
