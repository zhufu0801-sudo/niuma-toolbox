#!/bin/bash
# 第五轮（最后一轮）：没激活的 Word / Excel / PowerPoint 走微软自己给的“只读打开”，再过掉第一次打开时的隐私说明（选不发送可选数据），
# 进到文件以后看工具箱那一栏：自己会不会出来、从“加载项”里点得出来吗、带引用的辅助文件有没有用、放进启动文件夹有没有用。不试用、不登录、不付款。
set -uo pipefail
cd "$(dirname "$0")/../../.."
ROOT="$(pwd)"; N=0; LAB="$ROOT/scripts/ci/mac-office-lab"
say(){ echo "== $(date +%H:%M:%S) $*"; }
shot(){ N=$((N+1)); local f=/tmp/shot.jpg; screencapture -x -t jpg $f 2>&1 || { echo "no shot"; return; }; sips -Z 1600 -s format jpeg -s formatOptions 45 $f --out /tmp/shot2.jpg >/dev/null 2>&1; echo "@@SHOT-BEGIN $(printf %03d $N)-$1.jpg@@"; base64 -b 120 -i /tmp/shot2.jpg; echo "@@SHOT-END@@"; }
lim(){ perl -e 'alarm shift; exec @ARGV' "$@" 2>&1; }
tree(){ lim "${2:-60}" osascript "$LAB/ax.applescript" "$1" tree "${4:-14}" | cut -c1-200 | head -${3:-200}; }
past(){ lim 200 osascript "$LAB/past.applescript" "$1" | cut -c1-420; }
menus(){ lim 40 osascript "$LAB/menus.applescript" "$1" ${2:-} | cut -c1-900; }
tabs(){ lim 40 osascript "$LAB/tabs.applescript" "$1" | cut -c1-700; }
press(){ lim 60 osascript "$LAB/ax.applescript" "$1" press "$2" | head -4; }
asks(){ : > /tmp/requests.log; }
asked(){ echo "requests from Office: $(grep -c . /tmp/requests.log 2>/dev/null)"; head -12 /tmp/requests.log; }
# 用菜单退出，不给 Word 发脚本命令（那样会弹出系统的控制许可）。没退就结束这个试验自己开的那一份。
quitapp(){ lim 10 osascript -e "tell application \"System Events\" to tell process \"$1\"" -e 'set frontmost to true' -e 'keystroke "q" using command down' -e 'end tell' >/dev/null; for i in 1 2 3 4 5 6; do sleep 1; pgrep -x "$1" >/dev/null || break; done; if pgrep -x "$1" >/dev/null; then shot "quit-$2"; pkill -x "$1" && echo "$1 ended by the lab"; for i in 1 2 3 4 5 6 7 8; do sleep 1; pkill -x "Microsoft Error Reporting" && break; done; else echo "$1 quit normally"; fi; pkill -x "Microsoft AutoUpdate"; sleep 1; }

defaults write com.apple.dock autohide -bool true; defaults write com.apple.dock autohide-delay -float 1000; killall Dock
brew install jakehilborn/jakehilborn/displayplacer >/dev/null 2>&1; ID=$(displayplacer list 2>/dev/null | awk '/Persistent screen id/{print $4;exit}'); displayplacer "id:$ID res:1920x1080 scaling:off" 2>&1 | head -2
say "download"
for l in 525134 525135 525136; do curl -fsSL -o /tmp/o$l.pkg "https://go.microsoft.com/fwlink/?linkid=$l"; pkgutil --check-signature /tmp/o$l.pkg | sed -n 2,5p; sudo installer -pkg /tmp/o$l.pkg -target / | tail -1; rm -f /tmp/o$l.pkg; done
for a in Word Excel Powerpoint; do defaults write com.microsoft.$a kSubUIAppCompletedFirstRunSetup1507 -bool true; done
defaults write com.microsoft.office DiagnosticDataTypePreference -string ZeroDiagnosticData
defaults write com.microsoft.office kFREIntelligenceServicesConsentV2Key -bool true
defaults write com.microsoft.autoupdate2 HowToCheck -string Manual
defaults write com.microsoft.autoupdate2 AcknowledgedDataCollectionPolicy -string RequiredDataOnly
say "toolbox"; node "$LAB/setup.mjs" 2>&1 | grep -v "^[.+*-]\|^<" | cut -c1-160 | tail -4
cp "$LAB/plain.xlsx" /tmp/lab-test.xlsx; cp "$LAB/plain.pptx" /tmp/lab-test.pptx; ls -la /tmp/lab-*
sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "$ROOT/generated/office-cert.pem" && echo trusted
nohup node --import "$LAB/log-requests.mjs" server.mjs > /tmp/server.log 2>&1 &
sleep 4; curl -s -o /dev/null -w 'https %{http_code}\n' https://localhost:39128/office/taskpane.html; asked; asks

one(){ # 程序名 文件 名字
  say "$3"; asks; open -a "$1" "$2"; sleep 10; past "$1"; sleep 8; shot "$3"; tabs "$1"; asked; }
all(){ local A="$1" x="$2" F="$3"
  one "$A" /tmp/lab-test.$x "$x-1-plain"; tree "$A" 90 110 5; menus "$A"
  press "$A" "Add-ins"; sleep 6; shot "$x-1-addins"; press "$A" "办公工具箱|Developer Add-ins|My Add-ins|More Add-ins"; sleep 8; shot "$x-1-addins-2"; tabs "$A"; asked
  lim 10 osascript -e 'tell application "System Events" to key code 53' >/dev/null; sleep 1
  menus "$A" open; sleep 6; shot "$x-1-menu"; press "$A" "办公工具箱"; sleep 8; shot "$x-1-menu-2"; tabs "$A"; asked; quitapp "$A" "$x-1"
  one "$A" /tmp/lab-start.$x "$x-2-helper"; sleep 10; shot "$x-2-helper-later"; tabs "$A"; asked
  open -a "$A" /tmp/lab-test.$x; sleep 10; shot "$x-3-helper-and-plain"; tabs "$A"; asked; quitapp "$A" "$x-3"
  one "$A" /tmp/lab-test.$x "$x-4-plain-again"; quitapp "$A" "$x-4"
  # 启动文件夹：Office 每次打开都会读这里的文件
  local G="$HOME/Library/Group Containers/UBF8T346G9.Office" U S
  U="$G/User Content.localized"; [ -d "$U" ] || { [ -d "$G/User Content" ] && U="$G/User Content"; }
  S="$U/Startup.localized"; [ -d "$S" ] || { [ -d "$U/Startup" ] && S="$U/Startup"; }
  ls "$G" 2>&1 | head -30; ls "$U" "$S" 2>&1 | head -30
  mkdir -p "$S/$F" && cp /tmp/lab-start.$x "$S/$F/toolbox-start.$x" && echo "put in $S/$F"
  one "$A" /tmp/lab-test.$x "$x-5-startup-folder"; sleep 8; shot "$x-5-startup-folder-later"; tabs "$A"; asked; quitapp "$A" "$x-5"
  rm -f "$S/$F/toolbox-start.$x"; }
all "Microsoft Word" docx Word
all "Microsoft Excel" xlsx Excel
all "Microsoft PowerPoint" pptx PowerPoint
say "caches"; for a in Word Excel Powerpoint; do find ~/Library/Containers/com.microsoft.$a/Data -ipath '*wef*' 2>/dev/null | head -12; done
tail -5 /tmp/server.log
exit 0
