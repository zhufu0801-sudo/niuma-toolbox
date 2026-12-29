#!/bin/bash
# 试验用（不合并）：照普通人的做法装 Mac 版，看没有苹果签名时系统拦在哪、怎么放行，每一步截图。
#   浏览器下载的 zip 带“隔离标记” → 用系统自带的解压 → 双击 install.command → 系统设置里“仍要打开”（到输密码为止，不输）
#   另一条路：在“终端”里输 bash 加这个文件。中文系统装中文包（这台机器先把 Node 藏起来，走“没有 Node 就下载”那条路），日文系统装日文包。
set -uo pipefail
cd "$(dirname "$0")"; LAB="$(pwd)"; N=0
REL="https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0"
say(){ echo "== $(date +%H:%M:%S) $*"; }
shot(){ N=$((N+1)); local f=/tmp/shot.jpg; screencapture -x -t jpg $f 2>&1 || { echo "no shot"; return; }; sips -s format jpeg -s formatOptions 70 $f --out /tmp/shot2.jpg >/dev/null 2>&1; echo "@@SHOT-BEGIN $(printf %03d $N)-$1.jpg@@"; base64 -b 120 -i /tmp/shot2.jpg; echo "@@SHOT-END@@"; }
lim(){ perl -e 'alarm shift; exec @ARGV' "$@" 2>&1; }
tree(){ lim "${2:-40}" osascript "$LAB/ax.applescript" "$1" tree "${4:-8}" | cut -c1-260 | head -${3:-60}; }
pressb(){ lim 40 osascript "$LAB/ax.applescript" "$1" pressb "$2" | grep "^press" | head -2; }
wins(){ lim 30 osascript "$LAB/wins.applescript" | cut -c1-300; }
anyway(){ lim 150 osascript "$LAB/anyway.applescript" "$@" | cut -c1-300 | head -60; }
sheet(){ lim 40 osascript "$LAB/sheet.applescript" "$@" | cut -c1-300 | head -24; }
key(){ lim 10 osascript -e "tell application \"System Events\" to key code $1" >/dev/null; }
term(){ # 在“终端”里打一行字再回车
  open -a Terminal; sleep 4
  lim 30 osascript -e 'tell application "System Events" to tell process "Terminal" to set frontmost to true' -e 'delay 1' -e "tell application \"System Events\" to keystroke \"$1\"" -e 'delay 1' -e 'tell application "System Events" to key code 36' >/dev/null; }
health(){ curl -fsS --max-time 3 http://127.0.0.1:39127/api/health 2>/dev/null | cut -c1-200; }
clean(){ launchctl bootout "gui/$(id -u)" "$HOME/Library/LaunchAgents/com.officetoolbox.server.plist" 2>/dev/null; rm -f "$HOME/Library/LaunchAgents/com.officetoolbox.server.plist"; rm -rf "$HOME/Library/Application Support/OfficeToolbox"; rm -f "$HOME/Desktop/"*.command; }
lang(){ defaults write -g AppleLanguages -array "$1" en-US; defaults write -g AppleLocale "$2"; killall cfprefsd Finder Dock SystemUIServer CoreServicesUIAgent "System Settings" Terminal Safari 2>/dev/null; sleep 6; }

sw_vers; uname -m; spctl --status 2>&1; csrutil status 2>&1 | head -2
if spctl --status 2>&1 | grep -qi disabled; then say "Gatekeeper is off on this machine; turning it on"; sudo spctl --global-enable 2>&1 | head -3 || sudo spctl --master-enable 2>&1 | head -3; spctl --status 2>&1; fi
defaults write com.apple.dock autohide -bool true; defaults write com.apple.dock autohide-delay -float 1000
brew install jakehilborn/jakehilborn/displayplacer >/dev/null 2>&1; ID=$(displayplacer list 2>/dev/null | awk '/Persistent screen id/{print $4;exit}'); displayplacer "id:$ID res:1920x1080 scaling:off" 2>&1 | head -2
curl -fsSL -o /tmp/SHA256SUMS.txt "$REL/SHA256SUMS.txt"
for n in /opt/homebrew/bin/node /usr/local/bin/node; do [ -e "$n" ] && echo "$n $("$n" -v)"; done; echo "login shell: $(zsh -lic 'command -v node; node -v' 2>/dev/null | tr '\n' ' ')"

pass(){ # 名字 系统语言 地区 安装包名 藏不藏Node 桌面启动文件 PDF工具
  local T="$1" Z="$4" D="$HOME/Downloads/$4" HIDE="$5"
  say "$T: language $2"; clean; lang "$2" "$3"
  rm -rf "$D" "$D.zip"; curl -fsSL -o "$D.zip" "$REL/$Z.zip"
  echo "checksum: $(shasum -a 256 "$D.zip" | cut -c1-64) / listed: $(grep -F "  $Z.zip" /tmp/SHA256SUMS.txt | cut -c1-64)"
  xattr -w com.apple.quarantine "0083;$(printf %x "$(date +%s)");Safari;$(uuidgen)" "$D.zip"; xattr -l "$D.zip"
  open -a "Archive Utility" "$D.zip"; for i in $(seq 1 60); do [ -f "$D/uninstall.command" ] && break; sleep 1; done; sleep 5
  ls -la@ "$D" | head -24; echo "files carrying the mark: $(find "$D" -xattrname com.apple.quarantine 2>/dev/null | wc -l | tr -d ' ') of $(find "$D" | wc -l | tr -d ' ')"
  open "$D"; sleep 5; shot "$T-1-folder"
  say "$T: double-click install.command"
  # 被拦住时 open 自己会一直等到提示关掉，所以放到后台。
  (lim 900 open "$D/install.command" >/dev/null 2>&1 &); sleep 10; shot "$T-2-double-click"; wins; tree CoreServicesUIAgent 40 40 8; tree Terminal 30 24 6
  if pgrep -f "^/bin/bash .*/install\.command" >/dev/null; then echo "NOT BLOCKED: the installer is running"; sleep 25; shot "$T-2b-not-blocked"; killall Terminal; clean; else echo "the installer is not running (blocked)"; fi
  pressb CoreServicesUIAgent "Done|完成|完了|OK|好"; sleep 2
  say "$T: System Settings"
  open "x-apple.systempreferences:com.apple.settings.PrivacySecurity.extension"; sleep 9; shot "$T-3-settings"
  anyway "install.command" | tail -4; lim 40 osascript "$LAB/bottom.applescript"; sleep 2; shot "$T-4-settings-open-anyway"
  local OUT LABEL; OUT="$(anyway "install.command" press)"; echo "$OUT" | tail -4; LABEL="$(echo "$OUT" | sed -n 's/^button: //p' | head -1)"; echo "label: [$LABEL]"
  sleep 5; shot "$T-5-confirm"; wins; tree CoreServicesUIAgent 40 40 8; sheet
  if [ -n "$LABEL" ]; then pressb CoreServicesUIAgent "Open Anyway|仍要打开|このまま開く"; sleep 6; shot "$T-6-password"; wins; tree SecurityAgent 20 30 8; fi
  key 53; sleep 2; key 53; sleep 2; pressb CoreServicesUIAgent "Done|完成|完了|OK|好"; shot "$T-7-cancelled"; wins
  killall "System Settings" 2>/dev/null; pgrep -x Terminal >/dev/null && { echo "Terminal is open after cancel"; killall Terminal; clean; }
  say "$T: Terminal"
  if [ "$HIDE" = hide ]; then for n in /opt/homebrew/bin/node /usr/local/bin/node; do [ -e "$n" ] && sudo mv "$n" "$n.hidden"; done; echo "node now: $(zsh -lic 'command -v node' 2>/dev/null)"; fi
  term "bash ~/Downloads/$Z/install.command"; sleep 8; shot "$T-8-terminal-asks"
  if [ "$HIDE" = hide ]; then lim 10 osascript -e 'tell application "System Events" to keystroke "y"' -e 'tell application "System Events" to key code 36' >/dev/null; fi
  for i in $(seq 1 90); do [ -n "$(health)" ] && break; sleep 2; done; sleep 5; shot "$T-9-terminal-done"
  echo "health: $(health)"; echo "marks in the installed copy: $(find "$HOME/Library/Application Support/OfficeToolbox" -xattrname com.apple.quarantine 2>/dev/null | wc -l | tr -d ' ')"
  ls "$HOME/Library/Application Support/OfficeToolbox/app/runtime/bin" 2>&1 | head -3; ls -la@ "$HOME/Desktop" | head -8; ls "$HOME/Applications" "$HOME/Library/Services" 2>&1 | head -12
  say "$T: desktop launcher"
  (lim 120 open "$HOME/Desktop/$6" >/dev/null 2>&1 &); sleep 12; shot "$T-10-desktop-launcher"; wins; tree CoreServicesUIAgent 30 20 8
  killall Safari 2>/dev/null
  (lim 120 open "$HOME/Applications/$7" >/dev/null 2>&1 &); sleep 10; shot "$T-11-pdf-app"; wins; killall Safari 2>/dev/null
  say "$T: uninstall"
  (lim 600 open "$D/uninstall.command" >/dev/null 2>&1 &); sleep 9; shot "$T-12-uninstall-double-click"; tree CoreServicesUIAgent 30 20 8; pressb CoreServicesUIAgent "Done|完成|完了|OK|好"
  killall Terminal 2>/dev/null; sleep 3
  term "bash ~/Downloads/$Z/uninstall.command"; sleep 12; shot "$T-13-uninstall-terminal"; echo "health after uninstall: [$(health)]"; ls "$HOME/Library/LaunchAgents" 2>&1 | head -5
  killall Terminal 2>/dev/null
  if [ "$HIDE" = hide ]; then for n in /opt/homebrew/bin/node /usr/local/bin/node; do [ -e "$n.hidden" ] && sudo mv "$n.hidden" "$n"; done; fi
}
say "words of the system"
U=/System/Library/CoreServices/CoreServicesUIAgent.app/Contents/Resources; ls "$U" | grep -i "loctable\|zh\|ja" | head -20
for f in "$U"/*.loctable; do for l in zh_CN ja en; do echo "-- $(basename "$f") $l"; plutil -extract $l xml1 -o - "$f" 2>/dev/null | grep "<string>" | grep -i "Open Anyway\|仍要\|このまま\|Trash\|废纸篓\|ゴミ箱\|Not Opened\|未打开\|開いていません\|Done\|完成\|完了\|恶意\|マルウェア" | sort -u | head -30; done; done
find /System/Library/ExtensionKit/Extensions /System/Library/PreferencePanes -ipath "*Security*" -name "*.loctable" 2>/dev/null | head -8 | while read -r f; do for l in zh_CN ja en; do echo "-- $f $l"; plutil -extract $l xml1 -o - "$f" 2>/dev/null | grep "<string>" | grep -i "Open Anyway\|仍要打开\|このまま開く\|was blocked\|已阻止\|ブロック" | sort -u | head -8; done; done
pass zh zh-Hans-CN zh_CN OfficeToolbox-0.17.0-macOS hide "办公工具箱.command" "PDF 工具.app"
pass ja ja-JP ja_JP OfficeToolbox-0.17.0-macOS-ja keep "オフィスツールボックス.command" "PDF ツール.app"
exit 0
