#!/bin/bash
# 办公工具箱 Mac 版卸载：从 WPS 和 Microsoft Office 里移除、停止本机服务。设置、AI 配置和备份文件保留，需要时可手动删除。
cd "$(dirname "$0")"
APP="$HOME/Library/Application Support/OfficeToolbox/app"
# 用哪种语言：指定了 TOOLBOX_LANG 就用它；日文版、英文版安装包用自己的语言；其余看系统语言。
if [ -n "${TOOLBOX_LANG:-}" ]; then case "$TOOLBOX_LANG" in ja*) L=ja;; en*) L=en;; *) L=zh;; esac
elif grep -q "ui:{language:'ja'" "$APP/lib/settings.mjs" 2>/dev/null; then L=ja
elif grep -q "ui:{language:'en'" "$APP/lib/settings.mjs" 2>/dev/null; then L=en
else case "${LANG:-}" in ja*) L=ja;; *) L=zh;; esac; fi
export TOOLBOX_LANG="$L"
NODE=""
for n in "$APP/runtime/bin/node" /opt/homebrew/bin/node /usr/local/bin/node "$(command -v node 2>/dev/null || true)"; do if [ -n "$n" ] && [ -x "$n" ] && [ "$("$n" -p 'process.versions.node.split(".")[0]' 2>/dev/null || echo 0)" -ge 22 ] 2>/dev/null; then NODE="$n"; break; fi; done
if [ -z "$NODE" ] || [ ! -f "$APP/lib/mac-install.mjs" ]; then
  launchctl bootout "gui/$(id -u)" "$HOME/Library/LaunchAgents/com.officetoolbox.server.plist" 2>/dev/null; rm -f "$HOME/Library/LaunchAgents/com.officetoolbox.server.plist"
  case "$L" in ja) echo "ローカルサービスを停止しました。";; en) echo "The local service was stopped.";; *) echo "已停止本机服务。";; esac; exit 0
fi
"$NODE" "$APP/lib/mac-install.mjs" uninstall --app "$APP"
rm -f "$HOME/Desktop/办公工具箱.command" "$HOME/Desktop/オフィスツールボックス.command" "$HOME/Desktop/Office Toolbox.command"
case "$L" in ja) echo "プログラム本体を削除するには、このフォルダーをゴミ箱に入れてください：$HOME/Library/Application Support/OfficeToolbox";; en) echo "To remove the program files too, move this folder to the Trash: $HOME/Library/Application Support/OfficeToolbox";; *) echo "如果要连程序一起删除，请把这个文件夹移到废纸篓：$HOME/Library/Application Support/OfficeToolbox";; esac
