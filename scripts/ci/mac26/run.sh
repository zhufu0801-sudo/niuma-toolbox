#!/bin/bash
# 试验用（不合并）：macOS 26 的 Safari 打开本机网页是空白的，查是网页的问题还是测试机不画网页内容。
set -uo pipefail
cd "$(dirname "$0")"; LAB="$(pwd)"; ROOT="$LAB/../../.."; N=0
shot(){ N=$((N+1)); screencapture -x -t jpg /tmp/s.jpg; sips -s format jpeg -s formatOptions 60 /tmp/s.jpg --out /tmp/s2.jpg >/dev/null 2>&1; echo "@@SHOT-BEGIN $(printf %03d $N)-$1.jpg@@"; base64 -b 120 -i /tmp/s2.jpg; echo "@@SHOT-END@@"; }
lim(){ perl -e 'alarm shift; exec @ARGV' "$@" 2>&1; }
page(){ echo "== $1 $2"; open -a Safari "$2"; sleep 12; shot "$1-12s"; [ -n "${3:-}" ] && { sleep 25; shot "$1-37s"; }; lim 60 osascript "$LAB/ax.applescript" Safari tree 22 | grep -iE "AXStaticText|AXHeading|AXButton|AXWebArea" | cut -c1-160 | head -40; killall Safari; sleep 3; }
sw_vers; system_profiler SPDisplaysDataType | head -20
mkdir -p /tmp/plain; echo '<!doctype html><meta charset="utf-8"><title>plain</title><h1>Plain page 普通网页</h1><p>control</p>' > /tmp/plain/index.html
(cd /tmp/plain && python3 -m http.server 8099 >/dev/null 2>&1 &)
(cd "$ROOT" && node server.mjs >/tmp/server.log 2>&1 &) ; sleep 6; curl -s http://127.0.0.1:39127/api/health; echo
page control-local http://127.0.0.1:8099/ long
page control-web https://example.com/
page pdf "http://127.0.0.1:39127/pdf.html?lang=zh" long
page settings "http://127.0.0.1:39127/settings.html?lang=zh"
