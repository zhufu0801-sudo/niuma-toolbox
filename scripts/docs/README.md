# 说明书维护

两种说明书，原稿都在 `docs/manual`：

- `guide-zh.md`、`guide-ja.md`：先看的使用说明书（安装、常用功能、PDF、流程、故障处理），`---PAGE---` 表示换页。
- `zh.md`、`ja.md`、`en.md`：逐个按钮的详细功能参考。

改了原稿后，从项目根目录运行：

```text
node scripts/docs/build-manual.mjs --out docs
```

生成 `docs` 下的 PDF 和 DOCX，安装包和 README 用的就是这些；`docs/manual/built-from.json` 记着原稿的指纹，改了原稿没重新生成时自动测试会报错。不加 `--out` 时生成到 `release/docs`。Linux 上先装 `fonts-noto-cjk`。中文、日文非表格行的引号和全角括号必须成对；构建时会检查。

本轮说明书的编写脚本及输入快照保存在 `scripts/docs/authoring`。需要从这些输入重新生成 Markdown 时运行：

```text
node scripts/docs/authoring/write-manuals.cjs
```

这会覆盖三语 Markdown，先保存其中的手工修改。`inventory.json` 是编写时的功能和翻译快照，不会自动随产品代码更新；功能改动需同时维护说明书和编写输入。步骤解析仅在引号外的 ` → ` 处分隔，不会拆开引号内的菜单路径。

发布用的打包流程（GitHub 上的 Windows、Mac）直接用 `docs` 里的成品（`--manual-dir docs`）。在自己电脑上打包、没指定 `--manual-dir` 时，先在临时目录重新生成；只有缺少中日文字体（生成器退出码 78）时，才改用 `release/docs` 或 `docs` 里现成的 PDF，并输出警告；其他错误仍会中止。可以用 `MANUAL_FONT` 和 `MANUAL_FONT_NAME` 指定已安装的字体。

Windows 的成功构建与模拟缺字体测试不代表 macOS 已验证。每次发布前，须确认对应代码提交的 GitHub Actions「自动测试」和「打 Mac 安装包」成功；具体运行链接记入当次验收记录。Mac runner 的打包、安装测试不代表 Mac 上的 WPS / Microsoft Office 功能已实测。
