办公工具箱 0.17.0 · macOS 中文版（测试版）

安装
1. 解压后双击“install.command”。它还没有苹果的签名，第一次会被系统拦下，按你的 macOS 版本放行：
   - macOS 15 以上：提示“未打开”时点“完成”（不要点“移到废纸篓”）。打开“系统设置”→“隐私与安全性”，拉到最下面，在“install.command”旁边点“仍要打开”，再确认一次，输入登录密码。
   - macOS 14 以前：右键点“install.command”→“打开”。
   - 不想进系统设置：打开“终端”，输入 bash 和一个空格，把“install.command”拖进窗口，按回车。
2. 按提示选择装到 WPS 还是 Microsoft Office。电脑上没有 Node.js 时，会问你要不要从官网 nodejs.org 下载（免费）。
3. 装到 Microsoft Office 时，macOS 会要你输入登录密码，用来信任只给本机用的证书。
4. 完全退出并重新打开 WPS 或 Word / Excel / PowerPoint：
   - WPS：顶部出现“办公工具箱”标签。
   - Microsoft Office：每次打开后点“开始”→“加载项”→“办公工具箱”；旧版在“插入”→“加载项”→“我的加载项”里。
     Windows 版会自动出现在顶上，Mac 版现在还做不到。

说明
- 合并、整理 PDF 可以直接打开“应用程序”文件夹里的“PDF 工具”，不用先打开文档。
- 在“访达”里选中 PDF 或图片，点右键 →“快速操作”，可以直接合并、加页码、盖章、压缩，或者把图片转成 PDF。
- 工具箱没反应时，双击桌面的“办公工具箱.command”，会重新启动。
- 图片转文字用 macOS 自带的文字识别：中文需要 macOS 11 以上，日文需要 macOS 13 以上。
- WPS 的 Mac 版对加载项的支持随版本不同；顶部没有出现标签时，请把 WPS 更新到最新版。
- 使用说明书.pdf 里的按钮和操作两种系统相同；安装、卸载请以本文件为准。

测试情况
安装、本机服务、PDF、右键菜单、图片转文字和卸载，在 GitHub 的 Mac 上自动测过。Mac 版 WPS 和 Mac 版 Office 里的按钮还没有在真的 Mac 上测过。重要文件请先备份。

卸载
打开“终端”，输入 bash 和一个空格，把“uninstall.command”拖进窗口，按回车。设置、AI 配置和备份会保留；要全部删除，再把“资源库/Application Support/OfficeToolbox”文件夹移到废纸篓。

AI 是可选功能，用的时候内容会发给你选的服务商。
