WPS / Microsoft Office 免费开源工具箱：公文格式、删除空白页、表格体检、数据脱敏、PDF 合并与整理、日本邮编和日本年号。

<p align="center">
  <img src="docs/images/banner.png" alt="牛马之友 · 办公工具箱" width="100%">
</p>

<h1 align="center">牛马之友 · 办公工具箱</h1>

<p align="center">
  给 WPS 和 Microsoft Office 用的免费工具箱：排版、表格整理、做 PPT 都能一键完成。<br>
  不注册，不联网也能用；AI 是可选功能。
</p>

<p align="center">
  <b>简体中文</b> ｜ <a href="README.ja.md">日本語</a> ｜ <a href="README.en.md">English</a>
</p>

<p align="center">
  <img alt="License: GPL-3.0" src="https://img.shields.io/badge/license-GPL--3.0-blue">
  <img alt="WPS / Microsoft Office" src="https://img.shields.io/badge/WPS%20%7C%20Microsoft%20Office-supported-2e7d32">
  <img alt="Windows / macOS" src="https://img.shields.io/badge/Windows-%E2%9C%93-0078d4"> <img alt="macOS beta" src="https://img.shields.io/badge/macOS-beta-888">
  <img alt="中文 / 日本語" src="https://img.shields.io/badge/UI-%E4%B8%AD%E6%96%87%20%7C%20%E6%97%A5%E6%9C%AC%E8%AA%9E-orange">
</p>

## 下载

**不想先装？** 在[网页试用](https://app.zhizhuai.top:8715/more/toolbox/?lang=zh)里用示例文件点着试几个功能，不用安装。

| 你的电脑 | 点这里下载 | 装法 |
|---|---|---|
| Windows 10 / 11（64 位） | [中文版](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-Windows-x64.zip) · [日文版](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-Windows-x64-ja.zip) · [英文版](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-Windows-x64-en.zip) | 解压，双击 `Start.cmd`，选 WPS 或 Office |
| Mac（测试版） | [中文版](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS.zip) · [日文版](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS-ja.zip) · [英文版](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS-en.zip) | 解压，双击 `install.command` |

第一次打开时系统会提醒一次，怎么点见[安装](#安装)。装好后完全退出 WPS / Office 再打开，顶部就有“办公工具箱”。
[下载页](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/tag/v0.17.0)里的 Source code 是源代码，不用下。

## 这是什么

上班天天和文档、表格、PPT 打交道，很多操作其实就是那几步：删空白页、统一格式、去掉重复行、给每页加页码……
**牛马之友**把这些常用但费时间的操作做成按钮，装好后出现在 WPS 和 Office 顶部，点一下就做完。

- **一键完成**：200 多个按钮，按“文字 / 表格 / 演示”分好类，不用记菜单在哪里。
- **先确认再处理**：能不能撤销，要看是哪个程序、哪个功能，WPS 表格的工具写入通常不能用 Ctrl+Z 恢复。重要文件先备份，并核对输出位置。
- **数据留在本机**：排版、整理、模板、文件处理都在你自己的电脑上运行，不上传。
- **中文、日文、英文**：三种界面都有，在设置里切换。中国公文、日本商务文书、日本年号、审批盖章栏、竖排都考虑到了。
- **AI 可选**：想用 AI 写作、翻译时，接入你自己的 API；不接也不影响其他功能。

> 现在是公开测试版（0.17.0）。Windows + WPS 测得最多；Microsoft Office 版在 Windows 的 Microsoft 365 里逐个工具测过。Mac 版测过安装、PDF、右键菜单、图片转文字和卸载，也在 Mac 版 WPS（中国版和国际版）里逐个用过工具；Mac 版 Office 里的按钮还没有测过。用于重要文件前请先备份。

## 0.17.0 的变化

- **Word、Excel、PowerPoint 打开就有**：顶部会自动出现“办公工具箱”标签，不用每次去点“加载项”；点“打开工具箱”，右侧出现侧栏。
- **PDF 工具**：合并、拆分、整理页面、压缩、水印、页码、盖章和骑缝章、签名、提取文字和图片、去空白页，不用先打开文档。
- **流程**：把几个步骤存成一个按钮，可以处理当前文档，也可以一次处理很多文件；只改副本，坏文件会单独记下来。
- **找功能**：输入想做的事，直接找到按钮。登录 Windows 后自动准备好，桌面和右键菜单也能打开 PDF 工具。
- **升级更省事**：新版解压到新的文件夹，双击 `Start.cmd`，会自动停掉以前的那一份，并搬来设置、卡片和流程。
- **英文界面**：按钮、提示、结果和说明书都有英文，另有英文安装包。
- **说明书重写**：中文、日文、英文各一份，装在安装包里。

测过什么、还没测什么，见[验收记录](docs/验收记录-0.17.0.md)。

## 功能一览

<p align="center"><img src="docs/images/features.png" alt="功能一览" width="100%"></p>

| | 常用功能（举例） |
|---|---|
| **文字** | 删除空白页、正文排版、中国公文格式（GB/T 9704）、日文商务文书、目录、表格美化、去水印、金额转人民币大写、Word 转 PPT |
| **检查与校对** | 发送前检查（批注、修订、作者信息）、错别字与标点、日文敬体和简体互相转换、比较两个文档、图表自动编号、修复多级编号 |
| **表格** | 聚光灯、表格体检（查不到、求和不对的原因）、常用公式、删除重复行、文本转数字、两表核对、工资条、敏感信息打码 |
| **数据工具** | 号码校验（统一社会信用代码、身份证、日本法人号码）、合并多个工作簿、万元显示、批量二维码 / 条形码、考勤统计 |
| **演示** | 按大纲生成 PPT、12 套中日模板（带动画）、统一字体和标题、加页码、导出图片 / 长图、讲义打印、PPT 瘦身 |
| **文件与 PDF** | 图片转文字、PDF 转 Word、PDF 合并拆分、批量转 PDF、批量加水印、批量重命名、历史版本与自动备份、数据脱敏（可还原） |
| **日期与文书** | 插入今天日期（含日本年号）、算工作日（含中国调休、日本节假日）、审批盖章栏、常用语、日常文书模板、按名单批量生成 |
| **打印与传真** | 打印前检查、传真封面、信封、明信片收件人、地址标签 |
| **跨文档** | 粘贴栏、内容卡片、联动模块（原内容改了，别的文件一键更新） |
| **AI（可选）** | AI 对话、总结、续写、改写、中日翻译与商务敬语、帮写表格公式 |

完整清单见 [功能说明](docs/功能说明.md)。

## 宣传视频与说明书

![中文宣传视频封面](docs/promo/cover-zh.jpg)

[中文宣传视频（下载 MP4）](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.16.0/niuma-toolbox-promo-zh-v2.mp4)

[使用说明书 PDF](docs/guide-zh.pdf) · [详细功能参考 PDF](docs/manual-zh.pdf) · [宣传文案](docs/promo/宣传视频文案-20261126.md)

视频是 0.16.0 时录的，按钮位置和现在大致相同。

## 数据脱敏与新增工具

- **MCP 自动脱敏**：agent 通过工具箱读取文档时，默认把已识别的个人信息和词表名称换成代号，写回时恢复原文。对应表只留在会话内存中；不能拦截 agent 直接读取其他文件。
- **脱敏复制 / 还原粘贴**：先复制代号文本给网页 AI，再把回答中的代号还原后插入文档。发送前请检查结果，未知代号会保留并提示。
- **宏代码检查**：检查读取或手动粘贴的 VBA 代码，不执行宏；能不能直接读取，要看 WPS / Office 的权限设置。
- **日本邮编 ↔ 地址**：使用日本邮政数据查日本邮编和地址，表格里可以一列批量转换，支持手动更新；无法匹配的结果会标记。

## 详细说明书与问题反馈

第一次用，先看[使用说明书](docs/manual/guide-zh.md)（[PDF](docs/guide-zh.pdf)、[Word](docs/guide-zh.docx)）：安装、常用功能、PDF、流程、故障处理。
想查某个按钮的步骤、选项和限制，看[详细功能参考](docs/manual/zh.md)（[PDF](docs/manual-zh.pdf)）。两份都放在安装包里。
问题和建议统一提交到 [GitHub Issues](https://github.com/zhufu0801-sudo/niuma-toolbox/issues)，请按模板写明 WPS / Office 的版本、操作步骤和提示原文，并先删除文档、日志中的敏感信息。

## 安装

1. 到 [Releases](https://github.com/zhufu0801-sudo/niuma-toolbox/releases) 下载最新版：
   - Windows：`OfficeToolbox-版本号-Windows-x64.zip`（日文界面选 `-ja`，英文界面选 `-en`）
   - macOS：`OfficeToolbox-版本号-macOS.zip`（测试版）
2. **Windows**：解压后双击 `Start.cmd`，选择装到 WPS、Microsoft Office，或者两个都装。
   **macOS**：双击 `install.command`，第一次会被系统拦下，按下面的方法放行。
3. 完全退出 WPS / Office 再重新打开，顶部会出现“办公工具箱”标签。Microsoft Office（Windows）里，打开文件后过几秒会自动出现；没有出现时，点“开始”→“加载项”→“办公工具箱”。WPS 第一次打开文字、表格、演示时，可能各问一次是否信任加载项 WpsCoachWriter、WpsCoachSheets、WpsCoachSlides（地址是 127.0.0.1，就是这台电脑）：这是办公工具箱，点“确定”以后不再问。

**第一次打开时的安全提示**

安装包还没有做代码签名，从网上下载后第一次打开，系统会提醒一次。请只从本仓库的 Releases 下载，可以用同一页的 `SHA256SUMS.txt` 核对。

- **Windows**：电脑不显示扩展名时，文件名只写着 `Start`。出现“打开文件 - 安全警告”（发布者未知）时点“运行”。如果是蓝色的“Windows 已保护你的电脑”，点“更多信息”→“仍要运行”。
- **macOS 15 以上**：提示“未打开”时点“完成”，不要点“移到废纸篓”。然后打开“系统设置”→“隐私与安全性”，拉到最下面，在 `install.command` 旁边点“仍要打开”，再确认一次并输入登录密码。
- **macOS 14 以前**：右键点 `install.command` →“打开”。
- **不想进系统设置**：打开“终端”，输入 `bash` 和一个空格，把 `install.command` 拖进窗口，按回车。

公司电脑不让打开时，请找管理员，不要关掉安全功能。

**Mac 和 Windows 的差别**：工具、PDF、流程、做 PPT 都一样。Mac 的 Office 里那一栏不会自动出现，每次点“开始”→“加载项”→“办公工具箱”；右键菜单在“快速操作”里；不能在 WPS 里把 Office 文件转成 PDF 再合并。

**系统要求**
- WPS Office（个人版或企业版）。
- 或者 Microsoft 365 / Office 2021 以上的 Word、Excel、PowerPoint。
- Windows 10 / 11（64 位）或 macOS 11 以上。

**说明**
- 安装 Office 版时，要信任一个只给本机（localhost）用的证书，安装程序会提示。
- 卸载：双击 `Uninstall.cmd`。Mac 上打开“终端”，输入 `bash` 和一个空格，把 `uninstall.command` 拖进窗口，按回车。文档和备份保留；Windows 卸载会删除保存的 AI 设置与 API Key，普通设置和卡片保留。Mac 的保留规则见说明书。

## 隐私

- 除 AI 以外，所有功能都在本机完成，不收集、不上传你的文档。
- 用 AI 时，内容会发给你自己选的服务商。发送前会先自动隐藏手机号、身份证号等个人信息，也可以用 [隐私插件](plugins/README.md) 加上公司自己的规则。
- 不自动更新，不自动发送邮件或传真，不自动打印。

邮编数据更新、版本检查和初次下载组件可能联网；脱敏不是检出所有敏感信息的保证，发送前仍需检查。

## 开发

```bash
git clone https://github.com/zhufu0801-sudo/niuma-toolbox.git
cd niuma-toolbox
npm ci
npm test        # 运行全部自动测试
npm start       # 启动本机服务
```

- 需要 Node.js 22 或以上。
- 代码结构：
  - `server.mjs`、`lib/`：本机服务。负责文件处理、OCR、PDF、AI 转发，以及日文分词等。
  - `public/`：WPS 加载项界面和各个工具，模块说明在 [`public/tools/README.md`](public/tools/README.md)。
  - `public/office/`：Microsoft Office 加载项。
  - `test/`：自动测试。
- 新加功能时请一起加自动测试；界面文字用中文写，日文翻译放在 `public/i18n-ja-extra.js`，英文放在 `public/i18n-en.js`。

欢迎提 Issue 报告问题、提建议。提问题时请写清楚：WPS 或 Office 的版本、操作步骤、看到了什么提示。

## 常见问题

### 收费吗？要注册吗？

免费，不用注册，代码按 GPL-3.0 公开。AI 是可选的，要用时接自己的 API，费用由那家服务商收。

### WPS 和 Microsoft Office 都能用吗？

Windows 上都能用；有些按钮只在 WPS 里有。Mac 版是测试版：Mac 版 WPS 里的工具逐个用过，Mac 版 Office 里的按钮还没有测过。

### WPS 文字里怎么一次删掉空白页？

先保存文档，在“办公工具箱”里点“删除空白页”，看过确认的范围再执行。它只删整页没有内容的页。这个按钮只在 WPS 文字里有；PDF 用“PDF 工具”里的“去空白页”。

### 文件会上传吗？不联网能用吗？

文件不上传，排版、表格和 PDF 都在自己的电脑上处理，不联网也能用。只有你接了 AI 并使用它时，内容才会发给你选的服务商。

## 许可证

本项目使用 [GNU GPL v3.0](LICENSE)。你可以自由使用、修改和再发布。如果你把修改后的版本发给别人，也要按 GPL-3.0 公开源代码。

第三方组件的许可证见 `THIRD-PARTY-NOTICES.txt`，例如：
- pdf-lib（MIT）
- kuromoji（Apache-2.0）
- docx、exceljs、jszip、pptxgenjs 等

“WPS”是金山办公的商标，“Microsoft Office”是微软的商标。本项目和这两家公司没有关系。

本项目自有代码使用 GPL-3.0；第三方文件仍适用各自许可证。[WPS SDK 许可](WPS-SDK-LICENSE.txt) 原样保留，包含不得修改或单独销售的限制，不适用本项目代码的 GPL 授权。

## 免责声明

本软件按原样提供，不附带任何担保。商务模板、金额大写、号码校验等只是辅助，正式使用前请自己核对；电子印章只是图片，没有电子签名的法律效力。
