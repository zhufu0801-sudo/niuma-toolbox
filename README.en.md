Free open-source toolbox for WPS / Microsoft Office: document formatting, blank-page removal, spreadsheet checks, data masking, PDF tools and Japanese office tools.

<p align="center">
  <img src="docs/images/banner-en.png" alt="Niuma Toolbox" width="100%">
</p>

<h1 align="center">Niuma Toolbox · Office Toolbox</h1>

<p align="center">
  A free productivity toolbox for WPS Office and Microsoft Office: one-click formatting, spreadsheet cleanup and slide making.<br>
  No sign-up, works offline. AI is optional.
</p>

<p align="center">
  <a href="README.md">简体中文</a> ｜ <a href="README.ja.md">日本語</a> ｜ <b>English</b>
</p>

<p align="center">
  <img alt="License: GPL-3.0" src="https://img.shields.io/badge/license-GPL--3.0-blue">
  <img alt="WPS / Microsoft Office" src="https://img.shields.io/badge/WPS%20%7C%20Microsoft%20Office-supported-2e7d32">
  <img alt="Windows" src="https://img.shields.io/badge/Windows-%E2%9C%93-0078d4"> <img alt="macOS beta" src="https://img.shields.io/badge/macOS-beta-888">
</p>

## Download

**Want to look first?** [Try it in your browser](https://app.zhizhuai.top:8715/more/toolbox/?lang=en): a few of the tools with sample files, nothing to install.

The interface is in English, Chinese and Japanese. The packages differ only in the default language and the manuals inside; you can change the language in Settings.

| Your computer | Download | How to install |
|---|---|---|
| Windows 10 / 11 (64-bit) | [English](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-Windows-x64-en.zip) · [Chinese](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-Windows-x64.zip) · [Japanese](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-Windows-x64-ja.zip) | Unzip, double-click `Start.cmd`, choose WPS or Office |
| Mac (beta) | [English](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS-en.zip) · [Chinese](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS.zip) · [Japanese](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.17.0/OfficeToolbox-0.17.0-macOS-ja.zip) | Unzip, double-click `install.command` |

The system warns once the first time; see [Install](#install) for what to press. Then quit WPS / Office completely and open it again to see the new tab.
On the [release page](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/tag/v0.17.0), the "Source code" files are for developers and are not needed.

## What is it?

Office work is full of small, repetitive steps: deleting blank pages, unifying fonts, removing duplicate rows, numbering slides…
**Niuma Toolbox** ("牛马之友", a friend for hard-working office workers) turns these steps into buttons. They appear on a new tab in WPS and Microsoft Office, and each one does its job with a single click.

- **One click**: 200+ tools grouped by Writer / Spreadsheet / Presentation.
- **Review before applying**: undo depends on the host and feature. WPS spreadsheet tool writes generally cannot be undone with Ctrl+Z. Back up important files and check output locations.
- **Your files stay on your PC**: formatting, cleanup, templates and file conversion all run locally.
- **English, Chinese and Japanese**: change the interface language in Settings. It also covers Chinese official-document format (GB/T 9704), Japanese business documents, Japanese era dates, seal boxes, vertical text and postcard addressing.
- **Optional AI**: bring your own API key for AI writing and translation. Everything else works without it.

> Public beta (0.17.0). Windows + WPS is the most tested setup. The Microsoft Office version was tested tool by tool in Microsoft 365 for Windows; on macOS, installation, PDF tools, the Finder menu, text recognition, and uninstall were tested, and the tools were used one by one in WPS for Mac (international and Chinese editions). The buttons inside Office for Mac have not been tested. Back up important files first.

## What changed in 0.17.0

- **Ready when Word, Excel or PowerPoint opens**: the toolbox tab appears by itself, with no trip to Add-ins each time. "Open toolbox" shows the side pane on the right.
- **PDF tools**: merge, split, organize pages, compress, watermark, page numbers, stamps, signatures, text and image extraction, blank-page removal. No document needs to be open.
- **Workflows**: save several steps as one button and run it on the current document or on many files. Only copies are changed, and files that fail are listed separately.
- **Find a feature**: type what you want to do. The toolbox gets ready at Windows sign-in, and PDF tools also open from the desktop and the right-click menu.
- **Easier upgrades**: extract the new version into a new folder and double-click `Start.cmd`. It stops the older copy and brings over its settings, cards and workflows.

What was tested and what was not is listed in the [acceptance record](docs/验收记录-0.17.0.md) (Chinese).

## Features

| | Highlights |
|---|---|
| **Writer** | Delete blank pages, body text formatting, Chinese official-document format, Japanese business letters, table of contents, table styling, remove watermarks, Word → PowerPoint |
| **Proofing** | Pre-send check (comments, tracked changes, author info), typo & punctuation check, Japanese style conversion (desu/masu ⇄ de-aru, no AI), compare documents, figure/table captions, fix heading numbering |
| **Spreadsheet** | Row/column spotlight, sheet health check, formula helper, remove duplicates, text → numbers, compare two tables, payslips, mask personal data |
| **Data tools** | ID number validation (China USCC, Japanese corporate number, etc.), merge workbooks, show amounts in 10k / thousands, batch QR codes & barcodes, attendance summary |
| **Presentation** | Outline → slides, 12 bilingual templates with animations, unify fonts and titles, slide numbers, export slides as images or one long image, handouts, slim down file size |
| **Files & PDF** | OCR, PDF → Word, merge/split PDFs, batch PDF export, batch watermark, batch rename, version history and auto-backup, data masking (reversible) |
| **Dates & forms** | Insert today's date, business-day calculator (China & Japan holidays), seal boxes, stock phrases, form templates, mail merge from Excel |
| **Print & fax** | Pre-print check, fax cover sheets, envelopes, Japanese postcards, address labels |
| **Cross-document** | Paste bar, content cards, linked modules that update across files |
| **AI (optional)** | Chat, summarize, continue, rewrite, Chinese ⇄ Japanese translation and business keigo, formula writing |

## Videos and manuals

![Niuma Toolbox promotional video](docs/promo/cover-zh.jpg)

[Chinese promo video (download MP4)](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.16.0/niuma-toolbox-promo-zh-v2.mp4) · [Japanese promo video (download MP4)](https://github.com/zhufu0801-sudo/niuma-toolbox/releases/download/v0.16.0/niuma-toolbox-promo-ja-v2.mp4)

[English reference manual PDF](docs/manual-en.pdf)

The videos were recorded with 0.16.0; the buttons are in roughly the same places today.

## Masking and additional tools

- **Automatic MCP masking**: enabled by default when an agent reads through the toolbox. Recognized personal data and word-list names become codes; writes restore their original values. Maps stay in session memory. This cannot intercept an agent reading files through other routes.
- **Masked copy / restored paste**: copy coded text to a web AI, then restore codes in its reply before inserting it. Inspect the text before sending; unknown codes remain with a warning.
- **Macro checking**: statically checks VBA read from the host or pasted manually. It does not execute macros; direct access depends on host permissions.
- **Japanese addresses ↔ postal codes**: look up Japan Post data or convert spreadsheet ranges, update data manually, and mark unmatched results.

## Detailed manuals and support

Start with the [User Guide](docs/manual/guide-en.md) ([PDF](docs/guide-en.pdf), [Word](docs/guide-en.docx)). For steps, options, limits and recovery of every button, read the [Feature Reference](docs/manual/en.md) ([PDF](docs/manual-en.pdf), [Word](docs/manual-en.docx)).
Both are in the English package; the Chinese and Japanese packages include them in their own language.
Report problems and suggestions through [GitHub Issues](https://github.com/zhufu0801-sudo/niuma-toolbox/issues). Include the host version, steps and exact message using the issue template, and remove sensitive information from documents and logs first.

## Install

1. Download the latest release from [Releases](https://github.com/zhufu0801-sudo/niuma-toolbox/releases):
   - Windows: `OfficeToolbox-<version>-Windows-x64.zip`
   - macOS (beta): `OfficeToolbox-<version>-macOS.zip`
2. **Windows**: unzip and double-click `Start.cmd`, then choose WPS, Microsoft Office, or both.
   **macOS**: double-click `install.command`. macOS stops it the first time; allow it as described below.
3. Quit WPS / Office completely and open it again. A new "Office Toolbox" tab appears at the top. In Microsoft Office on Windows it appears by itself a few seconds after you open a file; if it does not, click Home > Add-ins > 办公工具箱. WPS may ask once each in Writer, Spreadsheets and Presentation whether to trust the add-in WpsCoachWriter, WpsCoachSheets or WpsCoachSlides (its address is 127.0.0.1, your own computer). That is this toolbox; after you accept, it does not ask again.

**Security message the first time**

The packages are not code-signed yet, so the system warns once after a download. Download only from the Releases page of this repository; `SHA256SUMS.txt` on the same page lets you check the file.

- **Windows**: if file extensions are hidden, the file is shown as `Start`. At "Open File - Security Warning" (unknown publisher), choose **Run**. If you see the blue "Windows protected your PC", choose **More info**, then **Run anyway**.
- **macOS 15 or later**: at "Not Opened", choose **Done**, not **Move to Trash**. Open System Settings > Privacy & Security, scroll to the bottom, click **Open Anyway** next to `install.command`, confirm once more and enter your login password.
- **macOS 14 or earlier**: right-click `install.command` and choose **Open**.
- **Without System Settings**: open Terminal, type `bash` and a space, drag `install.command` into the window, and press Return.

If a company computer refuses, ask your administrator. Do not turn security features off.

**Mac and Windows differences**: the tools, PDF, workflows, and slide maker are the same. In Office for Mac the tab does not appear by itself, so open it each time from Home > Add-ins; the context menu is under Quick Actions; converting Office files to PDF inside WPS before merging is not available.

**Requirements**
- WPS Office, or the Word, Excel and PowerPoint apps from Microsoft 365 / Office 2021 or later.
- Windows 10 / 11 (64-bit) or macOS 11+.

**Notes**
- The Office add-in needs a certificate that is trusted only for localhost. The installer explains this step.
- To uninstall, double-click `Uninstall.cmd`. On Mac, open Terminal, type `bash` and a space, drag `uninstall.command` into the window, and press Return. Documents and backups remain. Windows removes saved AI settings and API keys while retaining ordinary settings and cards; see the manual for Mac retention details.

## Privacy

- Everything except AI runs on your computer. Your documents are not collected or uploaded.
- When you use AI, content goes only to the provider you configure. Phone numbers, ID numbers and other personal data are masked before sending. You can also add your own rules with a [privacy plugin](plugins/README.md).
- No auto-update, no automatic e-mail or fax sending, and no automatic printing.

Postal-data updates, version checks and initial component downloads may use the network. Masking does not guarantee detection of every sensitive item; inspect results before sending.

## Development

```bash
git clone https://github.com/zhufu0801-sudo/niuma-toolbox.git
cd niuma-toolbox
npm ci
npm test        # run all automated tests
npm start       # start the local service
```

Requires Node.js 22+.

Project layout:
- `server.mjs` and `lib/`: the local service (files, OCR, PDF, AI relay, Japanese tokenizer).
- `public/`: the WPS add-in. Module notes are in [`public/tools/README.md`](public/tools/README.md), in Chinese.
- `public/office/`: the Microsoft Office add-in.
- `test/`: the automated tests.

Issues and suggestions are welcome. When reporting a bug, include your WPS / Office version, the steps you took, and the message you saw.

## Questions and answers

### Is it free? Do I need an account?

It is free, needs no account, and the source is published under GPL-3.0. AI is optional: you connect your own API and pay that provider.

### Does it work in both WPS and Microsoft Office?

On Windows, yes; some buttons exist only in WPS. The Mac version is a beta: its tools were used one by one in WPS for Mac, but its buttons inside Office for Mac have not been tested yet.

### How do I delete blank pages in WPS Writer in one go?

Save the document, press the delete-blank-pages button on the toolbox tab, check the range shown, then confirm. Only pages with no content are removed. The button is for WPS Writer; for PDFs, use blank-page removal in the PDF tools.

### Are my files uploaded? Does it work offline?

Files are not uploaded: formatting, sheets and PDFs are handled on your own computer, offline too. Content goes to an AI provider only when you have set one up and use it.

## License

Niuma Toolbox is licensed under [GNU GPL v3.0](LICENSE). You may use, modify and redistribute it. If you distribute a modified version, you must release its source code under GPL-3.0.

Third-party licenses, such as pdf-lib (MIT) and kuromoji (Apache-2.0), are listed in `THIRD-PARTY-NOTICES.txt`.

"WPS" is a trademark of Kingsoft Office, and "Microsoft Office" is a trademark of Microsoft. This project is not affiliated with either company.

Project-owned code uses GPL-3.0; third-party files retain their own licenses. The unmodified [WPS SDK license](WPS-SDK-LICENSE.txt) includes restrictions on modification and standalone sale and is not replaced by this project’s GPL grant.

## Disclaimer

This software is provided "as is", without warranty of any kind.

- Business templates, amount-in-words conversion and ID validation are aids only. Check the results yourself before using them officially.
- Electronic seals are images only and are not legal electronic signatures.
