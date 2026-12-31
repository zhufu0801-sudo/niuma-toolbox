# Office Toolbox User Guide

Version 0.17.0 · English edition for 64-bit Windows · December 30, 2026

This guide helps you install the toolbox, find the everyday tools, and merge, arrange and stamp PDFs or build workflows. Steps, options and limits for every button are in the separate Feature Reference in your package. Buttons and steps are the same on a Mac; for installation and removal there, follow README.txt in the Mac package.

This is a public beta. Try important files on a copy first. Chapter 12 lists what has been tested and what has not.

## How to use this guide

| What you want to do | Chapter |
| --- | --- |
| Install, or upgrade from an older version | 1 Install and upgrade |
| Find buttons and choose where files are saved | 2 Interface and everyday tools |
| Put several files into one PDF | 3 Merging and two-sided scans |
| Rotate, delete, insert or split pages | 4 Arranging pages |
| Add page numbers, watermarks, headers | 5 Text on pages |
| Add stamps, edge stamps, signatures | 6 Stamps and signatures |
| Compress, extract, convert to pictures | 7 Other PDF tasks |
| Save several steps as a workflow | 8 Building a workflow |
| Run many files and read the results | 9 Running a workflow |
| Backups, masking and AI | 10 Data and recovery |
| It does not start, or a button is gray | 11 Troubleshooting |
| Limits, removal and test coverage | 12 Limits and removal |

Read chapters 1 to 3 first. If you only work with PDFs, you do not need to open a document: use PDF Tools on the desktop.

---PAGE---

## 1 Install and upgrade

### First installation

1. Extract the whole ZIP for 64-bit Windows to a folder that will stay where it is, for example D:\OfficeToolbox\0.17.0. Do not run it from inside the ZIP, and do not move the folder after installing.
2. Double-click Start.cmd. The first time you open a downloaded file, Windows shows “Open File - Security Warning”: click Run. If you see the blue “Windows protected your PC” screen, click More info, then Run anyway. Then choose WPS, Microsoft Office or both. You do not need an AI key for normal use.
3. For Microsoft Office, Windows asks whether to trust the certificate “OfficeToolbox localhost”. It is used only by the toolbox on this computer, and it is your decision. On a company computer, follow your company's rules.
4. Save your documents, quit WPS, Word, Excel and PowerPoint completely and open them again. The Office Toolbox tab appears at the top. In Microsoft Office it takes a few seconds, and the program still opens on the Home tab: click Office Toolbox to use it. The first time you open Writer, Spreadsheets and Presentation, WPS may ask once each whether to trust the add-ins WpsCoachWriter, WpsCoachSheets and WpsCoachSlides (address 127.0.0.1, which is this computer). These are Office Toolbox: click OK and you will not be asked again.
5. To keep files on another drive, open Settings, change the folder for created files and the backup folder, and save. Otherwise they go into your Documents folder.

After installation, the local service starts each time you log in to Windows. You can turn this off in Settings. If nothing responds the first time, double-click Office Toolbox on the desktop and wait for the start page. This can take up to about two minutes.

### Upgrading

1. Save all documents. Extract the new ZIP to a new folder and double-click Start.cmd in it.
2. The installer finds the earlier copy by itself: it stops its service, moves your settings, cards, workflows and masking records to the new version, and points the desktop icon, right-click menu, WPS and Office to the new version.
3. Quit WPS and Office completely and open them again. Check that Settings shows version 0.17.0 and that your cards are there.
4. When everything works, just delete the old folder. Do not run the Uninstall.cmd in it: that would also remove the toolbox from WPS. If you already did, double-click Start.cmd in the new version once more.

Data is moved only the first time the new version is installed, and nothing in the old folder is changed. The app\generated folder holds your cards, masking records and settings: do not send it to anyone.

### Three ways to open PDF tools

PDF Tools on the desktop or in the Start menu; the right-click menu of a PDF; the PDF group in WPS. On Windows 11 the right-click items are usually under Show more options. You can select several PDFs and merge them together.

On a Mac: PDF Tools in the Applications folder, and three items under Quick Actions in the Finder right-click menu: merge PDFs; page numbers, stamps and compression; convert pictures to PDF.

---PAGE---

## 2 Interface and everyday tools

### Start with Find a tool

Click Find a tool on the ribbon and type what you want to do, for example “merge pdf”, “blank pages”, “duplicates” or “backup”. The results show the name of the tool and where it is. Check what it will work on before you run it.

The PDF and workflow group has PDF tools, Merge PDFs, My workflows and Manage workflows. You can add workflows to your favorites. The ribbon changes with the program: tools that do not apply are not shown.

In Word, Excel and PowerPoint, Open toolbox opens the side pane on the right, and all buttons are in the pane: use the search box at the top first, then click the button. After the pane has been open, Office may ask whether to save when you close the file. This is how Office itself works.

### Before you use an everyday tool

| Program | Common tasks | Check first |
| --- | --- | --- |
| WPS Writer | Body layout, tidy paragraphs, remove empty paragraphs, table of contents | Save the original; check whether it works on the selection or the whole document |
| WPS Spreadsheets | Remove duplicates, text to numbers, trim spaces, check the sheet, print setup | Keep a copy; check the active range and the header row |
| WPS Presentation | Unify fonts and titles, line spacing, page numbers, clear notes | Check whether it works on this slide or all slides |
| Files and printing | Convert to PDF, templates, black-and-white copies, fax and print copies | Look at the created file and the print preview first |

Single tools may change the open document. The PDF workspace and workflows save separate copies. “Your PDF original is not changed” does not mean that no button changes the open document. Writing to spreadsheet cells in particular may not be undone with Ctrl+Z.

### Language and where files go

Open Settings to choose Chinese, Japanese or English, the folder for created files, the backup folder and the startup options. For example, use D:\Toolbox files and D:\Toolbox backups. New files go to the new location after you save.

When a task is done, click Open or Open folder in the result area. If a name is already used, a number is added; existing files are not overwritten. Changing the setting does not move older files.

### Files the toolbox cannot open

Online documents, multi-dimensional tables, flowcharts and mind maps are not local Office files. Export them as Word, Excel or PowerPoint files first and open them in the desktop program. Outlook and OneNote are not supported in this version.

---PAGE---

## 3 Merging and two-sided scans

### Merging PDFs and pictures

1. Open the PDF workspace and click Add files or Add folder. You can also paste full file locations, one per line, with or without quotation marks. Dragging files into the window is not supported.
2. Change the order with the up and down arrows, or sort by name. Pages are joined in the order of the list.
3. Next to each PDF, enter the pages you need: 2-3 takes pages 2 and 3; 1-3,5 takes pages 1 to 3 and 5; 8- takes page 8 to the end. Leave it empty for all pages.
4. Choose Merge PDFs, tick bookmarks by file name, A4 for all pages, or page numbers after merging if you need them, and click Start.
5. Open the result and check the number of pages, the order, the bookmarks and the direction of pictures.

Example: file A has 3 pages, file B has 5 pages but you take only 2-3, file C has 2 pages, and you add one picture. The result should have 8 pages.

### Merging Office files

Word, Excel and PowerPoint files must become PDFs before they can be merged. Export them as PDF in their own program first, then add them. If you add a file that cannot be converted, you are asked to convert it first.

### Two-sided scans

Scan the front sides into one PDF and the back sides into another. Choose Merge two-sided scans and check which file is the front and which is the back. If the back sides were scanned in reverse order, keep Back sides are in reverse order ticked. Pages are placed as front 1, back 1, front 2, back 2.

Try two or three sheets first to check how your scanner feeds paper. The back must have as many pages as the front, or one fewer. If the numbers do not match, check for missed or doubled pages.

### Limits and starting over

A merge takes up to 50 files, 500 MB in total and 2000 result pages. Pictures can be JPG, JPEG or PNG. The result is always a new file: if you do not like it, change the order and create it again.

---PAGE---

## 4 Arranging pages

### Rotate, delete and reorder

1. Select a PDF in the file list and wait for the small page pictures.
2. Click the pages to select them, then click Rotate 90° or Delete selected pages. You cannot delete every page.
3. Drag the small pictures to change the order. “3 (was 4)” means the page is now page 3 and was page 4. Reverse order turns the whole list around; select any page first.
4. Check the order and click Start. Only then is the arranged copy created.

These steps wait in a list until you click Start. If you switch to another file, you are asked whether to discard them. There is no undo for single steps: select the file again to start over.

### Inserting pages

Select one or more pages. Insert blank page adds a blank page after the last selected page. Insert PDF lets you choose another PDF and adds its pages in the same place. Click Start afterwards.

### Extracting or deleting pages

Choose Extract / delete pages, enter the pages, and choose Extract or Delete. For example, extracting 1-2,5 creates a file with only those three pages. At least one page must remain.

Page numbers count from 1 and mean the position in the PDF, not the number printed on the page. Take care with files that have covers and contents pages.

### Splitting

Choose Split and enter the number of pages per file, or your own ranges. The parts are in the result folder. Files are split by pages or ranges, not by chapters or headings.

### What it does not do

Originals are kept and new files are created. PDFs that are password-protected, damaged or over the limits are refused; the toolbox does not remove passwords. Check complex forms, comments and digital signatures yourself: a new file may not keep a signature valid.

---PAGE---

## 5 Page numbers, watermarks and headers

### Page numbers

Choose a PDF and Page numbers. Set the pages, format, position, first number and how many pages to skip. Leave the pages empty for all pages; enter 1 to skip the cover. Formats include “Page n of N”, n / N and the number only.

Click the preview button to check the position, then Start. If the file already has page numbers, the new ones are added on top; old ones are not found and removed. If the bottom margin is too narrow, choose another position.

### Text or picture watermarks

Choose Watermark and enter text such as “COPY” or “Internal use”, or choose a picture. Set the opacity, angle, font size or picture width. Tick Repeat to cover the page.

The opacity goes from 0.1 to 0.6. Preview it so that it does not cover amounts, signatures or barcodes. A watermark is only a visible mark: it does not stop anyone from taking a screenshot, copying or editing.

### Headers and footers

Choose Header and footer and enter fixed text or use {file} and {date}, then choose the position, font size and pages. Existing headers and footers are not replaced, so new text may overlap them.

### Several steps in a row

Each run creates a new file. To add a watermark to a file that already has page numbers, use that result as the next input. If you choose the original again, you get a separate file. If you repeat this often, save page numbers and watermark as a workflow.

### Check the result

Open the final file and check at least the first and last page, the cover and any page with a different layout: total pages, skipped pages, position and text. The original is kept.

---PAGE---

## 6 Stamps and signatures

### Using a stamp picture

Choose Stamp / edge stamp and a transparent PNG. Set the pages, size and position. Sizes are in millimeters, and you can move the stamp a little left, right, up or down. Preview it, then create the copy. If the picture has wide transparent edges, crop it first.

### Making a text stamp

If you do not choose a picture, enter the stamp text and choose a round or square stamp. Round stamps take 1 to 4 characters, square stamps 1 to 12. This needs system fonts and the drawing component; if they are not available, use a transparent PNG.

A stamp made here is for marking and layout only. It does not represent any organization's approval or a certified electronic seal. For official stamps, use the approved picture and process of your organization.

### Edge stamps

Tick Edge stamp and set the height. The stamp is cut into strips along the right edge of the pages. The more pages, the narrower each strip: with more than 20 pages, zoom in to check, and print a sample to see the margins.

### Handwritten signatures

Choose Signature and a signature picture, then set the pages, size and position. When the drawing component is available, a near-white background can be removed; complex backgrounds or gray strokes may affect the result. Otherwise use a transparent PNG.

### Final check

Check the direction of text, the size, the transparent background, the pages, and that no amount or signature line is covered. Stamps and signatures are only pictures: there is no certificate, identity check or legal effect. If something is wrong, start again from the original.

---PAGE---

## 7 Other PDF tasks

### Compress

Choose Compress and high quality, standard or smallest. Try standard first, compare the sizes, then zoom in on small text, stamps and barcodes. This works best for scans. Compressing into pictures may change searchable text, links or signatures, so keep the original. If little can be saved, no new file may be created.

### Remove blank pages

The tool looks for blank pages and asks you before deleting. Pale text, pencil and faint stamps can be mistaken for blank: compare with the original. In a workflow, pages found blank are removed from the copy automatically, so check important files separately first.

### Extract text and pictures

Extract text writes the selectable text page by page. It does not read scans. Extract pictures saves the pictures stored in the PDF; complex masks and special color formats may be skipped. For pictures of whole pages, use PDF to pictures.

### Pictures and PDF

PDF to pictures offers 150 or 200 dpi, a page range, and up to 100 pages at a time. Pictures to PDF accepts JPG, JPEG and PNG, on A4 or at the size of each picture. Put the pictures in order first.

### Remove file information

This clears the author, title and other information stored with the file. It does not remove names in the text, pictures, comments or hidden content, and it does not replace masking. Check the content before you send it.

### When drawing is not available

Some previews, compression, scanning and stamp functions need the drawing component in the package and system fonts. If a button is disabled, read the note, then check that you extracted the whole package.

---PAGE---

## 8 Building a workflow

A workflow saves several tools in a fixed order and runs them on copies. It suits repeated tidying and filing. Try it on one or two samples first.

### New workflow, or a copy of a preset

1. Open Workflows in the side pane or Manage workflows on the ribbon and click New workflow. You can also copy a preset. Presets themselves cannot be changed or deleted.
2. Enter a name, choose Writer, Spreadsheets, Presentation or PDF, then Current document or Several files.
3. Search the step list on the left and add tools. Only steps that work in that program are listed.
4. Set the options of each step on the right, change the order with the arrows or by dragging, and delete steps you do not need.
5. Check how confirmation questions are answered, click Try (on a copy), then save.

### Order of steps

After a document has been converted to PDF, only PDF or file steps can follow. Merge PDFs works only with several files and only once per workflow. A workflow never uses AI or MCP to decide what to do.

Steps for Writer, Spreadsheets and Presentation run in the matching WPS program. In the Office version, workflows support only PDF and file steps. Arrange pages in a workflow offers rotate, delete and reverse; to insert pages, use the PDF workspace.

### Example

To mark PDFs for filing: choose PDF and Current document, add Page numbers, Watermark and Copy file, enter “COPY” as the watermark and choose a folder. In PDF mode you still choose the PDF file; it does not read the PDF open in WPS.

### Save, share and restore

You can save up to 50 workflows with up to 20 steps each. Export a workflow as JSON and import it elsewhere; unknown steps or wrong formats are refused. Deleting a workflow does not delete files it created.

---PAGE---

## 9 Running a workflow

### Current document

Save the document, open Workflows in the matching WPS program and run it. A copy is made and the steps run on the copy. Before you start, check the steps, the number of files, the output folder and any steps that delete content. Do not edit the copy while it is being processed.

### Several files

Close the files first, then choose files or a folder: up to 100, in order of file name. Files are copied first and the copies are processed. Damaged, open or unsupported files are recorded as errors and the others continue.

A merge step waits until the earlier steps are finished and uses only the files that succeeded. Stop takes effect between steps; it does not cut off a file that is being written.

### Reading the result

| Status | What to do |
| --- | --- |
| Done | Open some of the files and check them |
| Skipped | Read the reason; there may have been nothing to change |
| Possibly no change | No change was found; check by hand |
| Failed | Fix that file and run it again |

A run log is saved in the output folder, and the last 50 runs are listed on the workflow page. If any file failed, read the result of each file, not only the last message.

### Presets

The presets were made for Chinese and Japanese paperwork, for example before sending an official document, or filing contracts (convert to PDF, merge, page numbers, watermark, compress). Copy one, check the font, watermark and compression, and try it on one or two copies first.

---PAGE---

## 10 Data and recovery

### Originals, copies and undo

The PDF workspace creates new files, and workflows copy files before working. Single tools may change the open document, and writing to spreadsheet cells may not be undone with Ctrl+Z. Before anything important, save, save a copy, or use Back up this file.

### Masking personal information

Before you give content to an external AI or another person, you can mask it and then check the result by hand. The masking table may contain the original text, so keep it apart from the finished files. Without the table, the original text may not be restorable.

Remove file information only removes some stored information. This version does not offer reliable masking for everything inside a PDF.

### AI and MCP

Layout, PDF and file tasks run on your computer and do not need AI. Content is sent to the AI service you choose only when you set one up and use it. Before you use MCP or outside assistants, read what they may do with your document, and never put your keys or masking tables in a shared repository.

### What to back up

Keep your original documents, important results, exported workflows, and the personal settings and records you need from app\generated. That folder can hold sensitive data: keep the backup somewhere you control, and do not attach it to a problem report.

### WPS and Microsoft Office

The Office version needs a certificate used only on this computer. Workflows for documents, sheets and slides run only in WPS.

### Windows and Mac

The tools in the side pane, PDF tools, workflows, the slide studio and settings are the same. These things differ:

| | Windows | Mac |
| --- | --- | --- |
| Opening Word, Excel, PowerPoint | Office Toolbox appears at the top by itself | Go to Home > Add-ins > Office Toolbox each time |
| PDFs without opening a document | PDF Tools on the desktop and in the Start menu | PDF Tools in the Applications folder |
| Right-click menu | Right-click the file | Right-click > Quick Actions |
| Converting Office files to PDF before merging | Works in WPS | Not available; save them as PDF yourself |
| Text in pictures | Uses Windows text recognition | Uses macOS: macOS 11 or later for Chinese, 13 or later for Japanese |
| Shortcuts | Ctrl+C, Ctrl+V, Ctrl+Z | Command+C, Command+V, Command+Z |
| New version | Extract to a new folder and install; settings and cards are moved | Install again; settings and cards stay in place |

Download the package for your computer; they cannot be exchanged.

---PAGE---

## 11 Troubleshooting

### No Office Toolbox tab

Check that you chose this program during installation and that the file is on your computer. Save, quit completely and open it again. In Office, wait a few seconds after a file opens. If the tab is still missing, go to Home > Add-ins > Office Toolbox.

### A button is gray

The file may be in Protected View or read-only. If you trust where it came from, click Enable Editing; for a read-only file, save a copy first.

### The local service does not respond

Double-click Office Toolbox on the desktop and wait for the start page. Just after you turn on the computer this can take about two minutes. If it still fails, check that the ZIP was fully extracted, read service-error.log in the install folder, and check that security software has not quarantined any files. Do not delete your generated folder.

### Still the old version after an update

Look at the version in Settings. If it is the old one, save your documents, quit WPS and Office, and double-click Start.cmd in the new folder once. It stops the old copy.

### The Office side pane does not open

Check the Office connection on the start page. If the certificate has expired or is not trusted, use the repair button there and follow the system prompts. On a managed company computer, ask your IT department; do not turn off security checks.

### Results cannot be found, or a batch failed

Click Open folder in the result area, then check the folder in Settings. If a file is in use, close it and any preview. Open damaged files in their own program to repair them. In a batch, check every line: failed files are not added to the merged result later.

When you report a problem, include the version, the system, the program, the steps, and a small sample without personal data. Check logs for names and locations before you share them.

---PAGE---

## 12 Limits and removal

### Limits

| Item | Limit |
| --- | --- |
| One PDF | 200 MB, 2000 pages |
| Merge | 50 files, 500 MB in total, 2000 result pages |
| One picture | 40 MB; JPG, JPEG, PNG |
| PDF to pictures | 100 pages at a time, 150 or 200 dpi |
| Your own workflows | 50, with up to 20 steps each |
| Workflow on several files | 100 files |
| Run history | Last 50 runs |
| Text stamps | Round: 1 to 4 characters; square: 1 to 12 |

### Removing it from Windows

Save and close your documents, then run Uninstall.cmd in the package folder. It stops the service of this copy and removes the add-in entries, certificate, automatic start, shortcuts and right-click items.

The saved AI settings and API key are deleted. Cards, other settings and document backups stay, so removal does not erase all personal data. Delete the remaining folder yourself when you have what you need.

### What has been tested

Tested:

- Windows package: installing, starting, opening the pages and removing it on real Windows.
- Word, Excel and PowerPoint in Microsoft 365: the tab appears by itself, and the tools in the side pane were run one by one to check that the document really changes. These tests used the Chinese and Japanese interfaces.
- PDF workspace, workflows, slide studio, content workspace and settings: used the way you would, and the created files opened and checked.
- Mac: installation, local service, removal, PDF Tools, the Finder right-click menu, text in pictures and clipboard history.
- WPS for Mac (international edition in English and Japanese, Chinese edition 12.1 in Chinese, not signed in): on Apple silicon, the tools in Writer, Spreadsheets and Presentation were used one by one in Chinese and most of them in English and Japanese, and the results opened and checked.

- WPS Writer, Spreadsheets and Presentation with the English interface: common tools (dates, typos, spaces, splitting a sheet, slide titles, Word to slides) used the usual way on a real Windows 11 computer.

Not tested yet:

- Buttons inside Office for Mac.
- Long workflows run inside WPS, and many documents open at once.
- Centrally managed company computers and different security software.

Source code and problem reports: github.com/zhufu0801-sudo/niuma-toolbox.
