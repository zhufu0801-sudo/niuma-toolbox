Office Toolbox 0.17.0 - English edition for macOS (beta)

INSTALL
1. Extract the ZIP and double-click install.command. It is not signed by Apple yet, so macOS stops it the first time. Allow it as follows:
   - macOS 15 or later: on "Not Opened" click Done (not Move to Trash). Open System Settings > Privacy & Security, scroll to the bottom, click Open Anyway next to install.command, confirm once more and enter your login password.
   - macOS 14 or earlier: right-click install.command > Open.
   - Without System Settings: open Terminal, type bash and a space, drag install.command into the window and press Return.
2. Choose WPS or Microsoft Office when asked. If this Mac has no Node.js, you are asked whether to download it from the official site nodejs.org (free).
3. For Microsoft Office, macOS asks for your login password to trust a certificate that is used only on this Mac.
4. Quit WPS or Word / Excel / PowerPoint completely and open it again:
   - WPS: the Office Toolbox tab appears at the top.
   - Microsoft Office: each time you open it, go to Home > Add-ins > Office Toolbox (older versions: Insert > Add-ins > My Add-ins). On Windows it appears by itself; on a Mac this is not possible yet.

GOOD TO KNOW
- To merge or arrange PDFs, open PDF Tools in the Applications folder. You do not need to open a document.
- In Finder, select PDFs or pictures and right-click > Quick Actions to merge them, add page numbers or stamps, compress them, or turn pictures into a PDF.
- If the toolbox does not respond, double-click Office Toolbox.command on the desktop to start it again.
- Text in pictures uses the recognition built into macOS: macOS 11 or later for Chinese, macOS 13 or later for Japanese.
- Add-in support in WPS for Mac depends on the version. If the tab does not appear, update WPS to the latest version.
- Buttons and steps in User Guide.pdf are the same on both systems. For installing and uninstalling, follow this file.

TESTING
Installation, the local service, PDF tools, the right-click menu, text in pictures and removal were tested automatically on Macs at GitHub. Buttons inside WPS and Office for Mac have not been tested on a real Mac yet. Back up important files first.

UNINSTALL
Open Terminal, type bash and a space, drag uninstall.command into the window and press Return. Settings, AI settings and backups stay. To delete everything, also move the folder Library/Application Support/OfficeToolbox to the Trash.

AI is optional. When you use it, the content is sent to the service you chose.
