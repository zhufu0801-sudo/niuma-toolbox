# Office Toolbox: deployment guide (0.17)

For IT administrators who install the toolbox on several computers. All commands run **once per Windows user**: the toolbox is registered for the current user only (WPS `%APPDATA%\kingsoft\wps\jsaddons\publish.xml`, Office `HKCU\...\WEF\Developer`, the current user's certificate store). It needs no administrator rights and changes no system-wide settings.

> Test status: `-NoLaunch`, `-NoShortcut` and the `preset` folder have only been checked in the cloud (script content and reading of the settings files). **A real rollout to many Windows computers has not been tried yet.** Test on one computer and one test account first.

## 1. Prepare the folder

1. Extract the ZIP on each computer to a **fixed location the user can write to**, for example `%LOCALAPPDATA%\Programs\OfficeToolbox`. Do not move it afterwards; if you do, run the installation again.
2. A downloaded ZIP is marked as coming from the internet, so scripts may be blocked or show a warning. After extracting, run once in PowerShell:
   ```powershell
   Get-ChildItem -LiteralPath "$env:LOCALAPPDATA\Programs\OfficeToolbox" -Recurse | Unblock-File
   ```
3. For shared settings, create a `preset` folder next to `Initialize.ps1` (see `preset-example` in the package):

| File | Purpose | Notes |
|---|---|---|
| `preset\settings.json` | Interface language, default font and more | List only what you change; everything else keeps its default |
| `preset\ai.json` | AI provider, address, model, protection of personal data | Better **without a key**, so that each person enters their own. A key placed here is encrypted by Windows on first use |
| `preset\plugins\*.mjs` | Your own privacy plug-ins | Copied to `app\plugins`; the interface is described in `app\plugins\README.md` |

Files are copied **only if they do not exist yet**: settings, keys and plug-ins of the user are never overwritten. If a JSON file in `preset` is not valid, the installation stops with a message.

## 2. Unattended installation

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%LOCALAPPDATA%\Programs\OfficeToolbox\Initialize.ps1" -Targets wps -NoLaunch
```

| Parameter | Effect |
|---|---|
| `-Targets wps` / `office` / `wps,office` | Skips the selection window and registers with these programs |
| `-NoShortcut` | No “Office Toolbox” shortcut on the desktop |
| `-NoLaunch` | Does not open the toolbox after installing (for login scripts) |
| `-NoOfficeStarter` | Does not install the Office starter (see below) |

The exit code is 0 on success and 1 on failure; errors are written to the console.

**Microsoft Office:** the current user has to trust a certificate made on this computer. Windows shows a confirmation that the person must accept, so this **cannot be fully silent**. Installing for WPS only can be fully silent.

**Office starter:** a web add-in that is not in the store does not show itself when Office is opened again. During installation, the compiler of the .NET Framework in Windows builds `app\scripts\package\office-starter\OfficeToolboxStarter.cs` into a very small COM add-in (`OfficeToolbox.Starter`, not signed, registered for the current user only, no administrator rights). It loads the toolbox once when Word, Excel or PowerPoint starts, so that the tab appears. It does not read documents, change files or connect to the internet. If your policy allows only signed COM add-ins, Office will not load it; the toolbox can still be opened from Home > Add-ins. Add `-NoOfficeStarter` to leave it out.

You can run the command in a login script. Running it again is safe: it only replaces the toolbox's own three entries, keeps other add-ins and backs up the original file first.

## 3. AI and personal data

- The recommended value of `privacy.mode` is `mask`: ID numbers, phone numbers, e-mail addresses, bank cards and Japanese My Number are hidden before sending and restored in the answer. `remind` asks each time; `off` turns the built-in protection off.
- Company rules, such as “documents marked confidential must not be sent”, are written as plug-ins. Plug-ins **always run**, whatever protection the user has chosen. If a plug-in cannot be loaded, all AI functions stop; nothing is sent without protection.
- For an internal AI gateway, use `"provider": "custom"` and its address in `ai.json`. To keep everything on the computer, use `"provider": "ollama"`.
- Keys are encrypted for the current Windows user (DPAPI) and must be entered again on another computer or for another user.

## 4. Upgrade and removal

- Upgrade: extract the new version over the same folder (cards, settings and AI settings in `app\generated` stay) and run the command in section 2 again.
- Removal: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File "...\Uninstall.ps1"`. It stops the service and removes the WPS and Office entries, the certificate, the shortcuts and the AI settings file. Cards and settings stay; delete the folder when you no longer need them.

## 5. Known limits

- If Group Policy sets the PowerShell execution policy to `AllSigned`, the unsigned scripts cannot run, and `-ExecutionPolicy Bypass` has no effect.
- The service listens on `127.0.0.1:39127` (and `39128` for Office) on this computer only. When several people are logged in to one computer at the same time, such as on a remote desktop server, the ports collide. This is **not supported** at present.
