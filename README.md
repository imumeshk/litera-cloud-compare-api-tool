# Litera Cloud Compare API

A Windows desktop tool for the **Litera Platform Compare API**, written entirely in PowerShell: a WPF window, a command line, and a built-in **Word and Outlook add-in**. One script, no installer, no extra runtime. Your settings and API key stay on your computer.

> **Unofficial community project.** Not affiliated with, endorsed by or supported by Litera. Provided "as is", without warranty. Read the [disclaimer](#disclaimer) before you use it with real documents.

**Guide:** a full user and setup guide is in [`docs/index.html`](docs/index.html). Once GitHub Pages is on it is published at `https://imumeshk.github.io/litera-cloud-compare-api-tool/`; you can also download the file and open it in any browser.

---

## What it does

- **Compare** Word / PDF / text, PowerPoint (inline and side by side) and Excel files, with every documented result type and format (redline, redline with tracked changes, redline pages, change list), as a single result or as a package.
- **Collection Runner** - many comparisons at once from folders, imported tables or the OpenAPI spec; sequential or parallel; resume by comparison ID; chain other Litera endpoints.
- **Presets** - named sets of comparison settings, edited against the settings schema of the OpenAPI file, with a default per comparison type that is always sent.
- **Word and Outlook add-ins** - a task pane served from `https://localhost` by the same script: compare the open document or two e-mail attachments, save or open the redline, or attach it to the message you are writing. Two attachments with similar names (`Contract v1.docx`, `Contract v2.docx`) are suggested automatically.
- **Command line and Explorer *Send to*** - compare two files from a script or a right-click, with exit codes for automation.
- **Output options** - one flat folder or a dated folder tree, open the result when saved, optionally delete the files from the Litera server once you have them.
- **Support bundle** - one zip with the Check setup report, logs and settings (API key removed) for diagnosing problems.
- **Connection icon** - a Wi-Fi style icon in the window header shows at a glance whether the saved Base URL and API key work. It is checked automatically at start-up, again in the background and when you return to the window after being away; click it to check at once.
- **Safe by default** - the API key is encrypted with Windows DPAPI and never logged; the add-in server listens on your computer only and keeps the key to itself.

## Requirements

| | |
|---|---|
| OS | Windows 10 or 11 (the window uses WPF) |
| PowerShell | Windows PowerShell 5.1 (included with Windows) or PowerShell 7 |
| Litera | A Litera Platform tenant with API access: a **Base URL** and an **API key**, supplied by your Litera administrator |
| Add-ins (optional) | Microsoft Word and Outlook for Windows; the task pane loads Microsoft's `office.js`, so `appsforoffice.microsoft.com` must be reachable |

## Quick start

1. Download `LiteraCompareTester.ps1` from the [Releases](../../releases) page (or the repository) into a folder you own, for example `C:\Tools\LiteraCloudCompareAPI`.
2. Unblock it, then start it:
   ```powershell
   Unblock-File .\LiteraCompareTester.ps1
   powershell -ExecutionPolicy Bypass -File .\LiteraCompareTester.ps1
   ```
3. Open **Settings** (gear icon), enter the **Base URL** (for example `https://one.litera.com/us/api/v1`) and your **API key**, then **Save settings**.
4. Pick two files on a comparison tab and select **Run comparison**.

The tool creates a `Data` folder next to the script for its settings, presets, history and logs. Do not share that folder.

## Word and Outlook add-ins in short

1. In **Settings > Word add-in & local server** choose names and a port, then **Start server** (answer **Yes** when Windows asks to trust the `localhost` certificate).
2. **Word:** *Generate Word manifest*, *Apply to Word*, restart Word, then *Home > Add-ins > Advanced… > SHARED FOLDER*.
3. **Outlook:** *Generate Outlook manifest*, then *Get Add-ins > My add-ins > Custom add-ins > Add from file…*.
4. Run **Check setup** to see which step is missing.

Details, screenshots of every setting and troubleshooting are in the guide.

## Command line

```powershell
# Compare two files and save the result (exit code 0 = done, 1 = failed, 2 = bad arguments / not configured)
.\LiteraCompareTester.ps1 -Original a.docx -Modified b.docx -Out C:\results

# With a preset, flat output, and open the result
.\LiteraCompareTester.ps1 -Original a.xlsx -Modified b.xlsx -Out C:\results -Preset "Ignore formatting" -SingleFolder -Open

# Two files, original worked out for you (version number, draft/final, age)
.\LiteraCompareTester.ps1 a.docx b.docx

# Explorer: right-click two files > Send to > Litera Cloud Compare API (two files)
.\LiteraCompareTester.ps1 -InstallSendTo        # remove with -UninstallSendTo

# Diagnostics zip (API key removed)
.\LiteraCompareTester.ps1 -SupportBundle
```

| Option | Does |
|---|---|
| *(none)* | Opens the window |
| `-Headless` / `-Serve` | Runs only the add-in server (background with tray icon / in this console) |
| `-Original` `-Modified` `-Out` | Command-line comparison |
| `-ResultType` `-ResultFormat` `-Package` `-Preset` | Choose the result and presets |
| `-SingleFolder` `-Open` `-Notify` | Flat output; open when done; notification when done |
| `-OriginalPassword` `-ModifiedPassword` | Passwords for protected files (`SecureString`) |
| `-InstallSendTo` `-UninstallSendTo` `-SupportBundle` | Send to shortcut; diagnostics zip |
| `-Register` `-Unregister` `-Port` `-HttpTrace` `-Ui` | Developer sideloading, port, HTTP trace, force the window |

## Limits to know about

- Windows only. Excel comparison covers `.xls` and `.xlsx` (what the API supports); each file may be up to 150 MB and must not be empty.
- Litera keeps results for about two days unless you turn on *Delete results*.
- The Outlook add-in is added by hand from its manifest file; Microsoft decides how long it caches the manifest, so after renaming it you must remove and re-add it.
- The `localhost` certificate is self-signed and trusted only for your Windows user; the tool warns when it has 30 days or less left.

## Security and privacy

- The API key is encrypted with Windows DPAPI for your account on your computer, never written to a log, and masked in the HTTP trace.
- Your files go from your computer to the Litera API over HTTPS and nowhere else. The tool has no telemetry: it talks to your Litera Base URL and to itself on `localhost`. The only other thing fetched from the internet is Microsoft's `office.js`, by the task pane page inside Word or Outlook.
- The add-in server accepts connections from your own computer only, checks that requests come from its own page and requires a per-session token.
- Support bundles never contain the API key but **can contain file names** - read them before sharing.

Found a vulnerability? Please follow [SECURITY.md](SECURITY.md) rather than opening a public issue.

## Disclaimer

This is an **independent, community-built tool**. It is **not** a product of, and is **not** affiliated with, sponsored by, endorsed by or supported by Litera. "Litera", "Litera Platform" and related names and logos are trademarks of their respective owners and are used here only to describe what the tool works with.

- **No warranty.** The software is provided "as is" and "as available", without warranty of any kind, express or implied, including merchantability, fitness for a particular purpose, accuracy and non-infringement. To the fullest extent permitted by law, the authors and contributors are not liable for any claim, damages or other liability arising from the use of, or inability to use, the software.
- **Your data, your responsibility.** The tool sends the documents you choose to the Litera API. You are responsible for deciding whether that is permitted for those documents (client confidentiality, privilege, data-protection and retention rules, your organisation's policies and your agreement with Litera) and for keeping your API key secure.
- **Not legal advice; results are not verified.** A comparison (redline) is produced by the Litera service. This tool does not check it for completeness or correctness. Review important redlines yourself before relying on them.
- **Use of the Litera API** is subject to Litera's terms and your own agreement with Litera. This project does not grant any right to use their service.
- **Test first.** Behaviour can differ between Windows, PowerShell and Office versions and with your tenant's configuration. Try the tool with non-sensitive files before using it in production.
- **Modifies your system settings only as described:** it creates a `Data` folder, can add a certificate for `localhost` to your user certificate stores, can register a Word add-in catalog / developer sideload entry, can add a per-user sign-in entry and a *Send to* shortcut - each only when you ask for it, and each removable (see the guide, "Update and remove").

## License

Released under the [MIT License](LICENSE).

## Contributing

Issues and pull requests are welcome. When you report a problem please include your Windows and PowerShell versions (`$PSVersionTable`), what you did and what you expected, and the relevant lines of the activity log. **Never post API keys, document contents or an unreviewed support bundle.** The tool is a single script: keep changes focused, and keep it free of analyzer errors (PSScriptAnalyzer) if you can.

## Changelog

See [CHANGELOG.md](CHANGELOG.md).
