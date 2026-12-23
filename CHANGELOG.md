# Changelog

## 2.1.0

### Fixed
- **A Redline could come back as track changes, and Redline pages as the full redline.** Every requested result used to be sent with the same name (`ComparisonResult.docx`, `ComparisonResult.pdf`). The default name is no longer sent, so the service names each result itself; a name you type is sent, with the result type added when two results would share it.
- **Word / Outlook task pane requested every Word result on every comparison.** It now requests only the results you choose.
- **A single result requests only the chosen type and format.** The *Additional outputs* box is ignored for *Single result*.

- **The run history (and the task pane History) could be emptied.** On Windows PowerShell 5.1 `jobs.json` was rewritten with nested `{"value": [...], "Count": n}` wrappers, so no entry could be read any more. The history is now written as a plain list, and an already damaged file is repaired when it is read.

### Changed
- **Task pane: "Results to create"** - tick Redline (PDF), Redline (DOCX), Track changes (DOCX) and Redline pages (PDF) before comparing (PowerPoint: PDF / PPTX; Excel: XLSX). Defaults to Redline PDF and DOCX; your choice is remembered.
- **Results are saved directly in the output folder you choose** - no date / type / name sub-folders and no `manifest.json` for each comparison. A ZIP package (Review / Audit package with *Create ZIP package*) still gets its own sub-folder with `manifest.json` and the ZIP.
- **Create ZIP package** is off by default, and the ZIP option and folder template are disabled for *Single result* (tabs and Collection Runner).
- The *Save results directly in the output folder* setting is removed, because that is now how saving works; `-SingleFolder` on the command line is still accepted and has no effect.
- Added the `AiReadyRedline` (md) result type for Word comparisons, offered when your tenant supports it.

## 2.0.0 - first public release

### Highlights
- **Connection icon** in the header (connected / checking / disconnected / not set up): the saved connection is checked automatically at start-up, in the background and when the window is used again after a pause; click it to check now.
- WPF window with a tab per comparison type (Word / PDF / text, PowerPoint inline and side by side, Excel), an Info / Capabilities tab and a Collection Runner.
- Every documented result type and format, as a single result or a review / audit package; only the requested results are saved.
- **Compare presets**: named sets of comparison settings, built from the OpenAPI settings schema, with a default per comparison type.
- **Word and Outlook add-ins** served from a local HTTPS server: compare the open document or e-mail attachments, open or save the redline, attach it to an e-mail, preselect similar-named attachments, history, drag and drop, password prompts.
- **Command line** (`-Original`, `-Modified`, `-Out`, exit codes) and an **Explorer Send to** shortcut.
- Output options: flat single-folder mode, open after save, Open file / Open folder buttons, delete uploads and results from the Litera server after use.
- Add-in server: concurrent uploads and downloads, live reload of settings, certificate expiry warning, headless mode with tray icon, start with Windows.
- **Support bundle** (Check setup report, logs, settings with the API key removed).
- API key encrypted with Windows DPAPI, never logged, masked in the HTTP trace; pre-upload checks for size, empty and password-protected files.
- `Data` folder next to the script for settings, presets, history and logs.
