# Changelog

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
