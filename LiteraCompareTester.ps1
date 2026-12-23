<#
.SYNOPSIS
    Litera Public API - Compare Tester (WPF GUI)

.DESCRIPTION
    A WPF front end for the Litera Platform Public API "Compare" endpoints.
    Covers Documents (Word/PDF), Presentations (inline / side-by-side, plus the
    tenant-default endpoint in the Collection Runner), Spreadsheets (Excel),
    the capabilities ("info") endpoint and the storage endpoints.

    For each comparison type the tool runs the full workflow itself:
        1. Validate the input files (extension, size, not empty)
        2. Upload the "original" file      -> POST /compare/storage/files
        3. Upload the "modified" file      -> POST /compare/storage/files
        4. Create + start the comparison   -> POST /compare/comparison/<type>/comparisons...
        5. Poll for completion             -> GET  .../comparisons.../{id}
           (every 10 s, never faster than 5 s; waits for every result file too)
        6. Download the result file(s)     -> GET  /compare/storage/files/{id}/download

    Also included:
      - OpenAPI spec import (Info tab): reads a .yaml/.yml/.json OpenAPI file
        via a small built-in YAML reader and lists every endpoint it finds.
        Supports plain block-style YAML only (no flow style, no anchors).
      - Collection Runner tab: queue up any mix of comparisons and API calls,
        then "Run All" to process them sequentially into a chosen output folder,
        with a live per-row Status column and a Stop button.

    The Base URL has the form  https://one.litera.com/{region}/api/{version}
    (for example https://one.litera.com/us/api/v1).  Other hosts (dev / test
    environments) are accepted as typed.

    Data folder
      config.json (settings, API key encrypted with DPAPI), jobs.json (run history), server.log / server.pid / server.stop,
      last-crash.log and the default manifests (Add-ins Manifest\Word and \Outlook) are kept in a "Data" folder next to the
      script.  It is created at launch if it does not exist (falling back to %LOCALAPPDATA%\LiteraCloudCompareAPI\Data when the script's
      folder is not writable), and files an older version left beside the script are moved into it once.

    Compare presets
      Named sets of comparison settings (the settingsOverride object) are managed in Settings > COMPARE PRESETS: Add, Edit,
      Save as, Delete and Set / Clear default.  The editor lists every overridable setting of the chosen comparison type
      (generated from the OpenAPI file's SettingsOverride schemas); only ticked settings are saved.  Presets live in
      Data\presets.json.  A preset is sent only when it is selected (drop-down on each comparison tab and in the Word /
      Outlook task pane); the default preset of a comparison type is always sent, with the selected preset and the Settings
      JSON box layered on top.  The Collection Runner sends the default presets.

    Word add-in and local server  (Settings window > "WORD ADD-IN & LOCAL SERVER")
      - The add-in name, server port and the (shared) manifest folder are set in Settings, next to the Litera Base URL
        and API key.  Settings is the only place those are entered; the server reads them from config.json.
      - "Start server" / "Stop server" (with a status line) control a hidden second instance of this script (-Serve)
        with a tray icon (open in browser, open the window, manifest folder, log, stop).  Start saves the settings first.  It serves the task pane - plain HTML/CSS/JS
        embedded in this script - over https://localhost:<port> and adds the API key server-side, so the key never
        reaches the page.  Nothing else is required: no Node.js, no IIS.
      - "Generate manifest" writes the manifest file.  "Apply to Word" adds the manifest folder to Word's trusted
        add-in catalog (the folder must be shared as \\PC\Share) and/or registers it for developer sideloading.
        "Check setup" tests each link in that chain.  In Word the add-in is added once from Home > Add-ins > Advanced...
        > SHARED FOLDER; only then does it appear on the ribbon.
      - The task pane compares Word-Word, Word-PDF, PDF-Word and PDF-PDF, accepts the Word document that is open in
        the window, and has a Save button with a menu of the available result formats.  Opening
        https://localhost:<port>/ in a browser gives the same page without Word.
      - Outlook: the same server also hosts an Outlook task pane (a second manifest).  The manifest folder from Settings holds
        two sub-folders: Word ("Word add-in manifest.xml" - Word's trusted catalog points here) and Outlook ("Outlook add-in
        manifest.xml").  Open an email, choose two of its attachments and compare them.  Word, PDF and text files use
        the Documents comparison, PowerPoint the Presentations comparison and Excel the Spreadsheets comparison.  Outlook has
        no shared-folder catalog: add the manifest with Get Add-ins > My add-ins > Custom add-ins > Add from file.
        When you are writing a message, "Attach to email" adds the redline (any result type) to the draft.  The Outlook
        manifest asks for read/write access to the message for that; re-add it after upgrading from an older version.
      - Headless mode: -Headless (or the "Headless mode" setting) starts only the server, hidden, with its tray icon, and
        opens no window.  -Ui opens the window even when the setting is on.  -Serve runs the server in the foreground.
      - Command line: -Headless, -Ui, -Serve, -Register, -Unregister, -Port <n>, -HttpTrace.

    Run management
      - Every comparison is written to a local run history (jobs.json) the moment it is created.
        A comparison that timed out, was stopped, or whose run was interrupted can be finished
        later from the Collection Runner with the "Resume: Download comparison by ID" row.
      - "Delete results" (header checkbox) removes the result files from the Litera server once
        every result has been downloaded and verified.  "Clean uploads" does the same for the
        two uploaded source files.
      - The Collection Runner can pair two folders by file name and can run its comparison rows
        in parallel (submit all, then poll them together).
      - After a successful connection test the capabilities endpoint is applied to the tabs.

.NOTES
    Windows only (WPF + DPAPI).  Windows PowerShell 5.1 or PowerShell 7+.
    The script re-launches itself in an STA thread when needed.

    Command line (no window; exit code 0 done, 1 comparison failed, 2 bad arguments / not configured)
      .\LiteraCompareTester.ps1 -Original a.docx -Modified b.docx -Out C:\results
          [-ResultType Redline -ResultFormat pdf] [-Package 'Single result'|'Review package'|'Audit package']
          [-Preset "Legal redline"] [-SingleFolder] [-Open] [-Notify]
          [-OriginalPassword <SecureString>] [-ModifiedPassword <SecureString>]
      .\LiteraCompareTester.ps1 a.docx b.docx        two files; which one is the original is worked out (version, draft/final, age)
      .\LiteraCompareTester.ps1 -InstallSendTo       adds "Litera Cloud Compare API (two files)" to the Explorer Send to menu (-UninstallSendTo removes it)
      .\LiteraCompareTester.ps1 -SupportBundle [-Out file.zip]    zip of logs, the Check setup report and settings (API key removed)
      Uses the Base URL / API key and options saved in Settings; the default preset of the comparison type is always sent.

    Add-in server
      The Word / Outlook add-in server hosts the task pane on https://localhost.  Uploads and downloads run on worker threads, so a
      large file does not hold up other requests; "Delete results" in Settings also removes a result from the Litera server once
      the task pane has saved, opened or attached it; the tray warns before the localhost certificate expires.

    Naming conventions used in this file
      Functions        Approved Verb-Noun, PascalCase.  Anything that talks to the
                       Litera API or its workflow carries the noun prefix "Litera".
      Parameters       PascalCase.
      Script state     $script:PascalCase  (shared state)  /  $global:Litera... (log).
      WPF controls     PascalCase + control-type suffix (BaseUrlBox, RunButton).
      Local variables  camelCase, full words (no single-letter or cryptic names).
      Constants        PascalCase tables ($ComparisonTypes, $ApiCalls, ...).
      API enum values  Sent exactly as documented (Redline, ChangeList, ...).
#>

[CmdletBinding(PositionalBinding = $false)]
param(
    # Modes without a window
    [switch]$NoUi, [switch]$Serve, [switch]$Register, [switch]$Unregister, [ValidateRange(0, 65535)][int]$Port = 0, [switch]$HttpTrace, [switch]$Headless, [switch]$Ui,
    # Command line: compare two files, save the result, exit (batch jobs, scheduled tasks, Explorer "Send to")
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)][string[]]$Files,
    [string]$Original, [string]$Modified, [string]$Out, [string]$ResultType, [string]$ResultFormat, [string]$Preset,
    [string]$Package = 'Single result',
    [switch]$SingleFolder, [switch]$Open, [switch]$Notify,
    [System.Security.SecureString]$OriginalPassword, [System.Security.SecureString]$ModifiedPassword,
    [switch]$InstallSendTo, [switch]$UninstallSendTo, [switch]$SupportBundle
)

# WPF and the tray icon need an STA thread.  Windows PowerShell 5.1 starts in MTA by default, so relaunch once in
# STA mode when this script is run from a file.  The original parameters are forwarded, and the child process gets
# its own execution-policy override so a "Bypass" parent does not turn into a blocked child.
# Command-line modes (compare two files, Send to shortcut, support bundle) need neither a window nor an STA thread.
$cliCompare = [bool]($Original -and $Modified) -or ([bool]$Files -and $Files.Count -gt 0 -and -not ($Serve -or $Register -or $Unregister -or $Headless -or $Ui -or $NoUi -or $InstallSendTo -or $UninstallSendTo -or $SupportBundle))
$cliTool = $cliCompare -or $InstallSendTo -or $UninstallSendTo -or $SupportBundle
if (-not $NoUi -and -not $cliTool -and -not ($Register -or $Unregister -or $Headless) -and $PSCommandPath -and [System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    $hostPath = (Get-Process -Id $PID).Path
    $forwardArgs = New-Object System.Collections.Generic.List[string]
    foreach ($entry in $PSBoundParameters.GetEnumerator()) {
        if ($entry.Value -is [System.Management.Automation.SwitchParameter]) { if ($entry.Value.IsPresent) { $forwardArgs.Add("-$($entry.Key)") } }
        else { $forwardArgs.Add("-$($entry.Key)"); $forwardArgs.Add([string]$entry.Value) }
    }
    & $hostPath -NoProfile -ExecutionPolicy Bypass -STA -File $PSCommandPath @forwardArgs
    return
}

# Older Windows PowerShell 5.1 hosts do not enable TLS 1.2 by default.
try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 } catch { }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Net.Http
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

[System.Windows.Forms.Application]::EnableVisualStyles()


# ----------------------------------------------------------------------------
# Tool version (shown in the support bundle and by -SupportBundle).  The add-in manifests carry their own version
# ($AddinVersion): it changes only when a manifest changes, so Word and Outlook notice it.
# ----------------------------------------------------------------------------
$LiteraToolVersion = '2.1.0'

# ----------------------------------------------------------------------------
# Config storage (base URL + API key persisted between runs)
# API key is protected with Windows DPAPI (current user + machine only) so it
# never sits in plain text on disk - unlike the key that ended up in a YAML
# file earlier.
# ----------------------------------------------------------------------------

$ScriptRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $ScriptRoot) { $ScriptRoot = (Get-Location).Path }  # last-resort fallback if run via -Command/paste
# Everything the tool writes - config.json, jobs.json, server.log / .pid / .stop, last-crash.log and the default
# manifests - lives in a "Data" folder next to the script.  It is created at launch when it is missing.  If the script's own
# folder is read-only (Program Files, a locked share) the per-user folder %LOCALAPPDATA%\LiteraCloudCompareAPI\Data is used instead.
# Files an older version kept beside the script are moved into it once.
function Initialize-LiteraDataFolder {
    param([string]$ScriptRoot)
    $localAppData = [Environment]::GetFolderPath('LocalApplicationData')
    $fallbackFolder = Join-Path $localAppData 'LiteraCloudCompareAPI\Data'
    $candidates = @((Join-Path $ScriptRoot 'Data'), $fallbackFolder)
    # LITERA_COMPARE_DATA (an environment variable) overrides the location: automated tests and portable set-ups.
    if ($env:LITERA_COMPARE_DATA) { $candidates = @($env:LITERA_COMPARE_DATA) + $candidates }
    foreach ($candidate in $candidates) {
        try {
            if (-not (Test-Path -LiteralPath $candidate -PathType Container)) { New-Item -ItemType Directory -Path $candidate -Force -ErrorAction Stop | Out-Null }
            $probe = Join-Path $candidate ('.write-test-{0}' -f [guid]::NewGuid().ToString('N'))
            [System.IO.File]::WriteAllText($probe, 'x')
            Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
            foreach ($name in 'config.json', 'jobs.json', 'server.log', 'server.log.old', 'last-crash.log') {
                $previous = Join-Path $ScriptRoot $name
                $moved = Join-Path $candidate $name
                if ((Test-Path -LiteralPath $previous -PathType Leaf) -and -not (Test-Path -LiteralPath $moved)) {
                    try { Move-Item -LiteralPath $previous -Destination $moved -ErrorAction Stop } catch { }
                }
            }
            # Earlier versions kept this per-user fallback in %LOCALAPPDATA%\LiteraCompare\Data: its files are moved across once
            # (only into the new fallback folder, so another copy of the script is never robbed of its settings).
            $oldFallback = Join-Path $localAppData 'LiteraCompare\Data'
            if ($candidate -eq $fallbackFolder -and (Test-Path -LiteralPath $oldFallback -PathType Container)) {
                foreach ($name in 'config.json', 'jobs.json', 'presets.json', 'server.log', 'server.log.old', 'last-crash.log') {
                    $previous = Join-Path $oldFallback $name
                    $moved = Join-Path $candidate $name
                    if ((Test-Path -LiteralPath $previous -PathType Leaf) -and -not (Test-Path -LiteralPath $moved)) {
                        try { Move-Item -LiteralPath $previous -Destination $moved -ErrorAction Stop } catch { }
                    }
                }
            }
            return $candidate
        } catch { continue }
    }
    return $ScriptRoot    # last resort: behave like earlier versions
}

$DataDir    = Initialize-LiteraDataFolder -ScriptRoot $ScriptRoot
$ConfigDir  = $DataDir
$ConfigPath = Join-Path $ConfigDir 'config.json'
$JobsPath   = Join-Path $ConfigDir 'jobs.json'   # local run history, kept beside config.json
$script:OutputFolders = @{}
$script:CleanupUploadedFiles = $false
$script:DeleteResultFiles = $false
$script:GlobalOutputFolder = ''
$script:LastVerifiedAt = $null
$script:LastVerifiedBaseUrl = $null

# Merge-style save: only the settings that are passed in (bound parameters) change; everything else already in
# config.json is kept.  (The old version wrote every field from script variables, so a caller that passed fewer
# arguments silently overwrote saved settings with stale defaults.)
function Save-AppConfig {
    param([string]$BaseUrl, [string]$ApiKey, [string]$LastSpecPath, [hashtable]$OutputFolders, [bool]$CleanupUploadedFiles, [bool]$DeleteResultFiles,
          [string]$GlobalOutputFolder, [string]$LastVerifiedAt, [string]$LastVerifiedBaseUrl, [System.Collections.IDictionary]$Addin, [bool]$ShowActivityLog, [bool]$OpenAfterSave, [bool]$SaveInSingleFolder)

    if (-not (Test-Path -LiteralPath $ConfigDir)) { New-Item -ItemType Directory -Path $ConfigDir -Force | Out-Null }

    $data = [ordered]@{}
    if (Test-Path -LiteralPath $ConfigPath) {
        try {
            $existing = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
            foreach ($property in $existing.PSObject.Properties) { $data[$property.Name] = $property.Value }
        } catch { }
    }
    foreach ($name in 'BaseUrl', 'LastSpecPath', 'CleanupUploadedFiles', 'DeleteResultFiles', 'GlobalOutputFolder', 'LastVerifiedAt', 'LastVerifiedBaseUrl', 'OutputFolders', 'Addin', 'ShowActivityLog', 'OpenAfterSave', 'SaveInSingleFolder') {
        if ($PSBoundParameters.ContainsKey($name)) { $data[$name] = $PSBoundParameters[$name] }
    }
    if ($PSBoundParameters.ContainsKey('ApiKey')) {
        $cleanKey = ([string]$ApiKey).Trim()
        $data['ApiKeyEncrypted'] = if ($cleanKey) { ConvertTo-SecureString -String $cleanKey -AsPlainText -Force | ConvertFrom-SecureString } else { $null }
    }
    [pscustomobject]$data | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ConfigPath -Encoding UTF8
}

function Get-AppConfig {
    if (-not (Test-Path -LiteralPath $ConfigPath)) { return $null }

    # Parse the JSON on its own - if this fails the file is genuinely corrupt
    # and there is nothing to recover, so returning $null here is correct.
    try {
        $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    } catch {
        Write-Warning "Could not read $ConfigPath - it may be corrupt: $($_.Exception.Message)"
        return $null
    }

    # Decrypt the API key separately.  DPAPI-protected strings are tied to the current Windows user + machine, so
    # this throws if config.json was copied from another machine/profile.  That must NOT discard the other
    # saved settings.
    $apiKey = $null
    if ($config.ApiKeyEncrypted) {
        try {
            $secure = $config.ApiKeyEncrypted | ConvertTo-SecureString
            $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
            try { $apiKey = [Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
        } catch {
            Write-Warning "Saved API key could not be decrypted (config.json may be from a different Windows user/machine) - leaving it blank. Other settings were still loaded. $($_.Exception.Message)"
            $apiKey = $null
        }
    }

    return [pscustomobject]@{
        BaseUrl = $config.BaseUrl; ApiKey = $apiKey; LastSpecPath = $config.LastSpecPath; OutputFolders = $config.OutputFolders
        CleanupUploadedFiles = [bool]$config.CleanupUploadedFiles; DeleteResultFiles = [bool]$config.DeleteResultFiles
        GlobalOutputFolder = [string]$config.GlobalOutputFolder; LastVerifiedAt = $config.LastVerifiedAt; LastVerifiedBaseUrl = $config.LastVerifiedBaseUrl
        Addin = $config.Addin
        ShowActivityLog = if ($null -eq $config.ShowActivityLog) { $true } else { [bool]$config.ShowActivityLog }
        OpenAfterSave = [bool]$config.OpenAfterSave; SaveInSingleFolder = [bool]$config.SaveInSingleFolder
    }
}

# ----------------------------------------------------------------------------
# Activity log.  Every entry is kept in memory so the HTTP-trace checkbox can hide or reveal the HTTP entries
# retroactively.  Defined before everything else so it also works without the UI (-Serve / -NoUi): there it writes
# to the console and, for the server, to $global:LiteraLogFile.  Globals are used on purpose: Write-LiteraLog is called
# from WPF delegates and closures where $script: is not reliable.
# ----------------------------------------------------------------------------
$global:LiteraLogEntries = New-Object System.Collections.ArrayList
$global:LiteraShowHttpTrace = $false
$global:LiteraLogFile = $null

function Test-LogEntryVisible {
    param($Entry)
    return ($Entry.Level -ne 'HTTP') -or $global:LiteraShowHttpTrace
}

function Write-LiteraLog {
    param([string]$Message, [string]$Level = 'INFO')
    $entry = [pscustomobject]@{ Time = (Get-Date -Format 'HH:mm:ss'); Level = $Level; Message = $Message }
    [void]$global:LiteraLogEntries.Add($entry)
    if ($global:LiteraLogEntries.Count -gt 3000) { $global:LiteraLogEntries.RemoveRange(0, 500) }
    if (-not (Test-LogEntryVisible $entry)) { return }
    $line = "[$($entry.Time)] [$Level] $Message"
    if ($null -ne $LogBox) { $LogBox.AppendText("$line`r`n"); $LogBox.ScrollToEnd(); return }
    $color = switch ($Level) { 'ERROR' { 'Red' } 'WARN' { 'Yellow' } 'HTTP' { 'DarkGray' } default { 'Gray' } }
    try { Write-Host $line -ForegroundColor $color } catch { }
    if ($global:LiteraLogFile) { try { Add-Content -LiteralPath $global:LiteraLogFile -Value $line -Encoding UTF8 } catch { } }
}

# ----------------------------------------------------------------------------
# Word add-in: constants, embedded task-pane files and the helpers shared by the Settings window and -Serve.
#   - The task pane (HTML/CSS/JS) and the manifest template are embedded below and served from memory.
#   - Settings (add-in name, port, manifest folder, trusted catalog ...) live in config.json under "Addin".
# ----------------------------------------------------------------------------
$ScriptPath = $PSCommandPath
$AddinId = 'b7d2f4c1-6a3e-4c58-9d41-2f0e8a5c7b19'
$AddinVersion = '1.6.0.0'
$AddinManifestFileName = 'Word add-in manifest.xml'
$AddinOutlookId = 'c3f6a9d2-4b71-4e8a-9a35-6d1f0b2e7c48'
$AddinOutlookManifestFileName = 'Outlook add-in manifest.xml'
$AddinDefaultManifestFolder = Join-Path $ConfigDir 'Add-ins Manifest'    # inside the Data folder
$AddinSideloadKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$AddinCatalogRoot = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs'
$ServerPidPath = Join-Path $ConfigDir 'server.pid'
$ServerStopPath = Join-Path $ConfigDir 'server.stop'
$ServerLogPath = Join-Path $ConfigDir 'server.log'

$AddinHtml = @'
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="addin-token" content="__TOKEN__" />
  <title>__ADDIN_NAME__</title>
  <link rel="stylesheet" href="/taskpane.css" />
  <script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
</head>
<body>
<main class="pane">
  <header class="head">
    <div>
      <h1 class="title">Compare</h1>
      <p class="subtitle" id="subtitle">Understand the differences between documents.</p>
    </div>
    <button type="button" id="history-btn" class="round" title="History" aria-label="History"><svg viewBox="0 0 24 24"><path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l4 2"/></svg></button>
  </header>

  <div id="error" class="error" role="alert" hidden></div>

  <div id="notice" class="notice" role="status" hidden>
    <svg viewBox="0 0 24 24"><path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4"/><path d="M12 17h.01"/></svg>
    <p id="notice-text"></p>
  </div>

  <div id="form">
    <div class="pair">
    <section class="box" id="box-original">
      <h2>Original</h2>
      <div id="options-original" class="list">
        <button type="button" class="row" id="local-original"><svg viewBox="0 0 24 24"><path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/></svg><span>Local device</span></button>
        <button type="button" class="row" id="cur-original" data-office-only><svg viewBox="0 0 24 24"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="m9 15 2 2 4-4"/></svg><span>Current Document</span></button>
        <div id="attachments-original" class="attachments"></div>
      </div>
      <div id="card-original" class="card" hidden>
        <svg viewBox="0 0 24 24"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/></svg>
        <span id="name-original" class="name"></span>
        <button type="button" id="clear-original" class="icon-btn" title="Remove" aria-label="Remove original"><svg viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6"/><path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><line x1="10" x2="10" y1="11" y2="17"/><line x1="14" x2="14" y1="11" y2="17"/></svg></button>
      </div>
      <input type="file" id="file-original" accept=".docx,.docm,.doc,.dotx,.dotm,.dot,.pdf,.rtf,.txt,.xlsx,.xls,.pptx,.pptm,.ppt,.ppsx,.ppsm,.pps,.potx,.potm,.pot" hidden />
      <div id="pwd-row-original" class="pwd" hidden>
        <label for="pwd-original">Password</label>
        <div class="pwd-field"><input type="text" class="secret" id="pwd-original" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false" data-lpignore="true" data-1p-ignore="true" data-form-type="other" placeholder="Enter password" /><button type="button" id="eye-original" class="icon-btn" title="Show or hide the password" aria-label="Show or hide the password"><svg viewBox="0 0 24 24"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg></button></div>
      </div>
    </section>

    <div class="gap"><button type="button" class="swap-btn" id="swap" title="Swap Original and Modified" aria-label="Swap Original and Modified"><svg viewBox="0 0 24 24"><path d="m21 16-4 4-4-4"/><path d="M17 20V4"/><path d="m3 8 4-4 4 4"/><path d="M7 4v16"/></svg></button></div>

    <section class="box" id="box-modified">
      <h2>Modified</h2>
      <div id="options-modified" class="list">
        <button type="button" class="row" id="local-modified"><svg viewBox="0 0 24 24"><path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/></svg><span>Local device</span></button>
        <button type="button" class="row" id="cur-modified" data-office-only><svg viewBox="0 0 24 24"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="m9 15 2 2 4-4"/></svg><span>Current Document</span></button>
        <div id="attachments-modified" class="attachments"></div>
      </div>
      <div id="card-modified" class="card" hidden>
        <svg viewBox="0 0 24 24"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/></svg>
        <span id="name-modified" class="name"></span>
        <button type="button" id="clear-modified" class="icon-btn" title="Remove" aria-label="Remove modified"><svg viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6"/><path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><line x1="10" x2="10" y1="11" y2="17"/><line x1="14" x2="14" y1="11" y2="17"/></svg></button>
      </div>
      <input type="file" id="file-modified" accept=".docx,.docm,.doc,.dotx,.dotm,.dot,.pdf,.rtf,.txt,.xlsx,.xls,.pptx,.pptm,.ppt,.ppsx,.ppsm,.pps,.potx,.potm,.pot" hidden />
      <div id="pwd-row-modified" class="pwd" hidden>
        <label for="pwd-modified">Password</label>
        <div class="pwd-field"><input type="text" class="secret" id="pwd-modified" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false" data-lpignore="true" data-1p-ignore="true" data-form-type="other" placeholder="Enter password" /><button type="button" id="eye-modified" class="icon-btn" title="Show or hide the password" aria-label="Show or hide the password"><svg viewBox="0 0 24 24"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg></button></div>
      </div>
    </section>
    </div>

    <div id="preset-wrap" class="preset" hidden>
      <label for="preset">Preset</label>
      <select id="preset"></select>
    </div>

    <div id="outputs-wrap" class="outputs" hidden>
      <div class="outputs-title">Results to create</div>
      <div id="outputs-list"></div>
    </div>

    <div id="compare-wrap" class="compare-wrap" hidden>
      <button type="button" id="compare" class="primary">Compare</button>
    </div>

    <div id="results" class="list results" hidden>
      <div id="results-title" class="results-title"></div>
      <button type="button" class="row" id="open-word" hidden><svg viewBox="0 0 24 24"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg><span>Open redline in Word</span></button>
      <div class="save-wrap" id="attach-wrap" hidden>
        <button type="button" class="row" id="attach-toggle" aria-haspopup="true" aria-expanded="false"><svg viewBox="0 0 24 24"><path d="m21.44 11.05-9.19 9.19a6 6 0 0 1-8.49-8.49l8.57-8.57A4 4 0 1 1 18 8.84l-8.59 8.57a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg><span>Attach to email</span><svg class="chev" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></button>
        <div id="attach-menu" class="menu" role="menu" hidden></div>
      </div>
      <div class="save-wrap">
        <button type="button" class="row" id="save-toggle" aria-haspopup="true" aria-expanded="false"><svg viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/></svg><span>Save As</span><svg class="chev" viewBox="0 0 24 24"><path d="m6 9 6 6 6-6"/></svg></button>
        <div id="save-menu" class="menu" role="menu" hidden></div>
      </div>
    </div>
  </div>

  <div id="running" class="running" role="status" hidden>
    <div class="spinner" aria-hidden="true"></div>
    <div class="running-text">Comparison in progress…</div>
    <button type="button" id="cancel" class="cancel">Cancel</button>
  </div>
</main>

<aside id="history" class="history" aria-hidden="true" aria-label="History">
  <div class="history-head">
    <button type="button" id="history-close" class="icon-btn" aria-label="Back to Compare" title="Back"><svg viewBox="0 0 24 24"><path d="m15 18-6-6 6-6"/></svg></button>
    <h2>History</h2>
    <button type="button" id="history-x" class="icon-btn close-x" aria-label="Close history" title="Close"><svg viewBox="0 0 24 24"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg></button>
  </div>
  <label class="search"><svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></svg><input type="search" id="history-search" placeholder="Search comparisons" autocomplete="off" /></label>
  <div id="history-list" class="history-list"></div>
  <p id="history-empty" class="history-empty">No recent comparisons yet.</p>
</aside>
<script src="/taskpane.js"></script>
</body>
</html>
'@
$AddinCss = @'
* { box-sizing: border-box; }
:root { --text:#1f1f1f; --muted:#707070; --line:#d2d2d2; --hover:#f0f0f0; --fill:#f3f3f3; --accent:#0c4a82; --drop:#e8f0fa; }
html, body { margin:0; padding:0; background:#fff; color:var(--text); font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif; font-size:15px; }
.pane { display:flex; flex-direction:column; min-height:100vh; padding:14px 16px 18px; }
.title { margin:6px 0 2px; font-family:Georgia,"Times New Roman",serif; font-weight:400; font-size:23px; }
.subtitle { margin:0 0 16px; color:var(--muted); font-size:14px; }
h2 { margin:0 0 4px; font-size:16px; font-weight:700; }
h3 { margin:0 0 4px; font-size:12px; font-weight:700; letter-spacing:.05em; text-transform:uppercase; color:var(--muted); }
svg { width:20px; height:20px; flex:0 0 20px; fill:none; stroke:currentColor; stroke-width:1.8; stroke-linecap:round; stroke-linejoin:round; }
#form { display:flex; flex-direction:column; flex:1; }

/* Flat: no cards, no shadows - headings, plain rows, thin separators */
.box { padding:2px 0 4px; border-radius:8px; }
.box.drop { background:var(--drop); outline:2px dashed #5b8fc7; outline-offset:2px; }
.gap { display:flex; justify-content:flex-end; padding:6px 0; }
.swap-btn { display:flex; align-items:center; justify-content:center; width:36px; height:36px; padding:0; border:1px solid var(--line); border-radius:50%; background:#fff; color:var(--text); cursor:pointer; }
.swap-btn:hover:not(:disabled) { background:var(--hover); }
.swap-btn:disabled { opacity:.4; cursor:default; }

.list { display:flex; flex-direction:column; }
.row { display:flex; align-items:center; gap:14px; width:100%; padding:10px 8px; border:0; border-radius:6px; background:transparent; color:var(--text); font:inherit; font-weight:600; text-align:left; cursor:pointer; }
.row:hover:not(:disabled) { background:var(--hover); }
.row:disabled { opacity:.5; cursor:default; }
/* "Opening in Word..." state: spinner instead of the icon */
.row.busy:disabled { opacity:1; cursor:progress; }
.row.busy svg { display:none; }
.row.busy::before { content:""; flex:0 0 18px; width:18px; height:18px; border:2.5px solid #d4d4d4; border-top-color:#333; border-radius:50%; animation:spin .8s linear infinite; }
.row .chev { width:16px; height:16px; flex-basis:16px; margin-left:-6px; }

.card { display:flex; align-items:center; gap:12px; padding:10px 12px; background:var(--fill); border-radius:6px; }
.card .name { flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.icon-btn { display:flex; align-items:center; justify-content:center; padding:4px; border:0; border-radius:4px; background:transparent; color:var(--text); cursor:pointer; }
.icon-btn:hover { background:#e2e2e2; }

.pwd { margin:10px 0 4px; }
.pwd label { display:block; margin-bottom:4px; font-size:14px; font-weight:700; }
.pwd-field { display:flex; align-items:center; gap:4px; background:var(--fill); border-radius:6px; padding:2px 8px 2px 12px; }
/* The password is masked with CSS instead of type=password, so the browser's "Save your password?" prompt never appears. */
.secret { -webkit-text-security:disc; text-security:disc; }
.secret.reveal { -webkit-text-security:none; text-security:none; }
.pwd-field input { flex:1; min-width:0; border:0; outline:0; background:transparent; padding:9px 0; font:inherit; color:var(--text); }

.notice { display:flex; gap:12px; align-items:flex-start; margin:0 0 14px; padding:12px 14px; border-radius:6px; background:#fff4e0; color:#a33a00; font-size:14px; }
.notice svg { margin-top:2px; }
.notice p { margin:0; }
.notice b { display:block; font-size:15px; }
.error { margin:0 0 14px; padding:10px 12px; border-radius:6px; background:#fdecec; color:#8a1f1f; font-size:14px; word-wrap:break-word; }

.results { margin-top:18px; padding-top:12px; border-top:1px solid #e6e6e6; }
.results-title { padding:0 8px 4px; color:var(--muted); font-size:13px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.save-wrap { position:relative; }
.menu { position:absolute; left:0; top:100%; z-index:10; min-width:230px; margin-top:4px; padding:4px; background:#fff; border:1px solid var(--line); border-radius:8px; box-shadow:0 4px 14px rgba(0,0,0,.16); }
.menu button { display:block; width:100%; padding:9px 10px; border:0; border-radius:5px; background:none; color:var(--text); font:inherit; text-align:left; cursor:pointer; }
.menu button:hover { background:var(--hover); }

.head { display:flex; align-items:flex-start; justify-content:space-between; gap:12px; }
.round { display:flex; align-items:center; justify-content:center; flex:0 0 auto; width:36px; height:36px; margin-top:6px; padding:0; border:0; border-radius:50%; background:transparent; color:var(--text); cursor:pointer; }
.round:hover:not(:disabled) { background:var(--hover); }
.round:disabled { opacity:.4; cursor:default; }

/* History: a panel that slides in over the pane from the right */
.history { position:fixed; top:0; right:0; bottom:0; left:0; z-index:20; display:flex; flex-direction:column; background:#fff; transform:translateX(100%); visibility:hidden; transition:transform .25s ease, visibility 0s linear .25s; }
.history.open { transform:none; visibility:visible; transition:transform .25s ease, visibility 0s; }
.history-head { display:flex; align-items:center; gap:6px; padding:12px 10px 4px; }
.history-head h2 { margin:0; font-size:19px; }
.search { display:flex; align-items:center; gap:8px; margin:10px 16px 8px; padding:0 10px; border-radius:6px; background:var(--fill); }
.search svg { width:18px; height:18px; flex-basis:18px; color:var(--muted); }
.search input { flex:1; min-width:0; border:0; outline:0; background:transparent; padding:10px 0; font:inherit; color:var(--text); }
.history-list { flex:1; overflow-y:auto; padding:0 8px 16px; }
.history-empty { margin:18px 16px; color:var(--muted); font-size:14px; }
.recent-item { display:flex; flex-direction:column; gap:1px; width:100%; padding:10px 8px; border:0; border-radius:6px; background:transparent; color:var(--text); font:inherit; text-align:left; cursor:pointer; }
.recent-item:hover { background:var(--hover); }
.recent-name { font-weight:600; font-size:15px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.recent-when { color:var(--muted); font-size:12.5px; }

/* Compare sits at the bottom of the pane */
.compare-wrap { margin-top:auto; padding-top:24px; }
.primary { width:100%; padding:13px 16px; border:0; border-radius:6px; background:var(--accent); color:#fff; font:inherit; font-size:16px; font-weight:600; cursor:pointer; }
.primary:hover:not(:disabled) { filter:brightness(1.12); }
.primary:disabled { background:#c3ccd6; cursor:default; }

.running { display:flex; flex-direction:column; align-items:center; gap:14px; margin-top:90px; text-align:center; }
.spinner { width:44px; height:44px; border:4px solid #e4e4f4; border-top-color:#2b2b2b; border-radius:50%; animation:spin .9s linear infinite; }
.running-text { font-size:17px; font-weight:700; }
.cancel { padding:9px 24px; border:1px solid var(--line); border-radius:6px; background:#fff; color:var(--text); font:inherit; font-weight:600; cursor:pointer; }
.cancel:hover { background:var(--hover); }
@keyframes spin { to { transform:rotate(360deg); } }
[hidden] { display:none !important; }

.close-x { margin-left:auto; }
.attachments { display:flex; flex-direction:column; }
.attachments .hint-line { margin:6px 8px; color:var(--muted); font-size:13.5px; }
.row.attach .aname { flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.row.attach .asize { flex:0 0 auto; color:var(--muted); font-size:12.5px; font-weight:400; }

.outputs { margin-top:16px; }
.outputs-title { margin-bottom:6px; font-size:14px; font-weight:700; }
.outputs label { display:flex; align-items:center; gap:8px; padding:4px 0; font-size:14px; cursor:pointer; }
.outputs input { margin:0; }
.preset { margin-top:16px; }
.preset label { display:block; margin-bottom:4px; font-size:14px; font-weight:700; }
.preset select { display:block; width:100%; padding:10px 12px; border:0; border-radius:6px; background:var(--fill); color:var(--text); font:inherit; }
'@
$AddinJs = @'
(function () {
  'use strict';

  // ---------------------------------------------------------------------
  // Litera Cloud Compare API task pane - plain HTML/JS, no libraries.
  // The only external script is office.js (loaded by taskpane.html); without it the page still works in a normal
  // browser, where "Current Document" is hidden.
  //
  // Flow: pick Original and Modified (Local device or Current Document) -> the comparison starts by itself ->
  // "Comparison in progress" -> "Save to" appears with every result type the comparison produced.
  // ---------------------------------------------------------------------

  var POLL_MS = 5000;               // the API guide asks for no faster than every 5 s
  var TIMEOUT_MS = 16 * 60 * 1000;  // the service aborts a comparison after 15 minutes

  // Order and wording of the Save menu.  The server requests all of these when it creates the comparison, because a
  // comparison only produces the result files that were requested up front.
  var SAVE_TYPES = [
    { type: 'redline',                   format: 'pdf',  label: 'Redline (PDF)',        prefix: 'Redline' },
    { type: 'redline',                   format: 'docx', label: 'Redline (DOCX)',       prefix: 'Redline' },
    { type: 'redlinewithtrackedchanges', format: 'docx', label: 'Track changes (DOCX)', prefix: 'Track changes' },
    { type: 'redlinepages',              format: 'pdf',  label: 'Redline pages (PDF)',  prefix: 'Redline pages' },
    { type: 'redline',                   format: 'pptx', label: 'Redline (PPTX)',       prefix: 'Redline' },
    { type: 'redline',                   format: 'xlsx', label: 'Redline (XLSX)',       prefix: 'Redline' }
  ];

  // The API accepts these input types only; Word, PDF and text compare with each other, PowerPoint with PowerPoint, Excel with Excel.
  var KIND_EXTENSIONS = {
    document: ['doc', 'docx', 'docm', 'dot', 'dotx', 'dotm', 'rtf', 'txt', 'pdf'],
    presentation: ['ppt', 'pps', 'pot', 'pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm'],
    spreadsheet: ['xls', 'xlsx']
  };
  var KIND_PHRASES = { document: 'a Word / PDF / text file', presentation: 'a PowerPoint file', spreadsheet: 'an Excel file' };
  // Password-protected Office Open XML files are OLE compound files (D0 CF 11 E0) instead of ZIP archives.
  var OOXML_EXTENSIONS = /\.(docx|docm|dotx|dotm|xlsx|pptx|pptm|ppsx|ppsm|potx|potm)$/;

  function kindOf(name) {
    var match = /\.([a-z0-9]+)$/i.exec(String(name || ''));
    var extension = match ? match[1].toLowerCase() : '';
    for (var kind in KIND_EXTENSIONS) {
      if (KIND_EXTENSIONS[kind].indexOf(extension) >= 0) { return kind; }
    }
    return null;
  }

  var MAX_FILE_BYTES = 150 * 1024 * 1024;   // Litera accepts at most 150 MB per file

  // Said before anything is uploaded or downloaded, so nobody waits for the server to refuse the file.
  function sizeProblem(name, size) {
    if (size === 0) { return '"' + name + '" is empty - Litera rejects empty files.'; }
    if (size > MAX_FILE_BYTES) { return '"' + name + '" is ' + Math.round(size / 1048576) + ' MB - the limit is 150 MB per file.'; }
    return '';
  }

  var tokenMeta = document.querySelector('meta[name="addin-token"]');
  var token = tokenMeta ? tokenMeta.getAttribute('content') : '';
  var started = false;
  var MASK_BY_CSS = (typeof CSS !== 'undefined') && !!CSS.supports && CSS.supports('-webkit-text-security', 'disc');

  // What can be asked for, per kind of comparison.  Litera only produces the results requested when the comparison is created,
  // so exactly the ticked ones are requested (a Redline is never turned into track changes behind your back).
  var OUTPUT_CHOICES = {
    document: [
      { type: 'redline', format: 'pdf', label: 'Redline (PDF)', on: true },
      { type: 'redline', format: 'docx', label: 'Redline (DOCX)', on: true },
      { type: 'redlinewithtrackedchanges', format: 'docx', label: 'Track changes (DOCX)', on: false },
      { type: 'redlinepages', format: 'pdf', label: 'Redline pages only (PDF)', on: false }
    ],
    presentation: [
      { type: 'redline', format: 'pdf', label: 'Redline (PDF)', on: true },
      { type: 'redline', format: 'pptx', label: 'Redline (PPTX)', on: true }
    ],
    spreadsheet: [
      { type: 'redline', format: 'xlsx', label: 'Redline (XLSX)', on: true }
    ]
  };
  var outputPick = {};            // 'kind|type|format' -> true / false (what the user ticked; remembered between sessions)
  var outputSignature = '';
  try { outputPick = JSON.parse(window.localStorage.getItem('litera-outputs') || '{}') || {}; } catch (e) { outputPick = {}; }

  var state = {
    docs: { original: null, modified: null },  // { blob, name, password, protected, required }
    busy: false,
    cancelled: false,
    abort: null,
    failed: [],                                // sections whose supplied password the service refused
    preset: '',                                // preset picked in the drop-down ('' = none / the default only)
    result: null                               // { id, files, names }
  };

  function $(id) { return document.getElementById(id); }
  function inOffice() {
    return !!(window.Office && Office.context && Office.context.document && Office.context.document.getFileAsync);
  }
  function sleep(ms) { return new Promise(function (resolve) { setTimeout(resolve, ms); }); }

  // ---- messages: errors only ----------------------------------------------
  function showError(text) {
    var box = $('error');
    box.hidden = !text;
    box.textContent = text || '';
  }

  // ---- server calls ---------------------------------------------------------
  async function api(path, options) {
    options = options || {};
    options.headers = Object.assign({ 'X-Addin-Token': token }, options.headers || {});
    var response = await fetch(path, options);
    var text = await response.text();
    var data = null;
    try { data = text ? JSON.parse(text) : null; } catch (e) { /* not JSON */ }
    if (!response.ok) {
      throw new Error((data && data.error) || ('The local server returned HTTP ' + response.status + '.'));
    }
    return data;
  }

  // ---- file names ---------------------------------------------------------------
  function baseName(name) {
    var dot = String(name || '').lastIndexOf('.');
    return dot > 0 ? name.substring(0, dot) : (name || 'Document');
  }

  function saveType(file) {
    var type = String(file.type).toLowerCase(), format = String(file.format).toLowerCase();
    for (var i = 0; i < SAVE_TYPES.length; i++) {
      if (SAVE_TYPES[i].type === type && SAVE_TYPES[i].format === format) { return { entry: SAVE_TYPES[i], order: i }; }
    }
    return { entry: null, order: SAVE_TYPES.length };
  }

  function labelFor(file) {
    var known = saveType(file).entry;
    return known ? known.label : (file.type + ' (' + String(file.format).toUpperCase() + ')');
  }

  // "Redline - Original and Modified.pdf": distinct per result type, so two DOCX results never collide.
  function suggestedName(file) {
    var known = saveType(file).entry;
    var prefix = known ? known.prefix : String(file.type);
    var names = state.result && state.result.names;
    var middle = names ? baseName(names.original) + ' and ' + baseName(names.modified) : 'Comparison';
    return prefix + ' - ' + middle + '.' + String(file.format).toLowerCase();
  }

  function fileUrl(file, disposition) {
    return '/api/files/' + encodeURIComponent(file.fileId) +
      '?t=' + encodeURIComponent(token) +
      '&name=' + encodeURIComponent(suggestedName(file)) +
      '&disp=' + disposition;
  }

  // ---- rendering ------------------------------------------------------------
  function completedFiles() {
    var files = (state.result ? state.result.files : []).filter(function (f) {
      return String(f.status).toLowerCase() === 'completed' && f.fileId;
    });
    return files.sort(function (a, b) { return saveType(a).order - saveType(b).order; });
  }

  function wordCanOpen() {
    try { return !!(window.Word && Office.context.requirements.isSetSupported('WordApi', '1.3')); }
    catch (e) { return false; }
  }

  function pickWordFile(files) {
    var docx = files.filter(function (f) { return String(f.format).toLowerCase() === 'docx' && !f.deleted; });
    var redline = docx.filter(function (f) { return String(f.type).toLowerCase() === 'redline'; })[0];
    return redline || docx[0] || null;
  }

  // A document the service cannot open without a password (detected up front for DOCX, or after the service says so).
  function needsPassword(doc) { return !!(doc && doc.protected && doc.required && !doc.password); }

  function setNotice(lead, rest) {
    var box = $('notice'), text = $('notice-text');
    text.textContent = '';
    box.hidden = !lead;
    if (!lead) { return; }
    var strong = document.createElement('b');
    strong.textContent = lead;
    text.appendChild(strong);
    text.appendChild(document.createTextNode(rest || ''));
  }

  // "The original document is password-protected." / "...modified..." / "Both documents are..."
  function describe(sections) {
    return sections.length > 1 ? 'Both documents' : 'The ' + sections[0] + ' document';
  }

  function renderActions() {
    var both = !!(state.docs.original && state.docs.modified);
    var blocked = ['original', 'modified'].filter(function (s) { return needsPassword(state.docs[s]); });
    var loading = ['original', 'modified'].some(function (s) { return state.docs[s] && state.docs[s].loading; });
    var kinds = both ? [kindOf(state.docs.original.name), kindOf(state.docs.modified.name)] : null;
    var mismatch = !!(kinds && kinds[0] && kinds[1] && kinds[0] !== kinds[1]);
    $('compare-wrap').hidden = !!(state.result || state.busy);
    var noOutput = both && !mismatch && selectedOutputs().length === 0;
    $('compare').disabled = !both || loading || mismatch || blocked.length > 0 || noOutput;
    var many = blocked.length > 1;
    if (state.busy) {
      setNotice('');
    } else if (mismatch) {
      setNotice("These files can't be compared with each other.",
                ' The original is ' + KIND_PHRASES[kinds[0]] + ' and the modified is ' + KIND_PHRASES[kinds[1]] + '. Choose two of the same kind.');
    } else if (noOutput) {
      setNotice('Choose at least one result to create.', '');
    } else if (state.failed.length) {
      setNotice(state.failed.length > 1 ? 'The passwords were not accepted.' : 'The password for the ' + state.failed[0] + ' document was not accepted.',
                ' Check it and try again, or remove the file from the comparison.');
    } else if (blocked.length) {
      setNotice(describe(blocked) + (many ? ' are' : ' is') + ' password-protected.',
                many ? ' Enter the passwords to continue or remove those files from the comparison.'
                     : ' Enter the password to continue or remove the file from the comparison.');
    } else {
      setNotice('');
    }
  }

  function render() {
    var running = state.busy;
    $('running').hidden = !running;
    $('form').hidden = running;

    ['original', 'modified'].forEach(function (section) {
      var doc = state.docs[section];
      $('options-' + section).hidden = !!doc;
      $('card-' + section).hidden = !doc;
      if (doc) { $('name-' + section).textContent = doc.name + (doc.loading ? ' (loading\u2026)' : ''); $('name-' + section).title = doc.name; }
      var row = $('pwd-row-' + section);
      // Directly under its own document; not shown once results are on screen.
      row.hidden = !!state.result || !(doc && doc.protected);
      if (doc && doc.protected) {
        var input = $('pwd-' + section);
        if (input.value !== (doc.password || '')) { input.value = doc.password || ''; }
        input.placeholder = doc.required ? 'Enter password' : 'Password, if the PDF asks for one';
      }
    });
    $('swap').disabled = !(state.docs.original || state.docs.modified);
    if (outlookMode) { renderAttachments(); }
    $('history-btn').disabled = running;

    var files = completedFiles();
    var hasResult = !!state.result && files.length > 0;
    $('results').hidden = !hasResult;
    if (hasResult) {
      var names = state.result.names;
      $('results-title').textContent = names ? names.original + ' vs ' + names.modified : '';
      buildSaveMenu(files);
      $('attach-wrap').hidden = !composeMode;
      if (composeMode) { buildAttachMenu(files); }
      var wordFile = pickWordFile(files);
      $('open-word').hidden = !(wordFile && wordCanOpen());
    }
    renderPresets();
    renderOutputs();
    renderActions();
  }

  // ---- save menu ---------------------------------------------------------------
  function closeSaveMenu() {
    $('save-menu').hidden = true;
    $('save-toggle').setAttribute('aria-expanded', 'false');
    $('attach-menu').hidden = true;
    $('attach-toggle').setAttribute('aria-expanded', 'false');
  }

  function buildSaveMenu(files) {
    var menu = $('save-menu');
    menu.textContent = '';
    closeSaveMenu();
    files.forEach(function (file) {
      var item = document.createElement('button');
      item.type = 'button';
      item.setAttribute('role', 'menuitem');
      item.disabled = !!file.deleted;
      item.textContent = labelFor(file) + (file.deleted ? ' \u2013 removed from the server' : '');
      item.addEventListener('click', function () { closeSaveMenu(); saveFile(file); });
      menu.appendChild(item);
    });
  }

  function toggleSaveMenu(event) {
    event.stopPropagation();
    $('attach-menu').hidden = true;
    var menu = $('save-menu');
    menu.hidden = !menu.hidden;
    $('save-toggle').setAttribute('aria-expanded', String(!menu.hidden));
  }

  // "Delete results" in Settings: once a result has been saved, opened in Word or attached, the server deletes its copy on the
  // Litera side (confidentiality).  The menus then show the entry as removed.  Without that setting nothing happens.
  function releaseFile(file) {
    return api('/api/files/' + encodeURIComponent(file.fileId) + '/release', { method: 'POST' }).then(function (answer) {
      if (answer && answer.deleted) { file.deleted = true; render(); }
    }).catch(function () { /* the copy simply stays on the server until it expires */ });
  }

  var savingFile = false;

  async function saveFile(file) {
    if (savingFile) { return; }
    savingFile = true;
    try {
      var response = await fetch(fileUrl(file, 'attachment'), { headers: { 'X-Addin-Token': token } });
      if (!response.ok) { throw new Error('HTTP ' + response.status); }
      var blob = await response.blob();
      var link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = suggestedName(file);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(function () { URL.revokeObjectURL(link.href); }, 2000);
      releaseFile(file);
    } catch (error) {
      // Some Office web views block script-started downloads; the default browser can always save the file.
      var absolute = window.location.origin + fileUrl(file, 'attachment');
      try {
        if (inOffice() && Office.context.ui && Office.context.ui.openBrowserWindow) { Office.context.ui.openBrowserWindow(absolute); return; }
      } catch (e) { /* fall through */ }
      showError('Could not save the file: ' + (error.message || error));
    } finally {
      setTimeout(function () { savingFile = false; }, 800);
    }
  }

  function blobToBase64(blob) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(String(reader.result).split(',')[1]); };
      reader.onerror = function () { reject(reader.error); };
      reader.readAsDataURL(blob);
    });
  }

  // Opening a redline takes a moment.  The button reacts at once ("Opening in Word...", disabled) and stays locked for a short
  // cool-down after Word has been asked, so impatient repeat clicks cannot open several Word windows.
  var openingInWord = false;
  var OPEN_COOLDOWN_MS = 2500;

  function setOpening(on) {
    var button = $('open-word');
    button.disabled = on;
    button.classList.toggle('busy', on);
    button.setAttribute('aria-busy', String(on));
    button.querySelector('span').textContent = on ? 'Opening in Word\u2026' : 'Open redline in Word';
  }

  async function openInWord() {
    if (openingInWord) { return; }
    var file = pickWordFile(completedFiles());
    if (!file) { return; }
    openingInWord = true;
    setOpening(true);
    try {
      var response = await fetch(fileUrl(file, 'attachment'), { headers: { 'X-Addin-Token': token } });
      if (!response.ok) { throw new Error('Download failed (HTTP ' + response.status + ').'); }
      var base64 = await blobToBase64(await response.blob());
      await Word.run(async function (context) {
        var created = context.application.createDocument(base64);
        context.load(created);
        await context.sync();
        created.open();
        await context.sync();
      });
      releaseFile(file);
    } catch (error) {
      showError('Could not open the redline in Word: ' + (error.message || error));
    } finally {
      setTimeout(function () { openingInWord = false; setOpening(false); }, OPEN_COOLDOWN_MS);
    }
  }

  // ---- choosing documents ------------------------------------------------------------
  function officeFileToBlob(file) {
    return new Promise(function (resolve, reject) {
      var total = file.sliceCount, index = 0, parts = [];
      function next() {
        file.getSliceAsync(index, function (result) {
          if (result.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            reject(new Error(result.error && result.error.message || 'Could not read the document.'));
            return;
          }
          parts.push(new Uint8Array(result.value.data));
          index++;
          if (index < total) { next(); }
          else {
            file.closeAsync();
            resolve(new Blob(parts, { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
          }
        });
      }
      next();
    });
  }

  function currentDocumentName() {
    var name = 'Current document.docx';
    var url = Office.context.document.url;
    if (url) {
      var raw = url.split(/[\/\\]/).pop().split('?')[0];
      try { raw = decodeURIComponent(raw); } catch (e) { /* keep raw */ }
      if (raw) { name = raw; }
    }
    if (!/\.(docx?|docm|dotx?|dotm|pdf|rtf|txt)$/i.test(name)) { name += '.docx'; }
    return name;
  }

  function readBytes(blob, start, end) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(new Uint8Array(reader.result)); };
      reader.onerror = function () { reject(reader.error); };
      reader.readAsArrayBuffer(blob.slice(start, end));
    });
  }

  function bytesToText(bytes) {
    var out = '';
    for (var i = 0; i < bytes.length; i++) { out += String.fromCharCode(bytes[i]); }
    return out;
  }

  // Look for a password before comparing.  A password-protected DOCX is an OLE compound file (D0 CF 11 E0) instead of the
  // usual ZIP ("PK"): a password is required.  A PDF with an /Encrypt entry may need one, or may only be restricted
  // (owner password), so for PDFs the field is shown but not enforced.  Anything missed is caught when the service
  // answers with a password error.
  async function detectProtection(doc) {
    var name = doc.name.toLowerCase();
    try {
      if (OOXML_EXTENSIONS.test(name)) {
        var head = await readBytes(doc.blob, 0, 4);
        if (head[0] === 0xD0 && head[1] === 0xCF && head[2] === 0x11 && head[3] === 0xE0) { doc.protected = true; doc.required = true; }
      } else if (/\.pdf$/.test(name)) {
        var size = doc.blob.size;
        var sample = bytesToText(await readBytes(doc.blob, 0, Math.min(size, 2048))) + bytesToText(await readBytes(doc.blob, Math.max(0, size - 4096), size));
        if (/\/Encrypt\b/.test(sample)) { doc.protected = true; doc.required = false; }
      }
    } catch (e) { /* unreadable here: the service will report it */ }
  }

  async function setDocument(section, doc) {
    if (!kindOf(doc.name)) { showError('"' + doc.name + '" is not a supported file type.'); return; }
    var problem = sizeProblem(doc.name, doc.blob && doc.blob.size);
    if (problem) { showError(problem); return; }
    doc.password = '';
    doc.protected = false;
    doc.required = false;
    state.docs[section] = doc;
    state.result = null;
    state.failed = [];
    showError('');
    render();
    await detectProtection(doc);
    if (state.docs[section] === doc) { render(); }
  }

  function swapDocuments() {
    var swapped = state.docs.original;
    state.docs.original = state.docs.modified;
    state.docs.modified = swapped;
    state.result = null;
    state.failed = [];
    showError('');
    render();
  }

  function useCurrentDocument(section) {
    Office.context.document.getFileAsync(Office.FileType.Compressed, function (result) {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        showError('Could not read the current document: ' + (result.error && result.error.message));
        return;
      }
      officeFileToBlob(result.value).then(function (blob) {
        setDocument(section, { blob: blob, name: currentDocumentName() });
      }).catch(function (error) { showError(error.message); });
    });
  }

  function useLocalFile(section, input) {
    if (!input.files.length) { return; }
    var file = input.files[0];
    input.value = '';
    setDocument(section, { blob: file, name: file.name });
  }

  // ---- Outlook: choose the documents from the open email's attachments ---------------------------------
  var outlookMode = false;
  var attachments = [];    // [{ id, name, size, kind }] - regular file attachments Litera can compare
  var ATTACH_ICON = '<svg viewBox="0 0 24 24"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/></svg>';

  function inOutlook() {
    return !!(window.Office && Office.context && Office.context.mailbox && Office.context.mailbox.item);
  }

  function formatSize(bytes) {
    if (!bytes && bytes !== 0) { return ''; }
    if (bytes < 1024) { return bytes + ' B'; }
    if (bytes < 1048576) { return Math.round(bytes / 1024) + ' KB'; }
    return (bytes / 1048576).toFixed(1) + ' MB';
  }

  function base64ToBlob(base64) {
    var binary = atob(base64);
    var bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i++) { bytes[i] = binary.charCodeAt(i); }
    return new Blob([bytes]);
  }

  // ---- smart default: when the message has two files with similar names (Contract v1.docx / Contract v2.docx) they are
  // preselected as Original and Modified.  The user can still change either one; nothing is compared until Compare is clicked.
  var autoSelected = false;
  var NOISE_WORDS = /\b(?:v|ver|version|rev|revision|r)[\s._-]*\d+(?:\.\d+)*\b|\b(?:draft|final|redline|redlined|clean|marked|markup|signed|executed|copy|updated|latest|new|old|original|modified|revised|current)\b|\(\d+\)|\b\d{4}[-._]?\d{2}[-._]?\d{2}\b|\b\d{1,2}[-._]\d{1,2}[-._]\d{2,4}\b/gi;

  function stemOf(name) { return String(name || '').replace(/\.[^.]+$/, ''); }

  // "Contract_v2 (final).docx" -> "contract": version numbers, status words, dates and copy markers are removed.
  function normalizeName(name) {
    return stemOf(name).toLowerCase().replace(/[_\-.]+/g, ' ').replace(NOISE_WORDS, ' ').replace(/\d+/g, ' ').replace(/[()\[\]]/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function editDistance(a, b) {
    var previous = [], i, j;
    for (j = 0; j <= b.length; j++) { previous[j] = j; }
    for (i = 1; i <= a.length; i++) {
      var current = [i];
      for (j = 1; j <= b.length; j++) {
        current[j] = Math.min(current[j - 1] + 1, previous[j] + 1, previous[j - 1] + (a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1));
      }
      previous = current;
    }
    return previous[b.length];
  }

  function nameSimilarity(first, second) {
    var a = normalizeName(first), b = normalizeName(second);
    if (!a || !b) { return 0; }                 // names made only of version / status words say nothing
    if (a === b) { return 1; }
    return 1 - editDistance(a, b) / Math.max(a.length, b.length);
  }

  function versionOf(name) {
    var match = /(?:^|[\s._-])(?:v|ver|version|rev|revision|r)[\s._-]*(\d+(?:\.\d+)?)/i.exec(stemOf(name));
    return match ? parseFloat(match[1]) : null;
  }

  function statusRank(name) {
    var text = stemOf(name).toLowerCase();
    if (/\b(?:original|draft|old|previous)\b/.test(text)) { return 0; }
    if (/\b(?:final|revised|updated|new|latest|modified|redline|redlined|signed|executed|current)\b/.test(text)) { return 2; }
    return 1;
  }

  // Which of two similar files is the Original: the lower version number, else the earlier status (draft < final), else the
  // order they are attached in.
  function orderedPair(first, second) {
    var firstVersion = versionOf(first.name), secondVersion = versionOf(second.name);
    if (firstVersion !== null && secondVersion !== null && firstVersion !== secondVersion) { return firstVersion < secondVersion ? [first, second] : [second, first]; }
    var firstRank = statusRank(first.name), secondRank = statusRank(second.name);
    if (firstRank !== secondRank) { return firstRank < secondRank ? [first, second] : [second, first]; }
    return [first, second];
  }

  function pickLikelyPair(list) {
    var best = null, bestScore = 0;
    for (var i = 0; i < list.length; i++) {
      for (var j = i + 1; j < list.length; j++) {
        if (list[i].kind !== list[j].kind) { continue; }
        var score = nameSimilarity(list[i].name, list[j].name);
        if (score >= 0.75 && score > bestScore) { best = [list[i], list[j]]; bestScore = score; }
      }
    }
    return best ? orderedPair(best[0], best[1]) : null;
  }

  function autoSelectLikelyPair() {
    if (autoSelected || attachments.length < 2) { return; }
    autoSelected = true;                          // once per message, even when nothing matches
    if (state.docs.original || state.docs.modified || state.busy || state.result) { return; }
    var pair = pickLikelyPair(attachments);
    if (!pair) { return; }
    useAttachment('original', pair[0]);
    useAttachment('modified', pair[1]);
  }

  function loadAttachments() {
    var item = Office.context.mailbox.item;
    function accept(list) {
      draftNames = (list || []).filter(function (a) { return !a.isInline; }).map(function (a) { return String(a.name).toLowerCase(); });
      attachments = (list || []).filter(function (a) {
        return !a.isInline && String(a.attachmentType).toLowerCase() === 'file' && kindOf(a.name);
      }).map(function (a) { return { id: a.id, name: a.name, size: a.size, kind: kindOf(a.name) }; });
      renderAttachments();
      if (composeMode && state.result && completedFiles().length) { buildAttachMenu(completedFiles()); }
      autoSelectLikelyPair();
    }
    if (item.getAttachmentsAsync) {
      item.getAttachmentsAsync(function (result) {
        accept(result.status === Office.AsyncResultStatus.Succeeded ? result.value : (item.attachments || []));
      });
    } else {
      accept(item.attachments || []);
    }
  }

  // One row per attachment in each section.  An attachment already chosen for the other section, or of a different
  // kind than the document chosen there, is shown greyed out.
  function renderAttachments() {
    ['original', 'modified'].forEach(function (section) {
      var holder = $('attachments-' + section);
      holder.textContent = '';
      if (!attachments.length) {
        var note = document.createElement('p');
        note.className = 'hint-line';
        note.textContent = 'This email has no attachments to compare.';
        holder.appendChild(note);
        return;
      }
      var other = state.docs[section === 'original' ? 'modified' : 'original'];
      var otherKind = other ? kindOf(other.name) : null;
      attachments.forEach(function (attachment) {
        var used = !!(other && other.attachmentId === attachment.id);
        var different = !!(otherKind && otherKind !== attachment.kind);
        var button = document.createElement('button');
        button.type = 'button';
        button.className = 'row attach';
        button.disabled = used || different || state.busy;
        button.title = used ? 'Already chosen as the other document' : (different ? 'A different kind of file than the other document' : attachment.name);
        button.innerHTML = ATTACH_ICON;
        var name = document.createElement('span');
        name.className = 'aname';
        name.textContent = attachment.name;
        var size = document.createElement('span');
        size.className = 'asize';
        size.textContent = formatSize(attachment.size);
        button.appendChild(name);
        button.appendChild(size);
        button.addEventListener('click', function () { useAttachment(section, attachment); });
        holder.appendChild(button);
      });
      var anyLeft = attachments.some(function (a) {
        return !(other && other.attachmentId === a.id) && !(otherKind && otherKind !== a.kind);
      });
      if (other && !anyLeft) {
        var none = document.createElement('p');
        none.className = 'hint-line';
        none.textContent = 'No other attachment of this kind in this email. Use Local device to choose a file.';
        holder.appendChild(none);
      }
    });
  }

  function useAttachment(section, attachment) {
    var attachmentProblem = sizeProblem(attachment.name, attachment.size);
    if (attachmentProblem) { showError(attachmentProblem); return; }
    var doc = { blob: null, name: attachment.name, attachmentId: attachment.id, loading: true, password: '', protected: false, required: false };
    state.docs[section] = doc;
    state.result = null;
    state.failed = [];
    showError('');
    render();
    Office.context.mailbox.item.getAttachmentContentAsync(attachment.id, function (result) {
      if (state.docs[section] !== doc) { return; }    // removed or replaced while it was loading
      function fail(message) { state.docs[section] = null; showError(message); render(); }
      if (result.status !== Office.AsyncResultStatus.Succeeded) { fail('Could not read the attachment: ' + (result.error && result.error.message)); return; }
      if (String(result.value.format).toLowerCase() !== 'base64') { fail('This attachment cannot be downloaded for comparison (it is not a regular file attachment).'); return; }
      try { doc.blob = base64ToBlob(result.value.content); } catch (e) { fail('Could not decode the attachment.'); return; }
      doc.loading = false;
      render();
      detectProtection(doc).then(function () { if (state.docs[section] === doc) { render(); } });
    });
  }

  function onItemChanged() {
    state.docs.original = null;
    state.docs.modified = null;
    state.result = null;
    state.failed = [];
    showError('');
    attachments = [];
    autoSelected = false;
    loadAttachments();
    render();
  }

  // ---- Outlook compose mode: attach a result straight to the message being written ----------------------------
  var composeMode = false;
  var draftNames = [];          // lower-case names of the files already attached to the draft
  var attachingFile = false;
  var attachedTimer = null;

  function wasAttached(file) { return draftNames.indexOf(suggestedName(file).toLowerCase()) >= 0; }

  function buildAttachMenu(files) {
    var menu = $('attach-menu');
    menu.textContent = '';
    files.forEach(function (file) {
      var item = document.createElement('button');
      item.type = 'button';
      item.setAttribute('role', 'menuitem');
      var already = wasAttached(file);
      item.disabled = already || !!file.deleted;
      item.textContent = labelFor(file) + (file.deleted ? ' \u2013 removed from the server' : (already ? ' \u2013 attached' : ''));
      item.addEventListener('click', function () { closeSaveMenu(); attachResult(file); });
      menu.appendChild(item);
    });
  }

  function toggleAttachMenu(event) {
    event.stopPropagation();
    $('save-menu').hidden = true;
    var menu = $('attach-menu');
    menu.hidden = !menu.hidden;
    $('attach-toggle').setAttribute('aria-expanded', String(!menu.hidden));
  }

  function setAttachButton(text, busy) {
    var button = $('attach-toggle');
    button.disabled = busy;
    button.classList.toggle('busy', busy);
    button.querySelector('span').textContent = text;
  }

  async function attachResult(file) {
    if (attachingFile) { return; }
    attachingFile = true;
    clearTimeout(attachedTimer);
    setAttachButton('Attaching\u2026', true);
    var done = false;
    try {
      var response = await fetch(fileUrl(file, 'attachment'), { headers: { 'X-Addin-Token': token } });
      if (!response.ok) { throw new Error('Download failed (HTTP ' + response.status + ').'); }
      var base64 = await blobToBase64(await response.blob());
      await new Promise(function (resolve, reject) {
        Office.context.mailbox.item.addFileAttachmentFromBase64Async(base64, suggestedName(file), { isInline: false }, function (result) {
          if (result.status === Office.AsyncResultStatus.Succeeded) { resolve(); }
          else { reject(new Error((result.error && result.error.message) || 'Outlook did not accept the attachment.')); }
        });
      });
      done = true;
      releaseFile(file);
    } catch (error) {
      showError('Could not attach the result to the email: ' + (error.message || error));
    } finally {
      attachingFile = false;
      setAttachButton(done ? 'Attached \u2713' : 'Attach to email', false);
      if (done) {
        attachedTimer = setTimeout(function () { setAttachButton('Attach to email', false); }, 2500);
        loadAttachments();      // the draft now has the file: the menu marks it and the document lists include it
      }
    }
  }

  // ---- compare presets ----------------------------------------------------------------------------------------------
  // A preset is sent only when picked; the default preset of a kind of file is always sent by the server.
  var presetInfo = { presets: [], defaults: {} };
  var presetSignature = '';

  function currentKind() {
    var original = state.docs.original, modified = state.docs.modified;
    var originalKind = original ? kindOf(original.name) : null;
    var modifiedKind = modified ? kindOf(modified.name) : null;
    if (original && modified && originalKind !== modifiedKind) { return null; }
    return originalKind || modifiedKind;
  }

  function outputKey(kind, choice) { return kind + '|' + choice.type + '|' + choice.format; }

  function isOutputOn(kind, choice) {
    var key = outputKey(kind, choice);
    return Object.prototype.hasOwnProperty.call(outputPick, key) ? !!outputPick[key] : choice.on;
  }

  // The results to request for the current kind of comparison.
  function selectedOutputs() {
    var kind = currentKind();
    return (OUTPUT_CHOICES[kind] || []).filter(function (c) { return isOutputOn(kind, c); })
      .map(function (c) { return { type: c.type, format: c.format }; });
  }

  function renderOutputs() {
    var kind = currentKind();
    var choices = (kind && !state.result) ? (OUTPUT_CHOICES[kind] || []) : [];
    // A single possible result needs no choice.
    $('outputs-wrap').hidden = choices.length < 2;
    var signature = String(kind) + '|' + choices.map(function (c) { return isOutputOn(kind, c) ? '1' : '0'; }).join('');
    if (signature === outputSignature) { return; }
    outputSignature = signature;
    var list = $('outputs-list');
    list.textContent = '';
    choices.forEach(function (choice) {
      var label = document.createElement('label');
      var box = document.createElement('input');
      box.type = 'checkbox';
      box.checked = isOutputOn(kind, choice);
      box.addEventListener('change', function () {
        outputPick[outputKey(kind, choice)] = box.checked;
        try { window.localStorage.setItem('litera-outputs', JSON.stringify(outputPick)); } catch (e) { /* remembered choices are optional */ }
        renderActions();
      });
      label.appendChild(box);
      label.appendChild(document.createTextNode(choice.label));
      list.appendChild(label);
    });
  }

  function renderPresets() {
    var kind = currentKind();
    var list = kind ? presetInfo.presets.filter(function (p) { return p.family === kind; }) : [];
    var defaultName = kind ? (presetInfo.defaults[kind] || '') : '';
    var signature = kind + '|' + defaultName + '|' + list.map(function (p) { return p.name; }).join('\u0001');
    $('preset-wrap').hidden = list.length === 0;
    if (signature === presetSignature) { return; }
    presetSignature = signature;
    var select = $('preset');
    select.textContent = '';
    var none = document.createElement('option');
    none.value = '';
    none.textContent = defaultName ? 'Default preset: ' + defaultName : 'No preset';
    select.appendChild(none);
    list.filter(function (p) { return p.name !== defaultName; }).forEach(function (p) {
      var option = document.createElement('option');
      option.value = p.name;
      option.textContent = p.name;
      select.appendChild(option);
    });
    var stillThere = list.some(function (p) { return p.name === state.preset && p.name !== defaultName; });
    state.preset = stillThere ? state.preset : '';
    select.value = state.preset;
  }

  function loadPresets() {
    return api('/api/presets').then(function (data) {
      // Whatever the server answers, the page keeps a well-formed list (a bad answer must never break rendering).
      presetInfo = { presets: (data && Array.isArray(data.presets)) ? data.presets : [], defaults: (data && data.defaults) || {} };
      presetSignature = '';
      renderPresets();
    }).catch(function () { /* presets are optional */ });
  }

  // ---- drag and drop: drop a file on the Original or Modified area --------------------------
  function acceptable(file) { return !!kindOf(file.name); }

  function wireDrop(section) {
    var box = $('box-' + section);
    ['dragenter', 'dragover'].forEach(function (type) {
      box.addEventListener(type, function (e) {
        if (state.busy) { return; }
        e.preventDefault();
        if (e.dataTransfer) { e.dataTransfer.dropEffect = 'copy'; }
        box.classList.add('drop');
      });
    });
    box.addEventListener('dragleave', function (e) {
      if (!e.relatedTarget || !box.contains(e.relatedTarget)) { box.classList.remove('drop'); }
    });
    box.addEventListener('drop', function (e) {
      e.preventDefault();
      box.classList.remove('drop');
      if (state.busy) { return; }
      var file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (!file) { return; }
      if (!acceptable(file)) { showError('"' + file.name + '" is not a supported file type.'); return; }
      setDocument(section, { blob: file, name: file.name });
    });
  }

  function clearSection(section) {
    state.docs[section] = null;
    state.result = null;
    state.failed = [];
    showError('');
    render();
  }

  // ---- compare ------------------------------------------------------------------------
  async function uploadDocument(doc, signal) {
    return api('/api/upload?name=' + encodeURIComponent(doc.name), {
      method: 'POST',
      headers: { 'Content-Type': 'application/octet-stream' },
      body: doc.blob,
      signal: signal
    });
  }

  async function waitForResult(id, signal) {
    var begun = Date.now();
    while (true) {
      if (state.cancelled) { throw new Error('cancelled'); }
      var status = await api('/api/compare/' + encodeURIComponent(id), { signal: signal });
      if (status.state === 'Completed') { return status; }
      if (status.state === 'Failed') { throw new Error(status.message || 'The comparison failed.'); }
      if (Date.now() - begun > TIMEOUT_MS) {
        throw new Error('Timed out waiting for the comparison. It may still finish on the server.');
      }
      await sleep(POLL_MS);
    }
  }

  async function runCompare() {
    if (state.busy || !state.docs.original || !state.docs.modified) { return; }
    if (state.docs.original.loading || state.docs.modified.loading) { return; }
    if (needsPassword(state.docs.original) || needsPassword(state.docs.modified)) { renderActions(); return; }
    state.cancelled = false;
    state.result = null;
    showError('');
    state.abort = new AbortController();
    state.busy = true;
    render();
    try {
      var original = await uploadDocument(state.docs.original, state.abort.signal);
      var modified = await uploadDocument(state.docs.modified, state.abort.signal);
      // Only the ticked results are requested: Litera creates nothing else.
      var created = await api('/api/compare', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: state.abort.signal,
        body: JSON.stringify({
          originalId: original.id,
          modifiedId: modified.id,
          originalName: state.docs.original.name,
          modifiedName: state.docs.modified.name,
          originalPassword: state.docs.original.password || '',
          modifiedPassword: state.docs.modified.password || '',
          preset: state.preset,
          outputs: selectedOutputs()
        })
      });
      var done = await waitForResult(created.id, state.abort.signal);
      state.result = {
        id: created.id, files: done.files || [],
        names: { original: state.docs.original.name, modified: state.docs.modified.name }
      };
      state.failed = [];
      if (!completedFiles().length) { state.result = null; showError('The comparison finished but produced no result file.'); }
      loadRecent();
      loadPresets();
    } catch (error) {
      var message = (error && error.message) || String(error);
      if (state.cancelled || (error && error.name === 'AbortError') || message === 'cancelled') {
        // Cancelled: back to the document list, nothing to report.
      } else if (/password/i.test(message)) {
        // Show the password field under the document(s) the service named; both when it does not say which.
        var named = [/original/i.test(message), /modified/i.test(message)];
        var which = (named[0] !== named[1]) ? [named[0] ? 'original' : 'modified'] : ['original', 'modified'];
        state.failed = [];
        which.forEach(function (section) {
          var doc = state.docs[section];
          if (!doc) { return; }
          if (doc.password) { state.failed.push(section); }
          doc.protected = true;
          doc.required = true;
        });
      } else {
        showError(message);
      }
    } finally {
      state.abort = null;
      state.busy = false;
      render();
    }
  }

  function cancelCompare() {
    state.cancelled = true;
    if (state.abort) { state.abort.abort(); }
  }

  // ---- recent comparisons (from the server's jobs.json; results stay on the Litera server for about two days) ----
  function formatWhen(iso) {
    var date = new Date(iso);
    if (isNaN(date.getTime())) { return ''; }
    return date.toLocaleString([], { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' });
  }

  var historyItems = [];

  function renderHistory() {
    var query = $('history-search').value.trim().toLowerCase();
    var list = $('history-list');
    list.textContent = '';
    var shown = historyItems.filter(function (item) {
      if (!query) { return true; }
      return (item.original + ' ' + item.modified + ' ' + formatWhen(item.createdAt)).toLowerCase().indexOf(query) >= 0;
    });
    $('history-empty').hidden = shown.length > 0;
    $('history-empty').textContent = historyItems.length ? 'No comparisons match your search.' : 'No recent comparisons yet.';
    shown.forEach(function (item) {
      var button = document.createElement('button');
      button.type = 'button';
      button.className = 'recent-item';
      button.title = item.original + ' vs ' + item.modified;
      var name = document.createElement('span');
      name.className = 'recent-name';
      name.textContent = baseName(item.original) + ' vs ' + baseName(item.modified);
      var when = document.createElement('span');
      when.className = 'recent-when';
      when.textContent = formatWhen(item.createdAt);
      button.appendChild(name);
      button.appendChild(when);
      button.addEventListener('click', function () { openRecent(item); });
      list.appendChild(button);
    });
  }

  function loadRecent() {
    return api('/api/recent').then(function (data) {
      historyItems = (data && data.items) || [];
      renderHistory();
    }).catch(function (error) {
      // The history is optional, but say why it is empty instead of showing "No recent comparisons yet".
      historyItems = [];
      renderHistory();
      $('history-empty').hidden = false;
      $('history-empty').textContent = 'The history could not be loaded: ' + (error && error.message ? error.message : 'unknown error');
    });
  }

  function openHistory() {
    if (state.busy) { return; }
    $('history-search').value = '';
    renderHistory();
    $('history').classList.add('open');
    $('history').setAttribute('aria-hidden', 'false');
    loadRecent();
    setTimeout(function () { $('history-search').focus(); }, 280);
  }

  function closeHistory() {
    $('history').classList.remove('open');
    $('history').setAttribute('aria-hidden', 'true');
  }

  async function openRecent(item) {
    closeHistory();
    if (state.busy) { return; }
    try {
      var status = await api('/api/recent/' + encodeURIComponent(item.id));
      if (status.state !== 'Completed') { showError('That comparison has not finished yet.'); return; }
      state.result = { id: item.id, files: status.files || [], names: { original: item.original, modified: item.modified } };
      state.failed = [];
      showError('');
      if (!completedFiles().length) { state.result = null; render(); showError('No result files are available for that comparison.'); return; }
      render();
    } catch (error) {
      showError(error.message || String(error));
    }
  }

  // ---- start-up ---------------------------------------------------------------------------
  async function checkConnection() {
    try {
      var config = await api('/api/config');
      if (!config.connected) {
        showError(config.problem || 'Not connected to Litera. Open Settings in the Litera Cloud Compare API tool and check the Base URL and API key.');
      }
    } catch (error) {
      showError('Cannot reach the local Compare server: ' + error.message);
    }
  }

  function init() {
    if (started) { return; }
    started = true;
    var office = inOffice();
    outlookMode = inOutlook();
    Array.prototype.forEach.call(document.querySelectorAll('[data-office-only]'), function (el) { el.hidden = !office || outlookMode; });

    ['original', 'modified'].forEach(function (section) {
      $('local-' + section).addEventListener('click', function () { $('file-' + section).click(); });
      $('file-' + section).addEventListener('change', function (e) { useLocalFile(section, e.target); });
      $('clear-' + section).addEventListener('click', function () { clearSection(section); });
      if (office) { $('cur-' + section).addEventListener('click', function () { useCurrentDocument(section); }); }
      wireDrop(section);
      $('pwd-' + section).addEventListener('input', function (e) {
        var doc = state.docs[section];
        if (doc) { doc.password = e.target.value; }
        state.failed = state.failed.filter(function (s) { return s !== section; });
        renderActions();
      });
      var secret = $('pwd-' + section);
      if (!MASK_BY_CSS) { secret.type = 'password'; secret.classList.remove('secret'); }
      $('eye-' + section).addEventListener('click', function () {
        if (MASK_BY_CSS) { secret.classList.toggle('reveal'); }
        else { secret.type = secret.type === 'password' ? 'text' : 'password'; }
      });
    });
    $('compare').addEventListener('click', runCompare);
    $('swap').addEventListener('click', swapDocuments);
    $('cancel').addEventListener('click', cancelCompare);
    $('open-word').addEventListener('click', openInWord);
    $('save-toggle').addEventListener('click', toggleSaveMenu);
    $('preset').addEventListener('change', function (e) { state.preset = e.target.value; });
    window.addEventListener('focus', loadPresets);    // presets are edited in the desktop tool
    $('attach-toggle').addEventListener('click', toggleAttachMenu);
    $('history-btn').addEventListener('click', openHistory);
    $('history-close').addEventListener('click', closeHistory);
    $('history-x').addEventListener('click', closeHistory);
    $('history-search').addEventListener('input', renderHistory);
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape') { closeHistory(); } });
    // Swipe the panel to the right to push it back out.
    var swipe = null;
    $('history').addEventListener('touchstart', function (e) { var t = e.changedTouches[0]; swipe = { x: t.clientX, y: t.clientY }; });
    $('history').addEventListener('touchend', function (e) {
      if (!swipe) { return; }
      var t = e.changedTouches[0];
      if (t.clientX - swipe.x > 70 && Math.abs(t.clientY - swipe.y) < 50) { closeHistory(); }
      swipe = null;
    });
    document.addEventListener('click', closeSaveMenu);
    // A file dropped outside the two areas must not make the web view navigate to it.
    document.addEventListener('dragover', function (e) { e.preventDefault(); });
    document.addEventListener('drop', function (e) { e.preventDefault(); });

    if (outlookMode) {
      $('subtitle').textContent = 'Understand the differences between attachments.';
      // Only a message being written has addFileAttachmentFromBase64Async; a message being read does not.
      composeMode = typeof Office.context.mailbox.item.addFileAttachmentFromBase64Async === 'function';
      loadAttachments();
      if (composeMode && Office.context.mailbox.item.addHandlerAsync && Office.EventType && Office.EventType.AttachmentsChanged) {
        Office.context.mailbox.item.addHandlerAsync(Office.EventType.AttachmentsChanged, function () { loadAttachments(); });
      }
      if (Office.context.mailbox.addHandlerAsync && Office.EventType && Office.EventType.ItemChanged) {
        Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItemChanged);
      }
    }
    render();
    checkConnection();
    loadRecent();
    loadPresets();
  }

  // office.js may be missing (offline, or opened in a normal browser).
  if (window.Office && typeof Office.onReady === 'function') {
    Office.onReady(function () { init(); });
    setTimeout(init, 3000);
  } else {
    init();
  }
})();
'@
$AddinManifestTemplate = @'
<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
  <Id>b7d2f4c1-6a3e-4c58-9d41-2f0e8a5c7b19</Id>
  <Version>__MANIFEST_VERSION__</Version>
  <ProviderName>Litera</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="__NAME__" />
  <Description DefaultValue="Compare documents with the Litera Platform Compare API through a local PowerShell server." />
  <IconUrl DefaultValue="__ORIGIN__/assets/icon-32.png" />
  <HighResolutionIconUrl DefaultValue="__ORIGIN__/assets/icon-80.png" />
  <SupportUrl DefaultValue="__ORIGIN__/" />
  
  <AppDomains>
    <AppDomain>__ORIGIN__</AppDomain>
    
  </AppDomains>

  <Hosts>
    <Host Name="Document" />
  </Hosts>

  <DefaultSettings>
    <SourceLocation DefaultValue="__ORIGIN__/taskpane.html" />
  </DefaultSettings>

  <Permissions>ReadWriteDocument</Permissions>
  
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="AddInGroup">
                <Label resid="CommandsGroup.Label" />
                <Icon>
                  <bt:Image size="16" resid="Icon.16x16" />
                  <bt:Image size="32" resid="Icon.32x32" />
                  <bt:Image size="80" resid="Icon.80x80" />
                </Icon>
                <Control xsi:type="Button" id="TaskpaneID">
                  <Label resid="TaskpaneButton.Label" />
                  <Supertip>
                    <Title resid="TaskpaneButton.Label" />
                    <Description resid="TaskpaneButton.Tooltip" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16" />
                    <bt:Image size="32" resid="Icon.32x32" />
                    <bt:Image size="80" resid="Icon.80x80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>TaskpaneID</TaskpaneId>
                    <SourceLocation resid="Taskpane.Url" />
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16x16" DefaultValue="__ORIGIN__/assets/icon-16.png"/>
        <bt:Image id="Icon.32x32" DefaultValue="__ORIGIN__/assets/icon-32.png"/>
        <bt:Image id="Icon.80x80" DefaultValue="__ORIGIN__/assets/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="GetStarted.LearnMoreUrl" DefaultValue="https://go.microsoft.com/fwlink/?LinkId=276812" />
        <bt:Url id="Taskpane.Url" DefaultValue="__ORIGIN__/taskpane.html?v=__VERSION__" />
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GetStarted.Title" DefaultValue="__NAME__ loaded" />
        <bt:String id="CommandsGroup.Label" DefaultValue="__NAME__" />
        <bt:String id="TaskpaneButton.Label" DefaultValue="__NAME__" />
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="GetStarted.Description" DefaultValue="Your document comparison tool has been loaded successfully." />
        <bt:String id="TaskpaneButton.Tooltip" DefaultValue="Click to open the Litera Cloud Compare API task pane." />
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
'@
$AddinOutlookManifestTemplate = @'
<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:mailappor="http://schemas.microsoft.com/office/mailappversionoverrides/1.0"
           xsi:type="MailApp">
  <Id>c3f6a9d2-4b71-4e8a-9a35-6d1f0b2e7c48</Id>
  <Version>__MANIFEST_VERSION__</Version>
  <ProviderName>Litera</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="__NAME__" />
  <Description DefaultValue="Compare two attachments of an email (Word, PDF, Excel, PowerPoint, text) with the Litera Platform Compare API through a local PowerShell server, and attach the redline to the message you are writing." />
  <IconUrl DefaultValue="__ORIGIN__/assets/icon-32.png" />
  <HighResolutionIconUrl DefaultValue="__ORIGIN__/assets/icon-80.png" />
  <SupportUrl DefaultValue="__ORIGIN__/" />
  <AppDomains>
    <AppDomain>__ORIGIN__</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Mailbox" />
  </Hosts>
  <Requirements>
    <Sets>
      <Set Name="Mailbox" MinVersion="1.8" />
    </Sets>
  </Requirements>
  <FormSettings>
    <Form xsi:type="ItemRead">
      <DesktopSettings>
        <SourceLocation DefaultValue="__ORIGIN__/taskpane.html?v=__VERSION__" />
        <RequestedHeight>250</RequestedHeight>
      </DesktopSettings>
    </Form>
    <Form xsi:type="ItemEdit">
      <DesktopSettings>
        <SourceLocation DefaultValue="__ORIGIN__/taskpane.html?v=__VERSION__" />
      </DesktopSettings>
    </Form>
  </FormSettings>
  <Permissions>ReadWriteItem</Permissions>
  <Rule xsi:type="RuleCollection" Mode="Or">
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Read" />
    <Rule xsi:type="ItemIs" ItemType="Message" FormType="Edit" />
  </Rule>
  <DisableEntityHighlighting>false</DisableEntityHighlighting>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/mailappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Requirements>
      <bt:Sets DefaultMinVersion="1.8">
        <bt:Set Name="Mailbox" />
      </bt:Sets>
    </Requirements>
    <Hosts>
      <Host xsi:type="MailHost">
        <DesktopFormFactor>
          <ExtensionPoint xsi:type="MessageReadCommandSurface">
            <OfficeTab id="TabDefault">
              <Group id="msgReadGroup">
                <Label resid="GroupLabel" />
                <Control xsi:type="Button" id="msgReadOpenPaneButton">
                  <Label resid="TaskpaneButton.Label" />
                  <Supertip>
                    <Title resid="TaskpaneButton.Label" />
                    <Description resid="TaskpaneButton.Tooltip" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16" />
                    <bt:Image size="32" resid="Icon.32x32" />
                    <bt:Image size="80" resid="Icon.80x80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <SourceLocation resid="Taskpane.Url" />
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
          <ExtensionPoint xsi:type="MessageComposeCommandSurface">
            <OfficeTab id="TabDefault">
              <Group id="msgComposeGroup">
                <Label resid="GroupLabel" />
                <Control xsi:type="Button" id="msgComposeOpenPaneButton">
                  <Label resid="TaskpaneButton.Label" />
                  <Supertip>
                    <Title resid="TaskpaneButton.Label" />
                    <Description resid="TaskpaneButton.Tooltip" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16" />
                    <bt:Image size="32" resid="Icon.32x32" />
                    <bt:Image size="80" resid="Icon.80x80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <SourceLocation resid="Taskpane.Url" />
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16x16" DefaultValue="__ORIGIN__/assets/icon-16.png" />
        <bt:Image id="Icon.32x32" DefaultValue="__ORIGIN__/assets/icon-32.png" />
        <bt:Image id="Icon.80x80" DefaultValue="__ORIGIN__/assets/icon-80.png" />
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Taskpane.Url" DefaultValue="__ORIGIN__/taskpane.html?v=__VERSION__" />
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GroupLabel" DefaultValue="__NAME__" />
        <bt:String id="TaskpaneButton.Label" DefaultValue="__NAME__" />
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="TaskpaneButton.Tooltip" DefaultValue="Choose two attachments and compare them. When you are writing a message, attach the redline to it." />
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
'@
$AddinIcons = @{ 16 = 'iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAQUlEQVR4nGM0izz5n4ECwESJ5kFuwPElpgwnl5kxCPCyDJALRg0gHuCPIwYGhp0zjeDso+c/MBR130KRZxzNCwwAiFoOFOnGwwIAAAAASUVORK5CYII='; 32 = 'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAaUlEQVR4nGM0izz5n2EAAdNAWj7qgFEHjDqAgYGBgYUUxceXmDIwMTHC+eEllxgePPtBkQMGPARGHTDqgFEHjDpg1AGjDiCpNkQHK3v0cMr1LHjIsHrXS4JmDHgIMI72C0YdMOqAEe8AAIl7EK9QQBCnAAAAAElFTkSuQmCC'; 80 = 'iVBORw0KGgoAAAANSUhEUgAAAFAAAABQCAYAAACOEfKtAAABEUlEQVR4nO3cIU5DQRRA0WlDUo+pYQ9133cVhH1UdBewClzXgC4SjUAh0Ti6ARIIp/mkyT16MjO5eXIyi+nu+DXyZ8v/vsClKyAqICogKiAqICogKiAqICogKiAqICogKiAqICogKiAqILqa87DD/WbcrFc/rnt6/hj7h9cZbuSaQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRAVEBUQFRANOsDy9/aTtfj+DidZa/b3ct4e/88y17faQJRAVEBUQFRAVEBUQHRor+zTBOICogKiAqICogKiAqICogKiAqICogKiAqICogKiAqICogKiAqITvl0Edo++4mLAAAAAElFTkSuQmCC' }

function Get-DefaultAddinSettings {
    return [ordered]@{
        Name = 'Litera Cloud Compare API'; OutlookName = ''; Port = 8443; ManifestFolder = ''
        TrustedCatalogEnabled = $false; TrustedCatalogId = ''; DeveloperSideloadEnabled = $false; Headless = $false
    }
}

function Get-LiteraAddinSettings {
    # Add-in settings from config.json merged over the defaults (the config may not exist yet).
    $addin = Get-DefaultAddinSettings
    $config = Get-AppConfig
    if ($config -and $config.Addin) {
        foreach ($property in $config.Addin.PSObject.Properties) {
            if ($addin.Contains($property.Name) -and $null -ne $property.Value) { $addin[$property.Name] = $property.Value }
        }
    }
    if ($addin.Name -ceq 'Litera Compare') { $addin.Name = 'Litera Cloud Compare API' }    # the old default name
    $addin.Port = [int]$addin.Port
    foreach ($flag in 'TrustedCatalogEnabled', 'DeveloperSideloadEnabled', 'Headless') { $addin[$flag] = [bool]$addin[$flag] }
    if (-not $addin.TrustedCatalogId) { $addin.TrustedCatalogId = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}' }
    return $addin
}

function Get-LiteraOutlookName {
    # The Outlook add-in's own name (ribbon group and add-in list); empty means "same as the Word add-in".
    param([System.Collections.IDictionary]$Addin)
    $outlookName = ([string]$Addin.OutlookName).Trim()
    if ($outlookName) { return $outlookName }
    return [string]$Addin.Name
}

function Get-LiteraManifestFolder {
    # IDictionary, not [hashtable]: the settings come back as an [ordered] dictionary, which a [hashtable] parameter rejects.
    param([System.Collections.IDictionary]$Addin)
    if ($Addin.ManifestFolder) { return [string]$Addin.ManifestFolder }
    return $AddinDefaultManifestFolder
}

function New-LiteraAddinManifestText {
    param([string]$Origin, [string]$Name)
    $safeName = [System.Security.SecurityElement]::Escape($Name)
    return $AddinManifestTemplate.Replace('__ORIGIN__', $Origin).Replace('__NAME__', $safeName).Replace('__MANIFEST_VERSION__', $AddinVersion).Replace('__VERSION__', [guid]::NewGuid().ToString('N').Substring(0, 8))
}

function Write-LiteraAddinManifest {
    # Writes the Word manifest into $Folder and returns its path.  With -OnlyIfExists an existing file is refreshed (new port or name) and nothing
    # is created when it is not there yet, so a manifest is only ever generated for an add-in you asked for.
    param([string]$Folder, [string]$Origin, [string]$Name, [switch]$OnlyIfExists)
    $path = Join-Path $Folder $AddinManifestFileName
    if ($OnlyIfExists -and -not (Test-Path -LiteralPath $path)) { return $null }
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    Remove-LiteraLegacyManifestFiles -Root ([System.IO.Path]::GetDirectoryName($Folder.TrimEnd('\')))
    [System.IO.File]::WriteAllText($path, (New-LiteraAddinManifestText -Origin $Origin -Name $Name), (New-Object System.Text.UTF8Encoding($true)))
    return $path
}

function Get-LiteraWordManifestFolder {
    # <manifest folder>\Word - the folder Word's trusted catalog points to.
    param([System.Collections.IDictionary]$Addin)
    return (Join-Path (Get-LiteraManifestFolder -Addin $Addin) 'Word')
}

function Get-LiteraOutlookManifestFolder {
    # <manifest folder>\Outlook - Outlook has no catalog; the file is added from here with "Add from file".
    param([System.Collections.IDictionary]$Addin)
    return (Join-Path (Get-LiteraManifestFolder -Addin $Addin) 'Outlook')
}

function Remove-LiteraLegacyManifestFiles {
    # Earlier versions wrote the manifests under other names / in other places.  Left behind inside the Word folder's
    # parent they are harmless, but a stale copy in a folder Word's catalog points to would appear as a second add-in,
    # so the old FILES are removed whenever the manifests are written.  Folders are never deleted: on Windows the old
    # "outlook" folder and the new "Outlook" folder are the same folder.
    param([string]$Root)
    if (-not $Root) { return }
    try {
        foreach ($legacy in @('LiteraCompare-addin.xml', 'Word add-in manifest.xml', 'Outlook add-in manifest.xml', 'outlook\LiteraCompare-outlook.xml')) {
            Remove-Item -LiteralPath (Join-Path $Root $legacy) -Force -ErrorAction SilentlyContinue
        }
    } catch { }
}

function New-LiteraOutlookManifestText {
    param([string]$Origin, [string]$Name)
    $safeName = [System.Security.SecurityElement]::Escape($Name)
    return $AddinOutlookManifestTemplate.Replace('__ORIGIN__', $Origin).Replace('__NAME__', $safeName).Replace('__MANIFEST_VERSION__', $AddinVersion).Replace('__VERSION__', [guid]::NewGuid().ToString('N').Substring(0, 8))
}

function Write-LiteraOutlookManifest {
    # Writes the Outlook manifest into $Folder and returns its path.  With -OnlyIfExists an existing file is refreshed (new port or name) and nothing
    # is created when it is not there yet, so a manifest is only ever generated for an add-in you asked for.
    param([string]$Folder, [string]$Origin, [string]$Name, [switch]$OnlyIfExists)
    $path = Join-Path $Folder $AddinOutlookManifestFileName
    if ($OnlyIfExists -and -not (Test-Path -LiteralPath $path)) { return $null }
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    Remove-LiteraLegacyManifestFiles -Root ([System.IO.Path]::GetDirectoryName($Folder.TrimEnd('\')))
    [System.IO.File]::WriteAllText($path, (New-LiteraOutlookManifestText -Origin $Origin -Name $Name), (New-Object System.Text.UTF8Encoding($true)))
    return $path
}

function Test-LiteraAdministrator {
    return ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Resolve-LiteraSharePath {
    # Word's trusted catalog needs a UNC path (\\computer\share[\sub\folder]).  Returns it, or $null when the folder is
    # neither on a UNC path nor inside a Windows share.
    param([string]$Folder)
    if ($Folder -match '^\\\\') { return $Folder.TrimEnd('\') }
    $full = [System.IO.Path]::GetFullPath($Folder).TrimEnd('\')
    try {
        $shares = @(Get-SmbShare -ErrorAction Stop | Where-Object { $_.Path -and -not $_.Special } | Sort-Object { $_.Path.Length } -Descending)
        foreach ($share in $shares) {
            $sharePath = $share.Path.TrimEnd('\')
            if ($full -ieq $sharePath) { return "\\$env:COMPUTERNAME\$($share.Name)" }
            if ($full.StartsWith($sharePath + '\', [System.StringComparison]::OrdinalIgnoreCase)) { return "\\$env:COMPUTERNAME\$($share.Name)\$($full.Substring($sharePath.Length + 1))" }
        }
    } catch { }
    return $null
}

function New-LiteraManifestShare {
    # Needs an elevated session; returns the UNC path or throws.
    param([string]$Folder)
    $full = [System.IO.Path]::GetFullPath($Folder).TrimEnd('\')
    $shareName = 'LiteraAddin'
    $user = "$env:USERDOMAIN\$env:USERNAME"
    New-SmbShare -Name $shareName -Path $full -ReadAccess $user -ErrorAction Stop | Out-Null
    return "\\$env:COMPUTERNAME\$shareName"
}

function Register-LiteraTrustedCatalog {
    param([string]$ShareUrl, [string]$CatalogId)
    $key = Join-Path $AddinCatalogRoot $CatalogId
    if (-not (Test-Path -LiteralPath $key)) { New-Item -Path $key -Force | Out-Null }
    New-ItemProperty -LiteralPath $key -Name 'Id' -Value $CatalogId -PropertyType String -Force | Out-Null
    New-ItemProperty -LiteralPath $key -Name 'Url' -Value $ShareUrl -PropertyType String -Force | Out-Null
    New-ItemProperty -LiteralPath $key -Name 'Flags' -Value 1 -PropertyType DWord -Force | Out-Null
}

function Unregister-LiteraTrustedCatalog {
    param([string]$CatalogId)
    if ($CatalogId) { Remove-Item -LiteralPath (Join-Path $AddinCatalogRoot $CatalogId) -Recurse -Force -ErrorAction SilentlyContinue }
}

function Register-LiteraDeveloperManifest {
    # Developer sideloading for Office on Windows: a registry value (name = add-in id, data = manifest path).
    param([string]$ManifestPath)
    if (-not (Test-Path -LiteralPath $AddinSideloadKey)) { New-Item -Path $AddinSideloadKey -Force | Out-Null }
    New-ItemProperty -LiteralPath $AddinSideloadKey -Name $AddinId -Value $ManifestPath -PropertyType String -Force | Out-Null
}

function Unregister-LiteraDeveloperManifest {
    Remove-ItemProperty -LiteralPath $AddinSideloadKey -Name $AddinId -ErrorAction SilentlyContinue
}

# --- start with Windows: the HKCU Run key starts this script with -Headless when the user signs in (no admin rights needed) ---
$AddinStartupKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$AddinStartupValue = 'LiteraCompareServer'

function Test-LiteraStartup {
    return [bool](Get-ItemProperty -LiteralPath $AddinStartupKey -Name $AddinStartupValue -ErrorAction SilentlyContinue)
}

function Register-LiteraStartup {
    # -Headless starts the hidden server (tray icon) and ends, so nothing stays on screen at sign-in.
    if (-not $ScriptPath) { throw 'Start with Windows needs the tool to run from a script file.' }
    $hostPath = (Get-Process -Id $PID).Path
    $command = '"{0}" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{1}" -Headless' -f $hostPath, $ScriptPath
    if (-not (Test-Path -LiteralPath $AddinStartupKey)) { New-Item -Path $AddinStartupKey -Force | Out-Null }
    New-ItemProperty -LiteralPath $AddinStartupKey -Name $AddinStartupValue -Value $command -PropertyType String -Force | Out-Null
}

function Unregister-LiteraStartup {
    Remove-ItemProperty -LiteralPath $AddinStartupKey -Name $AddinStartupValue -ErrorAction SilentlyContinue
}

# --- background server process (the -Serve instance of this script, with its own tray icon) ---

function Get-LiteraServerProcess {
    if (-not (Test-Path -LiteralPath $ServerPidPath)) { return $null }
    try {
        $serverProcessId = [int](Get-Content -LiteralPath $ServerPidPath -Raw).Trim()
        $process = Get-Process -Id $serverProcessId -ErrorAction Stop
        if ($process.ProcessName -match '^(powershell|pwsh)') { return $process }
    } catch { }
    return $null
}

function Start-LiteraServerProcess {
    # Starts the hidden -Serve instance and returns its process (or $null when one is already running), so the caller can tell
    # "still starting" from "exited": launching PowerShell, parsing this script and compiling the listener takes several seconds.
    if (Get-LiteraServerProcess) { return $null }
    if (-not $ScriptPath) { throw 'The server can only be started when this tool runs from a script file.' }
    Remove-Item -LiteralPath $ServerStopPath -Force -ErrorAction SilentlyContinue
    $hostPath = (Get-Process -Id $PID).Path
    $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"{0}"' -f $ScriptPath), '-Serve')
    return (Start-Process -FilePath $hostPath -ArgumentList $arguments -WindowStyle Hidden -PassThru)
}

function Test-LiteraPortOpen {
    # True when something accepts connections on 127.0.0.1:<port> - the server's listener is up.
    param([int]$Port, [int]$TimeoutMs = 300)
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $attempt = $client.BeginConnect('127.0.0.1', $Port, $null, $null)
        return ($attempt.AsyncWaitHandle.WaitOne($TimeoutMs) -and $client.Connected)
    } catch { return $false } finally { $client.Close() }
}

function Stop-LiteraServerProcess {
    # Asks the server to stop through a flag file (so it removes its tray icon), then forces it after 6 seconds.
    $process = Get-LiteraServerProcess
    if (-not $process) { return }
    Set-Content -LiteralPath $ServerStopPath -Value 'stop' -Encoding ASCII
    $deadline = (Get-Date).AddSeconds(6)
    while ((Get-Date) -lt $deadline -and -not $process.HasExited) { Update-UiNow; Start-Sleep -Milliseconds 200 }
    if (-not $process.HasExited) { Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $ServerStopPath, $ServerPidPath -Force -ErrorAction SilentlyContinue
}


function Test-LiteraAddinSetup {
    # Walks the whole chain Word depends on and returns one line per check, so "the add-in does not appear" can be traced
    # to a specific link: manifest file -> shared folder -> trusted-catalog registry entry -> HTTPS server -> certificate.
    param([System.Collections.IDictionary]$Addin)
    $lines = New-Object System.Collections.Generic.List[string]
    $add = { param($state, $text) $lines.Add(('[{0}] {1}' -f $state, $text)) }
    $folder = Get-LiteraWordManifestFolder -Addin $Addin
    $manifestPath = Join-Path $folder $AddinManifestFileName

    if (Test-Path -LiteralPath $manifestPath) {
        try {
            $manifest = [xml](Get-Content -LiteralPath $manifestPath -Raw)
            if ($manifest.OfficeApp.Id -eq $AddinId) { & $add 'OK' "Manifest found and well-formed: $manifestPath" } else { & $add 'FAIL' "Manifest has a different add-in id ($($manifest.OfficeApp.Id)) - click Generate Word manifest." }
            $source = [string]$manifest.OfficeApp.DefaultSettings.SourceLocation.DefaultValue
            if ($source -like "https://localhost:$($Addin.Port)/*") { & $add 'OK' "Manifest points to $source" } else { & $add 'FAIL' "Manifest points to '$source' but the server port is $($Addin.Port) - click Generate Word manifest again." }
        } catch { & $add 'FAIL' "Manifest cannot be read as XML ($($_.Exception.Message)) - click Generate Word manifest." }
    } else {
        & $add 'FAIL' "No manifest at $manifestPath - click Generate Word manifest."
    }

    $outlookManifestPath = Join-Path (Get-LiteraOutlookManifestFolder -Addin $Addin) $AddinOutlookManifestFileName
    if (Test-Path -LiteralPath $outlookManifestPath) {
        try {
            $outlookManifest = [xml](Get-Content -LiteralPath $outlookManifestPath -Raw)
            $outlookSource = [string]$outlookManifest.OfficeApp.FormSettings.Form.DesktopSettings.SourceLocation.DefaultValue
            $outlookLabel = [regex]::Match((Get-Content -LiteralPath $outlookManifestPath -Raw), 'id="TaskpaneButton.Label" DefaultValue="([^"]*)"').Groups[1].Value
            if ($outlookSource -like "https://localhost:$($Addin.Port)/*") { & $add 'OK' "Outlook manifest found: $outlookManifestPath - ribbon button label '$outlookLabel'. Outlook shows the label of the copy it was given: remove and re-add the add-in after a change." } else { & $add 'FAIL' "The Outlook manifest points to '$outlookSource' but the server port is $($Addin.Port) - click Generate Outlook manifest again." }
        } catch { & $add 'FAIL' "The Outlook manifest cannot be read as XML ($($_.Exception.Message)) - click Generate Outlook manifest." }
    } else {
        & $add 'INFO' "No Outlook manifest yet ($outlookManifestPath) - click Generate Outlook manifest."
    }

    $share = Resolve-LiteraSharePath -Folder $folder
    if ($share) {
        & $add 'OK' "Folder is reachable as the share $share"
        if (Test-Path -LiteralPath (Join-Path $share $AddinManifestFileName)) { & $add 'OK' 'The manifest is visible through the share (what Word will read).' }
        else { & $add 'FAIL' "The manifest is not visible at $share - check share permissions (read access for your user)." }
    } else {
        & $add 'FAIL' "$folder is not shared. Word's trusted catalog needs a UNC path such as \\$env:COMPUTERNAME\LiteraAddin."
    }

    $catalogKey = Join-Path $AddinCatalogRoot ([string]$Addin.TrustedCatalogId)
    if (Test-Path -LiteralPath $catalogKey) {
        $entry = Get-ItemProperty -LiteralPath $catalogKey
        if ($share -and ([string]$entry.Url).TrimEnd('\') -ieq $share.TrimEnd('\')) { & $add 'OK' "Trusted catalog registered for $($entry.Url)" }
        else { & $add 'FAIL' "Trusted catalog Url is '$($entry.Url)' but the manifest folder is '$share' - click Apply to Word." }
        if ([int]$entry.Flags -band 1) { & $add 'OK' 'Catalog is set to "Show in Menu" (Flags=1).' } else { & $add 'FAIL' 'Catalog is not set to "Show in Menu" - click Apply to Word.' }
    } else {
        & $add 'FAIL' 'No trusted-catalog registry entry - tick "Add the manifest folder to Word''s trusted add-in catalog" and click Apply to Word.'
    }

    if (Test-Path -LiteralPath $AddinSideloadKey) {
        if (Get-ItemProperty -LiteralPath $AddinSideloadKey -Name $AddinId -ErrorAction SilentlyContinue) { & $add 'INFO' 'A developer-sideload entry exists; recent Office builds often ignore it, so rely on the trusted catalog.' }
    }

    $serverProcess = Get-LiteraServerProcess
    if ($serverProcess) {
        & $add 'OK' "Server process is running (PID $($serverProcess.Id))."
        $probe = New-Object System.Net.Http.HttpClient
        try {
            $probe.Timeout = [TimeSpan]::FromSeconds(5)
            $response = $probe.GetAsync("https://localhost:$($Addin.Port)/manifest.xml").GetAwaiter().GetResult()
            if ($response.IsSuccessStatusCode) { & $add 'OK' "https://localhost:$($Addin.Port)/ answers over HTTPS with a trusted certificate." }
            else { & $add 'FAIL' "https://localhost:$($Addin.Port)/manifest.xml answered HTTP $([int]$response.StatusCode)." }
            $response.Dispose()
        } catch { & $add 'FAIL' "https://localhost:$($Addin.Port)/ is not reachable: $($_.Exception.GetBaseException().Message)" }
        finally { $probe.Dispose() }
    } else {
        & $add 'FAIL' 'The server is not running - click "Start server" in Settings. (Word lists the add-in without it, but the task pane stays blank.)'
    }

    $trustedCertificate = Get-ChildItem -Path Cert:\CurrentUser\Root -ErrorAction SilentlyContinue | Where-Object { $_.Subject -eq 'CN=Litera Compare Add-in (localhost)' } | Select-Object -First 1
    if ($trustedCertificate) { & $add 'OK' 'The localhost certificate is trusted for your user.' } else { & $add 'WARN' 'The localhost certificate is not trusted yet - it is created and trusted the first time the server starts.' }
    $serverCertificate = Get-ChildItem -Path Cert:\CurrentUser\My -ErrorAction SilentlyContinue | Where-Object { $_.Subject -eq 'CN=Litera Compare Add-in (localhost)' } | Sort-Object NotAfter -Descending | Select-Object -First 1
    if ($serverCertificate) {
        $daysLeft = [int][Math]::Floor(($serverCertificate.NotAfter - (Get-Date)).TotalDays)
        $validUntil = $serverCertificate.NotAfter.ToString('yyyy-MM-dd')
        if ($daysLeft -lt 0) { & $add 'FAIL' "The localhost certificate expired on $validUntil. Restart the server: it creates and trusts a new one." }
        elseif ($daysLeft -le 30) { & $add 'WARN' "The localhost certificate expires in $daysLeft day(s) ($validUntil). Restart the server before then: it renews the certificate automatically." }
        else { & $add 'OK' "The localhost certificate is valid until $validUntil ($daysLeft days)." }
    }

    if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) { & $add 'WARN' 'Word is running. Close every Word window and start it again - Word reads trusted catalogs only at start-up.' }
    & $add 'INFO' $(if (Test-LiteraStartup) { 'The server starts automatically when you sign in to Windows.' } else { 'The server does not start with Windows (tick "Start the server when I sign in to Windows" in Settings to change that).' })
    & $add 'INFO' 'In Word: Home > Add-ins > Advanced... > SHARED FOLDER > select the add-in > Add. It does not appear on the ribbon until you have added it once.'
    & $add 'INFO' 'In Outlook (no shared-folder catalog exists): Get Add-ins > My add-ins > Custom add-ins > Add a custom add-in > Add from file, and choose the Outlook manifest above.'
    return @($lines)
}

# ----------------------------------------------------------------------------
# Compare presets: named sets of comparison settings (the "settingsOverride" object of the API), saved in Data\presets.json.
#   - Each preset belongs to one comparison type (Documents, Presentations - Inline, ...), because the settings differ per type.
#   - A preset is sent only when it is selected.  The DEFAULT preset of a comparison type (at most one per type) is always sent.
#     Layers, later wins:  default preset  ->  selected preset  ->  the manual "Settings JSON" box.
#   - The settings that can be edited (names, kinds, descriptions, allowed values) come from the SettingsOverride schemas of the
#     OpenAPI file (Litera_Public_API_openapi.yaml), embedded below as JSON.
# ----------------------------------------------------------------------------
$PresetsPath = Join-Path $ConfigDir 'presets.json'

$LiteraSettingsSchemaJson = @'
{"Documents (Word)":[{"n":"comparison_InsertionsShow","d":"Show insertions in redline.","t":"boolean"},{"n":"textInsertionFont_Color","d":"Foreground text color for inserted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textInsertionFont_BgColor","d":"Background text color for inserted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textInsertionFont_Prefix","d":"Text prefix for inserted text. The maximum length is 255 characters.","t":"string"},{"n":"textInsertionFont_Suffix","d":"Text suffix for inserted text. The maximum length is 255 characters.","t":"string"},{"n":"textInsertionFont_Bold","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Italic","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textInsertionFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"comparison_DeletionsShow","d":"Show deletions in redline.","t":"boolean"},{"n":"comparison_ReplaceDeletions","d":"Replace deleted text with single character.","t":"boolean"},{"n":"comparison_ReplaceDeletionsChar","d":"Replace deleted text with single character with value.","t":"string","m":1},{"n":"textDeletionFont_Color","d":"Foreground text color for deleted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textDeletionFont_BgColor","d":"Background text color for deleted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textDeletionFont_Prefix","d":"Text prefix for deleted text. The maximum length is 255 characters.","t":"string"},{"n":"textDeletionFont_Suffix","d":"Text suffix for deleted text. The maximum length is 255 characters.","t":"string"},{"n":"textDeletionFont_Bold","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Italic","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textDeletionFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"comparison_Moves","d":"Show tables and text moves.","t":"boolean"},{"n":"comparison_MinMoveLength","d":"The minimum amount of meaningful words in move. The value must be in the range of 2-10.","t":"integer"},{"n":"textMoveToFont_Color","d":"Foreground text color for moved text to. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textMoveToFont_BgColor","d":"Background text color for moved text to. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textMoveToFont_Prefix","d":"Text prefix for moved text to. The maximum length is 255 characters.","t":"string"},{"n":"textMoveToFont_Suffix","d":"Text suffix for moved text to. The maximum length is 255 characters.","t":"string"},{"n":"textMoveToFont_Bold","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Italic","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textMoveToFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textMoveFromFont_Color","d":"Foreground text color for moved text from. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textMoveFromFont_BgColor","d":"Background text color for moved text from. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textMoveFromFont_Prefix","d":"Text prefix for moved text from. The maximum length is 255 characters.","t":"string"},{"n":"textMoveFromFont_Suffix","d":"Text suffix for moved text from. The maximum length is 255 characters.","t":"string"},{"n":"textMoveFromFont_Bold","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Italic","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textMoveFromFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"comparison_CharLevel","d":"Character level mode.","t":"enum","e":["false","true","onWordsOnly"],"b":true},{"n":"comparison_CharLevelAdvanced","d":"Enhanced character level comparison mode.","t":"boolean"},{"n":"comparison_Images","d":"Images comparison options.","t":"enum","e":["true","false","remove","insertsDeletes"],"b":true},{"n":"comparison_IgnoreCase","d":"Ignore text case differences.","t":"boolean"},{"n":"comparison_QuotationMarks","d":"Show quotation marks changes.","t":"boolean"},{"n":"comparison_SpaceChanges","d":"Show space changes.","t":"boolean"},{"n":"comparison_Tabs","d":"Show tabs changes.","t":"boolean"},{"n":"comparison_Headers","d":"Compare document headers.","t":"boolean"},{"n":"comparison_Footers","d":"Compare document footers.","t":"boolean"},{"n":"comparison_Tables","d":"Compare tables.","t":"boolean"},{"n":"comparison_Frames","d":"Compare document frames, shapes and text boxes.","t":"boolean"},{"n":"comparison_PlainText","d":"Plain text comparison mode.","t":"boolean"},{"n":"comparison_IgnoreNoteNumberChanges","d":"Ignore footnote/endnote numbering changes.","t":"boolean"},{"n":"formatting_FontTypefaceCompare","d":"Font name item formatting comparison enabled.","t":"boolean"},{"n":"formatting_FontTypefaceColor","d":"Font name text foreground color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontTypefaceBgColor","d":"Font name text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontSizeCompare","d":"Font size item formatting comparison enabled.","t":"boolean"},{"n":"formatting_FontSizeColor","d":"Font size text foreground color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontSizeBgColor","d":"Font size text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontStyleCompare","d":"Font style item formatting comparison enabled.","t":"boolean"},{"n":"formatting_FontStyleColor","d":"Font style text foreground color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontStyleBgColor","d":"Font style text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontColorCompare","d":"Font color item formatting comparison enabled.","t":"boolean"},{"n":"formatting_FontColorColor","d":"Font color text foreground color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_FontColorBgColor","d":"Font color text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_AlignmentCompare","d":"Alignment item formatting comparison enabled.","t":"boolean"},{"n":"formatting_AlignmentColor","d":"Alignment text foreground color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_AlignmentBgColor","d":"Alignment text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_SpacingCompare","d":"Line spacing item formatting comparison enabled.","t":"boolean"},{"n":"formatting_SpacingColor","d":"Line spacing text foreground color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_SpacingBgColor","d":"Line spacing text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"formatting_TableCellCompare","d":"Table cell attributes items formatting comparison enabled.","t":"boolean"},{"n":"formatting_TableCellBgColor","d":"Table cell attributes text background color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"tables_IntelligentComparison","d":"Intelligent table comparison algorithm.","t":"boolean"},{"n":"tables_AutoExpandTable","d":"Auto-expand row height.","t":"boolean"},{"n":"tables_InsertedColor","d":"Inserted table, row and cell color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"tables_DeletedColor","d":"Deleted table, row and cell color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"tables_MergedCellColor","d":"Merged cell color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"tables_SplitCellColor","d":"Split cell color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"tables_MoveFromColor","d":"Moved from cell color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"tables_MoveToColor","d":"Moved to cell color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"fields_ConvertToTextAll","d":"Convert all unknown fields to text before the comparison.","t":"boolean"},{"n":"fields_ConvertTocToText","d":"Convert TOC to text before comparison.","t":"boolean"},{"n":"fields_ConvertNumberingToText","d":"Bullets and numbering are converted to text.","t":"boolean"},{"n":"fields_ConvertToText","d":"Convert the fields to text.","t":"array","e":["formText","if","formDropDown","numPages","date","printDate","listNum","autoNumLgl","TC","hyperlink","XE","pageRef","sectionPages","ref","editTime","createDate","time","noteRef","autoNum","addressBlock","author","mergeField","docProperty","saveDate"]},{"n":"comments_CompareComments","d":"Compare comments.","t":"boolean"},{"n":"changeNum_ShowChangeNumeration","d":"Enable show change numbers.","t":"boolean"},{"n":"changeNum_ChangeNumOnBefore","d":"Show change numbers before change.","t":"boolean"},{"n":"changeNum_ChangeNumOnAfter","d":"Show change numbers after change.","t":"boolean"},{"n":"changeNum_ChangeNumApplyStyleColor","d":"Color for the change numbers.","t":"enum","e":["styleColor","customColor"],"b":false},{"n":"changeNum_ChangeNumStyleColor","d":"Apply to change numbers custom color. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"redline_SummaryShow","d":"Show change summary report.","t":"boolean"},{"n":"redline_DetailedShow","d":"Show detailed change report.","t":"boolean"},{"n":"redline_CountNumOfChangeWords","d":"Include numbers of changed words in detailed report.","t":"boolean"},{"n":"redline_SummaryShowAuthors","d":"Show document authors in report.","t":"boolean"},{"n":"redline_SummaryRedPages","d":"For changed pages only redlines: summary report.","t":"boolean"},{"n":"redline_DetailedRedPages","d":"For changed pages only redlines: detailed report.","t":"boolean"},{"n":"redline_RedPagesWithHeader","d":"For changed pages only redlines: include changes to first page headers/footers.","t":"boolean"},{"n":"redline_ReportsLocation","d":"Summary report location.","t":"enum","e":["firstPage","lastPage"],"b":false},{"n":"redline_TrackChangesAuthorOptions","d":"Author for tracked changes redlines.","t":"enum","e":["modifiedDocumentAuthor","originalDocumentAuthor","customAuthor","modifiedLastAuthor","originalLastAuthor"],"b":false},{"n":"redline_TrackChangesAuthorName","d":"Author name for tracked changes redlines. The maximum length is 255 characters.","t":"string"},{"n":"redline_ChangeBar","d":"Show vertical change line.","t":"enum","e":["false","true","onForAdd","onForDelete"],"b":true},{"n":"redline_ChangeBarPosition","d":"Change bar position.","t":"enum","e":["left","right"],"b":false},{"n":"headerFooter_AddHeaderFooterInfo","d":"Add header/footer with information about the redline.","t":"boolean"},{"n":"headerFooter_HeaderPrefixOptions","d":"Header options.","t":"array","e":["docName","comparisonDate","comparisonTime","pageNumber","includeInReport","eachPage"]},{"n":"headerFooter_HeaderPrefix","d":"Header prefix. The maximum length is 255 characters.","t":"string"},{"n":"headerFooter_FooterPrefixOptions","d":"Footer options.","t":"array","e":["docName","comparisonDate","comparisonTime","pageNumber","includeInReport","eachPage"]},{"n":"headerFooter_FooterPrefix","d":"Footer prefix. The maximum length is 255 characters.","t":"string"},{"n":"pdf_OcrMode","d":"Ocr mode settings.","t":"enum","e":["auto","alwaysNormal","alwaysOnlyText","alwaysFullPage","never"],"b":false},{"n":"pdf_CnvEngine","d":"Cnv engine settings.","t":"enum","e":["auto","omnipage","pdfNet"],"b":false},{"n":"pdf_ConvertWordToPdfFirst","d":"Convert document to PDF before comparison.","t":"boolean"}],"Presentations - Inline":[{"n":"comparison_InsertionsShow","d":"Show insertions in redline.","t":"boolean"},{"n":"textInsertionFont_Color","d":"Foreground text color for inserted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textInsertionFont_NumberColor","d":"Number text color for inserted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textInsertionFont_Prefix","d":"Text prefix for inserted text. The maximum length is 255 characters.","t":"string"},{"n":"textInsertionFont_Suffix","d":"Text suffix for inserted text. The maximum length is 255 characters.","t":"string"},{"n":"textInsertionFont_Bold","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Italic","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textInsertionFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"comparison_DeletionsShow","d":"Show deletions in redline.","t":"boolean"},{"n":"textDeletionFont_Color","d":"Foreground text color for deleted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textDeletionFont_NumberColor","d":"Number text color for deleted text. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textDeletionFont_Prefix","d":"Text prefix for deleted text. The maximum length is 255 characters.","t":"string"},{"n":"textDeletionFont_Suffix","d":"Text suffix for deleted text. The maximum length is 255 characters.","t":"string"},{"n":"textDeletionFont_Bold","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Italic","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textDeletionFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"comparison_Moves","d":"Show tables and text moves.","t":"boolean"},{"n":"comparison_MinMoveLength","d":"The minimum amount of meaningful words in move. The value must be in the range of 2-10.","t":"integer"},{"n":"textMoveToFont_Color","d":"Foreground text color for moved text to. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textMoveToFont_Prefix","d":"Text prefix for moved text to. The maximum length is 255 characters.","t":"string"},{"n":"textMoveToFont_Suffix","d":"Text suffix for moved text to. The maximum length is 255 characters.","t":"string"},{"n":"textMoveToFont_Bold","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Italic","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textMoveToFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textMoveFromFont_Color","d":"Foreground text color for moved text from. Supports \"#RRGGBB\" and \"auto\" formats.","t":"string"},{"n":"textMoveFromFont_Prefix","d":"Text prefix for moved text from. The maximum length is 255 characters.","t":"string"},{"n":"textMoveFromFont_Suffix","d":"Text suffix for moved text from. The maximum length is 255 characters.","t":"string"},{"n":"textMoveFromFont_Bold","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Italic","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Underline","d":"Underline font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"textMoveFromFont_Strikethrough","d":"Strike out font style.","t":"enum","e":["none","single","double"],"b":false},{"n":"comparison_CharLevel","d":"Character level mode.","t":"enum","e":["false","true","onWordsOnly"],"b":true},{"n":"comparison_CharLevelAdvanced","d":"Enhanced character level comparison mode.","t":"boolean"},{"n":"comparison_Images","d":"Images comparison options.","t":"enum","e":["true","false","remove","insertsDeletes"],"b":true},{"n":"comparison_IgnoreCase","d":"Ignore text case differences.","t":"boolean"},{"n":"comparison_QuotationMarks","d":"Show quotation marks changes.","t":"boolean"},{"n":"comparison_Tabs","d":"Show tabs changes.","t":"boolean"},{"n":"comparison_Tables","d":"Compare tables.","t":"boolean"},{"n":"comparison_Frames","d":"Compare document frames, shapes and text boxes.","t":"boolean"},{"n":"comparison_SpeakerNotes","d":"Compare speaker notes.","t":"boolean"},{"n":"fields_ConvertNumberingToText","d":"Bullets and numbering are converted to text.","t":"boolean"},{"n":"tables_InsertedColor","d":"Inserted table, row and cell color.","t":"string"},{"n":"tables_DeletedColor","d":"Deleted table, row and cell color.","t":"string"},{"n":"redline_SummaryShow","d":"Show change summary report.","t":"boolean"},{"n":"redline_ReportsLocation","d":"Summary report location.","t":"enum","e":["firstPage","lastPage"],"b":false},{"n":"comments_CompareComments","d":"Compare comments.","t":"boolean"}],"Presentations - Side by Side":[{"n":"comparison_SpeakerNotes","d":"Detect changes to speaker notes.","t":"boolean"},{"n":"comparison_ImagesContent","d":"Detect changes to images content.","t":"boolean"},{"n":"comparison_OleObjectContent","d":"Detect changes to embedded object content.","t":"boolean"},{"n":"comparison_ItemLocationAndSize","d":"Detect changes to item location and size.","t":"boolean"},{"n":"comparison_TextFormatting","d":"Detect changes to text formatting.","t":"boolean"},{"n":"comparison_TextBoxFormatting","d":"Detect changes to text box formatting.","t":"boolean"},{"n":"comparison_SlideBackground","d":"Detect changes to slide background.","t":"boolean"},{"n":"comparison_HyperLinkTarget","d":"Detect changes to hyperlink targets.","t":"boolean"},{"n":"comparison_AutoShapeStyle","d":"Detect changes to auto shape styles.","t":"boolean"},{"n":"comparison_MovedText","d":"Detect moved text.","t":"boolean"},{"n":"comparison_MovedSlides","d":"Detect moved slides.","t":"boolean"},{"n":"comparison_ParagraphBreaks","d":"Detect changes to paragraph breaks.","t":"boolean"},{"n":"comparison_SlideSimilarityThreshold","d":"Slide similarity threshold. Minimum=0, Maximum=100, Step=1%.","t":"integer"},{"n":"comparison_TextBoxSimilarityThreshold","d":"Text box similarity threshold. Minimum=0, Maximum=100, Step=1%.","t":"integer"},{"n":"comparison_TableSimilarityThreshold","d":"Table similarity threshold. Minimum=0, Maximum=100, Step=1%.","t":"integer"},{"n":"comparison_MinMoveLength","d":"Minimum length for moved text. Minimum=0, Maximum=100, Step=1 character.","t":"integer"},{"n":"comparison_SizeOrPositionChangesThreshold","d":"Threshold for detecting changes in size or position. Minimum=0, Maximum=200, Step=1 (0.01 inches).","t":"integer"},{"n":"comparison_MinRatioOfUnchangedTextToSurroundingChanges","d":"Minimum ratio of unchanged text to surrounding changes. Minimum=0, Maximum=400, Step=1%.","t":"integer"},{"n":"textInsertionFont_Color","d":"Foreground text color for inserted text.","t":"string"},{"n":"textInsertionFont_Bold","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Italic","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Underline","d":"The text font style for inserted text.","t":"boolean"},{"n":"textInsertionFont_Strikethrough","d":"The text font style for inserted text.","t":"boolean"},{"n":"textDeletionFont_Color","d":"Foreground text color for deleted text.","t":"string"},{"n":"textDeletionFont_Bold","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Italic","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Underline","d":"The text font style for deleted text.","t":"boolean"},{"n":"textDeletionFont_Strikethrough","d":"The text font style for deleted text.","t":"boolean"},{"n":"textMoveFromFont_Color","d":"Foreground text color for moved text from.","t":"string"},{"n":"textMoveFromFont_Bold","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Italic","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Underline","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveFromFont_Strikethrough","d":"The text font style for moved text from.","t":"boolean"},{"n":"textMoveToFont_Color","d":"Foreground text color for moved text to.","t":"string"},{"n":"textMoveToFont_Bold","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Italic","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Underline","d":"The text font style for moved text to.","t":"boolean"},{"n":"textMoveToFont_Strikethrough","d":"The text font style for moved text to.","t":"boolean"},{"n":"textChangedFont_Color","d":"Color for highlighting changed properties or displaying font changes.","t":"string"}],"Spreadsheets (Excel)":[{"n":"comparison_IncludeFontFormat","d":"Includes font formatting changes in the cell. This setting doesn't include conditional formatting.","t":"boolean"},{"n":"comparison_IncludeNumberFormat","d":"Includes number formatting changes in the cell. This setting includes conditional formatting.","t":"boolean"},{"n":"comparison_IncludeCellFormat","d":"Includes formatting changes in the cell: alignment, colors and checks merge area differences.","t":"boolean"},{"n":"comparison_IncludeMergeChanges","d":"Includes detection changes in merging.","t":"boolean"},{"n":"comparison_IncludeFormulas","d":"Includes changes in formulas, including indirect changes.","t":"boolean"},{"n":"comparison_IncludeOverlaidObjects","d":"Includes changes for shapes, charts etc.","t":"boolean"},{"n":"comparison_IncludeValues","d":"Includes changes in cell value.","t":"boolean"},{"n":"formatting_DirectBgColor","d":"Cell background color for direct changes in Redline.","t":"string"},{"n":"formatting_DirectBorderColor","d":"Cell border color for direct changes in Redline.","t":"string"},{"n":"formatting_IndirectBgColor","d":"Cell background color for indirect changes in Redline.","t":"string"},{"n":"formatting_IndirectBorderColor","d":"Cell border color for indirect changes in Redline.","t":"string"},{"n":"formatting_LinkTextColor","d":"Link color in Change Report sheet in Redline.","t":"string"},{"n":"cellInsertion_BgColor","d":"Background color for inserted cells.","t":"string"},{"n":"cellInsertion_TextColor","d":"Color for inserted text in cells or charts/shapes.","t":"string"},{"n":"cellInsertion_BorderColor","d":"Border color for inserted cells.","t":"string"},{"n":"cellInsertionFont_Italic","d":"The font style for inserted text in cells or charts/shapes.","t":"boolean"},{"n":"cellInsertionFont_Bold","d":"The font style for inserted text in cells or charts/shapes.","t":"boolean"},{"n":"cellInsertionFont_Decoration","d":"Specifies the type of content decoration to be applied.","t":"enum","e":["none","underline","strikethrough"],"b":false},{"n":"cellDeletion_BgColor","d":"Background color for deleted cells.","t":"string"},{"n":"cellDeletion_TextColor","d":"Color for deleted text in cells or charts/shapes.","t":"string"},{"n":"cellDeletion_BorderColor","d":"Border color for deleted cells.","t":"string"},{"n":"cellDeletionFont_Italic","d":"The font style for deleted text in cells or charts/shapes.","t":"boolean"},{"n":"cellDeletionFont_Bold","d":"The font style for deleted text in cells or charts/shapes.","t":"boolean"},{"n":"cellDeletionFont_Decoration","d":"Specifies the type of content decoration to be applied.","t":"enum","e":["none","underline","strikethrough"],"b":false}]}
'@

function Get-LiteraSettingsSchema {
    # One entry per overridable setting: n = name, t = boolean | string | integer | enum | array, d = description,
    # e = allowed values (enum / array items), b = the enum also accepts true / false, m = maximum length.
    param([string]$TypeKey)
    if (-not $global:LiteraSettingsSchemaCache) { $global:LiteraSettingsSchemaCache = $LiteraSettingsSchemaJson | ConvertFrom-Json }
    $entry = $global:LiteraSettingsSchemaCache.PSObject.Properties | Where-Object { $_.Name -eq $TypeKey } | Select-Object -First 1
    if ($entry) { return @($entry.Value) }
    return @()
}

function ConvertTo-LiteraSettingsMap {
    # JSON text, a PSCustomObject or a dictionary -> an ordered dictionary of setting name -> value.
    param($Value)
    $map = [ordered]@{}
    if ($null -eq $Value) { return $map }
    if ($Value -is [string]) {
        if (-not $Value.Trim()) { return $map }
        $Value = $Value | ConvertFrom-Json
    }
    if ($Value -is [System.Collections.IDictionary]) {
        foreach ($key in $Value.Keys) { $map[[string]$key] = $Value[$key] }
    } elseif ($Value -is [System.Management.Automation.PSCustomObject]) {
        foreach ($property in $Value.PSObject.Properties) { $map[$property.Name] = $property.Value }
    } else {
        throw 'The settings must be a JSON object, for example {"comparison_InsertionsShow": true}.'
    }
    return $map
}

function Merge-LiteraSettings {
    # Overlay wins.  Names compare case-insensitively (the OpenAPI file spells them camelCase, the guide PascalCase), so a
    # setting never appears twice in the request.
    param($Base, $Overlay)
    $result = [ordered]@{}
    foreach ($key in $Base.Keys) { $result[[string]$key] = $Base[$key] }
    foreach ($key in $Overlay.Keys) {
        foreach ($existing in @($result.Keys)) { if ([string]$existing -ieq [string]$key) { $result.Remove($existing) } }
        $result[[string]$key] = $Overlay[$key]
    }
    return $result
}

function Read-LiteraPresetStore {
    $store = [pscustomobject]@{ Presets = (New-Object System.Collections.Generic.List[object]); Defaults = [ordered]@{} }
    if (-not (Test-Path -LiteralPath $PresetsPath)) { return $store }
    try {
        $data = Get-Content -LiteralPath $PresetsPath -Raw | ConvertFrom-Json
        foreach ($item in @($data.presets)) {
            if (-not $item -or -not $item.name -or -not $item.type) { continue }
            $store.Presets.Add([pscustomobject]@{ Name = [string]$item.name; Type = [string]$item.type; Settings = (ConvertTo-LiteraSettingsMap $item.settings); Updated = [string]$item.updated })
        }
        if ($data.defaults) {
            foreach ($property in $data.defaults.PSObject.Properties) { if ($property.Value) { $store.Defaults[$property.Name] = [string]$property.Value } }
        }
    } catch {
        Write-LiteraLog "Could not read $PresetsPath - it may be corrupt: $($_.Exception.Message)" 'WARN'
    }
    return $store
}

function Write-LiteraPresetStore {
    param($Store)
    $folder = Split-Path -Parent $PresetsPath
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    $payload = [ordered]@{
        version  = 1
        defaults = $Store.Defaults
        presets  = @($Store.Presets | ForEach-Object { [ordered]@{ name = $_.Name; type = $_.Type; updated = $_.Updated; settings = $_.Settings } })
    }
    $temporary = "$PresetsPath.tmp"
    [System.IO.File]::WriteAllText($temporary, ($payload | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))
    Move-Item -LiteralPath $temporary -Destination $PresetsPath -Force
}

function Get-LiteraPreset {
    param([string]$TypeKey, [string]$Name)
    $store = Read-LiteraPresetStore
    return ($store.Presets | Where-Object { $_.Type -eq $TypeKey -and $_.Name -ieq $Name } | Select-Object -First 1)
}

function Get-LiteraPresetNames {
    param([string]$TypeKey)
    $store = Read-LiteraPresetStore
    return @($store.Presets | Where-Object { $_.Type -eq $TypeKey } | ForEach-Object { $_.Name } | Sort-Object)
}

function Get-LiteraDefaultPresetName {
    # The default preset of a comparison type, or '' (also when the stored default no longer exists).
    param([string]$TypeKey)
    $store = Read-LiteraPresetStore
    if (-not $store.Defaults.Contains($TypeKey)) { return '' }
    $name = [string]$store.Defaults[$TypeKey]
    if ($store.Presets | Where-Object { $_.Type -eq $TypeKey -and $_.Name -ieq $name }) { return $name }
    return ''
}

function Save-LiteraPreset {
    # Adds a preset, or replaces the one with the same name.  -ReplaceName is the previous name when a preset is renamed
    # (the old entry is removed and the default marker follows the new name).
    param([string]$Name, [string]$TypeKey, $Settings, [string]$ReplaceName = '')
    $Name = ([string]$Name).Trim()
    if (-not $Name) { throw 'A preset needs a name.' }
    if ($Name.Length -gt 64) { throw 'The preset name can be at most 64 characters.' }
    if ($Name -match '[\x00-\x1F]') { throw 'The preset name contains characters that are not allowed.' }
    if (-not @($ComparisonTypes | Where-Object { $_.Key -eq $TypeKey }).Count) { throw "Unknown comparison type '$TypeKey'." }
    $store = Read-LiteraPresetStore
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($preset in $store.Presets) {
        if ($preset.Type -eq $TypeKey -and ($preset.Name -ieq $Name -or ($ReplaceName -and $preset.Name -ieq $ReplaceName))) { continue }
        $kept.Add($preset)
    }
    $kept.Add([pscustomobject]@{ Name = $Name; Type = $TypeKey; Settings = (ConvertTo-LiteraSettingsMap $Settings); Updated = (Get-Date).ToUniversalTime().ToString('o') })
    $store.Presets = $kept
    if ($ReplaceName -and $store.Defaults.Contains($TypeKey) -and ([string]$store.Defaults[$TypeKey] -ieq $ReplaceName)) { $store.Defaults[$TypeKey] = $Name }
    Write-LiteraPresetStore -Store $store
}

function Remove-LiteraPreset {
    param([string]$TypeKey, [string]$Name)
    $store = Read-LiteraPresetStore
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($preset in $store.Presets) { if (-not ($preset.Type -eq $TypeKey -and $preset.Name -ieq $Name)) { $kept.Add($preset) } }
    $store.Presets = $kept
    if ($store.Defaults.Contains($TypeKey) -and ([string]$store.Defaults[$TypeKey] -ieq $Name)) { $store.Defaults.Remove($TypeKey) }
    Write-LiteraPresetStore -Store $store
}

function Set-LiteraDefaultPreset {
    # -Name '' clears the default of that comparison type.
    param([string]$TypeKey, [string]$Name = '')
    $store = Read-LiteraPresetStore
    if ($Name) {
        if (-not ($store.Presets | Where-Object { $_.Type -eq $TypeKey -and $_.Name -ieq $Name })) { throw "There is no preset '$Name' for $TypeKey." }
        $store.Defaults[$TypeKey] = $Name
    } else {
        if ($store.Defaults.Contains($TypeKey)) { $store.Defaults.Remove($TypeKey) }
    }
    Write-LiteraPresetStore -Store $store
}

function Resolve-LiteraPresetSettings {
    # The settings sent for one comparison, as an ordered dictionary (empty = send no settingsOverride).
    #   default preset of the type (always, when one is set)  ->  the selected preset  ->  the manual settings JSON.
    # -SkipDefault leaves the default out (used when saving the current settings as a new preset).
    param([string]$TypeKey, [string]$PresetName = '', $ManualJson = '', [switch]$SkipDefault, [scriptblock]$LogFn = { })
    $store = Read-LiteraPresetStore
    $result = [ordered]@{}
    $layers = New-Object System.Collections.Generic.List[string]
    $defaultName = if ($store.Defaults.Contains($TypeKey)) { [string]$store.Defaults[$TypeKey] } else { '' }
    $defaultApplied = $false
    if ($defaultName -and -not $SkipDefault) {
        $default = $store.Presets | Where-Object { $_.Type -eq $TypeKey -and $_.Name -ieq $defaultName } | Select-Object -First 1
        if ($default) {
            $result = Merge-LiteraSettings -Base $result -Overlay $default.Settings
            $layers.Add("default preset '$($default.Name)'")
            $defaultApplied = $true
        }
    }
    if ($PresetName -and -not ($defaultApplied -and $PresetName -ieq $defaultName)) {
        $selected = $store.Presets | Where-Object { $_.Type -eq $TypeKey -and $_.Name -ieq $PresetName } | Select-Object -First 1
        if (-not $selected) { throw "The preset '$PresetName' no longer exists for $TypeKey - choose another one." }
        $result = Merge-LiteraSettings -Base $result -Overlay $selected.Settings
        $layers.Add("preset '$($selected.Name)'")
    }
    try { $manual = ConvertTo-LiteraSettingsMap $ManualJson } catch { throw "Settings JSON is not valid: $($_.Exception.Message)" }
    if ($manual.Count -gt 0) {
        $result = Merge-LiteraSettings -Base $result -Overlay $manual
        $layers.Add('the Settings JSON box')
    }
    if ($layers.Count -gt 0) { & $LogFn "Settings sent ($($result.Count)): $($layers -join ' + ')" }
    return $result
}

function Resolve-LiteraPresetSettingsJson {
    # Same as Resolve-LiteraPresetSettings, as the JSON text the comparison code expects ('{}' = nothing to send).
    param([string]$TypeKey, [string]$PresetName = '', $ManualJson = '', [scriptblock]$LogFn = { })
    $map = Resolve-LiteraPresetSettings -TypeKey $TypeKey -PresetName $PresetName -ManualJson $ManualJson -LogFn $LogFn
    if ($map.Count -eq 0) { return '{}' }
    return ($map | ConvertTo-Json -Depth 6 -Compress)
}
# ----------------------------------------------------------------------------
# HTTP helpers (System.Net.Http so multipart upload + binary download both
# work cleanly on Windows PowerShell 5.1 and PowerShell 7+)
# ----------------------------------------------------------------------------

function New-LiteraHttpClient {
    param([string]$ApiKey)
    $handler = New-Object System.Net.Http.HttpClientHandler
    $client = New-Object System.Net.Http.HttpClient($handler)
    $client.Timeout = [TimeSpan]::FromMinutes(10)
    # A pasted key with a trailing space/line break would make Headers.Add throw, so trim it and validate softly.
    if (-not $client.DefaultRequestHeaders.TryAddWithoutValidation('X-LO-API-Key', ([string]$ApiKey).Trim())) {
        $client.Dispose()
        throw 'The API key contains characters that cannot be sent in an HTTP header. Paste it again without line breaks.'
    }
    $client.DefaultRequestHeaders.Accept.Add(
        (New-Object System.Net.Http.Headers.MediaTypeWithQualityHeaderValue('application/json')))
    return $client
}

function Invoke-LiteraGet {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Client', Justification = 'Used inside the -Request script block, which the analyzer cannot see into.')]
    param($Client, [string]$Url, [scriptblock]$CancelCheck = { $false })
    $response = Invoke-LiteraHttpWithRetry -Operation "GET $Url" -CancelCheck $CancelCheck -Request { $Client.GetAsync($Url).GetAwaiter().GetResult() }
    try {
        $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        if (-not $response.IsSuccessStatusCode) { throw "GET $Url failed: $([int]$response.StatusCode) $($response.ReasonPhrase) - $(Get-LiteraResponseDiagnostics -Response $response -Body $body)" }
        return $body | ConvertFrom-Json
    } finally { $response.Dispose() }
}

function Invoke-LiteraDelete {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Client', Justification = 'Used inside the -Request script block, which the analyzer cannot see into.')]
    param($Client, [string]$Url, [scriptblock]$CancelCheck = { $false })
    $response = Invoke-LiteraHttpWithRetry -Operation "DELETE $Url" -CancelCheck $CancelCheck -Request { $Client.DeleteAsync($Url).GetAwaiter().GetResult() }
    try {
        $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        if (-not $response.IsSuccessStatusCode) { throw "DELETE $Url failed: $([int]$response.StatusCode) $($response.ReasonPhrase) - $(Get-LiteraResponseDiagnostics -Response $response -Body $body)" }
        return [int]$response.StatusCode
    } finally { $response.Dispose() }
}

function Invoke-LiteraPostJson {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Client', Justification = 'Used inside the -Request script block, which the analyzer cannot see into.')]
    param($Client, [string]$Url, [string]$JsonBody, [scriptblock]$CancelCheck = { $false })
    $response = Invoke-LiteraHttpWithRetry -Operation "POST $Url" -CancelCheck $CancelCheck -AllowUnsafeRetry:$false -TraceData (Get-CurlDataArg -Json $JsonBody) -Request {
        $content = New-Object System.Net.Http.StringContent($JsonBody, [System.Text.Encoding]::UTF8, 'application/json')
        $Client.PostAsync($Url, $content).GetAwaiter().GetResult()
    }
    try {
        $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        if (-not $response.IsSuccessStatusCode) { throw "POST $Url failed: $([int]$response.StatusCode) $($response.ReasonPhrase) - $(Get-LiteraResponseDiagnostics -Response $response -Body $body)" }
        return $body | ConvertFrom-Json
    } finally { $response.Dispose() }
}

function Invoke-LiteraUpload {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Client', Justification = 'Used inside the -Request script block, which the analyzer cannot see into.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Url', Justification = 'Used inside the -Request script block, which the analyzer cannot see into.')]
    param($Client, [string]$Url, [string]$FilePath, [scriptblock]$CancelCheck = { $false })
    $response = Invoke-LiteraHttpWithRetry -Operation "Upload $FilePath" -CancelCheck $CancelCheck -AllowUnsafeRetry:$false -TraceData (Get-CurlFormArg -FilePath $FilePath) -Request {
        $fileStream = [System.IO.File]::OpenRead($FilePath)
        $form = $null
        try {
            $streamContent = New-Object System.Net.Http.StreamContent($fileStream)
            $streamContent.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse('application/octet-stream')
            $form = New-Object System.Net.Http.MultipartFormDataContent
            $fileName = [System.IO.Path]::GetFileName($FilePath)
            $form.Add($streamContent, 'file', $fileName)
            return $Client.PostAsync($Url, $form).GetAwaiter().GetResult()
        } finally {
            if ($form) { $form.Dispose() }
            $fileStream.Dispose()
        }
    }
    try {
        $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        if (-not $response.IsSuccessStatusCode) { throw "Upload $FilePath failed: $([int]$response.StatusCode) $($response.ReasonPhrase) - $(Get-LiteraResponseDiagnostics -Response $response -Body $body)" }
        return $body | ConvertFrom-Json
    } finally { $response.Dispose() }
}

function Invoke-LiteraDownload {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Client', Justification = 'Used inside the -Request script block, which the analyzer cannot see into.')]
    param($Client, [string]$Url, [string]$SaveAsPath, [scriptblock]$CancelCheck = { $false })
    $response = Invoke-LiteraHttpWithRetry -Operation "Download $Url" -CancelCheck $CancelCheck -Request { $Client.GetAsync($Url, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult() }
    $tempPath = "$SaveAsPath.download-$([guid]::NewGuid().ToString('N')).tmp"
    try {
        if (-not $response.IsSuccessStatusCode) {
            $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            throw "Download failed: $([int]$response.StatusCode) $($response.ReasonPhrase) - $(Get-LiteraResponseDiagnostics -Response $response -Body $body)"
        }
        $inputStream = $response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
        try {
            $outputStream = [System.IO.File]::Open($tempPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try {
                $buffer = New-Object byte[] 131072
                while (($read = $inputStream.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    if (& $CancelCheck) { throw 'Cancelled by user.' }
                    $outputStream.Write($buffer, 0, $read)
                }
            } finally { $outputStream.Dispose() }
        } finally { $inputStream.Dispose() }
        [System.IO.File]::Move($tempPath, $SaveAsPath)
    } finally {
        $response.Dispose()
        if (Test-Path -LiteralPath $tempPath) { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
    }
}

# ----------------------------------------------------------------------------
# HTTP trace (curl style).  Every request/response is recorded in the activity
# log at level HTTP; the "HTTP trace (curl)" checkbox in the log header shows or
# hides those entries.  Secrets (API key, auth/cookie headers, "password" JSON
# fields) are masked so a trace can be pasted into a ticket safely.
# ----------------------------------------------------------------------------

function ConvertTo-CurlQuoted {
    param([string]$Text)
    return "'" + ($Text -replace "'", "'\''") + "'"
}

function Get-CurlDataArg {
    param([string]$Json)
    $text = if ($null -eq $Json) { '' } else { $Json }
    $text = $text -replace '(?i)("[^"]*password[^"]*"\s*:\s*)"(?:[^"\\]|\\.)*"', '$1"********"'
    if ($text.Length -gt 4000) { $text = $text.Substring(0, 4000) + '...[truncated]' }
    return '--data-raw ' + (ConvertTo-CurlQuoted $text)
}

function Get-CurlFormArg {
    param([string]$FilePath)
    return '-F ' + (ConvertTo-CurlQuoted "file=@$FilePath")
}

function Get-MaskedHeaderValue {
    param([string]$Name, [string]$Value)
    if ($Value -and $Name -match '^(X-LO-API-Key|Authorization|Proxy-Authorization|Cookie|Set-Cookie)$') {
        return '********'
    }
    return $Value
}

function Write-LiteraHttpTrace {
    param($Response, [string]$Operation, [string]$TraceData, [double]$ElapsedMs = 0, [string]$Failure, [int]$Attempt = 1)
    try {
        $attemptText = if ($Attempt -gt 1) { " [attempt $Attempt]" } else { '' }
        $lines = New-Object System.Collections.Generic.List[string]
        if (-not $Response) {
            $lines.Add("$Operation -> FAILED$attemptText ($([int]$ElapsedMs) ms): $Failure")
            Write-LiteraLog ($lines -join "`r`n") 'HTTP'
            return
        }
        $requestMessage = $Response.RequestMessage
        $method = if ($requestMessage) { $requestMessage.Method.Method } else { '?' }
        $uri = if ($requestMessage -and $requestMessage.RequestUri) { $requestMessage.RequestUri.OriginalString } else { $Operation }
        $lines.Add("$method $uri -> $([int]$Response.StatusCode) $($Response.ReasonPhrase)$attemptText ($([int]$ElapsedMs) ms)")

        $isForm = $TraceData -like '-F *'
        $headerArgs = New-Object System.Collections.Generic.List[string]
        if ($requestMessage) {
            $sets = New-Object System.Collections.ArrayList
            [void]$sets.Add($requestMessage.Headers)
            try { if ($requestMessage.Content) { [void]$sets.Add($requestMessage.Content.Headers) } } catch { }
            foreach ($set in $sets) {
                foreach ($header in $set) {
                    if ($isForm -and $header.Key -in 'Content-Type','Content-Length') { continue }
                    $headerArgs.Add("-H " + (ConvertTo-CurlQuoted ("{0}: {1}" -f $header.Key, (Get-MaskedHeaderValue $header.Key ($header.Value -join ', ')))))
                }
            }
        }
        $curlParts = New-Object System.Collections.Generic.List[string]
        $curlParts.Add("curl -v -X $method " + (ConvertTo-CurlQuoted $uri))
        foreach ($headerArg in $headerArgs) { $curlParts.Add($headerArg) }
        if ($TraceData) { $curlParts.Add($TraceData) }
        $lines.Add('> ' + ($curlParts -join " \`r`n>     "))

        $lines.Add("< HTTP/$($Response.Version) $([int]$Response.StatusCode) $($Response.ReasonPhrase)")
        $respSets = New-Object System.Collections.ArrayList
        [void]$respSets.Add($Response.Headers)
        try { if ($Response.Content) { [void]$respSets.Add($Response.Content.Headers) } } catch { }
        foreach ($set in $respSets) {
            foreach ($header in $set) { $lines.Add(("< {0}: {1}" -f $header.Key, (Get-MaskedHeaderValue $header.Key ($header.Value -join ', ')))) }
        }
        Write-LiteraLog ($lines -join "`r`n") 'HTTP'
    } catch {
        # Tracing must never break a real request.
    }
}

function Invoke-LiteraHttpWithRetry {
    param([string]$Operation, [scriptblock]$Request, [scriptblock]$CancelCheck = { $false }, [int]$MaxAttempts = 4, [bool]$AllowUnsafeRetry = $true, [string]$TraceData)
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        if (& $CancelCheck) { throw 'Cancelled by user.' }
        $response = $null
        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        try { $response = & $Request }
        catch {
            $failMessage = $_.Exception.Message
            Write-LiteraHttpTrace -Operation $Operation -Failure $failMessage -ElapsedMs $stopwatch.ElapsedMilliseconds -Attempt $attempt
            if (-not $AllowUnsafeRetry) { throw }
            if ($attempt -eq $MaxAttempts) { throw }
        }
        if ($response) { Write-LiteraHttpTrace -Response $response -Operation $Operation -TraceData $TraceData -ElapsedMs $stopwatch.ElapsedMilliseconds -Attempt $attempt }
        # 429 and 503 mean the service did not process the request, so even non-idempotent calls (create, upload) are safe to retry.
        $notProcessed = $response -and ([int]$response.StatusCode -in 429, 503)
        if (-not $AllowUnsafeRetry -and $response -and -not $response.IsSuccessStatusCode -and -not $notProcessed) { return $response }
        if ($response -and ($response.IsSuccessStatusCode -or [int]$response.StatusCode -notin 408,429,500,502,503,504)) { return $response }
        if ($attempt -eq $MaxAttempts) { return $response }
        $delay = [Math]::Min(30, [Math]::Pow(2, $attempt - 1))
        if ($response) {
            # Honour Retry-After (seconds or an HTTP date) when the service sends it, capped at one minute.
            $retryAfter = $response.Headers.RetryAfter
            if ($retryAfter -and $retryAfter.Delta) { $delay = [Math]::Min(60, [Math]::Max($delay, $retryAfter.Delta.TotalSeconds)) }
            elseif ($retryAfter -and $retryAfter.Date) {
                $untilDate = ($retryAfter.Date - [DateTimeOffset]::UtcNow).TotalSeconds
                if ($untilDate -gt 0) { $delay = [Math]::Min(60, [Math]::Max($delay, $untilDate)) }
            }
            $response.Dispose()
        }
        Wait-UiDelay -Seconds ([int][Math]::Ceiling($delay)) -CancelCheck $CancelCheck
    }
}

function Get-LiteraResponseDiagnostics {
    # A readable account of a failed response: request ids from the headers, and - for the usual JSON problem report
    # ({"title":..., "status":..., "traceId":...}) - its title and trace id.  A 5xx answer is a fault on the service side, so
    # the text says so and names what to give Litera support.  Anything that is not a problem report is shown as received.
    param($Response, [string]$Body)
    $ids = @()
    foreach ($name in 'x-request-id', 'x-correlation-id', 'traceparent') {
        $values = $null
        if ($Response.Headers.TryGetValues($name, [ref]$values)) { $ids += "$name=$($values -join ',')" }
    }
    $detail = if ($Body) { ($Body -replace '[\r\n]+', ' ').Substring(0, [Math]::Min(2000, $Body.Length)) } else { '' }
    $problem = $null
    if ($Body) { try { $problem = $Body | ConvertFrom-Json -ErrorAction Stop } catch { $problem = $null } }
    if ($problem -and ($problem.traceId -or $problem.title)) {
        $traceText = [string]$problem.traceId
        $traceMatch = [regex]::Match($traceText, '^00-([0-9a-fA-F]{32})-')
        $traceShort = if ($traceMatch.Success) { $traceMatch.Groups[1].Value } else { $traceText }
        $summary = (("$($problem.title) $($problem.detail)").Trim())
        if ($traceShort) { $summary += " (Trace ID: $traceShort)" }
        if ([int]$Response.StatusCode -ge 500) {
            $summary += " - this is a fault on the Litera service side, not in your file or API key. Try again later; if it keeps happening, give Litera support the Trace ID and the time ($((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')))."
        }
        $detail = $summary
    }
    return ((@($ids) + @($detail) | Where-Object { $_ }) -join ' | ')
}

function Remove-LiteraUploadedFiles {
    param($Client, [string]$BaseUrl, [string[]]$FileIds, [scriptblock]$LogFn = { })
    foreach ($id in @($FileIds | Where-Object { $_ } | Select-Object -Unique)) {
        try {
            $code = Invoke-LiteraDelete -Client $Client -Url "$($BaseUrl.TrimEnd('/'))/compare/storage/files/$([System.Uri]::EscapeDataString($id))"
            & $LogFn "Cleaned up uploaded source file $id (HTTP $code)."
        } catch { & $LogFn "Could not clean up uploaded source file ${id}: $($_.Exception.Message)" }
    }
}

function ConvertFrom-LiteraBaseUrl {
    # Splits https://one.litera.com/{region}/api/{version}; returns $null when the URL does not have that shape.
    param([string]$BaseUrl)
    $match = [regex]::Match(([string]$BaseUrl).Trim().TrimEnd('/'), '^(?<root>https://one\.litera\.com)/(?<region>[A-Za-z]{2})/api/(?<version>v\d+)$', 'IgnoreCase')
    if (-not $match.Success) { return $null }
    return [pscustomobject]@{ Root = $match.Groups['root'].Value; Region = $match.Groups['region'].Value.ToLowerInvariant(); Version = $match.Groups['version'].Value.ToLowerInvariant() }
}

function Test-LiteraBaseUrl {
    # Returns a problem description, or $null when the Base URL looks usable.
    param([string]$BaseUrl)
    $trimmed = ([string]$BaseUrl).Trim().TrimEnd('/')
    $uri = $null
    if (-not [System.Uri]::TryCreate($trimmed, [System.UriKind]::Absolute, [ref]$uri)) { return 'Base URL must be an absolute URL, for example https://one.litera.com/us/api/v1.' }
    if ($uri.Scheme -ne 'https' -and -not $uri.IsLoopback) { return 'Base URL must use https://.' }
    if ($uri.Host -ieq 'one.litera.com' -and -not (ConvertFrom-LiteraBaseUrl -BaseUrl $trimmed)) {
        return 'Base URL must look like https://one.litera.com/{region}/api/{version} - for example https://one.litera.com/us/api/v1 (region: us or eu). The region segment is missing or invalid.'
    }
    return $null
}

function Assert-LiteraInputFile {
    # Checks a file against the documented upload rules before anything is uploaded:
    # supported extension for the comparison type, not empty, at most 150 MB.
    param([string]$Path, [string[]]$AllowedExtensions, [string]$Label = 'File')
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "$Label not found: '$Path'." }
    $item = Get-Item -LiteralPath $Path
    $extension = $item.Extension.TrimStart('.').ToLowerInvariant()
    $allowed = @($AllowedExtensions | Where-Object { $_ })
    if ($allowed.Count -gt 0 -and $allowed -notcontains $extension) {
        throw "$Label '$($item.Name)' has unsupported extension '.$extension'. Supported: $(($allowed | ForEach-Object { ".$_" }) -join ', ')."
    }
    if ($item.Length -le 0) { throw "$Label '$($item.Name)' is empty - the API rejects empty files." }
    $maxBytes = 150MB
    if ($item.Length -gt $maxBytes) { throw "$Label '$($item.Name)' is $([Math]::Round($item.Length / 1MB, 1)) MB - the API limit is 150 MB per file." }
}

function Get-LiteraResultApiName {
    # Name sent to the API for a result file: omitted when blank, and always ends in the result format
    # (the docs example is "Comparison Result.docx").
    param([string]$ResultName, [string]$Format)
    $name = ([string]$ResultName).Trim()
    # The default name is not sent: the service names each result itself, so results of different runs and types can never share a name.
    if (-not $name -or $name -ieq 'ComparisonResult') { return $null }
    $name = ConvertTo-SafeFileName $name 'ComparisonResult'
    if ([System.IO.Path]::GetExtension($name).TrimStart('.') -ine $Format) { $name = "$name.$Format" }
    if ($name.Length -gt 255) { $name = $name.Substring(0, 255 - $Format.Length - 1) + ".$Format" }
    return $name
}

function Format-LiteraComparisonFailure {
    param($Status)
    $hints = @{
        ServerBusyError             = 'The service is busy - wait a moment and run it again.'
        ServerInternalError         = 'Internal server error - run it again; contact Litera support with the trace ID if it persists.'
        ComparisonTimeoutError      = 'The comparison exceeded the 15 minute server limit - try smaller files.'
        OriginalFileNotFoundError   = 'The uploaded original file could not be retrieved (it may have expired after 48 hours).'
        ModifiedFileNotFoundError   = 'The uploaded modified file could not be retrieved (it may have expired after 48 hours).'
        OriginalFilePasswordOpenError = 'The original file is password protected - enter its password under Optional request fields.'
        ModifiedFilePasswordOpenError = 'The modified file is password protected - enter its password under Optional request fields.'
        OriginalFileContentError    = 'The original file content could not be processed - check that the file opens normally.'
        ModifiedFileContentError    = 'The modified file content could not be processed - check that the file opens normally.'
    }
    $code = [string]$Status.error
    $hint = if ($code -and $hints.ContainsKey($code)) { " $($hints[$code])" } else { '' }
    return "Comparison failed: $code - $($Status.errorDescription).$hint (comparison id=$($Status.id), traceId=$($Status.traceId))"
}

function ConvertTo-LiteraJobList {
    # Flattens whatever ConvertFrom-Json produced into plain job objects.  Windows PowerShell 5.1 can wrap an array it re-serialises as
    # {"value":[...],"Count":n}, and a damaged jobs.json can contain such wrappers inside each other: every entry that has an id is
    # kept, wrappers are opened, anything else is dropped.  The result is always a flat array of independent objects.
    param($Items)
    $jobs = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($Items)) {
        if ($null -eq $item -or $item -is [string]) { continue }
        $names = @($item.PSObject.Properties | ForEach-Object { $_.Name })
        if ($names -contains 'id' -and [string]$item.id) {
            $copy = [ordered]@{}
            foreach ($property in $item.PSObject.Properties) { $copy[$property.Name] = $property.Value }
            # sourceFileIds must stay an array of strings (a damaged file may hold one space-separated string).
            $copy['sourceFileIds'] = @(@($copy['sourceFileIds']) | ForEach-Object { ([string]$_ -split '\s+') } | Where-Object { $_ })
            foreach ($default in @(@('state', 'Submitted'), @('folder', ''), @('error', ''))) { if (-not $copy.Contains($default[0])) { $copy[$default[0]] = $default[1] } }
            $jobs.Add([pscustomobject]$copy)
        } elseif ($names -contains 'value') {
            foreach ($inner in @(ConvertTo-LiteraJobList -Items $item.value)) { $jobs.Add($inner) }
        }
    }
    return @($jobs.ToArray())
}

function Read-LiteraJobs {
    # Local run history: one entry per comparison created by this tool (no secrets are stored).
    if (-not (Test-Path -LiteralPath $JobsPath)) { return @() }
    try { return @(ConvertTo-LiteraJobList -Items (Get-Content -LiteralPath $JobsPath -Raw | ConvertFrom-Json)) } catch { return @() }
}

function Write-LiteraJobs {
    param($Jobs)
    try {
        if (-not (Test-Path -LiteralPath $ConfigDir)) { New-Item -ItemType Directory -Path $ConfigDir -Force | Out-Null }
        $recent = @(ConvertTo-LiteraJobList -Items $Jobs | Sort-Object createdAt | Select-Object -Last 200)
        # Built as one plain object array and written with -InputObject, so 5.1 cannot add its value / Count wrapper.
        $text = ConvertTo-Json -InputObject ([object[]]$recent) -Depth 6
        if ($recent.Count -eq 0) { $text = '[]' }
        Set-Content -LiteralPath $JobsPath -Value $text -Encoding UTF8
    } catch { }
}

function Add-LiteraJob {
    param([string]$Id, [string]$TypeKey, [string]$StatusUrl, [string]$OriginalName, [string]$ModifiedName, [string]$ResultName, [string[]]$SourceFileIds)
    try {
        $jobs = @(Read-LiteraJobs | Where-Object { $_.id -ne $Id })
        $now = (Get-Date).ToString('o')
        $jobs += [pscustomobject]@{ id = $Id; type = $TypeKey; statusUrl = $StatusUrl; createdAt = $now; updatedAt = $now; state = 'Submitted'; originalName = $OriginalName; modifiedName = $ModifiedName; resultName = $ResultName; sourceFileIds = @($SourceFileIds); folder = ''; error = '' }
        Write-LiteraJobs -Jobs $jobs
    } catch { }
}

function Set-LiteraJobState {
    param([string]$Id, [string]$State, [string]$Folder = '', [string]$ErrorText = '')
    try {
        $jobs = @(Read-LiteraJobs)
        $job = $jobs | Where-Object { $_.id -eq $Id } | Select-Object -First 1
        if (-not $job) { return }
        $job.state = $State; $job.updatedAt = (Get-Date).ToString('o')
        if ($Folder) { $job.folder = $Folder }
        if ($ErrorText) { $job.error = $ErrorText }
        Write-LiteraJobs -Jobs $jobs
    } catch { }
}

function Get-LiteraJob {
    param([string]$Id)
    return (Read-LiteraJobs | Where-Object { $_.id -eq $Id } | Select-Object -First 1)
}

function Get-LevenshteinDistance {
    param([string]$First, [string]$Second)
    $left = $First.ToLowerInvariant(); $right = $Second.ToLowerInvariant()
    $previousRow = 0..$right.Length
    for ($leftIndex = 1; $leftIndex -le $left.Length; $leftIndex++) {
        $currentRow = New-Object int[] ($right.Length + 1); $currentRow[0] = $leftIndex
        for ($rightIndex = 1; $rightIndex -le $right.Length; $rightIndex++) {
            $cost = if ($left[$leftIndex - 1] -eq $right[$rightIndex - 1]) { 0 } else { 1 }
            $currentRow[$rightIndex] = [Math]::Min([Math]::Min($currentRow[$rightIndex - 1] + 1, $previousRow[$rightIndex] + 1), $previousRow[$rightIndex - 1] + $cost)
        }
        $previousRow = $currentRow
    }
    return $previousRow[$right.Length]
}

function Test-LiteraSettingsOverride {
    # Warn-only check of a settingsOverride object against Appendix A of the API guide.  A setting this
    # tool does not know about may still be valid, so nothing here blocks the request.
    param([string]$TypeKey, $Settings)
    $warnings = @()
    if ($null -eq $SettingsCatalog -or -not $SettingsCatalog.ContainsKey($TypeKey)) { return $warnings }
    $catalog = $SettingsCatalog[$TypeKey]
    foreach ($property in $Settings.PSObject.Properties) {
        $name = $property.Name; $value = $property.Value
        if (-not $catalog.ContainsKey($name)) {
            $best = $catalog.Keys | Sort-Object { Get-LevenshteinDistance $name $_ } | Select-Object -First 1
            $hint = if ($best -and (Get-LevenshteinDistance $name $best) -le 4) { " Did you mean '$best'?" } else { '' }
            $warnings += "Unknown $TypeKey setting '$name' - it is not listed in Appendix A of the API guide.$hint"
            continue
        }
        $expected = [string]$catalog[$name]
        if ($expected -eq 'Boolean' -and $value -isnot [bool]) { $warnings += "Setting '$name' should be true or false (Boolean) but is '$value'." }
        elseif ($expected -eq 'Integer' -and $value -isnot [int] -and $value -isnot [long]) { $warnings += "Setting '$name' should be a whole number (Integer) but is '$value'." }
    }
    return $warnings
}

function Get-LiteraExpiryText {
    param($Status, [bool]$Deleted = $false)
    if ($Deleted) { return ' Server copies of the result files were deleted.' }
    $parsed = [DateTimeOffset]::MinValue
    if ($Status -and $Status.expireAt -and [DateTimeOffset]::TryParse([string]$Status.expireAt, [ref]$parsed)) {
        return " Server copies expire $($parsed.ToLocalTime().ToString('yyyy-MM-dd HH:mm'))."
    }
    return ''
}

function Get-CollisionSafePath {
    param([string]$Folder, [string]$FileName)
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { throw "Output folder does not exist: $Folder" }
    $safeName = ConvertTo-SafeFileName $FileName 'ComparisonResult'
    $candidate = Join-Path $Folder $safeName
    if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($safeName); $extension = [System.IO.Path]::GetExtension($safeName)
    for ($index = 1; ; $index++) {
        $candidate = Join-Path $Folder ("{0} ({1}){2}" -f $stem, $index, $extension)
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
}

function ConvertTo-SafeFileName {
    param([string]$Value, [string]$Fallback = 'ComparisonResult')
    $safe = [System.IO.Path]::GetFileName($Value)
    foreach ($bad in [System.IO.Path]::GetInvalidFileNameChars()) { $safe = $safe.Replace([string]$bad, '_') }
    $safe = $safe.Trim().TrimEnd('.')
    if ([string]::IsNullOrWhiteSpace($safe)) { return $Fallback }
    return $safe
}

function Resolve-LiteraOutputFolder {
    # Templates are restricted to folder segments beneath the selected root.
    param([string]$OutputRoot, [string]$Template, [string]$ComparisonType, [string]$OriginalPath, [string]$ModifiedPath)
    if (-not (Test-Path -LiteralPath $OutputRoot -PathType Container)) { throw "Output folder does not exist: $OutputRoot" }
    if ([string]::IsNullOrWhiteSpace($Template)) { $Template = '{date}\\{comparisonType}\\{originalName}_vs_{modifiedName}' }
    $tokens = @{
        '{date}' = (Get-Date).ToString('yyyy-MM-dd'); '{timestamp}' = (Get-Date).ToString('yyyyMMdd-HHmmss')
        '{comparisonType}' = $ComparisonType; '{originalName}' = [System.IO.Path]::GetFileNameWithoutExtension($OriginalPath)
        '{modifiedName}' = [System.IO.Path]::GetFileNameWithoutExtension($ModifiedPath)
    }
    $relative = $Template
    foreach ($token in $tokens.Keys) { $relative = $relative.Replace($token, (ConvertTo-SafeFileName $tokens[$token] 'unknown')) }
    $segments = @($relative -split '[\\/]' | Where-Object { $_ -and $_ -ne '.' -and $_ -ne '..' } | ForEach-Object { ConvertTo-SafeFileName $_ 'output' })
    if ($segments.Count -eq 0) { $segments = @('ComparisonResult') }
    $rootFull = [System.IO.Path]::GetFullPath($OutputRoot).TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar)
    $target = $rootFull; foreach ($segment in $segments) { $target = Join-Path $target $segment }
    $targetFull = [System.IO.Path]::GetFullPath($target)
    if (-not ($targetFull.Equals($rootFull, [System.StringComparison]::OrdinalIgnoreCase) -or $targetFull.StartsWith($rootFull + [System.IO.Path]::DirectorySeparatorChar, [System.StringComparison]::OrdinalIgnoreCase))) { throw 'Output folder template resolves outside the selected output folder.' }
    $baseTarget = $targetFull; $folderIndex = 1
    while ((Test-Path -LiteralPath (Join-Path $targetFull 'manifest.json'))) { $targetFull = "$baseTarget ($folderIndex)"; $folderIndex++ }
    New-Item -ItemType Directory -Path $targetFull -Force | Out-Null
    return $targetFull
}

function Test-LiteraResultFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Download did not create a file: $Path" }
    if ((Get-Item -LiteralPath $Path).Length -le 0) { throw "Downloaded result is empty: $Path" }
    $actualFormat = [System.IO.Path]::GetExtension($Path).TrimStart('.')

    # Check the content really is the format that was requested (an error page saved as .pdf is the classic failure).
    # Only formats with an unmistakable signature are checked: PDF, Office Open XML (zip) and JSON.
    $headerBytes = New-Object byte[] 1024
    $stream = [System.IO.File]::OpenRead($Path)
    try { $headerLength = $stream.Read($headerBytes, 0, $headerBytes.Length) } finally { $stream.Dispose() }
    $format = $actualFormat.ToLowerInvariant(); $problem = $null
    if ($format -eq 'pdf') {
        if (-not [System.Text.Encoding]::ASCII.GetString($headerBytes, 0, $headerLength).Contains('%PDF-')) { $problem = 'is not a PDF file (no %PDF header)' }
    } elseif ($format -in @('docx', 'docm', 'pptx', 'pptm', 'xlsx')) {
        if ($headerLength -lt 4 -or $headerBytes[0] -ne 0x50 -or $headerBytes[1] -ne 0x4B) { $problem = 'is not an Office Open XML (zip) file' }
    } elseif ($format -eq 'json') {
        try { $null = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json } catch { $problem = 'is not valid JSON' }
    }
    if ($problem) { throw "Downloaded result '$Path' $problem - the server may have returned an error instead of the file." }
}

function Find-LiteraChangeItems {
    # The ChangeList JSON schema is not documented, so look for the largest array of objects (at the root or one level down).
    param($Root)
    if ($Root -is [System.Array]) { return @($Root) }
    $best = @()
    if ($Root -is [System.Management.Automation.PSCustomObject]) {
        foreach ($property in $Root.PSObject.Properties) {
            $value = $property.Value
            if ($value -is [System.Array] -and @($value).Count -gt $best.Count) { $best = @($value) }
            elseif ($value -is [System.Management.Automation.PSCustomObject]) {
                foreach ($inner in $value.PSObject.Properties) { if ($inner.Value -is [System.Array] -and @($inner.Value).Count -gt $best.Count) { $best = @($inner.Value) } }
            }
        }
    }
    return $best
}

function Export-LiteraChangeListSummary {
    # Writes a readable HTML table plus a CSV for a ChangeList.json.  Column names are discovered from the data
    # (the schema is not in the API guide); the raw JSON is always kept in the HTML as a fallback.
    param([string]$JsonPath, [string]$OutputFolder, [string]$BaseName)
    try {
        $json = Get-Content -LiteralPath $JsonPath -Raw | ConvertFrom-Json
        $items = @(Find-LiteraChangeItems -Root $json | Where-Object { $_ -is [System.Management.Automation.PSCustomObject] })
        $rows = New-Object System.Collections.Generic.List[object]; $columns = New-Object System.Collections.Generic.List[string]
        foreach ($item in $items) {
            $row = [ordered]@{}
            foreach ($property in $item.PSObject.Properties) {
                $value = $property.Value
                $text = if ($null -eq $value) { '' } elseif ($value -is [string] -or $value -is [ValueType]) { [string]$value } else { ($value | ConvertTo-Json -Depth 6 -Compress) }
                if ($text.Length -gt 300) { $text = $text.Substring(0, 300) + '…' }
                $row[$property.Name] = $text
                if (-not $columns.Contains($property.Name) -and $columns.Count -lt 12) { $columns.Add($property.Name) }
            }
            $rows.Add($row)
        }
        $discriminator = $null
        foreach ($candidate in 'type', 'changeType', 'kind', 'category', 'operation', 'action', 'changeKind') {
            $found = $columns | Where-Object { $_ -ieq $candidate } | Select-Object -First 1
            if ($found) { $discriminator = $found; break }
        }
        $counts = @()
        if ($discriminator -and $rows.Count -gt 0) { $counts = @($rows | Group-Object { [string]$_[$discriminator] } | Sort-Object Count -Descending) }

        $encode = { param($text) [System.Net.WebUtility]::HtmlEncode([string]$text) }
        $html = New-Object System.Text.StringBuilder
        [void]$html.Append('<!doctype html><html><head><meta charset="utf-8"><title>Litera change list</title><style>body{font-family:Segoe UI,Arial;margin:2rem;color:#172033}table{border-collapse:collapse;margin:1rem 0;font-size:.9rem}th,td{border:1px solid #d5dbe8;padding:.35rem .6rem;text-align:left;vertical-align:top}th{background:#eef2fa}pre{white-space:pre-wrap;background:#f5f7fb;padding:1rem;border-radius:6px}</style></head><body>')
        [void]$html.Append("<h1>Litera change list</h1><p>$($rows.Count) change(s) found in $(& $encode ([System.IO.Path]::GetFileName($JsonPath))).</p>")
        if ($counts.Count -gt 0) {
            [void]$html.Append("<h2>Changes by $(& $encode $discriminator)</h2><table><tr><th>$(& $encode $discriminator)</th><th>Count</th></tr>")
            foreach ($group in $counts) { [void]$html.Append("<tr><td>$(& $encode $group.Name)</td><td>$($group.Count)</td></tr>") }
            [void]$html.Append('</table>')
        }
        if ($rows.Count -gt 0) {
            [void]$html.Append('<h2>All changes</h2><table><tr>')
            foreach ($column in $columns) { [void]$html.Append("<th>$(& $encode $column)</th>") }
            [void]$html.Append('</tr>')
            foreach ($row in $rows) {
                [void]$html.Append('<tr>')
                foreach ($column in $columns) { [void]$html.Append("<td>$(& $encode $row[$column])</td>") }
                [void]$html.Append('</tr>')
            }
            [void]$html.Append('</table>')
        } else { [void]$html.Append('<p>No list of change objects was recognised in this file, so only the raw JSON is shown.</p>') }
        [void]$html.Append("<details><summary>Raw JSON</summary><pre>$(& $encode ($json | ConvertTo-Json -Depth 20))</pre></details></body></html>")
        $htmlPath = Get-CollisionSafePath -Folder $OutputFolder -FileName "$BaseName-summary.html"
        $html.ToString() | Set-Content -LiteralPath $htmlPath -Encoding UTF8

        $csvPath = Get-CollisionSafePath -Folder $OutputFolder -FileName "$BaseName-summary.csv"
        if ($rows.Count -gt 0) {
            $csvRows = foreach ($row in $rows) { $flat = [ordered]@{}; foreach ($column in $columns) { $flat[$column] = $row[$column] }; [pscustomobject]$flat }
            $csvRows | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
        } else { [pscustomobject]@{ Value = ($json | ConvertTo-Json -Depth 20 -Compress) } | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8 }
        return [pscustomobject]@{ Html = $htmlPath; Csv = $csvPath; ChangeCount = $rows.Count }
    } catch { return $null }
}

function Save-LiteraComparisonOutputs {
    param($Client, [string]$BaseUrl, $Status, [string]$OutputRoot, [string]$FolderTemplate,
          [string]$ComparisonType, [string]$OriginalPath, [string]$ModifiedPath, [string]$ResultName,
          [scriptblock]$LogFn = { }, [scriptblock]$CancelCheck = { $false }, [bool]$CreateZip = $false, [bool]$DeleteResultFiles = $false, $ResultRequests = $null, [bool]$FlatOutput = $false)
    # Where the files go: the chosen output folder itself - no sub-folder, no manifest.json.  Only a package (Create ZIP) gets a
    # sub-folder of its own inside the output folder, with manifest.json and the ZIP next to the results.  ($FlatOutput is kept
    # for older callers and ignored: the old "single folder" option is now simply how saving works.)
    $FlatOutput = -not $CreateZip
    if ($FlatOutput) {
        # The files go straight into the chosen folder.
        if (-not (Test-Path -LiteralPath $OutputRoot -PathType Container)) { throw "Output folder does not exist: $OutputRoot" }
        $folder = $OutputRoot
    } else {
        $folder = Resolve-LiteraOutputFolder -OutputRoot $OutputRoot -Template $FolderTemplate -ComparisonType $ComparisonType -OriginalPath $OriginalPath -ModifiedPath $ModifiedPath
    }
    $baseName = ConvertTo-SafeFileName $ResultName 'ComparisonResult'; $savedFiles = New-Object System.Collections.Generic.List[object]; $resultStates = @($Status.resultFiles)
    # With every comparison landing in the same folder the default name must tell them apart: Original_vs_Modified_<type>.<format>.
    if ($FlatOutput -and $baseName -ieq 'ComparisonResult') {
        $baseName = ConvertTo-SafeFileName ('{0}_vs_{1}' -f [System.IO.Path]::GetFileNameWithoutExtension($OriginalPath), [System.IO.Path]::GetFileNameWithoutExtension($ModifiedPath)) 'ComparisonResult'
    }
    foreach ($file in $resultStates) {
        # The service may report more result files than were asked for: save only the requested type/format pairs.
        if ($ResultRequests -and -not @($ResultRequests | Where-Object { [string]$_.type -ieq [string]$file.type -and [string]$_.format -ieq [string]$file.format }).Count) {
            & $LogFn "Result not saved (not requested): type=$($file.type), format=$($file.format)"
            continue
        }
        $state = [string]$file.status
        if ($state -ne 'completed' -or -not $file.fileId) { & $LogFn "Result not downloaded: type=$($file.type), format=$($file.format), status=$state, error=$($file.errorDescription)"; continue }
        $typePart = ConvertTo-SafeFileName ([string]$file.type) 'result'; $formatPart = [string]$file.format
        $target = Get-CollisionSafePath -Folder $folder -FileName "$baseName`_$typePart.$formatPart"
        Invoke-LiteraDownload -Client $Client -Url "$BaseUrl/compare/storage/files/$($file.fileId)/download" -SaveAsPath $target -CancelCheck $CancelCheck
        Test-LiteraResultFile -Path $target
        $summary = if ($typePart -eq 'ChangeList' -and $formatPart -eq 'json') { Export-LiteraChangeListSummary -JsonPath $target -OutputFolder $folder -BaseName "$baseName`_$typePart" } else { $null }
        $savedFiles.Add([pscustomobject]@{ Type = $file.type; Format = $file.format; FileId = $file.fileId; Path = $target; Bytes = (Get-Item -LiteralPath $target).Length; ChangeListSummary = $summary })
        & $LogFn "Saved result: $target"
    }
    if ($savedFiles.Count -eq 0) { throw 'Comparison completed but no result file could be downloaded. See the activity log for per-result statuses.' }

    # Optional: remove the server copies, but only for results that were downloaded AND verified above (a failed
    # download throws before this point, and results that never completed are not touched).
    $deletedResultIds = New-Object System.Collections.Generic.List[string]
    if ($DeleteResultFiles) {
        foreach ($savedFile in $savedFiles) {
            try {
                $deleteCode = Invoke-LiteraDelete -Client $Client -Url "$BaseUrl/compare/storage/files/$([System.Uri]::EscapeDataString([string]$savedFile.FileId))"
                $deletedResultIds.Add([string]$savedFile.FileId)
                & $LogFn "Deleted server copy of result file $($savedFile.FileId) (HTTP $deleteCode)."
            } catch { & $LogFn "Could not delete server copy of result file $($savedFile.FileId): $($_.Exception.Message)" }
        }
    }
    $manifestPath = $null; $zipPath = $null
    if (-not $FlatOutput) {
    $manifestPath = Join-Path $folder 'manifest.json'
    $manifest = [ordered]@{ generatedAt=(Get-Date).ToUniversalTime().ToString('o'); comparisonId=$Status.id; comparisonType=$Status.type; traceId=$Status.traceId; createdAt=$Status.createdAt; completedAt=$Status.completedAt; expiresAt=$Status.expireAt; original=[ordered]@{path=$OriginalPath;name=[System.IO.Path]::GetFileName($OriginalPath)}; modified=[ordered]@{path=$ModifiedPath;name=[System.IO.Path]::GetFileName($ModifiedPath)}; requestedResultName=$ResultName; resultStates=$resultStates; downloadedFiles=@($savedFiles | ForEach-Object { [ordered]@{type=$_.Type;format=$_.Format;fileId=$_.FileId;file=[System.IO.Path]::GetFileName($_.Path);bytes=$_.Bytes;sha256=(Get-FileHash -LiteralPath $_.Path -Algorithm SHA256).Hash;changeListSummary=if($_.ChangeListSummary){[ordered]@{html=[System.IO.Path]::GetFileName($_.ChangeListSummary.Html);csv=[System.IO.Path]::GetFileName($_.ChangeListSummary.Csv)}}else{$null}} }) }
    $manifest['deleteResultFilesRequested'] = [bool]$DeleteResultFiles
    $manifest['serverResultFilesDeleted'] = @($deletedResultIds.ToArray())
    $manifest | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $manifestPath -Encoding UTF8
    if ($CreateZip) { try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue; $zipPath = Get-CollisionSafePath -Folder (Split-Path -Parent $folder) -FileName "$(Split-Path -Leaf $folder).zip"; [System.IO.Compression.ZipFile]::CreateFromDirectory($folder, $zipPath); & $LogFn "Created output package: $zipPath" } catch { & $LogFn "Could not create output ZIP: $($_.Exception.Message)" } }
    }
    Set-LiteraJobState -Id ([string]$Status.id) -State 'Downloaded' -Folder $folder
    return [pscustomobject]@{ Folder = $folder; ManifestPath = $manifestPath; ZipPath = $zipPath; Files = @($savedFiles.ToArray()); DeletedResultFileIds = @($deletedResultIds.ToArray()); ExpiresAt = $Status.expireAt }
}

function Get-LiteraResultRequests {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'ResultName', Justification = 'Used inside the $addRequest script block, which the analyzer cannot see into.')]
    param($TypeDef, [string]$PrimaryType, [string]$PrimaryFormat, [string]$ResultName, [string]$Preset = 'Single result', [string]$AdditionalOutputs = '')
    $requests = New-Object System.Collections.Generic.List[object]
    $addRequest = {
        param([string]$type, [string]$format)
        # Accept any casing from the UI / CSV, but always send the documented spelling.
        $requestedType = ([string]$type).Trim(); $requestedFormat = ([string]$format).Trim()
        $canonicalType = $TypeDef.ResultOptions.Keys | Where-Object { $_ -ieq $requestedType } | Select-Object -First 1
        if (-not $canonicalType) { throw "Output type '$requestedType' is not supported for $($TypeDef.Key). Supported: $(@($TypeDef.ResultOptions.Keys) -join ', ')." }
        $canonicalFormat = $TypeDef.ResultOptions[$canonicalType] | Where-Object { $_ -ieq $requestedFormat } | Select-Object -First 1
        if (-not $canonicalFormat) { throw "Output '$canonicalType.$requestedFormat' is not supported for $($TypeDef.Key). Supported formats: $(@($TypeDef.ResultOptions[$canonicalType]) -join ', ')." }
        if (-not (@($requests | Where-Object { $_.type -eq $canonicalType -and $_.format -eq $canonicalFormat }).Count)) {
            $request = [ordered]@{ type = $canonicalType; format = $canonicalFormat }
            $apiName = Get-LiteraResultApiName -ResultName $ResultName -Format $canonicalFormat
            if ($apiName) { $request.name = $apiName }
            $requests.Add([pscustomobject]$request)
        }
    }
    & $addRequest $PrimaryType $PrimaryFormat
    switch ($Preset) {
        'Review package' {
            if ($TypeDef.Key -eq 'Documents (Word)') { & $addRequest 'Redline' 'docx'; & $addRequest 'Redline' 'pdf'; & $addRequest 'ChangeList' 'json' }
            elseif ($TypeDef.Key -eq 'Presentations - Inline') { & $addRequest 'Redline' 'pptx'; & $addRequest 'Redline' 'pdf'; & $addRequest 'ChangeList' 'json' }
        }
        'Audit package' {
            if ($TypeDef.Key -eq 'Documents (Word)') { & $addRequest 'Redline' 'docx'; & $addRequest 'Redline' 'pdf'; & $addRequest 'RedlineWithTrackedChanges' 'docx'; & $addRequest 'RedlinePages' 'pdf'; & $addRequest 'ChangeList' 'json' }
            elseif ($TypeDef.Key -eq 'Presentations - Inline') { & $addRequest 'Redline' 'pptx'; & $addRequest 'Redline' 'pdf'; & $addRequest 'ChangeList' 'json' }
        }
    }
    # "Single result" means exactly the chosen type and format: nothing else is requested, whatever the extra-outputs box holds.
    if ($Preset -eq 'Single result' -or [string]::IsNullOrWhiteSpace($Preset)) { $AdditionalOutputs = '' }
    foreach ($spec in @($AdditionalOutputs -split '[,;\r\n]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
        $parts = $spec -split '\.', 2
        if ($parts.Count -ne 2) { throw "Additional output '$spec' must be in type.format form, such as ChangeList.json." }
        & $addRequest $parts[0].Trim() $parts[1].Trim()
    }
    # Every result needs its OWN name.  When two requests carry the same name (Redline.pdf and RedlinePages.pdf would both be
    # "ComparisonResult.pdf", Redline.docx and RedlineWithTrackedChanges.docx both "ComparisonResult.docx") the service can hand
    # the same stored file back for both - a plain redline then comes back with track changes, and "redline pages only" returns
    # the full redline.  Results that share a name get the result type added to it.
    $nameCounts = @{}
    foreach ($request in $requests) { if ($request.PSObject.Properties['name']) { $nameCounts[([string]$request.name).ToLowerInvariant()] = 1 + [int]$nameCounts[([string]$request.name).ToLowerInvariant()] } }
    foreach ($request in $requests) {
        if ($request.PSObject.Properties['name'] -and $nameCounts[([string]$request.name).ToLowerInvariant()] -gt 1) {
            $request.name = Get-LiteraResultApiName -ResultName "$ResultName $($request.type)" -Format ([string]$request.format)
        }
    }
    return @($requests.ToArray())
}

# ----------------------------------------------------------------------------
# UI-friendly sleep: pumps Windows messages while waiting so the form stays
# responsive during long polling loops (plain Start-Sleep would freeze the UI
# since this app has no background runspace).
# ----------------------------------------------------------------------------

function Update-UiNow {
    # Lets the WPF window repaint and handle input while a long operation runs; does nothing in headless (-Serve) mode.
    if ($global:window) { try { $global:window.Dispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::Background) } catch { } }
}

function Wait-UiDelay {
    param([int]$Seconds, [scriptblock]$CancelCheck = { $false })
    $end = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $end) {
        Update-UiNow
        Start-Sleep -Milliseconds 150
        if (& $CancelCheck) { return }
    }
}

function Test-LiteraTerminalError {
    # True when the service itself finished the comparison unsuccessfully - as opposed to Stop, a time-out or a network problem,
    # where the comparison may still be running and its uploaded files must be kept.
    param([string]$Message)
    return ($Message -like 'Comparison failed:*') -or ($Message -like 'Unexpected comparison status*')
}

function Get-LiteraPrimaryFile {
    # The saved file the user asked for (type + format), or the first saved file when that one was not saved.
    param($Package, [string]$PrimaryType, [string]$PrimaryFormat)
    $files = @($Package.Files)
    $target = $files | Where-Object { [string]$_.Type -ieq $PrimaryType -and [string]$_.Format -ieq $PrimaryFormat } | Select-Object -First 1
    if ($target) { return $target }
    return ($files | Select-Object -First 1)
}

function Open-LiteraPath {
    # Opens a file with the application Windows associates with it.
    param([string]$Path, [scriptblock]$LogFn = { })
    try {
        Start-Process -FilePath $Path | Out-Null
        & $LogFn "Opened $Path"
    } catch {
        & $LogFn "Could not open ${Path}: $($_.Exception.Message)"
    }
}

function Show-LiteraInFolder {
    # An Explorer window with the file selected (or the folder itself).
    param([string]$Path)
    if (-not $Path) { return }
    try {
        if (Test-Path -LiteralPath $Path -PathType Leaf) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $Path) | Out-Null }
        elseif (Test-Path -LiteralPath $Path -PathType Container) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $Path) | Out-Null }
    } catch { Write-LiteraLog "Could not open Explorer for ${Path}: $($_.Exception.Message)" 'WARN' }
}

function Open-LiteraSavedResult {
    # Opens the requested result (or, failing that, the first saved file) in its default application.
    param($Package, [string]$PrimaryType, [string]$PrimaryFormat, [scriptblock]$LogFn = { })
    $target = Get-LiteraPrimaryFile -Package $Package -PrimaryType $PrimaryType -PrimaryFormat $PrimaryFormat
    if ($target) { Open-LiteraPath -Path ([string]$target.Path) -LogFn $LogFn }
}

function Get-LiteraFileProtection {
    # 'EncryptedOffice' - an Office Open XML file that needs a password to open (stored as an OLE container instead of a ZIP);
    # 'EncryptedPdf'    - a PDF with an /Encrypt entry (it may only be restricted, not locked);  $null - neither / unknown.
    param([string]$Path)
    try {
        $extension = [System.IO.Path]::GetExtension($Path).TrimStart('.').ToLowerInvariant()
        $stream = [System.IO.File]::OpenRead($Path)
        try {
            if (@('docx', 'docm', 'dotx', 'dotm', 'xlsx', 'pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm') -contains $extension) {
                $head = New-Object byte[] 4
                [void]$stream.Read($head, 0, 4)
                if ($head[0] -eq 0xD0 -and $head[1] -eq 0xCF -and $head[2] -eq 0x11 -and $head[3] -eq 0xE0) { return 'EncryptedOffice' }
            } elseif ($extension -eq 'pdf') {
                $first = New-Object byte[] ([int][Math]::Min(2048, $stream.Length))
                [void]$stream.Read($first, 0, $first.Length)
                $tailLength = [int][Math]::Min(4096, $stream.Length)
                [void]$stream.Seek(-$tailLength, [System.IO.SeekOrigin]::End)
                $tail = New-Object byte[] $tailLength
                [void]$stream.Read($tail, 0, $tailLength)
                $sample = [System.Text.Encoding]::GetEncoding(28591).GetString($first) + [System.Text.Encoding]::GetEncoding(28591).GetString($tail)
                if ($sample -match '/Encrypt\b') { return 'EncryptedPdf' }
            }
        } finally { $stream.Dispose() }
    } catch { }
    return $null
}

function Invoke-LiteraComparisonRun {
    # One comparison from upload to downloaded package.  Shared by the comparison tabs and the Collection Runner.
    # The uploaded source files are deleted only when the comparison really finished (never after Stop or a time-out).
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'OriginalPassword', Justification = 'Document-open passwords are typed per run and sent in the JSON request body; they are never stored.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'ModifiedPassword', Justification = 'Document-open passwords are typed per run and sent in the JSON request body; they are never stored.')]
    param($Client, [string]$BaseUrl, $TypeDef, [string]$OriginalPath, [string]$ModifiedPath, $ResultRequests, [string]$ResultType, [string]$ResultFormat, [string]$ResultName,
          [string]$OutputRoot, [string]$FolderTemplate, [bool]$CreateZip = $true, [bool]$DeleteResultFiles = $false, [bool]$CleanupUploadedFiles = $false, [bool]$FlatOutput = $false, [bool]$OpenAfterSave = $false,
          [string]$OriginalReportName, [string]$ModifiedReportName, [string]$OriginalPassword, [string]$ModifiedPassword, [string]$SettingsOverrideJson, [string]$ExtraJson,
          [scriptblock]$LogFn = { }, [scriptblock]$CancelCheck = { $false }, [scriptblock]$StatusFn = { }, [scriptblock]$ProgressFn = $null)
    $global:LiteraRun.LastCreated = $null
    $created = $null
    $finished = $false
    try {
        & $StatusFn 'Uploading files and starting comparison…'
        Update-UiNow
        $created = Start-LiteraComparison -Client $Client -BaseUrl $BaseUrl -TypeDef $TypeDef -OriginalPath $OriginalPath -ModifiedPath $ModifiedPath -ResultType $ResultType -ResultFormat $ResultFormat -ResultName $ResultName -ResultRequests $ResultRequests -LogFn $LogFn -CancelCheck $CancelCheck -OriginalReportName $OriginalReportName -ModifiedReportName $ModifiedReportName -OriginalPassword $OriginalPassword -ModifiedPassword $ModifiedPassword -SettingsOverrideJson $SettingsOverrideJson -ExtraJson $ExtraJson -CleanupUploadedFiles $CleanupUploadedFiles
        $global:LiteraRun.LastCreated = $created
        $script:RunnerVars['lastComparisonId'] = [string]$created.id
        & $StatusFn 'Processing comparison…'
        Update-UiNow
        try {
            $status = Wait-LiteraComparison -Client $Client -StatusUrl "$BaseUrl$([string]::Format($TypeDef.StatusPath, $created.id))" -LogFn $LogFn -ProgressFn $ProgressFn -CancelCheck $CancelCheck
        } catch {
            if (Test-LiteraTerminalError $_.Exception.Message) { $finished = $true }
            throw
        }
        $finished = $true
        & $StatusFn 'Downloading output package…'
        Update-UiNow
        $package = Save-LiteraComparisonOutputs -Client $Client -BaseUrl $BaseUrl -Status $status -OutputRoot $OutputRoot -FolderTemplate $FolderTemplate -ComparisonType $TypeDef.Key -OriginalPath $OriginalPath -ModifiedPath $ModifiedPath -ResultName $ResultName -LogFn $LogFn -CancelCheck $CancelCheck -CreateZip $CreateZip -ResultRequests $ResultRequests -FlatOutput $FlatOutput -DeleteResultFiles $DeleteResultFiles
        if ($OpenAfterSave) { Open-LiteraSavedResult -Package $package -PrimaryType $ResultType -PrimaryFormat $ResultFormat -LogFn $LogFn }
        return [pscustomobject]@{ Created = $created; Status = $status; Package = $package }
    } finally {
        if ($created -and $finished -and $CleanupUploadedFiles) { Remove-LiteraUploadedFiles -Client $Client -BaseUrl $BaseUrl -FileIds $created.UploadedSourceFileIds -LogFn $LogFn }
    }
}

# ----------------------------------------------------------------------------
# Shared comparison workflow (used by every tab AND the Collection Runner, so
# there is exactly one place that knows how to talk to the Compare API).
# ----------------------------------------------------------------------------

function Start-LiteraComparison {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'OriginalPassword', Justification = 'Document-open passwords are typed per run and sent in the JSON request body; they are never stored.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'ModifiedPassword', Justification = 'Document-open passwords are typed per run and sent in the JSON request body; they are never stored.')]
    param($Client, [string]$BaseUrl, $TypeDef, [string]$OriginalPath, [string]$ModifiedPath,
          [string]$ResultType, [string]$ResultFormat, [string]$ResultName, [scriptblock]$LogFn,
          [string]$OriginalReportName, [string]$ModifiedReportName, [string]$OriginalPassword,
          [string]$ModifiedPassword, [string]$SettingsOverrideJson, [string]$ExtraJson,
          [scriptblock]$CancelCheck = { $false }, [bool]$CleanupUploadedFiles = $false, $ResultRequests = $null)

    # Validate both files before uploading anything (docs: supported formats, non-empty, max 150 MB).
    Assert-LiteraInputFile -Path $OriginalPath -AllowedExtensions $TypeDef.InputExtensions -Label 'Original file'
    Assert-LiteraInputFile -Path $ModifiedPath -AllowedExtensions $TypeDef.InputExtensions -Label 'Modified file'
    foreach ($check in @(@{ Label = 'Original file'; Path = $OriginalPath; Password = $OriginalPassword }, @{ Label = 'Modified file'; Path = $ModifiedPath; Password = $ModifiedPassword })) {
        $protection = Get-LiteraFileProtection -Path $check.Path
        if ($protection -eq 'EncryptedOffice' -and -not $check.Password) {
            throw "$($check.Label) '$([System.IO.Path]::GetFileName($check.Path))' is password-protected. Enter its password under Request options (Original password / Modified password) and run again."
        }
        if ($protection -eq 'EncryptedPdf' -and -not $check.Password) { & $LogFn "Note: $($check.Label) '$([System.IO.Path]::GetFileName($check.Path))' is an encrypted PDF. If Litera reports a password error, enter its password under Request options." }
    }

    & $LogFn "Uploading original: $OriginalPath"
    $originalUpload = Invoke-LiteraUpload -Client $Client -Url "$BaseUrl/compare/storage/files" -FilePath $OriginalPath -CancelCheck $CancelCheck
    & $LogFn "Original uploaded -> fileId=$($originalUpload.id)"

    & $LogFn "Uploading modified: $ModifiedPath"
    try { $modifiedUpload = Invoke-LiteraUpload -Client $Client -Url "$BaseUrl/compare/storage/files" -FilePath $ModifiedPath -CancelCheck $CancelCheck }
    catch {
        if ($CleanupUploadedFiles) { Remove-LiteraUploadedFiles -Client $Client -BaseUrl $BaseUrl -FileIds @($originalUpload.id) -LogFn $LogFn }
        throw
    }
    & $LogFn "Modified uploaded -> fileId=$($modifiedUpload.id)"

    $original = [ordered]@{ fileId = $originalUpload.id }
    $modified = [ordered]@{ fileId = $modifiedUpload.id }
    if ($OriginalReportName) { $original.reportName = $OriginalReportName }
    if ($ModifiedReportName) { $modified.reportName = $ModifiedReportName }
    if ($OriginalPassword) { $original.passwordOpen = $OriginalPassword }
    if ($ModifiedPassword) { $modified.passwordOpen = $ModifiedPassword }
    if (-not $ResultRequests) { $ResultRequests = Get-LiteraResultRequests -TypeDef $TypeDef -PrimaryType $ResultType -PrimaryFormat $ResultFormat -ResultName $ResultName }
    $bodyObj = [ordered]@{
        original    = $original
        modified    = $modified
        resultFiles = @($ResultRequests)
    }
    if ($SettingsOverrideJson -and $SettingsOverrideJson.Trim() -and $SettingsOverrideJson.Trim() -ne '{}') {
        try { $parsedSettings = $SettingsOverrideJson | ConvertFrom-Json } catch { throw "settingsOverride is not valid JSON: $($_.Exception.Message)" }
        if ($parsedSettings -isnot [System.Management.Automation.PSCustomObject]) { throw 'settingsOverride must be a JSON object, for example {"Comparison_InsertionsShow": true}.' }
        foreach ($warning in @(Test-LiteraSettingsOverride -TypeKey $TypeDef.Key -Settings $parsedSettings)) { & $LogFn "WARNING: $warning" }
        $bodyObj.settingsOverride = $parsedSettings
    }
    if ($ExtraJson -and $ExtraJson.Trim() -and $ExtraJson.Trim() -ne '{}') {
        try {
            $extra = $ExtraJson | ConvertFrom-Json
            foreach ($property in $extra.PSObject.Properties) { $bodyObj[$property.Name] = $property.Value }
        } catch { throw "Other top-level JSON is not valid JSON: $($_.Exception.Message)" }
    }
    & $LogFn "Request options: original password supplied=$([bool]$OriginalPassword); modified password supplied=$([bool]$ModifiedPassword); outputs=$(@($ResultRequests).Count)"
    $json = $bodyObj | ConvertTo-Json -Depth 6
    & $LogFn "POST $($TypeDef.CreatePath)"
    try { $created = Invoke-LiteraPostJson -Client $Client -Url "$BaseUrl$($TypeDef.CreatePath)" -JsonBody $json -CancelCheck $CancelCheck }
    catch {
        if ($CleanupUploadedFiles) { Remove-LiteraUploadedFiles -Client $Client -BaseUrl $BaseUrl -FileIds @($originalUpload.id, $modifiedUpload.id) -LogFn $LogFn }
        throw
    }
    $created | Add-Member -NotePropertyName UploadedSourceFileIds -NotePropertyValue @([string]$originalUpload.id, [string]$modifiedUpload.id) -Force
    & $LogFn "Comparison created -> id=$($created.id), status=$($created.status)"
    Add-LiteraJob -Id ([string]$created.id) -TypeKey $TypeDef.Key -StatusUrl "$BaseUrl$([string]::Format($TypeDef.StatusPath, $created.id))" -OriginalName ([System.IO.Path]::GetFileName($OriginalPath)) -ModifiedName ([System.IO.Path]::GetFileName($ModifiedPath)) -ResultName $ResultName -SourceFileIds @([string]$originalUpload.id, [string]$modifiedUpload.id)
    return $created
}

function Resolve-LiteraComparisonStatus {
    # Returns 'Pending' or 'Completed'; throws when the comparison failed or reports an unknown status.
    # A comparison is only finished when its status is Completed AND no result file is still Processing.
    param($Status)
    $overall = [string]$Status.status
    $pendingResults = @(@($Status.resultFiles) | Where-Object { $_ -and [string]$_.status -eq 'Processing' })
    if ($overall -eq 'Failed') {
        Set-LiteraJobState -Id ([string]$Status.id) -State 'Failed' -ErrorText ([string]$Status.error)
        throw (Format-LiteraComparisonFailure -Status $Status)
    }
    if ($overall -eq 'Completed' -and $pendingResults.Count -eq 0) { return 'Completed' }
    if ($overall -notin @('Processing', 'Completed')) { throw "Unexpected comparison status '$overall' (comparison id=$($Status.id), traceId=$($Status.traceId))." }
    return 'Pending'
}

function Wait-LiteraComparison {
    # Docs: poll every 10 s and never faster than every 5 s; the server aborts a comparison after 15 minutes.
    param($Client, [string]$StatusUrl, [scriptblock]$LogFn, [scriptblock]$ProgressFn = $null,
          [int]$PollSeconds = 10, [int]$TimeoutSeconds = 960, [scriptblock]$CancelCheck = { $false })

    $pollInterval = [Math]::Max(5, $PollSeconds)
    $comparisonId = ($StatusUrl.TrimEnd('/') -split '/')[-1]
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $status = Invoke-LiteraGet -Client $Client -Url $StatusUrl -CancelCheck $CancelCheck
    while ($true) {
        if ((Resolve-LiteraComparisonStatus -Status $status) -eq 'Completed') { return $status }
        if ($stopwatch.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
            throw "Timed out after $TimeoutSeconds seconds (status=$($status.status)). The comparison may still finish on the server - comparison id=$comparisonId, traceId=$($status.traceId). Finish it later with a 'Resume: Download comparison by ID' row in the Collection Runner."
        }
        if ($ProgressFn) { & $ProgressFn ([int]$stopwatch.Elapsed.TotalSeconds) }
        Wait-UiDelay -Seconds $pollInterval -CancelCheck $CancelCheck
        if (& $CancelCheck) { throw 'Cancelled by user.' }
        $status = Invoke-LiteraGet -Client $Client -Url $StatusUrl -CancelCheck $CancelCheck
        & $LogFn "Poll: status=$($status.status); result files processing=$(@(@($status.resultFiles) | Where-Object { $_ -and [string]$_.status -eq 'Processing' }).Count)"
    }
}

function Resume-LiteraComparison {
    # Finishes a comparison that is already on the server: finds which endpoint owns the ID, waits for it, then
    # downloads every result.  The status response carries the result file list, so only the ID is required;
    # the local run history (when it has the ID) just supplies the original names and the result name.
    param($Client, [string]$BaseUrl, [string]$ComparisonId, [string]$OutputRoot,
          [string]$FolderTemplate = '{date}\{comparisonType}\{originalName}_vs_{modifiedName}',
          [scriptblock]$LogFn = { }, [scriptblock]$ProgressFn = $null, [scriptblock]$CancelCheck = { $false },
          [bool]$DeleteResultFiles = $false, [bool]$CleanupUploadedFiles = $false, [bool]$CreateZip = $false, [bool]$FlatOutput = $false, [bool]$OpenAfterSave = $false)
    $id = ([string]$ComparisonId).Trim()
    if (-not $id) { throw 'A comparison ID is required.' }
    if (-not $OutputRoot -or -not (Test-Path -LiteralPath $OutputRoot -PathType Container)) { throw 'Choose an output folder first - resumed results are saved there.' }
    $job = Get-LiteraJob -Id $id

    # The history names the endpoint; without it, probe each one (an endpoint that does not own the ID answers 404).
    $candidates = @($RunnerComparisonTypes)
    if ($job) {
        $known = $candidates | Where-Object { $_.Key -eq [string]$job.type } | Select-Object -First 1
        if ($known) { $candidates = @($known) + @($candidates | Where-Object { $_.Key -ne $known.Key }) }
    }
    $typeDef = $null; $statusUrl = $null; $probe = $null
    foreach ($candidate in $candidates) {
        $url = "$BaseUrl$([string]::Format($candidate.StatusPath, [System.Uri]::EscapeDataString($id)))"
        try { $probe = Invoke-LiteraGet -Client $Client -Url $url -CancelCheck $CancelCheck; $typeDef = $candidate; $statusUrl = $url; break }
        catch {
            if ($_.Exception.Message -notmatch ' 404 ') { throw }
            & $LogFn "Comparison $id is not a '$($candidate.Key)' comparison (404)."
        }
    }
    if (-not $typeDef) {
        $when = if ($job) { " (this tool submitted it at $($job.createdAt))" } else { '' }
        throw "Comparison '$id' was not found on any comparison endpoint$when. Comparisons and their results expire about two days after creation, so it has most likely expired."
    }
    & $LogFn "Resuming $($typeDef.Key) comparison $id (current status: $($probe.status))."
    $status = Wait-LiteraComparison -Client $Client -StatusUrl $statusUrl -LogFn $LogFn -ProgressFn $ProgressFn -CancelCheck $CancelCheck
    $originalName = if ($status.original.fileName) { [string]$status.original.fileName } elseif ($job) { [string]$job.originalName } else { 'original' }
    $modifiedName = if ($status.modified.fileName) { [string]$status.modified.fileName } elseif ($job) { [string]$job.modifiedName } else { 'modified' }
    $resultName = if ($job -and $job.resultName) { [string]$job.resultName } else { 'ComparisonResult' }
    $package = Save-LiteraComparisonOutputs -Client $Client -BaseUrl $BaseUrl -Status $status -OutputRoot $OutputRoot -FolderTemplate $FolderTemplate -ComparisonType $typeDef.Key -OriginalPath $originalName -ModifiedPath $modifiedName -ResultName $resultName -LogFn $LogFn -CancelCheck $CancelCheck -CreateZip $CreateZip -DeleteResultFiles $DeleteResultFiles -FlatOutput $FlatOutput
    if ($OpenAfterSave) { Open-LiteraSavedResult -Package $package -PrimaryType '' -PrimaryFormat '' -LogFn $LogFn }
    if ($CleanupUploadedFiles -and $job -and $job.sourceFileIds) { Remove-LiteraUploadedFiles -Client $Client -BaseUrl $BaseUrl -FileIds @($job.sourceFileIds) -LogFn $LogFn }
    return $package
}

# ----------------------------------------------------------------------------
# Minimal hand-rolled YAML reader, just enough for OpenAPI specs written in
# plain block style (mappings / sequences / scalars / "key: |" block text).
# NOT a general YAML parser: flow style ({a: 1}, [1,2,3]) and anchors/aliases
# (&foo, *foo) are not supported and will be skipped or misread. Good enough
# for specs like Litera's, which use block style throughout.
# ----------------------------------------------------------------------------

function ConvertFrom-YamlScalar {
    param([string]$Raw)
    $trimmed = $Raw.Trim()
    if ($trimmed -eq '') { return $null }
    if ($trimmed -eq 'null' -or $trimmed -eq '~') { return $null }
    if ($trimmed -eq 'true') { return $true }
    if ($trimmed -eq 'false') { return $false }
    if ($trimmed -match '^-?\d+$') { return [int64]$trimmed }
    if ($trimmed -match '^-?\d+\.\d+$') { return [double]$trimmed }
    if ($trimmed.StartsWith('"') -and $trimmed.EndsWith('"') -and $trimmed.Length -ge 2) {
        return $trimmed.Substring(1, $trimmed.Length - 2).Replace('\"', '"')
    }
    if ($trimmed.StartsWith("'") -and $trimmed.EndsWith("'") -and $trimmed.Length -ge 2) {
        return $trimmed.Substring(1, $trimmed.Length - 2).Replace("''", "'")
    }
    return $trimmed
}

function ConvertFrom-YamlMapping {
    param([object[]]$Lines, [ref]$Pos, [int]$Indent)
    $result = [ordered]@{}
    while ($Pos.Value -lt $Lines.Count -and $Lines[$Pos.Value].Indent -eq $Indent -and -not $Lines[$Pos.Value].Content.StartsWith('-')) {
        $content = $Lines[$Pos.Value].Content
        $keyMatch = [regex]::Match($content, '^("(?:[^"\\]|\\.)*"|[^:]+):\s*(.*)$')
        if (-not $keyMatch.Success) { $Pos.Value++; continue }
        $key = $keyMatch.Groups[1].Value.Trim().Trim('"').Trim("'")
        $valueRaw = $keyMatch.Groups[2].Value
        $Pos.Value++

        if ($valueRaw -match '^[|>][-+]?\d*\s*$') {
            $blockLines = @()
            $blockIndent = -1
            while ($Pos.Value -lt $Lines.Count -and $Lines[$Pos.Value].Indent -gt $Indent) {
                if ($blockIndent -lt 0) { $blockIndent = $Lines[$Pos.Value].Indent }
                $pad = [Math]::Max(0, $Lines[$Pos.Value].Indent - $blockIndent)
                $blockLines += (' ' * $pad) + $Lines[$Pos.Value].Content
                $Pos.Value++
            }
            $result[$key] = ($blockLines -join "`n")
        }
        elseif ($valueRaw -eq '') {
            if ($Pos.Value -lt $Lines.Count -and $Lines[$Pos.Value].Indent -gt $Indent) {
                $result[$key] = ConvertFrom-YamlBlock -Lines $Lines -Pos $Pos -MinIndent ($Indent + 1)
            } else {
                $result[$key] = $null
            }
        }
        else {
            $result[$key] = ConvertFrom-YamlScalar $valueRaw
        }
    }
    return [pscustomobject]$result
}

function ConvertFrom-YamlSequence {
    param([object[]]$Lines, [ref]$Pos, [int]$Indent)
    $result = @()
    while ($Pos.Value -lt $Lines.Count -and $Lines[$Pos.Value].Indent -eq $Indent -and $Lines[$Pos.Value].Content.StartsWith('-')) {
        $content = $Lines[$Pos.Value].Content.Substring(1).TrimStart(' ')
        if ($content -eq '') {
            $Pos.Value++
            $result += , (ConvertFrom-YamlBlock -Lines $Lines -Pos $Pos -MinIndent ($Indent + 1))
        }
        elseif ($content -match '^("(?:[^"\\]|\\.)*"|[^:]+):\s*(.*)$') {
            # "- key: value" style item -> synthesize a mapping starting at a virtual deeper indent
            $syntheticIndent = $Indent + 2
            $subLines = New-Object System.Collections.Generic.List[object]
            $subLines.Add([pscustomobject]@{ Indent = $syntheticIndent; Content = $content })
            $Pos.Value++
            while ($Pos.Value -lt $Lines.Count -and $Lines[$Pos.Value].Indent -gt $Indent -and
                   -not ($Lines[$Pos.Value].Indent -eq $Indent -and $Lines[$Pos.Value].Content.StartsWith('-'))) {
                $subLines.Add($Lines[$Pos.Value])
                $Pos.Value++
            }
            $subPos = [ref]0
            $result += , (ConvertFrom-YamlMapping -Lines $subLines.ToArray() -Pos $subPos -Indent $syntheticIndent)
        }
        else {
            $result += , (ConvertFrom-YamlScalar $content)
            $Pos.Value++
        }
    }
    return , $result
}

function ConvertFrom-YamlBlock {
    param([object[]]$Lines, [ref]$Pos, [int]$MinIndent)
    if ($Pos.Value -ge $Lines.Count) { return $null }
    $firstIndent = $Lines[$Pos.Value].Indent
    if ($firstIndent -lt $MinIndent) { return $null }
    if ($Lines[$Pos.Value].Content.StartsWith('-')) {
        return ConvertFrom-YamlSequence -Lines $Lines -Pos $Pos -Indent $firstIndent
    } else {
        return ConvertFrom-YamlMapping -Lines $Lines -Pos $Pos -Indent $firstIndent
    }
}

function ConvertFrom-SimpleYaml {
    param([string[]]$RawLines)
    $filtered = New-Object System.Collections.Generic.List[object]
    foreach ($line in $RawLines) {
        if ($line -match '^\s*#') { continue }
        if ($line.Trim() -eq '') { continue }
        if ($line.Trim() -eq '---' -or $line.Trim() -eq '...') { continue }
        $indent = $line.Length - $line.TrimStart(' ').Length
        $content = $line.TrimStart(' ')
        $filtered.Add([pscustomobject]@{ Indent = $indent; Content = $content })
    }
    $pos = [ref]0
    return ConvertFrom-YamlBlock -Lines $filtered.ToArray() -Pos $pos -MinIndent 0
}

function Import-OpenApiSpecFile {
    param([string]$FilePath)
    $raw = Get-Content -LiteralPath $FilePath -Raw
    $extension = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
    if ($extension -eq '.json') {
        return $raw | ConvertFrom-Json
    } else {
        $lines = $raw -split "`r?`n"
        return ConvertFrom-SimpleYaml -RawLines $lines
    }
}

# ----------------------------------------------------------------------------
# Comparison type definitions (mirrors the OpenAPI spec)
#   CreatePath / StatusPath -> endpoints for that comparison type
#   InputFilter             -> Open File dialog filter
#   ResultOptions           -> allowed resultFile type -> allowed formats
# ----------------------------------------------------------------------------

# Supported input extensions per the API docs (Create ... comparison > Supported Formats).
$DocExtensions = @('doc','docx','docm','dot','dotx','dotm','rtf','txt','pdf')
$PptExtensions = @('ppt','pps','pot','pptx','pptm','ppsx','ppsm','potx','potm')
$XlsExtensions = @('xls','xlsx')

function New-FileDialogFilter {
    param([string]$Description, [string[]]$Extensions)
    $patterns = ($Extensions | ForEach-Object { "*.$_" }) -join ';'
    return "$Description ($patterns)|$patterns|All files (*.*)|*.*"
}

$DocFilter = New-FileDialogFilter -Description 'Word / PDF files' -Extensions $DocExtensions
$PptFilter = New-FileDialogFilter -Description 'PowerPoint files' -Extensions $PptExtensions
$XlsFilter = New-FileDialogFilter -Description 'Excel files' -Extensions $XlsExtensions

$ComparisonTypes = @(
    [ordered]@{
        Key           = 'Documents (Word)'
        CreatePath    = '/compare/comparison/documents/comparisons'
        StatusPath    = '/compare/comparison/documents/comparisons/{0}'
        InputFilter   = $DocFilter
        InputExtensions = $DocExtensions
        ResultOptions = [ordered]@{
            'Redline'                   = @('doc','docx','docm','rtf','pdf','html')
            'RedlineWithTrackedChanges' = @('doc','docx')
            'RedlinePages'               = @('pdf')
            'ChangeList'                 = @('json')
            'AiReadyRedline'             = @('md')
        }
    }
    # Note: the plain/"universal" presentations endpoint
    # (/compare/comparison/presentations/comparisons) is intentionally not
    # offered as its own tab. Per Litera's docs, that endpoint always defers
    # to whichever engine (Inline or SideBySide) is set as
    # presentationComparisonMode in Tenant Platform Settings - it is not
    # controllable per-request, so a dedicated tab for it can only ever
    # duplicate whichever of the two tabs below your tenant is locked to,
    # which is what produced the "PDF always comes back side-by-side"
    # confusion. Inline and Side by Side are the two genuinely distinct,
    # client-controllable engines, so only those two are exposed here.
    [ordered]@{
        Key           = 'Presentations - Inline'
        CreatePath    = '/compare/comparison/presentations/comparisons-inline'
        StatusPath    = '/compare/comparison/presentations/comparisons-inline/{0}'
        InputFilter   = $PptFilter
        InputExtensions = $PptExtensions
        ResultOptions = [ordered]@{
            'Redline'     = @('ppt','pptx','pptm','pdf')
            'ChangeList'  = @('json')
        }
    }
    [ordered]@{
        Key           = 'Presentations - Side by Side'
        CreatePath    = '/compare/comparison/presentations/comparisons-side-by-side'
        StatusPath    = '/compare/comparison/presentations/comparisons-side-by-side/{0}'
        InputFilter   = $PptFilter
        InputExtensions = $PptExtensions
        ResultOptions = [ordered]@{ 'Redline' = @('pdf') }
    }
    [ordered]@{
        Key           = 'Spreadsheets (Excel)'
        CreatePath    = '/compare/comparison/spreadsheets/comparisons'
        StatusPath    = '/compare/comparison/spreadsheets/comparisons/{0}'
        InputFilter   = $XlsFilter
        InputExtensions = $XlsExtensions
        ResultOptions = [ordered]@{ 'Redline' = @('xlsx') }
    }
)

# ----------------------------------------------------------------------------
# Collection Runner extras
#
# 1) RunnerComparisonTypes = the tab comparison types PLUS the plain
#    "tenant default" presentations endpoint. That endpoint has no tab of its
#    own (its engine is chosen by the tenant admin, not the caller) but it is a
#    real endpoint, so the runner can still call it.
# 2) ApiCalls = every non-comparison endpoint: file storage, info, and the
#    per-comparison status (GET .../{id}) endpoints. Each runner row for these
#    uses the "Original" cell as its input (file path / id / ids / filter) and
#    "Result name" as a file or zip name where that applies.
# 3) RunnerVars = values captured from earlier rows so later rows can use them,
#    e.g. upload -> get -> download -> delete. Use them as {{lastFileId}},
#    {{lastComparisonId}}, {{lastResultFileId}} in the input cell.
# ----------------------------------------------------------------------------

$RunnerComparisonTypes = @($ComparisonTypes) + @(
    [ordered]@{
        Key           = 'Presentations - Tenant default'
        CreatePath    = '/compare/comparison/presentations/comparisons'
        StatusPath    = '/compare/comparison/presentations/comparisons/{0}'
        InputFilter   = $PptFilter
        InputExtensions = $PptExtensions
        ResultOptions = [ordered]@{ 'Redline' = @('pdf') }
    }
)

$script:RunnerVars = @{ lastFileId = ''; lastComparisonId = ''; lastResultFileId = '' }
# Shared run state: one run at a time, and one cancel flag that every Stop button sets.
$global:LiteraRun = [pscustomobject]@{ Busy = $false; Cancel = $false; LastCreated = $null }

# Setting names and types from Appendix A of the API guide ("Comparison settings that can be overridden").
# Used only to warn about likely typos in a settingsOverride object; it never blocks a request.
$SettingsCatalog = @{}
$SettingsCatalog['Documents (Word)'] = @{
    Comparison_InsertionsShow = 'Boolean'; TextInsertionFont_Color = 'String'; TextInsertionFont_BgColor = 'String';
    TextInsertionFont_Prefix = 'String'; TextInsertionFont_Suffix = 'String'; TextInsertionFont_Bold = 'Boolean';
    TextInsertionFont_Italic = 'Boolean'; TextInsertionFont_Underline = 'Enum'; TextInsertionFont_Strikethrough = 'Enum';
    Comparison_DeletionsShow = 'Boolean'; Comparison_ReplaceDeletions = 'Boolean'; Comparison_ReplaceDeletionsChar = 'String';
    TextDeletionFont_Color = 'String'; TextDeletionFont_BgColor = 'String'; TextDeletionFont_Prefix = 'String';
    TextDeletionFont_Suffix = 'String'; TextDeletionFont_Bold = 'Boolean'; TextDeletionFont_Italic = 'Boolean';
    TextDeletionFont_Underline = 'Enum'; TextDeletionFont_Strikethrough = 'Enum'; Comparison_Moves = 'Boolean';
    Comparison_MinMoveLength = 'Integer'; TextMoveToFont_Color = 'String'; TextMoveToFont_BgColor = 'String';
    TextMoveToFont_Prefix = 'String'; TextMoveToFont_Suffix = 'String'; TextMoveToFont_Bold = 'Boolean'; TextMoveToFont_Italic = 'Boolean';
    TextMoveToFont_Underline = 'Enum'; TextMoveToFont_Strikethrough = 'Enum'; TextMoveFromFont_Color = 'String';
    TextMoveFromFont_BgColor = 'String'; TextMoveFromFont_Prefix = 'String'; TextMoveFromFont_Suffix = 'String';
    TextMoveFromFont_Bold = 'Boolean'; TextMoveFromFont_Italic = 'Boolean'; TextMoveFromFont_Underline = 'Enum';
    TextMoveFromFont_Strikethrough = 'Enum'; Comparison_CharLevel = 'Enum'; Comparison_CharLevelAdvanced = 'Boolean';
    Comparison_Images = 'Enum'; Comparison_IgnoreCase = 'Boolean'; Comparison_QuotationMarks = 'Boolean';
    Comparison_SpaceChanges = 'Boolean'; Comparison_Tabs = 'Boolean'; Comparison_Headers = 'Boolean'; Comparison_Footers = 'Boolean';
    Comparison_Tables = 'Boolean'; Comparison_Frames = 'Boolean'; Comparison_PlainText = 'Boolean';
    Comparison_IgnoreNoteNumberChanges = 'Boolean'; Formatting_FontTypefaceCompare = 'Boolean'; Formatting_FontTypefaceColor = 'String';
    Formatting_FontTypefaceBgColor = 'String'; Formatting_FontSizeCompare = 'Boolean'; Formatting_FontSizeColor = 'String';
    Formatting_FontSizeBgColor = 'String'; Formatting_FontStyleCompare = 'Boolean'; Formatting_FontStyleColor = 'String';
    Formatting_FontStyleBgColor = 'String'; Formatting_FontColorCompare = 'Boolean'; Formatting_FontColorColor = 'String';
    Formatting_FontColorBgColor = 'String'; Formatting_AlignmentCompare = 'Boolean'; Formatting_AlignmentColor = 'String';
    Formatting_AlignmentBgColor = 'String'; Formatting_SpacingCompare = 'Boolean'; Formatting_SpacingColor = 'String';
    Formatting_SpacingBgColor = 'String'; Formatting_CompareHFChanges = 'Boolean'; Formatting_CompareHFChangesColor = 'String';
    Formatting_TableCellCompare = 'Boolean'; Formatting_TableCellBgColor = 'String'; Tables_IntelligentComparison = 'Boolean';
    Tables_AutoExpandTable = 'Boolean'; Tables_InsertedColor = 'String'; Tables_DeletedColor = 'String'; Tables_MergedCellColor = 'String';
    Tables_SplitCellColor = 'String'; Tables_MoveFromColor = 'String'; Tables_MoveToColor = 'String'; Fields_ConvertToTextAll = 'Boolean';
    Fields_ConvertTocToText = 'Boolean'; Fields_ConvertNumberingToText = 'Boolean'; Fields_ConvertToText = 'String';
    Comments_CompareComments = 'Boolean'; ChangeNum_ShowChangeNumeration = 'Boolean'; ChangeNum_ChangeNumOnBefore = 'Boolean';
    ChangeNum_ChangeNumOnAfter = 'Boolean'; ChangeNum_ChangeNumApplyStyleColor = 'Enum'; ChangeNum_ChangeNumStyleColor = 'String';
    Redline_SummaryShow = 'Boolean'; Redline_DetailedShow = 'Boolean'; Redline_CountNumOfChangeWords = 'Boolean';
    Redline_SummaryShowAuthors = 'Boolean'; Redline_SummaryRedPages = 'Boolean'; Redline_DetailedRedPages = 'Boolean';
    Redline_RedPagesWithHeader = 'Boolean'; Redline_ReportsLocation = 'Enum'; Redline_TrackChangesAuthorOptions = 'Enum';
    Redline_TrackChangesAuthorName = 'String'; Redline_ChangeBar = 'Enum'; Redline_ChangeBarPosition = 'Enum';
    HeaderFooter_AddHeaderFooterInfo = 'Boolean'; HeaderFooter_HeaderPrefixOptions = 'String'; HeaderFooter_HeaderPrefix = 'String';
    HeaderFooter_FooterPrefixOptions = 'String'; HeaderFooter_FooterPrefix = 'String'; Pdf_OcrMode = 'Enum'; Pdf_CnvEngine = 'Enum';
    Pdf_ConvertWordToPdfFirst = 'Boolean';
}
$SettingsCatalog['Presentations - Inline'] = @{
    Comparison_InsertionsShow = 'Boolean'; TextInsertionFont_Color = 'String'; TextInsertionFont_NumberColor = 'String';
    TextInsertionFont_Prefix = 'String'; TextInsertionFont_Suffix = 'String'; TextInsertionFont_Bold = 'Boolean';
    TextInsertionFont_Italic = 'Boolean'; TextInsertionFont_Underline = 'Enum'; TextInsertionFont_Strikethrough = 'Enum';
    Comparison_DeletionsShow = 'Boolean'; TextDeletionFont_Color = 'String'; TextDeletionFont_NumberColor = 'String';
    TextDeletionFont_Prefix = 'String'; TextDeletionFont_Suffix = 'String'; TextDeletionFont_Bold = 'Boolean';
    TextDeletionFont_Italic = 'Boolean'; TextDeletionFont_Underline = 'Enum'; TextDeletionFont_Strikethrough = 'Enum';
    Comparison_Moves = 'Boolean'; Comparison_MinMoveLength = 'Integer'; TextMoveToFont_Color = 'String'; TextMoveToFont_Prefix = 'String';
    TextMoveToFont_Suffix = 'String'; TextMoveToFont_Bold = 'Boolean'; TextMoveToFont_Italic = 'Boolean'; TextMoveToFont_Underline = 'Enum';
    TextMoveToFont_Strikethrough = 'Enum'; TextMoveFromFont_Color = 'String'; TextMoveFromFont_Prefix = 'String';
    TextMoveFromFont_Suffix = 'String'; TextMoveFromFont_Bold = 'Boolean'; TextMoveFromFont_Italic = 'Boolean';
    TextMoveFromFont_Underline = 'Enum'; TextMoveFromFont_Strikethrough = 'Enum'; Comparison_CharLevel = 'Enum';
    Comparison_CharLevelAdvanced = 'Boolean'; Comparison_Images = 'Enum';
}
$SettingsCatalog['Presentations - Side by Side'] = @{
    Comparison_IgnoreCase = 'Boolean'; Comparison_QuotationMarks = 'Boolean'; Comparison_Tabs = 'Boolean'; Comparison_Tables = 'Boolean';
    Comparison_Frames = 'Boolean'; Comparison_SpeakerNotes = 'Boolean'; Fields_ConvertNumberingToText = 'Boolean';
    Tables_InsertedColor = 'String'; Tables_DeletedColor = 'String'; Redline_SummaryShow = 'Boolean'; Redline_ReportsLocation = 'Enum';
    Comments_CompareComments = 'Boolean'; TextInsertionFont_Color = 'String'; TextInsertionFont_Bold = 'Boolean';
    TextInsertionFont_Italic = 'Boolean'; TextInsertionFont_Underline = 'Boolean'; TextInsertionFont_Strikethrough = 'Boolean';
    TextDeletionFont_Color = 'String'; TextDeletionFont_Bold = 'Boolean'; TextDeletionFont_Italic = 'Boolean';
    TextDeletionFont_Underline = 'Boolean'; TextDeletionFont_Strikethrough = 'Boolean'; TextMoveToFont_Color = 'String';
    TextMoveToFont_Bold = 'Boolean'; TextMoveToFont_Italic = 'Boolean'; TextMoveToFont_Underline = 'Boolean';
    TextMoveToFont_Strikethrough = 'Boolean'; TextMoveFromFont_Color = 'String'; TextMoveFromFont_Bold = 'Boolean';
    TextMoveFromFont_Italic = 'Boolean'; TextMoveFromFont_Underline = 'Boolean'; TextMoveFromFont_Strikethrough = 'Boolean';
    TextChangedFont_Color = 'String'; Comparison_ImagesContent = 'Boolean'; Comparison_OleObjectContent = 'Boolean';
    Comparison_ItemLocationAndSize = 'Boolean'; Comparison_TextFormatting = 'Boolean'; Comparison_TextBoxFormatting = 'Boolean';
    Comparison_SlideBackground = 'Boolean'; Comparison_HyperLinkTarget = 'Boolean'; Comparison_AutoShapeStyle = 'Boolean';
    Comparison_MovedText = 'Boolean'; Comparison_MovedSlides = 'Boolean'; Comparison_ParagraphBreaks = 'Boolean';
    Comparison_SlideSimilarityThreshold = 'Integer'; Comparison_TextBoxSimilarityThreshold = 'Integer';
    Comparison_TableSimilarityThreshold = 'Integer'; Comparison_MinMoveLength = 'Integer';
    Comparison_SizeOrPositionChangesThreshold = 'Integer';
}
$SettingsCatalog['Spreadsheets (Excel)'] = @{
    Comparison_MinRatioOfUnchangedTextToSurroundingChanges = 'Integer'; Comparison_IncludeFontFormat = 'Boolean';
    Comparison_IncludeNumberFormat = 'Boolean'; Comparison_IncludeCellFormat = 'Boolean'; Comparison_IncludeMergeChanges = 'Boolean';
    Comparison_IncludeFormulas = 'Boolean'; Comparison_IncludeOverlaidObjects = 'Boolean'; Comparison_IncludeValues = 'Boolean';
    Formatting_DirectBgColor = 'String'; Formatting_DirectBorderColor = 'String'; Formatting_IndirectBgColor = 'String';
    Formatting_IndirectBorderColor = 'String'; Formatting_LinkTextColor = 'String'; CellInsertion_BgColor = 'String';
    CellInsertion_TextColor = 'String'; CellInsertion_BorderColor = 'String'; CellInsertionFont_Italic = 'Boolean';
    CellInsertionFont_Bold = 'Boolean'; CellInsertionFont_Decoration = 'Enum'; CellDeletion_BgColor = 'String';
    CellDeletion_TextColor = 'String'; CellDeletion_BorderColor = 'String'; CellDeletionFont_Italic = 'Boolean';
    CellDeletionFont_Bold = 'Boolean'; CellDeletionFont_Decoration = 'Enum';
}


$ApiCalls = [ordered]@{}
$ApiCalls['Info: Get capabilities']        = @{ Kind = 'info';     Method = 'GET';    Spec = '/compare/comparison/info';              Default = '';                       Hint = 'Optional: comparison types to filter by, comma-separated (e.g. DocumentsComparison,SpreadsheetsComparison)'; Name = '' }
$ApiCalls['Storage: Upload file']          = @{ Kind = 'upload';   Method = 'POST';   Spec = '/compare/storage/files';                Default = '';                       Hint = 'Choose one source file only (sets {{lastFileId}}). Selecting Original disables Modified, and vice versa.'; Name = '' }
$ApiCalls['Storage: Get file by ID']       = @{ Kind = 'getfile';  Method = 'GET';    Spec = '/compare/storage/files/{id}';           Default = '{{lastFileId}}';         Hint = 'File ID'; Name = '' }
$ApiCalls['Storage: Download file by ID']  = @{ Kind = 'download'; Method = 'GET';    Spec = '/compare/storage/files/{id}/download';  Default = '{{lastResultFileId}}';   Hint = 'File ID. Result name = saved file name (leave blank to use the stored name)'; Name = '' }
$ApiCalls['Storage: Delete file by ID']    = @{ Kind = 'delete';   Method = 'DELETE'; Spec = '/compare/storage/files/{id}';           Default = '{{lastFileId}}';         Hint = 'File ID'; Name = '' }
$ApiCalls['Storage: Zip files']            = @{ Kind = 'zip';      Method = 'POST';   Spec = '/compare/storage/files/zip';            Default = '{{lastFileId}}';         Hint = 'File IDs, comma-separated. Result name = zip name (sets {{lastFileId}})'; Name = 'archive' }
$ApiCalls['Resume: Download comparison by ID'] = @{ Kind = 'resume'; Method = 'GET'; Spec = 'resume'; Default = '{{lastComparisonId}}'; Hint = 'Comparison ID in the Original column. Waits for it to finish, downloads every result into the output folder and honours the Clean uploads / Delete results options.'; Name = '' }
$ApiCalls['History: Recent comparisons (local)'] = @{ Kind = 'history'; Method = 'GET'; Spec = 'history'; Default = ''; Hint = 'Lists comparisons submitted from this tool. Optional input: a state to filter by (Submitted, Downloaded, Failed). Use Copy IDs, then a Resume row.'; Name = '' }
$ApiCalls['History: Export run history (CSV)'] = @{ Kind = 'historyCsv'; Method = 'GET'; Spec = 'historyCsv'; Default = ''; Hint = 'Writes the local run history (IDs, trace data, states) to a CSV file in the output folder - handy for support tickets.'; Name = '' }
foreach ($runnerType in $RunnerComparisonTypes) {
    $ApiCalls["Status: $($runnerType.Key)"] = @{
        Kind = 'status'; Method = 'GET'; Spec = ([string]$runnerType.StatusPath).Replace('{0}', '{id}')
        StatusPath = [string]$runnerType.StatusPath; Default = '{{lastComparisonId}}'; Name = ''
        Hint = 'Comparison ID (sets {{lastResultFileId}} once completed)'
    }
}

function Expand-LiteraRunnerVariables {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    foreach ($name in @($script:RunnerVars.Keys)) {
        $token = "{{$name}}"
        if ($Text.Contains($token) -and [string]::IsNullOrEmpty([string]$script:RunnerVars[$name])) {
            throw "$token is empty - run an earlier row that sets it first (upload a file, run a comparison, or zip files), or type the ID directly."
        }
        $Text = $Text.Replace($token, [string]$script:RunnerVars[$name])
    }
    if ($Text -match '\{\{[^}]+\}\}') { throw "Unresolved variable in '$Text'. Run a row that sets it first (upload / comparison), or type the value directly." }
    return $Text.Trim()
}

function Invoke-LiteraRunnerCall {
    # Runs one non-comparison endpoint row. Returns a short summary for the
    # Response column; throws on any HTTP/validation error (caller marks Error).
    param($Client, [string]$BaseUrl, $Call, [string]$InputText, [string]$NameText, [string]$OutputFolder,
          [scriptblock]$CancelCheck = { $false }, [bool]$DeleteResultFiles = $false, [bool]$CleanupUploadedFiles = $false)

    $value = Expand-LiteraRunnerVariables $InputText
    $escapedId = { param($rawId) [System.Uri]::EscapeDataString($rawId) }
    switch ($Call.Kind) {
        'info' {
            $url = "$BaseUrl/compare/comparison/info"
            # ComparisonType values are PascalCase in the docs; fix the casing of whatever was typed.
            $knownTypes = @('DocumentsComparison', 'PresentationComparison', 'PresentationsComparison', 'PresentationsComparisonInline', 'PresentationsComparisonSideBySide', 'SpreadsheetsComparison')
            $filters = @($value -split '[,;\s]+' | Where-Object { $_ } | ForEach-Object { $requestedType = $_; $knownType = $knownTypes | Where-Object { $_ -ieq $requestedType } | Select-Object -First 1; if ($knownType) { $knownType } else { $requestedType } })
            if ($filters.Count -gt 0) { $url += '?' + (($filters | ForEach-Object { 'filter=' + [System.Uri]::EscapeDataString($_) }) -join '&') }
            $apiResponse = Invoke-LiteraGet -Client $Client -Url $url
            $types = @($apiResponse.comparisons | ForEach-Object { $_.type }) -join ', '
            Write-LiteraLog "[Runner] Info response: $($apiResponse | ConvertTo-Json -Depth 8 -Compress)"
            return "OK - $(@($apiResponse.comparisons).Count) type(s): $types"
        }
        'upload' {
            # Storage upload accepts every comparison input type plus the "Other" category (.html, .xml, .json).
            $uploadExtensions = @(@($RunnerComparisonTypes | ForEach-Object { $_.InputExtensions }) + @('html', 'xml', 'json') | Select-Object -Unique)
            Assert-LiteraInputFile -Path $value -AllowedExtensions $uploadExtensions -Label 'File to upload'
            $apiResponse = Invoke-LiteraUpload -Client $Client -Url "$BaseUrl/compare/storage/files" -FilePath $value
            $script:RunnerVars['lastFileId'] = [string]$apiResponse.id
            return "201 - id=$($apiResponse.id) name=$($apiResponse.name)"
        }
        'getfile' {
            if (-not $value) { throw 'File ID is required.' }
            $apiResponse = Invoke-LiteraGet -Client $Client -Url "$BaseUrl/compare/storage/files/$(& $escapedId $value)"
            Write-LiteraLog "[Runner] File metadata: $($apiResponse | ConvertTo-Json -Depth 4 -Compress)"
            return "200 - name=$($apiResponse.name) expires=$($apiResponse.expireAt)"
        }
        'download' {
            if (-not $value) { throw 'File ID is required.' }
            if (-not $OutputFolder) { throw 'Choose an output folder first (needed to save downloads).' }
            $fileName = $NameText
            if (-not $fileName) {
                try { $fileName = [string](Invoke-LiteraGet -Client $Client -Url "$BaseUrl/compare/storage/files/$(& $escapedId $value)").name } catch { $fileName = '' }
            }
            if (-not $fileName) { $fileName = $value }
            $fileName = ConvertTo-SafeFileName $fileName $value
            $target = Get-CollisionSafePath -Folder $OutputFolder -FileName $fileName
            Invoke-LiteraDownload -Client $Client -Url "$BaseUrl/compare/storage/files/$(& $escapedId $value)/download" -SaveAsPath $target
            return "200 - saved $target"
        }
        'delete' {
            if (-not $value) { throw 'File ID is required.' }
            $code = Invoke-LiteraDelete -Client $Client -Url "$BaseUrl/compare/storage/files/$(& $escapedId $value)"
            return "$code - deleted $value"
        }
        'zip' {
            $ids = @($value -split '[,;\s]+' | Where-Object { $_ })
            if ($ids.Count -eq 0) { throw 'At least one file ID is required.' }
            $zipName = if ($NameText) { $NameText } else { 'archive' }
            $json = ([ordered]@{ name = $zipName; ids = $ids } | ConvertTo-Json -Depth 4)
            $apiResponse = Invoke-LiteraPostJson -Client $Client -Url "$BaseUrl/compare/storage/files/zip" -JsonBody $json
            $script:RunnerVars['lastFileId'] = [string]$apiResponse.id
            return "201 - zip id=$($apiResponse.id) ($($ids.Count) file(s))"
        }
        'status' {
            if (-not $value) { throw 'Comparison ID is required.' }
            $apiResponse = Invoke-LiteraGet -Client $Client -Url "$BaseUrl$([string]::Format($Call.StatusPath, $value))"
            $done = @($apiResponse.resultFiles | Where-Object { $_.status -eq 'completed' }) | Select-Object -First 1
            if ($done -and $done.fileId) { $script:RunnerVars['lastResultFileId'] = [string]$done.fileId }
            Write-LiteraLog "[Runner] Status response: $($apiResponse | ConvertTo-Json -Depth 8 -Compress)"
            $resultInfo = if ($done) { " result=$($done.fileId) ($($done.format))" } else { '' }
            return "200 - status=$($apiResponse.status)$resultInfo"
        }
        'resume' {
            if (-not $value) { throw 'Comparison ID is required.' }
            if (-not $OutputFolder) { throw 'Choose an output folder first (needed to save the results).' }
            $resumeLog = { param($message) Write-LiteraLog "[Runner] $message" }
            $package = Resume-LiteraComparison -Client $Client -BaseUrl $BaseUrl -ComparisonId $value -OutputRoot $OutputFolder -LogFn $resumeLog -CancelCheck $CancelCheck -DeleteResultFiles $DeleteResultFiles -CleanupUploadedFiles $CleanupUploadedFiles -FlatOutput ([bool]$SaveInSingleFolderBox.IsChecked) -OpenAfterSave ([bool]$OpenAfterSaveBox.IsChecked)
            $script:RunnerVars['lastComparisonId'] = $value
            $firstFile = @($package.Files) | Select-Object -First 1
            if ($firstFile) { $script:RunnerVars['lastResultFileId'] = [string]$firstFile.FileId }
            return "200 - resumed $value; saved $(@($package.Files).Count) file(s) to $($package.Folder); serverCopiesDeleted=$(@($package.DeletedResultFileIds).Count)"
        }
        'history' {
            $jobs = @(Read-LiteraJobs | Sort-Object createdAt -Descending)
            if ($value) { $jobs = @($jobs | Where-Object { [string]$_.state -ieq $value }) }
            $jobs = @($jobs | Select-Object -First 25)
            foreach ($job in $jobs) { Write-LiteraLog "[Runner] History: id=$($job.id) type=$($job.type) state=$($job.state) created=$($job.createdAt)" }
            if ($jobs.Count -eq 0) { return '0 comparison(s) in the local history.' }
            return "$($jobs.Count) recent: " + (($jobs | ForEach-Object { "id=$($_.id) $($_.state)" }) -join ' | ')
        }
        'historyCsv' {
            if (-not $OutputFolder) { throw 'Choose an output folder first (needed to save the CSV).' }
            $jobs = @(Read-LiteraJobs | Sort-Object createdAt -Descending)
            if ($jobs.Count -eq 0) { throw 'The local run history is empty.' }
            $target = Get-CollisionSafePath -Folder $OutputFolder -FileName 'litera-run-history.csv'
            $jobs | Select-Object id, type, state, createdAt, updatedAt, originalName, modifiedName, resultName, folder, error | Export-Csv -LiteralPath $target -NoTypeInformation -Encoding UTF8
            return "200 - wrote $($jobs.Count) row(s) to $target"
        }
        default { throw "Unsupported API call kind '$($Call.Kind)'." }
    }
}

# ----------------------------------------------------------------------------
# File families: the API compares Word / PDF / text files with each other, PowerPoint files with each other and Excel files
# with each other.  Used by the command line; the add-in server and the task pane apply the same rules.
# ----------------------------------------------------------------------------
function Get-LiteraFileFamily {
    # 'document' | 'presentation' | 'spreadsheet', or $null for a type the API cannot compare.
    param([string]$FileName)
    $extension = [System.IO.Path]::GetExtension($FileName).TrimStart('.').ToLowerInvariant()
    if ($DocExtensions -contains $extension) { return 'document' }
    if ($PptExtensions -contains $extension) { return 'presentation' }
    if ($XlsExtensions -contains $extension) { return 'spreadsheet' }
    return $null
}

function Get-LiteraFamilyLabel {
    param([string]$Family)
    switch ($Family) {
        'document' { return 'a Word / PDF / text file' }
        'presentation' { return 'a PowerPoint file' }
        'spreadsheet' { return 'an Excel file' }
        default { return 'an unsupported file' }
    }
}

function Get-LiteraFamilyTypeKey {
    # The comparison type used for a family when the tenant does not narrow the choice (Inline before Side by Side).
    param([string]$Family)
    switch ($Family) {
        'document' { return 'Documents (Word)' }
        'presentation' { return 'Presentations - Inline' }
        'spreadsheet' { return 'Spreadsheets (Excel)' }
        default { return $null }
    }
}

function Get-LiteraFamilyDefaultResult {
    param([string]$Family)
    if ($Family -eq 'spreadsheet') { return [pscustomobject]@{ Type = 'Redline'; Format = 'xlsx' } }
    return [pscustomobject]@{ Type = 'Redline'; Format = 'pdf' }
}

function Get-LiteraVersionNumber {
    # 'Contract_v2.docx' -> 2,  'NDA rev 3.1.docx' -> 3.1,  no marker -> $null
    param([string]$FileName)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    $match = [regex]::Match($stem, '(?i)(?:^|[\s._-])(?:v|ver|version|rev|revision|r)[\s._-]*(\d+(?:\.\d+)?)')
    if ($match.Success) { return [double]::Parse($match.Groups[1].Value, [System.Globalization.CultureInfo]::InvariantCulture) }
    return $null
}

function Get-LiteraStatusRank {
    # 0 = original / draft, 1 = no hint, 2 = final / revised / signed ...
    param([string]$FileName)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($FileName).ToLowerInvariant()
    if ($stem -match '\b(?:original|draft|old|previous)\b') { return 0 }
    if ($stem -match '\b(?:final|revised|updated|new|latest|modified|redline|redlined|signed|executed|current)\b') { return 2 }
    return 1
}

function Get-LiteraOrderedPair {
    # Which of two files is the Original?  Lower version number, then draft before final, then the older file (last write
    # time), then name order.  Used when two files arrive without being told which is which (Explorer "Send to").
    param([string]$FirstPath, [string]$SecondPath)
    $firstVersion = Get-LiteraVersionNumber $FirstPath
    $secondVersion = Get-LiteraVersionNumber $SecondPath
    $firstFirst = $true
    if ($null -ne $firstVersion -and $null -ne $secondVersion -and $firstVersion -ne $secondVersion) {
        $firstFirst = $firstVersion -lt $secondVersion
    } elseif ((Get-LiteraStatusRank $FirstPath) -ne (Get-LiteraStatusRank $SecondPath)) {
        $firstFirst = (Get-LiteraStatusRank $FirstPath) -lt (Get-LiteraStatusRank $SecondPath)
    } else {
        $firstTime = (Get-Item -LiteralPath $FirstPath).LastWriteTimeUtc
        $secondTime = (Get-Item -LiteralPath $SecondPath).LastWriteTimeUtc
        if ($firstTime -ne $secondTime) { $firstFirst = $firstTime -lt $secondTime }
        else { $firstFirst = [string]::Compare($FirstPath, $SecondPath, $true) -le 0 }
    }
    if ($firstFirst) { return [pscustomobject]@{ Original = $FirstPath; Modified = $SecondPath } }
    return [pscustomobject]@{ Original = $SecondPath; Modified = $FirstPath }
}

# ----------------------------------------------------------------------------
# Support bundle: one zip with what is needed to diagnose a problem, and nothing that is a secret.
#   system-info.txt          versions, folders, ports, option states, certificate dates
#   check-setup.txt          the same report as Settings > Check setup
#   config.redacted.json     config.json with the encrypted API key removed
#   presets.json             the saved compare presets
#   server.log(.old)         the last 5,000 lines of the add-in server log
#   activity-log.txt         this session's activity log (last 2,000 entries)
# The API key (also decrypted) is masked wherever it could appear, and the Windows profile path is shortened.  Logs can
# contain file names, so they should be read before the bundle is shared.  jobs.json (run history) is deliberately left out.
# ----------------------------------------------------------------------------
function Protect-LiteraSupportText {
    param([string]$Text, [string[]]$Secrets = @())
    foreach ($secret in $Secrets) { if ($secret -and $secret.Length -ge 6) { $Text = $Text.Replace($secret, '********') } }
    if ($env:USERPROFILE) { $Text = $Text.Replace($env:USERPROFILE, '%USERPROFILE%') }
    return $Text
}

function New-LiteraSupportBundle {
    # Writes the zip to -Destination (an existing file is replaced) and returns its path.
    param([string]$Destination)
    $staging = Join-Path ([System.IO.Path]::GetTempPath()) ('litera-support-{0}' -f [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $staging -Force | Out-Null
    try {
        $config = Get-AppConfig
        $secrets = @(if ($config -and $config.ApiKey) { [string]$config.ApiKey })
        $addin = Get-LiteraAddinSettings
        $utf8 = New-Object System.Text.UTF8Encoding($false)
        $put = { param([string]$Name, [string]$Content) [System.IO.File]::WriteAllText((Join-Path $staging $Name), (Protect-LiteraSupportText -Text $Content -Secrets $secrets), $utf8) }

        $serverProcess = Get-LiteraServerProcess
        $certificate = Get-ChildItem -Path Cert:\CurrentUser\My -ErrorAction SilentlyContinue | Where-Object { $_.Subject -eq 'CN=Litera Compare Add-in (localhost)' } | Sort-Object NotAfter -Descending | Select-Object -First 1
        $store = Read-LiteraPresetStore
        $info = @(
            "Tool                    : Litera Cloud Compare API $LiteraToolVersion",
            "Manifest version        : $AddinVersion",
            "Created                 : $((Get-Date).ToString('o'))",
            "PowerShell              : $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))",
            "Windows                 : $([System.Environment]::OSVersion.VersionString), $(if ([Environment]::Is64BitOperatingSystem) { '64-bit' } else { '32-bit' })",
            "Script                  : $ScriptPath",
            "Data folder             : $ConfigDir",
            "Server                  : $(if ($serverProcess) { "running (PID $($serverProcess.Id))" } else { 'not running' }) on https://localhost:$($addin.Port)",
            "Add-in names            : Word '$($addin.Name)', Outlook '$(Get-LiteraOutlookName -Addin $addin)'",
            "Headless mode / sign-in : $($addin.Headless) / $(Test-LiteraStartup)",
            "Base URL                : $(if ($config) { $config.BaseUrl } else { '(not set)' })",
            "API key stored          : $(if ($config -and $config.ApiKey) { 'yes (not included)' } else { 'no' })",
            "Last verified           : $(if ($config) { $config.LastVerifiedAt } else { '' })",
            "Clean uploads / delete results / single folder / open after save : $(if ($config) { "$($config.CleanupUploadedFiles) / $($config.DeleteResultFiles) / $($config.SaveInSingleFolder) / $($config.OpenAfterSave)" } else { '' })",
            "Presets                 : $($store.Presets.Count) saved; defaults: $(if ($store.Defaults.Count) { ($store.Defaults.Keys | ForEach-Object { "$_ = $($store.Defaults[$_])" }) -join '; ' } else { 'none' })",
            "Server certificate      : $(if ($certificate) { "valid until $($certificate.NotAfter.ToString('yyyy-MM-dd'))" } else { 'not created yet' })"
        )
        & $put 'system-info.txt' ($info -join "`r`n")
        & $put 'check-setup.txt' ((Test-LiteraAddinSetup -Addin $addin) -join "`r`n")

        if (Test-Path -LiteralPath $ConfigPath) {
            $raw = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
            $clean = [ordered]@{}
            foreach ($property in $raw.PSObject.Properties) { if ($property.Name -ne 'ApiKeyEncrypted') { $clean[$property.Name] = $property.Value } }
            $clean['ApiKey'] = if ($raw.ApiKeyEncrypted) { '(removed from the bundle)' } else { '(none saved)' }
            & $put 'config.redacted.json' ($clean | ConvertTo-Json -Depth 8)
        }
        if (Test-Path -LiteralPath $PresetsPath) { & $put 'presets.json' (Get-Content -LiteralPath $PresetsPath -Raw) }
        foreach ($logPath in @($ServerLogPath, "$ServerLogPath.old")) {
            if (Test-Path -LiteralPath $logPath) { & $put ([System.IO.Path]::GetFileName($logPath)) ((Get-Content -LiteralPath $logPath -Tail 5000) -join "`r`n") }
        }
        $entries = @($global:LiteraLogEntries | Select-Object -Last 2000 | ForEach-Object { '[{0}] [{1}] {2}' -f $_.Time, $_.Level, $_.Message })
        if ($entries.Count) { & $put 'activity-log.txt' ($entries -join "`r`n") }

        $folder = Split-Path -Parent $Destination
        if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        if (Test-Path -LiteralPath $Destination) { Remove-Item -LiteralPath $Destination -Force }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::CreateFromDirectory($staging, $Destination)
    } finally {
        Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue
    }
    return $Destination
}

# ----------------------------------------------------------------------------
# Command line: compare two files without a window - batch jobs, scheduled tasks and the Explorer "Send to" menu.
#   .\LiteraCompareTester.ps1 -Original a.docx -Modified b.docx -Out C:\results
#   .\LiteraCompareTester.ps1 -Original a.xlsx -Modified b.xlsx -Out C:\results -ResultFormat xlsx -Preset "Ignore formatting"
#   .\LiteraCompareTester.ps1 a.docx b.docx                      (two files, order worked out like the task pane does)
#   .\LiteraCompareTester.ps1 -InstallSendTo                     (adds "Litera Cloud Compare API (two files)" to Explorer's Send to menu)
#   .\LiteraCompareTester.ps1 -SupportBundle [-Out file.zip]
# The connection (Base URL, API key) and the options (delete results, clean uploads) are the ones saved in Settings; the
# default preset of the comparison type is always sent, -Preset adds another.  Exit codes: 0 done, 1 the comparison failed,
# 2 bad arguments or not configured.
# ----------------------------------------------------------------------------
function ConvertFrom-LiteraSecureString {
    param([System.Security.SecureString]$Value)
    if (-not $Value) { return '' }
    $pointer = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($Value)
    try { return [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($pointer) } finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($pointer) }
}

function Show-LiteraNotification {
    # A Windows balloon notification - the only feedback when the tool runs hidden from the Send to menu.
    param([string]$Title, [string]$Text, [ValidateSet('Info', 'Warning', 'Error')][string]$Level = 'Info')
    try {
        $notifyIcon = New-Object System.Windows.Forms.NotifyIcon
        $notifyIcon.Icon = [System.Drawing.SystemIcons]::Information
        $notifyIcon.Visible = $true
        $notifyIcon.ShowBalloonTip(8000, $Title, $Text, [System.Windows.Forms.ToolTipIcon]::$Level)
        $until = (Get-Date).AddSeconds(8)
        while ((Get-Date) -lt $until) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 100 }
        $notifyIcon.Visible = $false
        $notifyIcon.Dispose()
    } catch { }
}

function Install-LiteraSendTo {
    # "Litera Cloud Compare API (two files)" in Explorer's Send to menu: select two files, right-click, Send to.  The shortcut runs the tool
    # hidden; Explorer appends the selected files, and -Open -Notify show the result and a balloon when it is done.
    if (-not $ScriptPath) { throw 'The Send to shortcut needs the tool to run from a script file.' }
    $path = Join-Path ([Environment]::GetFolderPath('SendTo')) 'Litera Cloud Compare API (two files).lnk'
    Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('SendTo')) 'Litera Compare (two files).lnk') -Force -ErrorAction SilentlyContinue    # the shortcut of earlier versions
    $shell = New-Object -ComObject WScript.Shell
    try {
        $shortcut = $shell.CreateShortcut($path)
        $shortcut.TargetPath = (Get-Process -Id $PID).Path
        $shortcut.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Open -Notify' -f $ScriptPath
        $shortcut.WorkingDirectory = Split-Path -Parent $ScriptPath
        $shortcut.Description = 'Compare the two selected files with Litera'
        $shortcut.IconLocation = "$($shortcut.TargetPath),0"
        $shortcut.Save()
    } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) }
    return $path
}

function Uninstall-LiteraSendTo {
    $removed = $false
    foreach ($shortcutName in 'Litera Cloud Compare API (two files).lnk', 'Litera Compare (two files).lnk') {
        $path = Join-Path ([Environment]::GetFolderPath('SendTo')) $shortcutName
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force; $removed = $true }
    }
    return $removed
}

function Resolve-LiteraCliFile {
    param([string]$Path, [string]$Label)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw [System.ArgumentException]::new("$Label file not found: '$Path'.") }
    return (Get-Item -LiteralPath $Path).FullName
}

function Invoke-LiteraCli {
    # Compares two files and saves the result.  Returns the exit code (see the header of this module).
    param([string]$OriginalPath, [string]$ModifiedPath, [string]$OutputFolder, [string]$ResultType, [string]$ResultFormat,
          [string]$PresetName, [string]$Package = 'Single result', [bool]$SingleFolder = $false, [bool]$OpenAfter = $false, [bool]$Notify = $false,
          [string]$OriginalSecret = '', [string]$ModifiedSecret = '')
    $exitCode = 1
    $message = ''
    try {
        $originalFull = Resolve-LiteraCliFile -Path $OriginalPath -Label 'Original'
        $modifiedFull = Resolve-LiteraCliFile -Path $ModifiedPath -Label 'Modified'
        $originalFamily = Get-LiteraFileFamily $originalFull
        $modifiedFamily = Get-LiteraFileFamily $modifiedFull
        foreach ($check in @(@{ Name = $originalFull; Family = $originalFamily }, @{ Name = $modifiedFull; Family = $modifiedFamily })) {
            if (-not $check.Family) { throw [System.ArgumentException]::new("'$([System.IO.Path]::GetFileName($check.Name))' is not a supported file type (Word, PDF, text, PowerPoint or Excel).") }
        }
        if ($originalFamily -ne $modifiedFamily) {
            throw [System.ArgumentException]::new("These files cannot be compared with each other: the original is $(Get-LiteraFamilyLabel $originalFamily) and the modified is $(Get-LiteraFamilyLabel $modifiedFamily).")
        }
        $typeDef = $ComparisonTypes | Where-Object { $_.Key -eq (Get-LiteraFamilyTypeKey $originalFamily) } | Select-Object -First 1

        $config = Get-AppConfig
        if (-not $config -or -not $config.BaseUrl -or -not $config.ApiKey) { throw [System.ArgumentException]::new('The Litera Base URL and API key are not set. Start the tool once without parameters and enter them in Settings.') }
        $baseUrl = ([string]$config.BaseUrl).Trim().TrimEnd('/')
        $baseProblem = Test-LiteraBaseUrl -BaseUrl $baseUrl
        if ($baseProblem) { throw [System.ArgumentException]::new($baseProblem) }

        if (@('Single result', 'Review package', 'Audit package') -notcontains $Package) { throw [System.ArgumentException]::new("-Package must be 'Single result', 'Review package' or 'Audit package'.") }
        $default = Get-LiteraFamilyDefaultResult $originalFamily
        $primaryType = if ($ResultType) { $ResultType } else { $default.Type }
        $primaryFormat = if ($ResultFormat) { $ResultFormat } else { $default.Format }
        $logFn = { param($text) Write-LiteraLog $text }
        try {
            $requests = Get-LiteraResultRequests -TypeDef $typeDef -PrimaryType $primaryType -PrimaryFormat $primaryFormat -ResultName 'ComparisonResult' -Preset $Package
            $settingsJson = Resolve-LiteraPresetSettingsJson -TypeKey $typeDef.Key -PresetName $PresetName -LogFn $logFn
        } catch { throw [System.ArgumentException]::new($_.Exception.Message) }

        $outputRoot = if ($OutputFolder) { $OutputFolder } else { Join-Path (Split-Path -Parent $modifiedFull) 'Litera Cloud Compare API' }
        if (-not (Test-Path -LiteralPath $outputRoot -PathType Container)) { New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null }

        Write-Host "Comparing $([System.IO.Path]::GetFileName($originalFull)) (original) with $([System.IO.Path]::GetFileName($modifiedFull)) (modified) - $($typeDef.Key)"
        $client = New-LiteraHttpClient -ApiKey ([string]$config.ApiKey)
        try {
            $run = Invoke-LiteraComparisonRun -Client $client -BaseUrl $baseUrl -TypeDef $typeDef -OriginalPath $originalFull -ModifiedPath $modifiedFull `
                -ResultRequests $requests -ResultType $primaryType -ResultFormat $primaryFormat -ResultName 'ComparisonResult' `
                -OutputRoot $outputRoot -FolderTemplate '{date}\{comparisonType}\{originalName}_vs_{modifiedName}' -CreateZip $false `
                -DeleteResultFiles ([bool]$config.DeleteResultFiles) -CleanupUploadedFiles ([bool]$config.CleanupUploadedFiles) `
                -FlatOutput $SingleFolder -OpenAfterSave $OpenAfter `
                -OriginalReportName ([System.IO.Path]::GetFileName($originalFull)) -ModifiedReportName ([System.IO.Path]::GetFileName($modifiedFull)) `
                -OriginalPassword $OriginalSecret -ModifiedPassword $ModifiedSecret -SettingsOverrideJson $settingsJson -LogFn $logFn
        } finally { $client.Dispose() }
        foreach ($file in @($run.Package.Files)) { Write-Host "Saved: $($file.Path)" }
        $exitCode = 0
        $message = "Saved $(@($run.Package.Files).Count) file(s) to $($run.Package.Folder)"
        Write-Host $message -ForegroundColor Green
    } catch [System.ArgumentException] {
        $exitCode = 2
        $message = $_.Exception.Message
        Write-Host "Error: $message" -ForegroundColor Red
    } catch {
        $exitCode = 1
        $message = $_.Exception.Message
        Write-Host "Comparison failed: $message" -ForegroundColor Red
    }
    if ($Notify) { Show-LiteraNotification -Title 'Litera Cloud Compare API' -Text $message -Level $(if ($exitCode -eq 0) { 'Info' } else { 'Error' }) }
    return $exitCode
}

# ----------------------------------------------------------------------------
# Command-line modes (see Cli/Cli.ps1): they run without a window or a server and end the script with an exit code.
# $cliCompare / $cliTool are worked out in Bootstrap.ps1 (they also keep these modes out of the STA relaunch).
# ----------------------------------------------------------------------------
if (-not $NoUi) {
    if ($InstallSendTo) {
        try { Write-Host "Added to the Send to menu: $(Install-LiteraSendTo)"; Write-Host 'Select two files in Explorer, right-click > Send to > Litera Cloud Compare API (two files).'; exit 0 }
        catch { Write-Host "Could not create the Send to shortcut: $($_.Exception.Message)" -ForegroundColor Red; exit 1 }
    }
    if ($UninstallSendTo) {
        if (Uninstall-LiteraSendTo) { Write-Host 'Removed "Litera Cloud Compare API (two files)" from the Send to menu.' } else { Write-Host 'The Send to shortcut was not installed.' }
        exit 0
    }
    if ($SupportBundle) {
        $bundleName = 'LiteraCloudCompareAPI-support-{0}.zip' -f (Get-Date -Format 'yyyyMMdd-HHmmss')
        $bundlePath = if ($Out -and (Test-Path -LiteralPath $Out -PathType Container)) { Join-Path $Out $bundleName }
                      elseif ($Out) { $Out }
                      else { Join-Path ([Environment]::GetFolderPath('Desktop')) $bundleName }
        try { Write-Host "Support bundle: $(New-LiteraSupportBundle -Destination $bundlePath)"; Write-Host 'It holds logs and settings (API key removed). Logs can contain file names - check it before sharing.'; exit 0 }
        catch { Write-Host "Could not create the support bundle: $($_.Exception.Message)" -ForegroundColor Red; exit 1 }
    }
    if ($cliCompare) {
        $originalArgument = $Original
        $modifiedArgument = $Modified
        if (-not ($originalArgument -and $modifiedArgument)) {
            # Two files given positionally (Send to): work out which one is the original.
            $given = @($Files | Where-Object { $_ })
            if ($given.Count -ne 2) { Write-Host "Error: select exactly two files to compare (got $($given.Count))." -ForegroundColor Red; if ($Notify) { Show-LiteraNotification -Title 'Litera Cloud Compare API' -Text 'Select exactly two files to compare.' -Level Error }; exit 2 }
            try {
                $pair = Get-LiteraOrderedPair -FirstPath (Get-Item -LiteralPath $given[0]).FullName -SecondPath (Get-Item -LiteralPath $given[1]).FullName
                $originalArgument = $pair.Original
                $modifiedArgument = $pair.Modified
            } catch { Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red; exit 2 }
        }
        exit (Invoke-LiteraCli -OriginalPath $originalArgument -ModifiedPath $modifiedArgument -OutputFolder $Out -ResultType $ResultType -ResultFormat $ResultFormat `
                -PresetName $Preset -Package $Package -SingleFolder ([bool]$SingleFolder) -OpenAfter ([bool]$Open) -Notify ([bool]$Notify) `
                -OriginalSecret (ConvertFrom-LiteraSecureString $OriginalPassword) -ModifiedSecret (ConvertFrom-LiteraSecureString $ModifiedPassword))
    }
}

# ----------------------------------------------------------------------------
# Main form
# ----------------------------------------------------------------------------


# ----------------------------------------------------------------------------
# WPF user interface — the complete XAML view is embedded in this script.
# ----------------------------------------------------------------------------

# ----------------------------------------------------------------------------
# Headless modes: -Serve (local HTTPS server for the Word add-in), -Register / -Unregister (sideload the add-in).
# Nothing below needs WPF, so this block runs before the UI code and returns when it is done.
#   - The add-in UI (HTML/CSS/JS) and the manifest are embedded in this script and served from memory.
#   - The browser/Word never talks to Litera directly: this server adds the API key, which therefore never
#     reaches the page.  It listens on 127.0.0.1 only and every /api call needs a per-session token.
#   - A small C# listener (compiled with Add-Type) accepts TLS connections on background threads and queues the
#     parsed requests; the PowerShell loop below answers them one at a time, reusing the functions above.
# ----------------------------------------------------------------------------
# ----------------------------------------------------------------------------
# Headless: no window.  -Headless (or the "Headless mode" setting) starts the add-in server hidden in the background
# - it keeps its tray icon - and ends this process.  -Ui overrides the setting for one launch; -Serve (below) stays
# in the foreground with console output, which is handy for troubleshooting.
# ----------------------------------------------------------------------------
$runHeadless = $Headless -or (-not ($Serve -or $Register -or $Unregister -or $NoUi -or $Ui) -and [bool](Get-LiteraAddinSettings).Headless)
if ($runHeadless) {
    $existingServer = Get-LiteraServerProcess
    if ($existingServer) { Write-LiteraLog "The add-in server is already running (PID $($existingServer.Id)) - see its tray icon." }
    else {
        [void](Start-LiteraServerProcess)
        Write-LiteraLog 'Add-in server started in the background (tray icon). To open the window: tray icon > Open Litera Cloud Compare API window, or start this script with -Ui.'
    }
    return
}

if ($Serve -or $Register -or $Unregister) {

    $addinSettings = Get-LiteraAddinSettings
    if ($Port -eq 0) { $Port = [int]$addinSettings.Port }
    $addinOrigin = "https://localhost:$Port"
    $manifestFolder = Get-LiteraManifestFolder -Addin $addinSettings
    $wordManifestFolder = Get-LiteraWordManifestFolder -Addin $addinSettings
    $global:LiteraShowHttpTrace = [bool]$HttpTrace

    if ($Unregister) {
        Unregister-LiteraDeveloperManifest
        Unregister-LiteraTrustedCatalog -CatalogId $addinSettings.TrustedCatalogId
        Write-LiteraLog 'Add-in registration removed. Restart Word to make it disappear from the ribbon.'
        return
    }
    if ($Register) {
        $registeredPath = Write-LiteraAddinManifest -Folder $wordManifestFolder -Origin $addinOrigin -Name $addinSettings.Name
        Register-LiteraDeveloperManifest -ManifestPath $registeredPath
        Write-LiteraLog "Manifest written to $registeredPath and registered for Word (HKCU developer sideload)."
        if ($addinSettings.TrustedCatalogEnabled) {
            $shareUrl = Resolve-LiteraSharePath -Folder $wordManifestFolder
            if ($shareUrl) { Register-LiteraTrustedCatalog -ShareUrl $shareUrl -CatalogId $addinSettings.TrustedCatalogId; Write-LiteraLog "Trusted catalog registered: $shareUrl" }
            else { Write-LiteraLog 'Trusted catalog skipped: the manifest folder is not shared. Share it, or use the Settings window.' 'WARN' }
        }
        Write-LiteraLog 'In Word (after restarting it): Home > Add-ins > Advanced... > SHARED FOLDER > select the add-in > Add. Start the server with -Serve (or from Settings) first.'
        if (-not $Serve) { return }
    }

    # Only one server per user: a second instance would fight over the port.
    $runningServer = Get-LiteraServerProcess
    if ($runningServer -and $runningServer.Id -ne $PID) {
        Write-LiteraLog "The add-in server is already running (PID $($runningServer.Id)) - see its tray icon. Stop it first (Settings > Stop server, or the tray menu)." 'WARN'
        return
    }

    # Server instance: log to a file (there may be no console), remember the PID so Settings can stop it.
    $global:LiteraLogFile = $ServerLogPath
    try {
        if ((Test-Path -LiteralPath $ServerLogPath) -and (Get-Item -LiteralPath $ServerLogPath).Length -gt 2MB) { Move-Item -LiteralPath $ServerLogPath -Destination "$ServerLogPath.old" -Force }
    } catch { }
    Set-Content -LiteralPath $ServerPidPath -Value $PID -Encoding ASCII
    Remove-Item -LiteralPath $ServerStopPath -Force -ErrorAction SilentlyContinue
    $global:ServerStopRequested = $false

    # --- C# listener ------------------------------------------------------------
    if (-not ('LiteraHttpsServer' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;
using System.Security.Authentication;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;

public class LiteraHttpRequest
{
    public string Method = "";
    public string Path = "/";
    public string Query = "";
    public int ErrorStatus = 0;
    public Dictionary<string, string> Headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    public byte[] Body = new byte[0];
    public string GetHeader(string name)
    {
        string value;
        return Headers.TryGetValue(name, out value) ? value : "";
    }
}

public class LiteraHttpConnection
{
    private TcpClient client;
    private Stream stream;
    private bool closed;
    public LiteraHttpRequest Request;

    public LiteraHttpConnection(TcpClient client, Stream stream)
    {
        this.client = client;
        this.stream = stream;
    }

    private void WriteHead(int status, string reason, string contentType, long length, string[] headers)
    {
        StringBuilder sb = new StringBuilder();
        sb.Append("HTTP/1.1 ").Append(status).Append(' ').Append(reason).Append("\r\n");
        sb.Append("Content-Type: ").Append(contentType).Append("\r\n");
        sb.Append("Content-Length: ").Append(length).Append("\r\n");
        sb.Append("Connection: close\r\n");
        sb.Append("Cache-Control: no-store\r\n");
        sb.Append("X-Content-Type-Options: nosniff\r\n");
        sb.Append("Referrer-Policy: no-referrer\r\n");
        if (headers != null)
        {
            foreach (string header in headers)
            {
                if (!string.IsNullOrEmpty(header) && header.IndexOf('\r') < 0 && header.IndexOf('\n') < 0) sb.Append(header).Append("\r\n");
            }
        }
        sb.Append("\r\n");
        byte[] head = Encoding.ASCII.GetBytes(sb.ToString());
        stream.Write(head, 0, head.Length);
    }

    public void SendBytes(int status, string reason, string contentType, byte[] body, string[] headers)
    {
        try
        {
            if (body == null) body = new byte[0];
            WriteHead(status, reason, contentType, body.Length, headers);
            if (body.Length > 0) stream.Write(body, 0, body.Length);
            stream.Flush();
        }
        finally { Close(); }
    }

    public void SendFile(int status, string reason, string contentType, string path, string[] headers)
    {
        try
        {
            using (FileStream file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                WriteHead(status, reason, contentType, file.Length, headers);
                byte[] buffer = new byte[65536];
                int read;
                while ((read = file.Read(buffer, 0, buffer.Length)) > 0) stream.Write(buffer, 0, read);
            }
            stream.Flush();
        }
        finally { Close(); }
    }

    public void Close()
    {
        if (closed) return;
        closed = true;
        try { stream.Close(); } catch (Exception) { }
        try { client.Close(); } catch (Exception) { }
    }
}

public class LiteraHttpsServer
{
    private TcpListener listener;
    private X509Certificate2 certificate;
    private Thread acceptThread;
    private volatile bool running;
    private ConcurrentQueue<LiteraHttpConnection> queue = new ConcurrentQueue<LiteraHttpConnection>();
    public long MaxBodyBytes = 180L * 1024 * 1024;

    public LiteraHttpsServer(int port, X509Certificate2 certificate)
    {
        this.certificate = certificate;
        this.listener = new TcpListener(IPAddress.Loopback, port);
    }

    public void Start()
    {
        listener.Start();
        running = true;
        acceptThread = new Thread(AcceptLoop);
        acceptThread.IsBackground = true;
        acceptThread.Start();
    }

    public void Stop()
    {
        running = false;
        try { listener.Stop(); } catch (Exception) { }
    }

    public bool TryDequeue(out LiteraHttpConnection connection)
    {
        return queue.TryDequeue(out connection);
    }

    private void AcceptLoop()
    {
        while (running)
        {
            try
            {
                TcpClient tcp = listener.AcceptTcpClient();
                ThreadPool.QueueUserWorkItem(Handle, tcp);
            }
            catch (Exception)
            {
                if (!running) return;
            }
        }
    }

    // Runs on a pool thread so an idle or half-open browser connection never blocks the PowerShell loop.
    private void Handle(object state)
    {
        TcpClient tcp = (TcpClient)state;
        try
        {
            tcp.ReceiveTimeout = 30000;
            tcp.SendTimeout = 120000;
            SslStream ssl = new SslStream(tcp.GetStream(), false);
            ssl.AuthenticateAsServer(certificate, false, SslProtocols.Tls12, false);
            LiteraHttpRequest request = ReadRequest(ssl);
            if (request == null) { tcp.Close(); return; }
            LiteraHttpConnection connection = new LiteraHttpConnection(tcp, ssl);
            connection.Request = request;
            queue.Enqueue(connection);
        }
        catch (Exception)
        {
            try { tcp.Close(); } catch (Exception) { }
        }
    }

    private static int IndexOfHeaderEnd(byte[] data, int length)
    {
        for (int i = 3; i < length; i++)
        {
            if (data[i - 3] == 13 && data[i - 2] == 10 && data[i - 1] == 13 && data[i] == 10) return i - 3;
        }
        return -1;
    }

    private LiteraHttpRequest ReadRequest(Stream s)
    {
        MemoryStream collected = new MemoryStream();
        byte[] buffer = new byte[8192];
        int headerEnd = -1;
        while (headerEnd < 0)
        {
            int n = s.Read(buffer, 0, buffer.Length);
            if (n <= 0) return null;
            collected.Write(buffer, 0, n);
            headerEnd = IndexOfHeaderEnd(collected.GetBuffer(), (int)collected.Length);
            if (headerEnd < 0 && collected.Length > 65536)
            {
                LiteraHttpRequest tooBig = new LiteraHttpRequest();
                tooBig.ErrorStatus = 431;
                return tooBig;
            }
        }

        byte[] all = collected.ToArray();
        string head = Encoding.ASCII.GetString(all, 0, headerEnd);
        string[] lines = head.Split(new string[] { "\r\n" }, StringSplitOptions.None);
        LiteraHttpRequest request = new LiteraHttpRequest();
        string[] first = lines[0].Split(' ');
        if (first.Length < 2) { request.ErrorStatus = 400; return request; }
        request.Method = first[0].ToUpperInvariant();
        string target = first[1];
        int q = target.IndexOf('?');
        if (q >= 0) { request.Path = target.Substring(0, q); request.Query = target.Substring(q + 1); }
        else { request.Path = target; }
        for (int i = 1; i < lines.Length; i++)
        {
            int colon = lines[i].IndexOf(':');
            if (colon <= 0) continue;
            request.Headers[lines[i].Substring(0, colon).Trim()] = lines[i].Substring(colon + 1).Trim();
        }

        if (request.GetHeader("Transfer-Encoding").ToLowerInvariant().Contains("chunked")) { request.ErrorStatus = 411; return request; }
        long length = 0;
        string lengthText = request.GetHeader("Content-Length");
        if (lengthText.Length > 0 && !long.TryParse(lengthText, out length)) { request.ErrorStatus = 400; return request; }
        if (length < 0) { request.ErrorStatus = 400; return request; }
        if (length > MaxBodyBytes) { request.ErrorStatus = 413; return request; }

        byte[] body = new byte[length];
        int bodyStart = headerEnd + 4;
        int have = (int)Math.Min(length, (long)(all.Length - bodyStart));
        if (have > 0) Buffer.BlockCopy(all, bodyStart, body, 0, have);
        while (have < length)
        {
            int n = s.Read(body, have, (int)Math.Min(length - have, 1048576L));
            if (n <= 0) return null;
            have += n;
        }
        request.Body = body;
        return request;
    }
}
'@
    }

    # Uploads and downloads run on .NET worker threads (LiteraTransfer), so a big file never holds up the other requests - a
    # Word and an Outlook window can use the server at the same time.  If this cannot be compiled the server simply handles
    # transfers one at a time, exactly as before.
    $script:AddinTransferReady = $false
    $addinTransferSource = @'
using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;

// Uploads to and downloads from Litera on .NET worker threads.  PowerShell starts a transfer and keeps answering other
// requests; it collects the finished result later (Task.IsCompleted).  No PowerShell code runs on these threads, so there
// is no shared state to protect.  Every failure is caught and returned in the result - the tasks never fault.
public class LiteraTransferResult
{
    public int Status;
    public string Body = "";
    public string Error = "";
}

public static class LiteraTransfer
{
    public static Task<LiteraTransferResult> UploadAsync(HttpClient client, string url, string path, string fileName)
    {
        return Task.Run(async () =>
        {
            LiteraTransferResult result = new LiteraTransferResult();
            try
            {
                using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (MultipartFormDataContent form = new MultipartFormDataContent())
                {
                    StreamContent content = new StreamContent(stream);
                    content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
                    form.Add(content, "file", fileName);
                    using (HttpResponseMessage response = await client.PostAsync(url, form).ConfigureAwait(false))
                    {
                        result.Status = (int)response.StatusCode;
                        result.Body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    }
                }
            }
            catch (Exception ex) { result.Error = ex.GetBaseException().Message; }
            return result;
        });
    }

    public static Task<LiteraTransferResult> DownloadAsync(HttpClient client, string url, string destination)
    {
        return Task.Run(async () =>
        {
            LiteraTransferResult result = new LiteraTransferResult();
            try
            {
                using (HttpResponseMessage response = await client.GetAsync(url, HttpCompletionOption.ResponseHeadersRead).ConfigureAwait(false))
                {
                    result.Status = (int)response.StatusCode;
                    if (!response.IsSuccessStatusCode)
                    {
                        result.Body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                        return result;
                    }
                    using (FileStream target = new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    using (Stream source = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    {
                        await source.CopyToAsync(target).ConfigureAwait(false);
                    }
                }
            }
            catch (Exception ex) { result.Error = ex.GetBaseException().Message; }
            return result;
        });
    }
}
'@
    try {
        if (-not ('LiteraTransfer' -as [type])) { Add-Type -TypeDefinition $addinTransferSource -ReferencedAssemblies @([System.Net.Http.HttpClient].Assembly.Location) }
        $script:AddinTransferReady = $true
    } catch {
        Write-LiteraLog "Concurrent transfers are not available ($($_.Exception.Message)); uploads and downloads are handled one at a time." 'WARN'
    }

    # --- certificate (self-signed, localhost, trusted for the current user only) ---
    function Get-AddinCertificate {
        $subject = 'CN=Litera Compare Add-in (localhost)'
        $cert = Get-ChildItem -Path Cert:\CurrentUser\My | Where-Object { $_.Subject -eq $subject -and $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date).AddDays(30) } | Sort-Object NotAfter -Descending | Select-Object -First 1
        if (-not $cert) {
            Write-LiteraLog 'Creating a self-signed localhost certificate (valid 2 years, stored in your user certificate store).'
            $cert = New-SelfSignedCertificate -Subject $subject -DnsName 'localhost' -CertStoreLocation Cert:\CurrentUser\My -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -KeyExportPolicy NonExportable -NotAfter (Get-Date).AddYears(2)
        }
        $trusted = Get-ChildItem -Path Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $cert.Thumbprint } | Select-Object -First 1
        if (-not $trusted) {
            Write-LiteraLog 'Windows will now ask you to trust this certificate for your user account - choose Yes.' 'WARN'
            $publicCopy = Join-Path ([System.IO.Path]::GetTempPath()) ("litera-addin-{0}.cer" -f [guid]::NewGuid().ToString('N'))
            try {
                [void](Export-Certificate -Cert $cert -FilePath $publicCopy)
                [void](Import-Certificate -FilePath $publicCopy -CertStoreLocation Cert:\CurrentUser\Root)
            } finally { Remove-Item -LiteralPath $publicCopy -Force -ErrorAction SilentlyContinue }
        }
        return $cert
    }

    # --- connection to Litera: the Base URL and API key come from Settings only (config.json) -------------
    # The server re-reads them whenever Settings changes (see Invoke-AddinConfigReload), so no restart is needed.
    $script:AddinJobs = @{}
    $script:AddinResultFileIds = @{}
    $script:AddinClient = $null
    $script:AddinBaseUrl = ''
    $script:AddinCleanup = $false
    $script:AddinDeleteResults = $false
    $script:AddinConnected = $false
    $script:AddinProblem = ''
    $script:AddinConfigSignature = ''
    $script:AddinConfigStamp = $null
    # The comparison family is chosen from the file type: Word / PDF / text -> Documents, PowerPoint -> Presentations,
    # Excel -> Spreadsheets.  (The API accepts only these input types; both files must belong to the same family.)
    $addinFamilies = [ordered]@{
        document     = @{ Label = 'Word / PDF / text'; Phrase = 'a Word / PDF / text file'; Extensions = @($DocExtensions); TypeKeys = @('Documents (Word)') }
        presentation = @{ Label = 'PowerPoint'; Phrase = 'a PowerPoint file'; Extensions = @($PptExtensions); TypeKeys = @('Presentations - Inline', 'Presentations - Side by Side') }
        spreadsheet  = @{ Label = 'Excel'; Phrase = 'an Excel file'; Extensions = @($XlsExtensions); TypeKeys = @('Spreadsheets (Excel)') }
    }
    # How each type appears in GET /compare/comparison/info (the guide and the OpenAPI file spell the presentation types differently).
    $addinCapabilityNames = @{
        'Documents (Word)'             = @{ Exact = @('DocumentsComparison'); Generic = @() }
        'Presentations - Inline'       = @{ Exact = @('PresentationsComparisonInline'); Generic = @('PresentationComparison', 'PresentationsComparison') }
        'Presentations - Side by Side' = @{ Exact = @('PresentationsComparisonSideBySide'); Generic = @('PresentationComparison', 'PresentationsComparison') }
        'Spreadsheets (Excel)'         = @{ Exact = @('SpreadsheetsComparison'); Generic = @() }
    }
    $addinTypeKeys = @($ComparisonTypes | ForEach-Object { $_.Key })
    $script:AddinOfferedKeys = @()    # empty = capabilities unknown: try whatever is asked for
    $script:AddinOutputsByKey = @{}   # type key -> the 'type.format' values the tenant allows (missing = no restriction)

    function Get-AddinConfigSignature {
        # Everything a reload cares about, as one string: when it is unchanged nothing is reconnected.
        param($Config, $Addin)
        $apiKey = if ($Config -and $Config.ApiKey) { [string]$Config.ApiKey } else { '' }
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try { $keyHash = [BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($apiKey))) } finally { $sha.Dispose() }
        return ('{0}|{1}|{2}|{3}|{4}|{5}|{6}' -f [string]$Config.BaseUrl, $keyHash, [bool]$Config.CleanupUploadedFiles, [string]$Addin.Name, (Get-LiteraOutlookName -Addin $Addin), [int]$Addin.Port, [bool]$Config.DeleteResultFiles)
    }

    function Connect-AddinToLitera {
        # (Re)reads the connection settings, replaces the HTTP client and asks Litera which comparisons the tenant offers.
        $config = Get-AppConfig
        $baseUrl = if ($config -and $config.BaseUrl) { ([string]$config.BaseUrl).Trim().TrimEnd('/') } else { '' }
        $apiKey = if ($config -and $config.ApiKey) { ([string]$config.ApiKey).Trim() } else { '' }
        if ($script:AddinClient) { try { $script:AddinClient.Dispose() } catch { } }
        $script:AddinClient = $null
        $script:AddinBaseUrl = $baseUrl
        $script:AddinCleanup = [bool]($config -and $config.CleanupUploadedFiles)
        $script:AddinDeleteResults = [bool]($config -and $config.DeleteResultFiles)
        $script:AddinConnected = $false
        $script:AddinProblem = ''
        $script:AddinOfferedKeys = @()
        $script:AddinOutputsByKey = @{}
        $script:AddinConfigSignature = Get-AddinConfigSignature -Config $config -Addin $addinSettings

        if (-not $baseUrl -or -not $apiKey) {
            $script:AddinProblem = 'The Litera Base URL and API key are not set. Open the Litera Cloud Compare API tool > Settings, enter them and save.'
            Write-LiteraLog $script:AddinProblem 'WARN'
        } elseif (Test-LiteraBaseUrl -BaseUrl $baseUrl) {
            $script:AddinProblem = Test-LiteraBaseUrl -BaseUrl $baseUrl
            Write-LiteraLog $script:AddinProblem 'ERROR'
        } else {
            try {
                $script:AddinClient = New-LiteraHttpClient -ApiKey $apiKey
                $info = Invoke-LiteraGet -Client $script:AddinClient -Url "$baseUrl/compare/comparison/info"
                $script:AddinConnected = $true
                $reported = @($info.comparisons | Where-Object { $_ })
                $offered = New-Object System.Collections.Generic.List[string]
                foreach ($typeKey in $addinCapabilityNames.Keys) {
                    $names = $addinCapabilityNames[$typeKey]
                    $exactEntry = $reported | Where-Object { $names.Exact -contains [string]$_.type } | Select-Object -First 1
                    $genericEntry = $reported | Where-Object { $names.Generic -contains [string]$_.type } | Select-Object -First 1
                    $entry = if ($exactEntry) { $exactEntry } else { $genericEntry }
                    if (-not $entry) { continue }
                    $offered.Add($typeKey)
                    $script:AddinOutputsByKey[$typeKey] = @($entry.resultFiles | ForEach-Object { $resultType = [string]$_.type; foreach ($resultFormat in @($_.formats)) { "$resultType.$resultFormat".ToLowerInvariant() } })
                }
                if ($reported.Count -gt 0) { $script:AddinOfferedKeys = @($offered) }
                Write-LiteraLog "Connected to $baseUrl."
            } catch {
                $script:AddinProblem = "Could not reach the Litera API: $($_.Exception.Message)"
                Write-LiteraLog $script:AddinProblem 'ERROR'
            }
        }
    }

    Connect-AddinToLitera
    $script:AddinConfigStamp = (Get-Item -LiteralPath $ConfigPath -ErrorAction SilentlyContinue).LastWriteTimeUtc

    # --- request helpers -------------------------------------------------------
    $tokenBytes = New-Object byte[] 24
    $randomSource = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try { $randomSource.GetBytes($tokenBytes) } finally { $randomSource.Dispose() }
    $script:AddinToken = -join ($tokenBytes | ForEach-Object { $_.ToString('x2') })

    function Update-AddinAssets {
        # (Re)builds everything served from memory - the task pane page (with the add-in name) and the manifests - and refreshes
        # manifest files you have already generated.  Never creates a manifest file you did not ask for.
        $script:manifestFolder = Get-LiteraManifestFolder -Addin $addinSettings
        $script:wordManifestFolder = Get-LiteraWordManifestFolder -Addin $addinSettings
        $assets = @{}
        $assets['/taskpane.html'] = @{ Type = 'text/html; charset=utf-8'; Bytes = [System.Text.Encoding]::UTF8.GetBytes($AddinHtml.Replace('__TOKEN__', $script:AddinToken).Replace('__ADDIN_NAME__', [System.Net.WebUtility]::HtmlEncode([string]$addinSettings.Name))) }
        $assets['/taskpane.css'] = @{ Type = 'text/css; charset=utf-8'; Bytes = [System.Text.Encoding]::UTF8.GetBytes($AddinCss) }
        $assets['/taskpane.js'] = @{ Type = 'application/javascript; charset=utf-8'; Bytes = [System.Text.Encoding]::UTF8.GetBytes($AddinJs) }
        [void](Write-LiteraAddinManifest -Folder $script:wordManifestFolder -Origin $addinOrigin -Name $addinSettings.Name -OnlyIfExists)
        try { [void](Write-LiteraOutlookManifest -Folder (Get-LiteraOutlookManifestFolder -Addin $addinSettings) -Origin $addinOrigin -Name (Get-LiteraOutlookName -Addin $addinSettings) -OnlyIfExists) } catch { Write-LiteraLog "Could not write the Outlook manifest: $($_.Exception.Message)" 'WARN' }
        $assets['/manifest.xml'] = @{ Type = 'application/xml; charset=utf-8'; Bytes = [System.Text.Encoding]::UTF8.GetBytes((New-LiteraAddinManifestText -Origin $addinOrigin -Name $addinSettings.Name)) }
        $assets['/manifest-outlook.xml'] = @{ Type = 'application/xml; charset=utf-8'; Bytes = [System.Text.Encoding]::UTF8.GetBytes((New-LiteraOutlookManifestText -Origin $addinOrigin -Name (Get-LiteraOutlookName -Addin $addinSettings))) }
        foreach ($size in $AddinIcons.Keys) { $assets["/assets/icon-$size.png"] = @{ Type = 'image/png'; Bytes = [Convert]::FromBase64String($AddinIcons[$size]) } }
        $script:addinAssets = $assets
    }
    Update-AddinAssets

    function Invoke-AddinConfigReload {
        # Picks up Settings changes (Base URL, API key, clean-up option, add-in names) without restarting the server.  A changed
        # port cannot be applied to a running listener, so it is reported instead.
        try {
            $stamp = (Get-Item -LiteralPath $ConfigPath -ErrorAction SilentlyContinue).LastWriteTimeUtc
            if (-not $stamp -or $stamp -eq $script:AddinConfigStamp) { return }
            $script:AddinConfigStamp = $stamp
            $newSettings = Get-LiteraAddinSettings
            $signature = Get-AddinConfigSignature -Config (Get-AppConfig) -Addin $newSettings
            if ($signature -eq $script:AddinConfigSignature) { return }
            Write-LiteraLog 'Settings changed - reloading them (no restart needed).'
            $script:addinSettings = $newSettings
            if ([int]$newSettings.Port -ne [int]$Port) {
                Write-LiteraLog "The port was changed to $($newSettings.Port); the server keeps listening on $Port until it is restarted." 'WARN'
                if ($trayIcon) { $trayIcon.ShowBalloonTip(4000, [string]$newSettings.Name, "Restart the server to use the new port $($newSettings.Port).", [System.Windows.Forms.ToolTipIcon]::Warning) }
            }
            Connect-AddinToLitera
            Update-AddinAssets
            if ($trayIcon) { $trayText = "$($newSettings.Name) - $addinOrigin"; $trayIcon.Text = $trayText.Substring(0, [Math]::Min(63, $trayText.Length)) }
        } catch {
            Write-LiteraLog "Reloading the settings failed: $($_.Exception.Message)" 'WARN'
        }
    }

    $addinContentTypes = @{
        pdf = 'application/pdf'; html = 'text/html; charset=utf-8'; json = 'application/json; charset=utf-8'; txt = 'text/plain; charset=utf-8'
        docx = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'; docm = 'application/vnd.ms-word.document.macroEnabled.12'
        doc = 'application/msword'; rtf = 'application/rtf'
    }
    $addinInlineFormats = @('pdf', 'html', 'json', 'txt')

    function Get-AddinQuery {
        param([string]$Query)
        $map = @{}
        foreach ($pair in @($Query -split '&')) {
            if (-not $pair) { continue }
            $parts = $pair -split '=', 2
            $key = [System.Uri]::UnescapeDataString($parts[0].Replace('+', ' '))
            $map[$key] = if ($parts.Count -gt 1) { [System.Uri]::UnescapeDataString($parts[1].Replace('+', ' ')) } else { '' }
        }
        return $map
    }

    function Get-AddinReason {
        param([int]$Status)
        switch ($Status) {
            200 { 'OK' } 201 { 'Created' } 204 { 'No Content' } 400 { 'Bad Request' } 401 { 'Unauthorized' } 403 { 'Forbidden' }
            404 { 'Not Found' } 405 { 'Method Not Allowed' } 411 { 'Length Required' } 413 { 'Payload Too Large' }
            431 { 'Request Header Fields Too Large' } 502 { 'Bad Gateway' } default { 'Internal Server Error' }
        }
    }

    function Send-AddinBytes {
        param($Connection, [int]$Status, [string]$ContentType, [byte[]]$Body, [string[]]$Headers = @())
        $Connection.SendBytes($Status, (Get-AddinReason $Status), $ContentType, $Body, $Headers)
    }

    function Send-AddinJson {
        param($Connection, [int]$Status, $Data)
        $json = ConvertTo-Json -InputObject $Data -Depth 8 -Compress
        Send-AddinBytes -Connection $Connection -Status $Status -ContentType 'application/json; charset=utf-8' -Body ([System.Text.Encoding]::UTF8.GetBytes($json))
    }

    function Send-AddinError {
        param($Connection, [int]$Status, [string]$Message)
        Send-AddinJson -Connection $Connection -Status $Status -Data ([ordered]@{ error = $Message })
    }

    function Get-AddinJsonBody {
        param($Request)
        if (-not $Request.Body -or $Request.Body.Length -eq 0) { throw 'The request body is empty.' }
        try { return [System.Text.Encoding]::UTF8.GetString($Request.Body) | ConvertFrom-Json } catch { throw 'The request body is not valid JSON.' }
    }

    function Get-LiteraDocumentKind {
        param([string]$FileName)
        switch ([System.IO.Path]::GetExtension($FileName).TrimStart('.').ToLowerInvariant()) { 'pdf' { 'PDF' } 'txt' { 'Text' } default { 'Word' } }
    }

    function Get-AddinPresetInfo {
        # For the task pane: the presets of the comparison type this server uses for each kind of file, and the default of each.
        $store = Read-LiteraPresetStore
        $items = New-Object System.Collections.Generic.List[object]
        $defaults = [ordered]@{}
        foreach ($family in $addinFamilies.Keys) {
            $typeDef = Select-AddinTypeDef -Family $family
            if (-not $typeDef) { continue }
            $defaultName = Get-LiteraDefaultPresetName -TypeKey $typeDef.Key
            if ($defaultName) { $defaults[$family] = $defaultName }
            foreach ($preset in @($store.Presets | Where-Object { $_.Type -eq $typeDef.Key } | Sort-Object Name)) {
                $items.Add([ordered]@{ name = $preset.Name; family = $family; type = $preset.Type; isDefault = ($defaultName -and $defaultName -ieq $preset.Name) })
            }
        }
        return [ordered]@{ presets = @($items.ToArray()); defaults = $defaults }
    }

    function Get-AddinFamily {
        # 'document' | 'presentation' | 'spreadsheet' for a file name, or $null when the API cannot compare that type.
        param([string]$FileName)
        $extension = [System.IO.Path]::GetExtension($FileName).TrimStart('.').ToLowerInvariant()
        foreach ($family in $addinFamilies.Keys) { if ($addinFamilies[$family].Extensions -contains $extension) { return $family } }
        return $null
    }

    function Select-AddinTypeDef {
        # The comparison type to use for a family: the first one this tenant offers (Inline before Side by Side).
        param([string]$Family)
        foreach ($key in $addinFamilies[$Family].TypeKeys) {
            if (@($script:AddinOfferedKeys).Count -eq 0 -or @($script:AddinOfferedKeys) -contains $key) {
                return $ComparisonTypes | Where-Object { $_.Key -eq $key } | Select-Object -First 1
            }
        }
        return $null
    }

    function Get-AddinDefaultOutputs {
        # A comparison only produces the result files requested when it is created (resultFiles is optional, but
        # without it nothing is generated, and there is no call to add files later).  The Save As menu offers these,
        # so all of them are requested together, limited to what the tenant supports for this comparison type.
        param($TypeDef)
        $wanted = switch ($TypeDef.Key) {
            'Documents (Word)' { @(
                @{ type = 'Redline'; format = 'pdf' }
                @{ type = 'Redline'; format = 'docx' }
                @{ type = 'RedlineWithTrackedChanges'; format = 'docx' }
                @{ type = 'RedlinePages'; format = 'pdf' }) }
            'Presentations - Inline' { @(
                @{ type = 'Redline'; format = 'pdf' }
                @{ type = 'Redline'; format = 'pptx' }) }
            'Presentations - Side by Side' { @(@{ type = 'Redline'; format = 'pdf' }) }
            'Spreadsheets (Excel)' { @(@{ type = 'Redline'; format = 'xlsx' }) }
            default { @(@{ type = 'Redline'; format = 'pdf' }) }
        }
        $allowed = @($script:AddinOutputsByKey[$TypeDef.Key])
        if ($allowed.Count -gt 0) {
            $limited = @($wanted | Where-Object { $allowed -contains ("$($_.type).$($_.format)").ToLowerInvariant() })
            if ($limited.Count -gt 0) { return $limited }
        }
        return @($wanted | Select-Object -First 1)
    }

    # --- transfers that finish later ---------------------------------------------------------------------------------
    # The main loop answers requests one at a time.  A transfer to or from Litera can take minutes, so it is handed to a .NET
    # worker thread and parked here; the loop keeps serving other requests and collects the finished transfers with
    # Complete-AddinPending.  Plain named functions (no closures) so everything stays in this script's scope.
    $script:AddinPending = New-Object System.Collections.Generic.List[object]
    $script:AddinDeferred = $false     # set by a handler that answers later: the loop must not close its connection yet
    $addinMaxPending = 8

    function Get-AddinErrorText {
        # A short, readable text for the task pane: the title and trace id of a JSON problem report, else the first 300 characters.
        param([string]$Body)
        $problem = $null
        if ($Body) { try { $problem = $Body | ConvertFrom-Json -ErrorAction Stop } catch { $problem = $null } }
        if ($problem -and $problem.title) {
            $traceMatch = [regex]::Match([string]$problem.traceId, '^00-([0-9a-fA-F]{32})-')
            $trace = if ($traceMatch.Success) { " (Trace ID: $($traceMatch.Groups[1].Value))" } elseif ($problem.traceId) { " (Trace ID: $($problem.traceId))" } else { '' }
            return ("$($problem.title)$trace").Trim()
        }
        $flat = (([string]$Body) -replace '\s+', ' ').Trim()
        return $flat.Substring(0, [Math]::Min(300, $flat.Length))
    }

    function Complete-AddinUpload {
        param($Item)
        $result = $Item.Task.Result
        if ($result.Error) { throw "The upload to Litera failed: $($result.Error)" }
        $status = [int]$result.Status
        if ($status -eq 429 -or $status -eq 503) {
            # Litera asked us to slow down: repeat through the retrying (blocking) path - rare.
            Write-LiteraLog "Litera answered the upload with HTTP $status; retrying." 'WARN'
            $uploaded = Invoke-LiteraUpload -Client $script:AddinClient -Url "$script:AddinBaseUrl/compare/storage/files" -FilePath $Item.TempPath
        } elseif ($status -lt 200 -or $status -ge 300) {
            throw "Litera rejected the upload (HTTP $status): $(Get-AddinErrorText $result.Body)"
        } else {
            try { $uploaded = $result.Body | ConvertFrom-Json } catch { throw 'Litera answered the upload with something this tool does not understand.' }
        }
        Write-LiteraLog "Uploaded '$($Item.Name)' -> fileId=$($uploaded.id)"
        Send-AddinJson $Item.Connection 201 ([ordered]@{ id = [string]$uploaded.id; name = [string]$uploaded.name })
    }

    function Complete-AddinDownload {
        param($Item)
        $result = $Item.Task.Result
        if ($result.Error) { throw "The download from Litera failed: $($result.Error)" }
        $status = [int]$result.Status
        if ($status -lt 200 -or $status -ge 300) { throw "Litera could not provide the file (HTTP $status): $(Get-AddinErrorText $result.Body)" }
        $Item.Connection.SendFile(200, 'OK', $Item.ContentType, $Item.Target, [string[]]$Item.Headers)
    }

    function Complete-AddinPending {
        # Answers every parked transfer that has finished and cleans up after it.
        for ($index = $script:AddinPending.Count - 1; $index -ge 0; $index--) {
            $item = $script:AddinPending[$index]
            if (-not $item.Task.IsCompleted) { continue }
            $script:AddinPending.RemoveAt($index)
            try {
                switch ($item.Kind) {
                    'upload' { Complete-AddinUpload -Item $item }
                    'download' { Complete-AddinDownload -Item $item }
                }
            } catch {
                Write-LiteraLog "A $($item.Kind) failed: $($_.Exception.Message)" 'ERROR'
                try { Send-AddinError $item.Connection 502 $_.Exception.Message } catch { }
            } finally {
                if ($item.WorkFolder) { Remove-Item -LiteralPath $item.WorkFolder -Recurse -Force -ErrorAction SilentlyContinue }
                $item.Connection.Close()
            }
        }
    }

    function Invoke-AddinUpload {
        param($Connection, $Request, [hashtable]$Query)
        $name = ConvertTo-SafeFileName ([string]$Query['name']) 'document.docx'
        if (-not $Request.Body -or $Request.Body.Length -eq 0) { Send-AddinError $Connection 400 'The uploaded file is empty.'; return }
        $workFolder = Join-Path (Join-Path ([System.IO.Path]::GetTempPath()) 'LiteraAddin') ([guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $workFolder -Force | Out-Null
        $parked = $false
        try {
            $tempPath = Join-Path $workFolder $name
            [System.IO.File]::WriteAllBytes($tempPath, $Request.Body)
            $Request.Body = $null
            Assert-LiteraInputFile -Path $tempPath -AllowedExtensions @($DocExtensions + $PptExtensions + $XlsExtensions) -Label 'File'
            Write-LiteraLog "Uploading '$name' to Litera."
            $url = "$script:AddinBaseUrl/compare/storage/files"
            if ($script:AddinTransferReady -and $script:AddinPending.Count -lt $addinMaxPending) {
                $task = [LiteraTransfer]::UploadAsync($script:AddinClient, $url, $tempPath, $name)
                $script:AddinPending.Add([pscustomobject]@{ Kind = 'upload'; Connection = $Connection; Task = $task; WorkFolder = $workFolder; TempPath = $tempPath; Name = $name })
                $parked = $true
                $script:AddinDeferred = $true
                return
            }
            $uploaded = Invoke-LiteraUpload -Client $script:AddinClient -Url $url -FilePath $tempPath
            Send-AddinJson $Connection 201 ([ordered]@{ id = [string]$uploaded.id; name = [string]$uploaded.name })
        } finally {
            if (-not $parked) { Remove-Item -LiteralPath $workFolder -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }

    function Invoke-AddinCreateComparison {
        param($Connection, $Request)
        $payload = Get-AddinJsonBody -Request $Request
        foreach ($required in 'originalId', 'modifiedId') {
            if ([string]::IsNullOrWhiteSpace([string]$payload.$required)) { throw "'$required' is required." }
        }
        # Word / PDF / text, PowerPoint and Excel each use their own comparison type; the two files must be of the same kind.
        $originalFamily = Get-AddinFamily -FileName ([string]$payload.originalName)
        $modifiedFamily = Get-AddinFamily -FileName ([string]$payload.modifiedName)
        foreach ($check in @(@{ Name = [string]$payload.originalName; Family = $originalFamily }, @{ Name = [string]$payload.modifiedName; Family = $modifiedFamily })) {
            if (-not $check.Family) { throw "'$($check.Name)' is not a supported file type." }
        }
        if ($originalFamily -ne $modifiedFamily) {
            throw "These files cannot be compared with each other: the original is $($addinFamilies[$originalFamily].Phrase) and the modified is $($addinFamilies[$modifiedFamily].Phrase). Choose two of the same kind."
        }
        $typeDef = Select-AddinTypeDef -Family $originalFamily
        if (-not $typeDef) { throw "$($addinFamilies[$originalFamily].Label) comparison is not offered for this Litera tenant." }

        $outputs = @($payload.outputs | Where-Object { $_ -and $_.type -and $_.format })
        $allowedOutputs = @($script:AddinOutputsByKey[$typeDef.Key])
        if ($outputs.Count -gt 0 -and $allowedOutputs.Count -gt 0) {
            $kept = @($outputs | Where-Object { $allowedOutputs -contains ("$($_.type).$($_.format)").ToLowerInvariant() })
            foreach ($dropped in @($outputs | Where-Object { $kept -notcontains $_ })) { Write-LiteraLog "Result $($dropped.type).$($dropped.format) is not offered for $($typeDef.Key) by this tenant - not requested." 'WARN' }
            if ($kept.Count -eq 0) { throw "None of the chosen results is offered for $($typeDef.Key) by this Litera tenant." }
            $outputs = $kept
        }
        if ($outputs.Count -eq 0) { $outputs = @(Get-AddinDefaultOutputs -TypeDef $typeDef) }
        $extra = (@($outputs | Select-Object -Skip 1 | ForEach-Object { "$($_.type).$($_.format)" }) -join ',')
        $resultName = 'ComparisonResult'
        $requests = Get-LiteraResultRequests -TypeDef $typeDef -PrimaryType ([string]$outputs[0].type) -PrimaryFormat ([string]$outputs[0].format) -ResultName $resultName -AdditionalOutputs $extra

        $original = [ordered]@{ fileId = [string]$payload.originalId }
        $modified = [ordered]@{ fileId = [string]$payload.modifiedId }
        if ($payload.originalName) { $original.reportName = [string]$payload.originalName }
        if ($payload.modifiedName) { $modified.reportName = [string]$payload.modifiedName }
        if ($payload.originalPassword) { $original.passwordOpen = [string]$payload.originalPassword }
        if ($payload.modifiedPassword) { $modified.passwordOpen = [string]$payload.modifiedPassword }
        $body = [ordered]@{ original = $original; modified = $modified; resultFiles = @($requests) }

        # Word-Word, Word-PDF, PDF-Word and PDF-PDF all use the Documents endpoint; only PDF options need settings.
        $originalKind = Get-LiteraDocumentKind -FileName ([string]$payload.originalName)
        $modifiedKind = Get-LiteraDocumentKind -FileName ([string]$payload.modifiedName)
        Write-LiteraLog "Comparison: $($typeDef.Key) ($originalKind to $modifiedKind)"
        # settingsOverride = the default preset of this comparison type (always) + the preset picked in the task pane, with the
        # PDF options of the page (if any) on top.  Nothing is sent when none of them has a value.
        $overrides = Resolve-LiteraPresetSettings -TypeKey $typeDef.Key -PresetName ([string]$payload.preset) -LogFn { param($message) Write-LiteraLog $message }
        if ($originalFamily -eq 'document' -and $payload.settings -and ($originalKind -eq 'PDF' -or $modifiedKind -eq 'PDF')) {
            $pdfOptions = [ordered]@{}
            $ocrMode = [string]$payload.settings.ocrMode
            if ($ocrMode -and $ocrMode -ne 'Auto') {
                if (@('AlwaysNormal', 'AlwaysOnlyText', 'AlwaysFullPage', 'Never') -notcontains $ocrMode) { throw "Unknown OCR mode '$ocrMode'." }
                $pdfOptions['Pdf_OcrMode'] = $ocrMode
            }
            if ($null -ne $payload.settings.convertWordToPdfFirst -and -not [bool]$payload.settings.convertWordToPdfFirst) { $pdfOptions['Pdf_ConvertWordToPdfFirst'] = $false }
            $overrides = Merge-LiteraSettings -Base $overrides -Overlay $pdfOptions
        }
        if ($overrides.Count -gt 0) {
            $overrideObject = [pscustomobject]$overrides
            foreach ($warning in @(Test-LiteraSettingsOverride -TypeKey $typeDef.Key -Settings $overrideObject)) { Write-LiteraLog "WARNING: $warning" 'WARN' }
            $body.settingsOverride = $overrideObject
        }

        Write-LiteraLog "POST $($typeDef.CreatePath) (outputs: $(@($requests).Count))"
        $createUrl = "$script:AddinBaseUrl$($typeDef.CreatePath)"
        try {
            $created = Invoke-LiteraPostJson -Client $script:AddinClient -Url $createUrl -JsonBody ($body | ConvertTo-Json -Depth 6)
        } catch {
            # An unsupported type/format combination for these inputs is a 400; fall back to the one result that always applies.
            if (@($requests).Count -le 1 -or $_.Exception.Message -notmatch ' 400 ') { throw }
            Write-LiteraLog "The service rejected the full result set ($($_.Exception.Message)); retrying with $($outputs[0].type) $($outputs[0].format) only." 'WARN'
            $body.resultFiles = @(Get-LiteraResultRequests -TypeDef $typeDef -PrimaryType ([string]$outputs[0].type) -PrimaryFormat ([string]$outputs[0].format) -ResultName $resultName)
            $created = Invoke-LiteraPostJson -Client $script:AddinClient -Url $createUrl -JsonBody ($body | ConvertTo-Json -Depth 6)
        }
        $id = [string]$created.id
        $statusUrl = "$script:AddinBaseUrl$([string]::Format($typeDef.StatusPath, $id))"
        $sourceIds = @([string]$payload.originalId, [string]$payload.modifiedId)
        $script:AddinJobs[$id] = @{ StatusUrl = $statusUrl; SourceIds = $sourceIds; LastPoll = [datetime]::MinValue; Cached = $null; Cleaned = $false; Errors = 0 }
        Add-LiteraJob -Id $id -TypeKey $typeDef.Key -StatusUrl $statusUrl -OriginalName ([string]$payload.originalName) -ModifiedName ([string]$payload.modifiedName) -ResultName $resultName -SourceFileIds $sourceIds
        Write-LiteraLog "Comparison created -> id=$id"
        Send-AddinJson $Connection 201 ([ordered]@{ id = $id })
    }

    function Get-AddinResultFiles {
        # The result files of a finished comparison, in the shape the page uses.  Only ids returned here can be downloaded.
        param($Status)
        foreach ($file in @($Status.resultFiles | Where-Object { $_ })) {
            if ($file.fileId) { $script:AddinResultFileIds[[string]$file.fileId] = $true }
            [ordered]@{ type = [string]$file.type; format = [string]$file.format; status = [string]$file.status; fileId = [string]$file.fileId; name = [string]$file.name; error = [string]$file.errorDescription }
        }
    }

    function Get-AddinRecentList {
        # Comparisons (Word / PDF, PowerPoint, Excel) from the local run history (jobs.json - the add-in and the WPF tool both write to it) that are
        # still inside the server's 48-hour retention window.
        $cutoff = (Get-Date).AddHours(-48)
        $allJobs = @(Read-LiteraJobs)
        if ($allJobs.Count -eq 0) { Write-LiteraLog "History: no entries in $JobsPath (exists: $(Test-Path -LiteralPath $JobsPath))." }
        $items = foreach ($job in @($allJobs)) {
            if ($addinTypeKeys -notcontains [string]$job.type -or [string]$job.state -eq 'Failed') { continue }
            try { $created = [datetime]$job.createdAt } catch { Write-LiteraLog "History: skipped entry $($job.id) - unreadable date '$($job.createdAt)'." 'WARN'; continue }
            if ($created -le $cutoff) { continue }
            [ordered]@{ id = [string]$job.id; original = [string]$job.originalName; modified = [string]$job.modifiedName; createdAt = $created.ToUniversalTime().ToString('o') }
        }
        return @($items | Sort-Object { $_.createdAt } -Descending | Select-Object -First 50)
    }

    function Get-AddinRecentResult {
        # Re-reads a past comparison's result list from Litera so its files can be saved again.
        param([string]$Id)
        $job = @(Read-LiteraJobs) | Where-Object { [string]$_.id -eq $Id } | Select-Object -First 1
        if (-not $job -or $addinTypeKeys -notcontains [string]$job.type) { throw 'Unknown comparison.' }
        $statusUrl = [string]$job.statusUrl
        # jobs.json is an editable local file: never send the API key anywhere but the configured Litera base URL.
        if (-not $statusUrl.StartsWith("$script:AddinBaseUrl/", [System.StringComparison]::OrdinalIgnoreCase)) { throw 'That history entry belongs to a different Litera server.' }
        try { $status = Invoke-LiteraGet -Client $script:AddinClient -Url $statusUrl }
        catch {
            if ($_.Exception.Message -match ' 404 ') { throw 'This comparison has expired on the Litera server.' }
            throw
        }
        if ((Resolve-LiteraComparisonStatus -Status $status) -ne 'Completed') { return [ordered]@{ state = 'Processing' } }
        return [ordered]@{ state = 'Completed'; files = @(Get-AddinResultFiles -Status $status); expireAt = [string]$status.expireAt }
    }

    function Get-AddinComparisonState {
        # Throttled to one Litera request per comparison every 5 seconds, whatever the page does.
        param([string]$Id)
        $job = $script:AddinJobs[$Id]
        if ($null -ne $job.Cached -and ($job.Cached.state -ne 'Processing' -or ((Get-Date) - $job.LastPoll).TotalSeconds -lt 5)) { return $job.Cached }
        $job.LastPoll = Get-Date
        try {
            $status = Invoke-LiteraGet -Client $script:AddinClient -Url $job.StatusUrl
            if ((Resolve-LiteraComparisonStatus -Status $status) -eq 'Completed') {
                $files = @(Get-AddinResultFiles -Status $status)
                $state = [ordered]@{ state = 'Completed'; files = $files; expireAt = [string]$status.expireAt }
                Set-LiteraJobState -Id $Id -State 'Completed'
            } else {
                $state = [ordered]@{ state = 'Processing' }
            }
            $job.Errors = 0
        } catch {
            $message = $_.Exception.Message
            if ($message -like 'Comparison failed:*' -or $message -like 'Unexpected comparison status*') {
                $state = [ordered]@{ state = 'Failed'; message = $message }
            } else {
                # Network hiccups and 5xx answers must not fail a comparison that is still running on the server.
                $job.Errors++
                if ($job.Errors -ge 4) { $state = [ordered]@{ state = 'Failed'; message = "Could not read the comparison status: $message" } }
                else { $state = [ordered]@{ state = 'Processing'; warning = $message }; return $state }
            }
        }
        $job.Cached = $state
        # Source files are removed only once the comparison has really finished (never on Stop / time-out).
        if ($script:AddinCleanup -and -not $job.Cleaned -and $state.state -ne 'Processing') {
            $job.Cleaned = $true
            Remove-LiteraUploadedFiles -Client $script:AddinClient -BaseUrl $script:AddinBaseUrl -FileIds $job.SourceIds -LogFn { param($message) Write-LiteraLog $message }
        }
        return $state
    }

    function Invoke-AddinFileDownload {
        param($Connection, [string]$FileId, [hashtable]$Query)
        if (-not $script:AddinResultFileIds.ContainsKey($FileId)) { Send-AddinError $Connection 404 'Unknown result file.'; return }
        $name = ConvertTo-SafeFileName ([string]$Query['name']) 'result'
        $extension = [System.IO.Path]::GetExtension($name).TrimStart('.').ToLowerInvariant()
        $contentType = if ($addinContentTypes.ContainsKey($extension)) { $addinContentTypes[$extension] } else { 'application/octet-stream' }
        $inline = ([string]$Query['disp'] -eq 'inline') -and ($addinInlineFormats -contains $extension)
        $asciiName = [regex]::Replace($name, '[^A-Za-z0-9._ -]', '_')
        $disposition = "$(if ($inline) { 'inline' } else { 'attachment' }); filename=`"$asciiName`"; filename*=UTF-8''$([System.Uri]::EscapeDataString($name))"
        $headers = @("Content-Disposition: $disposition")
        # Result files come from document content: never let an HTML result run scripts or load anything.
        if ($extension -eq 'html') { $headers += "Content-Security-Policy: sandbox; default-src 'none'; img-src data:; style-src 'unsafe-inline'" }

        $workFolder = Join-Path (Join-Path ([System.IO.Path]::GetTempPath()) 'LiteraAddin') ([guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $workFolder -Force | Out-Null
        $parked = $false
        try {
            $target = Join-Path $workFolder $name
            $url = "$script:AddinBaseUrl/compare/storage/files/$([System.Uri]::EscapeDataString($FileId))/download"
            if ($script:AddinTransferReady -and $script:AddinPending.Count -lt $addinMaxPending) {
                $task = [LiteraTransfer]::DownloadAsync($script:AddinClient, $url, $target)
                $script:AddinPending.Add([pscustomobject]@{ Kind = 'download'; Connection = $Connection; Task = $task; WorkFolder = $workFolder; Target = $target; ContentType = $contentType; Headers = @($headers) })
                $parked = $true
                $script:AddinDeferred = $true
                return
            }
            Invoke-LiteraDownload -Client $script:AddinClient -Url $url -SaveAsPath $target
            $Connection.SendFile(200, 'OK', $contentType, $target, [string[]]$headers)
        } finally {
            if (-not $parked) { Remove-Item -LiteralPath $workFolder -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }

    function Invoke-AddinReleaseFile {
        # The task pane has saved, opened or attached this result.  When "Delete results" is on in Settings, the server removes
        # its copy on the Litera side now (only ids this server handed out can be released).
        param($Connection, [string]$FileId)
        if (-not $script:AddinResultFileIds.ContainsKey($FileId)) { Send-AddinError $Connection 404 'Unknown result file.'; return }
        if (-not $script:AddinDeleteResults) { Send-AddinJson $Connection 200 ([ordered]@{ deleted = $false }); return }
        try {
            $code = Invoke-LiteraDelete -Client $script:AddinClient -Url "$script:AddinBaseUrl/compare/storage/files/$([System.Uri]::EscapeDataString($FileId))"
            $script:AddinResultFileIds.Remove($FileId)
            Write-LiteraLog "Deleted the server copy of result file $FileId (HTTP $code)."
            Send-AddinJson $Connection 200 ([ordered]@{ deleted = $true })
        } catch {
            Write-LiteraLog "Could not delete the server copy of result file ${FileId}: $($_.Exception.Message)" 'WARN'
            Send-AddinJson $Connection 200 ([ordered]@{ deleted = $false; error = $_.Exception.Message })
        }
    }

    function Invoke-AddinRequest {
        param($Connection)
        $request = $Connection.Request
        if ($request.ErrorStatus -ne 0) {
            $problem = if ($request.ErrorStatus -eq 413) { 'The file is larger than the 150 MB limit Litera accepts.' } else { 'The request could not be read.' }
            Send-AddinError $Connection $request.ErrorStatus $problem
            return
        }

        # Only this origin may talk to the server (blocks DNS-rebinding and other local web pages).
        $hostHeader = $request.GetHeader('Host')
        if ($hostHeader -ne "localhost:$Port") { Send-AddinError $Connection 403 'Unexpected Host header.'; return }
        $originHeader = $request.GetHeader('Origin')
        if ($originHeader -and $originHeader -ne $addinOrigin) { Send-AddinError $Connection 403 'Unexpected Origin.'; return }

        $path = $request.Path
        $query = Get-AddinQuery -Query $request.Query
        $method = $request.Method
        Write-LiteraLog "$method $path" 'HTTP'

        if ($path -eq '/') { $path = '/taskpane.html' }
        if ($method -eq 'GET' -and $addinAssets.ContainsKey($path)) {
            $asset = $addinAssets[$path]
            Send-AddinBytes -Connection $Connection -Status 200 -ContentType $asset.Type -Body $asset.Bytes
            return
        }

        if (-not $path.StartsWith('/api/')) { Send-AddinError $Connection 404 'Not found.'; return }
        $givenToken = $request.GetHeader('X-Addin-Token')
        if (-not $givenToken) { $givenToken = [string]$query['t'] }
        if ($givenToken -cne $script:AddinToken) { Send-AddinError $Connection 401 'Missing or invalid session token - reload the add-in.'; return }

        if ($path -ne '/api/config' -and -not $script:AddinClient) {
            Send-AddinError $Connection 503 $(if ($script:AddinProblem) { $script:AddinProblem } else { 'The Litera connection is not configured. Open Settings in the Litera Cloud Compare API tool.' })
            return
        }

        try {
            if ($method -eq 'GET' -and $path -eq '/api/config') {
                Send-AddinJson $Connection 200 ([ordered]@{ connected = $script:AddinConnected; baseUrl = $script:AddinBaseUrl; offered = @($script:AddinOfferedKeys); name = [string]$addinSettings.Name; problem = $script:AddinProblem; deleteResults = $script:AddinDeleteResults; version = $AddinVersion })
            }
            elseif ($method -eq 'POST' -and $path -eq '/api/upload') { Invoke-AddinUpload -Connection $Connection -Request $request -Query $query }
            elseif ($method -eq 'POST' -and $path -eq '/api/compare') { Invoke-AddinCreateComparison -Connection $Connection -Request $request }
            elseif ($method -eq 'GET' -and $path -eq '/api/presets') { Send-AddinJson $Connection 200 (Get-AddinPresetInfo) }
            elseif ($method -eq 'GET' -and $path -eq '/api/recent') { Send-AddinJson $Connection 200 ([ordered]@{ items = @(Get-AddinRecentList) }) }
            elseif ($method -eq 'GET' -and $path -like '/api/recent/*') {
                Send-AddinJson $Connection 200 (Get-AddinRecentResult -Id ([System.Uri]::UnescapeDataString($path.Substring('/api/recent/'.Length))))
            }
            elseif ($method -eq 'GET' -and $path -like '/api/compare/*') {
                $id = [System.Uri]::UnescapeDataString($path.Substring('/api/compare/'.Length))
                if (-not $script:AddinJobs.ContainsKey($id)) { Send-AddinError $Connection 404 'Unknown comparison.'; return }
                Send-AddinJson $Connection 200 (Get-AddinComparisonState -Id $id)
            }
            elseif ($method -eq 'POST' -and $path -like '/api/files/*/release') {
                $prefix = '/api/files/'
                Invoke-AddinReleaseFile -Connection $Connection -FileId ([System.Uri]::UnescapeDataString($path.Substring($prefix.Length, $path.Length - $prefix.Length - '/release'.Length)))
            }
            elseif ($method -eq 'GET' -and $path -like '/api/files/*') {
                Invoke-AddinFileDownload -Connection $Connection -FileId ([System.Uri]::UnescapeDataString($path.Substring('/api/files/'.Length))) -Query $query
            }
            else { Send-AddinError $Connection 404 'Not found.' }
        } catch {
            Write-LiteraLog "$method $path failed: $($_.Exception.Message)" 'ERROR'
            Send-AddinError $Connection 502 $_.Exception.Message
        }
    }

    # --- run --------------------------------------------------------------------
    try {
        $serverCertificate = Get-AddinCertificate
        $server = New-Object LiteraHttpsServer($Port, $serverCertificate)
        $server.Start()
    } catch {
        Write-LiteraLog "Server could not start on https://localhost:$Port - is another program using that port, or was the certificate prompt declined? Change the port in Settings (or use -Port). ($($_.Exception.Message))" 'ERROR'
        Remove-Item -LiteralPath $ServerPidPath -Force -ErrorAction SilentlyContinue
        exit 1
    }

    # The localhost certificate lasts two years.  Starting the server renews it automatically when fewer than 30 days are left
    # (Get-AddinCertificate), but a server that runs for months never restarts, so it warns - in the log and from the tray.
    $script:AddinCertExpiry = $serverCertificate.NotAfter
    function Invoke-AddinCertificateCheck {
        $daysLeft = [int][Math]::Floor(($script:AddinCertExpiry - (Get-Date)).TotalDays)
        if ($daysLeft -gt 30) { return }
        $message = if ($daysLeft -lt 0) { 'The localhost certificate has expired. Restart the server: it creates and trusts a new one.' }
                   else { "The localhost certificate expires in $daysLeft day(s). Restart the server before then: it creates and trusts a new one automatically." }
        Write-LiteraLog $message 'WARN'
        if ($trayIcon) { $trayIcon.ShowBalloonTip(10000, [string]$addinSettings.Name, $message, [System.Windows.Forms.ToolTipIcon]::Warning) }
    }

    # Tray icon: the background server is always visible and controllable from the notification area.
    $trayIcon = $null
    try {
        $iconStream = New-Object System.IO.MemoryStream(, [Convert]::FromBase64String($AddinIcons[32]))
        $iconBitmap = New-Object System.Drawing.Bitmap($iconStream)
        $trayIcon = New-Object System.Windows.Forms.NotifyIcon
        $trayIcon.Icon = [System.Drawing.Icon]::FromHandle($iconBitmap.GetHicon())
        $trayText = "$($addinSettings.Name) - $addinOrigin"
        $trayIcon.Text = $trayText.Substring(0, [Math]::Min(63, $trayText.Length))
        $trayMenu = New-Object System.Windows.Forms.ContextMenuStrip
        $headerItem = $trayMenu.Items.Add("$($addinSettings.Name) server on port $Port")
        $headerItem.Enabled = $false
        $certificateItem = $trayMenu.Items.Add("Certificate valid until $($serverCertificate.NotAfter.ToString('yyyy-MM-dd'))")
        $certificateItem.Enabled = $false
        [void]$trayMenu.Items.Add('-')
        $openBrowserItem = $trayMenu.Items.Add('Open in browser')
        $openBrowserItem.Add_Click({ Start-Process "https://localhost:$Port/" })
        $openWindowItem = $trayMenu.Items.Add('Open Litera Cloud Compare API window')
        $openWindowItem.Add_Click({ Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', ('"{0}"' -f $ScriptPath), '-Ui') })
        $openManifestItem = $trayMenu.Items.Add('Open manifest folder')
        $openManifestItem.Add_Click({ if (Test-Path -LiteralPath $manifestFolder) { Start-Process explorer.exe -ArgumentList ('"{0}"' -f $manifestFolder) } })
        $openLogItem = $trayMenu.Items.Add('Open server log')
        $openLogItem.Add_Click({ if (Test-Path -LiteralPath $ServerLogPath) { Start-Process notepad.exe -ArgumentList ('"{0}"' -f $ServerLogPath) } })
        [void]$trayMenu.Items.Add('-')
        $stopItem = $trayMenu.Items.Add('Stop server')
        $stopItem.Add_Click({ $global:ServerStopRequested = $true })
        $trayIcon.ContextMenuStrip = $trayMenu
        $trayIcon.Add_DoubleClick({ Start-Process "https://localhost:$Port/" })
        $trayIcon.Visible = $true
        $trayIcon.ShowBalloonTip(3000, [string]$addinSettings.Name, "Server running on $addinOrigin", [System.Windows.Forms.ToolTipIcon]::Info)
    } catch {
        Write-LiteraLog "Tray icon could not be created: $($_.Exception.Message)" 'WARN'
    }

    Write-LiteraLog "$($addinSettings.Name) add-in server running on $addinOrigin (loopback only). Use the tray icon or Settings to stop it."
    Write-LiteraLog "Manifest folders: $wordManifestFolder ; $(Get-LiteraOutlookManifestFolder -Addin $addinSettings)"

    try {
        $nextStopCheck = [datetime]::MinValue
        $nextConfigCheck = [datetime]::UtcNow.AddSeconds(2)
        $nextCertificateCheck = [datetime]::UtcNow.AddSeconds(20)
        while (-not $global:ServerStopRequested) {
            [System.Windows.Forms.Application]::DoEvents()
            if ([datetime]::UtcNow -ge $nextStopCheck) {
                $nextStopCheck = [datetime]::UtcNow.AddSeconds(1)
                if (Test-Path -LiteralPath $ServerStopPath) { break }
            }
            if ([datetime]::UtcNow -ge $nextConfigCheck) {
                $nextConfigCheck = [datetime]::UtcNow.AddSeconds(2)
                Invoke-AddinConfigReload
            }
            if ([datetime]::UtcNow -ge $nextCertificateCheck) {
                $nextCertificateCheck = [datetime]::UtcNow.AddHours(6)
                Invoke-AddinCertificateCheck
            }
            Complete-AddinPending
            $connection = $null
            if ($server.TryDequeue([ref]$connection)) {
                $script:AddinDeferred = $false
                try { Invoke-AddinRequest -Connection $connection }
                catch {
                    Write-LiteraLog "Request failed: $($_.Exception.Message)" 'ERROR'
                    try { Send-AddinError $connection 500 'Internal error.' } catch { }
                    $script:AddinDeferred = $false
                }
                finally { if (-not $script:AddinDeferred) { $connection.Close() } }
            } else {
                Start-Sleep -Milliseconds 40
            }
        }
    } finally {
        $server.Stop()
        if ($trayIcon) { $trayIcon.Visible = $false; $trayIcon.Dispose() }
        if ($script:AddinClient) { try { $script:AddinClient.Dispose() } catch { } }
        Remove-Item -LiteralPath $ServerPidPath, $ServerStopPath -Force -ErrorAction SilentlyContinue
        Write-LiteraLog 'Server stopped.'
    }
    return
}

if ($NoUi) { return }

$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Litera Cloud Compare API Tester" Height="800" Width="1120" MinHeight="620" MinWidth="900"
        WindowStartupLocation="CenterScreen" WindowState="Maximized" Background="#F4F7FC" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <SolidColorBrush x:Key="Primary" Color="#3659C9"/>
    <SolidColorBrush x:Key="PrimaryDark" Color="#243E9E"/>
    <SolidColorBrush x:Key="Surface" Color="#FFFFFF"/>
    <SolidColorBrush x:Key="Soft" Color="#E8EEFF"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Margin" Value="0"/>
      <Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Background" Value="{StaticResource Soft}"/><Setter Property="Foreground" Value="{StaticResource PrimaryDark}"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.88"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.72"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="PrimaryButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="{StaticResource Primary}"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style TargetType="TextBox"><Setter Property="Padding" Value="8,4"/><Setter Property="MinHeight" Value="30"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Background" Value="#F8FAFD"/><Setter Property="BorderBrush" Value="#D8E1EF"/></Style>
    <Style TargetType="ComboBox"><Setter Property="Padding" Value="6,4"/><Setter Property="MinHeight" Value="30"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Background" Value="#F8FAFD"/><Setter Property="BorderBrush" Value="#D8E1EF"/></Style>
    <Style TargetType="CheckBox"><Setter Property="VerticalContentAlignment" Value="Center"/></Style>
    <Style TargetType="TabItem">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TabItem">
            <Border x:Name="Bd" Padding="16,8" Margin="0,0,2,0" Background="Transparent" BorderBrush="Transparent" BorderThickness="0,0,0,3" Cursor="Hand" TextElement.FontWeight="SemiBold" TextElement.Foreground="#64748B">
              <ContentPresenter ContentSource="Header"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#E8EEFF"/></Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#3659C9"/>
                <Setter TargetName="Bd" Property="TextElement.Foreground" Value="#243E9E"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>
  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="52"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition x:Name="LogRow" Height="150" MinHeight="70"/>
    </Grid.RowDefinitions>
    <Border Grid.Row="0">
      <Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#3659C9" Offset="0"/><GradientStop Color="#243E9E" Offset="1"/></LinearGradientBrush></Border.Background>
      <Grid Margin="16,0">
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <Border Width="30" Height="30" CornerRadius="7" Background="#33FFFFFF" Margin="0,0,10,0"><TextBlock Text="L" FontSize="16" FontWeight="Bold" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
          <StackPanel VerticalAlignment="Center"><TextBlock Text="Litera Cloud Compare API" FontSize="16" FontWeight="SemiBold" Foreground="White"/><TextBlock Text="API comparison workspace" FontSize="11" Foreground="#DCE7FF"/></StackPanel>
        </StackPanel>
        <Border x:Name="ConnectionPill" Grid.Column="1" Margin="16,0" Height="30" Padding="10,0,14,0" HorizontalAlignment="Right" VerticalAlignment="Center" CornerRadius="15" Background="#22FFFFFF" MaxWidth="620" Cursor="Hand">
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
            <Viewbox Width="20" Height="20" Margin="0,0,8,0" VerticalAlignment="Center">
              <Canvas x:Name="ConnectionIcon" Width="24" Height="24">
                <Path x:Name="WifiArcOuter" Data="M1.4,9.4 A15,15 0 0 1 22.6,9.4" Stroke="#CBD5E1" StrokeThickness="2.2" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
                <Path x:Name="WifiArcMiddle" Data="M4.9,12.9 A10,10 0 0 1 19.1,12.9" Stroke="#CBD5E1" StrokeThickness="2.2" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
                <Path x:Name="WifiArcInner" Data="M8.5,16.5 A5,5 0 0 1 15.5,16.5" Stroke="#CBD5E1" StrokeThickness="2.2" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
                <Ellipse x:Name="WifiDot" Canvas.Left="10.2" Canvas.Top="18.2" Width="3.6" Height="3.6" Fill="#CBD5E1"/>
                <Line x:Name="WifiSlash" X1="3" Y1="3" X2="21" Y2="21" Stroke="#FF9C94" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Visibility="Collapsed"/>
              </Canvas>
            </Viewbox>
            <TextBlock x:Name="StatusText" Grid.Column="1" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" Foreground="#DCE7FF" Text="Not set up — click to open Settings"/>
          </Grid>
        </Border>
        <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="ShowLogButton" Visibility="Collapsed" Height="30" Padding="10,0" Margin="0,0,8,0" Background="#2AFFFFFF" Foreground="White" ToolTip="Show the activity log"><StackPanel Orientation="Horizontal"><TextBlock Text="&#xE7B3;" FontFamily="Segoe MDL2 Assets" FontSize="14" Margin="0,0,6,0" VerticalAlignment="Center"/><TextBlock Text="Log" VerticalAlignment="Center"/></StackPanel></Button>
          <Button x:Name="ServerToggleButton" Height="30" Padding="12,0" Margin="0,0,8,0" Background="#2AFFFFFF" Foreground="White" ToolTip="Start or stop the Word / Outlook add-in server (tray icon). Uses the saved settings."><StackPanel Orientation="Horizontal"><Ellipse x:Name="ServerToggleDot" Width="9" Height="9" Fill="#94A3B8" Margin="0,0,8,0" VerticalAlignment="Center"/><TextBlock x:Name="ServerToggleText" Text="Start server" VerticalAlignment="Center"/></StackPanel></Button>
          <Button x:Name="SettingsButton" Height="30" Padding="12,0" Background="#2AFFFFFF" Foreground="White" ToolTip="Connection, output folder, Word add-in and server, cleanup options and OpenAPI import"><StackPanel Orientation="Horizontal"><TextBlock Text="&#x2699;" FontFamily="Segoe UI Symbol" FontSize="16" Margin="0,0,7,0" VerticalAlignment="Center"/><TextBlock Text="Settings" VerticalAlignment="Center"/></StackPanel></Button>
        </StackPanel>
      </Grid>
    </Border>
    <TabControl x:Name="MainTabs" Grid.Row="1" Margin="12,8,12,0" Background="Transparent" BorderThickness="0"/>
    <GridSplitter x:Name="LogSplitter" Grid.Row="2" Height="5" HorizontalAlignment="Stretch" VerticalAlignment="Center" ResizeDirection="Rows" ResizeBehavior="PreviousAndNext" Background="#D8E1EF" Cursor="SizeNS"/>
    <Border x:Name="LogPanel" Grid.Row="3" Background="#111B33">
      <Grid Margin="14,4,14,8">
        <Grid.RowDefinitions><RowDefinition Height="28"/><RowDefinition Height="*"/></Grid.RowDefinitions>
        <Grid>
          <TextBlock Text="ACTIVITY LOG" VerticalAlignment="Center" Foreground="#DCE7FF" FontWeight="SemiBold" FontSize="11"/>
          <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
            <CheckBox x:Name="HttpTraceBox" Margin="0,0,12,0" VerticalAlignment="Center" Foreground="#DCE7FF" Content="HTTP trace (curl)" ToolTip="Show full request/response headers as curl for every API call (API key is masked)"/>
            <Button x:Name="ExportLogButton" Height="24" Padding="10,0" Margin="0,0,6,0" Background="#22304F" Foreground="#DCE7FF" FontSize="12" Content="Export CSV" ToolTip="Export activity log as CSV"/>
            <Button x:Name="ToggleLogButton" Width="28" Height="24" Padding="0" Background="#22304F" Foreground="#DCE7FF" FontFamily="Segoe MDL2 Assets" FontSize="14" Content="&#xED1A;" ToolTip="Hide the activity log (bring it back with the Log button or in Settings)"/>
          </StackPanel>
        </Grid>
        <TextBox x:Name="LogBox" Grid.Row="1" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" Background="#111B33" Foreground="#DCE7FF" BorderBrush="#304264" FontFamily="Consolas" FontSize="12"/>
      </Grid>
    </Border>
  </Grid>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader ([xml]$xaml)
$window = [Windows.Markup.XamlReader]::Load($reader)
foreach ($name in 'SettingsButton','StatusText','ConnectionPill','ConnectionIcon','WifiArcOuter','WifiArcMiddle','WifiArcInner','WifiDot','WifiSlash','MainTabs','LogBox','ExportLogButton','ToggleLogButton','LogPanel','LogRow','HttpTraceBox','LogSplitter','ShowLogButton','ServerToggleButton','ServerToggleDot','ServerToggleText') {
    Set-Variable -Name $name -Value $window.FindName($name) -Scope Script
}


# ----------------------------------------------------------------------------
# Settings window (opened from the gear button).  It is created once and hidden
# when closed, so the controls keep their values and every other part of the
# script keeps using the same control variables ($BaseUrlBox, $ApiKeyBox, ...).
# ----------------------------------------------------------------------------
$settingsXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Settings" Width="680" Height="600" MinWidth="540" MinHeight="380" ResizeMode="CanResize" ShowInTaskbar="False"
        WindowStartupLocation="CenterOwner" Background="#F4F7FC" FontFamily="Segoe UI">
  <Window.Resources>
    <SolidColorBrush x:Key="Primary" Color="#3659C9"/>
    <SolidColorBrush x:Key="PrimaryDark" Color="#243E9E"/>
    <SolidColorBrush x:Key="Soft" Color="#E8EEFF"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Background" Value="{StaticResource Soft}"/><Setter Property="Foreground" Value="{StaticResource PrimaryDark}"/><Setter Property="BorderThickness" Value="0"/>
          <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.88"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.72"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="PrimaryButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="{StaticResource Primary}"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style TargetType="TextBox"><Setter Property="Padding" Value="8,5"/><Setter Property="Background" Value="#F8FAFD"/><Setter Property="BorderBrush" Value="#D8E1EF"/></Style>
    <Style TargetType="PasswordBox"><Setter Property="Padding" Value="8,5"/><Setter Property="Background" Value="#F8FAFD"/><Setter Property="BorderBrush" Value="#D8E1EF"/></Style>
    <Style x:Key="SectionLabel" TargetType="TextBlock"><Setter Property="FontSize" Value="11"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#64748B"/></Style>
  </Window.Resources>
  <Grid><Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <ScrollViewer VerticalScrollBarVisibility="Auto"><StackPanel Margin="24,16,24,10">
    <TextBlock Text="Settings" FontSize="20" FontWeight="SemiBold" Foreground="#243E9E"/>
    <TextBlock Margin="0,2,0,12" Foreground="#64748B" TextWrapping="Wrap" Text="Saved in the Data folder next to the script (settings, run history, logs). The API key is encrypted with Windows DPAPI."/>
    <Border Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="CONNECTION"/>
        <Grid Margin="0,10,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="90"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="8"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <TextBlock VerticalAlignment="Center" Text="Base URL"/><TextBox x:Name="BaseUrlBox" Grid.Column="1" Height="30" VerticalContentAlignment="Center" Text="https://one.litera.com/us/api/v1"/>
          <TextBlock Grid.Row="2" VerticalAlignment="Center" Text="API key"/><PasswordBox x:Name="ApiKeyBox" Grid.Row="2" Grid.Column="1" Height="30" VerticalContentAlignment="Center"/>
        </Grid>
        <DockPanel Margin="0,10,0,0"><Button x:Name="TestButton" DockPanel.Dock="Right" Margin="14,0,0,0" Style="{StaticResource PrimaryButton}" Content="Test connection"/><TextBlock x:Name="SettingsStatusText" VerticalAlignment="Center" TextWrapping="Wrap" Foreground="#B45309" Text="Not connected."/></DockPanel>
      </StackPanel>
    </Border>
    <Border Margin="0,10,0,0" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="GLOBAL OUTPUT FOLDER"/>
        <DockPanel Margin="0,12,0,0"><Button x:Name="GlobalOutputClearButton" DockPanel.Dock="Right" Margin="8,0,0,0" Content="Clear"/><Button x:Name="GlobalOutputBrowseButton" DockPanel.Dock="Right" Margin="12,0,0,0" Content="Choose folder…"/><TextBox x:Name="GlobalOutputFolderBox" IsReadOnly="True" Height="30" VerticalContentAlignment="Center" ToolTip="Default folder for results"/></DockPanel>
        <TextBlock Margin="0,8,0,0" Foreground="#64748B" TextWrapping="Wrap" Text="Used by every comparison tab (Word, PowerPoint, Excel) and the Collection Runner when no folder has been chosen for them. A folder chosen on a tab or in the runner still takes priority."/>
      </StackPanel>
    </Border>
    <Border Margin="0,10,0,0" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="AFTER EACH COMPARISON"/>
        <CheckBox x:Name="CleanupUploadsBox" Margin="0,12,0,0" ToolTip="Delete the two uploaded source files when the comparison finishes"><TextBlock TextWrapping="Wrap" Text="Clean uploads - delete the two uploaded source files from the server when a comparison finishes"/></CheckBox>
        <CheckBox x:Name="DeleteResultsBox" Margin="0,10,0,0" ToolTip="After every result file has been downloaded and verified, delete the result files from the Litera server (they otherwise expire after about two days). In the Word and Outlook add-ins a result is deleted once you have saved, opened or attached it."><TextBlock TextWrapping="Wrap" Text="Delete results - delete the result files from the server once they have been downloaded and verified (in the Word / Outlook add-in: once a result has been saved, opened or attached)"/></CheckBox>
        <CheckBox x:Name="SaveInSingleFolderBox" Visibility="Collapsed" Margin="0,10,0,0" ToolTip="Instead of {date}\{comparisonType}\{originalName}_vs_{modifiedName} sub-folders, every result file is saved directly in the output folder"><TextBlock TextWrapping="Wrap" Text="Save results directly in the output folder - no date / comparison type / name sub-folders, and no manifest.json or ZIP (files are named Original_vs_Modified_type.ext)"/></CheckBox>
        <CheckBox x:Name="OpenAfterSaveBox" Margin="0,10,0,0" ToolTip="The requested result is opened with the application Windows associates with its file type"><TextBlock TextWrapping="Wrap" Text="Open the result file after saving it"/></CheckBox>
      </StackPanel>
    </Border>
    <Border Margin="0,10,0,0" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="COMPARE PRESETS"/>
        <TextBlock Margin="0,6,0,0" Foreground="#64748B" FontSize="11.5" TextWrapping="Wrap" Text="Named sets of comparison settings (the settingsOverride, built from the OpenAPI schema). A preset is sent only when it is selected; the default preset of a comparison type is always sent. Saved on this computer in Data\presets.json and used by the comparison tabs and by the Word and Outlook add-ins."/>
        <Grid Margin="0,10,0,0">
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <ListBox x:Name="PresetList" Height="170" BorderBrush="#D8E1EF" Background="#F8FAFD"/>
          <StackPanel Grid.Column="1" Margin="10,0,0,0" Width="150">
            <Button x:Name="PresetAddButton" Content="Add…" Margin="0,0,0,6" ToolTip="Open the preset window to create a preset"/>
            <Button x:Name="PresetEditButton" Content="Edit…" Margin="0,0,0,6" IsEnabled="False" ToolTip="Edit the selected preset (double-click works too)"/>
            <Button x:Name="PresetSaveAsButton" Content="Save as…" Margin="0,0,0,6" IsEnabled="False" ToolTip="Copy the selected preset under a new name"/>
            <Button x:Name="PresetDeleteButton" Content="Delete" Margin="0,0,0,6" IsEnabled="False"/>
            <Button x:Name="PresetDefaultButton" Content="Set as default" Margin="0,0,0,6" IsEnabled="False" ToolTip="Always send this preset's values for its comparison type"/>
            <Button x:Name="PresetClearDefaultButton" Content="Clear default" IsEnabled="False"/>
          </StackPanel>
        </Grid>
      </StackPanel>
    </Border>
    <Border Margin="0,10,0,0" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="APPEARANCE"/>
        <CheckBox x:Name="ShowLogBox" Margin="0,12,0,0" IsChecked="True"><TextBlock TextWrapping="Wrap" Text="Show the activity log panel at the bottom of the window (the hide icon in the log header does the same)"/></CheckBox>
      </StackPanel>
    </Border>
    <Border Margin="0,10,0,0" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="WORD ADD-IN &amp; LOCAL SERVER"/>
        <Grid Margin="0,12,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="110"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="8"/><RowDefinition Height="Auto"/><RowDefinition Height="8"/><RowDefinition Height="Auto"/><RowDefinition Height="8"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <TextBlock VerticalAlignment="Center" Text="Add-in name"/><TextBox x:Name="AddinNameBox" Grid.Column="1" Grid.ColumnSpan="2" Height="30" VerticalContentAlignment="Center" MaxLength="32" Text="Litera Cloud Compare API" ToolTip="Shown on the Word ribbon and in the task pane header (at most 32 characters)"/>
          <TextBlock Grid.Row="2" VerticalAlignment="Center" Text="Outlook name"/><TextBox x:Name="OutlookNameBox" Grid.Row="2" Grid.Column="1" Grid.ColumnSpan="2" Height="30" VerticalContentAlignment="Center" MaxLength="32" ToolTip="Shown on the Outlook ribbon and in Outlook's add-in list (at most 32 characters). Leave empty to use the same name as the Word add-in. Click Generate manifest and add the Outlook manifest again to apply a change."/>
          <TextBlock Grid.Row="4" VerticalAlignment="Center" Text="Server port"/><TextBox x:Name="AddinPortBox" Grid.Row="4" Grid.Column="1" Grid.ColumnSpan="2" Width="90" HorizontalAlignment="Left" Height="30" VerticalContentAlignment="Center" Text="8443" ToolTip="The add-in is served from https://localhost:PORT"/>
          <TextBlock Grid.Row="6" VerticalAlignment="Center" Text="Manifest folder"/><TextBox x:Name="ManifestFolderBox" Grid.Row="6" Grid.Column="1" Height="30" VerticalContentAlignment="Center" ToolTip="Folder that holds the add-in manifests: a Word sub-folder and an Outlook sub-folder are created inside it. Leave empty to use the Add-ins Manifest folder inside the Data folder. For Word's trusted catalog this folder must be shared (the catalog points to its Word sub-folder)."/><Button x:Name="ManifestFolderBrowseButton" Grid.Row="6" Grid.Column="2" Margin="8,0,0,0" Content="Choose…"/>
        </Grid>
        <Border Margin="0,14,0,0" Padding="12,10" CornerRadius="6" Background="#F8FAFD" BorderBrush="#D8E1EF" BorderThickness="1">
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <DockPanel VerticalAlignment="Center">
              <Ellipse x:Name="ServerStatusDot" DockPanel.Dock="Left" Width="10" Height="10" Fill="#94A3B8" Margin="0,0,9,0" VerticalAlignment="Center"/>
              <TextBlock x:Name="ServerStatusText" VerticalAlignment="Center" TextWrapping="Wrap" Foreground="#1E293B" Text="Server stopped."/>
            </DockPanel>
            <StackPanel Grid.Column="1" Orientation="Horizontal" Margin="10,0,0,0" VerticalAlignment="Center">
              <Button x:Name="ServerStartButton" Padding="12,6" Content="Start server" Background="#3659C9" Foreground="White" ToolTip="Saves the settings above and starts the add-in server in the background (tray icon)"/>
              <Button x:Name="ServerStopButton" Padding="12,6" Margin="8,0,0,0" Content="Stop server" IsEnabled="False"/>
              <Button x:Name="ServerLogButton" Padding="12,6" Margin="8,0,0,0" Content="Open log"/>
            </StackPanel>
          </Grid>
        </Border>
        <CheckBox x:Name="HeadlessBox" Margin="0,12,0,0"><TextBlock TextWrapping="Wrap" Text="Headless mode - when this script starts, run only the add-in server in the background (tray icon) and do not open this window"/></CheckBox>
        <TextBlock Margin="22,3,0,0" Foreground="#64748B" FontSize="11.5" TextWrapping="Wrap" Text="Saved with Save settings. To get the window back: tray icon > Open Litera Cloud Compare API window, or start the script with -Ui. Starting it with -Headless gives the same no-window mode for one run without changing this setting."/>
        <CheckBox x:Name="StartWithWindowsBox" Margin="0,10,0,0" ToolTip="Adds a sign-in entry (HKCU Run key, no admin rights needed) that starts this script with -Headless: the server runs hidden with its tray icon"><TextBlock TextWrapping="Wrap" Text="Start the server when I sign in to Windows (hidden, with the tray icon)"/></CheckBox>
        <TextBlock Margin="0,14,0,4" Foreground="#64748B" FontSize="11.5" Text="Generate the manifest of the add-in you need (nothing else is written):"/>
        <WrapPanel><Button x:Name="GenerateWordManifestButton" Margin="0,0,8,6" Content="Generate Word manifest"/><Button x:Name="GenerateOutlookManifestButton" Margin="0,0,8,6" Content="Generate Outlook manifest"/><Button x:Name="GenerateBothManifestsButton" Margin="0,0,8,6" Content="Generate both" ToolTip="Writes both manifests"/></WrapPanel>
        <WrapPanel><Button x:Name="ApplyWordButton" Margin="0,0,8,6" Content="Apply to Word" ToolTip="Registers the Word manifest folder with Word (trusted catalog and/or developer sideload)"/><Button x:Name="CheckSetupButton" Margin="0,0,8,6" Content="Check setup" ToolTip="Tests every step the add-ins depend on and tells you which one is missing"/><Button x:Name="ClearWordCacheButton" Margin="0,0,8,6" Content="Clear Office add-in cache" ToolTip="Close Word and Outlook first"/><Button x:Name="SupportBundleButton" Margin="0,0,0,6" Content="Create support bundle…" ToolTip="A zip with the server log, the Check setup report and the settings - the API key is removed"/></WrapPanel>
        <CheckBox x:Name="TrustedCatalogBox" Margin="0,10,0,0"><TextBlock TextWrapping="Wrap" Text="Add the manifest folder to Word's trusted add-in catalog (the folder must be shared, for example \\PC\LiteraAddin)"/></CheckBox>
        <CheckBox x:Name="DeveloperSideloadBox" Margin="0,6,0,0"><TextBlock TextWrapping="Wrap" Text="Also register the manifest for developer sideloading (works with a local folder, no share needed)"/></CheckBox>
        <TextBlock x:Name="AddinHintText" Margin="0,10,0,0" Foreground="#64748B" TextWrapping="Wrap" Text="Generate the manifest, apply it to Word, close every Word window and start Word again. Then choose Home &gt; Add-ins &gt; Advanced... &gt; SHARED FOLDER, select the add-in and click Add - it only appears on the ribbon after that. Use Check setup if it is missing."/>
      </StackPanel>
    </Border>
    <Border Margin="0,10,0,0" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
        <TextBlock Style="{StaticResource SectionLabel}" Text="OPENAPI SPEC (YAML / JSON)"/>
        <StackPanel Orientation="Horizontal" Margin="0,12,0,0"><Button x:Name="SettingsImportSpecButton" Content="Import YAML / JSON…"/><Button x:Name="SettingsUseSpecUrlButton" Margin="10,0,0,0" Content="Use spec base URL" IsEnabled="False"/></StackPanel>
        <TextBlock x:Name="SettingsSpecText" Margin="0,10,0,0" Foreground="#64748B" TextWrapping="Wrap" Text="No spec imported yet. Endpoint details appear on the Info / Capabilities tab."/>
      </StackPanel>
    </Border>
  </StackPanel></ScrollViewer>
  <Border Grid.Row="1" Background="#F4F7FC" BorderBrush="#D8E1EF" BorderThickness="0,1,0,0" Padding="24,10,24,12"><StackPanel Orientation="Horizontal" HorizontalAlignment="Right"><Button x:Name="SaveButton" IsDefault="True" Width="130" Style="{StaticResource PrimaryButton}" Content="Save settings"/><Button x:Name="SettingsCloseButton" IsCancel="True" Width="90" Margin="10,0,0,0" Content="Close"/></StackPanel></Border>
  </Grid>
</Window>
'@
$settingsWindow = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$settingsXaml)))
foreach ($name in 'BaseUrlBox','ApiKeyBox','TestButton','SettingsStatusText','GlobalOutputFolderBox','GlobalOutputBrowseButton','GlobalOutputClearButton','CleanupUploadsBox','DeleteResultsBox','SettingsImportSpecButton','SettingsUseSpecUrlButton','SettingsSpecText','SaveButton','SettingsCloseButton','AddinNameBox','OutlookNameBox','AddinPortBox','ServerStartButton','ServerStopButton','ServerStatusDot','ServerStatusText','ServerLogButton','HeadlessBox','StartWithWindowsBox','ManifestFolderBox','ManifestFolderBrowseButton','GenerateWordManifestButton','GenerateOutlookManifestButton','GenerateBothManifestsButton','ApplyWordButton','TrustedCatalogBox','DeveloperSideloadBox','AddinHintText','ShowLogBox','CheckSetupButton','ClearWordCacheButton','SupportBundleButton','SaveInSingleFolderBox','OpenAfterSaveBox','PresetList','PresetAddButton','PresetEditButton','PresetSaveAsButton','PresetDeleteButton','PresetDefaultButton','PresetClearDefaultButton') {
    Set-Variable -Name $name -Value $settingsWindow.FindName($name) -Scope Script
}
# Closing the window only hides it, so the field values survive until the next time it is opened.
$settingsWindow.Height = [Math]::Min($settingsWindow.Height, [System.Windows.SystemParameters]::WorkArea.Height * 0.9)
$settingsWindow.Add_Closing({ param($eventSource, $eventData) $eventData.Cancel = $true; $eventSource.Hide() })

# Load persisted values before the comparison tabs are built so each tab can
# display its remembered output folder immediately.
$savedConfig = Get-AppConfig
if ($savedConfig) {
    if ($savedConfig.BaseUrl) { $BaseUrlBox.Text = $savedConfig.BaseUrl }
    if ($savedConfig.ApiKey) { $ApiKeyBox.Password = $savedConfig.ApiKey }
    $script:LastVerifiedAt = $savedConfig.LastVerifiedAt
    $script:LastVerifiedBaseUrl = $savedConfig.LastVerifiedBaseUrl
    if ($savedConfig.OutputFolders) {
        foreach ($property in $savedConfig.OutputFolders.PSObject.Properties) { $script:OutputFolders[$property.Name] = [string]$property.Value }
    }
    $script:CleanupUploadedFiles = $savedConfig.CleanupUploadedFiles
    $CleanupUploadsBox.IsChecked = $script:CleanupUploadedFiles
    $script:DeleteResultFiles = $savedConfig.DeleteResultFiles
    $DeleteResultsBox.IsChecked = $script:DeleteResultFiles
    $script:GlobalOutputFolder = [string]$savedConfig.GlobalOutputFolder
    $GlobalOutputFolderBox.Text = $script:GlobalOutputFolder
}

# ----------------------------------------------------------------------------
# Settings window: Word add-in and local server.
#   - "Generate manifest" writes the manifest into the chosen (shared) folder.
#   - "Apply to Word" registers that folder in Word's trusted add-in catalog (needs a \\PC\Share path) and/or as a
#     developer-sideloaded manifest (works with any local folder), or removes the registrations again.
#   - "Start server" / "Stop server" control a hidden second instance of this script (-Serve) with a tray icon;
#     the status line shows whether it is running.
# State shared with the handlers lives in globals ($global:AddinCatalogId) because WPF delegates run outside this scope.
# ----------------------------------------------------------------------------
$global:AddinCatalogId = ''

function Set-AddinSettingsUi {
    $addin = Get-LiteraAddinSettings
    $AddinNameBox.Text = [string]$addin.Name
    $OutlookNameBox.Text = [string]$addin.OutlookName
    $AddinPortBox.Text = [string]$addin.Port
    $ManifestFolderBox.Text = [string]$addin.ManifestFolder
    $TrustedCatalogBox.IsChecked = [bool]$addin.TrustedCatalogEnabled
    $DeveloperSideloadBox.IsChecked = [bool]$addin.DeveloperSideloadEnabled
    $HeadlessBox.IsChecked = [bool]$addin.Headless
    $StartWithWindowsBox.IsChecked = Test-LiteraStartup
    $global:AddinCatalogId = [string]$addin.TrustedCatalogId
}

function Get-AddinSettingsFromUi {
    # Validates the add-in fields and returns them; throws a readable message on bad input.
    $name = ([string]$AddinNameBox.Text).Trim()
    if (-not $name) { throw 'Enter an add-in name.' }
    if ($name.Length -gt 32) { throw 'The add-in name can be at most 32 characters (Word limits ribbon labels).' }
    $outlookName = ([string]$OutlookNameBox.Text).Trim()
    if ($outlookName.Length -gt 32) { throw 'The Outlook add-in name can be at most 32 characters.' }
    $port = 0
    if (-not [int]::TryParse(([string]$AddinPortBox.Text).Trim(), [ref]$port) -or $port -lt 1024 -or $port -gt 65535) { throw 'The server port must be a number between 1024 and 65535.' }
    $folder = ([string]$ManifestFolderBox.Text).Trim()
    if ($folder -and -not [System.IO.Path]::IsPathRooted($folder)) { throw 'The manifest folder must be a full path such as C:\LiteraAddin or \\PC\LiteraAddin.' }
    if (-not $global:AddinCatalogId) { $global:AddinCatalogId = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}' }
    return @{ Name = $name; OutlookName = $outlookName; Port = $port; ManifestFolder = $folder; TrustedCatalogEnabled = [bool]$TrustedCatalogBox.IsChecked; TrustedCatalogId = $global:AddinCatalogId; DeveloperSideloadEnabled = [bool]$DeveloperSideloadBox.IsChecked; Headless = [bool]$HeadlessBox.IsChecked }
}

function Set-ServerStatus {
    # One place that paints the status dot/text and the Start/Stop buttons.
    param([string]$State, [string]$Message)
    $colors = @{ Running = '#16A34A'; Starting = '#D97706'; Stopped = '#94A3B8' }
    $brush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($colors[$State])
    $ServerStatusDot.Fill = $brush
    $ServerStatusText.Text = $Message
    $running = ($State -eq 'Running')
    $busy = ($State -eq 'Starting')
    $ServerStartButton.Content = if ($running) { 'Restart server' } else { 'Start server' }
    $ServerStartButton.IsEnabled = -not $busy
    $ServerStopButton.IsEnabled = $running
    # The button in the main window header follows the same state: Start server -> (working) -> Stop server.
    $ServerToggleDot.Fill = $brush
    $ServerToggleText.Text = if ($running) { 'Stop server' } elseif ($busy) { 'Working...' } else { 'Start server' }
    $ServerToggleButton.IsEnabled = -not $busy
}

function Update-ServerStatusDisplay {
    # While a start is in progress the new process has not written its pid file yet: do not report "stopped" meanwhile.
    if ($global:ServerStarting) { return }
    $process = Get-LiteraServerProcess
    if ($process) { Set-ServerStatus 'Running' "Server running (PID $($process.Id)) - https://localhost:$(([string]$AddinPortBox.Text).Trim()) - see the tray icon." }
    else { Set-ServerStatus 'Stopped' 'Server stopped.' }
}

function Update-SaveModeDisplays {
    # "Single result" always saves the one file straight into the output folder: the ZIP option and the folder template
    # only apply to the Review / Audit packages, so they are greyed out (and ZIP cleared) while Single result is chosen.
    foreach ($tab in @($MainTabs.Items)) {
        $presetBox = $tab.FindName('OutputPresetBox')
        if (-not $presetBox) { continue }
        $single = (-not $presetBox.SelectedItem) -or ([string]$presetBox.SelectedItem -eq 'Single result')
        $zipBox = $tab.FindName('CreateZipBox'); $templateBox = $tab.FindName('OutputTemplateBox')
        if ($zipBox) { if ($single) { $zipBox.IsChecked = $false }; $zipBox.IsEnabled = -not $single }
        if ($templateBox) { $templateBox.IsEnabled = -not $single }
    }
    if ($RunnerPackageBox) {
        $runnerSingle = (-not $RunnerPackageBox.SelectedItem) -or ([string]$RunnerPackageBox.SelectedItem -eq 'Single result')
        if ($RunnerZipBox) { if ($runnerSingle) { $RunnerZipBox.IsChecked = $false }; $RunnerZipBox.IsEnabled = -not $runnerSingle }
        if ($RunnerTemplateBox) { $RunnerTemplateBox.IsEnabled = -not $runnerSingle }
    }
}

function Save-SettingsFromUi {
    # Validates and saves every setting on this window (connection, cleanup options, add-in).  Returns the add-in
    # settings, or $null after telling the user what to fix.  Shared by "Save settings" and "Start server", so the
    # server always starts with what is on screen.
    try { $addin = Get-AddinSettingsFromUi } catch { [System.Windows.MessageBox]::Show($_.Exception.Message, 'Settings', 'OK', 'Warning') | Out-Null; return $null }
    $script:CleanupUploadedFiles = [bool]$CleanupUploadsBox.IsChecked
    $script:DeleteResultFiles = [bool]$DeleteResultsBox.IsChecked
    Save-AppConfig -BaseUrl $BaseUrlBox.Text.Trim() -ApiKey $ApiKeyBox.Password -CleanupUploadedFiles $script:CleanupUploadedFiles -DeleteResultFiles $script:DeleteResultFiles -Addin $addin -OpenAfterSave ([bool]$OpenAfterSaveBox.IsChecked) -SaveInSingleFolder ([bool]$SaveInSingleFolderBox.IsChecked)
    try {
        if ([bool]$StartWithWindowsBox.IsChecked) { Register-LiteraStartup }
        elseif (Test-LiteraStartup) { Unregister-LiteraStartup }
    } catch { Write-LiteraLog "Could not update the Windows start-up entry: $($_.Exception.Message)" 'WARN' }
    Write-LiteraLog "Settings saved (API key encrypted with DPAPI; source cleanup=$script:CleanupUploadedFiles; delete results=$script:DeleteResultFiles; add-in '$($addin.Name)' on port $($addin.Port))."
    return $addin
}

$global:ServerStarting = $false

function Restart-LiteraServerProcess {
    # Stops the server if it is running, starts a fresh one and waits until it is listening.  Starting takes several seconds
    # (PowerShell launches, parses the script, compiles the listener, may show the certificate prompt), so the wait ends when
    # the port opens or the process exits - never after a fixed time - and only an exit is reported as a failure.
    $global:ServerStarting = $true
    try {
        if (Get-LiteraServerProcess) { Set-ServerStatus 'Starting' 'Stopping the running server...'; Stop-LiteraServerProcess; Write-LiteraLog 'Add-in server stopped.' }
        Set-ServerStatus 'Starting' 'Starting the server... (this can take a few seconds; Windows may ask you to trust the localhost certificate the first time - choose Yes.)'
        try { $process = Start-LiteraServerProcess } catch {
            [System.Windows.MessageBox]::Show($_.Exception.Message, 'Server', 'OK', 'Warning') | Out-Null
            return
        }
        Write-LiteraLog 'Add-in server starting in the background (tray icon).'
        $port = [int](Get-LiteraAddinSettings).Port
        $deadline = (Get-Date).AddSeconds(60)
        $ready = $false
        while ((Get-Date) -lt $deadline) {
            Update-UiNow
            if ($process -and $process.HasExited) { break }
            if (Test-LiteraPortOpen -Port $port) { $ready = $true; break }
            Start-Sleep -Milliseconds 250
        }
        if ($ready) {
            Write-LiteraLog "Add-in server is listening on https://localhost:$port."
        } elseif ($process -and $process.HasExited) {
            Write-LiteraLog 'The add-in server exited right after starting - open the server log (port in use? certificate prompt declined?).' 'ERROR'
            [System.Windows.MessageBox]::Show('The add-in server stopped right after starting. Click "Open log" to see why (for example the port is in use or the certificate prompt was declined).', 'Server', 'OK', 'Warning') | Out-Null
        } else {
            Write-LiteraLog 'The add-in server is still starting after 60 seconds (is a certificate prompt waiting for an answer?). The status updates when it is ready.' 'WARN'
        }
    } finally {
        $global:ServerStarting = $false
        Update-ServerStatusDisplay
    }
}

$ManifestFolderBrowseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = 'Choose the (shared) folder that will hold the add-in manifest'
    if ($ManifestFolderBox.Text -and (Test-Path -LiteralPath $ManifestFolderBox.Text)) { $dialog.SelectedPath = $ManifestFolderBox.Text }
    if ($dialog.ShowDialog() -eq 'OK') { $ManifestFolderBox.Text = $dialog.SelectedPath }
})

$ServerLogButton.Add_Click({
    if (Test-Path -LiteralPath $ServerLogPath) { Start-Process notepad.exe -ArgumentList ('"{0}"' -f $ServerLogPath) }
    else { $AddinHintText.Text = 'There is no server log yet - start the server first.' }
})

$ServerStartButton.Add_Click({
    $addin = Save-SettingsFromUi
    if ($addin) { Restart-LiteraServerProcess }
})

$ServerStopButton.Add_Click({
    Set-ServerStatus 'Starting' 'Stopping the server...'
    Stop-LiteraServerProcess
    Write-LiteraLog 'Add-in server stopped.'
    Update-ServerStatusDisplay
})

function Invoke-ManifestGeneration {
    # Generates ONE manifest, or both, from the values currently on this window - only the add-in you ask for is written.
    param([ValidateSet('Word', 'Outlook', 'Both')][string]$Which)
    try {
        $addin = Get-AddinSettingsFromUi
        if (-not $addin.ManifestFolder) { $addin.ManifestFolder = $AddinDefaultManifestFolder; $ManifestFolderBox.Text = $AddinDefaultManifestFolder }
        $origin = "https://localhost:$($addin.Port)"
        $notes = New-Object System.Collections.Generic.List[string]
        if ($Which -eq 'Word' -or $Which -eq 'Both') {
            $wordPath = Write-LiteraAddinManifest -Folder (Get-LiteraWordManifestFolder -Addin $addin) -Origin $origin -Name $addin.Name
            $notes.Add("Word manifest: $wordPath - click Apply to Word, restart Word, then Home > Add-ins > Advanced... > SHARED FOLDER.")
            Write-LiteraLog "Word manifest generated: $wordPath"
        }
        if ($Which -eq 'Outlook' -or $Which -eq 'Both') {
            $outlookPath = Write-LiteraOutlookManifest -Folder (Get-LiteraOutlookManifestFolder -Addin $addin) -Origin $origin -Name (Get-LiteraOutlookName -Addin $addin)
            $notes.Add("Outlook manifest: $outlookPath - in Outlook remove the old add-in first, then Get Add-ins > My add-ins > Custom add-ins > Add from file.")
            Write-LiteraLog "Outlook manifest generated: $outlookPath"
        }
        Save-AppConfig -Addin $addin
        $AddinHintText.Text = $notes -join ' '
    } catch {
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Generate manifest', 'OK', 'Warning') | Out-Null
    }
}

$ServerToggleButton.Add_Click({
    if (Get-LiteraServerProcess) {
        Set-ServerStatus 'Starting' 'Stopping the server...'
        Stop-LiteraServerProcess
        Write-LiteraLog 'Add-in server stopped.'
        Update-ServerStatusDisplay
    } else {
        Restart-LiteraServerProcess    # starts it with the saved settings, then reports whether it stayed up
    }
})

$GenerateWordManifestButton.Add_Click({ Invoke-ManifestGeneration -Which Word })
$GenerateOutlookManifestButton.Add_Click({ Invoke-ManifestGeneration -Which Outlook })
$GenerateBothManifestsButton.Add_Click({ Invoke-ManifestGeneration -Which Both })

$ApplyWordButton.Add_Click({
    try {
        $addin = Get-AddinSettingsFromUi
        if (-not $addin.ManifestFolder) { $addin.ManifestFolder = $AddinDefaultManifestFolder; $ManifestFolderBox.Text = $AddinDefaultManifestFolder }
        $path = Write-LiteraAddinManifest -Folder (Get-LiteraWordManifestFolder -Addin $addin) -Origin "https://localhost:$($addin.Port)" -Name $addin.Name
        $messages = New-Object System.Collections.Generic.List[string]
        if ($addin.TrustedCatalogEnabled) {
            $wordFolder = Get-LiteraWordManifestFolder -Addin $addin
            $shareUrl = Resolve-LiteraSharePath -Folder $wordFolder
            if (-not $shareUrl -and (Test-LiteraAdministrator)) {
                $answer = [System.Windows.MessageBox]::Show("The manifest folder is not shared. Create a read-only Windows share named 'LiteraAddin' for it now? (Word's catalog will point to its Word sub-folder.)", 'Share manifest folder', 'YesNo', 'Question')
                if ($answer -eq 'Yes') { [void](New-LiteraManifestShare -Folder $addin.ManifestFolder); $shareUrl = Resolve-LiteraSharePath -Folder $wordFolder }
            }
            if ($shareUrl) {
                Register-LiteraTrustedCatalog -ShareUrl $shareUrl -CatalogId $addin.TrustedCatalogId
                $messages.Add("Trusted catalog: $shareUrl.")
            } else {
                $messages.Add('Trusted catalog NOT added: Word needs a shared folder (\\PC\Share). Share the folder in Windows (Properties > Sharing), or run this tool as administrator so it can create the share, then apply again.')
            }
        } else {
            Unregister-LiteraTrustedCatalog -CatalogId $addin.TrustedCatalogId
            $messages.Add('Trusted catalog entry removed.')
        }
        if ($addin.DeveloperSideloadEnabled) {
            Register-LiteraDeveloperManifest -ManifestPath $path
            $messages.Add("Developer sideload registered: $path.")
        } else {
            Unregister-LiteraDeveloperManifest
            $messages.Add('Developer sideload entry removed.')
        }
        Save-AppConfig -Addin $addin
        $messages.Add('Now close every Word window and start Word again, then choose Home > Add-ins > Advanced... > SHARED FOLDER, select the add-in and click Add.')
        $AddinHintText.Text = $messages -join ' '
        Write-LiteraLog "Apply to Word: $($messages -join ' ')"
    } catch {
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Apply to Word', 'OK', 'Warning') | Out-Null
    }
})

$CheckSetupButton.Add_Click({
    try { $addin = Get-AddinSettingsFromUi } catch { [System.Windows.MessageBox]::Show($_.Exception.Message, 'Check setup', 'OK', 'Warning') | Out-Null; return }
    $report = Test-LiteraAddinSetup -Addin $addin
    foreach ($reportLine in $report) { Write-LiteraLog "Check setup: $reportLine" }
    $failed = @($report | Where-Object { $_ -like '[[]FAIL]*' }).Count
    $AddinHintText.Text = if ($failed -eq 0) { 'Check setup: no problems found. If Word still does not list the add-in, close all Word windows and start it again.' } else { "Check setup: $failed problem(s) found - see the message." }
    [System.Windows.MessageBox]::Show(($report -join [Environment]::NewLine), 'Check setup', 'OK', $(if ($failed -eq 0) { 'Information' } else { 'Warning' })) | Out-Null
})

$SupportBundleButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Title = 'Save the support bundle'
    $dialog.Filter = 'Zip file (*.zip)|*.zip'
    $dialog.FileName = 'LiteraCloudCompareAPI-support-{0}.zip' -f (Get-Date -Format 'yyyyMMdd-HHmmss')
    $dialog.InitialDirectory = [Environment]::GetFolderPath('Desktop')
    if ($dialog.ShowDialog() -ne 'OK') { return }
    try {
        $bundlePath = New-LiteraSupportBundle -Destination $dialog.FileName
        $AddinHintText.Text = "Support bundle saved: $bundlePath - it holds the server log, the Check setup report and the settings with the API key removed. Logs can contain file names: look through it before sharing."
        Write-LiteraLog "Support bundle created: $bundlePath"
        Show-LiteraInFolder -Path $bundlePath
    } catch {
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Support bundle', 'OK', 'Warning') | Out-Null
    }
})
$ClearWordCacheButton.Add_Click({
    $running = @(Get-Process -Name WINWORD, OUTLOOK, EXCEL, POWERPNT -ErrorAction SilentlyContinue)
    if ($running.Count) { [System.Windows.MessageBox]::Show("Close Office first ($((($running | ForEach-Object { $_.ProcessName } | Select-Object -Unique) -join ', ')) is running), then click this again.", 'Clear Office add-in cache', 'OK', 'Warning') | Out-Null; return }
    $cacheFolder = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
    if (Test-Path -LiteralPath $cacheFolder) { Get-ChildItem -LiteralPath $cacheFolder -Force | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
    $AddinHintText.Text = 'Office add-in cache cleared (Word, Outlook, Excel and PowerPoint share it). Start the Office app again.'
    Write-LiteraLog "Cleared the Office add-in cache: $cacheFolder"
})

if ($savedConfig) {
    $OpenAfterSaveBox.IsChecked = [bool]$savedConfig.OpenAfterSave
    $SaveInSingleFolderBox.IsChecked = [bool]$savedConfig.SaveInSingleFolder
}
$SaveInSingleFolderBox.Add_Checked({ Update-SaveModeDisplays })
$SaveInSingleFolderBox.Add_Unchecked({ Update-SaveModeDisplays })

Set-AddinSettingsUi
Update-ServerStatusDisplay
$script:ServerStatusTimer = New-Object Windows.Threading.DispatcherTimer
$script:ServerStatusTimer.Interval = [TimeSpan]::FromSeconds(2)
$script:ServerStatusTimer.Add_Tick({ Update-ServerStatusDisplay })
$script:ServerStatusTimer.Start()

# ----------------------------------------------------------------------------
# Activity log panel: shown/hidden from the hide icon in its header, the "Log" button in the window header, or the
# checkbox in Settings.  The choice is saved, and the panel keeps the height the splitter gave it.
# ----------------------------------------------------------------------------
$global:LogPanelHeight = 150
$global:LogPanelBusy = $false

function Set-LogPanelVisible {
    param([bool]$Visible, [switch]$Save)
    if ($global:LogPanelBusy) { return }
    $global:LogPanelBusy = $true
    try {
        if ($LogPanel.Visibility -eq 'Visible' -and $LogRow.ActualHeight -gt 60) { $global:LogPanelHeight = $LogRow.ActualHeight }
        $visibility = if ($Visible) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
        $LogPanel.Visibility = $visibility
        $LogSplitter.Visibility = $visibility
        $LogRow.MinHeight = if ($Visible) { 70 } else { 0 }
        $LogRow.Height = if ($Visible) { [System.Windows.GridLength]::new($global:LogPanelHeight) } else { [System.Windows.GridLength]::new(0) }
        $ShowLogButton.Visibility = if ($Visible) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible }
        $ShowLogBox.IsChecked = $Visible
        if ($Visible -and (Get-Command -Name Update-LogView -CommandType Function -ErrorAction SilentlyContinue)) { Update-LogView }   # not defined yet during start-up
    } finally { $global:LogPanelBusy = $false }
    if ($Save) { Save-AppConfig -ShowActivityLog $Visible }
}

$ShowLogBox.Add_Checked({ Set-LogPanelVisible $true -Save })
$ShowLogBox.Add_Unchecked({ Set-LogPanelVisible $false -Save })
$ShowLogButton.Add_Click({ Set-LogPanelVisible $true -Save })
$ToggleLogButton.Add_Click({ Set-LogPanelVisible $false -Save })
Set-LogPanelVisible $(if ($savedConfig) { [bool]$savedConfig.ShowActivityLog } else { $true })
# ----------------------------------------------------------------------------
# Compare presets - windows and Settings manager.
#   Show-LiteraPresetEditor  the Add / Edit window: name, comparison type and every overridable setting of that type
#                            (generated from the OpenAPI schema), each with an "include" tick - only ticked settings are saved.
#   Read-LiteraInput         a one-line prompt (used by "Save as").
#   Settings > COMPARE PRESETS lists the presets: Add, Edit, Save as, Delete, Set / Clear default.
#   The comparison tabs get a preset drop-down and "Save as preset...".
# State shared with the handlers lives in objects (not in function-scope variables): WPF delegates run outside this scope.
# ----------------------------------------------------------------------------
function Read-LiteraInput {
    # Returns the entered text, or $null when cancelled.
    param($Owner, [string]$Title, [string]$Prompt, [string]$Default = '')
    $promptXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="440" SizeToContent="Height" WindowStartupLocation="CenterOwner" ResizeMode="NoResize" ShowInTaskbar="False" Background="#F4F7FC" FontFamily="Segoe UI" FontSize="13">
  <StackPanel Margin="18">
    <TextBlock x:Name="PromptText" TextWrapping="Wrap" Margin="0,0,0,8"/>
    <TextBox x:Name="PromptBox" MinHeight="30" Padding="8,4" VerticalContentAlignment="Center"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="PromptOk" Content="OK" Width="86" Padding="0,6" IsDefault="True" Margin="0,0,8,0"/>
      <Button x:Name="PromptCancel" Content="Cancel" Width="86" Padding="0,6" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$promptXaml)))
    $window.Title = $Title
    if ($Owner) { $window.Owner = $Owner }
    $box = $window.FindName('PromptBox')
    $window.FindName('PromptText').Text = $Prompt
    $box.Text = $Default
    $answer = [pscustomobject]@{ Value = $null }
    $window.FindName('PromptOk').Add_Click({ $answer.Value = [string]$box.Text; $window.Close() }.GetNewClosure())
    $window.Add_ContentRendered({ $box.Focus() | Out-Null; $box.SelectAll() }.GetNewClosure())
    [void]$window.ShowDialog()
    return $answer.Value
}

function Get-PresetRowValue {
    # The typed value of one setting row (throws a readable message for a bad number).
    param($Row)
    $definition = $Row.Definition
    switch ($definition.t) {
        'boolean' { return ([string]$Row.Editor.SelectedItem -eq 'true') }
        'enum' {
            $choice = [string]$Row.Editor.SelectedItem
            if ($definition.b -and ($choice -eq 'true' -or $choice -eq 'false')) { return ($choice -eq 'true') }
            return $choice
        }
        'integer' {
            $number = 0
            if (-not [int]::TryParse(([string]$Row.Editor.Text).Trim(), [ref]$number)) { throw "'$($definition.n)' must be a whole number." }
            return $number
        }
        'array' { return , @(([string]$Row.Editor.Text -split ',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        default { return [string]$Row.Editor.Text }
    }
}

function Set-PresetRowValue {
    param($Row, $Value)
    switch ($Row.Definition.t) {
        'boolean' {
            $isTrue = if ($Value -is [string]) { $Value -ieq 'true' } else { [bool]$Value }
            $Row.Editor.SelectedItem = if ($isTrue) { 'true' } else { 'false' }
        }
        'enum' {
            $text = if ($Value -is [bool]) { if ($Value) { 'true' } else { 'false' } } else { [string]$Value }
            $match = @($Row.Editor.Items | Where-Object { [string]$_ -ieq $text }) | Select-Object -First 1
            if (-not $match) { [void]$Row.Editor.Items.Add($text); $match = $text }
            $Row.Editor.SelectedItem = $match
        }
        'array' { $Row.Editor.Text = (@($Value) -join ', ') }
        default { $Row.Editor.Text = [string]$Value }
    }
}

function Get-PresetEditorSettings {
    # Everything ticked in the editor (plus settings this tool has no control for, kept as they were) as an ordered dictionary.
    param($State)
    $settings = [ordered]@{}
    foreach ($row in $State.Rows) {
        if ($row.Include.IsChecked) { $settings[[string]$row.Definition.n] = Get-PresetRowValue -Row $row }
    }
    foreach ($key in $State.Extra.Keys) { $settings[[string]$key] = $State.Extra[$key] }
    return $settings
}

function Update-PresetPreview {
    param($State)
    try {
        $settings = Get-PresetEditorSettings -State $State
        $State.Preview.Text = if ($settings.Count) { $settings | ConvertTo-Json -Depth 6 } else { '{}' }
        $State.Counter.Text = "$($settings.Count) setting(s) included"
    } catch {
        $State.Preview.Text = "Fix this first: $($_.Exception.Message)"
    }
}

function Update-PresetFilter {
    param($State)
    $needle = ([string]$State.Filter.Text).Trim().ToLowerInvariant()
    $onlyIncluded = [bool]$State.OnlyIncluded.IsChecked
    foreach ($row in $State.Rows) {
        $isMatch = (-not $needle) -or $row.Definition.n.ToLowerInvariant().Contains($needle) -or ([string]$row.Definition.d).ToLowerInvariant().Contains($needle)
        $visible = $isMatch -and (-not $onlyIncluded -or [bool]$row.Include.IsChecked)
        $row.Container.Visibility = if ($visible) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    }
}

function New-PresetRow {
    # One overridable setting: [include tick] [name + description] [editor].  The editor is only usable while the tick is set.
    param($State, $Definition)
    $grid = New-Object System.Windows.Controls.Grid
    $grid.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
    foreach ($width in @(30, '*', 240)) {
        $column = New-Object System.Windows.Controls.ColumnDefinition
        $column.Width = if ($width -eq '*') { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { New-Object System.Windows.GridLength($width) }
        $grid.ColumnDefinitions.Add($column)
    }
    $include = New-Object System.Windows.Controls.CheckBox
    $include.VerticalAlignment = 'Top'
    $include.Margin = New-Object System.Windows.Thickness(0, 4, 0, 0)
    $include.ToolTip = 'Tick to include this setting in the preset'
    [System.Windows.Controls.Grid]::SetColumn($include, 0)

    $label = New-Object System.Windows.Controls.StackPanel
    $label.Margin = New-Object System.Windows.Thickness(0, 0, 12, 0)
    $nameText = New-Object System.Windows.Controls.TextBlock
    $nameText.Text = $Definition.n
    $nameText.FontWeight = 'SemiBold'
    $descriptionText = New-Object System.Windows.Controls.TextBlock
    $descriptionText.Text = [string]$Definition.d
    $descriptionText.TextWrapping = 'Wrap'
    $descriptionText.FontSize = 11.5
    $descriptionText.Foreground = [System.Windows.Media.Brushes]::SlateGray
    [void]$label.Children.Add($nameText)
    [void]$label.Children.Add($descriptionText)
    [System.Windows.Controls.Grid]::SetColumn($label, 1)

    $onChange = { Update-PresetPreview -State $State; Update-PresetFilter -State $State }.GetNewClosure()
    if ($Definition.t -eq 'boolean' -or $Definition.t -eq 'enum') {
        $editor = New-Object System.Windows.Controls.ComboBox
        $choices = if ($Definition.t -eq 'boolean') { @('true', 'false') } else { @($Definition.e) }
        foreach ($choice in $choices) { [void]$editor.Items.Add([string]$choice) }
        $editor.SelectedIndex = 0
        $editor.Add_SelectionChanged($onChange)
    } else {
        $editor = New-Object System.Windows.Controls.TextBox
        $editor.VerticalContentAlignment = 'Center'
        if ($Definition.t -eq 'array') { $editor.ToolTip = "Comma-separated. Allowed: $(@($Definition.e) -join ', ')" }
        elseif ($Definition.t -eq 'string' -and $Definition.m) { $editor.MaxLength = [int]$Definition.m }
        $editor.Add_TextChanged($onChange)
    }
    $editor.IsEnabled = $false
    $editor.VerticalAlignment = 'Top'
    [System.Windows.Controls.Grid]::SetColumn($editor, 2)
    $include.Add_Checked({ $editor.IsEnabled = $true; Update-PresetPreview -State $State; Update-PresetFilter -State $State }.GetNewClosure())
    $include.Add_Unchecked({ $editor.IsEnabled = $false; Update-PresetPreview -State $State; Update-PresetFilter -State $State }.GetNewClosure())

    [void]$grid.Children.Add($include)
    [void]$grid.Children.Add($label)
    [void]$grid.Children.Add($editor)
    return [pscustomobject]@{ Definition = $Definition; Container = $grid; Include = $include; Editor = $editor }
}

function Build-PresetRows {
    # (Re)builds the setting rows for a comparison type and ticks the ones present in -Existing (an ordered dictionary).
    param($State, [string]$TypeKey, $Existing = $null)
    $State.Panel.Children.Clear()
    $State.Rows.Clear()
    $State.Extra = [ordered]@{}
    $byName = @{}
    foreach ($definition in @(Get-LiteraSettingsSchema -TypeKey $TypeKey)) {
        $row = New-PresetRow -State $State -Definition $definition
        [void]$State.Panel.Children.Add($row.Container)
        $State.Rows.Add($row)
        $byName[([string]$definition.n).ToLowerInvariant()] = $row
    }
    if ($Existing) {
        foreach ($key in @($Existing.Keys)) {
            $row = $byName[([string]$key).ToLowerInvariant()]
            if ($row) { Set-PresetRowValue -Row $row -Value $Existing[$key]; $row.Include.IsChecked = $true }
            else { $State.Extra[[string]$key] = $Existing[$key] }    # not in the schema: kept untouched
        }
    }
    Update-PresetPreview -State $State
    Update-PresetFilter -State $State
}

function Save-PresetFromEditor {
    param($State, [bool]$AsNew)
    $window = $State.Window
    $typeKey = [string]$State.TypeBox.SelectedItem
    $name = ([string]$State.NameBox.Text).Trim()
    try { $settings = Get-PresetEditorSettings -State $State } catch { [System.Windows.MessageBox]::Show($window, $_.Exception.Message, 'Preset', 'OK', 'Warning') | Out-Null; return }
    $replace = $State.OriginalName
    if ($AsNew) {
        $newName = Read-LiteraInput -Owner $window -Title 'Save as preset' -Prompt "Name for the new $typeKey preset:" -Default $(if ($name) { "$name copy" } else { '' })
        if ([string]::IsNullOrWhiteSpace($newName)) { return }
        $name = $newName.Trim()
        $replace = ''
    }
    if (-not $name) { [System.Windows.MessageBox]::Show($window, 'Enter a name for the preset.', 'Preset', 'OK', 'Warning') | Out-Null; return }
    $existing = Get-LiteraPreset -TypeKey $typeKey -Name $name
    if ($existing -and -not ($replace -and $replace -ieq $name)) {
        $answer = [System.Windows.MessageBox]::Show($window, "A $typeKey preset named '$($existing.Name)' already exists. Replace it?", 'Preset', 'YesNo', 'Question')
        if ($answer -ne 'Yes') { return }
    }
    try { Save-LiteraPreset -Name $name -TypeKey $typeKey -Settings $settings -ReplaceName $replace } catch { [System.Windows.MessageBox]::Show($window, $_.Exception.Message, 'Preset', 'OK', 'Warning') | Out-Null; return }
    Write-LiteraLog "Preset saved: '$name' ($typeKey, $($settings.Count) setting(s))."
    $State.SavedName = $name
    $window.Close()
}

function Show-LiteraPresetEditor {
    # Add: no -Preset.  Edit: -Preset is an object from Get-LiteraPreset.  Returns the saved preset's name, or $null.
    param($Owner, $Preset = $null)
    $editorXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="860" Height="760" MinWidth="680" MinHeight="520" WindowStartupLocation="CenterOwner" ShowInTaskbar="False" Background="#F4F7FC" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Background" Value="#E8EEFF"/><Setter Property="Foreground" Value="#243E9E"/><Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.88"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="TextBox"><Setter Property="Padding" Value="8,4"/><Setter Property="MinHeight" Value="30"/><Setter Property="Background" Value="#F8FAFD"/><Setter Property="BorderBrush" Value="#D8E1EF"/></Style>
    <Style TargetType="ComboBox"><Setter Property="MinHeight" Value="30"/><Setter Property="VerticalContentAlignment" Value="Center"/></Style>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <Grid Grid.Row="0" Margin="0,0,0,10">
      <Grid.ColumnDefinitions><ColumnDefinition Width="70"/><ColumnDefinition Width="*"/><ColumnDefinition Width="24"/><ColumnDefinition Width="110"/><ColumnDefinition Width="250"/></Grid.ColumnDefinitions>
      <TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Name"/>
      <TextBox x:Name="PresetNameBox" Grid.Column="1" MaxLength="64" ToolTip="Required - at most 64 characters"/>
      <TextBlock Grid.Column="3" VerticalAlignment="Center" FontWeight="SemiBold" Text="Comparison"/>
      <ComboBox x:Name="PresetTypeBox" Grid.Column="4" ToolTip="The settings differ per comparison type"/>
    </Grid>
    <Grid Grid.Row="1" Margin="0,0,0,8">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBox x:Name="PresetFilterBox" ToolTip="Filter the settings by name or description"/>
      <CheckBox x:Name="PresetOnlyIncludedBox" Grid.Column="1" Margin="14,0,0,0" VerticalAlignment="Center" Content="Show only included"/>
    </Grid>
    <Border Grid.Row="2" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8">
      <ScrollViewer VerticalScrollBarVisibility="Auto"><StackPanel x:Name="PresetSettingsPanel" Margin="14,12,14,2"/></ScrollViewer>
    </Border>
    <Expander Grid.Row="3" Margin="0,10,0,0" Header="JSON that will be sent as settingsOverride" FontWeight="SemiBold" Foreground="#243E9E">
      <TextBox x:Name="PresetPreviewBox" Height="110" IsReadOnly="True" AcceptsReturn="True" FontFamily="Consolas" FontSize="11.5" VerticalScrollBarVisibility="Auto" Margin="0,6,0,0" TextElement.FontWeight="Normal" TextElement.Foreground="#1E293B"/>
    </Expander>
    <DockPanel Grid.Row="4" Margin="0,12,0,0">
      <TextBlock x:Name="PresetCounterText" DockPanel.Dock="Left" VerticalAlignment="Center" Foreground="#64748B"/>
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
        <Button x:Name="PresetSaveButton" Content="Save" MinWidth="90" Background="#3659C9" Foreground="White" Margin="0,0,8,0"/>
        <Button x:Name="PresetSaveAsButton" Content="Save as…" MinWidth="90" Margin="0,0,8,0" ToolTip="Save these settings under a new name"/>
        <Button x:Name="PresetCancelButton" Content="Cancel" MinWidth="90" IsCancel="True"/>
      </StackPanel>
    </DockPanel>
  </Grid>
</Window>
'@
    $window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$editorXaml)))
    if ($Owner) { $window.Owner = $Owner }
    $state = [pscustomobject]@{
        Window = $window; Rows = (New-Object System.Collections.Generic.List[object]); Extra = [ordered]@{}
        NameBox = $window.FindName('PresetNameBox'); TypeBox = $window.FindName('PresetTypeBox'); Filter = $window.FindName('PresetFilterBox')
        OnlyIncluded = $window.FindName('PresetOnlyIncludedBox'); Panel = $window.FindName('PresetSettingsPanel'); Preview = $window.FindName('PresetPreviewBox')
        Counter = $window.FindName('PresetCounterText'); OriginalName = ''; SavedName = $null
    }
    foreach ($type in $ComparisonTypes) { [void]$state.TypeBox.Items.Add([string]$type.Key) }
    if ($Preset) {
        $window.Title = "Edit preset - $($Preset.Name)"
        $state.OriginalName = [string]$Preset.Name
        $state.NameBox.Text = [string]$Preset.Name
        $state.TypeBox.SelectedItem = [string]$Preset.Type
        $state.TypeBox.IsEnabled = $false          # a preset's settings only make sense for its own comparison type
        Build-PresetRows -State $state -TypeKey ([string]$Preset.Type) -Existing $Preset.Settings
    } else {
        $window.Title = 'Add preset'
        $state.TypeBox.SelectedIndex = 0
        Build-PresetRows -State $state -TypeKey ([string]$state.TypeBox.SelectedItem)
    }
    $state.TypeBox.Add_SelectionChanged({
        if ($state.TypeBox.IsEnabled -and $state.TypeBox.SelectedItem) { Build-PresetRows -State $state -TypeKey ([string]$state.TypeBox.SelectedItem) }
    }.GetNewClosure())
    $state.Filter.Add_TextChanged({ Update-PresetFilter -State $state }.GetNewClosure())
    $state.OnlyIncluded.Add_Checked({ Update-PresetFilter -State $state }.GetNewClosure())
    $state.OnlyIncluded.Add_Unchecked({ Update-PresetFilter -State $state }.GetNewClosure())
    $window.FindName('PresetSaveButton').Add_Click({ Save-PresetFromEditor -State $state -AsNew $false }.GetNewClosure())
    $window.FindName('PresetSaveAsButton').Add_Click({ Save-PresetFromEditor -State $state -AsNew $true }.GetNewClosure())
    $window.Add_ContentRendered({ $state.NameBox.Focus() | Out-Null }.GetNewClosure())
    [void]$window.ShowDialog()
    return $state.SavedName
}

# --- comparison tabs: the preset drop-down ---------------------------------------------------------------------------
function Update-TabPresetList {
    # Item 0 means "no extra preset": nothing is added - except the default preset of the type, which is always sent.
    param($Combo, [string]$TypeKey)
    $previous = if ($Combo.SelectedIndex -gt 0) { [string]$Combo.SelectedItem } else { '' }
    $default = Get-LiteraDefaultPresetName -TypeKey $TypeKey
    $Combo.Items.Clear()
    [void]$Combo.Items.Add($(if ($default) { "Default preset: $default" } else { '(none)' }))
    foreach ($name in @(Get-LiteraPresetNames -TypeKey $TypeKey)) { if ($name -ne $default) { [void]$Combo.Items.Add($name) } }
    $index = if ($previous) { $Combo.Items.IndexOf($previous) } else { 0 }
    $Combo.SelectedIndex = if ($index -ge 0) { $index } else { 0 }
}

function Save-PresetFromTab {
    # "Save as preset..." on a tab: the selected preset's settings plus the Settings JSON box become a new preset.
    param($Context)
    $typeKey = [string]$Context.TypeDef.Key
    $selected = if ($Context.Preset.SelectedIndex -gt 0) { [string]$Context.Preset.SelectedItem } else { '' }
    try { $settings = Resolve-LiteraPresetSettings -TypeKey $typeKey -PresetName $selected -ManualJson $Context.SettingsOverride.Text -SkipDefault }
    catch { [System.Windows.MessageBox]::Show($_.Exception.Message, 'Save as preset', 'OK', 'Warning') | Out-Null; return }
    if ($settings.Count -eq 0) {
        [System.Windows.MessageBox]::Show('There is nothing to save yet: choose a preset or type settings into the Settings JSON box first.', 'Save as preset', 'OK', 'Information') | Out-Null
        return
    }
    $name = Read-LiteraInput -Owner $window -Title 'Save as preset' -Prompt "Name for the new $typeKey preset:" -Default ''
    if ([string]::IsNullOrWhiteSpace($name)) { return }
    $name = $name.Trim()
    if (Get-LiteraPreset -TypeKey $typeKey -Name $name) {
        if ([System.Windows.MessageBox]::Show("A $typeKey preset named '$name' already exists. Replace it?", 'Save as preset', 'YesNo', 'Question') -ne 'Yes') { return }
    }
    try { Save-LiteraPreset -Name $name -TypeKey $typeKey -Settings $settings } catch { [System.Windows.MessageBox]::Show($_.Exception.Message, 'Save as preset', 'OK', 'Warning') | Out-Null; return }
    Write-LiteraLog "[$typeKey] Preset saved: '$name' ($($settings.Count) setting(s))."
    Update-PresetUi
    $index = $Context.Preset.Items.IndexOf($name)
    if ($index -ge 0) { $Context.Preset.SelectedIndex = $index }
}

# --- Settings window: COMPARE PRESETS ----------------------------------------------------------------------------------
function Update-PresetButtons {
    $item = $PresetList.SelectedItem
    $selected = if ($item) { $item.Tag } else { $null }
    $has = [bool]$selected
    $PresetEditButton.IsEnabled = $has
    $PresetSaveAsButton.IsEnabled = $has
    $PresetDeleteButton.IsEnabled = $has
    $PresetDefaultButton.IsEnabled = ($has -and -not $selected.IsDefault)
    $PresetClearDefaultButton.IsEnabled = ($has -and $selected.IsDefault)
}

function Update-PresetListUi {
    $previous = if ($PresetList.SelectedItem) { "$($PresetList.SelectedItem.Tag.Type)|$($PresetList.SelectedItem.Tag.Name)" } else { '' }
    $PresetList.Items.Clear()
    $store = Read-LiteraPresetStore
    foreach ($preset in @($store.Presets | Sort-Object Type, Name)) {
        $isDefault = $store.Defaults.Contains($preset.Type) -and ([string]$store.Defaults[$preset.Type] -ieq $preset.Name)
        $item = New-Object System.Windows.Controls.ListBoxItem
        $item.Content = '{0}   -   {1}{2}' -f $preset.Name, $preset.Type, $(if ($isDefault) { '   [default]' } else { '' })
        $item.Tag = [pscustomobject]@{ Name = $preset.Name; Type = $preset.Type; IsDefault = $isDefault }
        [void]$PresetList.Items.Add($item)
        if ("$($preset.Type)|$($preset.Name)" -eq $previous) { $PresetList.SelectedItem = $item }
    }
    Update-PresetButtons
}

function Update-PresetUi {
    # Called after any change: the Settings list and every comparison tab's drop-down.
    Update-PresetListUi
    foreach ($tab in @($MainTabs.Items)) {
        $combo = $tab.FindName('PresetBox')
        $run = $tab.FindName('RunButton')
        if ($combo -and $run -and $run.Tag) { Update-TabPresetList -Combo $combo -TypeKey ([string]$run.Tag.TypeDef.Key) }
    }
}

function Invoke-PresetEdit {
    $item = $PresetList.SelectedItem
    if (-not $item) { return }
    $preset = Get-LiteraPreset -TypeKey $item.Tag.Type -Name $item.Tag.Name
    if (-not $preset) { Update-PresetUi; return }
    if (Show-LiteraPresetEditor -Owner $settingsWindow -Preset $preset) { Update-PresetUi }
}

$PresetList.Add_SelectionChanged({ Update-PresetButtons })
$PresetList.Add_MouseDoubleClick({ Invoke-PresetEdit })
$PresetAddButton.Add_Click({ if (Show-LiteraPresetEditor -Owner $settingsWindow) { Update-PresetUi } })
$PresetEditButton.Add_Click({ Invoke-PresetEdit })
$PresetSaveAsButton.Add_Click({
    $item = $PresetList.SelectedItem
    if (-not $item) { return }
    $preset = Get-LiteraPreset -TypeKey $item.Tag.Type -Name $item.Tag.Name
    if (-not $preset) { Update-PresetUi; return }
    $name = Read-LiteraInput -Owner $settingsWindow -Title 'Save as preset' -Prompt "Name for the copy of '$($preset.Name)':" -Default "$($preset.Name) copy"
    if ([string]::IsNullOrWhiteSpace($name)) { return }
    $name = $name.Trim()
    if ((Get-LiteraPreset -TypeKey $preset.Type -Name $name) -and ([System.Windows.MessageBox]::Show($settingsWindow, "A $($preset.Type) preset named '$name' already exists. Replace it?", 'Save as preset', 'YesNo', 'Question') -ne 'Yes')) { return }
    try { Save-LiteraPreset -Name $name -TypeKey $preset.Type -Settings $preset.Settings; Write-LiteraLog "Preset saved: '$name' ($($preset.Type))."; Update-PresetUi }
    catch { [System.Windows.MessageBox]::Show($settingsWindow, $_.Exception.Message, 'Save as preset', 'OK', 'Warning') | Out-Null }
})
$PresetDeleteButton.Add_Click({
    $item = $PresetList.SelectedItem
    if (-not $item) { return }
    if ([System.Windows.MessageBox]::Show($settingsWindow, "Delete the preset '$($item.Tag.Name)' ($($item.Tag.Type))?", 'Delete preset', 'YesNo', 'Question') -ne 'Yes') { return }
    Remove-LiteraPreset -TypeKey $item.Tag.Type -Name $item.Tag.Name
    Write-LiteraLog "Preset deleted: '$($item.Tag.Name)' ($($item.Tag.Type))."
    Update-PresetUi
})
$PresetDefaultButton.Add_Click({
    $item = $PresetList.SelectedItem
    if (-not $item) { return }
    try { Set-LiteraDefaultPreset -TypeKey $item.Tag.Type -Name $item.Tag.Name; Write-LiteraLog "Default preset for $($item.Tag.Type): '$($item.Tag.Name)' - its values are now always sent."; Update-PresetUi }
    catch { [System.Windows.MessageBox]::Show($settingsWindow, $_.Exception.Message, 'Default preset', 'OK', 'Warning') | Out-Null }
})
$PresetClearDefaultButton.Add_Click({
    $item = $PresetList.SelectedItem
    if (-not $item) { return }
    Set-LiteraDefaultPreset -TypeKey $item.Tag.Type -Name ''
    Write-LiteraLog "Default preset for $($item.Tag.Type) cleared."
    Update-PresetUi
})
Update-PresetListUi
function Update-LogView {
    $stringBuilder = New-Object System.Text.StringBuilder
    foreach ($entry in @($global:LiteraLogEntries)) {
        if (Test-LogEntryVisible $entry) { [void]$stringBuilder.Append("[$($entry.Time)] [$($entry.Level)] $($entry.Message)`r`n") }
    }
    $LogBox.Text = $stringBuilder.ToString()
    $LogBox.ScrollToEnd()
}

# Connection state is deliberately separate from whether credentials happen to
# be populated.  A key on disk is not proof that the service is reachable.
$script:ConnectionState = 'Unverified'
$script:ConnectionRequestId = 0
$script:ConnectionActionControls = New-Object System.Collections.ArrayList
$script:ConnectionDebounceTimer = New-Object Windows.Threading.DispatcherTimer
$script:ConnectionDebounceTimer.Interval = [TimeSpan]::FromMilliseconds(700)

function Update-ConnectionActionState {
    $enabled = $script:ConnectionState -eq 'Connected'
    foreach ($control in @($script:ConnectionActionControls)) {
        if ($control) { $control.IsEnabled = $enabled }
    }
}

function Register-ConnectionAction {
    param($Control)
    [void]$script:ConnectionActionControls.Add($Control)
    Update-ConnectionActionState
}

function Set-ConnectionStatus {
    # Message = full text (Settings window, tooltip of the header icon); Short = the text beside the icon in the header.
    param([string]$State, [string]$Message, [string]$Short = '')
    $script:ConnectionState = $State
    $notConfigured = [string]::IsNullOrWhiteSpace($BaseUrlBox.Text) -or [string]::IsNullOrWhiteSpace($ApiKeyBox.Password)
    # The header sits on a dark gradient (light text); the Settings window is white (dark text).
    $slash = $false; $pulse = $false; $hint = ''
    switch ($State) {
        'Connected' { $headerBrush = [Windows.Media.Brushes]::PaleGreen;            $settingsColor = '#15803D'; $iconColor = '#8DF0B2'; $hint = 'Click to check again.' }
        'Checking'  { $headerBrush = [Windows.Media.Brushes]::LightSkyBlue;         $settingsColor = '#1D4ED8'; $iconColor = '#BFD6FF'; $pulse = $true }
        'Failed'    { $headerBrush = [Windows.Media.Brushes]::LightPink;            $settingsColor = '#B91C1C'; $iconColor = '#FF9C94'; $slash = $true; $hint = 'Click to retry now.' }
        default     {
            $headerBrush = [Windows.Media.Brushes]::LightGoldenrodYellow;           $settingsColor = '#B45309'
            if ($notConfigured) { $iconColor = '#CBD5E1'; $slash = $true; $hint = 'Click to open Settings.' } else { $iconColor = '#FFE08A'; $hint = 'Click to check now.' }
        }
    }
    $StatusText.Foreground = $headerBrush
    $StatusText.Text = if ($Short) { $Short } else { $Message }
    # The Wi-Fi style icon: three arcs and a dot; a slash across it when there is no connection.
    $iconBrush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($iconColor)
    foreach ($arc in @($WifiArcOuter, $WifiArcMiddle, $WifiArcInner)) { $arc.Stroke = $iconBrush }
    $WifiDot.Fill = $iconBrush
    $WifiSlash.Visibility = if ($slash) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    if ($pulse) {
        $animation = New-Object System.Windows.Media.Animation.DoubleAnimation(1.0, 0.3, [TimeSpan]::FromMilliseconds(650))
        $animation.AutoReverse = $true
        $animation.RepeatBehavior = [System.Windows.Media.Animation.RepeatBehavior]::Forever
        $ConnectionIcon.BeginAnimation([System.Windows.UIElement]::OpacityProperty, $animation)
    } else {
        $ConnectionIcon.BeginAnimation([System.Windows.UIElement]::OpacityProperty, $null)
        $ConnectionIcon.Opacity = 1.0
    }
    $ConnectionPill.ToolTip = if ($hint) { "$Message`n$hint" } else { $Message }
    if ($SettingsStatusText) {
        $SettingsStatusText.Foreground = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($settingsColor)
        $SettingsStatusText.Text = $Message
    }
    Update-ConnectionActionState
}

function Get-GlobalOutputFolder {
    # The global output folder from Settings, or $null when it is not set or no longer exists.
    $path = ([string]$GlobalOutputFolderBox.Text).Trim()
    if ($path -and (Test-Path -LiteralPath $path -PathType Container)) { return $path }
    return $null
}

function Update-OutputFolderDisplays {
    # Shows, under each tab's folder box and in the Collection Runner, which folder results will actually go to.
    $globalFolder = Get-GlobalOutputFolder
    foreach ($tab in @($MainTabs.Items)) {
        $hint = $tab.FindName('OutputFolderHint'); $folderBox = $tab.FindName('OutputFolderBox')
        if (-not $hint -or -not $folderBox) { continue }
        $tabFolder = [string]$folderBox.Text
        $hint.Text = if ($tabFolder -and (Test-Path -LiteralPath $tabFolder)) { "This tab's own folder is used; it overrides the global output folder." }
                     elseif ($globalFolder) { "No folder chosen for this tab - using the global output folder: $globalFolder" }
                     else { 'No folder chosen yet. You will be asked for one on the first run, or set a global output folder under Settings.' }
    }
    if ($script:RunnerOutputFolder) { $OutputFolderText.Text = "Output: $($script:RunnerOutputFolder)" }
    elseif ($globalFolder) { $OutputFolderText.Text = "Output: $globalFolder (global output folder)" }
    else { $OutputFolderText.Text = 'Output: not set - choose a folder, or set a global output folder under Settings' }
}

function Update-LiteraCapabilities {
    # Applies the tenant's capabilities (GET /compare/comparison/info) to the tabs: a tab whose comparison family is
    # not offered is disabled, and the result type / format lists are limited to what the tenant reports.  A tab is
    # offered when its exact type is listed (or, for the two presentation tabs, the generic presentation type); formats are only narrowed when
    # the exact type is listed.  Nothing is stored, so reconnecting to another tenant starts from the full lists.
    param($Info)
    try {
        $reported = @($Info.comparisons | Where-Object { $_ })
        if ($reported.Count -eq 0) { Write-LiteraLog 'Capabilities: the info response listed no comparison types, so the tabs were left unchanged.' 'WARN'; return }
        $tabFamilies = @{
            'Documents (Word)'             = @{ Exact = @('DocumentsComparison'); Generic = @() }
            'Presentations - Inline'       = @{ Exact = @('PresentationsComparisonInline'); Generic = @('PresentationComparison', 'PresentationsComparison') }
            'Presentations - Side by Side' = @{ Exact = @('PresentationsComparisonSideBySide'); Generic = @('PresentationComparison', 'PresentationsComparison') }
            'Spreadsheets (Excel)'         = @{ Exact = @('SpreadsheetsComparison'); Generic = @() }
        }
        foreach ($tab in @($MainTabs.Items)) {
            $tabKey = [string]$tab.Header
            if (-not $tabFamilies.ContainsKey($tabKey)) { continue }
            $runButton = $tab.FindName('RunButton')
            if (-not $runButton -or -not $runButton.Tag) { continue }
            $tag = $runButton.Tag; $family = $tabFamilies[$tabKey]
            $offered = [bool](@($reported | Where-Object { $family.Exact -contains [string]$_.type -or $family.Generic -contains [string]$_.type }).Count)
            $tab.IsEnabled = $offered
            $tab.ToolTip = if ($offered) { $null } else { 'Not offered by this tenant - the capabilities endpoint does not list it.' }
            if (-not $offered) { Write-LiteraLog "Capabilities: '$tabKey' is not offered by this tenant, so its tab was disabled." 'WARN'; continue }
            $exact = $reported | Where-Object { $family.Exact -contains [string]$_.type } | Select-Object -First 1
            $allowed = $null
            if ($exact -and $exact.resultFiles) {
                $allowed = @{}
                foreach ($resultFile in @($exact.resultFiles)) { $allowed[[string]$resultFile.type] = @($resultFile.formats) }
            }
            $tag.TypeDef.AllowedResults = $allowed
            $types = @($tag.TypeDef.ResultOptions.Keys | Where-Object { -not $allowed -or $allowed.ContainsKey([string]$_) })
            if ($types.Count -eq 0) { $types = @($tag.TypeDef.ResultOptions.Keys); $tag.TypeDef.AllowedResults = $null }
            $previous = [string]$tag.ResultType.SelectedItem
            $tag.ResultType.Items.Clear()
            foreach ($resultTypeName in $types) { [void]$tag.ResultType.Items.Add($resultTypeName) }
            $tag.ResultType.SelectedItem = if ($types -contains $previous) { $previous } else { $types[0] }
            $tag.ResultType.IsEnabled = ($types.Count -gt 1)
        }
        Write-LiteraLog "Capabilities applied from the tenant's info response ($($reported.Count) comparison type(s))."
    } catch { Write-LiteraLog "Capabilities could not be applied: $($_.Exception.Message)" 'WARN' }
}

function Start-LiteraConnectionTest {
    # -Quiet is the background re-check: it keeps the current state while it runs (no flicker of the buttons), skips the log
    # unless the state changes, and leaves the capabilities and the saved settings alone while the connection stays healthy.
    param([switch]$Automatic, [switch]$Quiet)
    $baseUrl = $BaseUrlBox.Text.Trim().TrimEnd('/')
    $key = $ApiKeyBox.Password.Trim()
    if ([string]::IsNullOrWhiteSpace($baseUrl) -or [string]::IsNullOrWhiteSpace($key)) {
        Set-ConnectionStatus 'Unverified' 'Not connected — open Settings (gear) and add your Base URL and API key.' 'Not set up — click to open Settings'
        return
    }
    $baseUrlProblem = Test-LiteraBaseUrl -BaseUrl $baseUrl
    if ($baseUrlProblem) {
        Set-ConnectionStatus 'Failed' $baseUrlProblem 'Disconnected — check the Base URL'
        Write-LiteraLog $baseUrlProblem 'ERROR'
        return
    }

    $stateBefore = $script:ConnectionState
    $script:ConnectionRequestId++
    $requestId = $script:ConnectionRequestId
    $checkingMessage = if ($Automatic) {
        if ($script:LastVerifiedAt) { "Checking saved connection… Last verified: $script:LastVerifiedAt" } else { 'Checking saved connection…' }
    } else { 'Checking connection…' }
    if (-not $Quiet) {
        Set-ConnectionStatus 'Checking' $checkingMessage 'Checking connection…'
        $TestButton.IsEnabled = $false
        $TestButton.Content = 'Checking…'
    }

    # A previous request may still be waiting on DNS/proxy discovery.  Cancel
    # it before beginning a replacement check, so only the latest request can
    # control the status text.
    if ($script:ConnectionCancellation) {
        try { $script:ConnectionCancellation.Cancel() } catch { }
    }
    $cancellation = New-Object System.Threading.CancellationTokenSource
    $script:ConnectionCancellation = $cancellation
    $client = New-Object System.Net.Http.HttpClient
    $client.Timeout = [TimeSpan]::FromSeconds(20)
    if (-not $client.DefaultRequestHeaders.TryAddWithoutValidation('X-LO-API-Key', $key)) { $client.Dispose(); $cancellation.Dispose(); $script:ConnectionCancellation = $null; $TestButton.IsEnabled = $true; $TestButton.Content = 'Test connection'; Set-ConnectionStatus 'Failed' 'The API key contains characters that cannot be sent in an HTTP header - paste it again without line breaks.'; return }
    $client.DefaultRequestHeaders.Accept.Add((New-Object System.Net.Http.Headers.MediaTypeWithQualityHeaderValue('application/json')))
    $url = "$baseUrl/compare/comparison/info"

    # Do not use a TaskScheduler continuation here.  On some PowerShell/WPF
    # hosts that continuation never returns to the dispatcher, leaving the UI
    # permanently at "Checking…".  A DispatcherTimer keeps all UI work on the
    # UI thread and supplies an independent deadline if HttpClient stalls.
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(200)
    $startedAt = [DateTime]::UtcNow
    try {
        $requestTask = $client.GetAsync($url, $cancellation.Token)
    } catch {
        $client.Dispose(); $cancellation.Dispose()
        if ($script:ConnectionCancellation -eq $cancellation) { $script:ConnectionCancellation = $null }
        $TestButton.IsEnabled = $true; $TestButton.Content = 'Test connection'
        Set-ConnectionStatus 'Failed' "Connection could not be started — $($_.Exception.Message)" 'Disconnected — click to retry'
        Write-LiteraLog "Connection check could not be started: $($_.Exception.Message)" 'ERROR'
        return
    }
    # NOTE: no .GetNewClosure() here.  A closure is re-bound to a new dynamic
    # module, so every $script: reference inside it (ConnectionRequestId,
    # ConnectionCancellation, LastVerifiedAt ...) pointed at a *different*
    # script scope and read as $null.  That made the "stale request" check
    # always true, so the handler disposed the client and returned without ever
    # updating the status text or re-enabling the button - the UI stayed on
    # "Checking..." forever.  The per-request state travels on $timer.Tag instead.
    $timer.Tag = [pscustomobject]@{
        RequestId = $requestId; Task = $requestTask; Client = $client
        Cancellation = $cancellation; StartedAt = $startedAt; Base = $baseUrl; Quiet = [bool]$Quiet; PreviousState = $stateBefore
    }
    $timer.Add_Tick({
        param($eventSource)
        $checkContext = $eventSource.Tag
        $traced = $false
        $timedOut = ([DateTime]::UtcNow - $checkContext.StartedAt).TotalSeconds -ge 25
        if (-not $checkContext.Task.IsCompleted -and -not $timedOut) { return }
        $eventSource.Stop()
        if ($checkContext.RequestId -ne $script:ConnectionRequestId) {
            if ($checkContext.Task.Status -eq 'RanToCompletion') { $checkContext.Task.Result.Dispose() }
            $checkContext.Client.Dispose(); $checkContext.Cancellation.Dispose()
            return
        }
        try {
            if ($timedOut -and -not $checkContext.Task.IsCompleted) {
                $checkContext.Cancellation.Cancel()
                throw 'The request timed out after 25 seconds. Check your network, VPN, proxy, or base URL.'
            }
            if ($checkContext.Task.IsCanceled) { throw 'The request timed out or was cancelled. Check your network, VPN, proxy, or base URL.' }
            if ($checkContext.Task.IsFaulted) { throw $checkContext.Task.Exception.GetBaseException() }
            $response = $checkContext.Task.Result
            Write-LiteraHttpTrace -Response $response -Operation 'Connection check' -ElapsedMs ([DateTime]::UtcNow - $checkContext.StartedAt).TotalMilliseconds
            $traced = $true
            try {
                $body = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
                if (-not $response.IsSuccessStatusCode) {
                    $hint = switch ([int]$response.StatusCode) {
                        401 { 'The API key was rejected (401). Check or replace it.'; break }
                        403 { 'The API key does not have access (403). Check its permissions.'; break }
                        404 { 'The endpoint was not found (404). Check the base URL.'; break }
                        default { "The service returned HTTP $([int]$response.StatusCode) $($response.ReasonPhrase)." }
                    }
                    throw $hint
                }
                $info = $body | ConvertFrom-Json
                $count = @($info.comparisons).Count
                # A routine background re-check of a healthy connection must not touch the tabs or the saved settings.
                $routine = $checkContext.Quiet -and $checkContext.PreviousState -eq 'Connected'
                if (-not $routine) { Update-LiteraCapabilities -Info $info }
                $script:LastVerifiedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
                $script:LastVerifiedBaseUrl = $checkContext.Base
                if (-not $routine) { Save-AppConfig -BaseUrl $BaseUrlBox.Text -ApiKey $ApiKeyBox.Password -CleanupUploadedFiles ([bool]$CleanupUploadsBox.IsChecked) -DeleteResultFiles ([bool]$DeleteResultsBox.IsChecked) -LastVerifiedAt $script:LastVerifiedAt -LastVerifiedBaseUrl $script:LastVerifiedBaseUrl }
                Set-ConnectionStatus 'Connected' "Connected — $count comparison type(s) available. Last verified: $script:LastVerifiedAt" "Connected · verified $((Get-Date).ToString('HH:mm'))"
                if (-not $routine) { Write-LiteraLog $(if ($checkContext.PreviousState -eq 'Failed') { "Connection restored at $script:LastVerifiedAt." } else { "Connection verified successfully at $script:LastVerifiedAt." }) }
            } finally { $response.Dispose() }
        } catch {
            $detail = $_.Exception.Message
            if (-not $traced) { Write-LiteraHttpTrace -Operation "GET $($checkContext.Base)/compare/comparison/info" -Failure $detail -ElapsedMs ([DateTime]::UtcNow - $checkContext.StartedAt).TotalMilliseconds }
            $reason = if ($detail -match '\b401\b') { 'API key rejected' } elseif ($detail -match '\b403\b') { 'API key not allowed' } elseif ($detail -match '\b404\b') { 'check the Base URL' } elseif ($detail -match 'timed out|cancelled') { 'timed out' } else { 'click to retry' }
            Set-ConnectionStatus 'Failed' "Connection failed — $detail" "Disconnected — $reason"
            if (-not ($checkContext.Quiet -and $checkContext.PreviousState -eq 'Failed')) { Write-LiteraLog "Connection check failed: $detail" 'ERROR' }
        } finally {
            $checkContext.Client.Dispose(); $checkContext.Cancellation.Dispose()
            if ($script:ConnectionCancellation -eq $checkContext.Cancellation) { $script:ConnectionCancellation = $null }
            $script:ConnectionCheckedAt = [DateTime]::UtcNow
            $TestButton.IsEnabled = $true; $TestButton.Content = 'Test connection'
        }
    })
    $timer.Start()
}

function Confirm-LiteraConnection {
    if ($script:ConnectionState -eq 'Connected') { return $true }
    [System.Windows.MessageBox]::Show('Connect successfully before running API actions. Check the connection icon in the header (click it to retry), or open Settings (gear), update the connection details and use Test connection.', 'Connection required', 'OK', 'Warning') | Out-Null
    return $false
}

function New-LiteraClientFromSettings {
    if ([string]::IsNullOrWhiteSpace($ApiKeyBox.Password)) {
        [System.Windows.MessageBox]::Show('Open Settings (gear icon) and enter an API key first.', 'Missing API Key', 'OK', 'Warning') | Out-Null
        return $null
    }
    try { return New-LiteraHttpClient -ApiKey $ApiKeyBox.Password }
    catch {
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Invalid API key', 'OK', 'Warning') | Out-Null
        return $null
    }
}

$SaveButton.Add_Click({
    $addin = Save-SettingsFromUi
    if (-not $addin) { return }
    Start-LiteraConnectionTest
    # A running server notices the saved file and reloads it within a few seconds; only a changed port needs "Restart server".
    if (Get-LiteraServerProcess) { Write-LiteraLog 'Settings saved. The running add-in server reloads them within a few seconds (a changed port needs Restart server).' }
    $settingsWindow.Close()
})
$HttpTraceBox.Add_Checked({ $global:LiteraShowHttpTrace = $true; Update-LogView })
$HttpTraceBox.Add_Unchecked({ $global:LiteraShowHttpTrace = $false; Update-LogView })
$ExportLogButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Filter = 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
    $dialog.FileName = "LiteraCompare-log-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
    if ($dialog.ShowDialog() -ne 'OK') { return }
    try {
        $entries = foreach ($entry in @($global:LiteraLogEntries)) {
            if (Test-LogEntryVisible $entry) { [pscustomobject]@{ Timestamp = $entry.Time; Level = $entry.Level; Message = $entry.Message } }
        }
        @($entries) | Export-Csv -Path $dialog.FileName -NoTypeInformation -Encoding UTF8
        Write-LiteraLog "Activity log exported to $($dialog.FileName)"
    } catch {
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Export log failed', 'OK', 'Error') | Out-Null
    }
}.GetNewClosure())
$TestButton.Add_Click({ Start-LiteraConnectionTest })
$ConnectionDebounceTimer.Add_Tick({ $script:ConnectionDebounceTimer.Stop(); Start-LiteraConnectionTest -Automatic })
$settingsChanged = {
    $script:ConnectionDebounceTimer.Stop()
    Set-ConnectionStatus 'Unverified' 'Settings changed — connection needs to be verified.' 'Settings changed — verifying…'
    if (-not [string]::IsNullOrWhiteSpace($BaseUrlBox.Text) -and -not [string]::IsNullOrWhiteSpace($ApiKeyBox.Password)) { $script:ConnectionDebounceTimer.Start() }
}
$BaseUrlBox.Add_TextChanged($settingsChanged)
$ApiKeyBox.Add_PasswordChanged($settingsChanged)

# Keeping the header icon honest: the connection is checked at start-up, then again in the background - every 5 minutes while
# it is healthy, every 30 seconds while it is down - and whenever the window is used again after a minute or more.  A click on
# the icon checks at once (or opens Settings when there is no Base URL / API key yet).
$script:ConnectionCheckedAt = $null
$script:ConnectionRefreshTimer = New-Object Windows.Threading.DispatcherTimer
$script:ConnectionRefreshTimer.Interval = [TimeSpan]::FromSeconds(30)

function Invoke-ConnectionRefresh {
    param([int]$MinimumAgeSeconds = -1)
    if ([string]::IsNullOrWhiteSpace($BaseUrlBox.Text) -or [string]::IsNullOrWhiteSpace($ApiKeyBox.Password)) { return }
    if ($script:ConnectionCancellation -or $script:ConnectionDebounceTimer.IsEnabled -or $script:ConnectionState -eq 'Checking') { return }
    $limit = if ($MinimumAgeSeconds -ge 0) { $MinimumAgeSeconds } elseif ($script:ConnectionState -eq 'Connected') { 300 } else { 30 }
    $age = if ($script:ConnectionCheckedAt) { ([DateTime]::UtcNow - $script:ConnectionCheckedAt).TotalSeconds } else { [double]::MaxValue }
    if ($age -ge $limit) { Start-LiteraConnectionTest -Automatic -Quiet }
}

$script:ConnectionRefreshTimer.Add_Tick({ Invoke-ConnectionRefresh })
$window.Add_Activated({ Invoke-ConnectionRefresh -MinimumAgeSeconds 60 })
$ConnectionPill.Add_MouseLeftButtonUp({
    if ([string]::IsNullOrWhiteSpace($BaseUrlBox.Text) -or [string]::IsNullOrWhiteSpace($ApiKeyBox.Password)) {
        $settingsWindow.Owner = $window; [void]$settingsWindow.ShowDialog(); $settingsWindow.Owner = $null
    } else { Start-LiteraConnectionTest -Automatic }
})

function New-ComparisonTab {
    param($TypeDef)
    $tabType = [pscustomobject]@{
        Key = [string]$TypeDef.Key; CreatePath = [string]$TypeDef.CreatePath; StatusPath = [string]$TypeDef.StatusPath
        InputFilter = [string]$TypeDef.InputFilter; InputExtensions = @($TypeDef.InputExtensions); ResultOptions = $TypeDef.ResultOptions; AllowedResults = $null
    }
    $tabXaml = @'
<TabItem xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">
 <Grid>
  <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
   <Grid Margin="16,14,16,10">
    <Grid.ColumnDefinitions><ColumnDefinition Width="3*" MinWidth="520"/><ColumnDefinition Width="16"/><ColumnDefinition Width="2*" MinWidth="340"/></Grid.ColumnDefinitions>

    <StackPanel Grid.Column="0">
     <Border Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14" Margin="0,0,0,12">
      <StackPanel>
       <TextBlock Text="DOCUMENTS" FontSize="11" FontWeight="SemiBold" Foreground="#64748B" Margin="0,0,0,10"/>
       <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="100"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Original"/><TextBox x:Name="OriginalBox" Grid.Column="1"/><Button x:Name="OriginalBrowse" Grid.Column="2" Margin="8,0,0,0" Content="Browse…"/></Grid>
       <Grid Margin="0,8,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="100"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Modified"/><TextBox x:Name="ModifiedBox" Grid.Column="1"/><Button x:Name="ModifiedBrowse" Grid.Column="2" Margin="8,0,0,0" Content="Browse…"/></Grid>
      </StackPanel>
     </Border>

     <Border Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
      <StackPanel>
       <TextBlock Text="RESULT" FontSize="11" FontWeight="SemiBold" Foreground="#64748B" Margin="0,0,0,10"/>
       <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="100"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="110"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Result type"/><ComboBox x:Name="ResultTypeBox" Grid.Column="1"/>
        <TextBlock Grid.Column="2" VerticalAlignment="Center" FontWeight="SemiBold" Margin="16,0,8,0" Text="Format"/><ComboBox x:Name="ResultFormatBox" Grid.Column="3"/>
        <TextBlock Grid.Column="4" VerticalAlignment="Center" FontWeight="SemiBold" Margin="16,0,8,0" Text="Package"/><ComboBox x:Name="OutputPresetBox" Grid.Column="5" ToolTip="A package downloads every selected result into one folder."/>
       </Grid>
       <Grid Margin="0,8,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="100"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Result name"/><TextBox x:Name="ResultNameBox" Grid.Column="1" Text="ComparisonResult" ToolTip="Name of the result file(s). A package downloads every selected result into one folder."/>
       </Grid>
       <Grid Margin="0,8,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="100"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Output folder"/><TextBox x:Name="OutputFolderBox" Grid.Column="1" IsReadOnly="True" ToolTip="Results save here automatically. Leave blank to choose a folder when you run."/><Button x:Name="OutputFolderBrowse" Grid.Column="2" Margin="8,0,0,0" Content="Choose folder…"/>
       </Grid>
       <TextBlock x:Name="OutputFolderHint" Margin="100,4,0,0" Foreground="#64748B" FontSize="11.5" TextWrapping="Wrap"/>
       <Grid Margin="0,8,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="100"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="Folder template"/><TextBox x:Name="OutputTemplateBox" Grid.Column="1" Text="{}{date}\{comparisonType}\{originalName}_vs_{modifiedName}" ToolTip="Tokens: {date}, {timestamp}, {comparisonType}, {originalName}, {modifiedName}"/><CheckBox x:Name="CreateZipBox" Grid.Column="2" Margin="14,0,0,0" IsChecked="False" VerticalAlignment="Center" Content="Create ZIP package" ToolTip="Review / Audit packages only. Off: results are saved straight into the output folder. On: they go into a sub-folder (named by the folder template) with manifest.json, plus a ZIP. Not available for Single result."/>
       </Grid>
      </StackPanel>
     </Border>
    </StackPanel>

    <Border Grid.Column="2" VerticalAlignment="Top" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="14">
     <StackPanel>
      <TextBlock Text="REQUEST OPTIONS (OPTIONAL)" FontSize="11" FontWeight="SemiBold" Foreground="#64748B" Margin="0,0,0,10"/>
      <Grid Margin="0,0,0,10"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
       <StackPanel><TextBlock FontSize="12" Foreground="#64748B" Margin="0,0,0,3" Text="Preset"/><ComboBox x:Name="PresetBox" ToolTip="A preset is sent only when selected. The default preset of this comparison type (set in Settings) is always sent."/></StackPanel>
       <Button x:Name="SavePresetButton" Grid.Column="1" VerticalAlignment="Bottom" Margin="8,0,0,0" Content="Save as preset…" ToolTip="Save the selected preset plus the Settings JSON below as a new preset"/>
      </Grid>
      <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
       <StackPanel><TextBlock FontSize="12" Foreground="#64748B" Margin="0,0,0,3" Text="Original name"/><TextBox x:Name="OriginalReportNameBox" Text="Original document"/></StackPanel>
       <StackPanel Grid.Column="2"><TextBlock FontSize="12" Foreground="#64748B" Margin="0,0,0,3" Text="Modified name"/><TextBox x:Name="ModifiedReportNameBox" Text="Modified document"/></StackPanel>
      </Grid>
      <Grid Margin="0,10,0,0"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
       <StackPanel><TextBlock FontSize="12" Foreground="#64748B" Margin="0,0,0,3" Text="Original password"/><PasswordBox x:Name="OriginalPasswordBox" Padding="8,5" MinHeight="30" VerticalContentAlignment="Center"/></StackPanel>
       <StackPanel Grid.Column="2"><TextBlock FontSize="12" Foreground="#64748B" Margin="0,0,0,3" Text="Modified password"/><PasswordBox x:Name="ModifiedPasswordBox" Padding="8,5" MinHeight="30" VerticalContentAlignment="Center"/></StackPanel>
      </Grid>
      <TextBlock FontSize="12" Foreground="#64748B" Margin="0,10,0,3" Text="Settings JSON"/>
      <TextBox x:Name="SettingsOverrideBox" Height="120" Text="{}{}" AcceptsReturn="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" VerticalContentAlignment="Top" FontFamily="Consolas" FontSize="11.5"/>
      <TextBlock FontSize="12" Foreground="#64748B" Margin="0,10,0,3" Text="Other top-level JSON"/>
      <TextBox x:Name="ExtraJsonBox" Height="80" Text="{}{}" AcceptsReturn="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" VerticalContentAlignment="Top" FontFamily="Consolas" FontSize="11.5"/>
      <TextBlock FontSize="12" Foreground="#64748B" Margin="0,10,0,3" Text="Extra outputs"/>
      <TextBox x:Name="AdditionalOutputsBox" ToolTip="Optional comma-separated type.format values, e.g. redline.pdf, changeList.json. Used only with the Review package / Audit package options - 'Single result' requests just the chosen type and format."/>
     </StackPanel>
    </Border>

   </Grid>
  </ScrollViewer>
  <Border Grid.Row="1" Background="White" BorderBrush="#D8E1EF" BorderThickness="0,1,0,0">
   <StackPanel>
    <ProgressBar x:Name="Progress" Height="3" BorderThickness="0" Background="#E8EEFF" Foreground="#3659C9" Visibility="Collapsed" IsIndeterminate="True"/>
    <DockPanel Margin="16,8,16,8" LastChildFill="True">
     <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" Margin="12,0,0,0">
      <Button x:Name="OpenFileButton" Margin="0,0,8,0" Content="Open file" Visibility="Collapsed" ToolTip="Open the saved result in its default application"/>
      <Button x:Name="OpenFolderButton" Margin="0,0,8,0" Content="Open folder" Visibility="Collapsed" ToolTip="Show the saved result in Explorer"/>
      <Button x:Name="StopButton" Margin="0,0,8,0" Content="Stop" IsEnabled="False" ToolTip="Stop waiting. A comparison that is already running keeps going on the server and can be resumed from the Collection Runner."/>
      <Button x:Name="RunButton" MinWidth="160" Content="Run comparison" Background="#3659C9" Foreground="White"/>
     </StackPanel>
     <TextBlock x:Name="TabStatus" VerticalAlignment="Center" Foreground="#64748B" TextWrapping="Wrap" Text="Ready."/>
    </DockPanel>
   </StackPanel>
  </Border>
 </Grid>
</TabItem>
'@
    $tab = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$tabXaml)))
    $tab.Header = $tabType.Key
    $originalBox = $tab.FindName('OriginalBox'); $modifiedBox = $tab.FindName('ModifiedBox'); $originalBrowseButton = $tab.FindName('OriginalBrowse'); $modifiedBrowseButton = $tab.FindName('ModifiedBrowse')
    $resultType = $tab.FindName('ResultTypeBox'); $resultFormat = $tab.FindName('ResultFormatBox'); $resultName = $tab.FindName('ResultNameBox'); $outputPreset = $tab.FindName('OutputPresetBox'); $progress = $tab.FindName('Progress'); $tabStatus = $tab.FindName('TabStatus'); $runButton = $tab.FindName('RunButton'); $stopButton = $tab.FindName('StopButton')
    $originalReportName = $tab.FindName('OriginalReportNameBox'); $modifiedReportName = $tab.FindName('ModifiedReportNameBox'); $originalPassword = $tab.FindName('OriginalPasswordBox'); $modifiedPassword = $tab.FindName('ModifiedPasswordBox'); $settingsOverride = $tab.FindName('SettingsOverrideBox'); $extraJson = $tab.FindName('ExtraJsonBox'); $additionalOutputs = $tab.FindName('AdditionalOutputsBox'); $outputFolder = $tab.FindName('OutputFolderBox'); $outputFolderBrowse = $tab.FindName('OutputFolderBrowse'); $outputTemplate = $tab.FindName('OutputTemplateBox'); $createZip = $tab.FindName('CreateZipBox')
    $openFileButton = $tab.FindName('OpenFileButton'); $openFolderButton = $tab.FindName('OpenFolderButton')
    $presetBox = $tab.FindName('PresetBox'); $savePresetButton = $tab.FindName('SavePresetButton')
    Update-TabPresetList -Combo $presetBox -TypeKey ([string]$tabType.Key)
    $tabOutputFolders = $script:OutputFolders
    if ($tabOutputFolders.ContainsKey($tabType.Key)) { $outputFolder.Text = $tabOutputFolders[$tabType.Key] }
    foreach ($key in $tabType.ResultOptions.Keys) { [void]$resultType.Items.Add($key) }; $resultType.SelectedIndex = 0
    foreach ($preset in 'Single result','Review package','Audit package') { [void]$outputPreset.Items.Add($preset) }; $outputPreset.SelectedIndex = 0
    # Lock a dropdown instead of leaving it as a single-item picker whenever
    # there is genuinely only one valid choice (e.g. Side by Side only ever
    # supports redline/pdf) - makes it visually obvious nothing else is
    # selectable, rather than the user wondering why changing it does nothing.
    $resultType.IsEnabled = ($tabType.ResultOptions.Keys.Count -gt 1)
    $refreshFormats = {
        $resultFormat.Items.Clear()
        if (-not $resultType.SelectedItem) { return }
        $formats = @($tabType.ResultOptions[$resultType.SelectedItem])
        $allowedFormats = if ($tabType.AllowedResults -and $tabType.AllowedResults.ContainsKey([string]$resultType.SelectedItem)) { @($tabType.AllowedResults[[string]$resultType.SelectedItem]) } else { $null }
        if ($allowedFormats) { $narrowed = @($formats | Where-Object { $allowedFormats -contains $_ }); if ($narrowed.Count -gt 0) { $formats = $narrowed } }
        foreach ($format in $formats) { [void]$resultFormat.Items.Add($format) }
        $resultFormat.SelectedIndex = 0
        $resultFormat.IsEnabled = ($resultFormat.Items.Count -gt 1)
    }.GetNewClosure()
    $resultType.Add_SelectionChanged($refreshFormats); & $refreshFormats
    $outputPreset.Add_SelectionChanged({ Update-SaveModeDisplays })
    $originalBrowseButton.Add_Click({
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Filter = $tabType.InputFilter
        if ($dialog.ShowDialog() -eq 'OK') { $originalBox.Text = $dialog.FileName }
    }.GetNewClosure())
    $modifiedBrowseButton.Add_Click({
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Filter = $tabType.InputFilter
        if ($dialog.ShowDialog() -eq 'OK') { $modifiedBox.Text = $dialog.FileName }
    }.GetNewClosure())
    $outputFolderBrowse.Add_Click({
        $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $dialog.Description = "Choose the automatic output folder for $($tabType.Key) results"
        if ($outputFolder.Text -and (Test-Path -LiteralPath $outputFolder.Text)) { $dialog.SelectedPath = $outputFolder.Text }
        if ($dialog.ShowDialog() -eq 'OK') {
            $outputFolder.Text = $dialog.SelectedPath; $tabOutputFolders[$tabType.Key] = $dialog.SelectedPath
            Save-AppConfig -BaseUrl $BaseUrlBox.Text -ApiKey $ApiKeyBox.Password -OutputFolders $tabOutputFolders
            Write-LiteraLog "[$($tabType.Key)] Output folder saved: $($dialog.SelectedPath)"
            Update-OutputFolderDisplays
        }
    }.GetNewClosure())
    $runButton.Content = 'Run comparison'
    # Keep the tab-specific state on the button.  WPF invokes PowerShell
    # delegates in a different command scope, where ordinary closure variables
    # can be lost or replaced by another tab's value.
    $runButton.Tag = [pscustomobject]@{
        TypeDef = $tabType; Original = $originalBox; Modified = $modifiedBox; ResultType = $resultType; ResultFormat = $resultFormat; ResultName = $resultName; OutputPreset = $outputPreset; AdditionalOutputs = $additionalOutputs
        OriginalReportName = $originalReportName; ModifiedReportName = $modifiedReportName; OriginalPassword = $originalPassword; ModifiedPassword = $modifiedPassword
        SettingsOverride = $settingsOverride; ExtraJson = $extraJson; OutputFolder = $outputFolder; OutputTemplate = $outputTemplate; CreateZip = $createZip; Status = $tabStatus; Progress = $progress
        OpenFile = $openFileButton; OpenFolder = $openFolderButton; LastResult = $null; Preset = $presetBox
    }
    Register-ConnectionAction $runButton
    $savePresetButton.Add_Click({ Save-PresetFromTab -Context $runButton.Tag }.GetNewClosure())
    $openFileButton.Add_Click({
        $last = $runButton.Tag.LastResult
        if ($last -and $last.File) { Open-LiteraPath -Path $last.File -LogFn { param($message) Write-LiteraLog $message } }
    }.GetNewClosure())
    $openFolderButton.Add_Click({
        $last = $runButton.Tag.LastResult
        if ($last) { if ($last.File -and (Test-Path -LiteralPath $last.File)) { Show-LiteraInFolder -Path $last.File } else { Show-LiteraInFolder -Path $last.Folder } }
    }.GetNewClosure())
    $stopButton.Add_Click({ $global:LiteraRun.Cancel = $true; $tabStatus.Text = 'Stopping…' }.GetNewClosure())
    $runButton.Add_Click({
        if (-not (Confirm-LiteraConnection)) { return }
        $context = $runButton.Tag
        if ($global:LiteraRun.Busy) { [System.Windows.MessageBox]::Show('Another comparison or runner run is still in progress. Wait for it to finish, or press Stop first.', 'Run in progress', 'OK', 'Warning') | Out-Null; return }
        if (-not (Test-Path -LiteralPath $context.Original.Text -PathType Leaf) -or -not (Test-Path -LiteralPath $context.Modified.Text -PathType Leaf)) { [System.Windows.MessageBox]::Show('Pick valid original and modified files first.', 'Missing file', 'OK', 'Warning') | Out-Null; return }
        $client = New-LiteraClientFromSettings; if (-not $client) { return }
        $global:LiteraRun.Busy = $true; $global:LiteraRun.Cancel = $false; $stopButton.IsEnabled = $true; $runButton.IsEnabled = $false; $context.Progress.Visibility = 'Visible'
        $context.OpenFile.Visibility = 'Collapsed'; $context.OpenFolder.Visibility = 'Collapsed'; $context.LastResult = $null
        try {
            $baseUrl = $BaseUrlBox.Text.TrimEnd('/')
            $logPrefix = "[$($context.TypeDef.Key)]"
            $logFn = [scriptblock]::Create("param(`$message) Write-LiteraLog ('$logPrefix ' + `$message)")
            $cancelCheck = { $global:LiteraRun.Cancel }
            $statusFn = { param($text) $context.Status.Text = $text }.GetNewClosure()
            $progressFn = { param($elapsed) $context.Status.Text = "Processing comparison… $elapsed seconds elapsed"; Update-UiNow }.GetNewClosure()
            $requests = Get-LiteraResultRequests -TypeDef $context.TypeDef -PrimaryType $context.ResultType.SelectedItem -PrimaryFormat $context.ResultFormat.SelectedItem -ResultName $context.ResultName.Text -Preset $context.OutputPreset.SelectedItem -AdditionalOutputs $context.AdditionalOutputs.Text
            # Folder priority: this tab's own folder, then the global output folder (Settings), then ask.
            $outputRoot = [string]$context.OutputFolder.Text
            if (-not ($outputRoot -and (Test-Path -LiteralPath $outputRoot))) {
                $outputRoot = Get-GlobalOutputFolder
                if ($outputRoot) { Write-LiteraLog "[$($context.TypeDef.Key)] No folder chosen for this tab - using the global output folder: $outputRoot" }
            }
            if (-not $outputRoot) {
                $chooseFolder = New-Object System.Windows.Forms.FolderBrowserDialog; $chooseFolder.Description = 'Choose a folder for the comparison package'
                if ($chooseFolder.ShowDialog() -ne 'OK') { $context.Status.Text = 'Cancelled before output folder was chosen.'; return }
                $outputRoot = $chooseFolder.SelectedPath
                $context.OutputFolder.Text = $outputRoot; $script:OutputFolders[$context.TypeDef.Key] = $outputRoot
                Update-OutputFolderDisplays
            }
            $deleteResults = [bool]$DeleteResultsBox.IsChecked
            # Default preset (always) + the selected preset + the Settings JSON box, merged; '{}' when there is nothing to send.
            $presetName = if ($context.Preset.SelectedIndex -gt 0) { [string]$context.Preset.SelectedItem } else { '' }
            $settingsJson = Resolve-LiteraPresetSettingsJson -TypeKey $context.TypeDef.Key -PresetName $presetName -ManualJson $context.SettingsOverride.Text -LogFn $logFn
            $run = Invoke-LiteraComparisonRun -Client $client -BaseUrl $baseUrl -TypeDef $context.TypeDef -OriginalPath $context.Original.Text -ModifiedPath $context.Modified.Text -ResultType $context.ResultType.SelectedItem -ResultFormat $context.ResultFormat.SelectedItem -ResultName $context.ResultName.Text -ResultRequests $requests -OutputRoot $outputRoot -FolderTemplate $context.OutputTemplate.Text -CreateZip ([bool]$context.CreateZip.IsChecked -and [string]$context.OutputPreset.SelectedItem -ne 'Single result') -DeleteResultFiles $deleteResults -CleanupUploadedFiles ([bool]$CleanupUploadsBox.IsChecked) -FlatOutput ([bool]$SaveInSingleFolderBox.IsChecked) -OpenAfterSave ([bool]$OpenAfterSaveBox.IsChecked) -OriginalReportName $context.OriginalReportName.Text -ModifiedReportName $context.ModifiedReportName.Text -OriginalPassword $context.OriginalPassword.Password -ModifiedPassword $context.ModifiedPassword.Password -SettingsOverrideJson $settingsJson -ExtraJson $context.ExtraJson.Text -LogFn $logFn -CancelCheck $cancelCheck -StatusFn $statusFn -ProgressFn $progressFn
            $package = $run.Package
            $primaryFile = Get-LiteraPrimaryFile -Package $package -PrimaryType ([string]$context.ResultType.SelectedItem) -PrimaryFormat ([string]$context.ResultFormat.SelectedItem)
            $context.LastResult = [pscustomobject]@{ Folder = [string]$package.Folder; File = $(if ($primaryFile) { [string]$primaryFile.Path } else { '' }) }
            $context.OpenFolder.Visibility = 'Visible'
            if ($primaryFile) { $context.OpenFile.Visibility = 'Visible' }
            $context.Status.Text = "Done. Saved $($package.Files.Count) file(s) to $($package.Folder).$(Get-LiteraExpiryText -Status $run.Status -Deleted ($deleteResults -and @($package.DeletedResultFileIds).Count -gt 0))"
            Write-LiteraLog "[$($context.TypeDef.Key)] Manifest: $($package.ManifestPath)"
        } catch {
            $created = $global:LiteraRun.LastCreated
            if ($_.Exception.Message -like 'Cancelled by user*') {
                $context.Status.Text = if ($created) { "Stopped. Comparison $($created.id) may still finish on the server - resume it from the Collection Runner (Resume: Download comparison by ID)." } else { 'Stopped.' }
                Write-LiteraLog "[$($context.TypeDef.Key)] Stopped by user$(if ($created) { "; comparison id=$($created.id) is still on the server" })." 'WARN'
            } else {
                $context.Status.Text = 'Error — see activity log.'
                Write-LiteraLog "[$($context.TypeDef.Key)] $($_.Exception.Message)" 'ERROR'
                [System.Windows.MessageBox]::Show($_.Exception.Message, 'Error', 'OK', 'Error') | Out-Null
            }
        }
        finally {
            $global:LiteraRun.Busy = $false; $stopButton.IsEnabled = $false; $runButton.IsEnabled = $true; $context.Progress.Visibility = 'Collapsed'
            $client.Dispose()
        }
    }.GetNewClosure())
    $tab
}

$runnerXaml = @'
<TabItem xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Header="Collection Runner">
 <Grid Margin="16"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/><RowDefinition Height="12"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <StackPanel>
   <StackPanel><WrapPanel><Button x:Name="AddRunnerRowButton" Content="Add comparison row" Background="#3659C9" Foreground="White"/><Button x:Name="AddFolderRowsButton" Margin="10,0,0,0" Content="Add rows from two folders…" ToolTip="Pair files with the same name from an original folder and a modified folder"/><Button x:Name="ImportRunnerSpecButton" Margin="10,0,0,0" Content="Import YAML / OpenAPI…" ToolTip="Import an OpenAPI YAML, YML, or JSON specification directly into the runner"/><Button x:Name="AddFromSpecButton" Margin="10,0,0,0" Content="Add rows from imported spec" IsEnabled="False"/><Button x:Name="RemoveRunnerRowButton" Margin="10,0,0,0" Content="Remove selected"/><Button x:Name="OutputFolderButton" Margin="10,0,0,0" Content="Choose output folder…"/></WrapPanel><TextBlock x:Name="OutputFolderText" Margin="0,6,0,0" Foreground="#64748B" TextTrimming="CharacterEllipsis" Text="No output folder chosen"/></StackPanel>
   <StackPanel Orientation="Horizontal" Margin="0,10,0,0"><TextBlock VerticalAlignment="Center" FontWeight="SemiBold" Text="API call"/><ComboBox x:Name="ApiCallBox" Margin="10,0,0,0" Width="300"/><Button x:Name="AddApiCallButton" Margin="10,0,0,0" Content="Add API call row"/><TextBlock x:Name="ApiCallHint" Margin="14,0,0,0" VerticalAlignment="Center" Foreground="#64748B" Text="Storage, info and status endpoints. Use {{lastFileId}}, {{lastComparisonId}}, {{lastResultFileId}} to chain rows."/></StackPanel>
  </StackPanel>
  <DataGrid x:Name="RunnerGrid" Grid.Row="2" RowHeight="30" ColumnHeaderHeight="32" Background="White" BorderBrush="#D8E1EF" AutoGenerateColumns="False" CanUserAddRows="False" SelectionMode="Single" HeadersVisibility="Column" GridLinesVisibility="Horizontal" AlternatingRowBackground="#F8FAFD"><DataGrid.Columns>
    <DataGridTemplateColumn Header="Run" Width="45"><DataGridTemplateColumn.CellTemplate><DataTemplate><CheckBox IsChecked="{Binding Run, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" HorizontalAlignment="Center" VerticalAlignment="Center" ToolTip="Include this row when running the queue"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn><DataGridTextColumn Header="Status" Binding="{Binding Status}" IsReadOnly="True" Width="90"/><DataGridComboBoxColumn Header="Comparison type / API call" SelectedItemBinding="{Binding Type}" Width="190"/>
    <DataGridTemplateColumn Header="Original file / input" Width="*"><DataGridTemplateColumn.CellTemplate><DataTemplate><DockPanel><Button DockPanel.Dock="Right" Content="Browse…" Tag="Original" Margin="6,0,0,0" Padding="7,2" ToolTip="Choose the original file" IsEnabled="{Binding CanChooseOriginal}"/><TextBox Text="{Binding Original, UpdateSourceTrigger=PropertyChanged}" VerticalContentAlignment="Center" IsEnabled="{Binding CanChooseOriginal}"/></DockPanel></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
    <DataGridTemplateColumn Header="Modified file" Width="*"><DataGridTemplateColumn.CellTemplate><DataTemplate><DockPanel><Button DockPanel.Dock="Right" Content="Browse…" Tag="Modified" Margin="6,0,0,0" Padding="7,2" ToolTip="Choose the modified file" IsEnabled="{Binding CanChooseModified}"/><TextBox Text="{Binding Modified, UpdateSourceTrigger=PropertyChanged}" VerticalContentAlignment="Center" IsEnabled="{Binding CanChooseModified}"/></DockPanel></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
    <DataGridComboBoxColumn Header="Result type" SelectedItemBinding="{Binding ResultType}" Width="150"/><DataGridComboBoxColumn Header="Format" SelectedItemBinding="{Binding ResultFormat}" Width="70"/><DataGridTextColumn Header="Result name" Binding="{Binding ResultName}" Width="110"/>
    <DataGridTemplateColumn Header="Response" Width="1.3*"><DataGridTemplateColumn.CellTemplate><DataTemplate><DockPanel><Button DockPanel.Dock="Right" Content="Copy IDs" Tag="CopyIds" Margin="6,0,0,0" Padding="7,2" ToolTip="Copy the response IDs to the clipboard"/><Button DockPanel.Dock="Right" Content="Copy" Tag="CopyResponse" Margin="6,0,0,0" Padding="7,2" ToolTip="Copy the complete response"/><TextBox Text="{Binding Response}" IsReadOnly="True" BorderThickness="0" Background="Transparent" VerticalContentAlignment="Center"/></DockPanel></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
  </DataGrid.Columns></DataGrid>
  <ProgressBar x:Name="RunnerProgress" Grid.Row="4" Height="3" Margin="0,8,0,8" BorderThickness="0" Background="#E8EEFF" Foreground="#3659C9"/>
  <Border Grid.Row="5" Background="White" BorderBrush="#D8E1EF" BorderThickness="1" CornerRadius="8" Padding="12,10">
   <DockPanel>
    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" Margin="12,0,0,0">
     <Button x:Name="RunnerOpenFolderButton" Margin="0,0,8,0" Content="Open output folder" Visibility="Collapsed" ToolTip="Show the folder the runner saved its results in"/><Button x:Name="StopRunnerButton" Margin="0,0,8,0" Content="Stop" IsEnabled="False"/>
     <Button x:Name="RunSelectedButton" MinWidth="150" Content="Run selected" Background="#3659C9" Foreground="White"/>
    </StackPanel>
    <StackPanel>
     <WrapPanel>
      <CheckBox x:Name="RunnerParallelBox" Margin="0,0,16,6" VerticalAlignment="Center" Content="Run comparisons in parallel" ToolTip="Submit every comparison first, then poll them together. Used only when every selected row is a comparison row."/>
      <CheckBox x:Name="RunnerZipBox" Margin="0,0,16,6" VerticalAlignment="Center" IsChecked="False" Content="Create ZIP package" ToolTip="Off: results are saved straight into the output folder. On: each comparison gets a sub-folder with manifest.json, plus a ZIP."/>
      <StackPanel Orientation="Horizontal" Margin="0,0,16,6"><TextBlock Margin="0,0,6,0" VerticalAlignment="Center" Text="Package"/><ComboBox x:Name="RunnerPackageBox" Width="130" ToolTip="Result files requested for every comparison row"/></StackPanel>
      <StackPanel Orientation="Horizontal" Margin="0,0,0,6"><TextBlock Margin="0,0,6,0" VerticalAlignment="Center" Text="Folder template"/><TextBox x:Name="RunnerTemplateBox" Width="270" Text="{}{date}\{comparisonType}\{originalName}_vs_{modifiedName}" ToolTip="Tokens: {date}, {timestamp}, {comparisonType}, {originalName}, {modifiedName}"/></StackPanel>
     </WrapPanel>
     <TextBlock x:Name="RunnerStatusText" Foreground="#64748B" TextWrapping="Wrap" Text="Check the rows to run, then select Run selected."/>
    </StackPanel>
   </DockPanel>
  </Border>
 </Grid>
</TabItem>
'@
$runnerTab = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$runnerXaml)))
foreach ($name in 'AddRunnerRowButton','ImportRunnerSpecButton','AddFromSpecButton','RemoveRunnerRowButton','OutputFolderButton','OutputFolderText','RunnerGrid','RunnerProgress','RunSelectedButton','StopRunnerButton','RunnerStatusText','ApiCallBox','AddApiCallButton','ApiCallHint','AddFolderRowsButton','RunnerParallelBox','RunnerZipBox','RunnerPackageBox','RunnerTemplateBox','RunnerOpenFolderButton') { Set-Variable -Name $name -Value $runnerTab.FindName($name) -Scope Script }
foreach ($preset in 'Single result','Review package','Audit package') { [void]$RunnerPackageBox.Items.Add($preset) }; $RunnerPackageBox.SelectedIndex = 0
$RunnerPackageBox.Add_SelectionChanged({ Update-SaveModeDisplays })
$script:RunnerOutputFolder = $null; $global:LiteraRun.Cancel = $false; $script:LastImportedSpecApiPaths = @(); $script:LastImportedSpecOps = @()
$script:RunnerTable = New-Object System.Data.DataTable
foreach ($column in 'Status','Type','Original','Modified','ResultType','ResultFormat','ResultName','Response') { [void]$script:RunnerTable.Columns.Add($column) }
[void]$script:RunnerTable.Columns.Add('Run', [bool])
[void]$script:RunnerTable.Columns.Add('CanChooseOriginal', [bool])
[void]$script:RunnerTable.Columns.Add('CanChooseModified', [bool])
$RunnerGrid.ItemsSource = $script:RunnerTable.DefaultView
$RunnerGrid.Columns[2].ItemsSource = [string[]]@(@($RunnerComparisonTypes | ForEach-Object { $_.Key }) + @($ApiCalls.Keys))
$RunnerGrid.Columns[5].ItemsSource = [string[]]@($RunnerComparisonTypes | ForEach-Object { $_.ResultOptions.Keys } | Select-Object -Unique)
$RunnerGrid.Columns[6].ItemsSource = [string[]]@($RunnerComparisonTypes | ForEach-Object { foreach ($resultTypeName in $_.ResultOptions.Keys) { $_.ResultOptions[$resultTypeName] } } | Select-Object -Unique)
Register-ConnectionAction $RunSelectedButton

function Update-RunnerRowInputState {
    param([System.Data.DataRow]$Row)
    $isStorageUpload = $ApiCalls.Contains([string]$Row.Type) -and $ApiCalls[[string]$Row.Type].Kind -eq 'upload'
    $hasOriginal = -not [string]::IsNullOrWhiteSpace([string]$Row.Original)
    $hasModified = -not [string]::IsNullOrWhiteSpace([string]$Row.Modified)
    # A storage upload endpoint accepts one file and returns one file ID.  Keep
    # both fields available for comparison rows, which legitimately need both.
    $Row.CanChooseOriginal = (-not $isStorageUpload) -or (-not $hasModified)
    $Row.CanChooseModified = (-not $isStorageUpload) -or (-not $hasOriginal)
}
$script:RunnerTable.add_ColumnChanged({
    $eventData = $args[1]
    if ($eventData.Column.ColumnName -in @('Type', 'Original', 'Modified')) { Update-RunnerRowInputState -Row $eventData.Row }
})

function Add-RunnerRow {
    param($TypeDef)
    $row = $script:RunnerTable.NewRow(); $row.Run = $true; $row.Status = 'Ready'; $row.Type = $TypeDef.Key; $row.ResultType = @($TypeDef.ResultOptions.Keys)[0]; $row.ResultFormat = $TypeDef.ResultOptions[$row.ResultType][0]; $row.ResultName = 'ComparisonResult'; Update-RunnerRowInputState -Row $row; $script:RunnerTable.Rows.Add($row)
}
function Add-RunnerApiRow {
    # Adds a non-comparison endpoint row (storage / info / status) with its default input.
    param([string]$CallName)
    if (-not $ApiCalls.Contains($CallName)) { return }
    $call = $ApiCalls[$CallName]
    $row = $script:RunnerTable.NewRow(); $row.Run = $true; $row.Status = 'Ready'; $row.Type = $CallName; $row.Original = $call.Default; $row.ResultName = $call.Name; Update-RunnerRowInputState -Row $row; $script:RunnerTable.Rows.Add($row)
}
function Add-ImportedRunnerRows {
    $typeMatches = @($RunnerComparisonTypes | Where-Object { $script:LastImportedSpecApiPaths -contains $_.CreatePath })
    foreach ($type in $typeMatches) { Add-RunnerRow $type }
    $apiMatches = @($ApiCalls.Keys | Where-Object { $script:LastImportedSpecOps -contains ('{0} {1}' -f $ApiCalls[$_].Method, $ApiCalls[$_].Spec) })
    foreach ($callName in $apiMatches) { Add-RunnerApiRow $callName }
    $RunnerStatusText.Text = if (($typeMatches.Count + $apiMatches.Count) -gt 0) { "Added $($typeMatches.Count) comparison row(s) and $($apiMatches.Count) API call row(s) from the imported spec." } else { 'No supported endpoints were found in the imported spec.' }
}
function Add-FolderComparisonRows {
    # Pairs files that have the same name in two folders and adds one comparison row per pair.  The comparison type
    # follows the file extension (Word/PDF -> Documents, PowerPoint -> Presentations - Inline, Excel -> Spreadsheets).
    param([string]$OriginalFolder, [string]$ModifiedFolder)
    $added = 0; $skipped = New-Object System.Collections.Generic.List[string]
    foreach ($file in @(Get-ChildItem -LiteralPath $OriginalFolder -File)) {
        $extension = $file.Extension.TrimStart('.').ToLowerInvariant()
        $typeDef = $ComparisonTypes | Where-Object { @($_.InputExtensions) -contains $extension } | Select-Object -First 1
        if (-not $typeDef) { $skipped.Add("$($file.Name) (unsupported file type)"); continue }
        $partnerPath = Join-Path $ModifiedFolder $file.Name
        if (-not (Test-Path -LiteralPath $partnerPath -PathType Leaf)) { $skipped.Add("$($file.Name) (no file with this name in the modified folder)"); continue }
        $row = Add-RunnerRow $typeDef
        $row.Original = $file.FullName; $row.Modified = $partnerPath
        $added++
    }
    foreach ($file in @(Get-ChildItem -LiteralPath $ModifiedFolder -File)) {
        if (-not (Test-Path -LiteralPath (Join-Path $OriginalFolder $file.Name) -PathType Leaf)) { $skipped.Add("$($file.Name) (no file with this name in the original folder)") }
    }
    foreach ($entry in $skipped) { Write-LiteraLog "[Runner] Folder pairing skipped: $entry" 'WARN' }
    $RunnerStatusText.Text = "Added $added comparison row(s) from the two folders; skipped $($skipped.Count) file(s)$(if ($skipped.Count) { ' (see the activity log)' })."
}

function Invoke-RunnerParallelRun {
    # Parallel mode: upload and start every comparison first, then poll them together (one status request per
    # comparison every 10 seconds) and download each result as soon as it is ready.  Comparison rows only.
    param($Client, [string]$BaseUrl, $Rows, [string]$OutputRoot, [scriptblock]$CancelCheck, [bool]$CleanupUploadedFiles, [bool]$DeleteResultFiles, [string]$FolderTemplate = '{date}\{comparisonType}\{originalName}_vs_{modifiedName}', [bool]$CreateZip = $true, [string]$Preset = 'Single result', [bool]$FlatOutput = $false, [bool]$OpenAfterSave = $false)
    $logFn = { param($message) Write-LiteraLog "[Runner] $message" }
    $repaint = { Update-UiNow }
    $pending = New-Object System.Collections.Generic.List[object]
    $rowCount = @($Rows).Count; $finished = 0
    $RunnerProgress.Minimum = 0; $RunnerProgress.Maximum = $rowCount; $RunnerProgress.Value = 0

    # Phase 1: validate, upload and start every comparison.
    foreach ($row in $Rows) {
        if (& $CancelCheck) { break }
        $row.Status = 'Uploading'; $row.Response = ''
        $RunnerStatusText.Text = "Submitting comparisons… ($($pending.Count + $finished + 1) of $rowCount)"; & $repaint
        try {
            $typeDef = $RunnerComparisonTypes | Where-Object { $_.Key -eq [string]$row.Type } | Select-Object -First 1
            $requests = Get-LiteraResultRequests -TypeDef $typeDef -PrimaryType $row.ResultType -PrimaryFormat $row.ResultFormat -ResultName $row.ResultName -Preset $Preset
            $created = Start-LiteraComparison -Client $Client -BaseUrl $BaseUrl -TypeDef $typeDef -OriginalPath ([string]$row.Original) -ModifiedPath ([string]$row.Modified) -ResultType $row.ResultType -ResultFormat $row.ResultFormat -ResultName $row.ResultName -ResultRequests $requests -SettingsOverrideJson (Resolve-LiteraPresetSettingsJson -TypeKey $typeDef.Key -LogFn $logFn) -LogFn $logFn -CancelCheck $CancelCheck -CleanupUploadedFiles $CleanupUploadedFiles
            $script:RunnerVars['lastComparisonId'] = [string]$created.id
            $row.Status = 'Processing'; $row.Response = "comparisonId=$($created.id)"
            $pending.Add([pscustomobject]@{ Finished = $false; Requests = $requests; Row = $row; TypeDef = $typeDef; Created = $created; StatusUrl = "$BaseUrl$([string]::Format($typeDef.StatusPath, $created.id))"; StartedAt = [DateTime]::UtcNow })
        } catch {
            if ($_.Exception.Message -like 'Cancelled by user*') { $row.Status = 'Stopped' } else { $row.Status = 'Error' }
            $row.Response = $_.Exception.Message; Write-LiteraLog "[Runner] $($_.Exception.Message)" 'ERROR'
            $finished++; $RunnerProgress.Value = $finished
        }
        & $repaint
    }

    # Phase 2: poll everything together; download each result as soon as its comparison is finished.
    $timeoutSeconds = 960
    while ($pending.Count -gt 0 -and -not (& $CancelCheck)) {
        foreach ($item in @($pending.ToArray())) {
            if (& $CancelCheck) { break }
            $itemDone = $false
            try {
                $status = Invoke-LiteraGet -Client $Client -Url $item.StatusUrl -CancelCheck $CancelCheck
                if ((Resolve-LiteraComparisonStatus -Status $status) -eq 'Pending') {
                    if (([DateTime]::UtcNow - $item.StartedAt).TotalSeconds -ge $timeoutSeconds) {
                        throw "Timed out waiting for comparison $($item.Created.id) - it may still finish on the server; use a Resume row to download it later."
                    }
                    $item.Row.Response = "comparisonId=$($item.Created.id); status=$($status.status)"
                } else {
                    $item.Finished = $true; $item.Row.Status = 'Downloading'; & $repaint
                    $package = Save-LiteraComparisonOutputs -Client $Client -BaseUrl $BaseUrl -Status $status -OutputRoot $OutputRoot -FolderTemplate $FolderTemplate -CreateZip $CreateZip -ResultRequests $item.Requests -FlatOutput $FlatOutput -ComparisonType $item.TypeDef.Key -OriginalPath ([string]$item.Row.Original) -ModifiedPath ([string]$item.Row.Modified) -ResultName $item.Row.ResultName -LogFn $logFn -CancelCheck $CancelCheck -DeleteResultFiles $DeleteResultFiles
                    if ($OpenAfterSave) { Open-LiteraSavedResult -Package $package -PrimaryType ([string]$item.Row.ResultType) -PrimaryFormat ([string]$item.Row.ResultFormat) -LogFn $logFn }
                    $firstFile = @($package.Files) | Select-Object -First 1
                    if ($firstFile) { $script:RunnerVars['lastResultFileId'] = [string]$firstFile.FileId }
                    $item.Row.Response = "comparisonId=$($item.Created.id); resultFileId=$($firstFile.FileId); folder=$($package.Folder); zip=$($package.ZipPath); serverCopiesDeleted=$(@($package.DeletedResultFileIds).Count)"
                    $item.Row.Status = 'Completed'; $itemDone = $true
                }
            } catch {
                if ($_.Exception.Message -like 'Cancelled by user*') { $item.Row.Status = 'Stopped'; $item.Row.Response = "comparisonId=$($item.Created.id); stopped - it may still finish on the server (use a Resume row)." }
                else { if (Test-LiteraTerminalError $_.Exception.Message) { $item.Finished = $true }; $item.Row.Status = 'Error'; $item.Row.Response = $_.Exception.Message; Write-LiteraLog "[Runner] $($_.Exception.Message)" 'ERROR' }
                $itemDone = $true
            }
            if ($itemDone) {
                [void]$pending.Remove($item); $finished++; $RunnerProgress.Value = $finished
                if ($CleanupUploadedFiles -and $item.Finished) { Remove-LiteraUploadedFiles -Client $Client -BaseUrl $BaseUrl -FileIds $item.Created.UploadedSourceFileIds -LogFn $logFn }
            }
            & $repaint
        }
        if ($pending.Count -gt 0 -and -not (& $CancelCheck)) {
            $RunnerStatusText.Text = "Waiting for $($pending.Count) comparison(s)… ($finished of $rowCount finished)"
            Wait-UiDelay -Seconds 10 -CancelCheck $CancelCheck
        }
    }
    foreach ($item in @($pending.ToArray())) {
        $item.Row.Status = 'Stopped'; $item.Row.Response = "comparisonId=$($item.Created.id); stopped - it may still finish on the server (use a Resume row)."
    }
}

foreach ($callName in $ApiCalls.Keys) { [void]$ApiCallBox.Items.Add($callName) }; $ApiCallBox.SelectedIndex = 0
$ApiCallBox.Add_SelectionChanged({ if ($ApiCallBox.SelectedItem) { $ApiCallHint.Text = [string]$ApiCalls[[string]$ApiCallBox.SelectedItem].Hint } })
$AddApiCallButton.Add_Click({
    if (-not $ApiCallBox.SelectedItem) { return }
    $callName = [string]$ApiCallBox.SelectedItem; Add-RunnerApiRow $callName
    $RunnerStatusText.Text = "Added '$callName'. $($ApiCalls[$callName].Hint)"
})
$AddRunnerRowButton.Add_Click({ Add-RunnerRow $ComparisonTypes[0]; $RunnerStatusText.Text = 'Row added. Fill in the original and modified file paths.' })
$ImportRunnerSpecButton.Add_Click({
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = 'Import OpenAPI specification into Collection Runner'
    $dialog.Filter = 'OpenAPI files (*.yaml;*.yml;*.json)|*.yaml;*.yml;*.json|YAML files (*.yaml;*.yml)|*.yaml;*.yml|JSON files (*.json)|*.json|All files (*.*)|*.*'
    if ($dialog.ShowDialog($window) -eq $true) {
        if (Import-OpenApiSpecIntoUi -FilePath $dialog.FileName) {
            Add-ImportedRunnerRows
            $RunnerStatusText.Text = "Imported $([System.IO.Path]::GetFileName($dialog.FileName)) and added supported rows."
        }
    }
})
$AddFromSpecButton.Add_Click({ Add-ImportedRunnerRows })
$AddFolderRowsButton.Add_Click({
    $originalDialog = New-Object System.Windows.Forms.FolderBrowserDialog; $originalDialog.Description = 'Choose the folder with the ORIGINAL files'
    if ($originalDialog.ShowDialog() -ne 'OK') { return }
    $modifiedDialog = New-Object System.Windows.Forms.FolderBrowserDialog; $modifiedDialog.Description = 'Choose the folder with the MODIFIED files (same file names)'
    if ($modifiedDialog.ShowDialog() -ne 'OK') { return }
    Add-FolderComparisonRows -OriginalFolder $originalDialog.SelectedPath -ModifiedFolder $modifiedDialog.SelectedPath
})
$RunnerGrid.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler]{
    $eventData = $args[1]
    $button = $eventData.OriginalSource
    if (-not ($button -is [System.Windows.Controls.Button])) { return }
    $column = [string]$button.Tag
    if (-not ($button.DataContext -is [System.Data.DataRowView])) { return }
    $row = $button.DataContext.Row
    if ($column -in @('CopyResponse', 'CopyIds')) {
        $response = [string]$row.Response
        if ([string]::IsNullOrWhiteSpace($response)) { $RunnerStatusText.Text = 'There is no response to copy yet.'; return }
        if ($column -eq 'CopyIds') {
            $ids = [regex]::Matches($response, '(?i)"?(?:fileId|comparisonId|resultFileId|id)"?\s*[:=]\s*"?([A-Za-z0-9._-]+)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique
            if (-not $ids) { $RunnerStatusText.Text = 'No IDs were found in this response.'; return }
            [System.Windows.Clipboard]::SetText(($ids -join [Environment]::NewLine)); $RunnerStatusText.Text = "Copied $($ids.Count) ID(s) to the clipboard."
        } else { [System.Windows.Clipboard]::SetText($response); $RunnerStatusText.Text = 'Response copied to the clipboard.' }
        $eventData.Handled = $true; return
    }
    if ($column -notin @('Original', 'Modified')) { return }
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $rowTypeDef = $RunnerComparisonTypes | Where-Object { $_.Key -eq [string]$row.Type } | Select-Object -First 1
    $dialog.Title = "Choose the $($column.ToLower()) file"; $dialog.Filter = if ($rowTypeDef) { [string]$rowTypeDef.InputFilter } else { 'All files (*.*)|*.*' }; $dialog.CheckFileExists = $true
    if ($dialog.ShowDialog() -ne 'OK') { return }
    $row[$column] = $dialog.FileName
    $typeName = [string]$row.Type
    $action = if ($ApiCalls.Contains($typeName) -and $ApiCalls[$typeName].Kind -eq 'upload') { 'Ready to upload' } else { "Selected $($column.ToLower()) file" }
    $RunnerStatusText.Text = "${action}: $($dialog.FileName)"
    $eventData.Handled = $true
})
$RemoveRunnerRowButton.Add_Click({ if ($RunnerGrid.SelectedItem) { $script:RunnerTable.Rows.Remove(($RunnerGrid.SelectedItem).Row) } })
$OutputFolderButton.Add_Click({ $dialog = New-Object System.Windows.Forms.FolderBrowserDialog; if ($dialog.ShowDialog() -eq 'OK') { $script:RunnerOutputFolder = $dialog.SelectedPath; Update-OutputFolderDisplays } })
$StopRunnerButton.Add_Click({ $global:LiteraRun.Cancel = $true; $RunnerStatusText.Text = 'Stopping after the current comparison…' })
$RunnerOpenFolderButton.Add_Click({ if ($global:RunnerLastRoot) { Show-LiteraInFolder -Path $global:RunnerLastRoot } })
$RunSelectedButton.Add_Click({
    if (-not (Confirm-LiteraConnection)) { return }
    if ($global:LiteraRun.Busy) { [System.Windows.MessageBox]::Show('Another comparison or runner run is still in progress. Wait for it to finish, or press Stop first.', 'Run in progress', 'OK', 'Warning') | Out-Null; return }
    $RunnerGrid.CommitEdit(); $RunnerGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true)
    if ($script:RunnerTable.Rows.Count -eq 0) { [System.Windows.MessageBox]::Show('Add at least one row to the runner first.', 'Nothing to run', 'OK', 'Warning') | Out-Null; return }
    $rowsToRun = @($script:RunnerTable.Rows | Where-Object { [bool]$_.Run })
    if ($rowsToRun.Count -eq 0) { [System.Windows.MessageBox]::Show('Check at least one row to run.', 'Nothing selected', 'OK', 'Warning') | Out-Null; return }
    # Folder priority: the runner's own folder, then the global output folder from Settings.
    $runRoot = if ($script:RunnerOutputFolder) { $script:RunnerOutputFolder } else { Get-GlobalOutputFolder }
    # An output folder is only needed when a row saves a file (comparisons and downloads).
    $needsFolder = $false
    foreach ($checkRow in $rowsToRun) {
        $checkType = [string]$checkRow.Type
        if (($RunnerComparisonTypes | Where-Object { $_.Key -eq $checkType }) -or ($ApiCalls.Contains($checkType) -and $ApiCalls[$checkType].Kind -in 'download', 'resume', 'historyCsv')) { $needsFolder = $true }
    }
    if ($needsFolder -and -not $runRoot) { [System.Windows.MessageBox]::Show('Choose an output folder first (or set a global output folder under Settings) - comparison and download rows save their files there.', 'Missing output folder', 'OK', 'Warning') | Out-Null; return }
    $client = New-LiteraClientFromSettings; if (-not $client) { return }; $global:LiteraRun.Busy = $true; $global:LiteraRun.Cancel = $false; $cancelCheck = { $global:LiteraRun.Cancel }.GetNewClosure(); $RunSelectedButton.IsEnabled = $false; $StopRunnerButton.IsEnabled = $true; $RunnerProgress.Minimum = 0; $RunnerProgress.Maximum = $rowsToRun.Count; $RunnerProgress.Value = 0
    try {
        $baseUrl = $BaseUrlBox.Text.TrimEnd('/')
        $runnerPreset = [string]$RunnerPackageBox.SelectedItem; if (-not $runnerPreset) { $runnerPreset = 'Single result' }
        $runnerTemplate = [string]$RunnerTemplateBox.Text; $runnerZip = ([bool]$RunnerZipBox.IsChecked -and $runnerPreset -ne 'Single result')
        # Parallel mode only applies when every selected row is a comparison row (API rows chain values in order).
        $parallel = [bool]$RunnerParallelBox.IsChecked
        if ($parallel) {
            foreach ($checkRow in $rowsToRun) {
                if (-not ($RunnerComparisonTypes | Where-Object { $_.Key -eq [string]$checkRow.Type })) { $parallel = $false; Write-LiteraLog '[Runner] Parallel mode needs comparison rows only - running the selected rows one after another.' 'WARN'; break }
            }
        }
        if ($parallel) {
            Invoke-RunnerParallelRun -Client $client -BaseUrl $baseUrl -Rows $rowsToRun -OutputRoot $runRoot -CancelCheck $cancelCheck -CleanupUploadedFiles ([bool]$CleanupUploadsBox.IsChecked) -DeleteResultFiles ([bool]$DeleteResultsBox.IsChecked) -FolderTemplate $runnerTemplate -CreateZip $runnerZip -Preset $runnerPreset -FlatOutput ([bool]$SaveInSingleFolderBox.IsChecked) -OpenAfterSave ([bool]$OpenAfterSaveBox.IsChecked)
        } else {
        $index = 0; foreach ($row in $rowsToRun) {
            if ($global:LiteraRun.Cancel) { break }; $index++; $row.Status = 'Running'; $row.Response = ''; $RunnerStatusText.Text = "Running selected row $index of $($rowsToRun.Count)…"; Update-UiNow
            $created = $null; $global:LiteraRun.LastCreated = $null
            try {
                $typeName = [string]$row.Type
                $typeDef = $RunnerComparisonTypes | Where-Object { $_.Key -eq $typeName } | Select-Object -First 1
                if ($typeDef) {
                    $originalPath = [string]$row.Original; $modifiedPath = [string]$row.Modified
                    if (-not (Test-Path -LiteralPath $originalPath) -or -not (Test-Path -LiteralPath $modifiedPath)) { throw 'Original and modified files must exist.' }
                    $logFn = { param($message) Write-LiteraLog "[Runner] $message" }
                    $requests = Get-LiteraResultRequests -TypeDef $typeDef -PrimaryType $row.ResultType -PrimaryFormat $row.ResultFormat -ResultName $row.ResultName -Preset $runnerPreset
                    $run = Invoke-LiteraComparisonRun -Client $client -BaseUrl $baseUrl -TypeDef $typeDef -OriginalPath $originalPath -ModifiedPath $modifiedPath -ResultType $row.ResultType -ResultFormat $row.ResultFormat -ResultName $row.ResultName -ResultRequests $requests -OutputRoot $runRoot -FolderTemplate $runnerTemplate -CreateZip $runnerZip -DeleteResultFiles ([bool]$DeleteResultsBox.IsChecked) -CleanupUploadedFiles ([bool]$CleanupUploadsBox.IsChecked) -LogFn $logFn -CancelCheck $cancelCheck -SettingsOverrideJson (Resolve-LiteraPresetSettingsJson -TypeKey $typeDef.Key -LogFn $logFn) -FlatOutput ([bool]$SaveInSingleFolderBox.IsChecked) -OpenAfterSave ([bool]$OpenAfterSaveBox.IsChecked)
                    $created = $run.Created; $package = $run.Package
                    $firstFile = @($package.Files) | Select-Object -First 1
                    if ($firstFile) { $script:RunnerVars['lastResultFileId'] = [string]$firstFile.FileId }
                    $row.Response = "comparisonId=$($created.id); resultFileId=$($firstFile.FileId); folder=$($package.Folder); zip=$($package.ZipPath); serverCopiesDeleted=$(@($package.DeletedResultFileIds).Count)"; $row.Status = 'Completed'; Write-LiteraLog "[Runner] Saved package to $($package.Folder)"
                } elseif ($ApiCalls.Contains($typeName)) {
                    # A storage upload has one API input, but the picker is available in
                    # either file column.  Prefer Original when both are populated.
                    $inputText = [string]$row.Original
                    if ($ApiCalls[$typeName].Kind -eq 'upload' -and -not $inputText) { $inputText = [string]$row.Modified }
                    $summary = Invoke-LiteraRunnerCall -Client $client -BaseUrl $baseUrl -Call $ApiCalls[$typeName] -InputText $inputText -NameText ([string]$row.ResultName) -OutputFolder $runRoot -CancelCheck $cancelCheck -DeleteResultFiles ([bool]$DeleteResultsBox.IsChecked) -CleanupUploadedFiles ([bool]$CleanupUploadsBox.IsChecked)
                    $row.Response = [string]$summary; $row.Status = 'Completed'; Write-LiteraLog "[Runner] $typeName -> $summary"
                } else {
                    throw "Unknown comparison type / API call '$typeName'. Pick one from the API call list, or use: $((@($RunnerComparisonTypes | ForEach-Object { $_.Key }) -join ', '))."
                }
            } catch {
                $created = $global:LiteraRun.LastCreated
                if ($_.Exception.Message -like 'Cancelled by user*') { $row.Status = 'Stopped'; $row.Response = if ($created) { "comparisonId=$($created.id); stopped - it may still finish on the server (use a Resume row)." } else { 'Stopped.' } }
                else { $row.Status = 'Error'; $row.Response = $_.Exception.Message; Write-LiteraLog "[Runner] $($_.Exception.Message)" 'ERROR' }
            }
            $RunnerProgress.Value = $index
        }
        }
        $RunnerStatusText.Text = if ($global:LiteraRun.Cancel) { 'Selected run stopped.' } else { "Selected run finished. Variables: lastFileId=$($script:RunnerVars['lastFileId']) lastComparisonId=$($script:RunnerVars['lastComparisonId']) lastResultFileId=$($script:RunnerVars['lastResultFileId'])" }
    } finally { $global:LiteraRun.Busy = $false; $RunSelectedButton.IsEnabled = $true; $StopRunnerButton.IsEnabled = $false; $client.Dispose(); if ($runRoot -and (Test-Path -LiteralPath $runRoot)) { $global:RunnerLastRoot = $runRoot; $RunnerOpenFolderButton.Visibility = 'Visible' } }
})

$infoXaml = @'
<TabItem xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Header="Info / Capabilities">
  <Grid Margin="16"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="12"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <StackPanel Orientation="Horizontal"><Button x:Name="GetInfoButton" Content="Get capabilities" Background="#3659C9" Foreground="White"/><Button x:Name="ImportSpecButton" Margin="10,0,0,0" Content="Import OpenAPI spec…"/><Button x:Name="UseSpecUrlButton" Margin="10,0,0,0" Content="Use spec base URL" IsEnabled="False"/><Button x:Name="RunnerSpecButton" Margin="10,0,0,0" Content="Add imported types to runner" IsEnabled="False"/></StackPanel>
    <TextBox x:Name="InfoResultBox" Grid.Row="2" IsReadOnly="True" FontFamily="Consolas" FontSize="12" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
  </Grid>
</TabItem>
'@
$infoTab = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml]$infoXaml)))
$GetInfoButton = $infoTab.FindName('GetInfoButton'); $ImportSpecButton = $infoTab.FindName('ImportSpecButton'); $UseSpecUrlButton = $infoTab.FindName('UseSpecUrlButton'); $RunnerSpecButton = $infoTab.FindName('RunnerSpecButton'); $InfoResultBox = $infoTab.FindName('InfoResultBox')
Register-ConnectionAction $GetInfoButton
$script:LastImportedSpecBaseUrl = $null
$script:LastImportedSpecPath = $null
$GetInfoButton.Add_Click({
    if (-not (Confirm-LiteraConnection)) { return }
    $client = New-LiteraClientFromSettings; if (-not $client) { return }
    try { $InfoResultBox.Text = (Invoke-LiteraGet -Client $client -Url "$($BaseUrlBox.Text.TrimEnd('/'))/compare/comparison/info" | ConvertTo-Json -Depth 8); Write-LiteraLog 'Capabilities retrieved.' }
    catch { $InfoResultBox.Text = $_.Exception.Message; Write-LiteraLog $_.Exception.Message 'ERROR' }
})
function Update-SettingsSpecInfo {
    # Mirrors the last imported OpenAPI spec into the Settings window.
    if ($script:LastImportedSpecPath) {
        $endpointCount = @($script:LastImportedSpecOps | Where-Object { $_ }).Count
        $serverText = if ($script:LastImportedSpecBaseUrl) { " Server: $($script:LastImportedSpecBaseUrl)" } else { '' }
        $SettingsSpecText.Text = "Imported $([System.IO.Path]::GetFileName($script:LastImportedSpecPath)) - $endpointCount endpoint(s).$serverText Details are on the Info / Capabilities tab."
    } else { $SettingsSpecText.Text = 'No spec imported yet. Endpoint details appear on the Info / Capabilities tab.' }
    $SettingsUseSpecUrlButton.IsEnabled = [bool]$script:LastImportedSpecBaseUrl
}
function Import-OpenApiSpecIntoUi {
    param([string]$FilePath, [bool]$ShowErrors = $true)
    try {
        $spec = Import-OpenApiSpecFile -FilePath $FilePath; $lines = New-Object System.Collections.Generic.List[string]
        [void]$lines.Add("Spec: $FilePath"); if ($spec.info.title) { [void]$lines.Add("Title: $($spec.info.title) (version $($spec.info.version))") }
        $baseUrl = if ($spec.servers -and $spec.servers.Count -gt 0) { $spec.servers[0].url } else { $null }; if ($baseUrl) { [void]$lines.Add("Server: $baseUrl") }
        [void]$lines.Add(''); [void]$lines.Add('Endpoints:')
        $foundPaths = @(); $foundOps = @(); foreach ($pathProp in $spec.paths.PSObject.Properties) { $foundPaths += $pathProp.Name; foreach ($methodProp in $pathProp.Value.PSObject.Properties) { if ($methodProp.Name -in @('get','post','put','patch','delete')) { $foundOps += ('{0} {1}' -f $methodProp.Name.ToUpper(), $pathProp.Name); [void]$lines.Add(('  {0,-6} {1}' -f $methodProp.Name.ToUpper(), $pathProp.Name)) } } }
        $matched = @($RunnerComparisonTypes | Where-Object { $foundPaths -contains $_.CreatePath }); $apiMatched = @($ApiCalls.Keys | Where-Object { $foundOps -contains ('{0} {1}' -f $ApiCalls[$_].Method, $ApiCalls[$_].Spec) }); [void]$lines.Add(''); [void]$lines.Add("Supported comparison types found: $($matched.Count)"); [void]$lines.Add("Supported API calls found: $($apiMatched.Count)")
        $InfoResultBox.Text = $lines -join [Environment]::NewLine; $script:LastImportedSpecBaseUrl = $baseUrl; $script:LastImportedSpecApiPaths = $foundPaths; $script:LastImportedSpecOps = $foundOps; $script:LastImportedSpecPath = $FilePath; $UseSpecUrlButton.IsEnabled = [bool]$baseUrl; $RunnerSpecButton.IsEnabled = ($matched.Count + $apiMatched.Count) -gt 0; $AddFromSpecButton.IsEnabled = ($matched.Count + $apiMatched.Count) -gt 0
        Save-AppConfig -BaseUrl $BaseUrlBox.Text -ApiKey $ApiKeyBox.Password -LastSpecPath $FilePath
        Write-LiteraLog "Spec imported: $FilePath. $($matched.Count) supported comparison type(s) and $($apiMatched.Count) API call(s) found."
        Update-SettingsSpecInfo
        return $true
    } catch {
        $InfoResultBox.Text = "Failed to parse spec: $($_.Exception.Message)"; Write-LiteraLog $_.Exception.Message 'ERROR'
        if ($ShowErrors) { [System.Windows.MessageBox]::Show($_.Exception.Message, 'OpenAPI spec import failed', 'OK', 'Error') | Out-Null }
        return $false
    }
}
$importSpecFromDialog = {
    $dialog = New-Object System.Windows.Forms.OpenFileDialog; $dialog.Filter = 'OpenAPI spec (*.yaml;*.yml;*.json)|*.yaml;*.yml;*.json|All files (*.*)|*.*'
    if ($dialog.ShowDialog() -eq 'OK') { [void](Import-OpenApiSpecIntoUi -FilePath $dialog.FileName) }
}
$useSpecBaseUrl = { if ($script:LastImportedSpecBaseUrl) { $BaseUrlBox.Text = $script:LastImportedSpecBaseUrl; Write-LiteraLog 'Base URL set from imported spec.' } }
$ImportSpecButton.Add_Click($importSpecFromDialog)
$UseSpecUrlButton.Add_Click($useSpecBaseUrl)
$RunnerSpecButton.Add_Click({ Add-ImportedRunnerRows; $MainTabs.SelectedItem = $runnerTab })

# Settings window buttons.
$SettingsButton.Add_Click({ $settingsWindow.Owner = $window; [void]$settingsWindow.ShowDialog(); $settingsWindow.Owner = $null })
$SettingsCloseButton.Add_Click({ $settingsWindow.Close() })
$GlobalOutputBrowseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog; $dialog.Description = 'Choose the global output folder'
    $currentFolder = Get-GlobalOutputFolder; if ($currentFolder) { $dialog.SelectedPath = $currentFolder }
    if ($dialog.ShowDialog() -eq 'OK') {
        $GlobalOutputFolderBox.Text = $dialog.SelectedPath; $script:GlobalOutputFolder = $dialog.SelectedPath
        Save-AppConfig -BaseUrl $BaseUrlBox.Text -ApiKey $ApiKeyBox.Password
        Write-LiteraLog "Global output folder saved: $($dialog.SelectedPath)"
        Update-OutputFolderDisplays
    }
})
$GlobalOutputClearButton.Add_Click({
    $GlobalOutputFolderBox.Text = ''; $script:GlobalOutputFolder = ''
    Save-AppConfig -BaseUrl $BaseUrlBox.Text -ApiKey $ApiKeyBox.Password
    Write-LiteraLog 'Global output folder cleared.'
    Update-OutputFolderDisplays
})
$SettingsImportSpecButton.Add_Click($importSpecFromDialog)
$SettingsUseSpecUrlButton.Add_Click($useSpecBaseUrl)

# WPF delegates execute outside this script's local command scope.  Publish the
# app helpers and their UI references for the lifetime of this window so click
# handlers can resolve them reliably in both Windows PowerShell and PowerShell 7.
try {
    $wpfEventControls = @(
        'window','settingsWindow','SettingsButton','StatusText','ConnectionPill','ConnectionIcon','WifiArcOuter','WifiArcMiddle','WifiArcInner','WifiDot','WifiSlash','SettingsStatusText','SettingsImportSpecButton','SettingsUseSpecUrlButton','SettingsSpecText','SettingsCloseButton','GlobalOutputFolderBox','GlobalOutputBrowseButton','GlobalOutputClearButton','BaseUrlBox','ApiKeyBox','SaveButton','TestButton','StatusText','MainTabs','LogBox','ExportLogButton','ToggleLogButton','LogPanel','LogRow','HttpTraceBox',
        'AddRunnerRowButton','AddFromSpecButton','RemoveRunnerRowButton','OutputFolderButton','OutputFolderText','RunnerGrid','RunnerProgress','RunSelectedButton','StopRunnerButton','RunnerStatusText',
        'GetInfoButton','ImportSpecButton','UseSpecUrlButton','RunnerSpecButton','InfoResultBox','runnerTab',
        'ApiCallBox','AddApiCallButton','ApiCallHint','ApiCalls','RunnerComparisonTypes','ComparisonTypes',
        'CleanupUploadsBox','DeleteResultsBox','RunnerParallelBox','AddFolderRowsButton','JobsPath','ConfigDir','ConfigPath','SettingsCatalog','RunnerZipBox','RunnerPackageBox','RunnerTemplateBox','AddinNameBox','OutlookNameBox','AddinPortBox','ServerStartButton','ServerStopButton','ServerStatusDot','ServerStatusText','ServerLogButton','HeadlessBox','StartWithWindowsBox','ManifestFolderBox','ManifestFolderBrowseButton','GenerateWordManifestButton','GenerateOutlookManifestButton','GenerateBothManifestsButton','ApplyWordButton','TrustedCatalogBox','DeveloperSideloadBox','AddinHintText','ShowLogBox','CheckSetupButton','ClearWordCacheButton','SupportBundleButton','SaveInSingleFolderBox','OpenAfterSaveBox','PresetList','PresetAddButton','PresetEditButton','PresetSaveAsButton','PresetDeleteButton','PresetDefaultButton','PresetClearDefaultButton','RunnerOpenFolderButton','LogSplitter','ShowLogButton'
    )
    foreach ($controlName in $wpfEventControls) {
        $controlValue = Get-Variable -Name $controlName -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($null -ne $controlValue) { Set-Variable -Name $controlName -Value $controlValue -Scope Global -Force }
    }
    # Every function defined by this script is published globally, so a new function can never be "forgotten" in a hand-kept list.
    foreach ($definition in @(Get-Command -CommandType Function | Where-Object { $_.ScriptBlock -and $_.ScriptBlock.File -eq $PSCommandPath })) {
        Set-Item -Path "Function:\global:$($definition.Name)" -Value $definition.ScriptBlock -Force
    }
    foreach ($variable in @(Get-Variable -Scope Script | Where-Object { $_.Name -match '^(Addin|Server|LiteraSettingsSchema|LiteraToolVersion)' -or $_.Name -eq 'ScriptPath' -or $_.Name -eq 'PresetsPath' })) {
        Set-Variable -Name $variable.Name -Value $variable.Value -Scope Global -Force
    }

    foreach ($typeDef in $ComparisonTypes) { [void]$MainTabs.Items.Add((New-ComparisonTab $typeDef)) }
    [void]$MainTabs.Items.Add($infoTab)
    [void]$MainTabs.Items.Add($runnerTab)
    Update-OutputFolderDisplays

    # --- Saved settings were already loaded above; log what was restored (visible even when launched by double-click) ---
    Write-LiteraLog "Settings file: $ConfigPath"
    if (-not $savedConfig) {
        Write-LiteraLog "No usable config.json yet - it is created the first time you click 'Save settings'." 'WARN'
    } else {
        if ($savedConfig.BaseUrl) {
            Write-LiteraLog "Restored Base URL: $($savedConfig.BaseUrl)"
            $restoredUrlProblem = Test-LiteraBaseUrl -BaseUrl $savedConfig.BaseUrl
            if ($restoredUrlProblem) { Write-LiteraLog $restoredUrlProblem 'WARN' }
        } else {
            Write-LiteraLog 'config.json has no saved Base URL.' 'WARN'
        }
        if ($savedConfig.ApiKey) { Write-LiteraLog 'Restored API key.' }
        else { Write-LiteraLog 'config.json has no usable API key (none saved, or it could not be decrypted - see the warning above if one was logged).' 'WARN' }
        if ($script:LastVerifiedAt) { Write-LiteraLog "Last successful connection verification: $script:LastVerifiedAt ($script:LastVerifiedBaseUrl)." }
        if ($script:OutputFolders.Count -gt 0) { Write-LiteraLog "Restored $($script:OutputFolders.Count) saved output folder(s)." }
        if ($savedConfig.LastSpecPath -and (Test-Path -LiteralPath $savedConfig.LastSpecPath)) {
            try {
                if (Import-OpenApiSpecIntoUi -FilePath $savedConfig.LastSpecPath -ShowErrors $false) { Write-LiteraLog "Restored last imported OpenAPI spec: $($savedConfig.LastSpecPath)" }
            } catch {
                Write-LiteraLog "Could not restore last imported OpenAPI spec ($($savedConfig.LastSpecPath)): $($_.Exception.Message)" 'ERROR'
            }
        } elseif ($savedConfig.LastSpecPath) {
            Write-LiteraLog "Last imported OpenAPI spec is no longer available: $($savedConfig.LastSpecPath)" 'WARN'
        }
    }

    $onContentRendered = {
        param($eventSource)
        $eventSource.Remove_ContentRendered($onContentRendered)
        $script:ConnectionDebounceTimer.Stop()
        Update-SaveModeDisplays
        if ([string]::IsNullOrWhiteSpace($ApiKeyBox.Password)) {
            Set-ConnectionStatus 'Unverified' 'Not connected — open Settings (gear) and add your Base URL and API key.' 'Not set up — click to open Settings'
        } else {
            # Check the saved connection in the background (after the window is drawn): the header icon pulses while it runs and
            # the check has its own 25-second deadline, so a slow proxy or VPN can never leave the window stuck.
            Set-ConnectionStatus 'Checking' 'Checking saved connection…' 'Checking connection…'
            $script:ConnectionDebounceTimer.Start()
        }
        $script:ConnectionRefreshTimer.Start()
    }
    $window.Add_ContentRendered($onContentRendered)
    [void]$window.ShowDialog()
} catch {
    # Without this, any uncaught error during startup fails completely
    # silently when the script is launched by double-click (no console) -
    # the window just never appears and there is no way to tell why.
    $details = "$($_.Exception.GetType().FullName): $($_.Exception.Message)`r`n`r`nAt: $($_.InvocationInfo.PositionMessage)`r`n`r`n$($_.ScriptStackTrace)"
    try {
        [System.Windows.Forms.MessageBox]::Show($details, 'Litera Cloud Compare API Tester failed to start', 'OK', 'Error') | Out-Null
    } catch {
        # Last resort if even MessageBox can't be shown: write it to a file next to the config.
        try {
            $crashLog = Join-Path $ConfigDir 'last-crash.log'
            "$(Get-Date -Format 'u')`r`n$details" | Set-Content -LiteralPath $crashLog -Encoding UTF8
        } catch { }
    }
    throw
}
