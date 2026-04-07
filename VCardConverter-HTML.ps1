#Requires -Version 5.1
# =============================================================================
# VCardConverter-HTML.ps1
# iPhone vCard → Outlook CSV Converter — HTML/WebBrowser GUI
# Uses a WinForms host window with an embedded WebBrowser control.
# All HTML, CSS, and JS are inlined — zero external dependencies.
# Run:  powershell.exe -STA -File "VCardConverter-HTML.ps1"
# =============================================================================

# ── STA guard ────────────────────────────────────────────────────────────────
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $self = $MyInvocation.MyCommand.Path
    Start-Process powershell.exe -ArgumentList "-STA -NoProfile -File `"$self`"" -NoNewWindow
    exit
}

# ── Dot-source core logic ────────────────────────────────────────────────────
$corePath = Join-Path $PSScriptRoot 'VCardCore.ps1'
if (-not (Test-Path $corePath)) {
    [System.Windows.Forms.MessageBox]::Show(
        "VCardCore.ps1 not found in:`n$PSScriptRoot",
        'Missing Core Module', 'OK', 'Error') | Out-Null
    exit 1
}
. $corePath

# ── Assemblies ────────────────────────────────────────────────────────────────
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)

# ── Environment stamp ─────────────────────────────────────────────────────────
$envStamp = Get-EnvironmentStamp -ScriptPath $PSScriptRoot

# =============================================================================
# COM Bridge — exposes PowerShell functions to JavaScript inside WebBrowser
# Compiled inline with Add-Type; no external DLLs required.
# =============================================================================
Add-Type -ReferencedAssemblies 'System.Windows.Forms','System.Drawing' -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[ClassInterface(ClassInterfaceType.AutoDual)]
[ComVisible(true)]
public class VCardBridge
{
    // Shared state written by JS, read by PS on convert
    public string VCFPath      { get; set; } = "";
    public string OutputDir    { get; set; } = "";
    public bool   IPhoneOnly   { get; set; } = false;
    public bool   ToOutlook    { get; set; } = false;

    // Signals polled by the PS event loop
    public bool   BrowseVCFRequested    { get; set; } = false;
    public bool   BrowseOutRequested    { get; set; } = false;
    public bool   ConvertRequested      { get; set; } = false;
    public bool   OpenFolderRequested   { get; set; } = false;

    // Results written by PS, read by JS
    public string StatusHtml    { get; set; } = "";
    public int    ProgressValue { get; set; } = 0;
    public string ProgressText  { get; set; } = "";
    public string ResultHtml    { get; set; } = "";
    public bool   ConvertDone   { get; set; } = false;
    public bool   ConvertError  { get; set; } = false;

    public void RequestBrowseVCF()  { BrowseVCFRequested  = true; }
    public void RequestBrowseOut()  { BrowseOutRequested  = true; }
    public void RequestConvert(string vcf, string outDir, bool iphone, bool outlook)
    {
        VCFPath   = vcf; OutputDir = outDir;
        IPhoneOnly = iphone; ToOutlook = outlook;
        ConvertRequested = true;
    }
    public void RequestOpenFolder() { OpenFolderRequested = true; }

    public string GetEnvStamp() { return ""; }  // overridden from PS
}
'@

$bridge = [VCardBridge]::new()

# =============================================================================
# HTML page (fully self-contained — no CDN, no external fonts beyond system)
# =============================================================================
$htmlPage = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta http-equiv="X-UA-Compatible" content="IE=edge"/>
<meta charset="UTF-8"/>
<title>vCard Converter</title>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  :root {
    --accent:   #0078D4;
    --accentH:  #106EBE;
    --bg:       #F3F3F3;
    --card:     #FFFFFF;
    --border:   #DCDCDC;
    --text:     #1A1A1A;
    --muted:    #666666;
    --success:  #107C10;
    --error:    #C43B1C;
    --radius:   6px;
    --shadow:   0 2px 8px rgba(0,0,0,.10);
  }

  body {
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
    background: var(--bg);
    color: var(--text);
    display: flex;
    flex-direction: column;
    min-height: 100vh;
  }

  /* ── Header ── */
  .header {
    background: var(--accent);
    color: white;
    padding: 14px 20px 10px;
    flex-shrink: 0;
  }
  .header h1 { font-size: 17px; font-weight: 700; }
  .header p  { font-size: 11px; color: #C8E6F8; margin-top: 2px; }

  /* ── Scroll content ── */
  .content {
    flex: 1;
    overflow-y: auto;
    padding: 14px 16px;
  }

  /* ── Card ── */
  .card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    box-shadow: var(--shadow);
    padding: 14px 16px;
    margin-bottom: 12px;
  }
  .card-title {
    font-weight: 600;
    font-size: 12px;
    color: var(--accent);
    margin-bottom: 10px;
    text-transform: uppercase;
    letter-spacing: .4px;
  }

  /* ── Form rows ── */
  .field-row {
    display: flex;
    align-items: center;
    margin-bottom: 8px;
    gap: 8px;
  }
  .field-row label {
    width: 92px;
    flex-shrink: 0;
    color: var(--muted);
  }
  .field-row input[type=text] {
    flex: 1;
    padding: 5px 8px;
    border: 1px solid var(--border);
    border-radius: 4px;
    font-family: inherit;
    font-size: 13px;
    color: var(--text);
    background: #FAFAFA;
  }
  .field-row input[type=text]:focus {
    outline: none;
    border-color: var(--accent);
    background: white;
  }

  /* ── Checkbox rows ── */
  .check-row {
    display: flex;
    align-items: flex-start;
    gap: 8px;
    margin-bottom: 8px;
    line-height: 1.4;
  }
  .check-row input[type=checkbox] {
    margin-top: 2px;
    flex-shrink: 0;
  }
  .check-row .sub { color: var(--muted); font-size: 12px; }

  /* ── Buttons ── */
  .btn {
    display: inline-block;
    padding: 6px 14px;
    border: none;
    border-radius: 4px;
    cursor: pointer;
    font-family: inherit;
    font-size: 13px;
    font-weight: 600;
    transition: background .15s;
  }
  .btn-accent  { background: var(--accent); color: white; }
  .btn-accent:hover  { background: var(--accentH); }
  .btn-accent:disabled { background: #AAD3F0; cursor: default; }
  .btn-sec     { background: #E0E0E0; color: var(--text); }
  .btn-sec:hover   { background: #CCCCCC; }
  .btn-sec:disabled { background: #F0F0F0; color: #AAAAAA; cursor: default; }
  .btn-sm      { padding: 4px 10px; font-size: 12px; font-weight: normal; }

  /* ── Progress ── */
  .progress-wrap { display: flex; align-items: center; gap: 12px; margin-bottom: 10px; }
  .progress-bar-bg {
    flex: 1;
    height: 14px;
    background: #E0E0E0;
    border-radius: 7px;
    overflow: hidden;
  }
  .progress-bar-fill {
    height: 100%;
    background: var(--accent);
    border-radius: 7px;
    width: 0%;
    transition: width .3s;
  }
  .progress-label { font-size: 11px; color: var(--muted); min-width: 160px; }

  /* ── Log ── */
  #logBox {
    font-family: Consolas, monospace;
    font-size: 11px;
    color: #333;
    height: 150px;
    overflow-y: auto;
    background: #FAFAFA;
    padding: 6px 8px;
    border: 1px solid var(--border);
    border-radius: 4px;
    white-space: pre-wrap;
    word-break: break-all;
  }

  /* ── Results ── */
  #resultText { line-height: 1.6; }
  .success { color: var(--success); }
  .error   { color: var(--error); }

  /* ── Footer ── */
  .env-badge {
    display: inline-block;
    padding: 1px 7px;
    font-size: 10px;
    font-weight: 700;
    color: #fff;
    background: #808080;
    border-radius: 2px;
    margin-right: 8px;
    vertical-align: middle;
  }
  .footer {
    background: #E8E8E8;
    border-top: 1px solid #CCCCCC;
    padding: 5px 16px;
    font-size: 10px;
    color: #888;
    flex-shrink: 0;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
</style>
</head>
<body>

<div class="header">
  <h1>iPhone vCard &rarr; Outlook Converter</h1>
  <p>HTML / WebBrowser Edition</p>
</div>

<div class="content">

  <!-- Input -->
  <div class="card">
    <div class="card-title">Input Files</div>

    <div class="field-row">
      <label>VCF File:</label>
      <input type="text" id="vcfPath" placeholder="Select iPhone .vcf export..." readonly/>
      <button class="btn btn-sec btn-sm" onclick="browseVCF()">Browse&hellip;</button>
    </div>

    <div class="field-row">
      <label>Output Dir:</label>
      <input type="text" id="outDir" placeholder="Select output directory..."/>
      <button class="btn btn-sec btn-sm" onclick="browseOut()">Browse&hellip;</button>
    </div>
  </div>

  <!-- Options -->
  <div class="card">
    <div class="card-title">Options</div>

    <div class="check-row">
      <input type="checkbox" id="chkIPhone"/>
      <div>
        <strong>iPhone / iCloud Contacts Only</strong>
        <span class="sub">: filters to contacts where "This contact is read-only" appears in the note field</span>
      </div>
    </div>

    <div class="check-row">
      <input type="checkbox" id="chkOutlook"/>
      <div>
        <strong>Import directly to Outlook</strong>
        <span class="sub">: creates a new timestamped Contacts folder via COM (Outlook must be installed)</span>
      </div>
    </div>
  </div>

  <!-- Convert + Progress -->
  <div style="margin-bottom:10px; display:flex; align-items:center; gap:14px;">
    <button id="btnConvert" class="btn btn-accent" style="font-size:15px; padding:9px 28px;"
            onclick="startConvert()">Convert</button>
    <div style="flex:1">
      <div class="progress-wrap">
        <div class="progress-bar-bg"><div id="pbFill" class="progress-bar-fill"></div></div>
        <span id="pbLabel" class="progress-label"></span>
      </div>
    </div>
  </div>

  <!-- Log -->
  <div class="card" style="padding-bottom:10px;">
    <div class="card-title">Log</div>
    <div id="logBox"></div>
  </div>

  <!-- Results -->
  <div class="card">
    <div class="card-title">Results</div>
    <div id="resultText" style="color:#555; margin-bottom:10px;">(results appear here after conversion)</div>
    <button id="btnOpen" class="btn btn-sec" disabled onclick="openFolder()">Open Output Folder</button>
  </div>

</div>

<div class="footer">
  <span id="envBadge" class="env-badge">N/A</span>
  <span id="envStamp">loading...</span>
</div>

<script>
// ── Utility ──────────────────────────────────────────────────────────────────
function ts() {
  var d = new Date(), pad = function(n){ return n < 10 ? '0'+n : n; };
  return '[' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()) + '] ';
}

function log(msg, cls) {
  var box = document.getElementById('logBox');
  var line = document.createElement('div');
  if (cls) line.className = cls;
  line.textContent = ts() + msg;
  box.appendChild(line);
  box.scrollTop = box.scrollHeight;
}

function setProgress(pct, text) {
  document.getElementById('pbFill').style.width = Math.min(pct,100) + '%';
  document.getElementById('pbLabel').textContent = text || '';
}

// ── Browse buttons (signal PS via bridge) ───────────────────────────────────
function browseVCF() { window.external.RequestBrowseVCF(); }
function browseOut() { window.external.RequestBrowseOut(); }
function openFolder(){ window.external.RequestOpenFolder(); }

// ── Convert ──────────────────────────────────────────────────────────────────
function startConvert() {
  var vcf    = document.getElementById('vcfPath').value;
  var outDir = document.getElementById('outDir').value;
  var iphone = document.getElementById('chkIPhone').checked;
  var outlook= document.getElementById('chkOutlook').checked;

  if (!vcf)    { alert('Please select a VCF file.');         return; }
  if (!outDir) { alert('Please select an output directory.'); return; }

  document.getElementById('btnConvert').disabled = true;
  document.getElementById('btnOpen').disabled    = true;
  document.getElementById('resultText').textContent = '...';
  document.getElementById('resultText').className   = '';
  document.getElementById('logBox').innerHTML = '';
  setProgress(0, '');

  log('Starting conversion...');
  window.external.RequestConvert(vcf, outDir, iphone, outlook);
}

// ── Polling loop (updates from PS written into bridge properties) ─────────────
var _pollTimer = setInterval(function() {
  try {
    var pct  = window.external.ProgressValue;
    var ptxt = window.external.ProgressText;
    if (ptxt) setProgress(pct, ptxt);

    var html = window.external.StatusHtml;
    if (html) {
      log(html);
      window.external.StatusHtml = '';
    }

    if (window.external.ConvertDone) {
      window.external.ConvertDone = false;
      document.getElementById('btnConvert').disabled = false;
      var res = window.external.ResultHtml;
      var rt  = document.getElementById('resultText');
      rt.innerHTML  = res;
      rt.className  = window.external.ConvertError ? 'error' : 'success';
      if (!window.external.ConvertError) {
        document.getElementById('btnOpen').disabled = false;
      }
      window.external.ConvertError = false;
    }

    // Sync text fields (PS may have written them after browse dialog)
    var vcfVal = window.external.VCFPath;
    var outVal = window.external.OutputDir;
    if (vcfVal) document.getElementById('vcfPath').value = vcfVal;
    if (outVal) document.getElementById('outDir').value  = outVal;

    // Env stamp (loaded once)
    var env = window.external.GetEnvStamp ? window.external.GetEnvStamp() : '';
    if (env) document.getElementById('envStamp').textContent = env;

  } catch(e) {}
}, 150);
</script>
</body>
</html>
'@

# =============================================================================
# WinForms host window
# =============================================================================

# ── Override GetEnvStamp in bridge (bridge is a compiled class; we intercept
#    the return value by having the polling JS call a separate method that PS
#    services here via a helper property) ─────────────────────────────────────
# Simpler approach: write env stamp into StatusHtml queue once at start.

# Write temp HTML file to user's temp dir
$tempHtml = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "vCardConverter_UI.html")
[System.IO.File]::WriteAllText($tempHtml, $htmlPage, [System.Text.Encoding]::UTF8)

# ── Build host form ───────────────────────────────────────────────────────────
$form = [System.Windows.Forms.Form]::new()
$form.Text            = "vCard Converter  (HTML Edition)"
$form.Size            = [System.Drawing.Size]::new(720, 680)
$form.MinimumSize     = [System.Drawing.Size]::new(580, 560)
$form.StartPosition   = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.BackColor       = [System.Drawing.Color]::FromArgb(243,243,243)
$form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable

# WebBrowser control
$wb = [System.Windows.Forms.WebBrowser]::new()
$wb.Dock                = [System.Windows.Forms.DockStyle]::Fill
$wb.ScrollBarsEnabled   = $false
$wb.IsWebBrowserContextMenuEnabled = $false
$wb.WebBrowserShortcutsEnabled     = $false
$wb.ObjectForScripting  = $bridge
$form.Controls.Add($wb)

# ── Page loaded: push initial data ───────────────────────────────────────────
$wb.Add_DocumentCompleted({
    $bridge.OutputDir = [Environment]::GetFolderPath('Desktop')
    # Kick JS to read env stamp from bridge (JS polls VCFPath/OutputDir anyway)
    # Set env directly via document eval
    try {
        $envLabelEsc = $envStamp.Label  -replace "'","\'"
        $envPathEsc  = $envStamp.Path   -replace '\\','\\\\' -replace "'","\'"
        $envColorEsc = $envStamp.ColorHex
        $null = $wb.Document.InvokeScript('eval', @(
            "document.getElementById('envStamp').textContent = '$envPathEsc'; " +
            "var b = document.getElementById('envBadge'); " +
            "b.textContent = '$envLabelEsc'; " +
            "b.style.background = '$envColorEsc'; " +
            "document.getElementById('outDir').value = '" +
            "$([Environment]::GetFolderPath('Desktop') -replace '\\','\\\\')';"
        ))
    } catch {}
})

# Navigate to temp HTML
$wb.Navigate("file:///$($tempHtml -replace '\\','/')")

# =============================================================================
# Bridge request processor — timer-driven, runs on UI thread
# =============================================================================
$timer = [System.Windows.Forms.Timer]::new()
$timer.Interval = 100

$script:lastOutputFolder = ''
$script:convHandle       = $null

$timer.Add_Tick({
    if ($script:converting) { return }

    # ── Browse VCF ────────────────────────────────────────────────────────────
    if ($bridge.BrowseVCFRequested) {
        $bridge.BrowseVCFRequested = $false
        $dlg = [System.Windows.Forms.OpenFileDialog]::new()
        $dlg.Title  = 'Select iPhone VCF export'
        $dlg.Filter = 'vCard Files (*.vcf)|*.vcf|All Files (*.*)|*.*'
        if ($dlg.ShowDialog($form) -eq 'OK') {
            $bridge.VCFPath = $dlg.FileName
        }
    }

    # ── Browse Output Dir ────────────────────────────────────────────────────
    if ($bridge.BrowseOutRequested) {
        $bridge.BrowseOutRequested = $false
        $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
        $dlg.Description  = 'Select output directory'
        $dlg.SelectedPath = $bridge.OutputDir
        if ($dlg.ShowDialog($form) -eq 'OK') {
            $bridge.OutputDir = $dlg.SelectedPath
        }
    }

    # ── Open folder ───────────────────────────────────────────────────────────
    if ($bridge.OpenFolderRequested) {
        $bridge.OpenFolderRequested = $false
        if ($script:lastOutputFolder -and (Test-Path $script:lastOutputFolder)) {
            Start-Process explorer.exe $script:lastOutputFolder
        }
    }

    # ── Convert: kick off background runspace ────────────────────────────────
    if ($bridge.ConvertRequested) {
        $bridge.ConvertRequested = $false
        $bridge.StatusHtml = "Starting background conversion..."

        $script:convHandle = Start-VCFConversion `
            -VCFPath         $bridge.VCFPath `
            -OutputDirectory $bridge.OutputDir `
            -IPhoneOnly      $bridge.IPhoneOnly `
            -ImportToOutlook $bridge.ToOutlook
    }

    # ── Poll running conversion ───────────────────────────────────────────────
    if ($script:convHandle) {
        $sync = $script:convHandle.SyncHash
        $bridge.ProgressValue = $sync.Percent
        $bridge.ProgressText  = $sync.Message

        [string]$logMsg = $null
        while ($sync.LogQueue.TryDequeue([ref]$logMsg)) { $bridge.StatusHtml = $logMsg }

        if ($sync.Done) {
            Stop-VCFConversion $script:convHandle
            $script:convHandle = $null

            if ($sync.Error) {
                $bridge.ResultHtml   = "Conversion failed: $($sync.Error)"
                $bridge.ConvertError = $true
            } else {
                $r = $sync.Result
                $script:lastOutputFolder = $r.OutputFolder
                $bridge.StatusHtml = "Output folder: $($r.OutputFolder)"
                $bridge.ResultHtml = "Done! $($r.TotalParsed) contacts parsed ($($r.ParseTimeMs) ms). " +
                                     "$($r.DedupCount) in deduplicated CSV.<br>" +
                                     "3 files in: <strong>$($r.OutputFolder)</strong>"
                $bridge.ConvertError = $false
            }
            $bridge.ConvertDone = $true
        }
    }
})

$timer.Start()

# Drag-drop support
$form.AllowDrop = $true
$form.Add_DragEnter({
    if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
    }
})
$form.Add_DragDrop({
    $files = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
    $vcf   = @($files) | Where-Object { $_ -match '\.vcf$' } | Select-Object -First 1
    if ($vcf) { $bridge.VCFPath = $vcf }
})

# Cleanup temp file on close
$form.Add_FormClosed({
    $timer.Stop()
    if (Test-Path $tempHtml) { Remove-Item $tempHtml -Force -ErrorAction SilentlyContinue }
})

# =============================================================================
# Launch
# =============================================================================
[System.Windows.Forms.Application]::Run($form)
