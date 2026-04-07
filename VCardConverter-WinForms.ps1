#Requires -Version 5.1
# =============================================================================
# VCardConverter-WinForms.ps1
# iPhone vCard → Outlook CSV Converter — Windows Forms GUI
# Run:  powershell.exe -STA -File "VCardConverter-WinForms.ps1"
# =============================================================================

# ── STA guard (WinForms needs STA thread) ─────────────────────────────────────
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $self = $MyInvocation.MyCommand.Path
    Start-Process powershell.exe -ArgumentList "-STA -NoProfile -File `"$self`"" -NoNewWindow
    exit
}

# ── Dot-source core logic ─────────────────────────────────────────────────────
$corePath = Join-Path $PSScriptRoot 'VCardCore.ps1'
if (-not (Test-Path $corePath)) {
    [System.Windows.Forms.MessageBox]::Show(
        "VCardCore.ps1 not found in:`n$PSScriptRoot`n`nPlease keep all scripts in the same folder.",
        'Missing Core Module', 'OK', 'Error') | Out-Null
    exit 1
}
. $corePath

# ── Assemblies ────────────────────────────────────────────────────────────────
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
try {
    [System.Windows.Forms.Application]::EnableVisualStyles()
    [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)
} catch {
    # WinForms already initialized in this process (e.g. dot-sourced) - safe to ignore
}

# ── Environment stamp ─────────────────────────────────────────────────────────
$envStamp = Get-EnvironmentStamp -ScriptPath $PSScriptRoot

# ── Colour palette (Microsoft Fluent-inspired) ────────────────────────────────
$clrAccent  = [System.Drawing.Color]::FromArgb(0,  120, 212)   # #0078D4
$clrAccentH = [System.Drawing.Color]::FromArgb(16,  110, 190)  # hover
$clrBg      = [System.Drawing.Color]::FromArgb(243, 243, 243)  # window bg
$clrCard    = [System.Drawing.Color]::White
$clrBorder  = [System.Drawing.Color]::FromArgb(200, 200, 200)
$clrText    = [System.Drawing.Color]::FromArgb(32,  32,  32)
$clrMuted   = [System.Drawing.Color]::FromArgb(100, 100, 100)
$clrSuccess = [System.Drawing.Color]::FromArgb(16,  124,  16)
$clrError   = [System.Drawing.Color]::FromArgb(196,  43,  28)

$fontUI     = [System.Drawing.Font]::new('Segoe UI', 9)
$fontBold   = [System.Drawing.Font]::new('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$fontH1     = [System.Drawing.Font]::new('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
$fontMono   = [System.Drawing.Font]::new('Consolas', 8)

# ── Helper: flat button ────────────────────────────────────────────────────────
function New-FlatButton {
    param([string]$Text, [int]$Width = 120, [int]$Height = 32)
    $btn = [System.Windows.Forms.Button]::new()
    $btn.Text       = $Text
    $btn.Size       = [System.Drawing.Size]::new($Width, $Height)
    $btn.FlatStyle  = [System.Windows.Forms.FlatStyle]::Flat
    $btn.BackColor  = $clrAccent
    $btn.ForeColor  = [System.Drawing.Color]::White
    $btn.Font       = $fontBold
    $btn.Cursor     = [System.Windows.Forms.Cursors]::Hand
    $btn.FlatAppearance.BorderSize = 0
    $btn.Add_MouseEnter({ $this.BackColor = $clrAccentH })
    $btn.Add_MouseLeave({ $this.BackColor = $clrAccent })
    return $btn
}

function New-BrowseButton { New-FlatButton -Text 'Browse...' -Width 80 -Height 26 }

# ── Helper: labelled text row using TableLayoutPanel ──────────────────────────
function Add-LabeledRow {
    param([string]$LabelText, [System.Windows.Forms.TableLayoutPanel]$Parent, [int]$RowIndex)

    $lbl = [System.Windows.Forms.Label]::new()
    $lbl.Text       = $LabelText
    $lbl.Font       = $fontUI
    $lbl.ForeColor  = $clrText
    $lbl.AutoSize   = $true
    $lbl.Anchor     = [System.Windows.Forms.AnchorStyles]::Left
    $lbl.Margin     = [System.Windows.Forms.Padding]::new(0,8,8,0)

    $txt = [System.Windows.Forms.TextBox]::new()
    $txt.Font       = $fontUI
    $txt.BorderStyle= [System.Windows.Forms.BorderStyle]::FixedSingle
    $txt.Anchor     = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $txt.Margin     = [System.Windows.Forms.Padding]::new(0,5,6,0)

    $btn = New-BrowseButton
    $btn.Anchor     = [System.Windows.Forms.AnchorStyles]::Left
    $btn.Margin     = [System.Windows.Forms.Padding]::new(0,3,0,0)

    $Parent.Controls.Add($lbl, 0, $RowIndex)
    $Parent.Controls.Add($txt, 1, $RowIndex)
    $Parent.Controls.Add($btn, 2, $RowIndex)
    return @{ Label = $lbl; Text = $txt; Button = $btn }
}

# =============================================================================
# Build the main form
# =============================================================================

$form = [System.Windows.Forms.Form]::new()
$form.Text            = "vCard Converter  (WinForms)"
$form.Size            = [System.Drawing.Size]::new(680, 620)
$form.MinimumSize     = [System.Drawing.Size]::new(580, 560)
$form.BackColor       = $clrBg
$form.Font            = $fontUI
$form.StartPosition   = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable

# ── Status strip (bottom) ────────────────────────────────────────────────────
$status            = [System.Windows.Forms.StatusStrip]::new()
$status.BackColor  = [System.Drawing.Color]::FromArgb(230,230,230)
$form.Controls.Add($status)

$ssEnvBadge             = [System.Windows.Forms.ToolStripStatusLabel]::new()
$ssEnvBadge.Text        = " $($envStamp.Label) "
$ssEnvBadge.ForeColor   = [System.Drawing.Color]::White
$ssEnvBadge.BackColor   = [System.Drawing.ColorTranslator]::FromHtml($envStamp.ColorHex)
$ssEnvBadge.Font        = [System.Drawing.Font]::new('Segoe UI', 7.5, [System.Drawing.FontStyle]::Bold)
$ssEnvBadge.BorderStyle = [System.Windows.Forms.Border3DStyle]::Adjust
$null = $status.Items.Add($ssEnvBadge)

$ssEnv             = [System.Windows.Forms.ToolStripStatusLabel]::new()
$ssEnv.Text        = " $($envStamp.Path)"
$ssEnv.ForeColor   = $clrMuted
$ssEnv.Font        = [System.Drawing.Font]::new('Segoe UI', 7.5)
$ssEnv.Spring      = $true
$ssEnv.TextAlign   = [System.Drawing.ContentAlignment]::MiddleLeft
$null = $status.Items.Add($ssEnv)

# ── Main container: TableLayoutPanel (header is row 0) ────────────────────────
$root             = [System.Windows.Forms.TableLayoutPanel]::new()
$root.Dock        = [System.Windows.Forms.DockStyle]::Fill
$root.ColumnCount = 1
$root.RowCount    = 6
$root.Padding     = [System.Windows.Forms.Padding]::new(0, 0, 0, 0)
$root.BackColor   = $clrBg
$null = $root.ColumnStyles.Add(([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100)))
$null = $root.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 56)))  # Header
$null = $root.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 110))) # Input
$null = $root.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 90)))  # Options
$null = $root.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 96)))  # Action
$null = $root.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Percent, 100))) # Log (grows)
$null = $root.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 130))) # Results
$form.Controls.Add($root)

# ── Title bar (row 0 of root) ─────────────────────────────────────────────────
$pnlHeader           = [System.Windows.Forms.Panel]::new()
$pnlHeader.Dock      = [System.Windows.Forms.DockStyle]::Fill
$pnlHeader.Margin    = [System.Windows.Forms.Padding]::new(0,0,0,12)
$pnlHeader.BackColor = $clrAccent
$root.Controls.Add($pnlHeader, 0, 0)

$lblTitle          = [System.Windows.Forms.Label]::new()
$lblTitle.Text     = "vCard Converter"
$lblTitle.Font     = $fontH1
$lblTitle.ForeColor= [System.Drawing.Color]::White
$lblTitle.AutoSize = $true
$lblTitle.Location = [System.Drawing.Point]::new(16, 6)
$pnlHeader.Controls.Add($lblTitle)

$lblVersion          = [System.Windows.Forms.Label]::new()
$lblVersion.Text     = "WinForms Edition"
$lblVersion.Font     = $fontUI
$lblVersion.ForeColor= [System.Drawing.Color]::FromArgb(200,235,255)
$lblVersion.AutoSize = $true
$lblVersion.Location = [System.Drawing.Point]::new(16, 30)
$pnlHeader.Controls.Add($lblVersion)

# ── Helper: add a GroupBox card to a row of $root ─────────────────────────────
function Add-Card {
    param([string]$Title, [int]$Row)
    $gb           = [System.Windows.Forms.GroupBox]::new()
    $gb.Text      = $Title
    $gb.Font      = $fontBold
    $gb.ForeColor = $clrAccent
    $gb.BackColor = $clrCard
    $gb.Dock      = [System.Windows.Forms.DockStyle]::Fill
    $gb.Margin    = [System.Windows.Forms.Padding]::new(16,0,16,10)
    $gb.Padding   = [System.Windows.Forms.Padding]::new(8, 4, 8, 8)
    $root.Controls.Add($gb, 0, $Row)
    return $gb
}

# ── Card 1: Input ─────────────────────────────────────────────────────────────
$gbInput = Add-Card -Title " Input Files" -Row 1
$tlpInput              = [System.Windows.Forms.TableLayoutPanel]::new()
$tlpInput.Dock         = [System.Windows.Forms.DockStyle]::Fill
$tlpInput.ColumnCount  = 3
$tlpInput.RowCount     = 2
$tlpInput.BackColor    = $clrCard
$null = $tlpInput.ColumnStyles.Add(([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::AutoSize)))
$null = $tlpInput.ColumnStyles.Add(([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100)))
$null = $tlpInput.ColumnStyles.Add(([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::AutoSize)))
$null = $tlpInput.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 34)))
$null = $tlpInput.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 34)))
$gbInput.Controls.Add($tlpInput)

$r1 = Add-LabeledRow -LabelText "VCF File:"   -Parent $tlpInput -RowIndex 0
$r2 = Add-LabeledRow -LabelText "Output Dir:" -Parent $tlpInput -RowIndex 1

$txtVCF    = $r1.Text
$txtOutDir = $r2.Text
$txtOutDir.Text = [Environment]::GetFolderPath('Desktop')

# ── Card 2: Options ───────────────────────────────────────────────────────────
$gbOptions = Add-Card -Title " Options" -Row 2
$pnlOpts               = [System.Windows.Forms.FlowLayoutPanel]::new()
$pnlOpts.Dock          = [System.Windows.Forms.DockStyle]::Fill
$pnlOpts.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
$pnlOpts.WrapContents  = $false
$pnlOpts.BackColor     = $clrCard
$gbOptions.Controls.Add($pnlOpts)

$chkIPhone = [System.Windows.Forms.CheckBox]::new()
$chkIPhone.Text     = "iPhone Contacts Only  (contacts with 'This contact is read-only' in notes)"
$chkIPhone.Font     = $fontUI
$chkIPhone.AutoSize = $true
$chkIPhone.Margin   = [System.Windows.Forms.Padding]::new(0,4,0,4)
$pnlOpts.Controls.Add($chkIPhone)

$chkOutlook = [System.Windows.Forms.CheckBox]::new()
$chkOutlook.Text     = "Import directly to Outlook  (creates a new timestamped Contacts folder)"
$chkOutlook.Font     = $fontUI
$chkOutlook.AutoSize = $true
$chkOutlook.Margin   = [System.Windows.Forms.Padding]::new(0,4,0,4)
$pnlOpts.Controls.Add($chkOutlook)

# ── Row 3: Convert button + Progress bar + label ──────────────────────────────
$pnlAction             = [System.Windows.Forms.TableLayoutPanel]::new()
$pnlAction.Dock        = [System.Windows.Forms.DockStyle]::Fill
$pnlAction.ColumnCount = 1
$pnlAction.RowCount    = 3
$pnlAction.BackColor   = $clrBg
$pnlAction.Margin      = [System.Windows.Forms.Padding]::new(16,0,16,10)
$null = $pnlAction.ColumnStyles.Add(([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100)))
$null = $pnlAction.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 42)))
$null = $pnlAction.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 22)))
$null = $pnlAction.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 22)))
$root.Controls.Add($pnlAction, 0, 3)

$btnConvert          = New-FlatButton -Text "  Convert  " -Width 140 -Height 36
$btnConvert.Font     = [System.Drawing.Font]::new('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnConvert.Anchor   = [System.Windows.Forms.AnchorStyles]::Left
$btnConvert.Margin   = [System.Windows.Forms.Padding]::new(0,2,0,2)
$pnlAction.Controls.Add($btnConvert, 0, 0)

$progress          = [System.Windows.Forms.ProgressBar]::new()
$progress.Dock     = [System.Windows.Forms.DockStyle]::Fill
$progress.Height   = 18
$progress.Style    = [System.Windows.Forms.ProgressBarStyle]::Continuous
$progress.Margin   = [System.Windows.Forms.Padding]::new(0,2,0,0)
$pnlAction.Controls.Add($progress, 0, 1)

$lblProgress          = [System.Windows.Forms.Label]::new()
$lblProgress.Dock     = [System.Windows.Forms.DockStyle]::Fill
$lblProgress.Font     = $fontUI
$lblProgress.ForeColor= $clrMuted
$lblProgress.AutoSize = $false
$pnlAction.Controls.Add($lblProgress, 0, 2)

# ── Card 3: Log ───────────────────────────────────────────────────────────────
$gbLog = Add-Card -Title " Log" -Row 4
$rtbLog             = [System.Windows.Forms.RichTextBox]::new()
$rtbLog.Dock        = [System.Windows.Forms.DockStyle]::Fill
$rtbLog.Font        = $fontMono
$rtbLog.BackColor   = [System.Drawing.Color]::FromArgb(250,250,250)
$rtbLog.ReadOnly    = $true
$rtbLog.BorderStyle = [System.Windows.Forms.BorderStyle]::None
$rtbLog.ScrollBars  = [System.Windows.Forms.RichTextBoxScrollBars]::Vertical
$gbLog.Controls.Add($rtbLog)

# ── Card 4: Results ───────────────────────────────────────────────────────────
$gbResults = Add-Card -Title " Results" -Row 5
$gbResults.Margin = [System.Windows.Forms.Padding]::new(0,0,0,0)
$tlpResults              = [System.Windows.Forms.TableLayoutPanel]::new()
$tlpResults.Dock         = [System.Windows.Forms.DockStyle]::Fill
$tlpResults.ColumnCount  = 1
$tlpResults.RowCount     = 2
$tlpResults.BackColor    = $clrCard
$null = $tlpResults.ColumnStyles.Add(([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100)))
$null = $tlpResults.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Percent, 100)))
$null = $tlpResults.RowStyles.Add(([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Absolute, 36)))
$gbResults.Controls.Add($tlpResults)

$lblResults          = [System.Windows.Forms.Label]::new()
$lblResults.Dock     = [System.Windows.Forms.DockStyle]::Fill
$lblResults.Font     = $fontUI
$lblResults.ForeColor= $clrText
$lblResults.Text     = "(results appear here after conversion)"
$tlpResults.Controls.Add($lblResults, 0, 0)

$btnOpenFolder         = New-FlatButton -Text "Open Folder" -Width 110 -Height 28
$btnOpenFolder.Anchor  = [System.Windows.Forms.AnchorStyles]::Left
$btnOpenFolder.Enabled = $false
$tlpResults.Controls.Add($btnOpenFolder, 0, 1)

# =============================================================================
# Event handlers
# =============================================================================

# Browse VCF
$r1.Button.Add_Click({
    $dlg = [System.Windows.Forms.OpenFileDialog]::new()
    $dlg.Title  = "Select iPhone VCF export"
    $dlg.Filter = "vCard Files (*.vcf)|*.vcf|All Files (*.*)|*.*"
    if ($dlg.ShowDialog($form) -eq 'OK') {
        $txtVCF.Text = $dlg.FileName
    }
})

# Browse output dir
$r2.Button.Add_Click({
    $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
    $dlg.Description  = "Select output directory"
    $dlg.SelectedPath = $txtOutDir.Text
    if ($dlg.ShowDialog($form) -eq 'OK') {
        $txtOutDir.Text = $dlg.SelectedPath
    }
})

# ── Async state ───────────────────────────────────────────────────────────────
$script:convHandle       = $null
$script:lastOutputFolder = ''

$btnOpenFolder.Add_Click({
    if ($script:lastOutputFolder -and (Test-Path $script:lastOutputFolder)) {
        Start-Process explorer.exe $script:lastOutputFolder
    }
})

# Log helper
function Write-Log {
    param([string]$Msg, [System.Drawing.Color]$Color)
    if (-not $Color) { $Color = $clrText }
    $ts = (Get-Date).ToString('HH:mm:ss')
    $rtbLog.SelectionStart  = $rtbLog.TextLength
    $rtbLog.SelectionLength = 0
    $rtbLog.SelectionColor  = $clrMuted
    $rtbLog.AppendText("[$ts] ")
    $rtbLog.SelectionColor  = $Color
    $rtbLog.AppendText("$Msg`n")
    $rtbLog.ScrollToCaret()
}

# ── Convert — starts background runspace; UI stays fully responsive ───────────
$btnConvert.Add_Click({
    if ([string]::IsNullOrWhiteSpace($txtVCF.Text) -or -not (Test-Path $txtVCF.Text)) {
        [System.Windows.Forms.MessageBox]::Show('Please select a valid VCF file.','Validation','OK','Warning') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($txtOutDir.Text) -or -not (Test-Path $txtOutDir.Text)) {
        [System.Windows.Forms.MessageBox]::Show('Please select a valid output directory.','Validation','OK','Warning') | Out-Null
        return
    }

    $btnConvert.Enabled    = $false
    $btnOpenFolder.Enabled = $false
    $progress.Value        = 0
    $lblProgress.Text      = 'Starting...'
    $rtbLog.Clear()
    $lblResults.Text       = ''

    Write-Log "Starting background conversion..." $clrText
    Write-Log "VCF:    $($txtVCF.Text)"   $clrMuted
    Write-Log "OutDir: $($txtOutDir.Text)" $clrMuted

    $script:convHandle = Start-VCFConversion `
        -VCFPath         $txtVCF.Text `
        -OutputDirectory $txtOutDir.Text `
        -IPhoneOnly      ([bool]$chkIPhone.Checked) `
        -ImportToOutlook ([bool]$chkOutlook.Checked)
})

# ── Poll timer — drains log queue and checks for completion every 150 ms ──────
$pollTimer          = [System.Windows.Forms.Timer]::new()
$pollTimer.Interval = 150
$pollTimer.Add_Tick({
    if (-not $script:convHandle) { return }
    $sync = $script:convHandle.SyncHash

    $progress.Value   = [Math]::Min($sync.Percent, 100)
    $lblProgress.Text = $sync.Message

    [string]$logMsg = $null
    while ($sync.LogQueue.TryDequeue([ref]$logMsg)) { Write-Log $logMsg $clrText }

    if (-not $sync.Done) { return }

    # Done — release runspace resources
    Stop-VCFConversion $script:convHandle
    $script:convHandle  = $null
    $btnConvert.Enabled = $true

    if ($sync.Error) {
        Write-Log "ERROR: $($sync.Error)" $clrError
        $lblResults.ForeColor = $clrError
        $lblResults.Text      = "Conversion failed. See log for details."
        return
    }

    $r = $sync.Result
    $script:lastOutputFolder = $r.OutputFolder
    $btnOpenFolder.Enabled   = $true

    Write-Log "Output folder:    $($r.OutputFolder)"     $clrText
    Write-Log "VCF copy:         $(Split-Path $r.VCFCopyPath -Leaf)" $clrText
    Write-Log "Full CSV:         contacts_full.csv ($($r.TotalParsed) contacts)" $clrText
    Write-Log "Dedup CSV:        contacts_deduplicated.csv ($($r.DedupCount) contacts)" $clrText
    Write-Log "Parse time:       $($r.ParseTimeMs) ms" $clrMuted
    if ($r.DuplicatesRemoved -gt 0) {
        Write-Log "Duplicates removed: $($r.DuplicatesRemoved)" $clrMuted
    }
    if ($r.OutlookResult) {
        if ($r.OutlookResult.Error) {
            Write-Log "Outlook import failed: $($r.OutlookResult.Error)" $clrError
        } else {
            Write-Log "Outlook: $($r.OutlookResult.Imported) contact(s) → '$($r.OutlookResult.FolderName)'" $clrSuccess
            @($r.OutlookResult.Errors).Where({ $_ }).ForEach({ Write-Log "  ERROR: $_" $clrError })
        }
    }

    $lblResults.ForeColor = $clrSuccess
    $lblResults.Text = "Done!  $($r.TotalParsed) contacts parsed ($($r.ParseTimeMs) ms).  " +
                       "$($r.DedupCount) in deduplicated CSV.`n" +
                       "3 files written to: $($r.OutputFolder)"
})
$pollTimer.Start()

# ── Drag-drop VCF ─────────────────────────────────────────────────────────────
$form.AllowDrop = $true
$form.Add_DragEnter({
    if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
    }
})
$form.Add_DragDrop({
    $files = $_.Data.GetData([Windows.Forms.DataFormats]::FileDrop)
    $vcf   = @($files).Where({ $_ -match '\.vcf$' }) | Select-Object -First 1
    if ($vcf) { $txtVCF.Text = $vcf }
})

# ── Launch ────────────────────────────────────────────────────────────────────
Write-Log "Ready. Select a .vcf file and click Convert." $clrMuted
[System.Windows.Forms.Application]::Run($form)
