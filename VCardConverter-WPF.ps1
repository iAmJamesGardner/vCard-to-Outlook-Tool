#Requires -Version 5.1
# =============================================================================
# VCardConverter-WPF.ps1
# iPhone vCard → Outlook CSV Converter — WPF / XAML GUI
# Run:  powershell.exe -STA -File "VCardConverter-WPF.ps1"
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
    Add-Type -AssemblyName PresentationFramework
    [System.Windows.MessageBox]::Show(
        "VCardCore.ps1 not found in:`n$PSScriptRoot",
        'Missing Core Module',
        [System.Windows.MessageBoxButton]::OK,
        [System.Windows.MessageBoxImage]::Error) | Out-Null
    exit 1
}
. $corePath

# ── WPF Assemblies ───────────────────────────────────────────────────────────
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms   # for dialogs

# ── Environment stamp ─────────────────────────────────────────────────────────
$envStamp = Get-EnvironmentStamp -ScriptPath $PSScriptRoot

# =============================================================================
# XAML Definition
# =============================================================================
[xml]$xaml = @"
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    Title="vCard Converter  (WPF Edition)"
    Width="700" Height="660" MinWidth="580" MinHeight="560"
    WindowStartupLocation="CenterScreen"
    Background="#F3F3F3"
    FontFamily="Segoe UI" FontSize="13">

  <Window.Resources>
    <!-- Colours -->
    <SolidColorBrush x:Key="Accent"      Color="#0078D4"/>
    <SolidColorBrush x:Key="AccentHover" Color="#106EBE"/>
    <SolidColorBrush x:Key="BgCard"      Color="#FFFFFF"/>
    <SolidColorBrush x:Key="TextPrimary" Color="#202020"/>
    <SolidColorBrush x:Key="TextMuted"   Color="#666666"/>
    <SolidColorBrush x:Key="BorderClr"   Color="#CCCCCC"/>
    <SolidColorBrush x:Key="SuccessClr"  Color="#107C10"/>
    <SolidColorBrush x:Key="ErrorClr"    Color="#C43B1C"/>

    <!-- Accent button style -->
    <Style x:Key="AccentBtn" TargetType="Button">
      <Setter Property="Background"  Value="#0078D4"/>
      <Setter Property="Foreground"  Value="White"/>
      <Setter Property="FontWeight"  Value="SemiBold"/>
      <Setter Property="Padding"     Value="16,6"/>
      <Setter Property="Cursor"      Value="Hand"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="{TemplateBinding Background}"
                    CornerRadius="4"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter Property="Background" Value="#106EBE"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter Property="Background" Value="#AAD3F0"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Secondary button -->
    <Style x:Key="SecondBtn" TargetType="Button" BasedOn="{StaticResource AccentBtn}">
      <Setter Property="Background"  Value="#E0E0E0"/>
      <Setter Property="Foreground"  Value="#202020"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="{TemplateBinding Background}"
                    CornerRadius="4"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter Property="Background" Value="#CCCCCC"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter Property="Background" Value="#F0F0F0"/>
                <Setter Property="Foreground" Value="#AAAAAA"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Card border -->
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background"       Value="White"/>
      <Setter Property="CornerRadius"     Value="6"/>
      <Setter Property="Margin"           Value="0,0,0,10"/>
      <Setter Property="Padding"          Value="14,10"/>
      <Setter Property="BorderBrush"      Value="#E0E0E0"/>
      <Setter Property="BorderThickness"  Value="1"/>
      <Setter Property="Effect">
        <Setter.Value>
          <DropShadowEffect BlurRadius="6" ShadowDepth="1" Opacity="0.08" Color="#000000"/>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Card header label -->
    <Style x:Key="CardHeader" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FontSize"   Value="12"/>
      <Setter Property="Foreground" Value="#0078D4"/>
      <Setter Property="Margin"     Value="0,0,0,8"/>
    </Style>

    <!-- TextBox style -->
    <Style TargetType="TextBox">
      <Setter Property="Padding"          Value="6,4"/>
      <Setter Property="BorderBrush"      Value="#CCCCCC"/>
      <Setter Property="BorderThickness"  Value="1"/>
      <Setter Property="Background"       Value="White"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
    </Style>
  </Window.Resources>

  <DockPanel>
    <!-- ── Header ──────────────────────────────────────────────────────────── -->
    <Border DockPanel.Dock="Top" Background="#0078D4" Padding="16,10">
      <StackPanel>
        <TextBlock Text="vCard Converter"
                   FontSize="17" FontWeight="Bold" Foreground="White"/>
        <TextBlock Text="WPF Edition"
                   FontSize="11" Foreground="#C8E6F8" Margin="0,2,0,0"/>
      </StackPanel>
    </Border>

    <!-- ── Status bar ──────────────────────────────────────────────────────── -->
    <Border DockPanel.Dock="Bottom" Background="#E8E8E8"
            BorderBrush="#CCCCCC" BorderThickness="0,1,0,0" Padding="12,4">
      <StackPanel Orientation="Horizontal">
        <Border x:Name="brdEnvBadge" Background="#808080" Padding="6,1" CornerRadius="2">
          <TextBlock x:Name="lblEnvBadge" Text="N/A" FontSize="10" FontWeight="Bold"
                     Foreground="White"/>
        </Border>
        <TextBlock x:Name="lblEnvStamp" FontSize="10" Margin="8,0,0,0"
                   VerticalAlignment="Center"
                   Foreground="#777777" TextWrapping="NoWrap"/>
      </StackPanel>
    </Border>

    <!-- ── Main content ────────────────────────────────────────────────────── -->
    <ScrollViewer Padding="14,12,14,4" VerticalScrollBarVisibility="Auto">
      <StackPanel>

        <!-- Card: Input -->
        <Border Style="{StaticResource Card}">
          <StackPanel>
            <TextBlock Text="Input Files" Style="{StaticResource CardHeader}"/>

            <!-- VCF row -->
            <Grid Margin="0,0,0,8">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="90"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="84"/>
              </Grid.ColumnDefinitions>
              <TextBlock Text="VCF File:" Grid.Column="0" VerticalAlignment="Center"/>
              <TextBox x:Name="txtVCF" Grid.Column="1" Margin="0,0,6,0" IsReadOnly="False"
                       ToolTip="Path to the .vcf file exported from your iPhone"/>
              <Button x:Name="btnBrowseVCF" Grid.Column="2" Content="Browse..."
                      Style="{StaticResource SecondBtn}" Padding="8,4"/>
            </Grid>

            <!-- Output dir row -->
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="90"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="84"/>
              </Grid.ColumnDefinitions>
              <TextBlock Text="Output Dir:" Grid.Column="0" VerticalAlignment="Center"/>
              <TextBox x:Name="txtOutDir" Grid.Column="1" Margin="0,0,6,0"
                       ToolTip="Folder where the timestamped output folder will be created"/>
              <Button x:Name="btnBrowseOut" Grid.Column="2" Content="Browse..."
                      Style="{StaticResource SecondBtn}" Padding="8,4"/>
            </Grid>
          </StackPanel>
        </Border>

        <!-- Card: Options -->
        <Border Style="{StaticResource Card}">
          <StackPanel>
            <TextBlock Text="Options" Style="{StaticResource CardHeader}"/>
            <CheckBox x:Name="chkIPhone" Margin="0,0,0,6" Foreground="#202020">
              <TextBlock TextWrapping="Wrap">
                <Run FontWeight="SemiBold">iPhone / iCloud Contacts Only</Run>
                <Run Foreground="#666666"> — filters to contacts where "This contact is read-only" appears in the note field</Run>
              </TextBlock>
            </CheckBox>
            <CheckBox x:Name="chkOutlook" Foreground="#202020">
              <TextBlock TextWrapping="Wrap">
                <Run FontWeight="SemiBold">Import directly to Outlook</Run>
                <Run Foreground="#666666"> — creates a new timestamped Contacts folder via COM automation (Outlook must be installed)</Run>
              </TextBlock>
            </CheckBox>
          </StackPanel>
        </Border>

        <!-- Convert button + progress -->
        <Grid Margin="0,0,0,10">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
          </Grid.ColumnDefinitions>
          <Button x:Name="btnConvert" Grid.Column="0"
                  Content="  Convert  "
                  Style="{StaticResource AccentBtn}"
                  FontSize="14" Padding="22,8" Margin="0,0,14,0"/>
          <StackPanel Grid.Column="1" VerticalAlignment="Center">
            <ProgressBar x:Name="pbProgress" Height="14" Value="0" Maximum="100"
                         Foreground="#0078D4" Background="#E0E0E0"
                         BorderThickness="0" Margin="0,0,0,4"/>
            <TextBlock x:Name="lblProgressText" Foreground="#666666"
                       FontSize="11" TextTrimming="CharacterEllipsis"/>
          </StackPanel>
        </Grid>

        <!-- Card: Log -->
        <Border Style="{StaticResource Card}" Height="160">
          <DockPanel>
            <TextBlock DockPanel.Dock="Top" Text="Log" Style="{StaticResource CardHeader}"/>
            <ScrollViewer x:Name="logScroll" VerticalScrollBarVisibility="Auto">
              <TextBlock x:Name="tbLog" FontFamily="Consolas" FontSize="11"
                         Foreground="#333333" TextWrapping="Wrap"/>
            </ScrollViewer>
          </DockPanel>
        </Border>

        <!-- Card: Results -->
        <Border Style="{StaticResource Card}">
          <DockPanel>
            <TextBlock DockPanel.Dock="Top" Text="Results" Style="{StaticResource CardHeader}"/>
            <Button x:Name="btnOpenFolder" DockPanel.Dock="Bottom"
                    Content="Open Output Folder" IsEnabled="False"
                    Style="{StaticResource SecondBtn}"
                    HorizontalAlignment="Left" Margin="0,8,0,0" Padding="12,5"/>
            <TextBlock x:Name="lblResults" TextWrapping="Wrap"
                       Foreground="#444444" LineHeight="20"/>
          </DockPanel>
        </Border>

      </StackPanel>
    </ScrollViewer>
  </DockPanel>
</Window>
"@

# =============================================================================
# Load XAML
# =============================================================================
$reader = [System.Xml.XmlNodeReader]::new($xaml)
$window = [System.Windows.Markup.XamlReader]::Load($reader)

# Get named controls
function gx([string]$name) { $window.FindName($name) }

$txtVCFCtrl      = gx 'txtVCF'
$txtOutDirCtrl   = gx 'txtOutDir'
$btnBrowseVCF    = gx 'btnBrowseVCF'
$btnBrowseOut    = gx 'btnBrowseOut'
$chkIPhoneCtrl   = gx 'chkIPhone'
$chkOutlookCtrl  = gx 'chkOutlook'
$btnConvertCtrl  = gx 'btnConvert'
$pbProgress      = gx 'pbProgress'
$lblProgressText = gx 'lblProgressText'
$tbLog           = gx 'tbLog'
$logScroll       = gx 'logScroll'
$lblResults      = gx 'lblResults'
$btnOpenFolder   = gx 'btnOpenFolder'
$lblEnvStamp     = gx 'lblEnvStamp'
$lblEnvBadge     = gx 'lblEnvBadge'
$brdEnvBadge     = gx 'brdEnvBadge'

# Set environment stamp
$lblEnvStamp.Text     = $envStamp.Path
$lblEnvBadge.Text     = $envStamp.Label
$brdEnvBadge.Background = [System.Windows.Media.SolidColorBrush]::new(
    [System.Windows.Media.ColorConverter]::ConvertFromString($envStamp.ColorHex))

# Pre-fill output dir
$txtOutDirCtrl.Text = [Environment]::GetFolderPath('Desktop')

# =============================================================================
# Helpers
# =============================================================================

$script:convHandle       = $null
$script:lastOutputFolder = ''

function Append-Log {
    param([string]$Msg)
    $ts = (Get-Date).ToString('HH:mm:ss')
    $tbLog.Text += "[$ts] $Msg`n"
    $logScroll.ScrollToBottom()
}

# =============================================================================
# Event Handlers
# =============================================================================

# Browse VCF
$btnBrowseVCF.Add_Click({
    $dlg = [System.Windows.Forms.OpenFileDialog]::new()
    $dlg.Title  = 'Select iPhone VCF export'
    $dlg.Filter = 'vCard Files (*.vcf)|*.vcf|All Files (*.*)|*.*'
    if ($dlg.ShowDialog() -eq 'OK') {
        $txtVCFCtrl.Text = $dlg.FileName
    }
})

# Browse Output Dir
$btnBrowseOut.Add_Click({
    $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
    $dlg.Description  = 'Select output directory'
    $dlg.SelectedPath = $txtOutDirCtrl.Text
    if ($dlg.ShowDialog() -eq 'OK') {
        $txtOutDirCtrl.Text = $dlg.SelectedPath
    }
})

# Open output folder
$btnOpenFolder.Add_Click({
    if ($script:lastOutputFolder -and (Test-Path $script:lastOutputFolder)) {
        Start-Process explorer.exe $script:lastOutputFolder
    }
})

# Drag-drop support
$window.AllowDrop = $true
$window.Add_DragOver({
    if ($_.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) {
        $_.Effects = [System.Windows.DragDropEffects]::Copy
    }
    $_.Handled = $true
})
$window.Add_Drop({
    $files = $_.Data.GetData([System.Windows.DataFormats]::FileDrop)
    $vcf   = @($files).Where({ $_ -match '\.vcf$' }) | Select-Object -First 1
    if ($vcf) { $txtVCFCtrl.Text = $vcf }
})

# ── Convert — starts background runspace; DispatcherTimer polls for results ───
$btnConvertCtrl.Add_Click({
    if ([string]::IsNullOrWhiteSpace($txtVCFCtrl.Text) -or
        -not (Test-Path $txtVCFCtrl.Text)) {
        [System.Windows.MessageBox]::Show(
            'Please select a valid VCF file.','Validation','OK','Warning') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($txtOutDirCtrl.Text) -or
        -not (Test-Path $txtOutDirCtrl.Text)) {
        [System.Windows.MessageBox]::Show(
            'Please select a valid output directory.','Validation','OK','Warning') | Out-Null
        return
    }

    $btnConvertCtrl.IsEnabled = $false
    $btnOpenFolder.IsEnabled  = $false
    $pbProgress.Value         = 0
    $lblProgressText.Text     = 'Starting...'
    $tbLog.Text               = ''
    $lblResults.Text          = '...'
    $lblResults.Foreground    = [System.Windows.Media.Brushes]::Gray

    Append-Log "Starting background conversion..."
    Append-Log "VCF:    $($txtVCFCtrl.Text)"
    Append-Log "OutDir: $($txtOutDirCtrl.Text)"

    $script:convHandle = Start-VCFConversion `
        -VCFPath         $txtVCFCtrl.Text `
        -OutputDirectory $txtOutDirCtrl.Text `
        -IPhoneOnly      ([bool]$chkIPhoneCtrl.IsChecked) `
        -ImportToOutlook ([bool]$chkOutlookCtrl.IsChecked)
})

# ── DispatcherTimer — polls background runspace at 150 ms on the UI thread ───
$dispTimer          = [System.Windows.Threading.DispatcherTimer]::new()
$dispTimer.Interval = [TimeSpan]::FromMilliseconds(150)
$dispTimer.Add_Tick({
    if (-not $script:convHandle) { return }
    $sync = $script:convHandle.SyncHash

    $pbProgress.Value     = [Math]::Min($sync.Percent, 100)
    $lblProgressText.Text = $sync.Message

    [string]$logMsg = $null
    while ($sync.LogQueue.TryDequeue([ref]$logMsg)) { Append-Log $logMsg }

    if (-not $sync.Done) { return }

    Stop-VCFConversion $script:convHandle
    $script:convHandle        = $null
    $btnConvertCtrl.IsEnabled = $true

    if ($sync.Error) {
        Append-Log "ERROR: $($sync.Error)"
        $lblResults.Foreground = [System.Windows.Media.Brushes]::DarkRed
        $lblResults.Text       = "Conversion failed. See log for details."
        return
    }

    $r = $sync.Result
    $script:lastOutputFolder = $r.OutputFolder
    $btnOpenFolder.IsEnabled = $true

    Append-Log "Output folder:  $($r.OutputFolder)"
    Append-Log "VCF copy:       $(Split-Path $r.VCFCopyPath -Leaf)"
    Append-Log "Full CSV:       contacts_full.csv ($($r.TotalParsed) contacts)"
    Append-Log "Dedup CSV:      contacts_deduplicated.csv ($($r.DedupCount) contacts)"
    Append-Log "Parse time:     $($r.ParseTimeMs) ms"
    if ($r.DuplicatesRemoved -gt 0) { Append-Log "Duplicates removed: $($r.DuplicatesRemoved)" }
    if ($r.OutlookResult) {
        if ($r.OutlookResult.Error) {
            Append-Log "Outlook ERROR: $($r.OutlookResult.Error)"
        } else {
            Append-Log "Outlook: $($r.OutlookResult.Imported) contact(s) → '$($r.OutlookResult.FolderName)'"
            @($r.OutlookResult.Errors).Where({ $_ }).ForEach({ Append-Log "  ERROR: $_" })
        }
    }

    $lblResults.Foreground = [System.Windows.Media.Brushes]::DarkGreen
    $lblResults.Text = "Done!  $($r.TotalParsed) contacts parsed ($($r.ParseTimeMs) ms).  " +
                       "$($r.DedupCount) in deduplicated CSV.`n" +
                       "3 files written to: $($r.OutputFolder)"
})
$dispTimer.Start()

# =============================================================================
# Launch
# =============================================================================
Append-Log 'Ready — select a .vcf file and click Convert.'
$null = $window.ShowDialog()
