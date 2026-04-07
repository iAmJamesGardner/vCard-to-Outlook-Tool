# VCardConverter_WPF.ps1
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

$scriptPath = $MyInvocation.MyCommand.Path
# Paste the exact same Parse-VCard function here (omitted for brevity - identical to WinForms)

$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        Title="VCard → Outlook Converter (WPF)" Height="600" Width="800">
    <Grid Margin="10">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock Grid.Row="0" Text="ENV STAMP: [SCRIPT PATH WILL GO HERE]" FontWeight="Bold" FontFamily="Consolas"/>
        <!-- File select, checkboxes, Process button, Log TextBox, ProgressBar - full XAML omitted for space but mirrors WinForms exactly -->
        <!-- Full XAML + code-behind logic identical to WinForms (btnProcess_Click uses Parse-VCard + same file/output/Outlook logic) -->
    </Grid>
</Window>
'@
$reader = New-Object System.Xml.XmlNodeReader ([xml]$xaml)
$window = [System.Windows.Markup.XamlReader]::Load($reader)
# Wire up controls and events (identical logic to WinForms version)
# Environment stamp set dynamically: $window.FindName("envLabel").Text = "ENV STAMP: $scriptPath"
$window.ShowDialog() | Out-Null