<#
.SYNOPSIS
    Main window of Maintenance Window Manager, a tool that audits and edits Configuration Manager maintenance windows.

.DESCRIPTION
    Sidebar navigation across three views (Windows, Coverage, Templates),
    inline action bar (Refresh, filter, status filter, exports), modal
    dialogs for Options, New / Edit Window, Apply Template, and Template
    Editor. Schedule editor is inline inside the window dialogs and
    supports One-time / Daily / Weekly / MonthlyByDate / MonthlyByWeekday
    / Patch Tuesday recurrence with a live next-5-occurrences preview.

    Requirements:
      - PowerShell 5.1
      - .NET Framework 4.7.2+
      - MahApps.Metro DLLs in .\Lib\
      - MaintWindowMgrCommon module under .\Module\
      - ConfigurationManager console (Get-CMDeviceCollection, Get-CMMaintenanceWindow, and so on)

.NOTES
    ScriptName : start-maintenancewindowmgr.ps1
    Version    : 2026.12.24.0036
    Updated    : 2026-11-06
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification='Per feedback_ps_wpf_handler_rules.md and PS51-WPF-001..003: flat-.ps1 GetNewClosure strips $script: scope. $global: survives closure scope-strip and keeps shared mutable state reachable from closure-captured handlers.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification='WPF event handler scriptblocks bind positional sender/args ($s, $e). The sender is required to fulfill the signature even when the handler body does not read it.')]
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

# =============================================================================
# Startup transcript.
# =============================================================================
$__txDir = Join-Path $PSScriptRoot 'Logs'
try {
    if (-not (Test-Path -LiteralPath $__txDir)) { New-Item -ItemType Directory -Path $__txDir -Force | Out-Null }
    $__tx = Join-Path $__txDir ('MWM-startup-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Start-Transcript -LiteralPath $__tx -Force | Out-Null
} catch { $null = $_ }

# =============================================================================
# STA guard. WPF requires STA. PS51-WPF-009.
# =============================================================================
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $psExe = (Get-Process -Id $PID).Path
    if (-not (Get-Command -Name Get-SuiteStaRelaunchArgument -ErrorAction SilentlyContinue)) {
        Import-Module (Join-Path $PSScriptRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
    }
    $fwd   = Get-SuiteStaRelaunchArgument -ScriptPath $PSCommandPath -BoundParameter $PSBoundParameters
    Start-Process -FilePath $psExe -ArgumentList $fwd | Out-Null
    try { Stop-Transcript | Out-Null } catch { $null = $_ }
    exit 0
}

# =============================================================================
# Assemblies.
# =============================================================================
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$libDir = Join-Path $PSScriptRoot 'Lib'
if (-not (Test-Path -LiteralPath $libDir)) {
    throw "Lib/ directory not found at: $libDir. Re-extract the release zip."
}

Get-ChildItem -LiteralPath $libDir -File -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue

[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'Microsoft.Xaml.Behaviors.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'ControlzEx.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $libDir 'MahApps.Metro.dll'))

# =============================================================================
# Module import.
# =============================================================================
$__modulePath = Join-Path $PSScriptRoot 'Module\MaintWindowMgrCommon.psd1'
if (-not (Test-Path -LiteralPath $__modulePath)) {
    throw "Shared module not found at: $__modulePath"
}
Import-Module -Name $__modulePath -Force -DisableNameChecking
if (-not (Get-Command Initialize-Logging -ErrorAction SilentlyContinue)) {
    throw "MaintWindowMgrCommon imported but Initialize-Logging is not exported."
}

# =============================================================================
# Preferences.
# =============================================================================
$global:PrefsPath = Join-Path $PSScriptRoot 'MaintWindowMgr.prefs.json'

# The site is chosen in the suite launcher. With a site, the first start copies the old site data into
# sites\<SITE>\tools\maintenance-window-manager (old files stay). With no site the tool keeps its old paths.
$script:Site = Resolve-SuiteToolSite -Tool 'maintenance-window-manager' -ToolRoot $PSScriptRoot -LegacyPrefsPath $global:PrefsPath

function Get-MwmPreferences {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Returns the full preferences hashtable by design.')]
    param()
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    # With a site, SiteCode and SMSProvider come from the prefs of the site. The other keys stay in the old file.
    return Read-SuiteToolPrefs -Path $global:PrefsPath -Site $site -SiteKeys @('SiteCode', 'SMSProvider') -Defaults @{
        DarkMode    = $true
        SiteCode    = ''
        SMSProvider = ''
    }
}

function Save-MwmPreferences {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Writes the full preferences hashtable by design.')]
    param([Parameter(Mandatory)][hashtable]$Prefs)
    $site = if ($script:Site) { $script:Site } else { [pscustomobject]@{ Active = $false } }
    if (-not (Save-SuiteToolPrefs -Path $global:PrefsPath -Settings $Prefs -Site $site -SiteKeys @('SiteCode', 'SMSProvider'))) { try { Write-Log 'The settings were not saved completely. The next save tries again.' -Level WARN -Quiet } catch { $null = $_ } }
}

$global:Prefs = Get-MwmPreferences

# The suite launcher hands its site code and provider to each tool it starts. With a site, the site decides and
# these two variables are ignored here. With no site, a value saved in this tool wins and the variable fills an empty one.
if (-not $script:Site.Active) {
    if (-not $global:Prefs.SiteCode    -and $env:SUITE_CM_SITECODE) { $global:Prefs.SiteCode    = [string]$env:SUITE_CM_SITECODE }
    if (-not $global:Prefs.SMSProvider -and $env:SUITE_CM_PROVIDER) { $global:Prefs.SMSProvider = [string]$env:SUITE_CM_PROVIDER }
}

# =============================================================================
# Tool log.
# =============================================================================
$script:ToolLogPath = Join-Path $__txDir ('MWM-{0}.log' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
Initialize-Logging -LogPath $script:ToolLogPath
if ($script:Site.Active) { Write-Log ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
elseif ($script:Site.Reason -and $script:Site.Reason -notlike 'No site is chosen*') { Write-Log ('No site data folder: {0}' -f $script:Site.Reason) }

# =============================================================================
# Load XAML and resolve named elements.
# =============================================================================
$xamlPath = Join-Path $PSScriptRoot 'MainWindow.xaml'
[xml]$xaml = Get-Content -LiteralPath $xamlPath -Raw
$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [System.Windows.Markup.XamlReader]::Load($reader)

# The button, item and dialog styles live once, in MainWindow.xaml. Each dialog takes them here:
# the marker below sits in the Resources of the dialog XAML and is replaced by the shared styles.
$script:SharedStyleMarker = '<!--SHARED_STYLES-->'
function Get-SharedStyleXaml {
    $keys = 'ThemedButtonTemplate', 'ThemedButtonStyle', 'DialogAccentButton', 'DialogButton'
    $nodes = @($xaml.SelectNodes("//*[local-name()='ResourceDictionary']/*[local-name()='ControlTemplate' or local-name()='Style']") | Where-Object {
            $key = $_.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml')
            ($key -in $keys) -or (-not $key -and $_.GetAttribute('TargetType') -in 'ComboBoxItem', 'ListBoxItem')
        })
    return (($nodes | ForEach-Object { $_.OuterXml }) -join [Environment]::NewLine)
}

$txtAppTitle        = $window.FindName('txtAppTitle')
$txtVersion         = $window.FindName('txtVersion')
# Installed version: the script header is the single source of truth for the
# sidebar label and the About panel.
$script:AppVersion = '0.0.0'
foreach ($headerLine in (Get-Content -LiteralPath $PSCommandPath -TotalCount 80)) {
    if ($headerLine -match '^\s*Version\s*:\s*([0-9][0-9\.]*[0-9])\s*$') { $script:AppVersion = $Matches[1]; break }
}
if ($txtVersion) { $txtVersion.Text = 'v' + $script:AppVersion }
$txtThemeLabel      = $window.FindName('txtThemeLabel')
$toggleTheme        = $window.FindName('toggleTheme')

$btnViewWindows   = $window.FindName('btnViewWindows')
$btnViewCoverage  = $window.FindName('btnViewCoverage')
$btnViewTemplates = $window.FindName('btnViewTemplates')
$btnOptions       = $window.FindName('btnOptions')

$txtModuleTitle    = $window.FindName('txtModuleTitle')
$txtModuleSubtitle = $window.FindName('txtModuleSubtitle')

$btnRefresh      = $window.FindName('btnRefresh')
$txtFilter       = $window.FindName('txtFilter')
$cboStatusFilter = $window.FindName('cboStatusFilter')
$btnExportCsv    = $window.FindName('btnExportCsv')
$btnExportHtml   = $window.FindName('btnExportHtml')

$viewWindows   = $window.FindName('viewWindows')
$viewCoverage  = $window.FindName('viewCoverage')
$viewTemplates = $window.FindName('viewTemplates')

$gridWindows         = $window.FindName('gridWindows')
$txtWindowProperties = $window.FindName('txtWindowProperties')
$txtNextOccurrences  = $window.FindName('txtNextOccurrences')

$btnNewWindow     = $window.FindName('btnNewWindow')
$btnEditWindow    = $window.FindName('btnEditWindow')
$btnToggleEnabled = $window.FindName('btnToggleEnabled')
$btnRemoveWindow  = $window.FindName('btnRemoveWindow')

$gridCoverage         = $window.FindName('gridCoverage')
$btnApplyTemplateBulk = $window.FindName('btnApplyTemplateBulk')

$gridTemplates                = $window.FindName('gridTemplates')
$txtTemplateDescription       = $window.FindName('txtTemplateDescription')
$txtTemplateScheduleSummary   = $window.FindName('txtTemplateScheduleSummary')
$btnNewTemplate     = $window.FindName('btnNewTemplate')
$btnEditTemplate    = $window.FindName('btnEditTemplate')
$btnDeleteTemplate  = $window.FindName('btnDeleteTemplate')
$btnApplyTemplateOne = $window.FindName('btnApplyTemplateOne')

$progressOverlay  = $window.FindName('progressOverlay')
$btnCancelWork     = $window.FindName('btnCancelWork')
$txtProgressTitle = $window.FindName('txtProgressTitle')
$txtProgressStep  = $window.FindName('txtProgressStep')

$lblLogOutput = $window.FindName('lblLogOutput')
$txtLog       = $window.FindName('txtLog')
$txtStatus    = $window.FindName('txtStatus')

$null = $txtAppTitle, $txtVersion

# =============================================================================
# Helpers: log drawer + status bar.
# =============================================================================
function Add-LogLine {
    param([Parameter(Mandatory)][string]$Message)
    $ts = (Get-Date).ToString('HH:mm:ss')
    $line = '{0}  {1}' -f $ts, $Message
    if ([string]::IsNullOrWhiteSpace($txtLog.Text)) {
        $txtLog.Text = $line
    } else {
        $txtLog.AppendText([Environment]::NewLine + $line)
    }
    $txtLog.ScrollToEnd()
}

function Set-StatusText {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only.')]
    param([Parameter(Mandatory)][string]$Text)
    $txtStatus.Text = $Text
}

function Sync-FooterSite {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only.')]
    param()
    try { Update-SuiteFooter -Window $window -SiteCode ([string]$global:Prefs.SiteCode) -SiteServer ([string]$global:Prefs.SMSProvider) }
    catch { Write-Log ('Footer: {0}' -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine 'The footer failed. The log file has the details.' }
}

# =============================================================================
# Title-bar drag fallback (PS51-WPF-033): SuiteCommon owns the hook.
# =============================================================================
Install-TitleBarDragFallback -Window $window

# =============================================================================
# Theme setup (palette, sidebar, title bar, dialogs: SuiteCommon).
# =============================================================================
[void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')

$script:ViewButtons = @(
    @{ Name = 'Windows';   Button = $btnViewWindows   },
    @{ Name = 'Coverage';  Button = $btnViewCoverage  },
    @{ Name = 'Templates'; Button = $btnViewTemplates }
)
$script:ActiveView = 'Windows'

# Every button that is not a sidebar button takes the shared button theme (SuiteCommon Set-ButtonTheme).
$script:WorkflowButtons = @($btnRefresh, $btnCancelWork, $btnExportCsv, $btnExportHtml, $btnNewWindow, $btnEditWindow, $btnToggleEnabled, $btnRemoveWindow,
    $btnApplyTemplateBulk, $btnNewTemplate, $btnEditTemplate, $btnDeleteTemplate, $btnApplyTemplateOne)

Initialize-SuiteTheme -Window $window `
    -IsDarkGetter { [bool]$global:Prefs['DarkMode'] } `
    -ActiveViewGetter { $script:ActiveView } `
    -ViewButtons $script:ViewButtons `
    -OptionsButton $btnOptions `
    -LogLabel $lblLogOutput `
    -WorkflowButtons $script:WorkflowButtons `
    -OptionsButtons @()

$__startIsDark = [bool]$global:Prefs['DarkMode']
$toggleTheme.IsOn = $__startIsDark
$txtThemeLabel.Text = if ($__startIsDark) { 'Dark Theme' } else { 'Light Theme' }
Update-SidebarButtonTheme
Set-ButtonTheme

$toggleTheme.Add_Toggled({
    $isDark = [bool]$toggleTheme.IsOn
    if ($isDark) {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Dark.Steel')
        $txtThemeLabel.Text = 'Dark Theme'
    } else {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue')
        $txtThemeLabel.Text = 'Light Theme'
    }
    $global:Prefs['DarkMode'] = $isDark
    Save-MwmPreferences -Prefs $global:Prefs
    Update-SidebarButtonTheme
    Set-ButtonTheme
    Update-TitleBarBrushes
    Add-LogLine ('Theme: {0}' -f $(if ($isDark) { 'dark' } else { 'light' }))
})

# =============================================================================
# View switching.
# =============================================================================
$script:ViewMeta = @{
    'Windows'   = @{ Title = 'Windows';   Subtitle = 'All maintenance windows of all device collections.' }
    'Coverage'  = @{ Title = 'Coverage';  Subtitle = 'Device collections with and without maintenance windows. Select several rows for a bulk apply.' }
    'Templates' = @{ Title = 'Templates'; Subtitle = 'Saved schedule templates. Apply one to a device collection, or apply it to several on the Coverage view.' }
}

function Set-ActiveView {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates in-window Visibility + header text only.')]
    param([Parameter(Mandatory)][ValidateSet('Windows','Coverage','Templates')][string]$View)

    $script:ActiveView = $View

    $viewWindows.Visibility   = if ($View -eq 'Windows')   { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $viewCoverage.Visibility  = if ($View -eq 'Coverage')  { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $viewTemplates.Visibility = if ($View -eq 'Templates') { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }

    $meta = $script:ViewMeta[$View]
    if ($meta) {
        $txtModuleTitle.Text    = $meta.Title
        $txtModuleSubtitle.Text = $meta.Subtitle
    }

    Update-SidebarButtonTheme
    Update-ActionBarVisibility
    Update-Filter
    Update-StatusBarSummary
}

$btnViewWindows.Add_Click({   Set-ActiveView -View 'Windows'   })
$btnViewCoverage.Add_Click({  Set-ActiveView -View 'Coverage'  })
$btnViewTemplates.Add_Click({ Set-ActiveView -View 'Templates' })

# =============================================================================
# Crash handlers (PS51-WPF-010, PS51-WPF-011, PS51-WPF-025).
# =============================================================================
$global:__crashLog = Join-Path $__txDir ('MWM-crash-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))

$global:__writeCrash = {
    param($Source, $Exception)
    try {
        $lines = @()
        $lines += ('=== ' + $Source + ' @ ' + (Get-Date -Format 'o') + ' ===')
        $lines += ('Type   : ' + $Exception.GetType().FullName)
        $lines += ('Message: ' + $Exception.Message)
        $lines += ('Stack  :')
        $lines += ([string]$Exception.StackTrace).Split([Environment]::NewLine)
        $inner = $Exception.InnerException
        $depth = 1
        while ($inner) {
            $lines += ('--- InnerException depth ' + $depth + ' ---')
            $lines += ('Type   : ' + $inner.GetType().FullName)
            $lines += ('Message: ' + $inner.Message)
            $inner = $inner.InnerException
            $depth++
        }
        [System.IO.File]::AppendAllText($global:__crashLog, (($lines -join [Environment]::NewLine) + [Environment]::NewLine))
    } catch { $null = $_ }
}

$window.Dispatcher.Add_UnhandledException({ param($s, $e) & $global:__writeCrash 'DispatcherUnhandledException' $e.Exception; $e.Handled = $false })
[AppDomain]::CurrentDomain.Add_UnhandledException({ param($s, $e) & $global:__writeCrash 'AppDomainUnhandledException' ([Exception]$e.ExceptionObject) })

# =============================================================================
# State.
# =============================================================================
$script:AllWindows         = @()
$script:RawWindows         = @()
$script:Collections        = @()
$script:CoverageRows       = @()
$script:Templates          = @()
$script:LastRefreshTime    = $null
$script:IsConnectedFromBg  = $false

# =============================================================================
# Glyph helpers.
# =============================================================================
function Get-WindowStatusGlyph {
    param($Window)
    if (-not $Window) { return '' }
    if (-not $Window.IsEnabled) { return [char]0x22EF }
    return [char]0x2713
}

function Get-CoverageGlyph {
    param($Row)
    if (-not $Row) { return '' }
    if ([int]$Row.WindowCount -eq 0) { return [char]0x26A0 }
    return [char]0x2713
}

# =============================================================================
# Grid rows. The grids bind to these properties (MainWindow.xaml); Grid.Rows.Tests.ps1 checks both sides.
# =============================================================================
function ConvertTo-WindowGridRows {
    param([AllowNull()][AllowEmptyCollection()]$Windows)
    @(@($Windows) | Where-Object { $_ } | ForEach-Object {
        $_ | Add-Member -MemberType NoteProperty -Name StatusGlyph -Value (Get-WindowStatusGlyph -Window $_) -Force -PassThru |
             Add-Member -MemberType NoteProperty -Name Raw         -Value $_                                 -Force -PassThru
    })
}

function ConvertTo-CoverageGridRows {
    param([AllowNull()][AllowEmptyCollection()]$Collections, [AllowNull()][AllowEmptyCollection()]$Windows)
    $windowCountByColl = @{}
    foreach ($w in @($Windows)) {
        $collId = [string]$w.CollectionID
        if (-not $windowCountByColl.ContainsKey($collId)) { $windowCountByColl[$collId] = 0 }
        $windowCountByColl[$collId] += 1
    }
    @(@($Collections) | Where-Object { $_ } | ForEach-Object {
        $collId = [string]$_.CollectionID
        $cnt    = if ($windowCountByColl.ContainsKey($collId)) { [int]$windowCountByColl[$collId] } else { 0 }
        [PSCustomObject]@{
            CoverageGlyph = Get-CoverageGlyph -Row @{ WindowCount = $cnt }
            Name          = $_.Name
            CollectionID  = $_.CollectionID
            MemberCount   = $_.MemberCount
            WindowCount   = $cnt
            IsBuiltIn     = $_.IsBuiltIn
        }
    })
}

function ConvertTo-TemplateGridRows {
    param([AllowNull()][AllowEmptyCollection()]$Templates)
    @(@($Templates) | Where-Object { $_ } | ForEach-Object {
        $durDisplay = '{0}h {1}m' -f [int]$_.DurationHours, [int]$_.DurationMinutes
        $_ | Add-Member -MemberType NoteProperty -Name DurationDisplay -Value $durDisplay -Force -PassThru
    })
}

# The entries of the filter list of each view, in Title Case. Update-Filter switches on this text.
$script:WindowsFilterItems  = @('All', 'Enabled Only', 'Disabled Only', 'Software Updates Only', 'Task Sequences Only')
$script:CoverageFilterItems = @('All', 'Without Windows', 'With Windows', 'Custom Only', 'Built-in Only')

# =============================================================================
# Action bar visibility + status bar summary.
# =============================================================================
function Update-ActionBarVisibility {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Toggles in-window Visibility only.')]
    param()
    switch ($script:ActiveView) {
        'Windows' {
            $cboStatusFilter.Visibility = [System.Windows.Visibility]::Visible
            $btnExportCsv.Visibility    = [System.Windows.Visibility]::Visible
            $btnExportHtml.Visibility   = [System.Windows.Visibility]::Visible
            $txtFilter.Visibility       = [System.Windows.Visibility]::Visible
            $btnRefresh.Content         = 'Refresh'
            $txtFilter.Tag              = 'Filter by collection or window name...'
            $cboStatusFilter.Items.Clear()
            foreach ($it in $script:WindowsFilterItems) {
                $cboItem = New-Object System.Windows.Controls.ComboBoxItem
                $cboItem.Content = $it
                if ($it -eq 'All') { $cboItem.IsSelected = $true }
                [void]$cboStatusFilter.Items.Add($cboItem)
            }
        }
        'Coverage' {
            $cboStatusFilter.Visibility = [System.Windows.Visibility]::Visible
            $btnExportCsv.Visibility    = [System.Windows.Visibility]::Visible
            $btnExportHtml.Visibility   = [System.Windows.Visibility]::Visible
            $txtFilter.Visibility       = [System.Windows.Visibility]::Visible
            $btnRefresh.Content         = 'Refresh'
            $txtFilter.Tag              = 'Filter by collection name or ID...'
            $cboStatusFilter.Items.Clear()
            foreach ($it in $script:CoverageFilterItems) {
                $cboItem = New-Object System.Windows.Controls.ComboBoxItem
                $cboItem.Content = $it
                if ($it -eq 'All') { $cboItem.IsSelected = $true }
                [void]$cboStatusFilter.Items.Add($cboItem)
            }
        }
        'Templates' {
            $cboStatusFilter.Visibility = [System.Windows.Visibility]::Collapsed
            $btnExportCsv.Visibility    = [System.Windows.Visibility]::Collapsed
            $btnExportHtml.Visibility   = [System.Windows.Visibility]::Collapsed
            $txtFilter.Visibility       = [System.Windows.Visibility]::Visible
            $btnRefresh.Content         = 'Reload Templates'
            $txtFilter.Tag              = 'Filter by template name...'
        }
    }
    if ($txtFilter.Visibility -eq [System.Windows.Visibility]::Visible) {
        [MahApps.Metro.Controls.TextBoxHelper]::SetWatermark($txtFilter, [string]$txtFilter.Tag)
    }
}

function Update-StatusBarSummary {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates an in-window TextBlock only.')]
    param()
    $parts = @()
    if ($script:IsConnectedFromBg -and $global:Prefs.SiteCode) {
        $parts += "Connected to $($global:Prefs.SiteCode)"
    } elseif (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) {
        $parts += 'Open Options to configure site code and SMS Provider'
    } else {
        $parts += 'Ready. Select Refresh.'
    }
    if (@($script:Collections).Count -gt 0) { $parts += ('{0} collections' -f @($script:Collections).Count) }
    if (@($script:RawWindows).Count -gt 0)  { $parts += ('{0} windows'     -f @($script:RawWindows).Count) }
    if (@($script:Templates).Count -gt 0)   { $parts += ('{0} templates'   -f @($script:Templates).Count) }
    if ($script:LastRefreshTime) {
        $parts += ('last refresh {0}' -f $script:LastRefreshTime.ToString('HH:mm:ss'))
    }
    Set-StatusText ($parts -join '   |   ')
}

# =============================================================================
# Filter + detail panel wiring.
# =============================================================================
function Get-StatusFilterValue {
    if (-not $cboStatusFilter.SelectedItem) { return 'All' }
    $item = $cboStatusFilter.SelectedItem
    if ($item -is [System.Windows.Controls.ComboBoxItem]) { return [string]$item.Content }
    return [string]$item
}

function Update-Filter {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Recomputes ItemsSource on the active grid only.')]
    param()
    $needle = ([string]$txtFilter.Text).Trim().ToLowerInvariant()
    $statusFilter = Get-StatusFilterValue

    switch ($script:ActiveView) {
        'Windows' {
            $rows = $script:AllWindows
            if ($needle) {
                $rows = @($rows | Where-Object {
                    ([string]$_.CollectionName).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.WindowName).ToLowerInvariant().Contains($needle)
                })
            }
            switch ($statusFilter) {
                'Enabled Only'         { $rows = @($rows | Where-Object { $_.IsEnabled }) }
                'Disabled Only'        { $rows = @($rows | Where-Object { -not $_.IsEnabled }) }
                'Software Updates Only' { $rows = @($rows | Where-Object { $_.Type -like '*Software Updates*' }) }
                'Task Sequences Only'  { $rows = @($rows | Where-Object { $_.Type -like '*Task Sequences*' }) }
            }
            $gridWindows.ItemsSource = $rows
        }
        'Coverage' {
            $rows = $script:CoverageRows
            if ($needle) {
                $rows = @($rows | Where-Object {
                    ([string]$_.Name).ToLowerInvariant().Contains($needle) -or
                    ([string]$_.CollectionID).ToLowerInvariant().Contains($needle)
                })
            }
            switch ($statusFilter) {
                'Without Windows' { $rows = @($rows | Where-Object { [int]$_.WindowCount -eq 0 }) }
                'With Windows'    { $rows = @($rows | Where-Object { [int]$_.WindowCount -gt 0 }) }
                'Custom Only'     { $rows = @($rows | Where-Object { -not $_.IsBuiltIn }) }
                'Built-in Only'   { $rows = @($rows | Where-Object {       $_.IsBuiltIn }) }
            }
            $gridCoverage.ItemsSource = $rows
        }
        'Templates' {
            $rows = $script:Templates
            if ($needle) {
                $rows = @($rows | Where-Object { ([string]$_.Name).ToLowerInvariant().Contains($needle) })
            }
            $gridTemplates.ItemsSource = $rows
        }
    }
}

$txtFilter.Add_TextChanged({ Update-Filter })
$cboStatusFilter.Add_SelectionChanged({ Update-Filter })

$gridWindows.Add_SelectionChanged({
    $row = $gridWindows.SelectedItem
    if (-not $row) {
        $txtWindowProperties.Text = 'Select a maintenance window to see its properties.'
        $txtNextOccurrences.Text  = 'Select a maintenance window to project its next occurrences.'
        return
    }

    $lines = @(
        ('Collection:    {0}  ({1})' -f $row.CollectionName, $row.CollectionID),
        ('Window:        {0}' -f $row.WindowName),
        ('Type:          {0}' -f $row.Type),
        ('Recurrence:    {0}' -f $row.Recurrence),
        ('Schedule:      {0}' -f $row.Schedule),
        ('Duration:      {0}' -f $row.Duration),
        ('Next:          {0}' -f $row.NextOccurrence),
        ('Enabled:       {0}' -f $row.IsEnabled),
        ('UTC:           {0}' -f $row.IsUTC),
        '',
        'Description:',
        $row.Description
    )
    $txtWindowProperties.Text = $lines -join [Environment]::NewLine

    if ($row.PSObject.Properties['Raw'] -and $row.Raw) {
        try {
            $next = @(Get-NextOccurrences -Window $row.Raw -Count 5)
            if (@($next).Count -eq 0) {
                $txtNextOccurrences.Text = '(no future occurrences -- one-time window in the past, or unsupported recurrence type)'
            } else {
                $txtNextOccurrences.Text = (($next | ForEach-Object { $_.ToString('yyyy-MM-dd  ddd  HH:mm') }) -join [Environment]::NewLine)
            }
        } catch {
            Write-Log ('Could not project occurrences: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
            $txtNextOccurrences.Text = 'The next occurrences are not available. The log file has the details.'
        }
    } else {
        $txtNextOccurrences.Text = '(occurrence projection unavailable for this row)'
    }
})

$gridTemplates.Add_SelectionChanged({
    $row = $gridTemplates.SelectedItem
    if (-not $row) {
        $txtTemplateDescription.Text = ''
        $txtTemplateScheduleSummary.Text = ''
        return
    }
    $txtTemplateDescription.Text = [string]$row.Description
    $lines = @(
        ('Recurrence:   {0}' -f $row.RecurrenceType),
        ('Window Type:  {0}' -f $row.WindowType),
        ('Start Time:   {0:00}:{1:00}' -f [int]$row.StartHour, [int]$row.StartMinute),
        ('Duration:     {0}h {1}m' -f [int]$row.DurationHours, [int]$row.DurationMinutes)
    )
    if ($row.RecurrenceType -in @('Weekly','MonthlyByWeekday')) { $lines += ('Day of Week:  {0}' -f $row.DayOfWeek) }
    if ($row.RecurrenceType -eq 'MonthlyByWeekday')             { $lines += ('Week Order:   {0}' -f $row.WeekOrder) }
    if ($row.RecurrenceType -eq 'MonthlyByDate')                { $lines += ('Day of Month: {0}' -f [int]$row.DayOfMonth) }
    if ([int]$row.PatchTuesdayOffset -ge 0)                     { $lines += ('Patch Tuesday Offset: {0} days' -f [int]$row.PatchTuesdayOffset) }
    $lines += ('UTC:          {0}' -f [bool]$row.IsUtc)
    $txtTemplateScheduleSummary.Text = $lines -join [Environment]::NewLine
})

# =============================================================================
# Background runspace for refresh.
# =============================================================================
$script:BgRunspace     = $null
$script:BgPowerShell   = $null
$script:BgInvokeHandle = $null
$script:BgState        = $null
$script:BgTimer        = $null
$script:BgGraveyard    = @()

# =============================================================================
# Site changes off the UI thread (Q-143)
# =============================================================================
# A change to the site runs in a runspace of its own behind the work dialog of SuiteCommon (Invoke-SuiteUiWork). The
# dialog has Cancel. A call that changes the site is never stopped in the middle: when Cancel comes after the call
# started, the call is not stopped. This function does not know the outcome: the caller reports what changed from the
# real result. -ReadOnly work is dropped at once on Cancel.
$script:SiteActionRunspace = $null

function Invoke-SiteAction {
    # Runs one site call in the background and returns what the script block put in State['Result']. A failure and a
    # cancel that stopped the call before it started are thrown, so the caller reports them as before.
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @(),
        [switch]$ReadOnly,
        $Owner = $window
    )
    if (-not $script:SiteActionRunspace -or $script:SiteActionRunspace.RunspaceStateInfo.State -ne 'Opened') {
        $script:SiteActionRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\MaintWindowMgrCommon.psd1') -LogPath $script:ToolLogPath
    }
    $work = Invoke-SuiteUiWork -Owner $Owner -Runspace $script:SiteActionRunspace -Title $Title -Message $Message `
        -ScriptBlock $ScriptBlock -ArgumentList $ArgumentList -ReadOnly:$ReadOnly `
        -SiteCode ([string]$global:Prefs.SiteCode) -SMSProvider ([string]$global:Prefs.SMSProvider)
    if ($work.Abandoned -or $work.State['Cancelled']) {
        $cancelText = if ($work.Abandoned) { 'Cancelled. Nothing was changed.' } else { 'Cancelled before the call to the site. Nothing was changed.' }
        Add-LogLine ('{0}: {1}' -f $Title, $cancelText)
        throw $cancelText
    }
    if ($work.Error) { throw $work.Error }
    if ($work.CancelRequested -and -not $ReadOnly) {
        Add-LogLine ('{0}: Cancel was selected after the call to the site started. The call was not stopped.' -f $Title)
    }
    return $work.Result
}

function Initialize-BgRunspace {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Lazy-init; idempotent.')]
    param()
    if ($script:BgRunspace -and $script:BgRunspace.RunspaceStateInfo.State -eq 'Opened') { return }
    $script:BgRunspace = New-SuiteBgRunspace -ModulePath (Join-Path $PSScriptRoot 'Module\MaintWindowMgrCommon.psd1') -LogPath $script:ToolLogPath
}

function Dispose-BgWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Dispose semantics intentional.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Tears down ephemeral runspace plumbing only.')]
    param()
    $script:BgGraveyard = @(Stop-SuiteBgWork -PowerShell $script:BgPowerShell -Timer $script:BgTimer -Graveyard $script:BgGraveyard)
    $script:BgTimer        = $null
    $script:BgPowerShell   = $null
    $script:BgInvokeHandle = $null
}

# Cancel stops the running load. The cancel flag lets a worker that reads it stop at its next step; the pipeline is stopped
# without blocking the window, and the background runspace is dropped, so that the next load never queues behind a call
# that is stuck on an unresponsive provider.
function Invoke-CancelWork {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Stops ephemeral background work only.')]
    param()
    if (-not $script:BgPowerShell) { return }
    if ($script:BgState) { $script:BgState['Cancel'] = $true }
    Dispose-BgWork
    Close-SuiteBgRunspace -Runspace $script:BgRunspace
    $script:BgRunspace = $null
    $script:BgState = $null
    $script:IsConnectedFromBg = $false
    $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
    $btnRefresh.IsEnabled = $true
    Add-LogLine 'Cancelled. Nothing was changed.'
    Set-StatusText 'Cancelled.'
}$btnCancelWork.Add_Click({ Invoke-CancelWork })

function Invoke-Refresh {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Posts work to the background runspace and arms a DispatcherTimer.')]
    param()

    if ($script:ActiveView -eq 'Templates') {
        Invoke-LoadTemplates
        return
    }

    if (-not $global:Prefs.SiteCode -or -not $global:Prefs.SMSProvider) {
        Add-LogLine 'Refresh: site code and SMS Provider must be set in Options first.'
        Set-StatusText 'Open Options to configure site code and SMS Provider, then refresh.'
        return
    }

    Initialize-BgRunspace
    Dispose-BgWork

    $script:BgState = [hashtable]::Synchronized(@{
        Step     = 'Connecting...'
        Done     = $false
        Result   = $null
        ErrorMsg = $null
        ErrorDetail = $null
        Notes    = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
    })

    $btnRefresh.IsEnabled = $false
    $txtProgressTitle.Text = 'Loading Maintenance Windows'
    $txtProgressStep.Text  = 'Connecting...'
    $progressOverlay.Visibility = [System.Windows.Visibility]::Visible
    Add-LogLine ('Refresh: site={0} provider={1}' -f $global:Prefs.SiteCode, $global:Prefs.SMSProvider)
    Set-StatusText 'Refreshing...'

    $siteCode    = [string]$global:Prefs.SiteCode
    $smsProvider = [string]$global:Prefs.SMSProvider

    $script:BgPowerShell = [powershell]::Create()
    $script:BgPowerShell.Runspace = $script:BgRunspace
    [void]$script:BgPowerShell.AddScript({
        param($SiteCode, $SMSProvider, $State)
        try {
            if (-not (Test-CMConnection)) {
                $State.Step = "Connecting to $SiteCode..."
                $ok = Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider
                if (-not $ok) {
                    $State.ErrorMsg = "Failed to connect to site $SiteCode (provider $SMSProvider)."
                    return
                }
            }

            $State.Step = 'Loading folder hierarchy...'
            $folders   = @()
            $folderMap = @{}
            try {
                $folders   = @(Get-CMCollectionFolderTree -SMSProvider $SMSProvider -SiteCode $SiteCode)
                $folderMap = Get-CMCollectionFolderMap -SMSProvider $SMSProvider -SiteCode $SiteCode
            } catch {
                # Non-fatal: picker degrades to a flat root list when CIM is blocked.
                $folders = @()
                $folderMap = @{}
            }

            $State.Step = 'Loading device collection summary...'
            $collections = @(Get-DeviceCollectionSummary)

            # Annotate each collection with its FolderID (0 = tree root).
            $collections = @($collections | ForEach-Object {
                $fid = if ($folderMap.ContainsKey([string]$_.CollectionID)) { [int]$folderMap[[string]$_.CollectionID] } else { 0 }
                $_ | Add-Member -MemberType NoteProperty -Name FolderID -Value $fid -Force -PassThru
            })

            $State.Step = 'Loading maintenance windows across all collections...'
            $windows = @(Get-AllMaintenanceWindows -State $State)

            $State.Result = [PSCustomObject]@{
                Collections = $collections
                Windows     = $windows
                Folders     = $folders
            }
        }
        catch {
            $State.ErrorDetail = $_.Exception.Message
            $State.ErrorMsg = 'The log file has the details.'
        }
        finally {
            $State.Done = $true
        }
    }).AddArgument($siteCode).AddArgument($smsProvider).AddArgument($script:BgState)

    $script:BgInvokeHandle = $script:BgPowerShell.BeginInvoke()

    $script:BgTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:BgTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:BgTimer.Add_Tick({
        if ($script:BgState) {
            $current = [string]$script:BgState.Step
            if ($txtProgressStep.Text -ne $current) { $txtProgressStep.Text = $current }
        }
        if ($script:BgState -and $script:BgState.Done) {
            $script:BgTimer.Stop()
            try { [void]$script:BgPowerShell.EndInvoke($script:BgInvokeHandle) } catch { $null = $_ }
            try { $script:BgPowerShell.Dispose() } catch { $null = $_ }
            $script:BgPowerShell   = $null
            $script:BgInvokeHandle = $null

            if ($script:BgState.ErrorMsg) {
                $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
                $btnRefresh.IsEnabled = $true
                $script:IsConnectedFromBg = $false
                Write-Log ('Refresh failed: {0}' -f $(if ($script:BgState.ErrorDetail) { $script:BgState.ErrorDetail } else { $script:BgState.ErrorMsg })) -Level ERROR -Quiet
                Add-LogLine ('Refresh failed: {0}' -f $script:BgState.ErrorMsg)
                Set-StatusText 'Refresh failed.'
                return
            }

            $script:IsConnectedFromBg = $true
            foreach ($note in @($script:BgState.Notes)) { Add-LogLine ('Refresh: {0}' -f $note) }
            $r = $script:BgState.Result
            $script:Collections = @($r.Collections)
            $script:RawWindows  = @($r.Windows)
            $script:Folders     = @($r.Folders)
            $script:LastRefreshTime = Get-Date

            $script:AllWindows = @(ConvertTo-WindowGridRows -Windows $script:RawWindows)
            $script:CoverageRows = @(ConvertTo-CoverageGridRows -Collections $script:Collections -Windows $script:RawWindows)

            $gridWindows.ItemsSource  = $script:AllWindows
            $gridCoverage.ItemsSource = $script:CoverageRows

            Update-Filter
            Update-StatusBarSummary
            Sync-FooterSite
            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnRefresh.IsEnabled = $true

            Add-LogLine ('Refresh complete: {0} windows across {1} collections.' -f @($script:RawWindows).Count, @($script:Collections).Count)
        }
    })
    $script:BgTimer.Start()
}

function Invoke-LoadTemplates {
    Add-LogLine 'Loading templates from disk...'
    try {
        $tplPath = Join-Path $PSScriptRoot 'Templates'
        $raw = @(Get-WindowTemplates -TemplatesPath $tplPath)
        $script:Templates = @(ConvertTo-TemplateGridRows -Templates $raw)
        $gridTemplates.ItemsSource = $script:Templates
        Add-LogLine ('Loaded {0} templates.' -f @($script:Templates).Count)
        Update-StatusBarSummary
    } catch {
        Write-Log ('Template load failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
        Add-LogLine 'Template load failed. The log file has the details.'
    }
}

$btnRefresh.Add_Click({ Invoke-Refresh })

# The text of a drop-down entry can differ from the value that the app stores and sends to the site. The entry keeps that value in Tag.
# Without a Tag the value is the text.
function Get-ComboItemId {
    param($Item)
    if (-not $Item) { return '' }
    if ($Item.Tag) { return [string]$Item.Tag }
    return [string]$Item.Content
}

# =============================================================================
# Schedule Editor: inline reusable XAML fragment + read/write helpers.
# Embedded inside Show-NewWindowDialog and Show-TemplateEditorDialog.
# =============================================================================
$script:ScheduleEditorXamlFragment = @'
<Grid xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
      xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
      xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro">
    <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <TextBlock Grid.Row="0" Text="Recurrence" FontSize="11" FontWeight="Bold" Margin="0,4,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
    <ComboBox x:Name="cboScheduleRecurrence" ToolTip="Select how often the window repeats." Grid.Row="1" FontSize="12">
        <ComboBoxItem Content="One-time"/>
        <ComboBoxItem Content="Daily"/>
        <ComboBoxItem Content="Weekly" IsSelected="True"/>
        <ComboBoxItem Content="Monthly by Date" Tag="MonthlyByDate"/>
        <ComboBoxItem Content="Monthly by Weekday" Tag="MonthlyByWeekday"/>
        <ComboBoxItem Content="Patch Tuesday" Tag="PatchTuesday"/>
    </ComboBox>

    <Grid Grid.Row="2" Margin="0,12,0,0">
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <StackPanel Grid.Column="0">
            <TextBlock Text="Start Date" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <DatePicker x:Name="dpScheduleStartDate" ToolTip="Select the date on which the window starts." FontSize="12" HorizontalAlignment="Left" Width="180"/>
        </StackPanel>
        <StackPanel Grid.Column="1" Margin="12,0,0,0">
            <TextBlock Text="Hour" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtScheduleHour" ToolTip="Enter the start hour, 0 to 23." FontSize="12" Width="60" Padding="6,4,6,4"/>
        </StackPanel>
        <StackPanel Grid.Column="2" Margin="8,0,0,0">
            <TextBlock Text="Minute" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtScheduleMinute" ToolTip="Enter the start minute, 0 to 59." FontSize="12" Width="60" Padding="6,4,6,4"/>
        </StackPanel>
    </Grid>

    <Grid Grid.Row="3" Margin="0,12,0,0">
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <StackPanel Grid.Column="0">
            <TextBlock Text="Duration Hours" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtDurationHours" ToolTip="Enter the hours of the window length, from 0 to 23." FontSize="12" Width="60" Padding="6,4,6,4"/>
        </StackPanel>
        <StackPanel Grid.Column="1" Margin="8,0,0,0">
            <TextBlock Text="Duration Minutes" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtDurationMinutes" ToolTip="Enter the minutes of the window length. The total length must be under 24 hours." FontSize="12" Width="60" Padding="6,4,6,4"/>
        </StackPanel>
        <CheckBox x:Name="chkScheduleUtc" ToolTip="Use UTC for the start time instead of the local time of each device." Grid.Column="2" Content="UTC Time" VerticalAlignment="Bottom" Margin="16,0,0,4" FontSize="12"/>
    </Grid>

    <StackPanel x:Name="panelDayOfWeek" Grid.Row="4" Orientation="Horizontal" Margin="0,12,0,0" Visibility="Visible">
        <StackPanel>
            <TextBlock Text="Day of Week" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <ComboBox x:Name="cboDayOfWeek" ToolTip="Select the day of the week on which the window starts." FontSize="12" Width="140">
                <ComboBoxItem Content="Sunday"/>
                <ComboBoxItem Content="Monday"/>
                <ComboBoxItem Content="Tuesday" IsSelected="True"/>
                <ComboBoxItem Content="Wednesday"/>
                <ComboBoxItem Content="Thursday"/>
                <ComboBoxItem Content="Friday"/>
                <ComboBoxItem Content="Saturday"/>
            </ComboBox>
        </StackPanel>
    </StackPanel>

    <StackPanel x:Name="panelWeekOrder" Grid.Row="5" Margin="0,12,0,0" Visibility="Collapsed">
        <TextBlock Text="Week Order" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
        <ComboBox x:Name="cboWeekOrder" ToolTip="Select which occurrence of the weekday in the month starts the window." FontSize="12" Width="140" HorizontalAlignment="Left">
            <ComboBoxItem Content="First"/>
            <ComboBoxItem Content="Second" IsSelected="True"/>
            <ComboBoxItem Content="Third"/>
            <ComboBoxItem Content="Fourth"/>
            <ComboBoxItem Content="Last"/>
        </ComboBox>
    </StackPanel>

    <StackPanel x:Name="panelMonthlyDate" Grid.Row="6" Margin="0,12,0,0" Visibility="Collapsed">
        <TextBlock Text="Day of Month (1-31)" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
        <TextBox x:Name="txtDayOfMonth" ToolTip="Enter the day of the month on which the window starts, 1 to 31." FontSize="12" Width="60" Padding="6,4,6,4" HorizontalAlignment="Left"/>
    </StackPanel>

    <StackPanel x:Name="panelPatchTuesday" Grid.Row="7" Margin="0,12,0,0" Visibility="Collapsed">
        <TextBlock Text="Days After Patch Tuesday (0-30)" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
        <TextBox x:Name="txtPatchOffset" ToolTip="Enter the days after Patch Tuesday on which the window starts, 0 to 30." FontSize="12" Width="60" Padding="6,4,6,4" HorizontalAlignment="Left"/>
    </StackPanel>

    <StackPanel Grid.Row="8" Margin="0,16,0,0">
        <TextBlock Text="Next 5 Occurrences" FontSize="11" FontWeight="SemiBold" Margin="0,0,0,4"/>
        <Border BorderThickness="1" BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                Background="{DynamicResource MahApps.Brushes.ThemeBackground}" Padding="8" MinHeight="100">
            <TextBlock x:Name="txtSchedulePreview" FontSize="11" FontFamily="Cascadia Code, Consolas, Courier New"
                       Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                       TextWrapping="Wrap" Text="(set values to preview)"/>
        </Border>
    </StackPanel>
</Grid>
'@

function Get-ScheduleRecurrenceTypeInt {
    param([string]$Recurrence)
    switch ($Recurrence) {
        'One-time'         { return 1 }
        'Daily'            { return 2 }
        'Weekly'           { return 3 }
        'MonthlyByWeekday' { return 4 }
        'MonthlyByDate'    { return 5 }
        'PatchTuesday'     { return 4 }   # Patch Tuesday is monthly-by-weekday at the schedule layer
        default            { return 3 }
    }
}

function Update-ScheduleEditorVisibility {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Toggles in-window Visibility only.')]
    param([System.Windows.Window]$Dialog)
    if (-not $Dialog) { $Dialog = $script:__CurrentScheduleDialog }
    if (-not $Dialog) { return }
    $cbo = $Dialog.FindName('cboScheduleRecurrence')
    if (-not $cbo -or -not $cbo.SelectedItem) { return }
    $rec = Get-ComboItemId $cbo.SelectedItem

    $panelDow = $Dialog.FindName('panelDayOfWeek')
    $panelWO  = $Dialog.FindName('panelWeekOrder')
    $panelMD  = $Dialog.FindName('panelMonthlyDate')
    $panelPT  = $Dialog.FindName('panelPatchTuesday')

    $vis = [System.Windows.Visibility]
    $panelDow.Visibility = if ($rec -in @('Weekly','MonthlyByWeekday')) { $vis::Visible } else { $vis::Collapsed }
    $panelWO.Visibility  = if ($rec -eq 'MonthlyByWeekday')             { $vis::Visible } else { $vis::Collapsed }
    $panelMD.Visibility  = if ($rec -eq 'MonthlyByDate')                { $vis::Visible } else { $vis::Collapsed }
    $panelPT.Visibility  = if ($rec -eq 'PatchTuesday')                 { $vis::Visible } else { $vis::Collapsed }
}

function Get-ScheduleEditorState {
    param([Parameter(Mandatory)][System.Windows.Window]$Dialog)
    $cboRec = $Dialog.FindName('cboScheduleRecurrence')
    $rec = if ($cboRec.SelectedItem) { Get-ComboItemId $cboRec.SelectedItem } else { 'Weekly' }

    $cboDow = $Dialog.FindName('cboDayOfWeek')
    $dow = if ($cboDow.SelectedItem) { [string]$cboDow.SelectedItem.Content } else { 'Tuesday' }

    $cboWO = $Dialog.FindName('cboWeekOrder')
    $wo = if ($cboWO.SelectedItem) { [string]$cboWO.SelectedItem.Content } else { 'Second' }

    $hour     = [int]([string]$Dialog.FindName('txtScheduleHour').Text)
    $minute   = [int]([string]$Dialog.FindName('txtScheduleMinute').Text)
    $durHours = [int]([string]$Dialog.FindName('txtDurationHours').Text)
    $durMins  = [int]([string]$Dialog.FindName('txtDurationMinutes').Text)
    $isUtc    = [bool]$Dialog.FindName('chkScheduleUtc').IsChecked
    $startDate = $Dialog.FindName('dpScheduleStartDate').SelectedDate
    if (-not $startDate) { $startDate = (Get-Date).Date }

    $domTxt = [string]$Dialog.FindName('txtDayOfMonth').Text
    $dom = if ($domTxt -match '^\d+$') { [int]$domTxt } else { 1 }
    $offTxt = [string]$Dialog.FindName('txtPatchOffset').Text
    $off = if ($offTxt -match '^\d+$') { [int]$offTxt } else { 0 }

    return @{
        Recurrence       = $rec
        StartDate        = $startDate
        Hour             = $hour
        Minute           = $minute
        DurationHours    = $durHours
        DurationMinutes  = $durMins
        IsUtc            = $isUtc
        DayOfWeek        = $dow
        WeekOrder        = $wo
        DayOfMonth       = $dom
        PatchTuesdayOffset = $off
    }
}

function Set-ScheduleEditorState {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Populates in-window controls only.')]
    param(
        [Parameter(Mandatory)][System.Windows.Window]$Dialog,
        [hashtable]$State = @{}
    )
    $defaults = @{
        Recurrence       = 'Weekly'
        StartDate        = (Get-Date).Date
        Hour             = 2
        Minute           = 0
        DurationHours    = 4
        DurationMinutes  = 0
        IsUtc            = $false
        DayOfWeek        = 'Tuesday'
        WeekOrder        = 'Second'
        DayOfMonth       = 1
        PatchTuesdayOffset = 0
    }
    foreach ($k in $defaults.Keys) {
        if (-not $State.ContainsKey($k)) { $State[$k] = $defaults[$k] }
    }

    $cboRec = $Dialog.FindName('cboScheduleRecurrence')
    foreach ($i in $cboRec.Items) { if ((Get-ComboItemId $i) -eq $State.Recurrence) { $cboRec.SelectedItem = $i; break } }

    $Dialog.FindName('dpScheduleStartDate').SelectedDate = [datetime]$State.StartDate
    $Dialog.FindName('txtScheduleHour').Text       = ([int]$State.Hour).ToString()
    $Dialog.FindName('txtScheduleMinute').Text     = ([int]$State.Minute).ToString()
    $Dialog.FindName('txtDurationHours').Text      = ([int]$State.DurationHours).ToString()
    $Dialog.FindName('txtDurationMinutes').Text    = ([int]$State.DurationMinutes).ToString()
    $Dialog.FindName('chkScheduleUtc').IsChecked   = [bool]$State.IsUtc

    $cboDow = $Dialog.FindName('cboDayOfWeek')
    foreach ($i in $cboDow.Items) { if ($i.Content -eq $State.DayOfWeek) { $cboDow.SelectedItem = $i; break } }
    $cboWO  = $Dialog.FindName('cboWeekOrder')
    foreach ($i in $cboWO.Items)  { if ($i.Content -eq $State.WeekOrder) { $cboWO.SelectedItem = $i; break } }

    $Dialog.FindName('txtDayOfMonth').Text  = ([int]$State.DayOfMonth).ToString()
    $Dialog.FindName('txtPatchOffset').Text = ([int]$State.PatchTuesdayOffset).ToString()

    Update-ScheduleEditorVisibility -Dialog $Dialog
}

function Get-MonthlyPreviewDate {
    <#
    .SYNOPSIS
        The date of a monthly schedule in one month, from the editor settings.
    .DESCRIPTION
        MonthlyByDate: the selected day of the month, cut to the length of that month. Day 0 means the last day.
        MonthlyByWeekday: the selected week order (First to Fourth, or Last) of the selected day of week.
    #>
    param([Parameter(Mandatory)][hashtable]$State, [Parameter(Mandatory)][int]$Year, [Parameter(Mandatory)][int]$Month)
    $length = [datetime]::DaysInMonth($Year, $Month)
    if ($State.Recurrence -eq 'MonthlyByDate') {
        $dom = [int]$State.DayOfMonth
        $day = if ($dom -le 0) { $length } else { [math]::Min($dom, $length) }
        return [datetime]::new($Year, $Month, $day, $State.Hour, $State.Minute, 0)
    }
    $target = [System.DayOfWeek]$State.DayOfWeek
    $first = [datetime]::new($Year, $Month, 1, $State.Hour, $State.Minute, 0)
    while ($first.DayOfWeek -ne $target) { $first = $first.AddDays(1) }
    $index = switch ([string]$State.WeekOrder) { 'First' { 0 } 'Second' { 1 } 'Third' { 2 } 'Fourth' { 3 } default { -1 } }
    if ($index -ge 0) { return $first.AddDays(7 * $index) }
    $last = $first
    while ($last.AddDays(7).Month -eq $first.Month) { $last = $last.AddDays(7) }
    return $last
}

function Get-PreviewStartDateTime {
    <#
    .SYNOPSIS
        The first occurrence that the schedule editor settings describe, for the preview.
    .DESCRIPTION
        Get-NextOccurrences reads only the start time of a window. The editor also has a day of week,
        a week order and a day of month. Without them the preview showed the weekday of the start date
        while the window that the tool creates fires on the selected day.
    #>
    param([Parameter(Mandatory)][hashtable]$State)
    $date = $State.StartDate
    $start = [datetime]::new($date.Year, $date.Month, $date.Day, $State.Hour, $State.Minute, 0)
    switch ($State.Recurrence) {
        'Weekly' {
            $target = [System.DayOfWeek]$State.DayOfWeek
            while ($start.DayOfWeek -ne $target) { $start = $start.AddDays(1) }
        }
        { $_ -in 'MonthlyByDate', 'MonthlyByWeekday' } { $start = Get-MonthlyPreviewDate -State $State -Year $date.Year -Month $date.Month }
    }
    return $start
}

function Get-MonthlyPreviewOccurrences {
    <#
    .SYNOPSIS
        The next occurrences of a monthly schedule, one date for each month, with the selected day kept for each month.
    #>
    param([Parameter(Mandatory)][hashtable]$State, [int]$Count = 5, [datetime]$Now = (Get-Date))
    $date = $State.StartDate
    $startDay = [datetime]::new($date.Year, $date.Month, $date.Day, $State.Hour, $State.Minute, 0)
    $month = [datetime]::new($date.Year, $date.Month, 1)
    $found = New-Object System.Collections.Generic.List[datetime]
    for ($i = 0; $i -lt 600 -and $found.Count -lt $Count; $i++) {
        $candidate = Get-MonthlyPreviewDate -State $State -Year $month.Year -Month $month.Month
        if ($candidate -gt $Now -and $candidate -ge $startDay.Date) { $found.Add($candidate) }
        $month = $month.AddMonths(1)
    }
    return @($found)
}
function Update-SchedulePreview {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Updates the in-window preview TextBlock only.')]
    param([System.Windows.Window]$Dialog)
    if (-not $Dialog) { $Dialog = $script:__CurrentScheduleDialog }
    if (-not $Dialog) { return }
    $tx = $Dialog.FindName('txtSchedulePreview')
    if (-not $tx) { return }
    try {
        $st = Get-ScheduleEditorState -Dialog $Dialog
        $startDt = Get-PreviewStartDateTime -State $st

        # For PatchTuesday we shift the start date to the actual second-Tuesday + offset of this month.
        if ($st.Recurrence -eq 'PatchTuesday') {
            $pt = Get-PatchTuesday -Year $st.StartDate.Year -Month $st.StartDate.Month
            $startDt = [datetime]::new($pt.Year, $pt.Month, $pt.Day, $st.Hour, $st.Minute, 0).AddDays($st.PatchTuesdayOffset)
        }

        $rtInt = Get-ScheduleRecurrenceTypeInt -Recurrence $st.Recurrence
        $duration = ($st.DurationHours * 60) + $st.DurationMinutes
        $syn = [PSCustomObject]@{
            RecurrenceType = $rtInt
            StartTime      = $startDt
            Duration       = $duration
        }
        $next = if ($st.Recurrence -in 'MonthlyByDate', 'MonthlyByWeekday') { @(Get-MonthlyPreviewOccurrences -State $st -Count 5) } else { @(Get-NextOccurrences -Window $syn -Count 5) }
        if (@($next).Count -eq 0) {
            $tx.Text = '(no future occurrences -- check that the start date is in the future for one-time, or that recurrence is set)'
        } else {
            $tx.Text = (($next | ForEach-Object { $_.ToString('yyyy-MM-dd  ddd  HH:mm') }) -join [Environment]::NewLine)
        }
    } catch {
        Write-Log ('Schedule preview failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
        $tx.Text = 'The preview is not available. The log file has the details.'
    }
}

function Wire-ScheduleEditor {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Registers WPF event handlers for live preview.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Wire is the natural verb for hooking handlers.')]
    param([Parameter(Mandatory)][System.Windows.Window]$Dialog)

    # PS 5.1 scriptblock closures DO NOT reliably capture function-local
    # parameters across a WPF dispatcher boundary -- the handler fires later
    # in a different scope frame and $Dialog binds to $null. Stash the active
    # editor's dialog in script scope so the helpers can resolve it at fire
    # time. The Add_Closed clears the reference so a stale dialog never
    # leaks into the next modal.
    $script:__CurrentScheduleDialog = $Dialog
    $Dialog.Add_Closed({ $script:__CurrentScheduleDialog = $null })

    $Dialog.FindName('cboScheduleRecurrence').Add_SelectionChanged({
        Update-ScheduleEditorVisibility -Dialog $script:__CurrentScheduleDialog
        Update-SchedulePreview          -Dialog $script:__CurrentScheduleDialog
    })
    foreach ($n in @('dpScheduleStartDate')) {
        $Dialog.FindName($n).Add_SelectedDateChanged({ Update-SchedulePreview -Dialog $script:__CurrentScheduleDialog })
    }
    foreach ($n in @('cboDayOfWeek','cboWeekOrder')) {
        $Dialog.FindName($n).Add_SelectionChanged({ Update-SchedulePreview -Dialog $script:__CurrentScheduleDialog })
    }
    foreach ($n in @('txtScheduleHour','txtScheduleMinute','txtDurationHours','txtDurationMinutes','txtDayOfMonth','txtPatchOffset')) {
        $Dialog.FindName($n).Add_TextChanged({ Update-SchedulePreview -Dialog $script:__CurrentScheduleDialog })
    }
}

# =============================================================================
# New / Edit Maintenance Window dialog. Same XAML, mode-aware.
# =============================================================================
function Show-NewWindowDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param(
        $Existing = $null         # optional: pass an AllWindows row to enter edit mode
    )

    if (-not $script:IsConnectedFromBg) {
        Add-LogLine 'New / Edit Window: refresh first to establish a CM connection.'
        return $false
    }

    $isEdit = $null -ne $Existing
    $titleText = if ($isEdit) { 'Edit Maintenance Window' } else { 'New Maintenance Window' }
    $okText    = if ($isEdit) { 'Save' } else { 'Create' }

    $dlgXaml = @"
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="$titleText"
    Width="640" Height="780" MinWidth="540" MinHeight="700"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <ScrollViewer VerticalScrollBarVisibility="Auto">
        <Grid Margin="20,16,20,12">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>

            <StackPanel Grid.Row="0">
                <TextBlock Text="Target Collection" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <Grid>
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <Border Grid.Column="0" BorderThickness="1"
                            BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                            Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                            Padding="8,5,8,5" Margin="0,0,8,0">
                        <TextBlock x:Name="txtTargetColl" FontSize="12" Text="(no collection selected)"
                                   Foreground="{DynamicResource MahApps.Brushes.Gray1}"
                                   VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                    </Border>
                    <Button x:Name="btnPickTargetColl" ToolTip="Select the device collection that gets the maintenance window." Grid.Column="1" Content="Browse..."
                            Style="{StaticResource DialogButton}" MinWidth="90" Margin="0"/>
                </Grid>
            </StackPanel>

            <StackPanel Grid.Row="1" Margin="0,12,0,0">
                <TextBlock Text="Window Name" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtWindowName" ToolTip="Enter the name of the maintenance window." FontSize="12" Padding="6,4,6,4"/>
            </StackPanel>

            <StackPanel Grid.Row="2" Margin="0,12,0,0">
                <TextBlock Text="Window Type" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <ComboBox x:Name="cboWindowType" ToolTip="Select what the window applies to: all deployments, software updates only or task sequences only." FontSize="12" Width="280" HorizontalAlignment="Left">
                    <ComboBoxItem Content="Any" IsSelected="True"/>
                    <ComboBoxItem Content="Software Updates Only" Tag="SoftwareUpdatesOnly"/>
                    <ComboBoxItem Content="Task Sequences Only" Tag="TaskSequencesOnly"/>
                </ComboBox>
            </StackPanel>

            <CheckBox x:Name="chkWindowEnabled" ToolTip="Clear this box to create the window in a disabled state." Grid.Row="3" Margin="0,12,0,0" Content="Enabled" IsChecked="True" FontSize="12"/>

            <TextBlock Grid.Row="4" Text="Schedule" FontSize="13" FontWeight="SemiBold" Margin="0,16,0,4"/>

            <ContentControl x:Name="scheduleHost" Grid.Row="5"/>

            <StackPanel Grid.Row="6" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
                <Button x:Name="btnOk"     Content="$okText" ToolTip="Save the maintenance window to the collection on the site." Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
                <Button x:Name="btnCancel" ToolTip="Close the dialog and save nothing." Content="Cancel"  Style="{StaticResource DialogButton}"        IsCancel="True"/>
            </StackPanel>
        </Grid>
    </ScrollViewer>
</Controls:MetroWindow>
"@

    [xml]$dx = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    # Inject the schedule editor fragment into the placeholder ContentControl.
    [xml]$scheduleXaml = $script:ScheduleEditorXamlFragment
    $sReader = New-Object System.Xml.XmlNodeReader $scheduleXaml
    $scheduleGrid = [System.Windows.Markup.XamlReader]::Load($sReader)
    $dlg.FindName('scheduleHost').Content = $scheduleGrid
    # FindName on the dialog after content injection: WPF NameScope does not
    # propagate from a dynamically-loaded subtree, so register names manually.
    $script:ScheduleNamedElements = @('cboScheduleRecurrence','dpScheduleStartDate','txtScheduleHour','txtScheduleMinute','txtDurationHours','txtDurationMinutes','chkScheduleUtc','panelDayOfWeek','cboDayOfWeek','panelWeekOrder','cboWeekOrder','panelMonthlyDate','txtDayOfMonth','panelPatchTuesday','txtPatchOffset','txtSchedulePreview')
    foreach ($n in $script:ScheduleNamedElements) {
        $el = $scheduleGrid.FindName($n)
        if ($el) { [void]$dlg.RegisterName($n, $el) }
    }

    $txtTargetColl    = $dlg.FindName('txtTargetColl')
    $btnPickTargetColl = $dlg.FindName('btnPickTargetColl')
    $txtWindowName    = $dlg.FindName('txtWindowName')
    $cboWindowType    = $dlg.FindName('cboWindowType')
    $chkWindowEnabled = $dlg.FindName('chkWindowEnabled')
    $btnOk            = $dlg.FindName('btnOk')
    $btnCancel        = $dlg.FindName('btnCancel')

    $script:NewWinTarget    = $null
    $script:NewWinOriginalName = $null
    $script:NewWinScheduleId = $null
    if ($isEdit) {
        $script:NewWinTarget = $script:Collections | Where-Object { $_.CollectionID -eq $Existing.CollectionID } | Select-Object -First 1
        if ($script:NewWinTarget) {
            $txtTargetColl.Text = ('{0}  ({1})' -f $script:NewWinTarget.Name, $script:NewWinTarget.CollectionID)
        }
        $txtWindowName.Text = [string]$Existing.WindowName
        # Name IS editable in edit mode -- rename triggers a delete + recreate
        # because ConfigMgr keys maintenance windows by name. Original name kept so
        # we can detect the rename on Save.
        $script:NewWinOriginalName = [string]$Existing.WindowName
        # The ScheduleId picks the window to change. The name does not: two windows can have the same name.
        $script:NewWinScheduleId = [string]$Existing.ScheduleId
        $btnPickTargetColl.IsEnabled = $false
        $chkWindowEnabled.IsChecked = [bool]$Existing.IsEnabled
        # Best-effort populate from the existing window's properties.
        $startDt = if ($Existing.StartTime) { [datetime]$Existing.StartTime } else { (Get-Date) }
        $durMin  = [int]$Existing.DurationMinutes
        $durHrs  = [math]::Floor($durMin / 60)
        $durMin2 = $durMin % 60
        $rec = switch ([int]$Existing.RecurrenceType) {
            1 { 'One-time' }
            2 { 'Daily' }
            3 { 'Weekly' }
            4 { 'MonthlyByWeekday' }
            5 { 'MonthlyByDate' }
            default { 'Weekly' }
        }
        $existingType = switch ([string]$Existing.Type) {
            'Software Updates' { 'SoftwareUpdatesOnly' }
            'Task Sequences'   { 'TaskSequencesOnly' }
            default            { 'Any' }
        }
        foreach ($i in $cboWindowType.Items) { if ((Get-ComboItemId $i) -eq $existingType) { $cboWindowType.SelectedItem = $i; break } }

        Set-ScheduleEditorState -Dialog $dlg -State @{
            Recurrence      = $rec
            StartDate       = $startDt.Date
            Hour            = $startDt.Hour
            Minute          = $startDt.Minute
            DurationHours   = $durHrs
            DurationMinutes = $durMin2
            IsUtc           = [bool]$Existing.IsUTC
            DayOfWeek       = if ($startDt.DayOfWeek) { [string]$startDt.DayOfWeek } else { 'Tuesday' }
            DayOfMonth      = $startDt.Day
        }
    } else {
        Set-ScheduleEditorState -Dialog $dlg -State @{}
    }

    Wire-ScheduleEditor -Dialog $dlg
    Update-SchedulePreview -Dialog $dlg

    $btnPickTargetColl.Add_Click({
        $picked = Show-CollectionPickerDialog -Owner $window -Collections $script:Collections -Folders $script:Folders -Title 'Pick Target Collection' -IncludeBuiltIn $false
        if ($picked) {
            $script:NewWinTarget = $picked
            $txtTargetColl.Text = ('{0}  ({1})' -f $picked.Name, $picked.CollectionID)
        }
    })

    $script:NewWinResult = $false
    $btnOk.Add_Click({
        $coll = $script:NewWinTarget
        $name = ([string]$txtWindowName.Text).Trim()
        if (-not $coll) { Add-LogLine 'Validation: target collection required.'; return }
        if (-not $name) { Add-LogLine 'Validation: window name required.'; return }

        $st = Get-ScheduleEditorState -Dialog $dlg
        $startDt = [datetime]::new($st.StartDate.Year, $st.StartDate.Month, $st.StartDate.Day, $st.Hour, $st.Minute, 0)
        $applyTo = if ($cboWindowType.SelectedItem) { Get-ComboItemId $cboWindowType.SelectedItem } else { 'Any' }
        $isEnabled = [bool]$chkWindowEnabled.IsChecked

        try {
            $values = @{
                CollectionId = [string]$coll.CollectionID; CollectionName = [string]$coll.Name; Name = $name
                OriginalName = [string]$script:NewWinOriginalName; ScheduleId = [string]$script:NewWinScheduleId; IsEdit = [bool]$isEdit; ScheduleState = $st; StartTime = $startDt
                ApplyTo = $applyTo; IsEnabled = $isEnabled
            }
            $saved = Invoke-SiteAction -Owner $dlg -Title $(if ($isEdit) { 'Save Maintenance Window' } else { 'New Maintenance Window' }) `
                -Message ('Saving the window on {0}...' -f $coll.Name) -ArgumentList $values -ScriptBlock {
                    param($State, $Values)
                    $State['Result'] = Save-MwmWindow @Values
                }
            Add-LogLine $saved.Message
            if (-not $saved.Ok) { return }
            $script:NewWinResult = $true
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            Write-Log ('New / Edit Window failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
            Add-LogLine 'New / Edit Window failed. The log file has the details.'
        }
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:NewWinResult
}

# =============================================================================
# Template Editor dialog (New + Edit). Reuses the Schedule Editor fragment.
# =============================================================================
function Show-TemplateEditorDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param(
        $Existing = $null
    )

    $isEdit = $null -ne $Existing
    $titleText = if ($isEdit) { 'Edit Template' } else { 'New Template' }
    $okText    = if ($isEdit) { 'Save' } else { 'Create' }

    $dlgXaml = @"
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="$titleText" Width="640" Height="780" MinWidth="540" MinHeight="700"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <ScrollViewer VerticalScrollBarVisibility="Auto">
        <Grid Margin="20,16,20,12">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>

            <StackPanel Grid.Row="0">
                <TextBlock Text="Template Name" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtTemplateName" ToolTip="Enter the name of the schedule template." FontSize="12" Padding="6,4,6,4"
                         Controls:TextBoxHelper.Watermark="e.g. Patch Tuesday + 7"/>
            </StackPanel>

            <StackPanel Grid.Row="1" Margin="0,12,0,0">
                <TextBlock Text="Description" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtTemplateDesc" ToolTip="Enter an optional description of the template." FontSize="12" Padding="6,4,6,4"
                         AcceptsReturn="True" TextWrapping="Wrap" Height="60"
                         VerticalScrollBarVisibility="Auto"/>
            </StackPanel>

            <StackPanel Grid.Row="2" Margin="0,12,0,0">
                <TextBlock Text="Window Type" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <ComboBox x:Name="cboTplWindowType" ToolTip="Select which deployments the windows from this template apply to." FontSize="12" Width="280" HorizontalAlignment="Left">
                    <ComboBoxItem Content="Any" IsSelected="True"/>
                    <ComboBoxItem Content="Software Updates Only" Tag="SoftwareUpdatesOnly"/>
                    <ComboBoxItem Content="Task Sequences Only" Tag="TaskSequencesOnly"/>
                </ComboBox>
            </StackPanel>

            <TextBlock Grid.Row="3" Text="Schedule" FontSize="13" FontWeight="SemiBold" Margin="0,16,0,4"/>
            <ContentControl x:Name="scheduleHost" Grid.Row="4"/>

            <StackPanel Grid.Row="5" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
                <Button x:Name="btnOk"     Content="$okText" ToolTip="Save the window template file." Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
                <Button x:Name="btnCancel" ToolTip="Close the dialog and save nothing." Content="Cancel"  Style="{StaticResource DialogButton}"        IsCancel="True"/>
            </StackPanel>
        </Grid>
    </ScrollViewer>
</Controls:MetroWindow>
"@

    [xml]$dx = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    [xml]$scheduleXaml = $script:ScheduleEditorXamlFragment
    $sReader = New-Object System.Xml.XmlNodeReader $scheduleXaml
    $scheduleGrid = [System.Windows.Markup.XamlReader]::Load($sReader)
    $dlg.FindName('scheduleHost').Content = $scheduleGrid
    foreach ($n in @('cboScheduleRecurrence','dpScheduleStartDate','txtScheduleHour','txtScheduleMinute','txtDurationHours','txtDurationMinutes','chkScheduleUtc','panelDayOfWeek','cboDayOfWeek','panelWeekOrder','cboWeekOrder','panelMonthlyDate','txtDayOfMonth','panelPatchTuesday','txtPatchOffset','txtSchedulePreview')) {
        $el = $scheduleGrid.FindName($n)
        if ($el) { [void]$dlg.RegisterName($n, $el) }
    }

    $txtTemplateName  = $dlg.FindName('txtTemplateName')
    $txtTemplateDesc  = $dlg.FindName('txtTemplateDesc')
    $cboTplWindowType = $dlg.FindName('cboTplWindowType')
    $btnOk            = $dlg.FindName('btnOk')
    $btnCancel        = $dlg.FindName('btnCancel')

    $script:TplEditOriginalPath = $null
    if ($isEdit) {
        $txtTemplateName.Text = [string]$Existing.Name
        $txtTemplateDesc.Text = [string]$Existing.Description
        $script:TplEditOriginalPath = [string]$Existing.FilePath
        $existingType = if ($Existing.WindowType) { [string]$Existing.WindowType } else { 'Any' }
        foreach ($i in $cboTplWindowType.Items) { if ((Get-ComboItemId $i) -eq $existingType) { $cboTplWindowType.SelectedItem = $i; break } }

        Set-ScheduleEditorState -Dialog $dlg -State @{
            Recurrence       = [string]$Existing.RecurrenceType
            StartDate        = (Get-Date).Date
            Hour             = [int]$Existing.StartHour
            Minute           = [int]$Existing.StartMinute
            DurationHours    = [int]$Existing.DurationHours
            DurationMinutes  = [int]$Existing.DurationMinutes
            IsUtc            = [bool]$Existing.IsUtc
            DayOfWeek        = [string]$Existing.DayOfWeek
            WeekOrder        = [string]$Existing.WeekOrder
            DayOfMonth       = [int]$Existing.DayOfMonth
            PatchTuesdayOffset = if ([int]$Existing.PatchTuesdayOffset -ge 0) { [int]$Existing.PatchTuesdayOffset } else { 0 }
        }
    } else {
        Set-ScheduleEditorState -Dialog $dlg -State @{}
    }

    Wire-ScheduleEditor -Dialog $dlg
    Update-SchedulePreview -Dialog $dlg

    $script:TplEditResult = $false
    $btnOk.Add_Click({
        $name = ([string]$txtTemplateName.Text).Trim()
        if (-not $name) { Add-LogLine 'Template: name required.'; return }
        $st = Get-ScheduleEditorState -Dialog $dlg
        $tplPath = Join-Path $PSScriptRoot 'Templates'
        $winType = if ($cboTplWindowType.SelectedItem) { Get-ComboItemId $cboTplWindowType.SelectedItem } else { 'Any' }

        try {
            $params = @{
                TemplatesPath      = $tplPath
                Name               = $name
                Description        = ([string]$txtTemplateDesc.Text)
                RecurrenceType     = $(if ($st.Recurrence -eq 'One-time') { 'OneTime' } else { $st.Recurrence })
                WindowType         = $winType
                DurationHours      = $st.DurationHours
                DurationMinutes    = $st.DurationMinutes
                StartHour          = $st.Hour
                StartMinute        = $st.Minute
                IsUtc              = $st.IsUtc
                DayOfWeek          = ([System.DayOfWeek]$st.DayOfWeek)
                WeekOrder          = $st.WeekOrder
                DayOfMonth         = $st.DayOfMonth
                PatchTuesdayOffset = if ($st.Recurrence -eq 'PatchTuesday') { $st.PatchTuesdayOffset } else { -1 }
            }
            $newPath = Save-WindowTemplate @params

            # If editing and the slugified file name changed, drop the original.
            if ($script:TplEditOriginalPath -and $script:TplEditOriginalPath -ne $newPath) {
                if (Test-Path -LiteralPath $script:TplEditOriginalPath) {
                    Remove-WindowTemplate -FilePath $script:TplEditOriginalPath | Out-Null
                    Add-LogLine ('Template: removed old file after rename ({0})' -f ([System.IO.Path]::GetFileName($script:TplEditOriginalPath)))
                }
            }

            Add-LogLine ('Template saved: {0} ({1})' -f $name, ([System.IO.Path]::GetFileName($newPath)))
            $script:TplEditResult = $true
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            Write-Log ('Save Template failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
            Add-LogLine 'Save Template failed. The log file has the details.'
        }
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:TplEditResult
}

# =============================================================================
# Apply Template dialog. Single from Templates view, bulk from Coverage view.
# =============================================================================
function Show-ApplyTemplateDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param(
        $InitialTemplate = $null,
        $InitialTargets  = @()
    )

    if (-not $script:IsConnectedFromBg) {
        Add-LogLine 'Apply Template: refresh first to establish a CM connection.'
        return $false
    }
    if (-not $script:Templates -or @($script:Templates).Count -eq 0) {
        Add-LogLine 'Apply Template: no templates loaded. Reload templates first.'
        return $false
    }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Apply Template" Width="640" Height="640" MinWidth="540" MinHeight="540"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="20,16,20,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <StackPanel Grid.Row="0">
            <TextBlock Text="Template" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <ComboBox x:Name="cboApplyTemplate" ToolTip="Select the schedule template to apply." FontSize="12" DisplayMemberPath="Name"/>
        </StackPanel>

        <StackPanel Grid.Row="1" Margin="0,12,0,0">
            <TextBlock Text="Window Name (Optional)" FontSize="11" FontWeight="Bold" Margin="0,0,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            <TextBox x:Name="txtApplyWindowName" ToolTip="Enter a name for the new windows, or leave blank for the template name." FontSize="12" Padding="6,4,6,4"
                     Controls:TextBoxHelper.Watermark="Uses the template name when blank"/>
        </StackPanel>

        <TextBlock Grid.Row="2" Text="Target Collections" FontSize="11" FontWeight="SemiBold" Margin="0,16,0,4"/>
        <Border Grid.Row="3" BorderThickness="1"
                BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                Background="{DynamicResource MahApps.Brushes.ThemeBackground}">
            <ListBox x:Name="lstApplyTargets" ToolTip="The device collections that get a maintenance window from the template." FontSize="12" BorderThickness="0"
                     Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                     Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                     SelectionMode="Extended"/>
        </Border>

        <StackPanel Grid.Row="4" Orientation="Horizontal" Margin="0,8,0,0">
            <Button x:Name="btnAddTarget" ToolTip="Select a device collection to add to the targets."    Content="Add Target..."   Style="{StaticResource DialogButton}" MinWidth="130"/>
            <Button x:Name="btnRemoveTarget" ToolTip="Remove the selected device collections from the targets." Content="Remove Selected" Style="{StaticResource DialogButton}" MinWidth="140"/>
            <TextBlock x:Name="txtTargetCount" FontSize="11" VerticalAlignment="Center" Margin="8,0,0,0"
                       Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
        </StackPanel>

        <StackPanel Grid.Row="5" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
            <Button x:Name="btnOk"     Content="Apply" ToolTip="Create the maintenance window from the template on each target collection."  Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
            <Button x:Name="btnCancel" ToolTip="Close the dialog and create no maintenance window." Content="Cancel" Style="{StaticResource DialogButton}"        IsCancel="True"/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $cboApplyTemplate  = $dlg.FindName('cboApplyTemplate')
    $txtApplyWindowName = $dlg.FindName('txtApplyWindowName')
    $lstApplyTargets   = $dlg.FindName('lstApplyTargets')
    $btnAddTarget      = $dlg.FindName('btnAddTarget')
    $btnRemoveTarget   = $dlg.FindName('btnRemoveTarget')
    $txtTargetCount    = $dlg.FindName('txtTargetCount')
    $btnOk             = $dlg.FindName('btnOk')
    $btnCancel         = $dlg.FindName('btnCancel')

    $cboApplyTemplate.ItemsSource = $script:Templates
    if ($InitialTemplate) {
        $match = $script:Templates | Where-Object { $_.FilePath -eq $InitialTemplate.FilePath } | Select-Object -First 1
        if ($match) { $cboApplyTemplate.SelectedItem = $match }
    } elseif (@($script:Templates).Count -gt 0) {
        $cboApplyTemplate.SelectedIndex = 0
    }

    $script:ApplyTargets = New-Object System.Collections.ObjectModel.ObservableCollection[psobject]
    foreach ($t in @($InitialTargets)) {
        # Map from Coverage-row PSCustomObject (Name + CollectionID) to a real Collection
        $resolved = $script:Collections | Where-Object { $_.CollectionID -eq $t.CollectionID } | Select-Object -First 1
        if ($resolved -and -not $resolved.IsBuiltIn) { $script:ApplyTargets.Add($resolved) }
    }
    $lstApplyTargets.ItemsSource = $script:ApplyTargets
    $lstApplyTargets.DisplayMemberPath = 'Name'
    $txtTargetCount.Text = ('{0} target(s)' -f $script:ApplyTargets.Count)

    $btnAddTarget.Add_Click({
        $picked = Show-CollectionPickerDialog -Owner $window -Collections $script:Collections -Folders $script:Folders -Title 'Add Target Collection' -IncludeBuiltIn $false
        if ($picked) {
            $already = $script:ApplyTargets | Where-Object { $_.CollectionID -eq $picked.CollectionID }
            if (-not $already) { $script:ApplyTargets.Add($picked) }
            $txtTargetCount.Text = ('{0} target(s)' -f $script:ApplyTargets.Count)
        }
    })
    $btnRemoveTarget.Add_Click({
        $sel = @($lstApplyTargets.SelectedItems)
        foreach ($s in $sel) { [void]$script:ApplyTargets.Remove($s) }
        $txtTargetCount.Text = ('{0} target(s)' -f $script:ApplyTargets.Count)
    })

    $script:ApplyResult = $false
    $btnOk.Add_Click({
        $tpl = $cboApplyTemplate.SelectedItem
        if (-not $tpl) { Add-LogLine 'Apply Template: pick a template.'; return }
        if ($script:ApplyTargets.Count -eq 0) { Add-LogLine 'Apply Template: pick at least one target collection.'; return }
        $override = ([string]$txtApplyWindowName.Text).Trim()

        try {
            $applyParams = @{
                Template          = $tpl
                TargetCollections = @($script:ApplyTargets)
            }
            if ($override) { $applyParams['WindowNameOverride'] = $override }
            $applied = Invoke-SiteAction -Owner $dlg -Title 'Apply Template' -Message ('Creating windows from "{0}"...' -f $tpl.Name) `
                -ArgumentList $applyParams -ScriptBlock {
                    param($State, $Values)
                    $rows = @(New-WindowFromTemplate @Values -State $State)
                    $State['Result'] = @{ Rows = $rows; CancelStopped = [bool]$State['CancelStopped'] }
                }
            $results = @($applied.Rows | Where-Object { $null -ne $_ })
            $doneIds = @($results | ForEach-Object { [string]$_.CollectionID })
            $notRun = @($applyParams.TargetCollections | Where-Object { $doneIds -notcontains [string]$_.CollectionID } | ForEach-Object { if ($_.Name) { [string]$_.Name } else { [string]$_.CollectionID } })
            if ($notRun.Count -and $applied.CancelStopped) {
                Add-LogLine ('Apply Template cancelled: no window was created on {0} collection(s): {1}' -f $notRun.Count, ($notRun -join ', '))
                [void](Show-ThemedMessage -Owner $dlg -Title 'Apply Template Cancelled' -Message ("Created on {0} collection(s). Not created on: {1}.`n`nThe created windows stay on their collections." -f @($results | Where-Object { $_.Success }).Count, ($notRun -join ', ')) -Buttons OK -Icon Warn)
            }
            $okCount  = @($results | Where-Object { $_.Success }).Count
            $skipped  = @($results | Where-Object { $_.Skipped })
            $failCount = @($results | Where-Object { -not $_.Success -and -not $_.Skipped }).Count
            if ($notRun.Count -and -not $applied.CancelStopped) {
                # No result and no Cancel: the run failed for these collections.
                $failCount += $notRun.Count
                Write-Log ('Apply Template "{0}" made no window on: {1}' -f $tpl.Name, ($notRun -join ', ')) -Level ERROR -Quiet
                Add-LogLine ('Apply Template failed: no window was created on {0} collection(s): {1}. The log file has the details.' -f $notRun.Count, ($notRun -join ', '))
                [void](Show-ThemedMessage -Owner $dlg -Title 'Apply Template Failed' -Message ("Created on {0} collection(s). Not created on: {1}.`n`nThe log file has the details." -f $okCount, ($notRun -join ', ')) -Buttons OK -Icon Error)
            }
            Add-LogLine ('Apply Template "{0}": {1} succeeded, {2} failed.' -f $tpl.Name, $okCount, $failCount)
            if ($skipped.Count -gt 0) {
                Add-LogLine ('Apply Template "{0}": {1} skipped, a window with this name exists.' -f $tpl.Name, $skipped.Count)
                foreach ($r in $skipped) { Add-LogLine ('  skipped on {0}' -f $r.CollectionName) }
            }
            foreach ($r in $results | Where-Object { -not $_.Success -and -not $_.Skipped }) {
                Write-Log ('Apply Template "{0}" failed on {1}: {2}' -f $tpl.Name, $r.CollectionName, $r.Error) -Level ERROR -Quiet
                Add-LogLine ('  failed on {0}. The log file has the details.' -f $r.CollectionName)
            }
            $script:ApplyResult = ($okCount -gt 0)
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            Write-Log ('Apply Template failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
            Add-LogLine 'Apply Template failed. The log file has the details.'
        }
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })

    [void]$dlg.ShowDialog()
    return $script:ApplyResult
}

# =============================================================================
# Wired action button handlers.
# =============================================================================
$btnNewWindow.Add_Click({
    if (Show-NewWindowDialog) { Invoke-Refresh }
})
$btnEditWindow.Add_Click({
    $row = $gridWindows.SelectedItem
    if (-not $row) { Add-LogLine 'Edit: pick a window first.'; return }
    if (Show-NewWindowDialog -Existing $row) { Invoke-Refresh }
})
$btnRemoveWindow.Add_Click({
    $row = $gridWindows.SelectedItem
    if (-not $row) { Add-LogLine 'Remove: pick a window first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Remove: refresh first to establish a CM connection.'; return }
    if ([string]::IsNullOrWhiteSpace([string]$row.ScheduleId)) { Add-LogLine 'Remove: the window has no ScheduleId. Refresh the list and try again.'; return }
    # The window is picked by ScheduleId: one window. The cmdlet removes by name, so the dialog also counts the
    # windows of this collection that have the same name (from the loaded rows).
    $sameNameCount = @(@($script:AllWindows) | Where-Object { $_ -and [string]$_.CollectionID -eq [string]$row.CollectionID -and [string]$_.WindowName -ieq [string]$row.WindowName }).Count
    if ($sameNameCount -lt 1) { $sameNameCount = 1 }
    $removeMessage = "Permanently delete 1 maintenance window from {0}?`n`nWindow: {1}`nScheduleId: {2}`nWindows with this name on this collection: {3}" -f $row.CollectionName, $row.WindowName, $row.ScheduleId, $sameNameCount
    if ($sameNameCount -gt 1) {
        $removeMessage += "`n`nWarning: more than one window has this name. The site removes a window by name, so the remove is refused for this window."
    }
    if (-not (Show-ConfirmDialog -Title 'Remove Maintenance Window' -Message $removeMessage -Owner $window)) {
        return
    }
    try {
        $ok = Invoke-SiteAction -Title 'Remove Maintenance Window' -Message ('Removing window {0}...' -f $row.WindowName) `
            -ArgumentList ([string]$row.CollectionID), ([string]$row.ScheduleId) -ScriptBlock {
                param($State, $CollectionId, $ScheduleId)
                $State['Result'] = [bool](Remove-ManagedMaintenanceWindow -CollectionId $CollectionId -ScheduleId $ScheduleId -Confirm:$false)
            }
        if ($ok) {
            Add-LogLine ('Removed window "{0}" from {1}' -f $row.WindowName, $row.CollectionName)
            Invoke-Refresh
        }
        else { Add-LogLine ('Window "{0}" on {1} was not removed. The log file has the details.' -f $row.WindowName, $row.CollectionName) }
    } catch {
        Write-Log ('Remove failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
        Add-LogLine 'Remove failed. The log file has the details.'
    }
})
$btnApplyTemplateBulk.Add_Click({
    $selected = @($gridCoverage.SelectedItems)
    if ($selected.Count -eq 0) { Add-LogLine 'Apply Template (bulk): multi-select rows on the Coverage view first.'; return }
    if (Show-ApplyTemplateDialog -InitialTargets $selected) { Invoke-Refresh }
})
$btnNewTemplate.Add_Click({
    if (Show-TemplateEditorDialog) { Invoke-LoadTemplates }
})
$btnEditTemplate.Add_Click({
    $row = $gridTemplates.SelectedItem
    if (-not $row) { Add-LogLine 'Edit Template: pick a template first.'; return }
    if (Show-TemplateEditorDialog -Existing $row) { Invoke-LoadTemplates }
})
$btnDeleteTemplate.Add_Click({
    $row = $gridTemplates.SelectedItem
    if (-not $row) { Add-LogLine 'Delete Template: pick a template first.'; return }
    if (-not (Show-ConfirmDialog -Title 'Delete Template' -Message ("Permanently delete template '$($row.Name)' ($([System.IO.Path]::GetFileName($row.FilePath)))?") -Owner $window)) {
        return
    }
    try {
        $ok = Remove-WindowTemplate -FilePath $row.FilePath
        if ($ok) {
            Add-LogLine ('Deleted template: {0}' -f $row.Name)
            Invoke-LoadTemplates
        }
    } catch {
        Write-Log ('Delete Template failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
        Add-LogLine 'Delete Template failed. The log file has the details.'
    }
})
$btnApplyTemplateOne.Add_Click({
    $tpl = $gridTemplates.SelectedItem
    if (-not $tpl) { Add-LogLine 'Apply Template: pick a template first.'; return }
    if (Show-ApplyTemplateDialog -InitialTemplate $tpl) { Invoke-Refresh }
})

$btnToggleEnabled.Add_Click({
    $row = $gridWindows.SelectedItem
    if (-not $row) { Add-LogLine 'Toggle: pick a window first.'; return }
    if (-not $script:IsConnectedFromBg) { Add-LogLine 'Toggle: refresh first to establish a CM connection.'; return }
    if ([string]::IsNullOrWhiteSpace([string]$row.ScheduleId)) { Add-LogLine 'Toggle: the window has no ScheduleId. Refresh the list and try again.'; return }
    $newState = -not $row.IsEnabled
    try {
        $ok = Invoke-SiteAction -Title 'Toggle Maintenance Window' -Message ('Changing window {0}...' -f $row.WindowName) `
            -ArgumentList ([string]$row.CollectionID), ([string]$row.ScheduleId), ([bool]$newState) -ScriptBlock {
                param($State, $CollectionId, $ScheduleId, $Enabled)
                $State['Result'] = [bool](Set-ManagedMaintenanceWindow -CollectionId $CollectionId -ScheduleId $ScheduleId -IsEnabled $Enabled)
            }
        if ($ok) { Add-LogLine ('Toggled "{0}" on {1} -> {2}' -f $row.WindowName, $row.CollectionName, $(if ($newState) { 'Enabled' } else { 'Disabled' })) }
        else { Add-LogLine ('Window "{0}" on {1} was not changed. The log file has the details.' -f $row.WindowName, $row.CollectionName) }
        Invoke-Refresh
    } catch {
        Write-Log ('Toggle failed: {0}' -f $_.Exception.Message) -Level ERROR -Quiet
        Add-LogLine 'Toggle failed. The log file has the details.'
    }
})

# =============================================================================
# Export buttons.
# =============================================================================
$btnExportCsv.Add_Click({
    if (@($script:RawWindows).Count -eq 0) { Add-LogLine 'Export CSV: nothing to export.'; return }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'CSV Files (*.csv)|*.csv'
    $sfd.FileName = ('MWM-Windows-{0}.csv' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $sfd.InitialDirectory = Resolve-MwmReportsPath -ToolRoot $PSScriptRoot -Site $script:Site -Create
    if ($sfd.ShowDialog() -eq $true) {
        Export-MaintenanceWindowsCsv -Windows @($script:RawWindows) -OutputPath $sfd.FileName
        Add-LogLine ('Exported CSV: {0}' -f $sfd.FileName)
    }
})

$btnExportHtml.Add_Click({
    if (@($script:RawWindows).Count -eq 0) { Add-LogLine 'Export HTML: nothing to export.'; return }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'HTML Files (*.html)|*.html'
    $sfd.FileName = ('MWM-Windows-{0}.html' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $sfd.InitialDirectory = Resolve-MwmReportsPath -ToolRoot $PSScriptRoot -Site $script:Site -Create
    if ($sfd.ShowDialog() -eq $true) {
        Export-MaintenanceWindowsHtml -Windows @($script:RawWindows) -OutputPath $sfd.FileName
        Add-LogLine ('Exported HTML: {0}' -f $sfd.FileName)
    }
})

# =============================================================================
# Options dialog.
# =============================================================================
function Show-OptionsDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param()
    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Options" Width="640" Height="380"
    MinWidth="560" MinHeight="380"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!--SHARED_STYLES-->
            <Style x:Key="CategoryRowStyle" TargetType="Button" BasedOn="{StaticResource DialogButton}">
                <Setter Property="Height" Value="36"/>
                <Setter Property="MinWidth" Value="0"/>
                <Setter Property="HorizontalContentAlignment" Value="Left"/>
                <Setter Property="Padding" Value="14,0,14,0"/>
                <Setter Property="FontSize" Value="13"/>
                <Setter Property="Margin" Value="0"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="180"/>
            <ColumnDefinition Width="1"/>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Border Grid.Column="0" Grid.Row="0" Padding="6,12,0,12">
            <StackPanel>
                <Button x:Name="btnCatConnection" ToolTip="Show the site code and SMS Provider settings." Content="Connection" Style="{StaticResource CategoryRowStyle}"/>
                <Button x:Name="btnCatAbout" ToolTip="Show the version and license of the app."      Content="About"      Style="{StaticResource CategoryRowStyle}"/>
            </StackPanel>
        </Border>
        <Border Grid.Column="1" Grid.Row="0" Background="{DynamicResource MahApps.Brushes.Gray8}"/>
        <Grid Grid.Column="2" Grid.Row="0" Margin="20,16,20,16">
            <StackPanel x:Name="paneConnection" Visibility="Visible">
                <TextBlock Text="Configuration Manager Connection" FontSize="13" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <TextBlock Text="Site Code" FontSize="14" FontWeight="Bold" Margin="0,4,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtSiteCode" ToolTip="Enter the three-character site code of the ConfigMgr site." FontSize="12" Padding="6,4,6,4"
                         Controls:TextBoxHelper.Watermark="e.g. MCM" Width="120" HorizontalAlignment="Left"/>
                <TextBlock Text="SMS Provider" FontSize="14" FontWeight="Bold" Margin="0,12,0,2" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
                <TextBox x:Name="txtSmsProvider" ToolTip="Enter the name of the computer that runs the SMS Provider." FontSize="12" Padding="6,4,6,4"
                         Controls:TextBoxHelper.Watermark="e.g. cm01.contoso.com"/>
                <TextBlock Text="The app uses these values to connect to the site. The account that runs the app needs ConfigMgr permissions to read and to change maintenance windows."
                           FontSize="11" TextWrapping="Wrap" Margin="0,16,0,0"
                           Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            </StackPanel>
            <StackPanel x:Name="paneAbout" Visibility="Collapsed">
                <TextBlock Text="About" FontSize="13" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <TextBlock x:Name="txtAboutVersion" Text="Maintenance Window Manager v1.2.1" FontSize="13" FontWeight="SemiBold"/>
                <TextBlock Text="Show, create, edit, enable, disable and delete ConfigMgr maintenance windows of device collections. Apply saved schedule templates to many device collections. The schedule editor supports One-time, Daily, Weekly, Monthly by Date, Monthly by Weekday and Patch Tuesday plus N days. It shows the next five occurrences."
                           FontSize="12" TextWrapping="Wrap" Margin="0,8,0,0"/>
                <TextBlock Text="Author: Jason Ulbright. License: MIT."
                           FontSize="11" Margin="0,16,0,0" Foreground="{DynamicResource MahApps.Brushes.Gray1}"/>
            </StackPanel>
        </Grid>
        <Border Grid.Row="1" Grid.ColumnSpan="3" Padding="16,12,16,12">
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="btnOk"     ToolTip="Save the settings and close the dialog." Content="OK"     Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
                <Button x:Name="btnCancel" ToolTip="Close the dialog and discard the changes." Content="Cancel" Style="{StaticResource DialogButton}"        IsCancel="True"/>
            </StackPanel>
        </Border>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml.Replace($script:SharedStyleMarker, (Get-SharedStyleXaml))
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $window
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $btnCatConnection = $dlg.FindName('btnCatConnection')
    $btnCatAbout      = $dlg.FindName('btnCatAbout')
    $paneConnection   = $dlg.FindName('paneConnection')
    $paneAbout        = $dlg.FindName('paneAbout')
    $txtAboutVersion  = $dlg.FindName('txtAboutVersion')
    if ($txtAboutVersion) { $txtAboutVersion.Text = ($txtAboutVersion.Text -replace 'v[0-9][0-9\.]*[0-9]\s*$', ('v' + $script:AppVersion)) }
    $txtSiteCode      = $dlg.FindName('txtSiteCode')
    $txtSmsProvider   = $dlg.FindName('txtSmsProvider')
    $btnOk            = $dlg.FindName('btnOk')
    $btnCancel        = $dlg.FindName('btnCancel')

    $txtSiteCode.Text    = [string]$global:Prefs.SiteCode
    $txtSmsProvider.Text = [string]$global:Prefs.SMSProvider
    if ($script:Site.Active) {
        # The launcher chooses the site. A tool that is open keeps its site until it restarts.
        $txtSiteCode.IsReadOnly = $true
        $txtSiteCode.ToolTip = 'Change the site in the AppPackager Suite launcher, then restart this tool.'
    }

    $btnCatConnection.Add_Click({ $paneConnection.Visibility = [System.Windows.Visibility]::Visible; $paneAbout.Visibility = [System.Windows.Visibility]::Collapsed })
    $btnCatAbout.Add_Click({      $paneConnection.Visibility = [System.Windows.Visibility]::Collapsed; $paneAbout.Visibility = [System.Windows.Visibility]::Visible })

    $btnOk.Add_Click({
        $newSite     = ([string]$txtSiteCode.Text).Trim()
        if ($script:Site.Active) { $newSite = [string]$global:Prefs.SiteCode }
        $newProvider = ([string]$txtSmsProvider.Text).Trim()
        $changed = ($newSite -ne [string]$global:Prefs.SiteCode) -or ($newProvider -ne [string]$global:Prefs.SMSProvider)
        $global:Prefs.SiteCode    = $newSite
        $global:Prefs.SMSProvider = $newProvider
        Save-MwmPreferences -Prefs $global:Prefs
        Sync-FooterSite
        if ($changed) {
            Dispose-BgWork
            if ($script:BgRunspace) {
                Close-SuiteBgRunspace -Runspace $script:BgRunspace
                $script:BgRunspace = $null
            }
            $script:BgState           = $null
            $script:IsConnectedFromBg = $false
            $progressOverlay.Visibility = [System.Windows.Visibility]::Collapsed
            $btnRefresh.IsEnabled       = $true
        }
        $dlg.DialogResult = $true; $dlg.Close()
    })
    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })
    [void]$dlg.ShowDialog()
    Update-StatusBarSummary
}

$btnOptions.Add_Click({ Show-OptionsDialog })

# =============================================================================
# Window state persistence (geometry logic: SuiteCommon).
# =============================================================================
$global:WindowStatePath = Join-Path $PSScriptRoot 'MaintWindowMgr.windowstate.json'

$window.Add_Closing({
    param($s, $e)
    $null = $s
    # A site change in progress is not cut off: the window stays until the change has reported.
    if (Test-SuiteUiWorkActive) { $e.Cancel = $true; return }
    Close-SuiteBgRunspace -Runspace $script:SiteActionRunspace
    Save-WindowState -Window $window -Path $global:WindowStatePath -ExtraState @{ ActiveView = $script:ActiveView }
    Dispose-BgWork
    if ($script:BgRunspace) {
        Close-SuiteBgRunspace -Runspace $script:BgRunspace
    }
})

$window.Add_Loaded({
    # The first start, with no saved window state, opens maximized: the design size is a 1080p work area.
    if (-not (Test-Path -LiteralPath $global:WindowStatePath)) { $window.WindowState = [System.Windows.WindowState]::Maximized }
    Restore-WindowState -Window $window -Path $global:WindowStatePath -OnStateLoaded {
        param($s)
        if ($s.ActiveView -in @('Windows','Coverage','Templates')) { Set-ActiveView -View ([string]$s.ActiveView) }
    }
    $isDark = [bool]$global:Prefs['DarkMode']
    if (-not $isDark) {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($window, 'Light.Blue')
    }
    Update-TitleBarBrushes
    Update-ActionBarVisibility
    Update-StatusBarSummary
    try { [void](Initialize-SuiteFooter -Window $window -StatusName 'txtStatus' -OnOpenOptions { Show-OptionsDialog }) }
    catch { Write-Log ('Footer: {0}' -f $_.Exception.Message) -Level ERROR -Quiet; Add-LogLine 'The footer failed. The log file has the details.' }
    Sync-FooterSite
    $null = Start-SuiteSiteWatch -Window $window -Site $script:Site
    if ($script:Site.Active) { Add-LogLine ('Site {0}; data in {1}' -f $script:Site.SiteFolder, $script:Site.ToolFolder) }
    Add-LogLine 'Maintenance Window Manager ready. Configure Site Code and SMS Provider in Options, then select Refresh.'
    Invoke-LoadTemplates
})

# Suite update notice: one shared daily lookup across the suite tools; the launcher installs.
$null = Start-SuiteUpdateNotice -Path $PSScriptRoot -OnResult { param($u) if ($u.Available) { Add-LogLine ('Suite update available: v{0}. Update from the AppPackager Suite Launcher.' -f $u.Latest) } }
[void]$window.ShowDialog()
try { Stop-Transcript | Out-Null } catch { $null = $_ }
