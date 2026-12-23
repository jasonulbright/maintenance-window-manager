<#
.SYNOPSIS
    Core module for Maintenance Window Manager.

.DESCRIPTION
    Import this module to get:
      - Structured logging and ConfigMgr site connection management by using the
        vendored SuiteCommon module (Lib\SuiteCommon)
      - Maintenance window data retrieval and CRUD operations
      - Schedule creation helpers (including Patch Tuesday)
      - Template management (load, save, apply)
      - Bulk operations (import CSV, copy, enable/disable)
      - Export to CSV and HTML

.EXAMPLE
    Import-Module "$PSScriptRoot\Module\MaintWindowMgrCommon.psd1" -Force
    Initialize-Logging -LogPath "C:\temp\mwm.log"
    Connect-CMSite -SiteCode 'MCM' -SMSProvider 'sccm01.contoso.com'
#>

# ---------------------------------------------------------------------------
# Shared core (vendored SuiteCommon)
# ---------------------------------------------------------------------------
# Logging (Initialize-Logging, Write-Log), CM connection (Connect-CMSite,
# Disconnect-CMSite, Test-CMConnection, Get-CMConnectionInfo), and settings
# persistence come from the vendored copy at Lib\SuiteCommon\. -Global makes
# the functions resolvable from the shell script and from this module alike;
# the guard keeps a -Force reimport of this module (the background runspace
# does one) from resetting SuiteCommon state mid-session.
if (-not (Get-Module SuiteCommon)) {
    Import-Module (Join-Path $PSScriptRoot '..\Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
}

# ---------------------------------------------------------------------------
# Site data (Q-112f)
# ---------------------------------------------------------------------------

function Resolve-MwmReportsPath {
    <#
    .SYNOPSIS
        Returns the folder for exported reports: the reports store of the active site, or Reports beside the script with no site.
    .PARAMETER ToolRoot
        The tool folder (the script folder). It holds the old Reports folder.
    .PARAMETER Site
        The result of Resolve-SuiteToolSite. A value that is not active gives the old folder.
    .PARAMETER Create
        Create the folder when it is missing.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$ToolRoot,
        $Site,
        [switch]$Create
    )
    $legacy = Join-Path $ToolRoot 'Reports'
    if ($Site -and $Site.Active) { return (Resolve-SuiteToolPath -Site $Site -Name 'reports' -LegacyPath $legacy -Create:$Create) }
    if ($Create -and -not (Test-Path -LiteralPath $legacy)) { [void](New-Item -ItemType Directory -Path $legacy -Force) }
    return $legacy
}

# ---------------------------------------------------------------------------
# Folder hierarchy (SMS_ObjectContainerNode + SMS_ObjectContainerItem)
# ---------------------------------------------------------------------------
# The CM console's left-tree folders for device collections live in
# SMS_ObjectContainerNode rows where ObjectType = 5000. Each collection's
# folder placement lives in SMS_ObjectContainerItem (InstanceKey =
# CollectionID, ObjectType = 5000, ContainerNodeID = folder). Collections
# absent from SMS_ObjectContainerItem live at the tree root.

function Get-CMCollectionFolderTree {
    <#
    .SYNOPSIS
        Returns the device-collection folder hierarchy as flat PSCustomObjects
        (FolderID, Name, ParentID). ParentID = 0 means the folder lives at
        the tree root.
    #>
    param(
        [Parameter(Mandatory)][string]$SMSProvider,
        [Parameter(Mandatory)][string]$SiteCode
    )

    $namespace = "root\sms\site_$SiteCode"
    Write-Log "Querying folder tree from $SMSProvider\$namespace..."

    $folders = @(
        Get-CimInstance -ComputerName $SMSProvider -Namespace $namespace `
            -ClassName SMS_ObjectContainerNode `
            -Filter 'ObjectType = 5000' -ErrorAction Stop |
        ForEach-Object {
            [PSCustomObject]@{
                FolderID = [int]$_.ContainerNodeID
                Name     = [string]$_.Name
                ParentID = [int]$_.ParentContainerNodeID
            }
        }
    )

    Write-Log "Found $(@($folders).Count) collection folders"
    return ,$folders
}

function Get-CMCollectionFolderMap {
    <#
    .SYNOPSIS
        Returns @{ CollectionID -> ContainerNodeID } for every device collection
        that has been moved into a folder. Collections absent from this map
        live at the tree root (FolderID = 0).
    #>
    param(
        [Parameter(Mandatory)][string]$SMSProvider,
        [Parameter(Mandatory)][string]$SiteCode
    )

    $namespace = "root\sms\site_$SiteCode"
    Write-Log "Querying folder assignments from $SMSProvider\$namespace..."

    $items = @(
        Get-CimInstance -ComputerName $SMSProvider -Namespace $namespace `
            -ClassName SMS_ObjectContainerItem `
            -Filter 'ObjectType = 5000' -ErrorAction Stop
    )

    $map = @{}
    foreach ($i in $items) {
        $map[[string]$i.InstanceKey] = [int]$i.ContainerNodeID
    }

    Write-Log "Mapped $(@($map.Keys).Count) collections to folders"
    return $map
}

# ---------------------------------------------------------------------------
# Data Retrieval
# ---------------------------------------------------------------------------

function Get-AllMaintenanceWindows {
    <#
    .SYNOPSIS
        Retrieves all maintenance windows across all device collections.
    .DESCRIPTION
        Lists the device collections with one SELECT, lists the collections that have a settings
        object with a second SELECT (only those can hold a maintenance window), and reads the windows
        of those collections by using Get-CMMaintenanceWindow. Returns flat PSCustomObject array.
        Get-CMDeviceCollection and a window read for every collection are not used: each makes one
        provider round trip per collection, which took minutes at 2,000 collections.

        State (optional) is the shared state of the background load: a collection whose windows cannot be read
        (after the retry of transient faults) adds one note to State.Notes, and State.Step shows the progress. The
        other collections still load. No failure turns into an empty result.
    #>
    [CmdletBinding()]
    param([System.Collections.IDictionary]$State)

    Write-Log "Querying all maintenance windows by using ConfigMgr cmdlets..."
    # Assigned in a statement, not from an if expression: an empty list would unroll to $null.
    $notes = New-Object System.Collections.ArrayList
    if ($State -and $null -ne $State['Notes']) { $notes = $State['Notes'] }

    # One SELECT of plain columns lists the collections. A collection can hold a maintenance window only if it has a
    # settings object; one more SELECT lists those, and the windows are read for them only.
    $allCollections = @(Invoke-CMWmiQuery -Query 'SELECT CollectionID, Name FROM SMS_Collection WHERE CollectionType = 2' -Option Fast -ErrorAction Stop)
    $settingIds = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($settingRow in @(Invoke-CMWmiQuery -Query 'SELECT CollectionID FROM SMS_CollectionSettings' -Option Fast -ErrorAction Stop)) { [void]$settingIds.Add([string]$settingRow.CollectionID) }
    $total = $allCollections.Count
    $allCollections = @($allCollections | Where-Object { $settingIds.Contains([string]$_.CollectionID) })
    Write-Log "Checking $($allCollections.Count) of $total device collections that have settings for maintenance windows..."

    $results = [System.Collections.ArrayList]::new()

    $position = 0
    $failed = 0
    foreach ($coll in $allCollections) {
        $collId = $coll.CollectionID
        $collName = $coll.Name
        $position++
        if ($State) {
            $State['Step'] = 'Loading maintenance windows: collection {0} of {1}' -f $position, $allCollections.Count
            if ($State['Cancel']) { throw (New-Object System.OperationCanceledException('The load of the maintenance windows was cancelled.')) }
        }

        $before = $notes.Count
        $windows = Invoke-SuiteCMRead -Description "Maintenance windows of $collName ($collId)" -Notes $notes -ScriptBlock {
            Get-CMMaintenanceWindow -CollectionId $collId -ErrorAction Stop
        }
        if ($notes.Count -gt $before) { $failed++; continue }

        if (-not $windows) { continue }

        foreach ($w in $windows) {
            $typeStr = switch ([int]$w.ServiceWindowType) {
                1 { 'General' }
                4 { 'Software Updates' }
                5 { 'Task Sequences' }
                default { "Unknown ($([int]$w.ServiceWindowType))" }
            }

            $recurrenceStr = switch ([int]$w.RecurrenceType) {
                1 { 'None (One-time)' }
                2 { 'Daily' }
                3 { 'Weekly' }
                4 { 'Monthly by Weekday' }
                5 { 'Monthly by Date' }
                default { "Unknown ($([int]$w.RecurrenceType))" }
            }

            $humanSchedule = ConvertTo-HumanSchedule -Window $w
            $durationMinutes = [int]$w.Duration
            $durationStr = "{0}h {1}m" -f [math]::Floor($durationMinutes / 60), ($durationMinutes % 60)

            $nextOccurrences = Get-NextOccurrences -Window $w -Count 1
            $nextStr = if ($nextOccurrences -and $nextOccurrences.Count -gt 0) {
                $nextOccurrences[0].ToString('yyyy-MM-dd HH:mm')
            } else { 'N/A' }

            [void]$results.Add([PSCustomObject]@{
                CollectionName   = $collName
                CollectionID     = $collId
                WindowName       = $w.Name
                WindowID         = $w.ServiceWindowID
                ScheduleId       = [string]$w.ServiceWindowID
                Type             = $typeStr
                Recurrence       = $recurrenceStr
                Schedule         = $humanSchedule
                Duration         = $durationStr
                DurationMinutes  = $durationMinutes
                NextOccurrence   = $nextStr
                StartTime        = $w.StartTime
                IsEnabled        = [bool]$w.IsEnabled
                IsUTC            = [bool]$w.IsGMT
                Description      = $w.Description
                ServiceWindowType = [int]$w.ServiceWindowType
                RecurrenceType   = [int]$w.RecurrenceType
            })
        }
    }

    if ($failed -gt 0) { [void]$notes.Add(('The maintenance windows of {0} of {1} collections could not be read. The list is not complete.' -f $failed, $allCollections.Count)) }
    Write-Log "Found $($results.Count) maintenance windows across all collections"
    return $results
}

function Get-CollectionMaintenanceWindows {
    <#
    .SYNOPSIS
        Returns maintenance windows for a specific collection.
    #>
    param(
        [Parameter(Mandatory)][string]$CollectionId
    )

    Write-Log "Getting maintenance windows for collection $CollectionId..." -Quiet
    try {
        $windows = Get-CMMaintenanceWindow -CollectionId $CollectionId -ErrorAction Stop
        return $windows
    }
    catch {
        Write-Log "Failed to get maintenance windows for $CollectionId : $_" -Level ERROR
        return $null
    }
}

function Get-DeviceCollectionSummary {
    <#
    .SYNOPSIS
        Returns all device collections with Name, CollectionID, MemberCount.
    #>
    Write-Log "Querying device collection summary..."

    # One SELECT of plain columns (Get-CMDeviceCollection makes one provider round trip for each collection).
    $collections = @(Invoke-CMWmiQuery -Query 'SELECT CollectionID, Name, MemberCount FROM SMS_Collection WHERE CollectionType = 2' -Option Fast -ErrorAction Stop)

    $results = foreach ($c in $collections) {
        [PSCustomObject]@{
            CollectionID = $c.CollectionID
            Name         = $c.Name
            MemberCount  = [int]$c.MemberCount
            IsBuiltIn    = $c.CollectionID -like 'SMS*'
        }
    }

    Write-Log "Found $(@($results).Count) device collections"
    return $results
}

function Get-CollectionsWithoutWindows {
    <#
    .SYNOPSIS
        Returns device collections that have zero maintenance windows.
    .PARAMETER AllCollections
        Array of collection summary objects from Get-DeviceCollectionSummary.
    .PARAMETER AllWindows
        Array of window objects from Get-AllMaintenanceWindows.
    #>
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowNull()]
        [array]$AllCollections,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowNull()]
        [array]$AllWindows
    )

    $withWindows = @{}
    foreach ($w in @($AllWindows)) {
        if ($null -ne $w -and $w.CollectionID) {
            $withWindows[$w.CollectionID] = $true
        }
    }

    $without = foreach ($c in $AllCollections) {
        if (-not $withWindows.ContainsKey($c.CollectionID)) {
            $c
        }
    }

    return $without
}

function ConvertTo-HumanSchedule {
    <#
    .SYNOPSIS
        Converts a maintenance window object to a human-readable schedule string.
    #>
    param(
        [Parameter(Mandatory)]$Window
    )

    $startTime = if ($Window.StartTime) {
        ([datetime]$Window.StartTime).ToString('h:mm tt')
    } else { '?' }

    $durationMin = [int]$Window.Duration
    $durHrs = [math]::Floor($durationMin / 60)
    $durMin = $durationMin % 60
    $durStr = if ($durMin -gt 0) { "{0}h {1}m" -f $durHrs, $durMin } else { "{0}h" -f $durHrs }

    switch ([int]$Window.RecurrenceType) {
        1 {
            # One-time
            $dateStr = if ($Window.StartTime) {
                ([datetime]$Window.StartTime).ToString('yyyy-MM-dd h:mm tt')
            } else { '?' }
            return "One-time: $dateStr ($durStr)"
        }
        2 {
            # Daily
            return "Daily at $startTime ($durStr)"
        }
        3 {
            # Weekly
            $dayOfWeek = if ($Window.StartTime) {
                ([datetime]$Window.StartTime).DayOfWeek
            } else { '?' }
            return "Every $dayOfWeek at $startTime ($durStr)"
        }
        4 {
            # Monthly by weekday
            $dayOfWeek = if ($Window.StartTime) {
                ([datetime]$Window.StartTime).DayOfWeek
            } else { '?' }
            return "Monthly ($dayOfWeek) at $startTime ($durStr)"
        }
        5 {
            # Monthly by date
            $dayOfMonth = if ($Window.StartTime) {
                ([datetime]$Window.StartTime).Day
            } else { '?' }
            return "Monthly (day $dayOfMonth) at $startTime ($durStr)"
        }
        default {
            return "Schedule at $startTime ($durStr)"
        }
    }
}

function Get-NextOccurrences {
    <#
    .SYNOPSIS
        Calculates the next N occurrence datetimes for a maintenance window.
    .PARAMETER Window
        A maintenance window object from Get-CMMaintenanceWindow.
    .PARAMETER Count
        Number of future occurrences to calculate.
    #>
    param(
        [Parameter(Mandatory)]$Window,
        [int]$Count = 5
    )

    $now = Get-Date
    $startTime = if ($Window.StartTime) { [datetime]$Window.StartTime } else { return @() }
    $recurrenceType = [int]$Window.RecurrenceType

    $occurrences = [System.Collections.ArrayList]::new()

    switch ($recurrenceType) {
        1 {
            # One-time: only return if in the future
            if ($startTime -gt $now) {
                [void]$occurrences.Add($startTime)
            }
        }
        2 {
            # Daily
            $candidate = $startTime
            while ($candidate -le $now) { $candidate = $candidate.AddDays(1) }
            for ($i = 0; $i -lt $Count; $i++) {
                [void]$occurrences.Add($candidate)
                $candidate = $candidate.AddDays(1)
            }
        }
        3 {
            # Weekly
            $candidate = $startTime
            while ($candidate -le $now) { $candidate = $candidate.AddDays(7) }
            for ($i = 0; $i -lt $Count; $i++) {
                [void]$occurrences.Add($candidate)
                $candidate = $candidate.AddDays(7)
            }
        }
        4 {
            # Monthly by weekday - approximate: advance by months, find matching weekday
            $targetDayOfWeek = $startTime.DayOfWeek
            $weekOfMonth = [math]::Ceiling($startTime.Day / 7)
            $candidate = $startTime
            while ($candidate -le $now) {
                $candidate = $candidate.AddMonths(1)
                # Recalculate to the Nth weekday of that month
                $firstOfMonth = Get-Date -Year $candidate.Year -Month $candidate.Month -Day 1 -Hour $startTime.Hour -Minute $startTime.Minute -Second 0
                $firstTargetDay = $firstOfMonth
                while ($firstTargetDay.DayOfWeek -ne $targetDayOfWeek) {
                    $firstTargetDay = $firstTargetDay.AddDays(1)
                }
                $candidate = $firstTargetDay.AddDays(7 * ($weekOfMonth - 1))
            }

            for ($i = 0; $i -lt $Count; $i++) {
                [void]$occurrences.Add($candidate)
                $nextMonth = $candidate.AddMonths(1)
                $firstOfMonth = Get-Date -Year $nextMonth.Year -Month $nextMonth.Month -Day 1 -Hour $startTime.Hour -Minute $startTime.Minute -Second 0
                $firstTargetDay = $firstOfMonth
                while ($firstTargetDay.DayOfWeek -ne $targetDayOfWeek) {
                    $firstTargetDay = $firstTargetDay.AddDays(1)
                }
                $candidate = $firstTargetDay.AddDays(7 * ($weekOfMonth - 1))
            }
        }
        5 {
            # Monthly by date. Each date is the start date plus N months, so a start on the
            # 31st gives Feb 28 and then Mar 31, not Mar 28.
            $monthOffset = 0
            $candidate = $startTime
            while ($candidate -le $now) { $monthOffset++; $candidate = $startTime.AddMonths($monthOffset) }
            for ($i = 0; $i -lt $Count; $i++) {
                [void]$occurrences.Add($candidate)
                $monthOffset++
                $candidate = $startTime.AddMonths($monthOffset)
            }
        }
        default {
            # Unknown recurrence, return empty
        }
    }

    return $occurrences.ToArray()
}

# ---------------------------------------------------------------------------
# CRUD
# ---------------------------------------------------------------------------

function Test-MwmWindowNameTaken {
    <#
    .SYNOPSIS
        Returns $true when a window with the name exists on the collection (the name match ignores case).
    .DESCRIPTION
        A failed read reaches the caller, so no caller creates a window without the check.
    #>
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][string]$Name
    )
    $same = @(Get-CMMaintenanceWindow -CollectionId $CollectionId -ErrorAction Stop | Where-Object { $null -ne $_ -and [string]$_.Name -ieq $Name })
    return ($same.Count -gt 0)
}

function New-ManagedMaintenanceWindow {
    <#
    .SYNOPSIS
        Creates a maintenance window on a collection with validation and logging.
        Returns the new window, or $null when it did not create one (error, empty name, -WhatIf, name exists).
    .DESCRIPTION
        The function skips the create when a window with the same name exists on the collection. It then sets
        Skipped (a [ref] the caller gives) to $true and logs a warning. SkipNameCheck is for a caller that
        checked the name itself.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)]$Schedule,
        [ValidateSet('Any', 'SoftwareUpdatesOnly', 'TaskSequencesOnly')]
        [string]$ApplyTo = 'Any',
        [bool]$IsEnabled = $true,
        [bool]$IsUtc = $false,
        [switch]$SkipNameCheck,
        [ref]$Skipped
    )

    if ([string]::IsNullOrWhiteSpace($Name)) {
        Write-Log "Maintenance window name cannot be empty" -Level ERROR
        return $null
    }

    if (-not $PSCmdlet.ShouldProcess($CollectionId, "Create maintenance window '$Name'")) { return $null }

    try {
        if (-not $SkipNameCheck -and (Test-MwmWindowNameTaken -CollectionId $CollectionId -Name $Name)) {
            Write-Log "Skipped '$Name' on $CollectionId : a window with this name exists." -Level WARN
            if ($Skipped) { $Skipped.Value = $true }
            return $null
        }
        Write-Log "Creating maintenance window '$Name' on collection $CollectionId (ApplyTo=$ApplyTo, UTC=$IsUtc)"
        $params = @{
            CollectionId = $CollectionId
            Name         = $Name
            Schedule     = $Schedule
            ApplyTo      = $ApplyTo
            IsEnabled    = $IsEnabled
            IsUtc        = $IsUtc
            ErrorAction  = 'Stop'
        }

        $result = New-CMMaintenanceWindow @params
        Write-Log "Created maintenance window '$Name' on $CollectionId"
        return $result
    }
    catch {
        Write-Log "Failed to create maintenance window '$Name' on $CollectionId : $_" -Level ERROR
        return $null
    }
}

function Resolve-MwmWindow {
    <#
    .SYNOPSIS
        Selects the one maintenance window of a collection that has a given ScheduleId.
    .DESCRIPTION
        ScheduleId is the ServiceWindowID of the SMS_ServiceWindow object, the key of the window. A window name is
        not unique on a collection, so no write addresses a window by name alone. The function reads the windows of
        the collection with Get-CMMaintenanceWindow and keeps the window with the ScheduleId.

        It refuses (Window is $null, Error has the reason, and the log has an error line) when the ScheduleId is
        empty, when no window has it, or when more than one window has it. A failed read reaches the caller.
        Windows is an optional list that the caller read before, so a bulk run reads each collection once.
    .OUTPUTS
        Window (the object, or $null), SameNameCount (the windows of the collection that have the same name as the
        window, the window included), Error.
    #>
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [string]$ScheduleId,
        [object[]]$Windows
    )

    $fail = {
        param([string]$Reason)
        Write-Log $Reason -Level ERROR
        [PSCustomObject]@{ Window = $null; SameNameCount = 0; Error = $Reason }
    }

    if ([string]::IsNullOrWhiteSpace($ScheduleId)) {
        return (& $fail "The maintenance window on collection $CollectionId has no ScheduleId. No change was made.")
    }
    if (-not $PSBoundParameters.ContainsKey('Windows')) {
        $Windows = @(Get-CMMaintenanceWindow -CollectionId $CollectionId -ErrorAction Stop)
    }
    $found = @($Windows | Where-Object { $null -ne $_ -and [string]$_.ServiceWindowID -ieq $ScheduleId })
    if ($found.Count -eq 0) {
        return (& $fail "No maintenance window with ScheduleId $ScheduleId exists on collection $CollectionId. No change was made.")
    }
    if ($found.Count -gt 1) {
        return (& $fail "$($found.Count) maintenance windows have ScheduleId $ScheduleId on collection $CollectionId. No change was made.")
    }
    $window = $found[0]
    $sameName = @($Windows | Where-Object { $null -ne $_ -and [string]$_.Name -ieq [string]$window.Name }).Count
    return [PSCustomObject]@{ Window = $window; SameNameCount = $sameName; Error = '' }
}

function Set-ManagedMaintenanceWindow {
    <#
    .SYNOPSIS
        Updates an existing maintenance window with before/after logging.
        Returns $true when it updated the window, $false on an error, a refusal or under -WhatIf.
    .DESCRIPTION
        The window is the one with the ScheduleId on the collection. The function passes that window object to
        Set-CMMaintenanceWindow (-MaintenanceWindow), never a name. It refuses when no window or more than one window
        has the ScheduleId.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][string]$ScheduleId,
        $Schedule,
        [string]$ApplyTo,
        [object]$IsEnabled,
        [object]$IsUtc
    )

    if (-not $PSCmdlet.ShouldProcess($CollectionId, "Update maintenance window with ScheduleId $ScheduleId")) { return $false }
    Write-Log "Updating maintenance window with ScheduleId $ScheduleId on collection $CollectionId"

    try {
        $target = Resolve-MwmWindow -CollectionId $CollectionId -ScheduleId $ScheduleId
        if (-not $target.Window) { return $false }
        $name = [string]$target.Window.Name

        $params = @{
            CollectionId      = $CollectionId
            MaintenanceWindow = $target.Window
            ErrorAction       = 'Stop'
        }

        if ($Schedule)                     { $params['Schedule']  = $Schedule }
        if ($ApplyTo)                      { $params['ApplyTo']   = $ApplyTo }
        if ($null -ne $IsEnabled)          { $params['IsEnabled'] = [bool]$IsEnabled }
        if ($null -ne $IsUtc)              { $params['IsUtc']     = [bool]$IsUtc }

        Set-CMMaintenanceWindow @params
        Write-Log "Updated maintenance window '$name' (ScheduleId $ScheduleId) on $CollectionId"
        return $true
    }
    catch {
        Write-Log "Failed to update maintenance window with ScheduleId $ScheduleId on $CollectionId : $_" -Level ERROR
        return $false
    }
}

function Remove-ManagedMaintenanceWindow {
    <#
    .SYNOPSIS
        Removes a maintenance window with confirmation logging.
        Returns $true when it removed the window, $false on an error, a refusal or under -WhatIf.
    .DESCRIPTION
        The window is the one with the ScheduleId on the collection. Remove-CMMaintenanceWindow has no parameter
        for a window object or an id: it takes the window name only. The function therefore selects the window by
        ScheduleId first, and it refuses when no window or more than one window has the ScheduleId. It also
        refuses when another window on the collection has the same name, because the cmdlet would remove both.
        The cmdlet gets the name of the selected window, with wildcard handling off.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][string]$ScheduleId
    )

    if (-not $PSCmdlet.ShouldProcess($CollectionId, "Remove maintenance window with ScheduleId $ScheduleId")) { return $false }
    Write-Log "Removing maintenance window with ScheduleId $ScheduleId from collection $CollectionId"

    try {
        $target = Resolve-MwmWindow -CollectionId $CollectionId -ScheduleId $ScheduleId
        if (-not $target.Window) { return $false }
        $name = [string]$target.Window.Name
        if ($target.SameNameCount -gt 1) {
            Write-Log "Not removed: $($target.SameNameCount) maintenance windows on collection $CollectionId have the name '$name'. The cmdlet removes by name only, so it would remove all of them. Remove the other windows first, or use the console." -Level ERROR
            return $false
        }

        Remove-CMMaintenanceWindow -CollectionId $CollectionId -MaintenanceWindowName $name `
            -DisableWildcardHandling -Force -ErrorAction Stop
        Write-Log "Removed maintenance window '$name' (ScheduleId $ScheduleId) from $CollectionId"
        return $true
    }
    catch {
        Write-Log "Failed to remove maintenance window with ScheduleId $ScheduleId from $CollectionId : $_" -Level ERROR
        return $false
    }
}

# ---------------------------------------------------------------------------
# Schedule Helpers
# ---------------------------------------------------------------------------

function New-WindowSchedule {
    <#
    .SYNOPSIS
        Wraps New-CMSchedule with friendlier parameter names for maintenance window creation.
    .PARAMETER RecurrenceType
        One of: OneTime, Daily, Weekly, MonthlyByDate, MonthlyByWeekday
    .PARAMETER StartTime
        Start datetime for the schedule.
    .PARAMETER DurationHours
        Duration in hours (0-23).
    .PARAMETER DurationMinutes
        Duration in minutes (0-59).
    .PARAMETER DayOfWeek
        Day of week for Weekly or MonthlyByWeekday (Sunday..Saturday).
    .PARAMETER WeekOrder
        Week order for MonthlyByWeekday (First, Second, Third, Fourth, Last).
    .PARAMETER DayOfMonth
        Day of month for MonthlyByDate (1-31).
    .PARAMETER RecurCount
        Recurrence interval (every N days/weeks). Default 1.
    .DESCRIPTION
        The duration is DurationHours and DurationMinutes together. A duration
        of 1 hour 30 minutes is one hour in the cmdlet call, and the schedule
        object then gets 30 minutes. The function returns $null when the total is not between 1 minute and
        23 hours 59 minutes, when a part is negative, or when the cmdlet fails.
    #>
    param(
        [Parameter(Mandatory)]
        [ValidateSet('OneTime', 'Daily', 'Weekly', 'MonthlyByDate', 'MonthlyByWeekday')]
        [string]$RecurrenceType,

        [Parameter(Mandatory)][datetime]$StartTime,

        [int]$DurationHours = 4,
        [int]$DurationMinutes = 0,

        [System.DayOfWeek]$DayOfWeek = [System.DayOfWeek]::Sunday,
        [string]$WeekOrder = 'First',
        [int]$DayOfMonth = 1,
        [int]$RecurCount = 1
    )

    if ($DurationHours -lt 0 -or $DurationMinutes -lt 0) {
        Write-Log "Duration cannot be negative" -Level ERROR
        return $null
    }
    $totalMinutes = ($DurationHours * 60) + $DurationMinutes
    if ($totalMinutes -le 0 -or $totalMinutes -ge 1440) {
        Write-Log "Duration must be between 1 minute and 23 hours 59 minutes" -Level ERROR
        return $null
    }

    # New-CMSchedule takes one duration unit. A count of minutes above 59 is not valid: the site
    # stores 90 minutes as 60 (checked on CM01). So the duration is split into whole hours and
    # minutes. With hours, the cmdlet gets the hours and the minutes are set on the schedule
    # object afterwards. Without hours, the cmdlet gets the minutes.
    $wholeHours = [int][math]::Floor($totalMinutes / 60)
    $extraMinutes = $totalMinutes % 60
    $baseParams = @{
        Start             = $StartTime
        DurationInterval  = if ($wholeHours -gt 0) { 'Hours' } else { 'Minutes' }
        DurationCount     = if ($wholeHours -gt 0) { $wholeHours } else { $extraMinutes }
        ErrorAction       = 'Stop'
    }
    try {
        switch ($RecurrenceType) {
            'OneTime' {
                $schedule = New-CMSchedule @baseParams -Nonrecurring
            }
            'Daily' {
                $schedule = New-CMSchedule @baseParams -RecurInterval Days -RecurCount $RecurCount
            }
            'Weekly' {
                $schedule = New-CMSchedule @baseParams -DayOfWeek $DayOfWeek -RecurCount $RecurCount
            }
            'MonthlyByDate' {
                $schedule = New-CMSchedule @baseParams -DayOfMonth $DayOfMonth
            }
            'MonthlyByWeekday' {
                $schedule = New-CMSchedule @baseParams -DayOfWeek $DayOfWeek -WeekOrder $WeekOrder
            }
        }

        if ($wholeHours -gt 0 -and $extraMinutes -gt 0) { $schedule.MinuteDuration = $extraMinutes }

        Write-Log "Created schedule: $RecurrenceType, Start=$($StartTime.ToString('yyyy-MM-dd HH:mm')), Duration=${DurationHours}h${DurationMinutes}m" -Quiet
        return $schedule
    }
    catch {
        Write-Log "Failed to create schedule: $_" -Level ERROR
        return $null
    }
}

function Get-PatchTuesday {
    <#
    .SYNOPSIS
        Returns the Patch Tuesday (second Tuesday) date for a given month.
    #>
    param(
        [int]$Year  = (Get-Date).Year,
        [int]$Month = (Get-Date).Month
    )

    $firstOfMonth = Get-Date -Year $Year -Month $Month -Day 1 -Hour 0 -Minute 0 -Second 0
    $firstTuesday = $firstOfMonth
    while ($firstTuesday.DayOfWeek -ne [System.DayOfWeek]::Tuesday) {
        $firstTuesday = $firstTuesday.AddDays(1)
    }
    $patchTuesday = $firstTuesday.AddDays(7) # second Tuesday
    return $patchTuesday
}

function New-PatchTuesdaySchedule {
    <#
    .SYNOPSIS
        Creates a monthly schedule for Patch Tuesday + optional day offset.
    .PARAMETER OffsetDays
        Days after Patch Tuesday (0 = Patch Tuesday itself, 3 = Friday after, 7 = following Tuesday).
    .PARAMETER StartHour
        Hour to start the window (0-23).
    .PARAMETER StartMinute
        Minute to start the window (0-59).
    .PARAMETER DurationHours
        Duration in hours.
    #>
    param(
        [int]$OffsetDays = 0,
        [int]$StartHour = 2,
        [int]$StartMinute = 0,
        [int]$DurationHours = 4,
        [int]$DurationMinutes = 0
    )

    # Calculate the target day: Patch Tuesday + offset
    # If offset is 0, target is Second Tuesday
    # If offset > 0, we need a different approach since CM doesn't natively support offsets

    if ($OffsetDays -eq 0) {
        # Exactly Patch Tuesday: second Tuesday of the month
        $startTime = Get-Date -Year (Get-Date).Year -Month (Get-Date).Month -Day 1 `
            -Hour $StartHour -Minute $StartMinute -Second 0
        return New-WindowSchedule -RecurrenceType MonthlyByWeekday `
            -StartTime $startTime -DayOfWeek Tuesday -WeekOrder Second `
            -DurationHours $DurationHours -DurationMinutes $DurationMinutes
    }
    else {
        # Offset from Patch Tuesday: calculate next occurrence and create schedule
        # CM doesn't support "second Tuesday + N days" natively, so we calculate
        # the actual date for the current/next month and create a monthly-by-date schedule
        $pt = Get-PatchTuesday
        $targetDate = $pt.AddDays($OffsetDays)

        # If target date has passed this month, use next month
        if ($targetDate -lt (Get-Date)) {
            $pt = Get-PatchTuesday -Year (Get-Date).AddMonths(1).Year -Month (Get-Date).AddMonths(1).Month
            $targetDate = $pt.AddDays($OffsetDays)
        }

        $startTime = Get-Date -Year $targetDate.Year -Month $targetDate.Month -Day $targetDate.Day `
            -Hour $StartHour -Minute $StartMinute -Second 0

        Write-Log "Patch Tuesday + $OffsetDays days = day $($targetDate.Day) of month (approximate, varies monthly)" -Quiet

        return New-WindowSchedule -RecurrenceType MonthlyByDate `
            -StartTime $startTime -DayOfMonth $targetDate.Day `
            -DurationHours $DurationHours -DurationMinutes $DurationMinutes
    }
}

# ---------------------------------------------------------------------------
# Templates
# ---------------------------------------------------------------------------

function Get-WindowTemplates {
    <#
    .SYNOPSIS
        Loads all maintenance window templates from the Templates folder.
    .PARAMETER TemplatesPath
        Path to the Templates folder.
    #>
    param(
        [Parameter(Mandatory)][string]$TemplatesPath
    )

    if (-not (Test-Path -LiteralPath $TemplatesPath)) { return @() }

    $templates = @()
    $jsonFiles = Get-ChildItem -LiteralPath $TemplatesPath -Filter '*.json' -File -ErrorAction SilentlyContinue

    foreach ($f in $jsonFiles) {
        try {
            # -Encoding UTF8: Windows PowerShell 5.1 decodes a file without a byte order mark as ANSI.
            $tmpl = Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
            if ($null -eq $tmpl) { throw 'the file is empty' }
            $tmpl | Add-Member -NotePropertyName 'FileName' -NotePropertyValue $f.Name -Force
            $tmpl | Add-Member -NotePropertyName 'FilePath' -NotePropertyValue $f.FullName -Force
            $templates += $tmpl
        }
        catch {
            Write-Log "Failed to load template $($f.Name): $_" -Level WARN
        }
    }

    return $templates
}

function Save-WindowTemplate {
    <#
    .SYNOPSIS
        Saves a maintenance window template to JSON and returns the file path.
    .DESCRIPTION
        The file name comes from the template name. Saving a template with the
        same name replaces its file. A different name that gives the same file
        name (for example 'Night + 7' and 'Night - 7') gets a numbered file
        name instead of replacing the other template. A name that Windows
        reserves for a device (CON, NUL, COM1 and so on) gets a leading
        underscore. Returns $null under -WhatIf.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$TemplatesPath,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$RecurrenceType,
        [int]$DurationHours = 4,
        [int]$DurationMinutes = 0,
        [string]$WindowType = 'Any',
        [bool]$IsUtc = $false,
        [string]$Description = '',
        [int]$StartHour = 2,
        [int]$StartMinute = 0,
        [System.DayOfWeek]$DayOfWeek = [System.DayOfWeek]::Sunday,
        [string]$WeekOrder = 'First',
        [int]$DayOfMonth = 1,
        [int]$RecurCount = 1,
        [int]$PatchTuesdayOffset = -1
    )

    $template = [ordered]@{
        Name              = $Name
        Description       = $Description
        RecurrenceType    = $RecurrenceType
        WindowType        = $WindowType
        DurationHours     = $DurationHours
        DurationMinutes   = $DurationMinutes
        StartHour         = $StartHour
        StartMinute       = $StartMinute
        IsUtc             = $IsUtc
        DayOfWeek         = $DayOfWeek.ToString()
        WeekOrder         = $WeekOrder
        DayOfMonth        = $DayOfMonth
        RecurCount        = $RecurCount
        PatchTuesdayOffset = $PatchTuesdayOffset
    }

    $baseName = ($Name -replace '[^\w\-]', '-').ToLower()
    if ($baseName -match '^(con|prn|aux|nul|com[0-9]|lpt[0-9])$') { $baseName = "_$baseName" }

    if (-not $PSCmdlet.ShouldProcess($Name, "Save template to $TemplatesPath")) { return $null }

    if (-not (Test-Path -LiteralPath $TemplatesPath)) {
        New-Item -ItemType Directory -Path $TemplatesPath -Force | Out-Null
    }

    $fileName = "$baseName.json"
    $filePath = Join-Path $TemplatesPath $fileName
    $suffix = 1
    # A template with this name may sit in a numbered file (when its base file was deleted).
    # Replace that file, so the list never holds two templates with one name.
    foreach ($candidateFile in @(Get-ChildItem -LiteralPath $TemplatesPath -Filter '*.json' -File -ErrorAction SilentlyContinue)) {
        $candidateName = $null
        try { $candidateName = [string](Get-Content -LiteralPath $candidateFile.FullName -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop).Name } catch { $candidateName = $null }
        if ($candidateName -ieq $Name) {
            $fileName = $candidateFile.Name
            $filePath = $candidateFile.FullName
            break
        }
    }
    while (Test-Path -LiteralPath $filePath) {
        $existingName = $null
        try { $existingName = [string](Get-Content -LiteralPath $filePath -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop).Name } catch { $existingName = $null }
        if ($existingName -ieq $Name) { break }
        $suffix++
        $fileName = "$baseName-$suffix.json"
        $filePath = Join-Path $TemplatesPath $fileName
    }

    $template | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $filePath -Encoding UTF8
    Write-Log "Saved template '$Name' to $fileName"
    return $filePath
}

function Remove-WindowTemplate {
    <#
    .SYNOPSIS
        Deletes a template JSON file.
        Returns $true when it deleted the file. Returns $false when the file does not
        exist, is not a .json file, or under -WhatIf.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$FilePath
    )

    if ([System.IO.Path]::GetExtension($FilePath) -ne '.json') {
        Write-Log "Refused to remove a file that is not a template (.json): $FilePath" -Level WARN
        return $false
    }

    if (Test-Path -LiteralPath $FilePath -PathType Leaf) {
        if (-not $PSCmdlet.ShouldProcess($FilePath, 'Remove template file')) { return $false }
        Remove-Item -LiteralPath $FilePath -Force
        Write-Log "Removed template: $FilePath"
        return $true
    }
    return $false
}

function New-WindowFromTemplate {
    <#
    .SYNOPSIS
        Creates a maintenance window on each target collection from a template.
        A collection that already has a window with the same name is skipped.
    .RETURNS
        Array of PSCustomObjects with CollectionID, CollectionName, Success, Skipped, Error properties.
        A skipped collection has Success false, Skipped true and the Error 'Skipped, a window with this name exists'.
        Under -WhatIf a collection that is not processed has no result.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]$Template,
        [Parameter(Mandatory)][array]$TargetCollections,
        [string]$WindowNameOverride,
        # The State of the work dialog: Cancel stops before the next target. The results so far are in State['Result'].
        [System.Collections.IDictionary]$State
    )

    $results = [System.Collections.ArrayList]::new()

    # Build schedule from template
    $startTime = Get-Date -Hour $Template.StartHour -Minute $Template.StartMinute -Second 0

    $scheduleParams = @{
        RecurrenceType  = $Template.RecurrenceType
        StartTime       = $startTime
        DurationHours   = [int]$Template.DurationHours
        DurationMinutes = [int]$Template.DurationMinutes
    }

    if ($Template.RecurrenceType -eq 'Weekly' -or $Template.RecurrenceType -eq 'MonthlyByWeekday') {
        $scheduleParams['DayOfWeek'] = [System.DayOfWeek]$Template.DayOfWeek
    }
    if ($Template.RecurrenceType -eq 'MonthlyByWeekday') {
        $scheduleParams['WeekOrder'] = $Template.WeekOrder
    }
    if ($Template.RecurrenceType -eq 'MonthlyByDate') {
        $scheduleParams['DayOfMonth'] = [int]$Template.DayOfMonth
    }
    if ($Template.RecurCount) {
        $scheduleParams['RecurCount'] = [int]$Template.RecurCount
    }

    $schedule = New-WindowSchedule @scheduleParams
    if (-not $schedule) {
        Write-Log "Failed to create schedule from template" -Level ERROR
        return $results
    }

    $windowName = if ($WindowNameOverride) { $WindowNameOverride } else { $Template.Name }
    $applyTo = switch ($Template.WindowType) {
        'SoftwareUpdatesOnly' { 'SoftwareUpdatesOnly' }
        'TaskSequencesOnly'   { 'TaskSequencesOnly' }
        default               { 'Any' }
    }

    if ($State) { $State['Result'] = $results }
    $number = 0
    foreach ($coll in $TargetCollections) {
        if (Test-SuiteWorkCancel -State $State) {
            Write-Log "Apply template '$windowName' cancelled after $number of $($TargetCollections.Count) collections" -Level WARN
            $State['CancelStopped'] = $true
            break
        }
        $number++
        if ($State) { $State['Progress'] = ('Creating window {0} of {1}. Cancel stops before the next collection.' -f $number, $TargetCollections.Count) }
        $collId   = if ($coll.CollectionID) { $coll.CollectionID } else { $coll }
        $collName = if ($coll.Name) { $coll.Name } else { $collId }

        if (-not $PSCmdlet.ShouldProcess($collId, "Create maintenance window '$windowName' from template")) { continue }
        try {
            # A second apply of the same template must not make a second window with the same name.
            if (Test-MwmWindowNameTaken -CollectionId $collId -Name ([string]$windowName)) {
                Write-Log "Skipped '$windowName' on $collId : a window with this name exists." -Level WARN
                [void]$results.Add([PSCustomObject]@{
                    CollectionID   = $collId
                    CollectionName = $collName
                    Success        = $false
                    Skipped        = $true
                    Error          = 'Skipped, a window with this name exists'
                })
                continue
            }

            $result = New-ManagedMaintenanceWindow -CollectionId $collId -Name $windowName `
                -Schedule $schedule -ApplyTo $applyTo -IsEnabled $true -IsUtc ([bool]$Template.IsUtc) -SkipNameCheck -Confirm:$false

            [void]$results.Add([PSCustomObject]@{
                CollectionID   = $collId
                CollectionName = $collName
                Success        = ($null -ne $result)
                Skipped        = $false
                Error          = ''
            })
        }
        catch {
            [void]$results.Add([PSCustomObject]@{
                CollectionID   = $collId
                CollectionName = $collName
                Success        = $false
                Skipped        = $false
                Error          = $_.Exception.Message
            })
        }
    }

    $successCount = @($results | Where-Object { $_.Success }).Count
    $skippedCount = @($results | Where-Object { $_.Skipped }).Count
    Write-Log "Applied template '$windowName' to $successCount of $($TargetCollections.Count) collections ($skippedCount skipped, the window exists)"
    return $results
}

# ---------------------------------------------------------------------------
# Bulk Operations
# ---------------------------------------------------------------------------

function Import-MaintenanceWindowsCsv {
    <#
    .SYNOPSIS
        Parses a CSV file and returns preview objects for maintenance window creation.
    .DESCRIPTION
        Expected CSV columns: CollectionID (or CollectionName), WindowName, RecurrenceType,
        StartHour, StartMinute, DurationHours, DurationMinutes, WindowType, DayOfWeek,
        WeekOrder, DayOfMonth, RecurCount, IsUtc

        Every row gets Valid and Error. A row is not valid when it names no collection,
        when a number is not a number or out of range, or when a name (recurrence type,
        window type, day of week, week order) is not one of the known values. Error lists
        every problem of the row. The function reads the whole file and does not throw for
        a bad row.
    #>
    param(
        [Parameter(Mandatory)][string]$CsvPath
    )

    if (-not (Test-Path -LiteralPath $CsvPath)) {
        Write-Log "CSV file not found: $CsvPath" -Level ERROR
        return @()
    }

    $rows = Import-Csv -LiteralPath $CsvPath -Encoding UTF8 -ErrorAction Stop
    Write-Log "Parsed $(@($rows).Count) rows from CSV"

    $recurrenceTypes = 'OneTime', 'Daily', 'Weekly', 'MonthlyByDate', 'MonthlyByWeekday'
    $windowTypes = 'Any', 'SoftwareUpdatesOnly', 'TaskSequencesOnly'
    $weekOrders = 'First', 'Second', 'Third', 'Fourth', 'Last'
    $days = [enum]::GetNames([System.DayOfWeek])

    $preview = foreach ($row in $rows) {
        $problems = [System.Collections.Generic.List[string]]::new()
        $num = {
            param([string]$Field, $Raw, [int]$Default, [int]$Min, [int]$Max)
            if ($null -eq $Raw -or [string]::IsNullOrWhiteSpace([string]$Raw)) { return $Default }
            $n = 0
            if (-not [int]::TryParse(([string]$Raw).Trim(), [ref]$n)) { $problems.Add("$Field '$Raw' is not a number"); return $Default }
            if ($n -lt $Min -or $n -gt $Max) { $problems.Add("$Field $n is not between $Min and $Max"); return $Default }
            return $n
        }
        $pick = {
            param([string]$Field, $Raw, [string]$Default, [string[]]$Allowed)
            if ($null -eq $Raw -or [string]::IsNullOrWhiteSpace([string]$Raw)) { return $Default }
            $match = $Allowed | Where-Object { $_ -ieq ([string]$Raw).Trim() } | Select-Object -First 1
            if (-not $match) { $problems.Add("$Field '$Raw' is not one of: $($Allowed -join ', ')"); return $Default }
            return $match
        }

        $collId = if ($row.CollectionID) { ([string]$row.CollectionID).Trim() } else { '' }
        $collName = if ($row.CollectionName) { ([string]$row.CollectionName).Trim() } else { '' }
        if (-not $collId -and -not $collName) { $problems.Add('CollectionID or CollectionName is required') }

        $startHour = & $num 'StartHour' $row.StartHour 2 0 23
        $startMinute = & $num 'StartMinute' $row.StartMinute 0 0 59
        $durHours = & $num 'DurationHours' $row.DurationHours 4 0 23
        $durMinutes = & $num 'DurationMinutes' $row.DurationMinutes 0 0 59
        if ((($durHours * 60) + $durMinutes) -le 0) { $problems.Add('The duration must be at least 1 minute') }
        $dayOfMonth = & $num 'DayOfMonth' $row.DayOfMonth 1 1 31
        $recurCount = & $num 'RecurCount' $row.RecurCount 1 1 99

        [PSCustomObject]@{
            CollectionID    = $collId
            CollectionName  = $collName
            WindowName      = if ($row.WindowName) { $row.WindowName } else { 'Maintenance Window' }
            RecurrenceType  = & $pick 'RecurrenceType' $row.RecurrenceType 'Weekly' $recurrenceTypes
            StartHour       = $startHour
            StartMinute     = $startMinute
            DurationHours   = $durHours
            DurationMinutes = $durMinutes
            WindowType      = & $pick 'WindowType' $row.WindowType 'Any' $windowTypes
            DayOfWeek       = & $pick 'DayOfWeek' $row.DayOfWeek 'Sunday' $days
            WeekOrder       = & $pick 'WeekOrder' $row.WeekOrder 'First' $weekOrders
            DayOfMonth      = $dayOfMonth
            RecurCount      = $recurCount
            IsUtc           = if ($row.IsUtc) { [bool]($row.IsUtc -eq 'true' -or $row.IsUtc -eq '1') } else { $false }
            Valid           = ($problems.Count -eq 0)
            Error           = ($problems -join '; ')
        }
    }

    return $preview
}

function Save-MwmWindow {
    <#
    .SYNOPSIS
        Creates, updates or renames one maintenance window as one change: the work of the New and Edit Window dialog.
    .DESCRIPTION
        ConfigMgr keys a window by its name, so a rename deletes the old window and creates the new one. The two calls
        run together: nothing stops between them, and a failure after the delete says that the old window is gone.
    .OUTPUTS
        Ok and Message. Ok is false when the dialog must stay open (nothing changed) or when the rename lost the window.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The dialog button is the confirmation.')]
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][string]$CollectionName,
        [Parameter(Mandatory)][string]$Name,
        [string]$OriginalName,
        # The ScheduleId of the window that an edit changes. An edit without it changes nothing.
        [string]$ScheduleId,
        [switch]$IsEdit,
        [Parameter(Mandatory)][System.Collections.IDictionary]$ScheduleState,
        [Parameter(Mandatory)][datetime]$StartTime,
        [string]$ApplyTo = 'Any',
        [bool]$IsEnabled = $true
    )
    $st = $ScheduleState
    if ($st.Recurrence -eq 'PatchTuesday') {
        $schedule = New-PatchTuesdaySchedule -OffsetDays $st.PatchTuesdayOffset `
            -StartHour $st.Hour -StartMinute $st.Minute `
            -DurationHours $st.DurationHours -DurationMinutes $st.DurationMinutes
    } else {
        # The editor names the first choice 'One-time'. The schedule layer names it 'OneTime'.
        $recurrenceType = if ($st.Recurrence -eq 'One-time') { 'OneTime' } else { $st.Recurrence }
        $schedule = New-WindowSchedule -RecurrenceType $recurrenceType `
            -StartTime $StartTime `
            -DurationHours $st.DurationHours -DurationMinutes $st.DurationMinutes `
            -DayOfWeek ([System.DayOfWeek]$st.DayOfWeek) `
            -WeekOrder $st.WeekOrder `
            -DayOfMonth $st.DayOfMonth
    }
    if (-not $schedule) { return @{ Ok = $false; Message = 'Schedule creation returned null.' } }

    if ($IsEdit -and [string]::IsNullOrWhiteSpace($ScheduleId)) {
        return @{ Ok = $false; Message = 'The window has no ScheduleId. Refresh the list and try again. Nothing changed.' }
    }

    if (-not $IsEdit) {
        $skipped = $false
        $result = New-ManagedMaintenanceWindow -CollectionId $CollectionId -Name $Name `
            -Schedule $schedule -ApplyTo $ApplyTo -IsEnabled $IsEnabled -IsUtc $st.IsUtc -Skipped ([ref]$skipped)
        if ($skipped) { return @{ Ok = $false; Message = ('Skipped, a window with this name exists on {0}. Nothing changed.' -f $CollectionName) } }
        if ($null -eq $result) { return @{ Ok = $false; Message = 'Create returned null -- check log for details.' } }
        return @{ Ok = $true; Message = ('Created maintenance window "{0}" on {1}' -f $Name, $CollectionName) }
    }
    if ($OriginalName -and $OriginalName -ne $Name) {
        # Check the new name before the delete. A rename to a taken name must keep the old window.
        try { $taken = Test-MwmWindowNameTaken -CollectionId $CollectionId -Name $Name }
        catch {
            Write-Log ('Rename of "{0}" on {1} stopped: the windows of the collection could not be read: {2}' -f $OriginalName, $CollectionName, $_.Exception.Message) -Level ERROR
            return @{ Ok = $false; Message = 'Rename aborted: the existing windows could not be read. Nothing changed.' }
        }
        if ($taken) { return @{ Ok = $false; Message = ('Rename aborted: a window with the name "{0}" exists on {1}. Nothing changed.' -f $Name, $CollectionName) } }
        Write-Log ('Renaming "{0}" -> "{1}" on {2} (delete + recreate)' -f $OriginalName, $Name, $CollectionName)
        $removed = Remove-ManagedMaintenanceWindow -CollectionId $CollectionId -ScheduleId $ScheduleId -Confirm:$false
        if (-not $removed) { return @{ Ok = $false; Message = 'Rename aborted: failed to remove the old window.' } }
        # The user approved the whole rename: no second prompt may strand the window.
        $created = New-ManagedMaintenanceWindow -CollectionId $CollectionId -Name $Name `
            -Schedule $schedule -ApplyTo $ApplyTo -IsEnabled $IsEnabled -IsUtc $st.IsUtc -SkipNameCheck -Confirm:$false
        if ($null -eq $created) { return @{ Ok = $false; Message = 'Rename failed: old window deleted but new one did not create. Check log.' } }
        return @{ Ok = $true; Message = ('Renamed and updated "{0}" on {1}' -f $Name, $CollectionName) }
    }
    $updated = Set-ManagedMaintenanceWindow -CollectionId $CollectionId -ScheduleId $ScheduleId `
        -Schedule $schedule -ApplyTo $ApplyTo -IsEnabled $IsEnabled -IsUtc $st.IsUtc
    if (-not $updated) { return @{ Ok = $false; Message = 'The window was not updated -- check the log for details. The dialog stays open.' } }
    return @{ Ok = $true; Message = ('Updated maintenance window "{0}" on {1}' -f $Name, $CollectionName) }
}

function Copy-MaintenanceWindowToCollections {
    <#
    .SYNOPSIS
        Copies a maintenance window from one collection to multiple target collections.
        The source window is the one with the ScheduleId on the source collection. The copy refuses when no window
        or more than one window has the ScheduleId.
        Returns one result (CollectionID, Success, Error) per target. Under -WhatIf a target
        that is not processed has no result.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$SourceCollectionId,
        [Parameter(Mandatory)][string]$SourceScheduleId,
        [Parameter(Mandatory)][array]$TargetCollectionIds
    )

    Write-Log "Copying window with ScheduleId $SourceScheduleId from $SourceCollectionId to $($TargetCollectionIds.Count) collections"

    $source = Resolve-MwmWindow -CollectionId $SourceCollectionId -ScheduleId $SourceScheduleId
    if (-not $source.Window) { return @() }
    $srcWindow = $source.Window
    $SourceWindowName = [string]$srcWindow.Name

    $results = [System.Collections.ArrayList]::new()

    foreach ($targetId in $TargetCollectionIds) {
        if (-not $PSCmdlet.ShouldProcess($targetId, "Copy maintenance window '$SourceWindowName'")) { continue }
        try {
            # Re-create the schedule from the source window's schedule string
            $schedule = Convert-CMSchedule -ScheduleString $srcWindow.ServiceWindowSchedules -ErrorAction Stop

            $params = @{
                CollectionId = $targetId
                Name         = $srcWindow.Name
                Schedule     = $schedule
                ApplyTo      = switch ([int]$srcWindow.ServiceWindowType) {
                    4 { 'SoftwareUpdatesOnly' }
                    5 { 'TaskSequencesOnly' }
                    default { 'Any' }
                }
                IsEnabled    = [bool]$srcWindow.IsEnabled
                IsUtc        = [bool]$srcWindow.IsGMT
                ErrorAction  = 'Stop'
            }

            New-CMMaintenanceWindow @params | Out-Null

            [void]$results.Add([PSCustomObject]@{
                CollectionID = $targetId
                Success      = $true
                Error        = ''
            })
        }
        catch {
            [void]$results.Add([PSCustomObject]@{
                CollectionID = $targetId
                Success      = $false
                Error        = $_.Exception.Message
            })
        }
    }

    $successCount = @($results | Where-Object { $_.Success }).Count
    Write-Log "Copied window to $successCount of $($TargetCollectionIds.Count) target collections"
    return $results
}

function Set-BulkWindowEnabled {
    <#
    .SYNOPSIS
        Enables or disables maintenance windows across collections.
        Returns one result (CollectionID, WindowName, ScheduleId, Success, Error) per window. Under
        -WhatIf a window that is not processed has no result.
    .DESCRIPTION
        Each record names its window by CollectionID and ScheduleId. A record without a ScheduleId, a record whose
        ScheduleId matches no window or more than one window is refused, and the run goes on with the next record.
        The function passes the selected window object to Set-CMMaintenanceWindow, never a name.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$WindowRecords,
        [Parameter(Mandatory)][bool]$Enabled
    )

    $stateStr = if ($Enabled) { 'Enabling' } else { 'Disabling' }
    Write-Log "$stateStr $($WindowRecords.Count) maintenance windows..."

    $results = [System.Collections.ArrayList]::new()
    # One read for each collection, not one for each window.
    $windowsByCollection = @{}

    foreach ($rec in $WindowRecords) {
        if (-not $PSCmdlet.ShouldProcess("$($rec.CollectionID) / $($rec.ScheduleId)", $stateStr)) { continue }
        try {
            $collId = [string]$rec.CollectionID
            if (-not $windowsByCollection.ContainsKey($collId)) {
                $windowsByCollection[$collId] = @(Get-CMMaintenanceWindow -CollectionId $collId -ErrorAction Stop)
            }
            $target = Resolve-MwmWindow -CollectionId $collId -ScheduleId ([string]$rec.ScheduleId) -Windows $windowsByCollection[$collId]
            if (-not $target.Window) { throw $target.Error }

            Set-CMMaintenanceWindow -CollectionId $collId -MaintenanceWindow $target.Window -IsEnabled $Enabled -ErrorAction Stop

            [void]$results.Add([PSCustomObject]@{
                CollectionID = $rec.CollectionID
                WindowName   = [string]$target.Window.Name
                ScheduleId   = [string]$rec.ScheduleId
                Success      = $true
                Error        = ''
            })
        }
        catch {
            [void]$results.Add([PSCustomObject]@{
                CollectionID = $rec.CollectionID
                WindowName   = $rec.WindowName
                ScheduleId   = [string]$rec.ScheduleId
                Success      = $false
                Error        = $_.Exception.Message
            })
        }
    }

    $successCount = @($results | Where-Object { $_.Success }).Count
    Write-Log "$stateStr complete: $successCount of $($WindowRecords.Count) succeeded"
    return $results
}

# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------

function ConvertTo-WindowDataTable {
    <#
    .SYNOPSIS
        Builds a DataTable of text columns from window objects, for the export functions.
    .DESCRIPTION
        Columns names the columns and their order. Without Columns the table has the
        columns of the Maintenance Windows grid. The column Enabled reads IsEnabled when the
        object has no Enabled property. A missing property or a null value is an empty cell.
    #>
    param(
        [AllowNull()][AllowEmptyCollection()][object[]]$Objects,
        [string[]]$Columns
    )
    $items = @($Objects | Where-Object { $null -ne $_ })
    if (-not $Columns -or $Columns.Count -eq 0) {
        $Columns = 'CollectionName', 'CollectionID', 'WindowName', 'Type', 'Recurrence', 'Schedule', 'Duration', 'NextOccurrence', 'Enabled'
    }
    $table = New-Object System.Data.DataTable
    foreach ($c in $Columns) { [void]$table.Columns.Add([string]$c, [string]) }
    foreach ($item in $items) {
        $row = $table.NewRow()
        foreach ($c in $Columns) {
            $p = $item.PSObject.Properties[$c]
            if (-not $p -and $c -eq 'Enabled') { $p = $item.PSObject.Properties['IsEnabled'] }
            $row[[string]$c] = if ($p -and $null -ne $p.Value) { [string]$p.Value } else { [DBNull]::Value }
        }
        [void]$table.Rows.Add($row)
    }
    return , $table
}

function Export-MaintenanceWindowsCsv {
    <#
    .SYNOPSIS
        Exports a DataTable, or window objects, to CSV.
    .DESCRIPTION
        Pass -DataTable, or pass -Windows with an optional -Columns list.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Table')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Table')][System.Data.DataTable]$DataTable,
        [Parameter(Mandatory, ParameterSetName = 'Objects')][AllowNull()][AllowEmptyCollection()][object[]]$Windows,
        [Parameter(ParameterSetName = 'Objects')][string[]]$Columns,
        [Parameter(Mandatory)][string]$OutputPath
    )

    if ($PSCmdlet.ParameterSetName -eq 'Objects') { $DataTable = ConvertTo-WindowDataTable -Objects $Windows -Columns $Columns }

    $parentDir = Split-Path -Path $OutputPath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    $rows = @()
    foreach ($row in $DataTable.Rows) {
        $obj = [ordered]@{}
        foreach ($col in $DataTable.Columns) {
            $obj[$col.ColumnName] = $row[$col.ColumnName]
        }
        $rows += [PSCustomObject]$obj
    }

    $rows | Export-Csv -LiteralPath $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Log "Exported CSV to $OutputPath"
}

function Export-MaintenanceWindowsHtml {
    <#
    .SYNOPSIS
        Exports a DataTable, or window objects, to a styled HTML report.
    .DESCRIPTION
        Pass -DataTable, or pass -Windows with an optional -Columns list. Every value, column
        name and the title is HTML-encoded.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Table')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Table')][System.Data.DataTable]$DataTable,
        [Parameter(Mandatory, ParameterSetName = 'Objects')][AllowNull()][AllowEmptyCollection()][object[]]$Windows,
        [Parameter(ParameterSetName = 'Objects')][string[]]$Columns,
        [Parameter(Mandatory)][string]$OutputPath,
        [string]$ReportTitle = 'Maintenance Windows Report'
    )

    if ($PSCmdlet.ParameterSetName -eq 'Objects') { $DataTable = ConvertTo-WindowDataTable -Objects $Windows -Columns $Columns }

    $parentDir = Split-Path -Path $OutputPath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    $css = @(
        '<style>',
        'body { font-family: "Segoe UI", Arial, sans-serif; margin: 20px; background: #fafafa; }',
        'h1 { color: #0078D4; margin-bottom: 4px; }',
        '.summary { color: #666; margin-bottom: 12px; font-size: 0.9em; }',
        'table { border-collapse: collapse; width: 100%; margin-top: 12px; }',
        'th { background: #0078D4; color: #fff; padding: 8px 12px; text-align: left; font-size: 13px; }',
        'td { padding: 6px 12px; border-bottom: 1px solid #e0e0e0; font-size: 13px; }',
        'tr:nth-child(even) { background: #f5f5f5; }',
        'tr:hover { background: #e8f0fe; }',
        '.type-general { color: #0078D4; font-weight: bold; }',
        '.type-updates { color: #107C10; font-weight: bold; }',
        '.type-osd { color: #CA5010; font-weight: bold; }',
        '.disabled { color: #999; font-style: italic; }',
        '</style>'
    ) -join "`r`n"

    # HtmlEncode every site-derived string: names with angle brackets or ampersands
    # otherwise corrupt the report markup.
    $headerRow = ($DataTable.Columns | ForEach-Object { "<th>$([System.Net.WebUtility]::HtmlEncode($_.ColumnName))</th>" }) -join ''

    $bodyRows = foreach ($row in $DataTable.Rows) {
        $cells = foreach ($col in $DataTable.Columns) {
            $val = [string]$row[$col.ColumnName]
            $class = ''

            if ($col.ColumnName -eq 'Type') {
                $class = switch -Wildcard ($val) {
                    'General'           { ' class="type-general"' }
                    'Software Updates'  { ' class="type-updates"' }
                    'Task Sequences'    { ' class="type-osd"' }
                    default             { '' }
                }
            }
            elseif ($col.ColumnName -eq 'Enabled' -and $val -eq 'False') {
                $class = ' class="disabled"'
            }

            "<td$class>$([System.Net.WebUtility]::HtmlEncode($val))</td>"
        }
        "<tr>$($cells -join '')</tr>"
    }

    $html = @(
        '<!DOCTYPE html>',
        '<html><head><meta charset="utf-8"><title>' + [System.Net.WebUtility]::HtmlEncode($ReportTitle) + '</title>',
        $css,
        '</head><body>',
        "<h1>$([System.Net.WebUtility]::HtmlEncode($ReportTitle))</h1>",
        "<div class='summary'>Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Windows: $($DataTable.Rows.Count)</div>",
        "<table><thead><tr>$headerRow</tr></thead>",
        "<tbody>$($bodyRows -join "`r`n")</tbody></table>",
        '</body></html>'
    ) -join "`r`n"

    Set-Content -LiteralPath $OutputPath -Value $html -Encoding UTF8
    Write-Log "Exported HTML to $OutputPath"
}

# Keeps the previous name working for callers outside this repository.
Set-Alias -Name 'Apply-WindowTemplate' -Value 'New-WindowFromTemplate'
