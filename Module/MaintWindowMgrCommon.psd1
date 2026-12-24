@{
    RootModule        = 'MaintWindowMgrCommon.psm1'
    ModuleVersion     = '2026.12.24.0036'
    GUID              = 'a1d2e3f4-5678-9abc-def0-123456789abc'
    Author            = 'Jason Ulbright'
    Description       = 'Maintenance window management for Configuration Manager device collections.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Logging and CM connection come from the vendored SuiteCommon
        # module (Lib\SuiteCommon), imported globally by the root module.

        # Data Retrieval
        'Get-AllMaintenanceWindows'
        'Get-CollectionMaintenanceWindows'
        'Get-DeviceCollectionSummary'
        'Get-CollectionsWithoutWindows'
        'ConvertTo-HumanSchedule'
        'Get-NextOccurrences'

        # Folder hierarchy (SMS_ObjectContainerNode)
        'Get-CMCollectionFolderTree'
        'Get-CMCollectionFolderMap'

        # CRUD
        'New-ManagedMaintenanceWindow'
        'Set-ManagedMaintenanceWindow'
        'Remove-ManagedMaintenanceWindow'
        'Resolve-MwmWindow'
        'Test-MwmWindowNameTaken'

        # Schedule Helpers
        'New-WindowSchedule'
        'Get-PatchTuesday'
        'New-PatchTuesdaySchedule'

        # Templates
        'Get-WindowTemplates'
        'Save-WindowTemplate'
        'Remove-WindowTemplate'
        'New-WindowFromTemplate'
        'Save-MwmWindow'

        # Bulk Operations
        'Import-MaintenanceWindowsCsv'
        'Copy-MaintenanceWindowToCollections'
        'Set-BulkWindowEnabled'

        # Site data
        'Resolve-MwmReportsPath'

        # Export
        'Export-MaintenanceWindowsCsv'
        'Export-MaintenanceWindowsHtml'
    )

    CmdletsToExport   = @()
    VariablesToExport  = @()
    AliasesToExport    = @('Apply-WindowTemplate')
}
