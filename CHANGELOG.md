# Changelog

## [Unreleased]

### Fixed

- Never remove or change the capture lock of another owner.
- Stop a guide capture that loses its lock, and keep other files.
- Clean up without an error when the capture lock file is removed.
- Keep app run output out of the guard tests.
- Remove test stubs correctly in Windows PowerShell 5.1.

## [2026.12.24.0036] - 2026-12-24

## 11 fixes for window changes by ID, duplicate names and CSV export

### Changed

- Select a window by its ScheduleId, not its name, for every change.
- Refuse to remove a window when another window on the collection has its name.
- Show the count of windows in the Remove confirm dialog.
- Skip a collection that has a window with the template name. The result says so.
- Skip a new window or a rename when the collection has a window with that name.
- Warn in the Remove dialog when more than one window has the name.
- Add a quote before a CSV cell that starts like a formula.
- Replace the CSV file in one step, so an interrupted export keeps the old file.

### Fixed

- Restart the tool correctly when its folder name has a space.
- Keep a lone minus or plus sign in a CSV cell without a quote.
- Show only the write error when a CSV export path has an illegal character.

## [2026.12.19.0035] - 2026-12-19

## Filter lists and recurrence choices use Title Case

### Changed

- Write filter list entries, recurrence and window type choices and file types in Title Case.
- Update the guide images.
- Update the shared library.

## [2026.12.14.0034] - 2026-12-14

## The guide images show the current application

### Changed

- Retake the guide images with the current application.

## [2026.12.12.0033] - 2026-12-12

## 1 change: an updated shared library

### Changed

- Update the shared library copy. It can give the text of an error code.

## [2026.12.12.0032] - 2026-12-12

## 25 tooltips reworded or added in Maintenance Window Manager

### Changed

- Reword 10 tooltips so they use the same words as the other tools.
- Add tooltips to 15 controls that had none.
- Say "dialog" in the tips of the dialog buttons, and name ConfigMgr in the ID tip.

## [2026.12.07.0031] - 2026-12-07

## 0 internal references left in the lexicon copy

### Changed

- Remove internal references from the lexicon copy.
- Load the shared library under a portable PowerShell 7.

## [2026.12.07.0030] - 2026-12-07

## Drops 6 more secret names when site data is copied

### Changed

- Drop six more secret names from the shared site file copy.

## [2026.12.05.0029] - 2026-12-05

## 10 fixes: the connection works with a site saved twice

### Fixed

- Connect when the ConfigMgr console saved one site twice.
- Keep a drive for the other form of the server name only when confirmed.
- Name the site server in the connection log line.
- Reconnect when SUITE_CM_PROVIDER names another server and no provider is given.
- Refuse a connection to another site than the one asked for.
- Reconnect when the site drive names another server than the provider.
- Write the shared site file from one process at a time.
- Report a save that could not update the shared site file.
- Retry old site data after a conflict, and keep files already copied.
- Write a warning to the log when settings are not saved completely.

## [2026.12.01.0028] - 2026-12-01

## 5 changes: window changes run in the background with Cancel

### Added

- Add tooltips for the dialog buttons that had none.

### Changed

- Run create, edit, rename, delete, enable, disable and apply template in the background with Cancel.
- Stop Apply Template before the next collection on Cancel and list collections without a window.
- Make no site connection on the window thread after Refresh.

### Fixed

- Say the window was not changed when an enable, disable or delete site call fails.

## [2026.11.22.0027] - 2026-11-22

## 1 change: reports and site settings per site

### Changed

- Keep reports and site settings per site under the data folder.

## [2026.11.20.0026] - 2026-11-20

## 6 changes: two-query window load, ConfigMgr wording, tooltips, safer capture tool

### Changed

- Use ConfigMgr terms in the README, guide headings, help text and console error message.
- Use select in the README steps and the log pane start message.
- Add tooltips to buttons and fields.

### Fixed

- Load the maintenance windows and collections with two queries, not one call per collection.
- Show the current status text in the guide image of the window after a restart.
- Stop only the processes the capture tool started, not other PowerShell windows.

## [2026.11.18.0025] - 2026-11-18

## 11 changes: window reads with retry and notes, Cancel, 1080p layout

### Changed

- Retake all guide images and the README image at 1080p, both themes.
- Compact density for a 1080p work area: 36 px sidebar, 26 px controls, 24 px rows.
- Open maximized on first start; capture the maximized window, the work area of a 1080p screen.
- Share the free height of the Windows view between the grid and the detail pane.
- Guide capture reports a verdict and lists guide images that no capture run produced.

### Fixed

- Draw grid column headers in the case of their text (Title Case), not in capitals. A window test reads the drawn header text of every view in both themes.
- Add a guard that every button of the vendored SuiteCommon dialogs takes ThemedButtonStyle, and vendor the dialogs that do.
- Vendor SuiteCommon with the atomic settings save: the settings file is written to a temp file and replaced in one step, so a failed write cannot leave it truncated.
- Capture tool lock follows D-16: the lock text is owner|pid|start, a lock is stale only after 30 minutes with no running owner process, a live owner lock is never removed, a removed lock is reported, and the holder refreshes it.

### Added

- Add the capture lock test, and drop the stale inactive title bar note from the test plan.
- Add a Cancel button to the progress overlay of the load: it stops the running read without blocking the window, drops the background runspace and leaves the data of the last load as it was.

## [2026.11.15.0024] - 2026-11-15

## 3 disabled controls now dim

### Changed

- Treat disabled controls as exempt from 4.5:1 text contrast and require them to look dimmed.
- Dim disabled text boxes and combo boxes by opacity, like the shared buttons.

## [2026.11.15.0023] - 2026-11-15

## 29 guide images and the README image retaken with blue pressed buttons

### Added

- Check dialog bodies and title bars against the theme in the window tests.
- Close stray windows after every window test call, with a guard test.
- Map the README image to the capture, with a sync script and a guard test.

### Changed

- Draw pressed and hover buttons in blue with the shared SuiteCommon button templates.
- Sync the vendored SuiteCommon: light blue inactive title bar with dark caption text.
- Retake every guide image and the README image with the new buttons and title bar.

## [2026.11.14.0022] - 2026-11-14

## 20 guide images retaken with the current dialog chrome

### Changed

- Retake the guide images with the current dialog chrome of SuiteCommon.
- Draw the confirmation dialog buttons with a 1 px border.
- Sync the vendored SuiteCommon.

### Added

- Add window tests for the button states and for the chrome of every dialog.
- Add a Title Case guard for window titles, headers, field titles and button texts.

### Fixed

- Share one STA session across the window test files, so Pester runs do not hang.

## [2026.11.14.0021] - 2026-11-14

## 1 px gray border on every button in both themes

### Changed

- Retake the guide images with the 1 px gray button borders.

### Fixed

- Show button borders at 1 px in gray, not in the text color.
- Add guards for button styles, muted text brushes and the dialog theme call.
- Make PowerShell sources and the files they read plain ASCII, with an encoding guard.

## [2026.11.14.0020] - 2026-11-14

## 4.5:1 or more contrast on the inactive title bar in both themes

### Changed

- Show the inactive title bar text at 4.5:1 contrast or more in both themes.
- Show text boxes, combo boxes and grid headers with the shared border and disabled-text styles.
- Let the window tests show their windows at 80,80 when SUITE_VISIBLE_WINDOWS is 1.
- Refresh the vendored SuiteCommon library to release 2026.11.13.0083.

## [2026.11.13.0019] - 2026-11-13

## 1 footer style for the status text and the site text

### Added

- Show the site code and the SMS Provider in the footer as one text, for example `Site MCM`, a middle dot, and `cm01.contoso.com`. The footer shows `Site not set` while a value is empty. Select the text to open Options.
- Add a guard test for the footer: one status element, no font setting on it, the footer calls, and no editable site field outside Options.

### Changed

- Replace the bold 14 pt site code and SMS Provider titles and the 12 pt site code in the footer with the one footer style of SuiteCommon. The status text no longer sets its own font size.
- Refresh the vendored SuiteCommon library to release 2026.11.13.0082.
- Retake the user guide images and the README screenshot.

### Fixed

- Show page headers, status and About text in the normal weight, not bold.
- Add a guard test that fails when text other than a field title is bold.

## [2026.11.12.0018] - 2026-11-12

## 1 shared button style for every button, with a 3:1 dark border

### Fixed

- Show white text on every blue background in the light theme: selected grid rows, highlighted list items and the buttons of the window and the dialogs.
- Use one primary and one secondary dialog button style, defined once in MainWindow.xaml. The secondary style (Cancel, Browse...) has a gray fill, the theme text color and a visible border.
- Use theme brushes only in the sidebar button styles. The sidebar buttons keep their look in both themes.
- Show the Site Code and SMS Provider titles in bold at 14 pt in the Options dialog and in the status bar, in both themes. The values keep the body style.
- Show field labels and titles in bold. Use Title Case for the Log Output label, the Next 5 Occurrences tab and label, the Built-In column and the Duration Minutes label.
- Use one short sentence for each tooltip, in ConfigMgr terms. Use the term SMS Provider in every text.
- Show no raw exception text in the window. The log file has the details.
- Raise the border of the buttons in the dark theme to 3:1 contrast.

### Added

- Add Theme.Guard.Tests.ps1 and ThemeGuardHelpers.ps1. They check the white text on blue, the equal fonts in both themes, the bold titles, the shared button style, the color literals, the raw exception text and the banned words.
- Add the -OutDir parameter to the capture tool. The tool now uses its own lab folder, its own task name and a lock file, and it never deletes C:\guide.

### Changed

- Refresh the vendored SuiteCommon library to release 2026.11.11.0080 with the later border change.
- Show the site code and the SMS Provider at the right end of the status bar.
- Retake the guide images in both themes.

## [2026.11.07.0017] - 2026-11-07

## 1 opt-in decides whether window tests run

### Changed

- Run window tests only when the SUITE_ALLOW_WINDOW_TESTS opt-in is set.
- Remove the ComputerName parameter from Test-WindowTestsAllowed.
- Print one skip line from Invoke-Checks.ps1 when the opt-in is not 1.
- Check each top-level Describe from the syntax tree in WindowGuard.Tests.ps1.

## [2026.11.07.0016] - 2026-11-07

## 1 shared library refresh and window tests that cannot steal focus

### Added

- Add a guard to the window tests. They open a window only when the variable SUITE_ALLOW_WINDOW_TESTS is 1, and never on the development computer. Without it, they report Skipped with the reason. The window session also refuses to start where the guard says no. The CI workflow sets the variable.
- Add Tests/WindowGuard.Tests.ps1. It tests the guard and checks that every window test file applies it to each top-level Describe.

### Changed

- Update the shared library SuiteCommon to 2026.11.07.0075.
- Print one line from Invoke-Checks.ps1 when the window tests are skipped. The run still passes.

## [2026.11.07.0015] - 2026-11-07

## 3 fixes and a user guide

### Fixed

- Show the preview of the schedule editor for the selected day. A weekly schedule used the weekday of the start date and ignored the Day of Week list, a monthly schedule ignored the Day of Month and the Week Order, and later months kept the day of the first month. The day 0 and the week order Last now work. The window that the tool creates fired on the selected day, so the preview was wrong.
- Show the tab headers in the theme text color, bold when selected, at size 13. The unselected headers failed the 4.5:1 contrast test and the MahApps default size of 26 made them much larger than the other text.
- Remove the hint to configure the site and click Refresh from the page header of the Windows view. It stayed after the connection.

### Added

- Add the user guide (docs/index.md) with images of the running window.
- Add tools/guide-capture, one command that regenerates every image of the guide on a lab computer.

## [2026.11.06.0014] - 2026-11-06

## 12 fixes in window durations, templates, exports and imports

### Fixed

- Keep the minutes of a window duration. A duration of 1 hour 30 minutes was saved as 1 hour, and a count of minutes above 59 was stored wrong by the site. The schedule now gets whole hours, and the minutes are set on the schedule.
- Fix Export CSV and Export HTML. The buttons called the export functions with a parameter that they did not have, so every export failed.
- Encode names in the HTML export. A collection name with < or & broke the report markup.
- Check each row in Import-MaintenanceWindowsCsv. A text number threw a raw error, and an hour of 99 or a day named Funday passed as valid. Each row now has Valid and Error.
- Keep both templates when two names give the same file name (Patch + 7 and Patch - 7). The second replaced the first. A device-like name (CON, NUL) gets a safe file name.
- Refuse to delete a file that is not a .json template in Remove-WindowTemplate.
- Read the template files as UTF-8, and skip an empty template file with a warning.
- Show the whole Templates button row at 1024 pixels wide. Delete and Apply were cut off. The row now wraps. Get-CollectionsWithoutWindows accepts a null window.
- Keep the day of the month for a monthly window that starts on the 31st. The next dates were Feb 28 and then Mar 28; they are now Feb 28 and Mar 31.
- Replace the template file that holds a name when its first file is gone. A second file with the same name no longer appears.
- Keep a rename from leaving a window deleted: the new window is created without a second prompt after you approved the rename. A declined edit keeps the dialog open.
- Create windows from a template without a prompt for each collection after you approved the template.

### Added

- Support -WhatIf and -Confirm in every function of the module that changes the site or a template file.
- Export-MaintenanceWindowsCsv and Export-MaintenanceWindowsHtml accept -Windows and -Columns as well as -DataTable.

## [2026.10.25.0013] - 2026-10-25

## 1 fix

### Fixed

- Fix the collection picker returning a selection when closed with X.

## [2026.10.12.0012] - 2026-10-12

## 1 PowerShell 7 fix

### Fixed

- Keep the PowerShell 7 module roots when the tool runs under PowerShell 7.

## [2026.10.11.0011] - 2026-10-11

## 1 window fix

### Fixed

- Double-click the title bar to maximize or restore the window.

## [2026.10.11.0010] - 2026-10-11

## 1 suite update notice

### Added

- Show a notice when a newer suite release is available; the launcher installs it.

All notable changes to Maintenance Window Manager are documented in this
file.

## [2026.10.07.0009] - 2026-10-07

### Changed

- Sync the shared SuiteCommon module to 2026.10.07.0049.

## [2026.09.21.0008] - 2026-09-21

### Fixed

- Use the site code and provider from the suite launcher when the tool has none saved.

### Changed

- Update the README screenshot.

## [2026.09.21.0007] - 2026-09-21

### Changed

- Use the product name Configuration Manager in the application and the documentation.
- Use date versions.
- Update the shared SuiteCommon module to 2026.09.21.0031.

## [1.2.3] - 2026-09-04

### Fixed

- **Version labels read the script header.** The sidebar version and the
  About panel carried literal version strings that no release updated;
  both now read the entry script's `Version` header at startup, so the
  window always names the version that is actually installed.

## [1.2.2] - 2026-09-04

### Changed

- **Vendored `SuiteCommon` 0.4.3.** The module repairs the process
  PSModulePath at import: a Windows PowerShell process launched from
  PowerShell 7 inherits the 7.x module directories, and the background
  runspace opened later autoloaded a Microsoft.PowerShell.Utility without
  Get-FileHash or ConvertFrom-Json, so background operations failed with
  an unrelated "term not recognized". A background runspace whose module
  import fails is disposed and the original error thrown instead of being
  returned as an opened but unusable worker.

## [1.2.1] - 2026-08-16

### Changed

- **Vendored `SuiteCommon` 0.3.2.** Window restore applies the saved
  geometry before maximizing, so un-maximizing returns to the saved size
  instead of the XAML defaults; background runspace bootstrap failures
  are named in the log instead of surfacing later as an unrelated
  "term not recognized".

## [1.2.0] - 2026-08-16

### Changed

- **Window chrome, theming, dialogs, background-work, and the collection
  widgets now come from the vendored `SuiteCommon` module** (0.3.0).
  The confirm dialog and collection picker/tree are the shared
  implementations (confirm call sites pass their owner explicitly).
  Behavior gains: hook state no longer leaks on window close, a
  maximized close persists the pre-maximize geometry, an off-screen
  saved position clamps into the nearest monitor, background teardown no
  longer blocks the UI thread, and the collection tree's filtered-count
  status line no longer receives a stray boolean ahead of the count.

## [1.1.0] - 2026-08-14

### Changed

- **Shared plumbing moved to the vendored `SuiteCommon` module.** Logging
  (`Initialize-Logging`, `Write-Log`) and CM site connection
  (`Connect-CMSite`, `Disconnect-CMSite`, `Test-CMConnection`) now load
  from `Lib\SuiteCommon\`, shared across the tool suite and synced from
  the suite-core repository instead of hand-edited per repo. Behavior is
  unchanged - same log format, same connection flow - and the connection
  gains provider rebind when the configured SMS Provider changes plus
  rebuild of a stale drive whose provider connection died.

## [1.0.0] - 2026-05-02

Maintenance Window Manager is a MahApps.Metro WPF desktop tool for
auditing, creating, editing, and bulk-applying MECM device collection
maintenance windows. Extract the zip and run `start-maintenancewindowmgr.ps1`.

### Features

- **Windows view** -- master-detail grid of every maintenance window
  across every device collection: glyph status (enabled vs muted),
  Collection, Window, Type, Recurrence, human-readable Schedule,
  Duration, Next Occurrence. Filter by collection or window name.
  Status filter (All / Enabled only / Disabled only / SoftwareUpdates
  only / TaskSequences only). Detail panel tabs: Properties, projected
  Next 5 occurrences. Action bar: New Window..., Edit..., Toggle
  Enabled, Remove...
- **Coverage view** -- per-collection gap analysis grid: Name,
  Collection ID, Members, Window count, Built-in flag. Glyph: check
  for collections with at least one window, warn for those with zero.
  Multi-select rows + "Apply Template..." for bulk schedule rollout.
- **Templates view** -- ships 5 baseline templates (Daily After Hours,
  Monthly First Saturday, Patch Tuesday +3 days, Patch Tuesday +7
  days, Weekly Sunday 2 AM). New Template / Edit / Delete / Apply.
- **Schedule Editor** -- inline reusable component embedded in New
  Window, Edit Window, and Template Editor dialogs. Recurrence:
  One-time / Daily / Weekly / Monthly-by-Date / Monthly-by-Weekday /
  Patch Tuesday +N days. Auto-toggling subpanels per recurrence. Live
  next-5-occurrences preview that updates on every keystroke. UTC
  flag.
- **Tree-picker collection selection** -- folder hierarchy from
  `SMS_ObjectContainerNode` so the picker scales to thousands of
  collections nested under console folders. Used in New Window,
  Apply Template (single + bulk), and any other collection-target
  control.
- **Edit Window with rename** -- editing a window's name re-keys it
  via delete + recreate (MECM keys windows by name). Same-name edits
  use the cheaper Set path.
- **Modal dialogs** -- New / Edit Maintenance Window, New / Edit
  Template, Apply Template (single + bulk), Remove confirmations,
  Options (Connection, About). All MetroWindow inline-XAML, theme-
  honoring, drag-fallback installed.
- **Core module** `MaintWindowMgrCommon.psm1` with 30 exported
  functions covering logging, CM connection, data retrieval, CRUD,
  schedule helpers (including Patch Tuesday calculation and offset
  scheduling), template management, bulk operations, folder-tree
  enumeration, and CSV / HTML export.
- **WPF brand alignment** -- MahApps.Metro shell with sidebar
  navigation, glyph status (no red/green for state), animated
  ProgressRing during refresh, log drawer, status bar, dark and
  light themes with runtime toggle, window-state persistence
  including legacy WinForms schema bridge.

### Stack

- PowerShell 5.1 + .NET Framework 4.7.2+
- WPF + MahApps.Metro 2.4.10 (vendored under `Lib/`)
- ConfigurationManager PowerShell module (CM console required on
  the host machine running this app)
