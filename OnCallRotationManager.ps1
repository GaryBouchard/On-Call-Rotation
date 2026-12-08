#requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic

Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class OnCallConsoleWindow {
    [DllImport("kernel32.dll")]
    public static extern IntPtr GetConsoleWindow();

    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr windowHandle, int command);
}
'@

Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class OnCallWindowTheme {
    [DllImport("dwmapi.dll")]
    public static extern int DwmSetWindowAttribute(IntPtr windowHandle, int attribute, ref int value, int valueSize);
}
'@

$consoleWindow = [OnCallConsoleWindow]::GetConsoleWindow()
if ($consoleWindow -ne [IntPtr]::Zero) {
    [void][OnCallConsoleWindow]::ShowWindow($consoleWindow, 0)
}

[System.Windows.Forms.Application]::EnableVisualStyles()

function Get-SystemThemePalette {
    $darkMode = $false
    if (-not [System.Windows.Forms.SystemInformation]::HighContrast) {
        try {
            $lightTheme = Get-ItemPropertyValue -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name 'AppsUseLightTheme' -ErrorAction Stop
            $darkMode = ([int]$lightTheme -eq 0)
        }
        catch { }
    }

    if ($darkMode) {
        return [pscustomobject]@{
            IsDark       = $true
            Back         = [System.Drawing.Color]::FromArgb(32, 32, 32)
            Fore         = [System.Drawing.Color]::FromArgb(240, 240, 240)
            InputBack    = [System.Drawing.Color]::FromArgb(45, 45, 48)
            InputFore    = [System.Drawing.Color]::White
            ButtonBack   = [System.Drawing.Color]::FromArgb(62, 62, 66)
            ButtonFore   = [System.Drawing.Color]::White
            StatusBack   = [System.Drawing.Color]::FromArgb(38, 58, 78)
            StatusFore   = [System.Drawing.Color]::White
        }
    }

    return [pscustomobject]@{
        IsDark       = $false
        Back         = [System.Drawing.SystemColors]::Control
        Fore         = [System.Drawing.SystemColors]::ControlText
        InputBack    = [System.Drawing.SystemColors]::Window
        InputFore    = [System.Drawing.SystemColors]::WindowText
        ButtonBack   = [System.Drawing.SystemColors]::Control
        ButtonFore   = [System.Drawing.SystemColors]::ControlText
        StatusBack   = [System.Drawing.SystemColors]::Info
        StatusFore   = [System.Drawing.SystemColors]::InfoText
    }
}

function Set-SystemTheme {
    param($Form, $StatusLabel)

    $palette = Get-SystemThemePalette
    $Form.BackColor = $palette.Back
    $Form.ForeColor = $palette.Fore

    $controls = [System.Collections.Generic.Queue[System.Windows.Forms.Control]]::new()
    foreach ($control in $Form.Controls) { $controls.Enqueue($control) }

    while ($controls.Count -gt 0) {
        $control = $controls.Dequeue()
        foreach ($child in $control.Controls) { $controls.Enqueue($child) }

        $control.BackColor = $palette.Back
        $control.ForeColor = $palette.Fore

        if ($control -is [System.Windows.Forms.TextBoxBase] -or
            $control -is [System.Windows.Forms.ListBox] -or
            $control -is [System.Windows.Forms.ComboBox] -or
            $control -is [System.Windows.Forms.DateTimePicker]) {
            $control.BackColor = $palette.InputBack
            $control.ForeColor = $palette.InputFore
        }
        elseif ($control -is [System.Windows.Forms.Button]) {
            $control.BackColor = $palette.ButtonBack
            $control.ForeColor = $palette.ButtonFore
            $control.UseVisualStyleBackColor = -not $palette.IsDark
            $control.FlatStyle = if ($palette.IsDark) { 'Flat' } else { 'Standard' }
        }
    }

    $StatusLabel.BackColor = $palette.StatusBack
    $StatusLabel.ForeColor = $palette.StatusFore

    if ($Form.IsHandleCreated) {
        $darkTitleBar = if ($palette.IsDark) { 1 } else { 0 }
        $result = [OnCallWindowTheme]::DwmSetWindowAttribute($Form.Handle, 20, [ref]$darkTitleBar, 4)
        if ($result -ne 0) {
            [void][OnCallWindowTheme]::DwmSetWindowAttribute($Form.Handle, 19, [ref]$darkTitleBar, 4)
        }
    }
}

$script:Outlook = $null
$script:Namespace = $null
$script:CalendarFolder = $null
$script:CalendarStoreId = $null

function Ensure-OutlookConnection {
    if ($null -ne $script:Outlook) { return }
    try {
        $script:Outlook = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
    }
    catch {
        $script:Outlook = New-Object -ComObject Outlook.Application
    }
    $script:Namespace = $script:Outlook.GetNamespace('MAPI')
}

function Release-ComObject {
    param($Object)
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object)
    }
}

function Find-CalendarFolders {
    param($Folder, [string]$Name, [System.Collections.Generic.List[object]]$Matches)

    if ([string]$Folder.Name -eq $Name) {
        $Matches.Add([pscustomobject]@{
            EntryId = [string]$Folder.EntryID
            StoreId = [string]$Folder.StoreID
            Path    = [string]$Folder.FolderPath
        })
        return
    }

    $children = $Folder.Folders
    try {
        for ($index = 1; $index -le $children.Count; $index++) {
            $child = $children.Item($index)
            try {
                Find-CalendarFolders -Folder $child -Name $Name -Matches $Matches
            }
            finally {
                Release-ComObject $child
            }
        }
    }
    finally {
        Release-ComObject $children
    }
}

function Get-CalendarFoldersRecursive {
    param($Folder, [System.Collections.Generic.List[object]]$Calendars)

    try {
        if ([int]$Folder.DefaultItemType -eq 1 -or [string]$Folder.DefaultMessageClass -eq 'IPM.Appointment') {
            $path = [string]$Folder.FolderPath
            $Calendars.Add([pscustomobject]@{
                Name    = [string]$Folder.Name
                Path    = $path
                EntryId = [string]$Folder.EntryID
                StoreId = [string]$Folder.StoreID
                Display = $path
            })
        }
    }
    catch { }

    $children = $null
    try {
        $children = $Folder.Folders
        for ($index = 1; $index -le $children.Count; $index++) {
            [System.Windows.Forms.Application]::DoEvents()
            $child = $children.Item($index)
            try {
                Get-CalendarFoldersRecursive -Folder $child -Calendars $Calendars
            }
            finally {
                Release-ComObject $child
            }
        }
    }
    finally {
        Release-ComObject $children
    }
}

function Get-AvailableCalendars {
    Ensure-OutlookConnection
    $calendars = [System.Collections.Generic.List[object]]::new()
    $roots = $script:Namespace.Folders
    try {
        for ($index = 1; $index -le $roots.Count; $index++) {
            $root = $roots.Item($index)
            try {
                Get-CalendarFoldersRecursive -Folder $root -Calendars $calendars
            }
            finally {
                Release-ComObject $root
            }
        }
    }
    finally {
        Release-ComObject $roots
    }
    return @($calendars | Sort-Object Path)
}

function Connect-CalendarSelection {
    param($Selection)
    if ($null -eq $Selection) { throw 'Select a calendar from the list.' }
    Ensure-OutlookConnection
    Release-ComObject $script:CalendarFolder
    $script:CalendarFolder = $script:Namespace.GetFolderFromID([string]$Selection.EntryId, [string]$Selection.StoreId)
    $script:CalendarStoreId = [string]$Selection.StoreId
    return [string]$Selection.Path
}

function Connect-Calendar {
    param([string]$CalendarName)

    if ([string]::IsNullOrWhiteSpace($CalendarName)) {
        throw 'Enter the calendar name.'
    }

    Ensure-OutlookConnection

    $matches = [System.Collections.Generic.List[object]]::new()
    $roots = $script:Namespace.Folders
    try {
        for ($index = 1; $index -le $roots.Count; $index++) {
            $root = $roots.Item($index)
            try {
                Find-CalendarFolders -Folder $root -Name $CalendarName.Trim() -Matches $matches
            }
            finally {
                Release-ComObject $root
            }
        }
    }
    finally {
        Release-ComObject $roots
    }

    if ($matches.Count -eq 0) {
        throw "Calendar '$CalendarName' was not found. Add the public-folder calendar to Outlook Favorites and try again."
    }
    if ($matches.Count -gt 1) {
        $paths = ($matches | ForEach-Object { $_.Path }) -join "`r`n"
        throw "More than one calendar has that name:`r`n`r`n$paths`r`n`r`nRename one or use a unique calendar name."
    }

    Release-ComObject $script:CalendarFolder
    $script:CalendarFolder = $script:Namespace.GetFolderFromID($matches[0].EntryId, $matches[0].StoreId)
    $script:CalendarStoreId = [string]$script:CalendarFolder.StoreID
    return $matches[0].Path
}

function Get-TechName {
    param([string]$Subject)
    $name = $Subject -replace '(?i)\s*[\p{Pd}]?\s*on\s+call.*$', ''
    return $name.Trim()
}

function Test-SevenDayOnCall {
    param($Item)
    if ([string]$Item.MessageClass -ne 'IPM.Appointment') { return $false }
    $start = [datetime]$Item.Start
    $end = [datetime]$Item.End
    if ([math]::Abs(($end - $start).TotalDays - 7) -ge 0.000001) { return $false }
    $subject = [string]$Item.Subject
    $location = [string]$Item.Location
    return ($subject -match '(?i)on\s+call' -or $location -match '(?i)on\s+call')
}

function Get-NextOccurrenceDate {
    param([datetime]$PatternStart, [int]$IntervalWeeks, [datetime]$EffectiveDate)
    if ($PatternStart.Date -ge $EffectiveDate.Date) { return $PatternStart.Date }
    $cycleDays = 7 * [math]::Max(1, $IntervalWeeks)
    $cycles = [math]::Ceiling(($EffectiveDate.Date - $PatternStart.Date).TotalDays / $cycleDays)
    $next = $PatternStart.Date.AddDays($cycles * $cycleDays)
    if ($next -lt $EffectiveDate.Date) { $next = $next.AddDays($cycleDays) }
    return $next
}

function Get-Rotation {
    param([datetime]$EffectiveDate)

    $entries = [System.Collections.Generic.List[object]]::new()
    $items = $script:CalendarFolder.Items
    try {
        for ($index = 1; $index -le $items.Count; $index++) {
            $item = $null
            $pattern = $null
            try {
                $item = $items.Item($index)
                if (-not (Test-SevenDayOnCall $item) -or -not [bool]$item.IsRecurring) { continue }

                $pattern = $item.GetRecurrencePattern()
                $patternStart = [datetime]$pattern.PatternStartDate
                $interval = [int]$pattern.Interval
                $next = Get-NextOccurrenceDate $patternStart $interval $EffectiveDate
                $active = [bool]$pattern.NoEndDate -or $next.Date -le ([datetime]$pattern.PatternEndDate).Date
                if (-not $active) { continue }

                $tech = Get-TechName ([string]$item.Subject)
                if ([string]::IsNullOrWhiteSpace($tech)) { $tech = [string]$item.Subject }
                $entries.Add([pscustomobject]@{ Tech = $tech; NextStart = $next })
            }
            finally {
                Release-ComObject $pattern
                Release-ComObject $item
            }
        }
    }
    finally {
        Release-ComObject $items
    }

    $result = @($entries | Sort-Object NextStart | Group-Object Tech | ForEach-Object { $_.Group[0] })
    if ($result.Count -eq 0) {
        throw 'No active, recurring seven-day On Call rotation was found for that effective date.'
    }
    return $result
}

function Test-Monday {
    param([datetime]$Date)
    return $Date.DayOfWeek -eq [DayOfWeek]::Monday
}

function Get-PreviewText {
    param([System.Windows.Forms.ListBox]$List, [datetime]$StartDate)
    if ($List.Items.Count -eq 0) { return 'Add at least one technician.' }

    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("Rotation length: $($List.Items.Count) weeks")
    $lines.Add('')
    for ($cycle = 0; $cycle -lt 2; $cycle++) {
        $lines.Add("Cycle $($cycle + 1)")
        for ($index = 0; $index -lt $List.Items.Count; $index++) {
            $start = $StartDate.Date.AddDays(7 * ($index + ($cycle * $List.Items.Count)))
            $end = $start.AddDays(7)
            $lines.Add(('{0:ddd MMM d, yyyy} - {1:ddd MMM d, yyyy}   {2}' -f $start, $end, $List.Items[$index]))
        }
        $lines.Add('')
    }
    return $lines -join "`r`n"
}

function Get-AffectedEntries {
    param([datetime]$EffectiveDate)

    $records = [System.Collections.Generic.List[object]]::new()
    $items = $script:CalendarFolder.Items
    try {
        for ($index = 1; $index -le $items.Count; $index++) {
            $item = $null
            $pattern = $null
            try {
                $item = $items.Item($index)
                if (-not (Test-SevenDayOnCall $item)) { continue }

                $start = [datetime]$item.Start
                $record = $null
                if ([bool]$item.IsRecurring) {
                    $pattern = $item.GetRecurrencePattern()
                    $patternStart = [datetime]$pattern.PatternStartDate
                    $next = Get-NextOccurrenceDate $patternStart ([int]$pattern.Interval) $EffectiveDate
                    $active = [bool]$pattern.NoEndDate -or $next.Date -le ([datetime]$pattern.PatternEndDate).Date
                    if (-not $active) { continue }

                    $action = if ($patternStart.Date -ge $EffectiveDate.Date) { 'Delete' } else { 'EndSeries' }
                    $record = [pscustomobject]@{
                        EntryId       = [string]$item.EntryID
                        Action        = $action
                        Subject       = [string]$item.Subject
                        Start         = $start.ToString('o')
                        End           = ([datetime]$item.End).ToString('o')
                        IsRecurring   = $true
                        Interval      = [int]$pattern.Interval
                        PatternStart  = $patternStart.ToString('yyyy-MM-dd')
                        PatternEnd    = ([datetime]$pattern.PatternEndDate).ToString('yyyy-MM-dd')
                        NoEndDate     = [bool]$pattern.NoEndDate
                    }
                }
                elseif ($start.Date -ge $EffectiveDate.Date) {
                    $record = [pscustomobject]@{
                        EntryId = [string]$item.EntryID
                        Action = 'Delete'
                        Subject = [string]$item.Subject
                        Start = $start.ToString('o')
                        End = ([datetime]$item.End).ToString('o')
                        IsRecurring = $false
                    }
                }

                if ($null -ne $record) { $records.Add($record) }
            }
            finally {
                Release-ComObject $pattern
                Release-ComObject $item
            }
        }
    }
    finally {
        Release-ComObject $items
    }
    return $records
}

function Save-Backup {
    param([string]$CalendarName, [datetime]$EffectiveDate, $Records, [string[]]$NewRotation)

    $documents = [Environment]::GetFolderPath('MyDocuments')
    $backupFolder = Join-Path $documents 'OnCallRotationBackups'
    if (-not (Test-Path -LiteralPath $backupFolder)) {
        [void](New-Item -ItemType Directory -Path $backupFolder)
    }
    $safeName = $CalendarName -replace '[^A-Za-z0-9_-]', '_'
    $path = Join-Path $backupFolder ("{0}-{1:yyyyMMdd-HHmmss}.json" -f $safeName, (Get-Date))
    $backup = [pscustomobject]@{
        CreatedAt = (Get-Date).ToString('o')
        Calendar = $CalendarName
        EffectiveMonday = $EffectiveDate.ToString('yyyy-MM-dd')
        ExistingEntries = $Records
        NewRotation = $NewRotation
    }
    $backup | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $path -Encoding UTF8
    return $path
}

function Apply-Rotation {
    param([string]$CalendarName, [datetime]$EffectiveDate, [string[]]$Techs, [scriptblock]$ProgressCallback)

    if ($ProgressCallback) { & $ProgressCallback 'Reviewing existing On Call entries...' }
    $affected = Get-AffectedEntries $EffectiveDate
    if ($ProgressCallback) { & $ProgressCallback 'Creating the safety backup...' }
    $backupPath = Save-Backup $CalendarName $EffectiveDate $affected $Techs

    $message = "Calendar: $CalendarName`r`nEffective Monday: $($EffectiveDate.ToString('MMMM d, yyyy'))`r`n`r`n"
    $message += "Assignments before this Monday will remain visible as history.`r`n`r`n"
    $message += "Existing On Call entries affected: $($affected.Count)`r`n"
    $message += "New no-end recurring series: $($Techs.Count)`r`n`r`n"
    $message += "A backup will be kept at:`r`n$backupPath`r`n`r`nApply this rotation?"
    $answer = [System.Windows.Forms.MessageBox]::Show($message, 'Confirm rotation change', 'YesNo', 'Warning')
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return $null }

    $createdIds = [System.Collections.Generic.List[string]]::new()
    $oldChangesStarted = $false
    try {
        for ($index = 0; $index -lt $Techs.Count; $index++) {
            if ($ProgressCallback) { & $ProgressCallback ("Creating series {0} of {1}: {2}" -f ($index + 1), $Techs.Count, $Techs[$index]) }
            $item = $null
            $pattern = $null
            try {
                $start = $EffectiveDate.Date.AddDays(7 * $index)
                $item = $script:CalendarFolder.Items.Add('IPM.Appointment')
                $item.Subject = "$($Techs[$index]) - on Call"
                $item.Start = $start
                $item.End = $start.AddDays(7)
                $item.AllDayEvent = $true
                $item.BusyStatus = 2
                $item.ReminderSet = $false

                $pattern = $item.GetRecurrencePattern()
                $pattern.RecurrenceType = 1
                $pattern.Interval = $Techs.Count
                $pattern.DayOfWeekMask = 2
                $pattern.PatternStartDate = $start
                $pattern.NoEndDate = $true
                $item.Save()

                if (-not [bool]$item.IsRecurring -or [int]$pattern.Interval -ne $Techs.Count -or -not [bool]$pattern.NoEndDate) {
                    throw "The new series for $($Techs[$index]) failed validation."
                }
                $createdIds.Add([string]$item.EntryID)
            }
            finally {
                Release-ComObject $pattern
                Release-ComObject $item
            }
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }

        $oldChangesStarted = $true
        $changeIndex = 0
        foreach ($record in $affected) {
            $changeIndex++
            if ($ProgressCallback) { & $ProgressCallback ("Updating old entry {0} of {1}: {2}" -f $changeIndex, $affected.Count, $record.Subject) }
            $item = $null
            $pattern = $null
            try {
                $item = $script:Namespace.GetItemFromID($record.EntryId, $script:CalendarStoreId)
                if ($record.Action -eq 'Delete') {
                    $item.Delete()
                }
                else {
                    $pattern = $item.GetRecurrencePattern()
                    $pattern.NoEndDate = $false
                    $pattern.PatternEndDate = $EffectiveDate.Date.AddDays(-1)
                    $item.Save()
                }
            }
            finally {
                Release-ComObject $pattern
                Release-ComObject $item
            }
        }

        return [pscustomobject]@{
            Created = $createdIds.Count
            Changed = $affected.Count
            BackupPath = $backupPath
        }
    }
    catch {
        if (-not $oldChangesStarted) {
            foreach ($entryId in $createdIds) {
                $item = $null
                try {
                    $item = $script:Namespace.GetItemFromID($entryId, $script:CalendarStoreId)
                    $item.Delete()
                }
                catch { }
                finally { Release-ComObject $item }
            }
        }
        throw
    }
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'On-Call Rotation Manager'
$form.Size = New-Object System.Drawing.Size(920, 680)
$form.StartPosition = 'CenterScreen'
$form.MinimumSize = New-Object System.Drawing.Size(820, 600)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 10)

$calendarLabel = New-Object System.Windows.Forms.Label
$calendarLabel.Text = 'Available calendar'
$calendarLabel.Location = New-Object System.Drawing.Point(18, 18)
$calendarLabel.AutoSize = $true
$form.Controls.Add($calendarLabel)

$calendarCombo = New-Object System.Windows.Forms.ComboBox
$calendarCombo.DropDownStyle = 'DropDownList'
$calendarCombo.DisplayMember = 'Display'
$calendarCombo.Location = New-Object System.Drawing.Point(18, 42)
$calendarCombo.Size = New-Object System.Drawing.Size(365, 28)
$calendarCombo.DropDownWidth = 800
$form.Controls.Add($calendarCombo)

$refreshCalendarsButton = New-Object System.Windows.Forms.Button
$refreshCalendarsButton.Text = 'Refresh list'
$refreshCalendarsButton.Location = New-Object System.Drawing.Point(390, 40)
$refreshCalendarsButton.Size = New-Object System.Drawing.Size(108, 34)
$form.Controls.Add($refreshCalendarsButton)

$dateLabel = New-Object System.Windows.Forms.Label
$dateLabel.Text = 'Effective Monday (earlier assignments remain visible)'
$dateLabel.Location = New-Object System.Drawing.Point(515, 18)
$dateLabel.AutoSize = $true
$form.Controls.Add($dateLabel)

$datePicker = New-Object System.Windows.Forms.DateTimePicker
$datePicker.Format = 'Long'
$datePicker.Location = New-Object System.Drawing.Point(515, 42)
$datePicker.Size = New-Object System.Drawing.Size(250, 28)
$today = (Get-Date).Date
$daysUntilMonday = (([int][DayOfWeek]::Monday - [int]$today.DayOfWeek) + 7) % 7
$datePicker.Value = $today.AddDays($daysUntilMonday)
$form.Controls.Add($datePicker)

$loadButton = New-Object System.Windows.Forms.Button
$loadButton.Text = 'Load Rotation'
$loadButton.Location = New-Object System.Drawing.Point(775, 40)
$loadButton.Size = New-Object System.Drawing.Size(120, 34)
$loadButton.Enabled = $false
$form.Controls.Add($loadButton)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = 'Choose when the new rotation begins. Assignments before that Monday are preserved.'
$statusLabel.Location = New-Object System.Drawing.Point(18, 82)
$statusLabel.Size = New-Object System.Drawing.Size(875, 34)
$statusLabel.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
$statusLabel.BorderStyle = 'FixedSingle'
$statusLabel.TextAlign = 'MiddleLeft'
$form.Controls.Add($statusLabel)

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(18, 121)
$progressBar.Size = New-Object System.Drawing.Size(875, 12)
$progressBar.Style = 'Marquee'
$progressBar.MarqueeAnimationSpeed = 30
$progressBar.Visible = $false
$form.Controls.Add($progressBar)

$rotationLabel = New-Object System.Windows.Forms.Label
$rotationLabel.Text = 'Rotation order'
$rotationLabel.Location = New-Object System.Drawing.Point(18, 142)
$rotationLabel.AutoSize = $true
$form.Controls.Add($rotationLabel)

$rotationList = New-Object System.Windows.Forms.ListBox
$rotationList.Location = New-Object System.Drawing.Point(18, 168)
$rotationList.Size = New-Object System.Drawing.Size(310, 394)
$rotationList.Anchor = 'Top,Bottom,Left'
$form.Controls.Add($rotationList)

$addButton = New-Object System.Windows.Forms.Button
$addButton.Text = 'Add technician'
$addButton.Location = New-Object System.Drawing.Point(18, 575)
$addButton.Size = New-Object System.Drawing.Size(140, 34)
$addButton.Anchor = 'Bottom,Left'
$form.Controls.Add($addButton)

$removeButton = New-Object System.Windows.Forms.Button
$removeButton.Text = 'Remove selected'
$removeButton.Location = New-Object System.Drawing.Point(168, 575)
$removeButton.Size = New-Object System.Drawing.Size(160, 34)
$removeButton.Anchor = 'Bottom,Left'
$form.Controls.Add($removeButton)

$upButton = New-Object System.Windows.Forms.Button
$upButton.Text = 'Move up'
$upButton.Location = New-Object System.Drawing.Point(338, 168)
$upButton.Size = New-Object System.Drawing.Size(105, 34)
$form.Controls.Add($upButton)

$downButton = New-Object System.Windows.Forms.Button
$downButton.Text = 'Move down'
$downButton.Location = New-Object System.Drawing.Point(338, 210)
$downButton.Size = New-Object System.Drawing.Size(105, 34)
$form.Controls.Add($downButton)

$previewLabel = New-Object System.Windows.Forms.Label
$previewLabel.Text = 'Preview (first two cycles)'
$previewLabel.Location = New-Object System.Drawing.Point(460, 142)
$previewLabel.AutoSize = $true
$form.Controls.Add($previewLabel)

$previewBox = New-Object System.Windows.Forms.TextBox
$previewBox.Location = New-Object System.Drawing.Point(460, 168)
$previewBox.Size = New-Object System.Drawing.Size(435, 394)
$previewBox.Multiline = $true
$previewBox.ReadOnly = $true
$previewBox.ScrollBars = 'Vertical'
$previewBox.Font = New-Object System.Drawing.Font('Consolas', 9)
$previewBox.Anchor = 'Top,Bottom,Left,Right'
$form.Controls.Add($previewBox)

$applyButton = New-Object System.Windows.Forms.Button
$applyButton.Text = 'Apply Rotation'
$applyButton.Location = New-Object System.Drawing.Point(745, 575)
$applyButton.Size = New-Object System.Drawing.Size(150, 40)
$applyButton.Anchor = 'Bottom,Right'
$applyButton.Enabled = $false
$form.Controls.Add($applyButton)

function Update-Preview {
    $previewBox.Text = Get-PreviewText $rotationList $datePicker.Value.Date
}

function Set-ProgressState {
    param([bool]$Busy, [string]$Message = '')
    if (-not [string]::IsNullOrWhiteSpace($Message)) { $statusLabel.Text = $Message }
    $progressBar.Visible = $Busy
    $form.UseWaitCursor = $Busy
    [System.Windows.Forms.Application]::DoEvents()
}

function Refresh-CalendarList {
    try {
        $previousPath = if ($null -ne $calendarCombo.SelectedItem) { [string]$calendarCombo.SelectedItem.Path } else { '' }
        Set-ProgressState -Busy $true -Message 'Discovering available Outlook calendars...'
        $loadButton.Enabled = $false
        $applyButton.Enabled = $false

        $calendars = Get-AvailableCalendars
        $calendarCombo.BeginUpdate()
        try {
            $calendarCombo.Items.Clear()
            foreach ($calendar in $calendars) { [void]$calendarCombo.Items.Add($calendar) }
        }
        finally { $calendarCombo.EndUpdate() }

        $selectedIndex = -1
        for ($index = 0; $index -lt $calendarCombo.Items.Count; $index++) {
            $candidate = $calendarCombo.Items[$index]
            if ($previousPath -and [string]$candidate.Path -eq $previousPath) { $selectedIndex = $index; break }
            if (-not $previousPath -and [string]$candidate.Name -eq 'Call and Time Off Schedule - Testing') { $selectedIndex = $index }
        }
        if ($selectedIndex -lt 0 -and $calendarCombo.Items.Count -gt 0) { $selectedIndex = 0 }
        $calendarCombo.SelectedIndex = $selectedIndex
        $loadButton.Enabled = $calendarCombo.Items.Count -gt 0
        $statusLabel.Text = "Found $($calendarCombo.Items.Count) available calendars. Select one and load its rotation."
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Unable to list calendars', 'OK', 'Error') | Out-Null
        $statusLabel.Text = 'Calendar discovery failed. Open classic Outlook and click Refresh list.'
    }
    finally { Set-ProgressState -Busy $false }
}

$loadButton.Add_Click({
    try {
        if (-not (Test-Monday $datePicker.Value.Date)) { throw 'The effective date must be a Monday.' }
        Set-ProgressState -Busy $true -Message 'Connecting to Outlook and reading the rotation...'
        $selection = $calendarCombo.SelectedItem
        $path = Connect-CalendarSelection $selection
        $rotation = Get-Rotation $datePicker.Value.Date
        $rotationList.Items.Clear()
        foreach ($entry in $rotation) { [void]$rotationList.Items.Add($entry.Tech) }
        $statusLabel.Text = "Loaded $($rotation.Count) technicians from $path"
        $applyButton.Enabled = $true
        Update-Preview
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Unable to load rotation', 'OK', 'Error') | Out-Null
        $statusLabel.Text = 'Rotation not loaded.'
        $applyButton.Enabled = $false
    }
    finally { Set-ProgressState -Busy $false }
})

$addButton.Add_Click({
    $name = [Microsoft.VisualBasic.Interaction]::InputBox('Enter the technician name. The tool adds "- on Call" automatically.', 'Add technician', '')
    $name = Get-TechName $name
    if ([string]::IsNullOrWhiteSpace($name)) { return }
    foreach ($existing in $rotationList.Items) {
        if ([string]$existing -ieq $name) {
            [System.Windows.Forms.MessageBox]::Show("$name is already in the rotation.", 'Duplicate technician', 'OK', 'Information') | Out-Null
            return
        }
    }
    $insertAt = if ($rotationList.SelectedIndex -ge 0) { $rotationList.SelectedIndex + 1 } else { $rotationList.Items.Count }
    $rotationList.Items.Insert($insertAt, $name)
    $rotationList.SelectedIndex = $insertAt
    Update-Preview
})

$removeButton.Add_Click({
    if ($rotationList.SelectedIndex -lt 0) { return }
    $name = [string]$rotationList.SelectedItem
    $answer = [System.Windows.Forms.MessageBox]::Show("Remove $name beginning on the selected effective Monday?`r`n`r`nEarlier assignments for $name will remain visible as history.", 'Remove technician', 'YesNo', 'Question')
    if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
        $rotationList.Items.RemoveAt($rotationList.SelectedIndex)
        Update-Preview
    }
})

$upButton.Add_Click({
    $index = $rotationList.SelectedIndex
    if ($index -le 0) { return }
    $value = $rotationList.Items[$index]
    $rotationList.Items.RemoveAt($index)
    $rotationList.Items.Insert($index - 1, $value)
    $rotationList.SelectedIndex = $index - 1
    Update-Preview
})

$downButton.Add_Click({
    $index = $rotationList.SelectedIndex
    if ($index -lt 0 -or $index -ge $rotationList.Items.Count - 1) { return }
    $value = $rotationList.Items[$index]
    $rotationList.Items.RemoveAt($index)
    $rotationList.Items.Insert($index + 1, $value)
    $rotationList.SelectedIndex = $index + 1
    Update-Preview
})

$datePicker.Add_ValueChanged({ Update-Preview })

$refreshCalendarsButton.Add_Click({ Refresh-CalendarList })

$calendarCombo.Add_SelectedIndexChanged({
    $applyButton.Enabled = $false
    if ($calendarCombo.SelectedIndex -ge 0) {
        $statusLabel.Text = 'Calendar selected. Click Load Current Rotation before making changes.'
    }
})

$applyButton.Add_Click({
    try {
        if (-not (Test-Monday $datePicker.Value.Date)) { throw 'The effective date must be a Monday.' }
        if ($rotationList.Items.Count -lt 2) { throw 'The rotation must contain at least two technicians.' }
        $techs = @($rotationList.Items | ForEach-Object { [string]$_ })
        if (($techs | Sort-Object -Unique).Count -ne $techs.Count) { throw 'Every technician name must be unique.' }

        Set-ProgressState -Busy $true -Message 'Preparing the protected calendar update...'
        $selection = $calendarCombo.SelectedItem
        [void](Connect-CalendarSelection $selection)
        $progressCallback = { param($message) Set-ProgressState -Busy $true -Message $message }
        $result = Apply-Rotation ([string]$selection.Name) $datePicker.Value.Date $techs $progressCallback
        if ($null -eq $result) {
            $statusLabel.Text = 'No changes were made.'
            return
        }

        $statusLabel.Text = "Complete: created $($result.Created) series and changed $($result.Changed) old entries."
        [System.Windows.Forms.MessageBox]::Show("Rotation updated successfully.`r`n`r`nBackup:`r`n$($result.BackupPath)", 'Rotation complete', 'OK', 'Information') | Out-Null
        Update-Preview
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("The rotation was not fully applied.`r`n`r`n$($_.Exception.Message)", 'Rotation update failed', 'OK', 'Error') | Out-Null
        $statusLabel.Text = 'Update failed. Review the message and backup before retrying.'
    }
    finally { Set-ProgressState -Busy $false }
})

$form.Add_FormClosed({
    Release-ComObject $script:CalendarFolder
    Release-ComObject $script:Namespace
    Release-ComObject $script:Outlook
})

$form.Add_HandleCreated({ Set-SystemTheme -Form $form -StatusLabel $statusLabel })
$form.Add_SystemColorsChanged({ Set-SystemTheme -Form $form -StatusLabel $statusLabel })

$form.Add_Shown({ Refresh-CalendarList })

[void]$form.ShowDialog()
