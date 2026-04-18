[CmdletBinding()]
param(
    [switch]$ValidateOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([Threading.Thread]::CurrentThread.ApartmentState -ne [Threading.ApartmentState]::STA) {
    throw 'task-stack.ps1 must run in STA mode. Launch with powershell.exe -STA.'
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Xaml
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:AppRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$script:DataFilePath = Join-Path $script:AppRoot 'tasks.json'
$script:TimelineFilePath = Join-Path $script:AppRoot 'today-timeline.txt'
$script:AllTasks = [System.Collections.ArrayList]::new()

$script:MainWindow = $null
$script:CardBorder = $null
$script:CollapsedTaskText = $null
$script:ExpandedArea = $null
$script:TaskListPanel = $null
$script:TaskScrollViewer = $null
$script:NewTaskInputPanel = $null
$script:NewTaskTextBox = $null
$script:AddTaskButton = $null
$script:AddActionRow = $null
$script:AddTaskButtonCard = $null
$script:WindowDragHandle = $null

$script:IsExpanded = $false
$script:IsDragging = $false
$script:IsWindowMoving = $false
$script:IsWindowPositionManual = $false
$script:WindowBottomAnchor = $null
$script:DragStartPoint = $null
$script:DragSourceTaskId = $null
$script:DropInsertIndex = -1
$script:TaskRowGap = 4
$script:TaskRowPadding = [System.Windows.Thickness]::new(8, 5, 8, 5)
$script:CardPaddingExpanded = [System.Windows.Thickness]::new(10, 8, 10, 8)
$script:CardPaddingCollapsed = [System.Windows.Thickness]::new(8, 6, 8, 6)
$script:MainCardBackgroundHex = '#44F8FCFF'
$script:TaskCardBackgroundHex = '#3AFFFFFF'
$script:TaskCardHighestBackgroundHex = '#4CFFFFFF'
$script:TaskCardBorderHex = '#88D1D5DB'
$script:TaskCardHighestBorderHex = '#FF16A34A'
$script:FlatIconButtonTemplate = $null
$script:ExpandedTopGap = 6
$script:AddActionTopGap = 6
$script:CollapsedTextLeftOffset = -2
$script:CollapseDelayMs = 160
$script:CollapseTimer = $null

$script:NotifyIcon = $null
$script:Mutex = $null
$script:WpfApp = $null
$script:IsShuttingDown = $false

function Get-IsoUtcNow {
    return (Get-Date).ToUniversalTime().ToString('o')
}

function Convert-IsoUtcToLocalDateTime {
    param(
        [AllowNull()]
        [string]$IsoUtc
    )

    if ([string]::IsNullOrWhiteSpace($IsoUtc)) {
        return $null
    }

    $parsed = [datetimeoffset]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::RoundtripKind
    if (-not [datetimeoffset]::TryParse([string]$IsoUtc, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) {
        return $null
    }

    return $parsed.ToLocalTime().DateTime
}

function Round-DateTimeToNearestTenMinutes {
    param([datetime]$Value)

    $base = Get-Date -Year $Value.Year -Month $Value.Month -Day $Value.Day -Hour $Value.Hour -Minute 0 -Second 0
    $minutesFromHour = $Value.Minute + ($Value.Second / 60.0) + ($Value.Millisecond / 60000.0)
    $roundedMinutes = [int]([Math]::Round($minutesFromHour / 10.0, [System.MidpointRounding]::AwayFromZero) * 10)
    return $base.AddMinutes($roundedMinutes)
}

function Get-TimelineTimeLabel {
    param(
        [AllowNull()]
        [string]$IsoUtc,
        [datetime]$TodayLocalDate
    )

    $local = Convert-IsoUtcToLocalDateTime -IsoUtc $IsoUtc
    if ($null -eq $local) {
        return '**:**'
    }

    if ($local.Date -ne $TodayLocalDate.Date) {
        return '**:**'
    }

    $rounded = Round-DateTimeToNearestTenMinutes -Value $local
    return $rounded.ToString('HH:mm')
}

function Convert-TaskTextToTimelineLine {
    param(
        [AllowNull()]
        [string]$Text
    )

    $normalized = Normalize-TaskText -Text $Text
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return '(untitled)'
    }

    return ([regex]::Replace($normalized, '\s+', ' '))
}

function Get-CompletedTasksByCompletionTime {
    return @(
        $script:AllTasks |
        Where-Object { $_.status -eq 'completed' } |
        Sort-Object -Property @{
            Expression = {
                if ([string]::IsNullOrWhiteSpace([string]$_.completedAt)) {
                    [string]$_.updatedAt
                }
                else {
                    [string]$_.completedAt
                }
            }
        }, @{
            Expression = { [string]$_.updatedAt }
        }
    )
}

function Get-TaskPartialCompletionHistory {
    param(
        [AllowNull()]
        [object]$Task
    )

    if ($null -eq $Task) {
        return @()
    }

    $prop = $Task.PSObject.Properties['partialCompletionHistory']
    if ($null -eq $prop -or $null -eq $prop.Value) {
        return @()
    }

    $history = [System.Collections.Generic.List[string]]::new()
    foreach ($stamp in @($prop.Value)) {
        $value = [string]$stamp
        if (-not [string]::IsNullOrWhiteSpace($value)) {
            $history.Add($value)
        }
    }

    return $history.ToArray()
}

function Get-TaskPartialCompletionCount {
    param(
        [AllowNull()]
        [object]$Task
    )

    return @(Get-TaskPartialCompletionHistory -Task $Task).Count
}

function Ensure-TaskPartialCompletionHistory {
    param(
        [Parameter(Mandatory)]
        [object]$Task
    )

    $existing = @(Get-TaskPartialCompletionHistory -Task $Task)
    $history = [System.Collections.ArrayList]::new()
    foreach ($stamp in $existing) {
        [void]$history.Add([string]$stamp)
    }

    if ($null -eq $Task.PSObject.Properties['partialCompletionHistory']) {
        Add-Member -InputObject $Task -MemberType NoteProperty -Name partialCompletionHistory -Value $history
    }
    else {
        $Task.partialCompletionHistory = $history
    }

    Write-Output -NoEnumerate $history
}

function Get-IsoUtcSortKey {
    param(
        [AllowNull()]
        [string]$IsoUtc
    )

    $parsed = [datetimeoffset]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::RoundtripKind
    if ([datetimeoffset]::TryParse([string]$IsoUtc, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) {
        return [long]$parsed.UtcTicks
    }

    return [long]::MaxValue
}

function Get-TimelineTaskStartIsoUtc {
    $active = @(Get-ActiveTasks)
    if ($active.Count -eq 0) {
        return $null
    }

    $completed = @(Get-CompletedTasksByCompletionTime)
    if ($completed.Count -gt 0) {
        $latestCompleted = $completed[$completed.Count - 1]
        if (-not [string]::IsNullOrWhiteSpace([string]$latestCompleted.completedAt)) {
            return [string]$latestCompleted.completedAt
        }
        return [string]$latestCompleted.updatedAt
    }

    $currentTask = $active[0]
    if (-not [string]::IsNullOrWhiteSpace([string]$currentTask.createdAt)) {
        return [string]$currentTask.createdAt
    }
    return [string]$currentTask.updatedAt
}

function Build-TodayTimelineText {
    $active = @(Get-ActiveTasks)
    $todayLocal = (Get-Date).Date
    $events = [System.Collections.Generic.List[object]]::new()
    $lines = [System.Collections.Generic.List[string]]::new()

    foreach ($task in $script:AllTasks) {
        foreach ($partialIso in (Get-TaskPartialCompletionHistory -Task $task)) {
            $local = Convert-IsoUtcToLocalDateTime -IsoUtc $partialIso
            if ($null -eq $local -or $local.Date -ne $todayLocal) {
                continue
            }

            $events.Add([pscustomobject]@{
                    sortKey = Get-IsoUtcSortKey -IsoUtc $partialIso
                    iso     = [string]$partialIso
                    text    = [string]$task.text
                })
        }

        if ([string]$task.status -ne 'completed') {
            continue
        }

        $completionIso = if ([string]::IsNullOrWhiteSpace([string]$task.completedAt)) { [string]$task.updatedAt } else { [string]$task.completedAt }
        $completionLocal = Convert-IsoUtcToLocalDateTime -IsoUtc $completionIso
        if ($null -eq $completionLocal -or $completionLocal.Date -ne $todayLocal) {
            continue
        }

        $events.Add([pscustomobject]@{
                sortKey = Get-IsoUtcSortKey -IsoUtc $completionIso
                iso     = [string]$completionIso
                text    = [string]$task.text
            })
    }

    $orderedEvents = @(
        $events |
        Sort-Object -Property @{ Expression = { [long]$_.sortKey } }, @{ Expression = { [string]$_.iso } }, @{ Expression = { [string]$_.text } }
    )
    foreach ($event in $orderedEvents) {
        $timeLabel = Get-TimelineTimeLabel -IsoUtc ([string]$event.iso) -TodayLocalDate $todayLocal
        $taskLabel = Convert-TaskTextToTimelineLine -Text ([string]$event.text)
        $lines.Add(('{0} {1}' -f $timeLabel, $taskLabel))
    }

    if ($active.Count -gt 0) {
        $currentTask = $active[0]
        $currentStartIso = Get-TimelineTaskStartIsoUtc
        $currentTime = Get-TimelineTimeLabel -IsoUtc $currentStartIso -TodayLocalDate $todayLocal
        $currentLabel = Convert-TaskTextToTimelineLine -Text ([string]$currentTask.text)
        $lines.Add(('{0} {1}' -f $currentTime, $currentLabel))
    }

    return ($lines -join [Environment]::NewLine)
}

function Save-TimelineTextFile {
    $text = Build-TodayTimelineText
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($script:TimelineFilePath, $text, $utf8NoBom)
}

function Normalize-TaskText {
    param(
        [AllowNull()]
        [string]$Text
    )

    if ($null -eq $Text) {
        return ''
    }

    $normalized = $Text -replace "`r`n", "`n" -replace "`r", "`n"
    return $normalized.Trim()
}

function Enter-SingleInstance {
    $sha1 = [System.Security.Cryptography.SHA1]::Create()
    try {
        $pathBytes = [System.Text.Encoding]::UTF8.GetBytes($script:AppRoot.ToLowerInvariant())
        $hashBytes = $sha1.ComputeHash($pathBytes)
        $hash = [System.BitConverter]::ToString($hashBytes).Replace('-', '')
        $mutexName = "Local\TaskStackWpf_$hash"
    }
    finally {
        $sha1.Dispose()
    }

    $createdNew = $false
    $script:Mutex = [System.Threading.Mutex]::new($true, $mutexName, [ref]$createdNew)
    return $createdNew
}

function Exit-SingleInstance {
    if ($script:Mutex) {
        try {
            $null = $script:Mutex.ReleaseMutex()
        }
        catch {
            # ignore
        }
        $script:Mutex.Dispose()
        $script:Mutex = $null
    }
}

function New-TaskObject {
    param(
        [string]$Id,
        [string]$Text,
        [int]$Order,
        [string]$Status,
        [string]$CreatedAt,
        [string]$UpdatedAt,
        [AllowNull()]
        [string]$CompletedAt,
        [AllowEmptyCollection()]
        [object[]]$PartialCompletionHistory = @()
    )

    $partialHistory = [System.Collections.ArrayList]::new()
    foreach ($stamp in @($PartialCompletionHistory)) {
        $value = [string]$stamp
        if (-not [string]::IsNullOrWhiteSpace($value)) {
            [void]$partialHistory.Add($value)
        }
    }

    return [pscustomobject]@{
        id                       = $Id
        text                     = $Text
        order                    = $Order
        status                   = $Status
        createdAt                = $CreatedAt
        updatedAt                = $UpdatedAt
        completedAt              = $CompletedAt
        partialCompletionHistory = $partialHistory
    }
}

function Get-TaskById {
    param([string]$TaskId)

    return $script:AllTasks | Where-Object { $_.id -eq $TaskId } | Select-Object -First 1
}

function Get-ActiveTasks {
    return @(
        $script:AllTasks |
        Where-Object { $_.status -eq 'active' } |
        Sort-Object -Property @{ Expression = { [int]$_.order } }, @{ Expression = { $_.createdAt } }
    )
}

function Normalize-ActiveOrder {
    $active = @(Get-ActiveTasks)
    for ($i = 0; $i -lt $active.Count; $i++) {
        $active[$i].order = $i
    }
}

function Convert-ActiveOrderV1ToV2 {
    # v1: lower position = higher priority. v2: upper position = higher priority.
    $legacyOrdered = @(
        $script:AllTasks |
        Where-Object { $_.status -eq 'active' } |
        Sort-Object -Property @{ Expression = { [int]$_.order } }, @{ Expression = { $_.createdAt } }
    )

    [array]::Reverse($legacyOrdered)

    for ($i = 0; $i -lt $legacyOrdered.Count; $i++) {
        $legacyOrdered[$i].order = $i
    }
}

function Read-JsonFileText {
    param([string]$Path)

    $utf8Strict = [System.Text.UTF8Encoding]::new($false, $true)
    try {
        $reader = [System.IO.StreamReader]::new($Path, $utf8Strict, $true)
        try {
            return $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    catch [System.Text.DecoderFallbackException] {
        # Backward compatibility for legacy ANSI-saved files.
        return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::Default)
    }
}

function Try-LoadTaskStoreFromPath {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) {
        return $false
    }

    try {
        $raw = Read-JsonFileText -Path $Path
        if ([string]::IsNullOrWhiteSpace($raw)) {
            return $false
        }

        $convertFromJson = Get-Command -Name ConvertFrom-Json -ErrorAction Stop
        if ($convertFromJson.Parameters.ContainsKey('Depth')) {
            $parsed = $raw | ConvertFrom-Json -Depth 16
        }
        else {
            $parsed = $raw | ConvertFrom-Json
        }
        $dataVersion = 1
        if ($parsed.PSObject.Properties.Name -contains 'version') {
            [void][int]::TryParse([string]$parsed.version, [ref]$dataVersion)
        }

        $loadedTasks = @()
        if ($parsed.PSObject.Properties.Name -contains 'tasks') {
            $loadedTasks = @($parsed.tasks)
        }
        else {
            $loadedTasks = @($parsed)
        }

        $script:AllTasks.Clear()

        $seenIds = @{}
        foreach ($entry in $loadedTasks) {
            if ($null -eq $entry) {
                continue
            }

            $text = Normalize-TaskText -Text ([string]$entry.text)
            if ([string]::IsNullOrWhiteSpace($text)) {
                continue
            }

            $id = [string]$entry.id
            if ([string]::IsNullOrWhiteSpace($id) -or $seenIds.ContainsKey($id)) {
                $id = [guid]::NewGuid().ToString('N')
            }
            $seenIds[$id] = $true

            $status = if ([string]$entry.status -eq 'completed') { 'completed' } else { 'active' }
            $createdAt = if ([string]::IsNullOrWhiteSpace([string]$entry.createdAt)) { Get-IsoUtcNow } else { [string]$entry.createdAt }
            $updatedAt = if ([string]::IsNullOrWhiteSpace([string]$entry.updatedAt)) { $createdAt } else { [string]$entry.updatedAt }

            $completedAt = $null
            if ($status -eq 'completed') {
                $completedAt = if ([string]::IsNullOrWhiteSpace([string]$entry.completedAt)) { $updatedAt } else { [string]$entry.completedAt }
            }

            $partialCompletionHistory = @()
            if ($null -ne $entry.PSObject.Properties['partialCompletionHistory']) {
                foreach ($stamp in @($entry.partialCompletionHistory)) {
                    $stampValue = [string]$stamp
                    if (-not [string]::IsNullOrWhiteSpace($stampValue)) {
                        $partialCompletionHistory += $stampValue
                    }
                }
            }

            $orderValue = 0
            if ($null -ne $entry.PSObject.Properties['order']) {
                [void][int]::TryParse([string]$entry.order, [ref]$orderValue)
            }

            $task = New-TaskObject -Id $id -Text $text -Order $orderValue -Status $status -CreatedAt $createdAt -UpdatedAt $updatedAt -CompletedAt $completedAt -PartialCompletionHistory $partialCompletionHistory
            [void]$script:AllTasks.Add($task)
        }

        if ($dataVersion -lt 2) {
            Convert-ActiveOrderV1ToV2
        }

        Normalize-ActiveOrder
        return $true
    }
    catch {
        return $false
    }
}

function Initialize-TaskStore {
    # Requirement: if tasks.json exists, always reference it for startup state.
    if (Test-Path -LiteralPath $script:DataFilePath) {
        if (Try-LoadTaskStoreFromPath -Path $script:DataFilePath) {
            return
        }

        # Keep canonical file untouched; start empty if unreadable.
        $script:AllTasks.Clear()
        return
    }

    # Fallback recovery only when canonical tasks.json is missing.
    $latestBroken = Get-ChildItem -Path $script:AppRoot -File -Filter 'tasks.json.broken-*' -ErrorAction SilentlyContinue |
    Sort-Object -Property LastWriteTime -Descending |
    Select-Object -First 1

    if ($latestBroken -and (Try-LoadTaskStoreFromPath -Path $latestBroken.FullName)) {
        Save-TaskStore
        return
    }

    $script:AllTasks.Clear()
}

function Save-TaskStore {
    $serializedTasks = @(
        $script:AllTasks | ForEach-Object {
            [ordered]@{
                id                       = [string]$_.id
                text                     = [string]$_.text
                order                    = [int]$_.order
                status                   = [string]$_.status
                createdAt                = [string]$_.createdAt
                updatedAt                = [string]$_.updatedAt
                completedAt              = if ($null -eq $_.completedAt -or [string]$_.completedAt -eq '') { $null } else { [string]$_.completedAt }
                partialCompletionHistory = @(
                    (Get-TaskPartialCompletionHistory -Task $_) | ForEach-Object { [string]$_ }
                )
            }
        }
    )

    $payload = [ordered]@{
        version = 2
        savedAt = Get-IsoUtcNow
        tasks   = $serializedTasks
    }

    $json = $payload | ConvertTo-Json -Depth 16
    $tempPath = '{0}.tmp' -f $script:DataFilePath
    $backupPath = '{0}.bak' -f $script:DataFilePath
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)

    [System.IO.File]::WriteAllText($tempPath, $json, $utf8NoBom)

    if (Test-Path -LiteralPath $script:DataFilePath) {
        try {
            [System.IO.File]::Replace($tempPath, $script:DataFilePath, $backupPath, $false)
            if (Test-Path -LiteralPath $backupPath) {
                Remove-Item -LiteralPath $backupPath -Force -ErrorAction SilentlyContinue
            }
        }
        catch {
            Move-Item -LiteralPath $tempPath -Destination $script:DataFilePath -Force
        }
    }
    else {
        Move-Item -LiteralPath $tempPath -Destination $script:DataFilePath -Force
    }

    Save-TimelineTextFile
}

function Add-Task {
    param([string]$Text)

    $normalized = Normalize-TaskText -Text $Text
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return $false
    }

    foreach ($existing in (Get-ActiveTasks)) {
        $existing.order = [int]$existing.order + 1
    }
    $now = Get-IsoUtcNow

    $task = New-TaskObject -Id ([guid]::NewGuid().ToString('N')) -Text $normalized -Order 0 -Status 'active' -CreatedAt $now -UpdatedAt $now -CompletedAt $null
    [void]$script:AllTasks.Add($task)
    Normalize-ActiveOrder
    Save-TaskStore
    return $true
}

function Update-TaskText {
    param(
        [string]$TaskId,
        [string]$Text
    )

    $task = Get-TaskById -TaskId $TaskId
    if (-not $task) {
        return $false
    }

    $normalized = Normalize-TaskText -Text $Text
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return $false
    }

    $task.text = $normalized
    $task.updatedAt = Get-IsoUtcNow
    Save-TaskStore
    return $true
}

function Complete-Task {
    param([string]$TaskId)

    $task = Get-TaskById -TaskId $TaskId
    if (-not $task -or $task.status -ne 'active') {
        return
    }

    $now = Get-IsoUtcNow
    $task.status = 'completed'
    $task.completedAt = $now
    $task.updatedAt = $now
    Normalize-ActiveOrder
    Save-TaskStore
}

function Partially-Complete-Task {
    param([string]$TaskId)

    $task = Get-TaskById -TaskId $TaskId
    if (-not $task -or $task.status -ne 'active') {
        return
    }

    $now = Get-IsoUtcNow
    $history = Ensure-TaskPartialCompletionHistory -Task $task
    if ($null -eq $history) {
        $history = [System.Collections.ArrayList]$task.partialCompletionHistory
    }
    if ($null -eq $history) {
        $history = [System.Collections.ArrayList]::new()
        $task.partialCompletionHistory = $history
    }

    [void]$history.Add($now)
    $task.updatedAt = $now
    Save-TaskStore
}

function Delete-Task {
    param([string]$TaskId)

    $task = Get-TaskById -TaskId $TaskId
    if (-not $task) {
        return
    }

    [void]$script:AllTasks.Remove($task)
    Normalize-ActiveOrder
    Save-TaskStore
}

function Set-ActiveOrderFromList {
    param(
        [Parameter(Mandatory)]
        [object[]]$OrderedTasks,
        [string]$MovedTaskId
    )

    for ($i = 0; $i -lt $OrderedTasks.Count; $i++) {
        $OrderedTasks[$i].order = $i
    }

    if (-not [string]::IsNullOrWhiteSpace($MovedTaskId)) {
        $moved = $OrderedTasks | Where-Object { $_.id -eq $MovedTaskId } | Select-Object -First 1
        if ($moved) {
            $moved.updatedAt = Get-IsoUtcNow
        }
    }

    Save-TaskStore
}

function Move-TaskToIndex {
    param(
        [string]$SourceTaskId,
        [int]$TargetIndex
    )

    if ([string]::IsNullOrWhiteSpace($SourceTaskId)) {
        return
    }

    $active = [System.Collections.ArrayList]::new()
    foreach ($task in (Get-ActiveTasks)) {
        [void]$active.Add($task)
    }

    $sourceTask = $active | Where-Object { $_.id -eq $SourceTaskId } | Select-Object -First 1
    if (-not $sourceTask) {
        return
    }

    $sourceIndex = $active.IndexOf($sourceTask)
    if ($sourceIndex -lt 0) {
        return
    }

    if ($TargetIndex -lt 0) {
        $TargetIndex = 0
    }
    if ($TargetIndex -gt ($active.Count - 1)) {
        $TargetIndex = $active.Count - 1
    }

    if ($TargetIndex -eq $sourceIndex) {
        return
    }

    [void]$active.RemoveAt($sourceIndex)
    if ($TargetIndex -gt $active.Count) {
        $TargetIndex = $active.Count
    }
    $active.Insert($TargetIndex, $sourceTask)
    Set-ActiveOrderFromList -OrderedTasks $active.ToArray() -MovedTaskId $SourceTaskId
}

function Get-VisibleTaskRows {
    if (-not $script:TaskListPanel) {
        return @()
    }

    return @(
        $script:TaskListPanel.Children |
        Where-Object {
            $_ -is [System.Windows.Controls.Border] -and
            $_.Visibility -eq [System.Windows.Visibility]::Visible
        }
    )
}

function Get-TaskRowById {
    param([string]$TaskId)

    if ([string]::IsNullOrWhiteSpace($TaskId)) {
        return $null
    }

    foreach ($row in (Get-VisibleTaskRows)) {
        if ([string]$row.Tag -eq $TaskId) {
            return $row
        }
    }

    return $null
}

function Get-ClosestInsertIndexFromMouseY {
    param([double]$MouseY)

    if (-not $script:IsExpanded -or -not $script:TaskListPanel) {
        return 0
    }

    $script:TaskListPanel.UpdateLayout()

    $rowsAll = @(Get-VisibleTaskRows)
    if ($rowsAll.Count -eq 0) {
        return 0
    }

    $sourceIndexAll = -1
    if (-not [string]::IsNullOrWhiteSpace([string]$script:DragSourceTaskId)) {
        for ($i = 0; $i -lt $rowsAll.Count; $i++) {
            if ([string]$rowsAll[$i].Tag -eq [string]$script:DragSourceTaskId) {
                $sourceIndexAll = $i
                break
            }
        }
    }

    $rowsWithoutSource = @(
        $rowsAll |
        Where-Object { [string]$_.Tag -ne [string]$script:DragSourceTaskId }
    )
    if ($rowsWithoutSource.Count -eq 0) {
        return 0
    }

    # Inside a card: switch immediately.
    for ($i = 0; $i -lt $rowsAll.Count; $i++) {
        if ($i -eq $sourceIndexAll) {
            continue
        }

        $row = $rowsAll[$i]
        $top = $row.TranslatePoint([System.Windows.Point]::new(0, 0), $script:TaskListPanel).Y
        $bottom = $top + $row.ActualHeight

        if ($MouseY -ge $top -and $MouseY -le $bottom) {
            # Relative index in rows-without-source:
            # - hovered row above source  => insert before hovered
            # - hovered row below source  => insert after hovered
            # both resolve to $i when source is removed from the list.
            return $i
        }
    }

    # Between cards / outside range.
    for ($i = 0; $i -lt $rowsWithoutSource.Count; $i++) {
        $row = $rowsWithoutSource[$i]
        $top = $row.TranslatePoint([System.Windows.Point]::new(0, 0), $script:TaskListPanel).Y
        if ($MouseY -lt $top) {
            return $i
        }
    }

    return $rowsWithoutSource.Count
}

function Update-DragPreviewFromMouseY {
    param([double]$MouseY)

    if (-not $script:IsDragging -or -not $script:TaskListPanel) {
        return
    }

    $sourceRow = Get-TaskRowById -TaskId $script:DragSourceTaskId
    if (-not $sourceRow) {
        return
    }

    $rowsWithoutSource = @(
        Get-VisibleTaskRows |
        Where-Object { $_ -ne $sourceRow }
    )

    $insertIndex = Get-ClosestInsertIndexFromMouseY -MouseY $MouseY
    if ($insertIndex -lt 0) {
        $insertIndex = 0
    }
    if ($insertIndex -gt $rowsWithoutSource.Count) {
        $insertIndex = $rowsWithoutSource.Count
    }

    [void]$script:TaskListPanel.Children.Remove($sourceRow)

    if ($rowsWithoutSource.Count -eq 0 -or $insertIndex -ge $rowsWithoutSource.Count) {
        $script:TaskListPanel.Children.Add($sourceRow) | Out-Null
    }
    else {
        $beforeRow = $rowsWithoutSource[$insertIndex]
        $uiIndex = $script:TaskListPanel.Children.IndexOf($beforeRow)
        if ($uiIndex -lt 0) {
            $script:TaskListPanel.Children.Add($sourceRow) | Out-Null
        }
        else {
            $script:TaskListPanel.Children.Insert($uiIndex, $sourceRow)
        }
    }

    $script:DropInsertIndex = $insertIndex
    Update-TaskRowHighlightState
}

function Reset-DragPreviewState {
    $script:DropInsertIndex = -1
}

function Set-WindowPosition {
    if (-not $script:MainWindow) {
        return
    }

    $windowHeight = if ($script:MainWindow.ActualHeight -gt 0) { $script:MainWindow.ActualHeight } else { 120 }
    $workArea = [System.Windows.SystemParameters]::WorkArea
    $margin = 12

    if ($script:IsWindowPositionManual) {
        if ($null -eq $script:WindowBottomAnchor) {
            $script:WindowBottomAnchor = [double]($script:MainWindow.Top + $windowHeight)
        }

        $top = [double]$script:WindowBottomAnchor - $windowHeight
        $minTop = [double]$workArea.Top + $margin
        $maxTop = [double]$workArea.Bottom - $windowHeight - $margin
        if ($top -lt $minTop) {
            $top = $minTop
            $script:WindowBottomAnchor = $top + $windowHeight
        }
        elseif ($top -gt $maxTop) {
            $top = $maxTop
            $script:WindowBottomAnchor = $top + $windowHeight
        }

        $script:MainWindow.Top = $top
        return
    }

    $script:MainWindow.Left = $workArea.Left + $margin
    $script:MainWindow.Top = $workArea.Bottom - $windowHeight - $margin
    $script:WindowBottomAnchor = [double]($script:MainWindow.Top + $windowHeight)
}

function Update-CollapsedTaskText {
    $active = @(Get-ActiveTasks)

    if ($active.Count -eq 0) {
        $script:CollapsedTaskText.Text = 'No tasks (hover to add)'
        return
    }

    $highest = $active[0]
    $script:CollapsedTaskText.Text = [string]$highest.text
}

function Start-WindowMoveDrag {
    param([System.Windows.Input.MouseButtonEventArgs]$MouseEventArgs)

    if (-not $script:MainWindow) {
        return
    }
    if ($MouseEventArgs -and $MouseEventArgs.ChangedButton -ne [System.Windows.Input.MouseButton]::Left) {
        return
    }

    Cancel-ScheduledCollapse
    $script:IsWindowMoving = $true
    $script:IsWindowPositionManual = $true
    try {
        $script:MainWindow.DragMove()
    }
    catch {
        # ignore drag failures
    }
    finally {
        $script:IsWindowMoving = $false
        $windowHeight = if ($script:MainWindow.ActualHeight -gt 0) { $script:MainWindow.ActualHeight } else { 120 }
        $script:WindowBottomAnchor = [double]($script:MainWindow.Top + $windowHeight)
        if ($MouseEventArgs) {
            $MouseEventArgs.Handled = $true
        }
        if ($script:IsExpanded -and $script:CardBorder -and -not $script:CardBorder.IsMouseOver) {
            Schedule-Collapse
        }
    }
}

function Enter-EditMode {
    param(
        [System.Windows.Controls.TextBlock]$TextBlock,
        [System.Windows.Controls.TextBox]$TextBox,
        [AllowNull()]
        [System.Windows.Controls.Button]$EditButton
    )

    $TextBlock.Visibility = [System.Windows.Visibility]::Collapsed
    $TextBox.Visibility = [System.Windows.Visibility]::Visible
    if ($EditButton) {
        $EditButton.Visibility = [System.Windows.Visibility]::Collapsed
    }
    $null = $TextBox.Focus()
    $TextBox.CaretIndex = $TextBox.Text.Length
}

function Exit-EditMode {
    param(
        [System.Windows.Controls.TextBlock]$TextBlock,
        [System.Windows.Controls.TextBox]$TextBox,
        [AllowNull()]
        [System.Windows.Controls.Button]$EditButton
    )

    $TextBox.Visibility = [System.Windows.Visibility]::Collapsed
    $TextBlock.Visibility = [System.Windows.Visibility]::Visible
    if ($EditButton) {
        $EditButton.Visibility = [System.Windows.Visibility]::Visible
    }
}

function Commit-TextEdit {
    param(
        [System.Windows.Controls.TextBox]$TextBox,
        [switch]$Cancel
    )

    $context = $TextBox.Tag
    if (-not $context) {
        return
    }

    $taskId = [string]$context.TaskId
    $textBlock = [System.Windows.Controls.TextBlock]$context.TextBlock
    $editButton = [System.Windows.Controls.Button]$context.EditButton
    $task = Get-TaskById -TaskId $taskId
    if (-not $task) {
        return
    }

    if ($Cancel) {
        $TextBox.Text = [string]$task.text
        Set-TaskTextBlockContent -TextBlock $textBlock -Task $task
        Exit-EditMode -TextBlock $textBlock -TextBox $TextBox -EditButton $editButton
        return
    }

    $updated = Update-TaskText -TaskId $taskId -Text $TextBox.Text
    if ($updated) {
        $latestTask = Get-TaskById -TaskId $taskId
        if ($latestTask) {
            Set-TaskTextBlockContent -TextBlock $textBlock -Task $latestTask
        }
    }
    else {
        $TextBox.Text = [string]$task.text
        Set-TaskTextBlockContent -TextBlock $textBlock -Task $task
    }

    Exit-EditMode -TextBlock $textBlock -TextBox $TextBox -EditButton $editButton
    Refresh-UI
}

function Get-DependencyParent {
    param([System.Windows.DependencyObject]$Node)

    if ($null -eq $Node) {
        return $null
    }

    if ($Node -is [System.Windows.Media.Visual] -or $Node -is [System.Windows.Media.Media3D.Visual3D]) {
        return [System.Windows.Media.VisualTreeHelper]::GetParent($Node)
    }
    if ($Node -is [System.Windows.FrameworkContentElement]) {
        return $Node.Parent
    }
    if ($Node -is [System.Windows.FrameworkElement]) {
        return $Node.Parent
    }

    return $null
}

function Test-HasAncestorType {
    param(
        [object]$StartNode,
        [type]$TargetType
    )

    if ($null -eq $StartNode -or $null -eq $TargetType) {
        return $false
    }

    $current = $StartNode -as [System.Windows.DependencyObject]
    while ($null -ne $current) {
        if ($TargetType.IsAssignableFrom($current.GetType())) {
            return $true
        }
        $current = Get-DependencyParent -Node $current
    }

    return $false
}

function Test-IsTextInputActive {
    if (-not $script:MainWindow) {
        return $false
    }

    $focused = [System.Windows.Input.Keyboard]::FocusedElement
    if ($null -eq $focused) {
        return $false
    }

    if ($focused -is [System.Windows.Controls.TextBox]) {
        return $true
    }

    return (Test-HasAncestorType -StartNode $focused -TargetType ([System.Windows.Controls.TextBox]))
}

function New-HexBrush {
    param([string]$Hex)

    return [System.Windows.Media.Brush]([System.Windows.Media.BrushConverter]::new().ConvertFromString($Hex))
}

function Get-FlatIconButtonTemplate {
    if ($script:FlatIconButtonTemplate) {
        return $script:FlatIconButtonTemplate
    }

    [xml]$templateXaml = @'
<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
                 xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
                 TargetType="{x:Type Button}">
    <Border Background="Transparent">
        <ContentPresenter HorizontalAlignment="Center"
                          VerticalAlignment="Center" />
    </Border>
</ControlTemplate>
'@

    $reader = [System.Xml.XmlNodeReader]::new($templateXaml)
    $script:FlatIconButtonTemplate = [System.Windows.Controls.ControlTemplate]([System.Windows.Markup.XamlReader]::Load($reader))
    return $script:FlatIconButtonTemplate
}

function New-ActionIconButton {
    param(
        [string]$GlyphHex,
        [string]$ToolTip,
        [string]$IconColorHex = '#1F2937'
    )

    $button = [System.Windows.Controls.Button]::new()
    $button.Width = 24
    $button.Height = 24
    $button.Margin = [System.Windows.Thickness]::new(6, 0, 0, 0)
    $button.Padding = [System.Windows.Thickness]::new(0)
    $button.Background = [System.Windows.Media.Brushes]::Transparent
    $button.BorderThickness = [System.Windows.Thickness]::new(0)
    $button.FocusVisualStyle = $null
    $button.Cursor = [System.Windows.Input.Cursors]::Hand
    $button.ToolTip = $ToolTip
    $button.OverridesDefaultStyle = $true
    $button.Template = Get-FlatIconButtonTemplate

    $icon = [System.Windows.Controls.TextBlock]::new()
    $icon.Text = [string]([char]([System.Convert]::ToInt32($GlyphHex, 16)))
    $icon.FontFamily = [System.Windows.Media.FontFamily]::new('Segoe MDL2 Assets')
    $icon.FontSize = 14
    $icon.Foreground = New-HexBrush -Hex $IconColorHex
    $icon.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $icon.VerticalAlignment = [System.Windows.VerticalAlignment]::Center

    $button.Content = $icon
    return $button
}

function New-ActionSymbolButton {
    param(
        [string]$Symbol,
        [string]$ToolTip,
        [string]$IconColorHex = '#1F2937'
    )

    $button = [System.Windows.Controls.Button]::new()
    $button.Width = 24
    $button.Height = 24
    $button.Margin = [System.Windows.Thickness]::new(6, 0, 0, 0)
    $button.Padding = [System.Windows.Thickness]::new(0)
    $button.Background = [System.Windows.Media.Brushes]::Transparent
    $button.BorderThickness = [System.Windows.Thickness]::new(0)
    $button.FocusVisualStyle = $null
    $button.Cursor = [System.Windows.Input.Cursors]::Hand
    $button.ToolTip = $ToolTip
    $button.OverridesDefaultStyle = $true
    $button.Template = Get-FlatIconButtonTemplate

    $icon = [System.Windows.Controls.TextBlock]::new()
    $icon.Text = [string]$Symbol
    $icon.FontFamily = [System.Windows.Media.FontFamily]::new('Segoe UI Symbol')
    $icon.FontSize = 13
    $icon.Foreground = New-HexBrush -Hex $IconColorHex
    $icon.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $icon.VerticalAlignment = [System.Windows.VerticalAlignment]::Center

    $button.Content = $icon
    return $button
}

function Set-TaskTextBlockContent {
    param(
        [System.Windows.Controls.TextBlock]$TextBlock,
        [object]$Task
    )

    if (-not $TextBlock -or $null -eq $Task) {
        return
    }

    $baseText = Normalize-TaskText -Text ([string]$Task.text)
    $TextBlock.Inlines.Clear()
    $TextBlock.Inlines.Add([System.Windows.Documents.Run]::new($baseText)) | Out-Null

    $partialCount = Get-TaskPartialCompletionCount -Task $Task
    if ($partialCount -le 0) {
        return
    }

    $TextBlock.Inlines.Add([System.Windows.Documents.LineBreak]::new()) | Out-Null
    $markers = (('● ' * $partialCount).TrimEnd())
    $markerRun = [System.Windows.Documents.Run]::new($markers)
    $markerRun.Foreground = New-HexBrush -Hex '#16A34A'
    $TextBlock.Inlines.Add($markerRun) | Out-Null
}

function Set-TaskRowVisualStyle {
    param(
        [System.Windows.Controls.Border]$Row,
        [bool]$IsHighestPriority
    )

    if (-not $Row) {
        return
    }

    $Row.BorderThickness = [System.Windows.Thickness]::new(1)
    if ($IsHighestPriority) {
        $Row.BorderThickness = [System.Windows.Thickness]::new(1)
        $Row.Background = New-HexBrush -Hex $script:TaskCardHighestBackgroundHex
        $Row.BorderBrush = New-HexBrush -Hex $script:TaskCardHighestBorderHex
    }
    else {
        $Row.Background = New-HexBrush -Hex $script:TaskCardBackgroundHex
        $Row.BorderBrush = New-HexBrush -Hex $script:TaskCardBorderHex
    }
}

function Update-TaskRowHighlightState {
    if (-not $script:TaskListPanel) {
        return
    }

    $rows = @(Get-VisibleTaskRows)
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $isHighest = (-not $script:IsDragging) -and ($i -eq 0)
        Set-TaskRowVisualStyle -Row ([System.Windows.Controls.Border]$rows[$i]) -IsHighestPriority:$isHighest
    }
}

function New-TaskRowControl {
    param(
        [Parameter(Mandatory)]
        [object]$Task,
        [bool]$IsHighestPriority
    )

    $taskId = [string]$Task.id

    $row = [System.Windows.Controls.Border]::new()
    $row.Margin = [System.Windows.Thickness]::new(0, 0, 0, $script:TaskRowGap)
    $row.Padding = $script:TaskRowPadding
    $row.CornerRadius = [System.Windows.CornerRadius]::new(10)
    $row.Tag = $taskId
    $row.Cursor = [System.Windows.Input.Cursors]::SizeAll
    Set-TaskRowVisualStyle -Row $row -IsHighestPriority:$IsHighestPriority

    $dock = [System.Windows.Controls.DockPanel]::new()
    $dock.LastChildFill = $true
    $row.Child = $dock

    $row.Add_PreviewMouseLeftButtonDown({
            param($sender, $eventArgs)
            $origin = $eventArgs.OriginalSource
            if (
                (Test-HasAncestorType -StartNode $origin -TargetType ([System.Windows.Controls.Button])) -or
                (Test-HasAncestorType -StartNode $origin -TargetType ([System.Windows.Controls.TextBox]))
            ) {
                $script:DragStartPoint = $null
                $script:DragSourceTaskId = $null
                return
            }

            $script:DragStartPoint = $eventArgs.GetPosition($script:TaskListPanel)
            $script:DragSourceTaskId = [string]$sender.Tag
        })

    $row.Add_PreviewMouseLeftButtonUp({
            param($sender, $eventArgs)
            $script:DragStartPoint = $null
            $script:DragSourceTaskId = $null
        })

    $row.Add_PreviewMouseMove({
            param($sender, $eventArgs)
            if ($eventArgs.LeftButton -ne [System.Windows.Input.MouseButtonState]::Pressed) {
                return
            }
            if ([string]::IsNullOrWhiteSpace($script:DragSourceTaskId) -or -not $script:DragStartPoint) {
                return
            }
            if ([string]$sender.Tag -ne $script:DragSourceTaskId) {
                return
            }

            $currentPoint = $eventArgs.GetPosition($script:TaskListPanel)
            $deltaX = [Math]::Abs($currentPoint.X - $script:DragStartPoint.X)
            $deltaY = [Math]::Abs($currentPoint.Y - $script:DragStartPoint.Y)
            if ($deltaX -lt 4 -and $deltaY -lt 4) {
                return
            }

            $sourceRow = [System.Windows.Controls.Border]$sender
            $script:IsDragging = $true
            Update-TaskRowHighlightState
            $sourceRow.Opacity = 0.75
            Update-DragPreviewFromMouseY -MouseY $currentPoint.Y
            try {
                $data = [System.Windows.DataObject]::new('task-id', [string]$script:DragSourceTaskId)
                $null = [System.Windows.DragDrop]::DoDragDrop($sender, $data, [System.Windows.DragDropEffects]::Move)
            }
            finally {
                $sourceRow.Opacity = 1.0
                $script:IsDragging = $false
                $script:DragSourceTaskId = $null
                $script:DragStartPoint = $null
                Reset-DragPreviewState
                Refresh-UI
                if ($script:IsExpanded -and $script:CardBorder -and -not $script:CardBorder.IsMouseOver) {
                    Schedule-Collapse
                }
            }
        })

    $actionPanel = [System.Windows.Controls.StackPanel]::new()
    $actionPanel.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    $actionPanel.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    [System.Windows.Controls.DockPanel]::SetDock($actionPanel, [System.Windows.Controls.Dock]::Right)

    $completeButton = New-ActionIconButton -GlyphHex 'E73E' -ToolTip 'Complete task' -IconColorHex '#0F766E'
    $completeButton.Tag = $taskId
    $completeButton.Add_Click({
            param($sender, $eventArgs)
            Complete-Task -TaskId ([string]$sender.Tag)
            Refresh-UI
        })

    $partialButton = New-ActionSymbolButton -Symbol '●' -ToolTip 'Partially complete task' -IconColorHex '#16A34A'
    $partialButton.Tag = $taskId
    $partialButton.Add_Click({
            param($sender, $eventArgs)
            Partially-Complete-Task -TaskId ([string]$sender.Tag)
            Refresh-UI
        })

    $deleteButton = New-ActionIconButton -GlyphHex 'E74D' -ToolTip 'Delete task' -IconColorHex '#B91C1C'
    $deleteButton.Tag = $taskId
    $deleteButton.Add_Click({
            param($sender, $eventArgs)
            Delete-Task -TaskId ([string]$sender.Tag)
            Refresh-UI
        })

    $actionPanel.Children.Add($partialButton) | Out-Null
    $actionPanel.Children.Add($completeButton) | Out-Null
    $actionPanel.Children.Add($deleteButton) | Out-Null
    $dock.Children.Add($actionPanel) | Out-Null

    $textGrid = [System.Windows.Controls.Grid]::new()

    $textBlock = [System.Windows.Controls.TextBlock]::new()
    $textBlock.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $textBlock.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $textBlock.Margin = [System.Windows.Thickness]::new(0, 0, 4, 0)
    $textBlock.Cursor = [System.Windows.Input.Cursors]::Arrow
    Set-TaskTextBlockContent -TextBlock $textBlock -Task $Task

    $textBox = [System.Windows.Controls.TextBox]::new()
    $textBox.Text = [string]$Task.text
    $textBox.AcceptsReturn = $true
    $textBox.TextWrapping = [System.Windows.TextWrapping]::Wrap
    $textBox.VerticalScrollBarVisibility = [System.Windows.Controls.ScrollBarVisibility]::Auto
    $textBox.MinLines = 1
    $textBox.MaxLines = 6
    $textBox.Visibility = [System.Windows.Visibility]::Collapsed
    $textBox.Tag = [pscustomobject]@{
        TaskId    = $taskId
        TextBlock = $textBlock
        EditButton = $null
    }

    $textBox.Add_PreviewKeyDown({
            param($sender, $eventArgs)
            $hasShift = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
            if ($eventArgs.Key -eq [System.Windows.Input.Key]::Escape) {
                Commit-TextEdit -TextBox $sender -Cancel
                $eventArgs.Handled = $true
                return
            }
            if ($eventArgs.Key -eq [System.Windows.Input.Key]::Enter -and -not $hasShift) {
                Commit-TextEdit -TextBox $sender
                $eventArgs.Handled = $true
                return
            }
        })

    $textBox.Add_LostKeyboardFocus({
            param($sender, $eventArgs)
            if ($sender.Visibility -eq [System.Windows.Visibility]::Visible) {
                Commit-TextEdit -TextBox $sender
            }
        })

    $textGrid.Children.Add($textBlock) | Out-Null
    $textGrid.Children.Add($textBox) | Out-Null
    $dock.Children.Add($textGrid) | Out-Null

    $editButton = New-ActionIconButton -GlyphHex 'E70F' -ToolTip 'Edit task' -IconColorHex '#334155'
    $editButton.Tag = [pscustomobject]@{
        TextBlock = $textBlock
        TextBox   = $textBox
    }
    $textBox.Tag = [pscustomobject]@{
        TaskId     = $taskId
        TextBlock  = $textBlock
        EditButton = $editButton
    }
    $editButton.Add_Click({
            param($sender, $eventArgs)
            $context = $sender.Tag
            Enter-EditMode -TextBlock $context.TextBlock -TextBox $context.TextBox -EditButton ([System.Windows.Controls.Button]$sender)
            $eventArgs.Handled = $true
        })
    $actionPanel.Children.Insert(0, $editButton) | Out-Null

    return $row
}

function Refresh-UI {
    if ($script:CollapsedTaskText) {
        $script:CollapsedTaskText.Visibility = if ($script:IsExpanded) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible }
    }

    Update-CollapsedTaskText
    if (-not $script:IsDragging) {
        Reset-DragPreviewState
    }

    if ($script:IsExpanded) {
        $script:TaskListPanel.Children.Clear()
        $active = @(Get-ActiveTasks)

        if ($active.Count -eq 0) {
            $emptyState = [System.Windows.Controls.TextBlock]::new()
            $emptyState.Text = 'No active tasks yet. Click Add to create one.'
            $emptyState.Margin = [System.Windows.Thickness]::new(4, 2, 4, 8)
            $emptyState.TextWrapping = [System.Windows.TextWrapping]::Wrap
            $emptyState.Foreground = [System.Windows.Media.Brushes]::DimGray
            $script:TaskListPanel.Children.Add($emptyState) | Out-Null
        }
        else {
            for ($i = 0; $i -lt $active.Count; $i++) {
                $isHighest = $i -eq 0
                $row = New-TaskRowControl -Task $active[$i] -IsHighestPriority:$isHighest
                $script:TaskListPanel.Children.Add($row) | Out-Null
            }
            Update-TaskRowHighlightState
        }
    }

    if ($script:MainWindow) {
        $script:MainWindow.UpdateLayout()
        Set-WindowPosition
    }
}

function Ensure-CollapseTimer {
    if ($script:CollapseTimer) {
        return
    }

    $script:CollapseTimer = [System.Windows.Threading.DispatcherTimer]::new()
    $script:CollapseTimer.Interval = [TimeSpan]::FromMilliseconds($script:CollapseDelayMs)
    $script:CollapseTimer.Add_Tick({
            if (-not $script:IsExpanded) {
                $script:CollapseTimer.Stop()
                return
            }
            if ($script:IsDragging) {
                return
            }
            if ($script:IsWindowMoving) {
                return
            }
            if ($script:CardBorder -and $script:CardBorder.IsMouseOver) {
                return
            }
            if (Test-IsTextInputActive) {
                return
            }
            $script:CollapseTimer.Stop()
            Set-Expanded -Expanded:$false
        })
}

function Cancel-ScheduledCollapse {
    if ($script:CollapseTimer) {
        $script:CollapseTimer.Stop()
    }
}

function Schedule-Collapse {
    param([int]$DelayMs = $script:CollapseDelayMs)

    if (-not $script:IsExpanded) {
        return
    }

    Ensure-CollapseTimer
    if ($DelayMs -lt 0) {
        $DelayMs = 0
    }

    $script:CollapseTimer.Stop()
    $script:CollapseTimer.Interval = [TimeSpan]::FromMilliseconds($DelayMs)
    $script:CollapseTimer.Start()
}

function Set-Expanded {
    param([bool]$Expanded)

    if ($script:IsExpanded -eq $Expanded) {
        return
    }

    Cancel-ScheduledCollapse

    if (-not $Expanded) {
        Reset-DragPreviewState
        Hide-NewTaskInput -ClearText
    }

    $script:IsExpanded = $Expanded
    if ($script:CardBorder) {
        $script:CardBorder.Padding = if ($Expanded) { $script:CardPaddingExpanded } else { $script:CardPaddingCollapsed }
    }
    if ($script:CollapsedTaskText) {
        $script:CollapsedTaskText.Visibility = if ($Expanded) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible }
    }
    $script:ExpandedArea.Visibility = if ($Expanded) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }

    if ($Expanded) {
        Refresh-UI
    }
    else {
        $script:MainWindow.UpdateLayout()
        Set-WindowPosition
    }
}

function Show-NewTaskInput {
    if (-not $script:NewTaskInputPanel -or -not $script:NewTaskTextBox) {
        return
    }

    $script:NewTaskInputPanel.Visibility = [System.Windows.Visibility]::Visible
    if ($script:AddTaskButtonCard) {
        $script:AddTaskButtonCard.Visibility = [System.Windows.Visibility]::Collapsed
    }
    elseif ($script:AddTaskButton) {
        $script:AddTaskButton.Visibility = [System.Windows.Visibility]::Collapsed
    }
    $null = $script:NewTaskTextBox.Focus()
    $script:NewTaskTextBox.CaretIndex = $script:NewTaskTextBox.Text.Length
}

function Hide-NewTaskInput {
    param([switch]$ClearText)

    if (-not $script:NewTaskInputPanel -or -not $script:NewTaskTextBox) {
        return
    }

    if ($ClearText) {
        $script:NewTaskTextBox.Text = ''
    }

    $script:NewTaskInputPanel.Visibility = [System.Windows.Visibility]::Collapsed
    if ($script:AddTaskButtonCard) {
        $script:AddTaskButtonCard.Visibility = [System.Windows.Visibility]::Visible
    }
    elseif ($script:AddTaskButton) {
        $script:AddTaskButton.Visibility = [System.Windows.Visibility]::Visible
    }
}

function Add-NewTaskFromInput {
    if ($script:NewTaskInputPanel -and $script:NewTaskInputPanel.Visibility -ne [System.Windows.Visibility]::Visible) {
        Show-NewTaskInput
        return
    }

    $text = $script:NewTaskTextBox.Text
    if ([string]::IsNullOrWhiteSpace((Normalize-TaskText -Text $text))) {
        Hide-NewTaskInput -ClearText
        return
    }

    if (Add-Task -Text $text) {
        $script:NewTaskTextBox.Text = ''
        Refresh-UI
    }

    Show-NewTaskInput
}

function New-MainWindow {
    [xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="380"
        MinWidth="320"
        MaxWidth="420"
        SizeToContent="Height"
        ResizeMode="NoResize"
        WindowStyle="None"
        AllowsTransparency="True"
        Background="Transparent"
        ShowInTaskbar="False"
        Topmost="True">
    <Grid Margin="0">
        <Border x:Name="CardBorder"
                Background="#44F8FCFF"
                BorderBrush="#2E000000"
                BorderThickness="1"
                CornerRadius="14"
                Padding="10,8,10,8">
            <Border.Effect>
                <DropShadowEffect BlurRadius="26" ShadowDepth="3" Opacity="0.28" Color="#000000" />
            </Border.Effect>
            <Grid>
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto" />
                    <RowDefinition Height="Auto" />
                </Grid.RowDefinitions>

                <StackPanel Grid.Row="0">
                    <TextBlock x:Name="CollapsedTaskText"
                               TextWrapping="Wrap"
                               MaxWidth="336"
                               FontSize="14"
                               Foreground="#111827" />
                </StackPanel>

                <Border x:Name="ExpandedArea"
                        Grid.Row="1"
                        Margin="0,0,0,0"
                        Visibility="Collapsed">
                    <DockPanel LastChildFill="True">
                        <StackPanel DockPanel.Dock="Bottom"
                                    Margin="0,0,0,0">
                            <Grid x:Name="AddActionRow">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="Auto" />
                                    <ColumnDefinition Width="6" />
                                    <ColumnDefinition Width="*" />
                                </Grid.ColumnDefinitions>
                                <Border x:Name="WindowDragHandle"
                                        Grid.Column="0"
                                        MinWidth="34"
                                        CornerRadius="10"
                                        BorderThickness="0"
                                        BorderBrush="Transparent"
                                        Background="Transparent"
                                        Cursor="SizeAll">
                                    <StackPanel Orientation="Vertical"
                                                HorizontalAlignment="Center"
                                                VerticalAlignment="Center">
                                        <Rectangle Width="10"
                                                   Height="2"
                                                   RadiusX="1"
                                                   RadiusY="1"
                                                   Fill="#FFFFFF"
                                                   Margin="0,0,0,2" />
                                        <Rectangle Width="10"
                                                   Height="2"
                                                   RadiusX="1"
                                                   RadiusY="1"
                                                   Fill="#FFFFFF"
                                                   Margin="0,0,0,2" />
                                        <Rectangle Width="10"
                                                   Height="2"
                                                   RadiusX="1"
                                                   RadiusY="1"
                                                   Fill="#FFFFFF" />
                                    </StackPanel>
                                </Border>
                                <Border x:Name="AddTaskButtonCard"
                                        Grid.Column="2"
                                        CornerRadius="10"
                                        BorderThickness="1"
                                        BorderBrush="#88D1D5DB"
                                        Background="Transparent">
                                    <Button x:Name="AddTaskButton"
                                            HorizontalAlignment="Stretch"
                                            HorizontalContentAlignment="Center"
                                            VerticalContentAlignment="Center"
                                            Padding="0"
                                            Background="Transparent"
                                            BorderThickness="0"
                                            FocusVisualStyle="{x:Null}"
                                            OverridesDefaultStyle="True"
                                            Cursor="Hand">
                                        <Button.Template>
                                            <ControlTemplate TargetType="{x:Type Button}">
                                                <Border Background="Transparent">
                                                    <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}"
                                                                      VerticalAlignment="{TemplateBinding VerticalContentAlignment}" />
                                                </Border>
                                            </ControlTemplate>
                                        </Button.Template>
                                        <Grid Width="16"
                                              Height="16">
                                            <Rectangle Width="12"
                                                       Height="2"
                                                       RadiusX="1"
                                                       RadiusY="1"
                                                       Fill="#FFFFFF"
                                                       HorizontalAlignment="Center"
                                                       VerticalAlignment="Center" />
                                            <Rectangle Width="2"
                                                       Height="12"
                                                       RadiusX="1"
                                                       RadiusY="1"
                                                       Fill="#FFFFFF"
                                                       HorizontalAlignment="Center"
                                                       VerticalAlignment="Center" />
                                        </Grid>
                                    </Button>
                                </Border>
                                <Border x:Name="NewTaskInputPanel"
                                        Grid.Column="2"
                                        Visibility="Collapsed">
                                    <TextBox x:Name="NewTaskTextBox"
                                             AcceptsReturn="True"
                                             TextWrapping="Wrap"
                                             VerticalScrollBarVisibility="Auto"
                                             MinLines="1"
                                             MaxLines="6"
                                             FontSize="12"
                                             Padding="0"
                                             BorderBrush="#22000000"
                                             BorderThickness="1" />
                                </Border>
                            </Grid>
                        </StackPanel>

                        <ScrollViewer x:Name="TaskScrollViewer"
                                      VerticalScrollBarVisibility="Auto"
                                      MaxHeight="470">
                            <StackPanel x:Name="TaskListPanel"
                                        Background="Transparent" />
                        </ScrollViewer>
                    </DockPanel>
                </Border>
            </Grid>
        </Border>
    </Grid>
</Window>
'@

    $reader = [System.Xml.XmlNodeReader]::new($xaml)
    $window = [System.Windows.Markup.XamlReader]::Load($reader)

    $script:MainWindow = $window
    $script:CardBorder = [System.Windows.Controls.Border]$window.FindName('CardBorder')
    if ($script:CardBorder) {
        $script:CardBorder.Background = New-HexBrush -Hex $script:MainCardBackgroundHex
        $script:CardBorder.Padding = $script:CardPaddingCollapsed
    }
    $script:CollapsedTaskText = [System.Windows.Controls.TextBlock]$window.FindName('CollapsedTaskText')
    $script:ExpandedArea = [System.Windows.Controls.Border]$window.FindName('ExpandedArea')
    $script:TaskListPanel = [System.Windows.Controls.StackPanel]$window.FindName('TaskListPanel')
    $script:TaskScrollViewer = [System.Windows.Controls.ScrollViewer]$window.FindName('TaskScrollViewer')
    $script:AddActionRow = [System.Windows.Controls.Grid]$window.FindName('AddActionRow')
    $script:WindowDragHandle = [System.Windows.Controls.Border]$window.FindName('WindowDragHandle')
    $script:NewTaskInputPanel = [System.Windows.Controls.Border]$window.FindName('NewTaskInputPanel')
    $script:NewTaskTextBox = [System.Windows.Controls.TextBox]$window.FindName('NewTaskTextBox')
    $script:AddTaskButton = [System.Windows.Controls.Button]$window.FindName('AddTaskButton')
    $script:AddTaskButtonCard = [System.Windows.Controls.Border]$window.FindName('AddTaskButtonCard')
    if ($script:CollapsedTaskText) {
        $script:CollapsedTaskText.Margin = [System.Windows.Thickness]::new($script:CollapsedTextLeftOffset, 0, 0, 0)
    }
    if ($script:ExpandedArea) {
        $script:ExpandedArea.Margin = [System.Windows.Thickness]::new(0, $script:ExpandedTopGap, 0, 0)
    }
    if ($script:AddActionRow) {
        $script:AddActionRow.Margin = [System.Windows.Thickness]::new(0, $script:AddActionTopGap, 0, $script:TaskRowGap)
    }
    if ($script:AddTaskButtonCard) {
        $script:AddTaskButtonCard.Padding = $script:TaskRowPadding
        $script:AddTaskButtonCard.Margin = [System.Windows.Thickness]::new(0)
        $script:AddTaskButtonCard.BorderBrush = New-HexBrush -Hex $script:TaskCardBorderHex
    }
    if ($script:NewTaskTextBox) {
        $script:NewTaskTextBox.FontSize = 12
        $script:NewTaskTextBox.Padding = [System.Windows.Thickness]::new(0)
    }
    if ($script:WindowDragHandle) {
        $script:WindowDragHandle.Padding = $script:TaskRowPadding
    }

    $window.Add_ContentRendered({
            Refresh-UI
            Set-WindowPosition
        })

    $window.Add_SizeChanged({
            Set-WindowPosition
        })

    $window.Add_Deactivated({
            if ($script:IsExpanded) {
                Set-Expanded -Expanded:$false
            }
        })

    $window.Add_Closing({
            try {
                Save-TaskStore
            }
            catch {
                # ignore final save failure
            }
        })

    $window.Add_Closed({
            $script:IsShuttingDown = $true
            Cancel-ScheduledCollapse
            Reset-DragPreviewState
            if ($script:CollapseTimer) {
                $script:CollapseTimer = $null
            }
            if ($script:NotifyIcon) {
                $script:NotifyIcon.Visible = $false
                $script:NotifyIcon.Dispose()
                $script:NotifyIcon = $null
            }
            if ($script:WpfApp) {
                $script:WpfApp.Shutdown()
            }
        })

    $script:CardBorder.Add_MouseEnter({
            Cancel-ScheduledCollapse
            Set-Expanded -Expanded:$true
        })

    $script:CardBorder.Add_MouseLeave({
            if ($script:IsExpanded -and -not $script:IsDragging -and -not $script:IsWindowMoving) {
                Schedule-Collapse
            }
        })

    if ($script:WindowDragHandle) {
        $script:WindowDragHandle.Add_MouseLeftButtonDown({
                param($sender, $eventArgs)
                Start-WindowMoveDrag -MouseEventArgs $eventArgs
            })
    }

    $script:AddTaskButton.Add_Click({
            Show-NewTaskInput
        })

    $script:NewTaskTextBox.Add_PreviewKeyDown({
            param($sender, $eventArgs)
            $hasShift = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
            if ($eventArgs.Key -eq [System.Windows.Input.Key]::Enter -and -not $hasShift) {
                Add-NewTaskFromInput
                $eventArgs.Handled = $true
                return
            }
            if ($eventArgs.Key -eq [System.Windows.Input.Key]::Escape) {
                $sender.Text = ''
                $eventArgs.Handled = $true
            }
        })

    $script:TaskListPanel.AllowDrop = $true
    $script:TaskListPanel.Add_DragOver({
            param($sender, $eventArgs)
            if ($eventArgs.Data.GetDataPresent('task-id')) {
                $eventArgs.Effects = [System.Windows.DragDropEffects]::Move
                $position = $eventArgs.GetPosition($script:TaskListPanel)
                Update-DragPreviewFromMouseY -MouseY $position.Y
            }
            else {
                $eventArgs.Effects = [System.Windows.DragDropEffects]::None
                Reset-DragPreviewState
            }
            $eventArgs.Handled = $true
        })

    $script:TaskListPanel.Add_Drop({
            param($sender, $eventArgs)
            if (-not $eventArgs.Data.GetDataPresent('task-id')) {
                Reset-DragPreviewState
                return
            }

            $sourceTaskId = [string]$eventArgs.Data.GetData('task-id')
            $targetIndex = if ($script:DropInsertIndex -ge 0) { $script:DropInsertIndex } else { Get-ClosestInsertIndexFromMouseY -MouseY ($eventArgs.GetPosition($script:TaskListPanel).Y) }
            Move-TaskToIndex -SourceTaskId $sourceTaskId -TargetIndex $targetIndex
            Reset-DragPreviewState
            Refresh-UI
            $eventArgs.Handled = $true
        })

    return $window
}

function Initialize-TrayIcon {
    $script:NotifyIcon = [System.Windows.Forms.NotifyIcon]::new()
    $script:NotifyIcon.Icon = [System.Drawing.SystemIcons]::Information
    $script:NotifyIcon.Visible = $true
    $script:NotifyIcon.Text = 'Task Stack'

    $menu = [System.Windows.Forms.ContextMenuStrip]::new()
    $exitItem = $menu.Items.Add('Exit')
    $exitItem.add_Click({
            if ($script:MainWindow -and -not $script:IsShuttingDown) {
                $script:IsShuttingDown = $true
                $script:MainWindow.Close()
            }
        })

    $script:NotifyIcon.ContextMenuStrip = $menu

    $script:NotifyIcon.add_DoubleClick({
            if ($script:MainWindow) {
                $script:MainWindow.Activate() | Out-Null
                Set-Expanded -Expanded:$true
            }
        })
}

function Test-UiBuild {
    $window = New-MainWindow
    $window.Close()
    $script:MainWindow = $null
}

try {
    if (-not (Enter-SingleInstance)) {
        return
    }

    Initialize-TaskStore

    if (-not $ValidateOnly) {
        Save-TimelineTextFile
    }

    if ($ValidateOnly) {
        Test-UiBuild
        Write-Output 'Validation passed.'
        return
    }

    $window = New-MainWindow
    Initialize-TrayIcon

    $script:WpfApp = [System.Windows.Application]::new()
    $script:WpfApp.ShutdownMode = [System.Windows.ShutdownMode]::OnExplicitShutdown
    $null = $script:WpfApp.Run($window)
}
catch {
    [System.Windows.Forms.MessageBox]::Show(
        "Failed to start.`n$($_.Exception.Message)",
        'Task Stack',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
}
finally {
    Cancel-ScheduledCollapse
    Reset-DragPreviewState
    if ($script:NotifyIcon) {
        $script:NotifyIcon.Visible = $false
        $script:NotifyIcon.Dispose()
        $script:NotifyIcon = $null
    }
    Exit-SingleInstance
}
