<#
  TaskManager.ps1  (Task Manager v1.17)
  A task manager for Windows written in PowerShell. It needs no installs and no admin rights: it only uses
  the Windows Forms library built into Windows. Runs in Windows PowerShell 5.1 and PowerShell 7 on Windows.

  Run:   powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File .\TaskManager.ps1
         (or paste the whole script into a PowerShell window)
  Other file: add -DataFile "D:\Some\Folder\TaskManager.json" (or just a folder) to use a different save file.
  Data:  everything is saved to $HOME\TaskManager.json (or the -DataFile path). Older files (PSTasks.json, and the format used before
         weeks were added) are converted automatically, and a backup copy is kept.

  =====================================================================================================
  WHAT IT DOES (for people using it)
  =====================================================================================================
  Sidebar   : navy panel on the left. A week selector at the top (arrows go back/forward a week), then the
              pages: Tasks, Projects, Questions, On Leave, Snoozed, Reports and Settings (Ctrl+Tab works too).
  Tasks     : tasks live in collapsible sections and subsections (click a heading to collapse it; empty ones
              collapse by themselves). Priorities: Critical (red), High (amber), Normal, Low. Tasks can have
              a due date, a project, a repeat, and details (typed in the pane on the right, saved as you type).
              Up/down arrows on each row move a task to the previous/next section; right-click an arrow to jump
              to any section. "Show:" Completed / Snoozed / Comments controls what the page lists.
  Comments  : tick "Comment" next to Add to put a note in a section (no priority, due date or status).
  Snooze    : hide a task until later (an hour, tomorrow morning, next Monday, a week, a month, or a date).
              Snoozed tasks wait on the Snoozed page and come back with a notification.
  Repeating : Daily / Weekdays / Weekly / Every 2 weeks / Monthly / Yearly. Finishing one creates the next,
              which stays hidden ("Upcoming") until its day/week/month starts. If a repeat isn't done by the
              end of its period it becomes "Missed" and the current period's copy replaces it.
  Weeks     : each week (Sunday-Saturday) keeps its own sections, projects, tasks, questions and leave. A task
              shows in the weeks from when it was added to the week it was finished. When a new week starts
              the app offers to carry unfinished work over (Yes is the default). "Not yet" keeps you in last
              week; an amber "Start new week" button above Settings asks again when you're ready.
  Projects  : projects with a status, due date and notes; tasks link to them. Shows progress across weeks.
  Questions : questions with "who to ask"; the answer is typed in the pane on the right. Writing an answer
              marks the question answered.
  On Leave  : Working / AM / PM / All day for each weekday, with a note. "All week" fills Monday-Friday.
  Reports   : Today, This week, Last week, This month, Last month or This year. Grouped by section (default)
              or Completed / Open; On leave comes first and Questions last. Details: Don't show / Partial /
              Full (default). Copy report (formatted for Outlook/Word/Teams, plain text for Notepad) or
              Export CSV.
  Briefing  : a window listing open Critical and High tasks at startup and every day at a set time (6 AM).
  Settings  : briefing on/off and time, what double-click does, the snooze "morning" time, and backups:
              a copy of the save file every day at 6 AM (next to the save file unless you pick a folder),
              plus Back up now and Restore from backup.
  Editing   : right-click any task, comment, question or project > "View / edit all details..." to change
              every field, including the dates it was added, completed, answered or snoozed until.
  Transfer  : right-click a task > Transfer... to hand it to someone (name optional). It's marked completed
              and "Transferred"; a transferred repeating task stops repeating. Un-ticking it reopens it.
  Shortcuts : Enter = add, Space = done/undo, S = snooze menu, F2 = rename, Delete = delete,
              Ctrl+Up / Ctrl+Down = move to previous/next section. Right-click for everything else.

  =====================================================================================================
  HOW THE CODE IS ORGANISED (for people reading or changing it)
  =====================================================================================================
  The script runs from top to bottom: it defines settings and helper functions, builds the window and its
  controls, wires up events, loads the data, and finally calls $form.ShowDialog(), which runs the app until
  the window closes. The main parts, in order:

    1. Single-instance check  - a named mutex makes sure only one copy runs (two copies would overwrite each
                                other's saves).
    2. Data                   - Load-Data / Save-Data and the record "repair" functions. See DATA MODEL below.
    3. Window and theme       - the form, the top "add" bar, the bottom action bar, colours and button styles.
    4. Pages                  - one TabPage per page (Tasks, Projects, Questions, On Leave, Snoozed, Reports,
                                Settings). The tab strip itself is hidden; the sidebar switches pages.
    5. Lists and drawing      - New-TaskRow builds a row; Draw-TaskSubItem custom-draws it (details preview,
                                repeat tag, priority highlight).
    6. Actions                - Toggle-Done, Snooze-Selected, Remove-Selected, Move-TaskSection, ... They act on
                                Get-SelectedTasks, which knows which list belongs to the page on screen.
    7. Feature areas          - sections, menus, projects, reports, briefing, new week, questions, leave, the
                                "all details" editor. Each starts with a banner comment.
    8. Events and start-up    - button/timer handlers, then Load-Data, Use-Week and $form.ShowDialog().

  DATA MODEL
    $script:Weeks      hashtable: week key (that week's Sunday, "yyyy-MM-dd") -> @{ Sections; Projects; Tasks;
                       Questions; Leave }. Every week holds its own copies; carrying work into a new week copies
                       the records (same Id), so older weeks keep a record of how things were.
    $script:Tasks, $script:Sections, $script:Projects, $script:Questions, $script:Leave
                       always point at the lists of the week ON SCREEN (see Use-Week). Most code uses these.
    Task fields        Id, Title, Section, Priority, Due, Done, DoneDate, SnoozeUntil, AutoSnooze (an upcoming
                       repeat), Created, Notes (the details), ProjectId, Repeat, NextId (the next repeat's Id),
                       IsComment, Missed, MissedDate. Dates are strings: "yyyy-MM-dd" (or with time for snooze).
    Sections           a flat, ordered list of paths. Subsections are written "Parent > Child" using the
                       character in $Sep, so a section's children are the entries that start with its path.
    Reports            look across all weeks with Get-TaskPool (latest copy of each task by Id).
    $script:Settings   briefing, double-click and snooze settings, saved in the same file.

  REFRESHING THE SCREEN
    Changes call Save-Data and then Request-Refresh, which rebuilds every page a moment later on a timer
    (Refresh-All). Rebuilding later, not straight away, matters: a click handler must not dispose the very
    control it is running on.

  POWERSHELL / WINFORMS THINGS TO KNOW
    - Event handlers are script blocks. Inside them $this is the control and $_ is the event arguments.
      Inside a "switch" statement $_ becomes the value being switched on, so copy the event first ($e = $_).
    - Windows PowerShell 5.1 has no .Count on a single object, so wrap results in @(...) before counting.
    - Docking: controls added LATER dock FIRST. Add the Fill control first, then the Top/Bottom/Left ones.
    - Records made while the app runs must have every field (Repair-Task fills them in); use Set-Field to set
      a field that an older record might not have.
    - The file is kept to plain ASCII so Windows PowerShell 5.1 reads it correctly; special characters
      (arrows, check boxes) are written as [char]0x.... codes.
    - $AppVersion near the top is the version shown in the window title.
#>

# Command line: -DataFile picks where the save file is (a file, or a folder to keep TaskManager.json in).
#   powershell -File .\TaskManager.ps1 -DataFile "D:\Work\TaskManager.json"
param([string]$DataFile)

Add-Type -AssemblyName System.Windows.Forms, System.Drawing, Microsoft.VisualBasic
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------------
#  Where the save file is: -DataFile if given (a folder means "TaskManager.json in that folder"),
#  otherwise TaskManager.json in your user folder.
# ---------------------------------------------------------------------
$script:CustomDataFile = [bool]$DataFile
if ($DataFile) {
    $DataFile = [Environment]::ExpandEnvironmentVariables($DataFile.Trim('"').Trim())
    if (-not [System.IO.Path]::IsPathRooted($DataFile)) { $DataFile = Join-Path (Get-Location).Path $DataFile }
    if ((Test-Path -LiteralPath $DataFile -PathType Container) -or $DataFile.EndsWith('\') -or $DataFile.EndsWith('/')) {
        $DataFile = Join-Path $DataFile 'TaskManager.json'
    }
    $DataFile = [System.IO.Path]::GetFullPath($DataFile)
    $dataDir = Split-Path -Parent $DataFile
    if ($dataDir -and -not (Test-Path -LiteralPath $dataDir)) { [void](New-Item -ItemType Directory -Path $dataDir -Force) }
} else {
    $DataFile = Join-Path $HOME 'TaskManager.json'
}

# ---------------------------------------------------------------------
#  Only one copy per save file at a time (two copies saving the same file could overwrite each other's
#  changes). Uses a named Windows mutex for your sign-in session; no admin needed. Copies using
#  different save files (-DataFile) can run side by side. If a copy with this file is already open,
#  this one asks it to come to the front and then quits.
# ---------------------------------------------------------------------
$sha = [System.Security.Cryptography.SHA256]::Create()
$fileTag = ([System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($DataFile.ToLowerInvariant())))).Replace('-', '').Substring(0, 16)
$sha.Dispose()
$script:InstanceMutex = New-Object System.Threading.Mutex($false, "Local\TaskManager.ps1.$fileTag")
$script:ShowSignal    = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, "Local\TaskManager.ps1.Show.$fileTag")
$owned = $false
try { $owned = $script:InstanceMutex.WaitOne(0) }
catch [System.Threading.AbandonedMutexException] { $owned = $true }   # an earlier copy crashed; take over
if (-not $owned) {
    [void]$script:ShowSignal.Set()
    $script:ShowSignal.Dispose(); $script:InstanceMutex.Dispose()
    return
}

$AppName          = 'Task Manager'
$AppVersion       = '1.17'                                 # shown in the window title
$AppTitle         = "$AppName v$AppVersion"
$OldDataFile      = Join-Path $HOME 'PSTasks.json'          # name used by earlier versions (only used with the default save file)
$DefaultSections  = @('Focus', 'In progress', 'Waiting on others', 'Backlog')
$script:Tasks     = New-Object System.Collections.ArrayList
$script:Sections  = New-Object System.Collections.ArrayList
$script:Projects  = New-Object System.Collections.ArrayList
$script:Questions = New-Object System.Collections.ArrayList
$script:Leave     = @{}                                      # the viewed week's leave: date (yyyy-MM-dd) -> @{ Part; Note }
$script:Weeks     = @{}                                     # week key (Sunday, yyyy-MM-dd) -> that week's data
$script:Deleted   = @{}                                     # Ids of deleted tasks, so older weeks' copies don't bring them back
$script:ViewWeek  = $null
$script:ProjectComboIds = @()
$script:SelectProjectId = $null
$script:MainLists = New-Object System.Collections.ArrayList
$script:Collapsed = @{}
$script:GroupBy   = 'Section'
$script:Settings  = @{ BriefingEnabled = $true; BriefingTime = '06:00'; LastBriefing = $null; DoubleClick = 'Rename'; SnoozeTime = '06:00'
                       BackupFolder = ''; LastBackup = $null }      # BackupFolder empty = the save file's folder
$DoubleClickChoices = @('Rename', 'Mark done / undone', 'Edit details')
$script:MenuSection = $null
$script:OpenEmpty  = @{}                                  # empty sections opened by a click (this session only)
$script:Reselect  = $null
$MoveGlyphs       = [string][char]0x25B2 + '      ' + [string][char]0x25BC

# =====================================================================
#  Data
# =====================================================================
function ConvertTo-DateText($v, [switch]$WithTime) {
    if ($null -eq $v -or "$v" -eq '') { return $null }
    $fmt = if ($WithTime) { 'yyyy-MM-ddTHH:mm:ss' } else { 'yyyy-MM-dd' }
    try { return ([datetime]$v).ToString($fmt) } catch { return $null }
}

# Set a field on a task even if this record doesn't have it yet (records made before a field existed)
function Set-Field($obj, [string]$name, $value) {
    if ($obj.PSObject.Properties.Name -contains $name) { $obj.$name = $value }
    else { $obj | Add-Member -NotePropertyName $name -NotePropertyValue $value }
}

# Fills in any missing fields on a task loaded from the file (older versions had fewer) and tidies their values
function Repair-Task($t) {
    foreach ($p in 'Id', 'Section', 'Priority', 'Due', 'Done', 'DoneDate', 'SnoozeUntil', 'Created', 'Notes', 'ProjectId', 'Repeat', 'NextId', 'AutoSnooze', 'IsComment', 'Missed', 'MissedDate', 'Transferred', 'TransferredTo') {
        if ($t.PSObject.Properties.Name -notcontains $p) { $t | Add-Member -NotePropertyName $p -NotePropertyValue $null }
    }
    if (-not $t.Id)       { $t.Id = [guid]::NewGuid().ToString() }
    if (-not $t.Section)  { $t.Section = [string]$script:Sections[0] }
    if ($t.IsComment) { $t.Priority = $null }                          # comments have no priority
    elseif (-not $t.Priority) { $t.Priority = 'Normal' }
    $t.Done        = [bool]$t.Done
    $t.IsComment   = [bool]$t.IsComment
    $t.Missed      = [bool]$t.Missed
    $t.Transferred = [bool]$t.Transferred
    $t.Due         = ConvertTo-DateText $t.Due
    $t.SnoozeUntil = ConvertTo-DateText $t.SnoozeUntil -WithTime
    $t.DoneDate    = ConvertTo-DateText $t.DoneDate
    $t.Created     = ConvertTo-DateText $t.Created
    $t
}

# Fills in any missing fields on a project loaded from the file
function Repair-Project($p) {
    foreach ($n in 'Id', 'Name', 'Status', 'Due', 'Notes', 'Created') {
        if ($p.PSObject.Properties.Name -notcontains $n) { $p | Add-Member -NotePropertyName $n -NotePropertyValue $null }
    }
    if (-not $p.Id)     { $p.Id = [guid]::NewGuid().ToString() }
    if (-not $p.Name)   { $p.Name = 'Untitled project' }
    if (-not $p.Status) { $p.Status = 'Active' }
    $p.Due = ConvertTo-DateText $p.Due
    $p
}

# =====================================================================
#  Weeks: every week (Sunday to Saturday) keeps its own sections, projects and tasks.
#  $script:Tasks / $script:Sections / $script:Projects always point at the week being viewed.
# =====================================================================
function Get-WeekStart([datetime]$d) { $d.Date.AddDays(-[int]$d.DayOfWeek) }          # the Sunday of that week
# The key used to store a week: its Sunday as yyyy-MM-dd
function Get-WeekKey([datetime]$d)   { (Get-WeekStart $d).ToString('yyyy-MM-dd') }
# The key of the real current week (not the week on screen)
function Get-ThisWeekKey             { Get-WeekKey (Get-Date) }

# A week key as readable dates, e.g. "Dec 6 - 12, 2026"
function Format-WeekRange([string]$key) {
    $s = [datetime]$key; $e = $s.AddDays(6)
    if ($s.Month -eq $e.Month) { $s.ToString('MMM d') + ' - ' + $e.ToString('d, yyyy') }
    elseif ($s.Year -eq $e.Year) { $s.ToString('MMM d') + ' - ' + $e.ToString('MMM d, yyyy') }
    else { $s.ToString('MMM d, yyyy') + ' - ' + $e.ToString('MMM d, yyyy') }
}

# An empty week: its own sections, projects, tasks, questions and leave
function New-WeekData {
    @{
        Sections = New-Object System.Collections.ArrayList
        Projects = New-Object System.Collections.ArrayList
        Tasks    = New-Object System.Collections.ArrayList
        Questions = New-Object System.Collections.ArrayList
        Leave    = @{}                                                 # date -> @{ Part = 'AM' | 'PM' | 'All day'; Note }
    }
}

# Work in a week (tasks, projects, questions). Leave on its own doesn't count, so planning leave
# for a future week doesn't stop the new-week prompt from offering last week's work.
function Test-WeekHasData($w) { $w -and ($w.Tasks.Count -or $w.Projects.Count -or $w.Questions.Count) }
# True if any day in the week has leave or a leave note
function Test-WeekHasLeave($w) { $w -and @($w.Leave.Values | Where-Object { $_.Part -or $_.Note }).Count }

# A question: Title = the question, Notes = the answer (so search and previews work like tasks)
function Repair-Question($q) {
    foreach ($n in 'Id', 'Kind', 'Title', 'Ask', 'Notes', 'Answered', 'AnsweredDate', 'Created') {
        if ($q.PSObject.Properties.Name -notcontains $n) { $q | Add-Member -NotePropertyName $n -NotePropertyValue $null }
    }
    if (-not $q.Id) { $q.Id = [guid]::NewGuid().ToString() }
    $q.Kind = 'Question'
    $q.Answered = [bool]$q.Answered
    $q.AnsweredDate = ConvertTo-DateText $q.AnsweredDate
    $q.Created = ConvertTo-DateText $q.Created
    $q
}

# All questions across weeks (latest copy of each)
function Get-QuestionPool {
    $latest = @{}
    foreach ($k in @($script:Weeks.Keys | Sort-Object)) { foreach ($q in $script:Weeks[$k].Questions) { $latest[[string]$q.Id] = $q } }
    @($latest.Values)
}

# The nearest week (before $key, or failing that after it) that has any tasks or projects
function Get-NearestWeekKey([string]$key, [switch]$BeforeOnly) {
    $withData = @($script:Weeks.Keys | Where-Object { $_ -ne $key -and (Test-WeekHasData $script:Weeks[$_]) })
    $before = @($withData | Where-Object { $_ -lt $key } | Sort-Object -Descending)
    if ($before.Count) { return $before[0] }
    if ($BeforeOnly) { return $null }
    $after = @($withData | Where-Object { $_ -gt $key } | Sort-Object)
    if ($after.Count) { return $after[0] }
    $null
}

# Makes sure a week exists in memory. A new, empty week gets the section list of the nearest week.
function Ensure-Week([string]$key) {
    if ($script:Weeks.ContainsKey($key)) { return $script:Weeks[$key] }
    $w = New-WeekData
    $near = Get-NearestWeekKey $key
    $src = if ($near) { $script:Weeks[$near].Sections } elseif ($script:Weeks.Count) { $script:Weeks[@($script:Weeks.Keys)[0]].Sections } else { $DefaultSections }
    foreach ($s in $src) { [void]$w.Sections.Add([string]$s) }
    if (-not $w.Sections.Count) { foreach ($s in $DefaultSections) { [void]$w.Sections.Add($s) } }
    $script:Weeks[$key] = $w
    $w
}

# Point the app's lists at a week's data (no screen refresh)
function Use-Week([string]$key) {
    $w = Ensure-Week $key
    $script:ViewWeek = $key
    $script:Tasks    = $w.Tasks
    $script:Sections = $w.Sections
    $script:Projects = $w.Projects
    $script:Questions = $w.Questions
    $script:Leave     = $w.Leave
}

# All tasks across weeks (up to and including $upTo when given), keeping only the latest copy of each task
function Get-TaskPool([string]$upTo) {
    $latest = @{}
    foreach ($k in @($script:Weeks.Keys | Sort-Object)) {
        if ($upTo -and $k -gt $upTo) { continue }
        foreach ($t in $script:Weeks[$k].Tasks) { if (-not $script:Deleted.ContainsKey([string]$t.Id)) { $latest[[string]$t.Id] = $t } }
    }
    @($latest.Values)
}

# Tasks of the real current week (used by snooze wake-ups and the daily briefing)
function Get-CurrentWeekTasks {
    $k = Get-ThisWeekKey
    if ($script:Weeks.ContainsKey($k)) { @($script:Weeks[$k].Tasks) } else { @() }
}

# Makes an independent copy of a task/project/question (used when carrying work into a new week)
function Copy-Record($o) {
    $h = [ordered]@{}
    foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = $p.Value }
    [pscustomobject]$h
}

# Reads TaskManager.json (or older formats) into $script:Weeks, applying one-time fixes for older data
function Load-Data {
    $script:Weeks = @{}; $script:Collapsed = @{}
    $data = $null
    # First run with the new file name: bring over tasks from the old file (kept as a backup)
    if (-not $script:CustomDataFile -and -not (Test-Path $DataFile) -and (Test-Path $OldDataFile)) { Copy-Item -Path $OldDataFile -Destination $DataFile }
    if (Test-Path $DataFile) {
        $raw = Get-Content $DataFile -Raw
        if ($raw -and $raw.Trim()) { $data = $raw | ConvertFrom-Json }
    }

    # Settings and view options
    if ($null -ne $data -and -not ($data -is [array]) -and $data.PSObject.Properties.Name -contains 'Version') {
        if ($data.Collapsed) { foreach ($p in $data.Collapsed.PSObject.Properties) { $script:Collapsed[$p.Name] = [bool]$p.Value } }
        if ($data.GroupBy)   { $script:GroupBy = [string]$data.GroupBy }
        if ($data.PSObject.Properties.Name -contains 'DeletedIds') { foreach ($d in @($data.DeletedIds)) { if ($d) { $script:Deleted[[string]$d] = $true } } }
        if ($data.PSObject.Properties.Name -contains 'Settings' -and $data.Settings) {
            foreach ($sp in $data.Settings.PSObject.Properties) { $script:Settings[$sp.Name] = $sp.Value }
        }
    }

    # Gather raw week data: v3 files have Weeks; older files become this week
    $rawWeeks = @()
    if ($null -ne $data -and -not ($data -is [array]) -and $data.PSObject.Properties.Name -contains 'Weeks') {
        foreach ($wp in $data.Weeks.PSObject.Properties) {
            $qs = if ($wp.Value.PSObject.Properties.Name -contains 'Questions') { @($wp.Value.Questions) } else { @() }
            $lv = @{}
            if ($wp.Value.PSObject.Properties.Name -contains 'Leave' -and $wp.Value.Leave) {
                foreach ($lp in $wp.Value.Leave.PSObject.Properties) {
                    $lv[[string]$lp.Name] = @{ Part = [string]$lp.Value.Part; Note = [string]$lp.Value.Note }
                }
            }
            $rawWeeks += @{ Key = [string]$wp.Name; Sections = @($wp.Value.Sections); Projects = @($wp.Value.Projects); Tasks = @($wp.Value.Tasks); Questions = $qs; Leave = $lv }
        }
    } elseif ($null -ne $data) {
        # Older file: keep a backup copy before it's rewritten in the weekly format
        $backup = Join-Path (Split-Path -Parent $DataFile) 'TaskManager.before-weeks.json'
        if (-not (Test-Path $backup)) { Copy-Item -Path $DataFile -Destination $backup -ErrorAction SilentlyContinue }
        if ($data -is [array] -or $data.PSObject.Properties.Name -notcontains 'Tasks') {
            $rawWeeks += @{ Key = Get-ThisWeekKey; Sections = @(); Projects = @(); Tasks = @($data) }      # v1: plain list
        } else {
            $projects = if ($data.PSObject.Properties.Name -contains 'Projects') { @($data.Projects) } else { @() }
            $rawWeeks += @{ Key = Get-ThisWeekKey; Sections = @($data.Sections); Projects = $projects; Tasks = @($data.Tasks) }
        }
    }

    foreach ($rw in $rawWeeks) {
        $w = New-WeekData
        foreach ($s in $rw.Sections) { if ($s) { [void]$w.Sections.Add([string]$s) } }
        if (-not $w.Sections.Count) { foreach ($s in $DefaultSections) { [void]$w.Sections.Add($s) } }
        # Repair-Task falls back to the first section of the week being repaired
        $script:Sections = $w.Sections
        foreach ($p in $rw.Projects) { if ($p) { [void]$w.Projects.Add((Repair-Project $p)) } }
        foreach ($t in $rw.Tasks) {
            if ($null -eq $t) { continue }
            $t = Repair-Task $t
            if ($w.Sections -notcontains $t.Section) { [void]$w.Sections.Add([string]$t.Section) }
            [void]$w.Tasks.Add($t)
        }
        foreach ($q in @($rw.Questions)) { if ($q) { [void]$w.Questions.Add((Repair-Question $q)) } }
        if ($rw.Leave) { foreach ($dk in @($rw.Leave.Keys)) { $w.Leave[$dk] = $rw.Leave[$dk] } }
        $script:Weeks[$rw.Key] = $w
    }
    # One-time fix: questions that already have an answer written count as answered
    if (-not $script:Settings.AnsweredFix) {
        foreach ($w in @($script:Weeks.Values)) {
            foreach ($q in $w.Questions) {
                if (-not $q.Answered -and ([string]$q.Notes).Trim()) { $q.Answered = $true; $q.AnsweredDate = (Get-Date).ToString('yyyy-MM-dd') }
            }
        }
        $script:Settings.AnsweredFix = $true
    }
    # One-time fix: if a task was finished in an earlier week after it had been carried forward,
    # close the carried copies too (so it doesn't keep showing as open in later weeks)
    if (-not $script:Settings.CopySyncFix) {
        foreach ($k in @($script:Weeks.Keys | Sort-Object)) {
            foreach ($t in @($script:Weeks[$k].Tasks | Where-Object { $_.Done })) {
                foreach ($k2 in @($script:Weeks.Keys)) {
                    if ($k2 -le $k) { continue }
                    foreach ($x in $script:Weeks[$k2].Tasks) {
                        if ($x.Id -eq $t.Id -and -not $x.Done) { $x.Done = $true; $x.DoneDate = $t.DoneDate; $x.SnoozeUntil = $null; $x.NextId = $t.NextId }
                    }
                }
            }
        }
        $script:Settings.CopySyncFix = $true
    }
}

# Writes everything to TaskManager.json safely (temporary file first, then swapped in)
function Save-Data {
    $weeks = [ordered]@{}
    $thisWeek = Get-ThisWeekKey
    foreach ($k in @($script:Weeks.Keys | Sort-Object)) {
        $w = $script:Weeks[$k]
        # Empty weeks you only browsed to aren't saved (this week and the one on screen always are)
        if (-not (Test-WeekHasData $w) -and -not (Test-WeekHasLeave $w) -and $k -ne $thisWeek -and $k -ne $script:ViewWeek) { continue }
        $leaveOut = [ordered]@{}
        foreach ($dk in @($w.Leave.Keys | Sort-Object)) {
            $e = $w.Leave[$dk]
            if ($e.Part -or $e.Note) { $leaveOut[$dk] = [ordered]@{ Part = [string]$e.Part; Note = [string]$e.Note } }
        }
        $weeks[$k] = [ordered]@{ Sections = @($w.Sections); Projects = @($w.Projects); Tasks = @($w.Tasks); Questions = @($w.Questions); Leave = $leaveOut }
    }
    $obj = [ordered]@{
        Version   = 3
        GroupBy   = $script:GroupBy
        Settings  = $script:Settings
        Collapsed = $script:Collapsed
        DeletedIds = @($script:Deleted.Keys)
        Weeks     = $weeks
    }
    # Write to a temporary file first, then swap it in, so a crash mid-save can't leave a half-written file
    $tmp = "$DataFile.tmp"
    $json = ConvertTo-Json -InputObject $obj -Depth 10
    Set-Content -Path $tmp -Value $json -Encoding UTF8
    try { Move-Item -Path $tmp -Destination $DataFile -Force -ErrorAction Stop }
    catch {   # file briefly locked (e.g. by antivirus or sync): write directly instead
        Set-Content -Path $DataFile -Value $json -Encoding UTF8
        Remove-Item -Path $tmp -ErrorAction SilentlyContinue
    }
}

# A task's state for display: Done, Missed, Overdue, Due today or Open
function Get-TaskStatus($t) {
    if ($t.Done) { return 'Done' }
    if ($t.Missed) { return 'Missed' }
    if ($t.Due) {
        $d = [datetime]$t.Due; $today = (Get-Date).Date
        if ($d -lt $today) { return 'Overdue' }
        if ($d -eq $today) { return 'Due today' }
    }
    'Open'
}

# Which group a task falls in when the Tasks page is grouped by due date
function Get-DueBucket($t) {
    if (-not $t.Due) { return 'No due date' }
    $d = [datetime]$t.Due; $today = (Get-Date).Date
    if ($d -lt $today) { 'Overdue' }
    elseif ($d -eq $today) { 'Today' }
    elseif ($d -le $today.AddDays(7)) { 'Next 7 days' }
    else { 'Later' }
}

# True if the task is snoozed (has a snooze time and is not done)
function Test-Snoozed($t) { ([bool]$t.SnoozeUntil) -and (-not $t.Done) }

# True if the task/question matches the search box (title or details)
function Test-Match($t) {
    $q = $search.Text.Trim()
    (-not $q) -or ([string]$t.Title).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0 -or
                  ([string]$t.Notes).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0
}

# The text shown in the Task column
function Get-RowTitle($t) { [string]$t.Title }

# One-line summary of a task's details: non-empty lines joined with " / "
function Get-InlineDetails($t) {
    $lines = @(([string]$t.Notes) -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $s = $lines -join '  /  '
    if ($s.Length -gt 300) { $s = $s.Substring(0, 300) }
    $s
}

# A short preview of the details, used as the hover tooltip
function Get-NotePreview($t) {
    $n = ([string]$t.Notes).Trim()
    if ($n.Length -gt 300) { $n = $n.Substring(0, 297) + '...' }
    $n
}

# Standard task order: earliest due first, then by priority, then by title
function Sort-Tasks($items) {
    $rank = @{ Critical = 0; High = 1; Normal = 2; Low = 3 }
    $items | Sort-Object @{ Expression = { if ($_.Due) { [datetime]$_.Due } else { [datetime]::MaxValue } } },
                         @{ Expression = { $rank[[string]$_.Priority] } },
                         @{ Expression = { [string]$_.Title } }
}

# =====================================================================
#  Form and shared pieces
# =====================================================================
$form = New-Object System.Windows.Forms.Form
$form.Text          = $AppTitle
$form.Size          = New-Object System.Drawing.Size(1320, 680)
$form.MinimumSize   = New-Object System.Drawing.Size(1060, 440)
$form.BackColor     = [System.Drawing.Color]::White
$form.StartPosition = 'CenterScreen'
$form.Font          = New-Object System.Drawing.Font('Segoe UI', 9.5)
$form.KeyPreview    = $true

$boldFont   = New-Object System.Drawing.Font($form.Font, [System.Drawing.FontStyle]::Bold)
$strikeFont = New-Object System.Drawing.Font($form.Font, [System.Drawing.FontStyle]::Strikeout)
$RowHeight  = [Math]::Max(22, $form.Font.Height + 6)
$rowImages  = New-Object System.Windows.Forms.ImageList
$rowImages.ImageSize = New-Object System.Drawing.Size(1, $RowHeight)    # fixes row height so sections size exactly

$tray = New-Object System.Windows.Forms.NotifyIcon
$tray.Icon    = [System.Drawing.SystemIcons]::Information
$tray.Text    = $AppTitle
$tray.Visible = $true
$tray.Add_DoubleClick({ $form.WindowState = 'Normal'; $form.Activate() })

# Shows a Windows notification from the tray icon
function Show-Notice([string]$title, [string]$text) {
    if (-not $text) { return }
    if ($text.Length -gt 250) { $text = $text.Substring(0, 247) + '...' }
    $tray.BalloonTipTitle = $title
    $tray.BalloonTipText  = $text
    $tray.ShowBalloonTip(6000)
}

# Deferred refresh: rebuilding controls inside their own events is unsafe, so refresh a moment later
$refreshTimer = New-Object System.Windows.Forms.Timer
$refreshTimer.Interval = 15
$refreshTimer.Add_Tick({ $refreshTimer.Stop(); Refresh-All })
# Asks for the whole screen to be rebuilt a moment later (safe to call from inside any event)
function Request-Refresh { $refreshTimer.Stop(); $refreshTimer.Start() }

# =====================================================================
#  Top bar: add a task
# =====================================================================
# ---------- Theme: navy sidebar, white flat toolbars ----------
$navBack    = [System.Drawing.Color]::FromArgb(30, 42, 61)
$navHover   = [System.Drawing.Color]::FromArgb(38, 54, 79)
$navSel     = [System.Drawing.Color]::FromArgb(47, 69, 102)
$navFore    = [System.Drawing.Color]::FromArgb(199, 208, 221)
$navAccent  = [System.Drawing.Color]::FromArgb(90, 169, 255)
$lineColor  = [System.Drawing.Color]::FromArgb(226, 232, 240)
$btnBorder  = [System.Drawing.Color]::FromArgb(203, 213, 225)
$btnHover   = [System.Drawing.Color]::FromArgb(241, 245, 249)
$secBack    = [System.Drawing.Color]::FromArgb(241, 245, 249)
$subBack    = [System.Drawing.Color]::FromArgb(248, 250, 252)
$secAccent  = [System.Drawing.Color]::FromArgb(59, 130, 246)
$subAccent  = [System.Drawing.Color]::FromArgb(147, 197, 253)
$emptyAccent = [System.Drawing.Color]::FromArgb(203, 213, 225)
$secText    = [System.Drawing.Color]::FromArgb(30, 41, 59)

# Gives a button the app's flat look (-Primary = navy with white text)
function Set-FlatButton($b, [switch]$Primary) {
    $b.FlatStyle = 'Flat'; $b.UseVisualStyleBackColor = $false; $b.Height = 28
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    if ($Primary) {
        $b.BackColor = $navBack; $b.ForeColor = [System.Drawing.Color]::White
        $b.FlatAppearance.BorderSize = 0
        $b.FlatAppearance.MouseOverBackColor = $navSel; $b.FlatAppearance.MouseDownBackColor = $navHover
    } else {
        $b.BackColor = [System.Drawing.Color]::White; $b.ForeColor = $secText
        $b.FlatAppearance.BorderColor = $btnBorder
        $b.FlatAppearance.MouseOverBackColor = $btnHover; $b.FlatAppearance.MouseDownBackColor = $secBack
    }
}

# Amber button style, used for "Not yet" and "Start new week"
$amberBack  = [System.Drawing.Color]::FromArgb(217, 119, 6)
$amberHover = [System.Drawing.Color]::FromArgb(180, 83, 9)
function Set-AmberButton($b) {
    $b.FlatStyle = 'Flat'; $b.UseVisualStyleBackColor = $false; $b.Height = 28
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b.BackColor = $amberBack; $b.ForeColor = [System.Drawing.Color]::White
    $b.FlatAppearance.BorderSize = 0
    $b.FlatAppearance.MouseOverBackColor = $amberHover; $b.FlatAppearance.MouseDownBackColor = $amberHover
}

# A hairline along one edge of a toolbar
function Add-EdgeLine($ctrl, [string]$edge) {
    $ctrl.Tag = $edge
    $ctrl.Add_Paint({
        $pen = New-Object System.Drawing.Pen($lineColor)
        $y = if ($this.Tag -eq 'Bottom') { $this.Height - 1 } else { 0 }
        $_.Graphics.DrawLine($pen, 0, $y, $this.Width, $y)
        $pen.Dispose()
    })
    $ctrl.Add_Resize({ $this.Invalidate() })
}

$top = New-Object System.Windows.Forms.FlowLayoutPanel
$top.Dock = 'Top'; $top.Height = 46; $top.Padding = '10,9,6,0'; $top.WrapContents = $false
$top.BackColor = [System.Drawing.Color]::White
Add-EdgeLine $top 'Bottom'

$titleBox = New-Object System.Windows.Forms.TextBox
$titleBox.Width = 215

$sectionBox = New-Object System.Windows.Forms.ComboBox
$sectionBox.DropDownStyle = 'DropDownList'; $sectionBox.Width = 130

$prio = New-Object System.Windows.Forms.ComboBox
$prio.DropDownStyle = 'DropDownList'; $prio.Width = 80
[void]$prio.Items.AddRange(@('Critical', 'High', 'Normal', 'Low')); $prio.SelectedItem = 'Normal'

$duePicker = New-Object System.Windows.Forms.DateTimePicker
$duePicker.Format = 'Short'; $duePicker.Width = 125
$duePicker.ShowCheckBox = $true; $duePicker.Checked = $false        # tick the box to set a due date

$projectBox = New-Object System.Windows.Forms.ComboBox
$projectBox.DropDownStyle = 'DropDownList'; $projectBox.Width = 125; $projectBox.DropDownWidth = 260

$addBtn = New-Object System.Windows.Forms.Button
$addBtn.Text = 'Add'; $addBtn.Width = 70
Set-FlatButton $addBtn -Primary

$addSectionBtn = New-Object System.Windows.Forms.Button
$addSectionBtn.Text = 'Sections...'; $addSectionBtn.Width = 90
Set-FlatButton $addSectionBtn

$RepeatChoices = @('Does not repeat', 'Daily', 'Weekdays', 'Weekly', 'Every 2 weeks', 'Monthly', 'Yearly')
$repeatBox = New-Object System.Windows.Forms.ComboBox
$repeatBox.DropDownStyle = 'DropDownList'; $repeatBox.Width = 125
[void]$repeatBox.Items.AddRange($RepeatChoices); $repeatBox.SelectedIndex = 0
$repeatBox.Add_SelectedIndexChanged({                    # a repeating task needs a due date: default to today
    if ($repeatBox.SelectedIndex -gt 0 -and -not $duePicker.Checked) { $duePicker.Value = (Get-Date).Date; $duePicker.Checked = $true }
})

# "Comment": add a note into a section instead of a task (no priority, due date, project, repeat or status)
$commentChk = New-Object System.Windows.Forms.CheckBox
$commentChk.Text = 'Comment'; $commentChk.AutoSize = $true; $commentChk.Margin = '6,6,2,0'
$commentChk.Add_CheckedChanged({
    foreach ($c in @($projectBox, $prio, $duePicker, $repeatBox)) { $c.Enabled = -not $commentChk.Checked }
    $addBtn.Text = if ($commentChk.Checked) { 'Add note' } else { 'Add' }
})

$top.Controls.AddRange(@($titleBox, $sectionBox, $projectBox, $prio, $duePicker, $repeatBox, $commentChk, $addBtn, $addSectionBtn))

# =====================================================================
#  Bottom bar: actions, grouping, filter
# =====================================================================
$bottom = New-Object System.Windows.Forms.FlowLayoutPanel
$bottom.Dock = 'Bottom'; $bottom.Height = 44; $bottom.Padding = '10,8,6,0'; $bottom.WrapContents = $false
$bottom.BackColor = [System.Drawing.Color]::White
Add-EdgeLine $bottom 'Top'

# A flat toolbar button
function New-BarButton($text, $width) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text; $b.Width = $width
    Set-FlatButton $b
    $b
}
$doneBtn     = New-BarButton 'Done / Undo' 95
$snoozeBtn   = New-BarButton ('Snooze ' + [char]0x25BE) 80
$unsnoozeBtn = New-BarButton 'Unsnooze' 80
$delBtn      = New-BarButton 'Delete' 65

$groupLbl = New-Object System.Windows.Forms.Label
$groupLbl.Text = 'Group by:'; $groupLbl.AutoSize = $true; $groupLbl.Margin = '14,7,0,0'
$groupBox = New-Object System.Windows.Forms.ComboBox
$groupBox.DropDownStyle = 'DropDownList'; $groupBox.Width = 95
[void]$groupBox.Items.AddRange(@('Section', 'Due date'))

$showDone = New-Object System.Windows.Forms.CheckBox
$showLbl = New-Object System.Windows.Forms.Label
$showLbl.Text = 'Show:'; $showLbl.AutoSize = $true; $showLbl.Margin = '12,7,0,0'
$showDone.Text = 'Completed'; $showDone.AutoSize = $true; $showDone.Margin = '4,6,4,0'

$showSnoozed = New-Object System.Windows.Forms.CheckBox
$showSnoozed.Text = 'Snoozed'; $showSnoozed.AutoSize = $true; $showSnoozed.Margin = '4,6,4,0'
$showSnoozed.Checked = $false                                                   # off by default

$showComments = New-Object System.Windows.Forms.CheckBox
$showComments.Text = 'Comments'; $showComments.AutoSize = $true; $showComments.Margin = '4,6,6,0'
$showComments.Checked = $true                                                   # on by default

$searchLbl = New-Object System.Windows.Forms.Label
$searchLbl.Text = 'Search:'; $searchLbl.AutoSize = $true; $searchLbl.Margin = '6,7,0,0'
$search = New-Object System.Windows.Forms.TextBox
$search.Width = 240

$bottom.Controls.AddRange(@($doneBtn, $snoozeBtn, $unsnoozeBtn, $delBtn, $groupLbl, $groupBox, $showLbl, $showDone, $showSnoozed, $showComments, $searchLbl, $search))

$statusBar   = New-Object System.Windows.Forms.StatusStrip
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
[void]$statusBar.Items.Add($statusLabel)

# =====================================================================
#  Tabs
# =====================================================================
$tabs      = New-Object System.Windows.Forms.TabControl
$tabs.Dock = 'Fill'

# Custom-drawn tabs so they stand out: bigger, bold, selected tab in solid blue, others in grey
$tabFont        = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$tabSelBack     = [System.Drawing.Color]::FromArgb(0, 95, 184)
$tabSelFore     = [System.Drawing.Color]::White
$tabBack        = [System.Drawing.Color]::FromArgb(214, 219, 227)
$tabFore        = [System.Drawing.Color]::FromArgb(25, 25, 25)
$tabEdge        = [System.Drawing.Color]::FromArgb(160, 168, 180)
$tabs.DrawMode  = 'OwnerDrawFixed'
$tabs.SizeMode  = 'Fixed'
$tabs.ItemSize  = New-Object System.Drawing.Size(135, 32)
$tabs.Add_DrawItem({
    param($src, $e)
    $page     = $tabs.TabPages[$e.Index]
    $selected = $e.Index -eq $tabs.SelectedIndex
    $rect     = $e.Bounds
    $back     = if ($selected) { $tabSelBack } else { $tabBack }
    $fore     = if ($selected) { $tabSelFore } else { $tabFore }

    $brush = New-Object System.Drawing.SolidBrush($back)
    $e.Graphics.FillRectangle($brush, $rect)
    $brush.Dispose()
    if (-not $selected) {
        $pen = New-Object System.Drawing.Pen($tabEdge)
        $e.Graphics.DrawRectangle($pen, $rect.X, $rect.Y, $rect.Width - 1, $rect.Height - 1)
        $pen.Dispose()
    }
    $flags = [System.Windows.Forms.TextFormatFlags]'HorizontalCenter, VerticalCenter, SingleLine, EndEllipsis'
    [System.Windows.Forms.TextRenderer]::DrawText($e.Graphics, $page.Text, $tabFont, $rect, $fore, $flags)
})
$mainTab   = New-Object System.Windows.Forms.TabPage
$mainTab.Text = 'Tasks'
$snoozeTab = New-Object System.Windows.Forms.TabPage
$snoozeTab.Text = 'Snoozed'
$projTab   = New-Object System.Windows.Forms.TabPage
$projTab.Text = 'Projects'
$reportTab = New-Object System.Windows.Forms.TabPage
$reportTab.Text = 'Reports'
$settingsTab = New-Object System.Windows.Forms.TabPage
$settingsTab.Text = 'Settings'
$questionTab = New-Object System.Windows.Forms.TabPage
$questionTab.Text = 'Questions'
$leaveTab = New-Object System.Windows.Forms.TabPage
$leaveTab.Text = 'On Leave'
$tabs.TabPages.AddRange(@($mainTab, $projTab, $questionTab, $leaveTab, $snoozeTab, $reportTab, $settingsTab))

# Main tab: a fixed column header on top, then a scrolling stack of collapsible sections
$mainFlow = New-Object System.Windows.Forms.FlowLayoutPanel
$mainFlow.Dock = 'Fill'; $mainFlow.FlowDirection = 'TopDown'; $mainFlow.WrapContents = $false
$mainFlow.AutoScroll = $true; $mainFlow.BackColor = [System.Drawing.SystemColors]::Window

$colHeaderPanel = New-Object System.Windows.Forms.Panel
$colHeaderPanel.Dock = 'Top'; $colHeaderPanel.Height = $form.Font.Height + 9
$colHeader = New-Object System.Windows.Forms.ListView
$colHeader.View = 'Details'; $colHeader.HeaderStyle = 'Nonclickable'; $colHeader.BorderStyle = 'None'
$colHeader.Location = New-Object System.Drawing.Point(3, 0); $colHeader.Height = 80; $colHeader.TabStop = $false
$colHeaderPanel.Controls.Add($colHeader)

$mainTab.Controls.Add($mainFlow)
$mainTab.Controls.Add($colHeaderPanel)

# Snoozed tab: one list
$SnoozeCols = @(@{ Name = 'Task'; Width = 0 }, @{ Name = 'Section'; Width = 130 }, @{ Name = 'Snoozed until'; Width = 160 }, @{ Name = 'Due'; Width = 95 })
$snoozeList = New-Object System.Windows.Forms.ListView
$snoozeList.Dock = 'Fill'; $snoozeList.View = 'Details'; $snoozeList.FullRowSelect = $true
$snoozeList.HideSelection = $false; $snoozeList.HeaderStyle = 'Nonclickable'; $snoozeList.SmallImageList = $rowImages
foreach ($c in $SnoozeCols) { [void]$snoozeList.Columns.Add($c.Name, 100) }
$snoozeTab.Controls.Add($snoozeList)

# Projects tab: toolbar, list of projects on top, the selected project's tasks below
$ProjCols     = @(@{ Name = 'Project'; Width = 0 }, @{ Name = 'Status'; Width = 100 }, @{ Name = 'Progress'; Width = 150 },
                  @{ Name = 'Due'; Width = 120 }, @{ Name = 'Next task due'; Width = 230 })
$ProjTaskCols = @(@{ Name = 'Task'; Width = 0 }, @{ Name = 'Section'; Width = 160 }, @{ Name = 'Priority'; Width = 75 },
                  @{ Name = 'Due'; Width = 95 }, @{ Name = 'Status'; Width = 90 })

$projBar = New-Object System.Windows.Forms.FlowLayoutPanel
$projBar.Dock = 'Top'; $projBar.Height = 36; $projBar.Padding = '2,4,2,0'; $projBar.WrapContents = $false
$newProjBtn     = New-BarButton 'New project...' 105
$editProjBtn    = New-BarButton 'Edit project...' 105
$delProjBtn     = New-BarButton 'Delete project' 105
$addToProjBtn   = New-BarButton 'Add task to project' 140
$showDoneProj   = New-Object System.Windows.Forms.CheckBox
$showDoneProj.Text = 'Show completed projects'; $showDoneProj.AutoSize = $true; $showDoneProj.Margin = '12,6,6,0'
$projBar.Controls.AddRange(@($newProjBtn, $editProjBtn, $delProjBtn, $addToProjBtn, $showDoneProj))

$projSplit = New-Object System.Windows.Forms.SplitContainer
$projSplit.Dock = 'Fill'; $projSplit.Orientation = 'Horizontal'

$projList = New-Object System.Windows.Forms.ListView
$projList.Dock = 'Fill'; $projList.View = 'Details'; $projList.FullRowSelect = $true; $projList.MultiSelect = $false
$projList.HideSelection = $false; $projList.HeaderStyle = 'Nonclickable'; $projList.SmallImageList = $rowImages
$projList.ShowItemToolTips = $true
foreach ($c in $ProjCols) { [void]$projList.Columns.Add($c.Name, 100) }
$projSplit.Panel1.Controls.Add($projList)

$projTaskLbl = New-Object System.Windows.Forms.Label
$projTaskLbl.Dock = 'Top'; $projTaskLbl.Height = 26; $projTaskLbl.TextAlign = 'MiddleLeft'; $projTaskLbl.Font = $boldFont
$projTaskList = New-Object System.Windows.Forms.ListView
$projTaskList.Dock = 'Fill'; $projTaskList.View = 'Details'; $projTaskList.FullRowSelect = $true
$projTaskList.HideSelection = $false; $projTaskList.HeaderStyle = 'Nonclickable'; $projTaskList.SmallImageList = $rowImages
foreach ($c in $ProjTaskCols) { [void]$projTaskList.Columns.Add($c.Name, 100) }
$projSplit.Panel2.Controls.Add($projTaskList)
$projSplit.Panel2.Controls.Add($projTaskLbl)

$projTab.Controls.Add($projSplit)
$projTab.Controls.Add($projBar)

# Reports tab: period picker, summary, and a grouped list of completed / open tasks
$ReportCols = @(@{ Name = 'Task'; Width = 0 }, @{ Name = 'Project'; Width = 120 }, @{ Name = 'Section'; Width = 130 },
                @{ Name = 'Priority'; Width = 70 }, @{ Name = 'Due'; Width = 90 }, @{ Name = 'Status'; Width = 180 },
                @{ Name = 'Added'; Width = 85 })

$reportBar = New-Object System.Windows.Forms.FlowLayoutPanel
$reportBar.Dock = 'Top'; $reportBar.Padding = '2,4,2,2'; $reportBar.WrapContents = $true
$reportBar.AutoSize = $true; $reportBar.AutoSizeMode = 'GrowAndShrink'          # wraps to two rows if the window is narrow
$periodLbl = New-Object System.Windows.Forms.Label
$periodLbl.Text = 'Period:'; $periodLbl.AutoSize = $true; $periodLbl.Margin = '4,7,0,0'
$periodBox = New-Object System.Windows.Forms.ComboBox
$periodBox.DropDownStyle = 'DropDownList'; $periodBox.Width = 110
[void]$periodBox.Items.AddRange(@('Today', 'This week', 'Last week', 'This month', 'Last month', 'This year')); $periodBox.SelectedItem = 'This week'
$repShowComments = New-Object System.Windows.Forms.CheckBox
$repShowComments.Text = 'Show comments'; $repShowComments.AutoSize = $true; $repShowComments.Margin = '4,6,12,0'
$repShowComments.Checked = $true                                                # on by default
$repShowSnoozed = New-Object System.Windows.Forms.CheckBox
$repShowSnoozed.Text = 'Show snoozed'; $repShowSnoozed.AutoSize = $true; $repShowSnoozed.Margin = '4,6,12,0'
$repShowSnoozed.Checked = $true                                                 # on by default
$onlyDone = New-Object System.Windows.Forms.CheckBox
$onlyDone.Text = 'Only show completed'; $onlyDone.AutoSize = $true; $onlyDone.Margin = '12,6,12,0'
$reportGroupLbl = New-Object System.Windows.Forms.Label
$reportGroupLbl.Text = 'Group by:'; $reportGroupLbl.AutoSize = $true; $reportGroupLbl.Margin = '4,7,0,0'
$reportGroupBox = New-Object System.Windows.Forms.ComboBox
$reportGroupBox.DropDownStyle = 'DropDownList'; $reportGroupBox.Width = 130
[void]$reportGroupBox.Items.AddRange(@('Sections', 'Completed / Open')); $reportGroupBox.SelectedIndex = 0
$reportDetailsLbl = New-Object System.Windows.Forms.Label
$reportDetailsLbl.Text = 'Details:'; $reportDetailsLbl.AutoSize = $true; $reportDetailsLbl.Margin = '4,7,0,0'
$reportDetailsBox = New-Object System.Windows.Forms.ComboBox
$reportDetailsBox.DropDownStyle = 'DropDownList'; $reportDetailsBox.Width = 100
[void]$reportDetailsBox.Items.AddRange(@("Don't show", 'Partial', 'Full')); $reportDetailsBox.SelectedItem = 'Full'
$copyReportBtn   = New-BarButton 'Copy report' 95
$exportReportBtn = New-BarButton 'Export CSV...' 100
$reportBar.Controls.AddRange(@($periodLbl, $periodBox, $reportGroupLbl, $reportGroupBox, $reportDetailsLbl, $reportDetailsBox,
                               $onlyDone, $repShowComments, $repShowSnoozed, $copyReportBtn, $exportReportBtn))
$reportBar.SetFlowBreak($repShowSnoozed, $true)                       # Copy report / Export CSV on their own line below
$copyReportBtn.Margin = '4,4,3,4'

$reportSummary = New-Object System.Windows.Forms.Label
$reportSummary.Dock = 'Top'; $reportSummary.Height = 62; $reportSummary.Padding = '6,4,6,0'

$reportList = New-Object System.Windows.Forms.ListView
$reportList.Dock = 'Fill'; $reportList.View = 'Details'; $reportList.FullRowSelect = $true
$reportList.HideSelection = $false; $reportList.HeaderStyle = 'Nonclickable'; $reportList.SmallImageList = $rowImages
$reportList.ShowGroups = $true
foreach ($c in $ReportCols) { [void]$reportList.Columns.Add($c.Name, 100) }

$reportTab.Controls.Add($reportList)
$reportTab.Controls.Add($reportSummary)
$reportTab.Controls.Add($reportBar)

# Questions page: add bar on top, list below; the answer is typed in the details pane on the right
$QuestionCols = @(@{ Name = 'Question'; Width = 0 }, @{ Name = 'Who to ask'; Width = 140 }, @{ Name = 'Status'; Width = 90 },
                  @{ Name = 'Asked'; Width = 85 }, @{ Name = 'Answered'; Width = 90 })
$qBar = New-Object System.Windows.Forms.FlowLayoutPanel
$qBar.Dock = 'Top'; $qBar.Height = 40; $qBar.Padding = '2,6,2,0'; $qBar.WrapContents = $false
$qText = New-Object System.Windows.Forms.TextBox
$qText.Width = 360
$qAskLbl = New-Object System.Windows.Forms.Label
$qAskLbl.Text = 'Who to ask:'; $qAskLbl.AutoSize = $true; $qAskLbl.Margin = '10,7,0,0'
$qAsk = New-Object System.Windows.Forms.TextBox
$qAsk.Width = 150
$qAddBtn = New-BarButton 'Add question' 110
Set-FlatButton $qAddBtn -Primary
$qShowAnswered = New-Object System.Windows.Forms.CheckBox
$qShowAnswered.Text = 'Show answered'; $qShowAnswered.AutoSize = $true; $qShowAnswered.Margin = '12,7,6,0'
$qShowAnswered.Checked = $true
$qAsk.Width = 130
$qBar.Controls.AddRange(@($qText, $qAskLbl, $qAsk, $qAddBtn))
# The question box takes whatever width is left on the row
$qBar.Add_Resize({
    $used = $qAskLbl.Width + $qAsk.Width + $qAddBtn.Width + 60
    $qText.Width = [Math]::Max(160, $qBar.ClientSize.Width - $used)
})

# Second row: a short hint on the left, "Show answered" on the right
$qRow2 = New-Object System.Windows.Forms.Panel
$qRow2.Dock = 'Top'; $qRow2.Height = 28
$qShowAnswered.Dock = 'Right'; $qShowAnswered.AutoSize = $true; $qShowAnswered.Margin = '0'; $qShowAnswered.Padding = '0,4,8,0'
$qHint = New-Object System.Windows.Forms.Label
$qHint.Dock = 'Fill'; $qHint.Padding = '4,0,0,0'; $qHint.TextAlign = 'MiddleLeft'; $qHint.AutoEllipsis = $true
$qHint.ForeColor = [System.Drawing.Color]::FromArgb(110, 120, 135)
$qHint.Text = 'Press Enter to add. Select a question to write its answer on the right.'
$qRow2.Controls.Add($qHint)
$qRow2.Controls.Add($qShowAnswered)

$questionList = New-Object System.Windows.Forms.ListView
$questionList.Dock = 'Fill'; $questionList.View = 'Details'; $questionList.FullRowSelect = $true
$questionList.HideSelection = $false; $questionList.HeaderStyle = 'Nonclickable'; $questionList.SmallImageList = $rowImages
$questionList.ShowItemToolTips = $true
foreach ($c in $QuestionCols) { [void]$questionList.Columns.Add($c.Name, 100) }

$questionTab.Controls.Add($questionList)
$questionTab.Controls.Add($qRow2)
$questionTab.Controls.Add($qBar)

# On Leave page: one row per weekday (Mon-Fri) with Working / AM / PM / All day and a note
$LeaveParts = @('Working', 'AM', 'PM', 'All day')
$leaveHead = New-Object System.Windows.Forms.Label
$leaveHead.Dock = 'Top'; $leaveHead.Height = 40; $leaveHead.Padding = '6,10,0,0'
$leaveHead.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$leaveBar = New-Object System.Windows.Forms.FlowLayoutPanel
$leaveBar.Dock = 'Top'; $leaveBar.Height = 40; $leaveBar.Padding = '4,4,2,0'; $leaveBar.WrapContents = $false
$leaveAllBtn   = New-BarButton 'All week' 90
Set-FlatButton $leaveAllBtn -Primary
$leaveClearBtn = New-BarButton 'Clear week' 95
$leaveReasonLbl = New-Object System.Windows.Forms.Label
$leaveReasonLbl.Text = 'Note for all week:'; $leaveReasonLbl.AutoSize = $true; $leaveReasonLbl.Margin = '12,7,0,0'
$leaveReason = New-Object System.Windows.Forms.TextBox
$leaveReason.Width = 200
$leaveBar.Controls.AddRange(@($leaveAllBtn, $leaveClearBtn, $leaveReasonLbl, $leaveReason))

$leaveGrid = New-Object System.Windows.Forms.Panel
$leaveGrid.Dock = 'Fill'; $leaveGrid.AutoScroll = $true; $leaveGrid.BackColor = [System.Drawing.Color]::White
$leaveTotal = New-Object System.Windows.Forms.Label
$leaveTotal.Dock = 'Bottom'; $leaveTotal.Height = 34; $leaveTotal.Padding = '8,0,0,0'; $leaveTotal.TextAlign = 'MiddleLeft'
$leaveTotal.Font = $boldFont; $leaveTotal.ForeColor = $secText

# Column headings
foreach ($h in @(@('Day', 12), @('Working', 140), @('AM', 230), @('PM', 290), @('All day', 350), @('Note', 450))) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $h[0]; $l.AutoSize = $true; $l.Location = New-Object System.Drawing.Point($h[1], 10)
    $l.ForeColor = [System.Drawing.Color]::FromArgb(100, 110, 125)
    $leaveGrid.Controls.Add($l)
}
$script:LeaveRows = @()
$script:LoadingLeave = $false
for ($i = 1; $i -le 5; $i++) {                                         # Monday (1) to Friday (5) of the week
    $row = New-Object System.Windows.Forms.Panel
    $row.Location = New-Object System.Drawing.Point(4, (34 + ($i - 1) * 46)); $row.Size = New-Object System.Drawing.Size(740, 40)
    $row.BackColor = if ($i % 2) { $subBack } else { [System.Drawing.Color]::White }
    $day = New-Object System.Windows.Forms.Label
    $day.Location = New-Object System.Drawing.Point(8, 10); $day.Size = New-Object System.Drawing.Size(120, 22); $day.Font = $boldFont
    $row.Controls.Add($day)
    $radios = @{}
    $xs = @{ 'Working' = 138; 'AM' = 228; 'PM' = 288; 'All day' = 348 }
    foreach ($part in $LeaveParts) {
        $rb = New-Object System.Windows.Forms.RadioButton
        $rb.Text = ''; $rb.AutoSize = $true; $rb.Location = New-Object System.Drawing.Point($xs[$part], 12)
        $rb.Tag = @{ Offset = $i; Part = $part }
        $rb.Add_CheckedChanged({ if ($this.Checked -and -not $script:LoadingLeave) { Set-LeaveDay $this.Tag.Offset $this.Tag.Part } })
        $row.Controls.Add($rb); $radios[$part] = $rb
    }
    $note = New-Object System.Windows.Forms.TextBox
    $note.Location = New-Object System.Drawing.Point(446, 8); $note.Width = 280; $note.Tag = $i
    $note.Add_TextChanged({ if (-not $script:LoadingLeave) { Set-LeaveNote $this.Tag $this.Text } })
    $row.Controls.Add($note)
    $leaveGrid.Controls.Add($row)
    $script:LeaveRows += @{ Offset = $i; Day = $day; Radios = $radios; Note = $note }
}

$leaveTab.Controls.Add($leaveGrid)
$leaveTab.Controls.Add($leaveTotal)
$leaveTab.Controls.Add($leaveBar)
$leaveTab.Controls.Add($leaveHead)

# Settings tab
$settingsTab.BackColor = [System.Drawing.SystemColors]::Window
$settingsTab.AutoScroll = $true
$grpBrief = New-Object System.Windows.Forms.GroupBox
$grpBrief.Text = 'Daily briefing'; $grpBrief.Font = $boldFont
$grpBrief.Location = New-Object System.Drawing.Point(16, 16); $grpBrief.Size = New-Object System.Drawing.Size(600, 190)

$chkBrief = New-Object System.Windows.Forms.CheckBox
$chkBrief.Text = 'Show my Critical and High priority tasks when the app starts and every day at:'
$chkBrief.Font = $form.Font; $chkBrief.AutoSize = $true; $chkBrief.Location = New-Object System.Drawing.Point(16, 30)

$briefTime = New-Object System.Windows.Forms.DateTimePicker
$briefTime.Format = 'Custom'; $briefTime.CustomFormat = 'h:mm tt'; $briefTime.ShowUpDown = $true
$briefTime.Font = $form.Font; $briefTime.Width = 110; $briefTime.Location = New-Object System.Drawing.Point(36, 62)

$briefNote = New-Object System.Windows.Forms.Label
$briefNote.Font = $form.Font; $briefNote.ForeColor = [System.Drawing.Color]::FromArgb(105, 105, 105)
$briefNote.Location = New-Object System.Drawing.Point(16, 100); $briefNote.Size = New-Object System.Drawing.Size(570, 40)
$briefNote.Text = "The daily message appears while the app is open (it can be minimized). If the app isn't open at that time, you'll see the briefing when you next start it."

$briefNowBtn = New-Object System.Windows.Forms.Button
$briefNowBtn.Text = 'Show it now'; $briefNowBtn.Font = $form.Font; $briefNowBtn.Width = 110
$briefNowBtn.Location = New-Object System.Drawing.Point(16, 146)

$grpBrief.Controls.AddRange(@($chkBrief, $briefTime, $briefNote, $briefNowBtn))
$settingsTab.Controls.Add($grpBrief)

$grpMouse = New-Object System.Windows.Forms.GroupBox
$grpMouse.Text = 'Double-click'; $grpMouse.Font = $boldFont
$grpMouse.Location = New-Object System.Drawing.Point(16, 222); $grpMouse.Size = New-Object System.Drawing.Size(600, 96)
$dblLbl = New-Object System.Windows.Forms.Label
$dblLbl.Text = 'When I double-click a task or question:'; $dblLbl.Font = $form.Font; $dblLbl.AutoSize = $true
$dblLbl.Location = New-Object System.Drawing.Point(16, 32)
$dblBox = New-Object System.Windows.Forms.ComboBox
$dblBox.DropDownStyle = 'DropDownList'; $dblBox.Font = $form.Font; $dblBox.Width = 190
$dblBox.Location = New-Object System.Drawing.Point(290, 28)
[void]$dblBox.Items.AddRange($DoubleClickChoices)
$dblNote = New-Object System.Windows.Forms.Label
$dblNote.Font = $form.Font; $dblNote.ForeColor = [System.Drawing.Color]::FromArgb(105, 105, 105)
$dblNote.Location = New-Object System.Drawing.Point(16, 62); $dblNote.Size = New-Object System.Drawing.Size(570, 22)
$dblNote.Text = 'Rename edits the title. Edit details jumps to the details (or answer) box on the right.'
$grpMouse.Controls.AddRange(@($dblLbl, $dblBox, $dblNote))
$settingsTab.Controls.Add($grpMouse)

$grpSnooze = New-Object System.Windows.Forms.GroupBox
$grpSnooze.Text = 'Snooze'; $grpSnooze.Font = $boldFont
$grpSnooze.Location = New-Object System.Drawing.Point(16, 334); $grpSnooze.Size = New-Object System.Drawing.Size(600, 96)
$snzLbl = New-Object System.Windows.Forms.Label
$snzLbl.Text = 'Snoozed tasks come back at:'; $snzLbl.Font = $form.Font; $snzLbl.AutoSize = $true
$snzLbl.Location = New-Object System.Drawing.Point(16, 32)
$snzTime = New-Object System.Windows.Forms.DateTimePicker
$snzTime.Format = 'Custom'; $snzTime.CustomFormat = 'h:mm tt'; $snzTime.ShowUpDown = $true
$snzTime.Font = $form.Font; $snzTime.Width = 110; $snzTime.Location = New-Object System.Drawing.Point(290, 28)
$snzNote = New-Object System.Windows.Forms.Label
$snzNote.Font = $form.Font; $snzNote.ForeColor = [System.Drawing.Color]::FromArgb(105, 105, 105)
$snzNote.Location = New-Object System.Drawing.Point(16, 62); $snzNote.Size = New-Object System.Drawing.Size(570, 22)
$snzNote.Text = 'Used by Tomorrow morning, Next Monday, In a week and In a month.'
$grpSnooze.Controls.AddRange(@($snzLbl, $snzTime, $snzNote))
$settingsTab.Controls.Add($grpSnooze)

$grpBackup = New-Object System.Windows.Forms.GroupBox
$grpBackup.Text = 'Backups'; $grpBackup.Font = $boldFont
$grpBackup.Location = New-Object System.Drawing.Point(16, 446); $grpBackup.Size = New-Object System.Drawing.Size(600, 222)
$bkLbl = New-Object System.Windows.Forms.Label
$bkLbl.Text = 'A backup of your data is saved every day at 6:00 AM to:'; $bkLbl.Font = $form.Font; $bkLbl.AutoSize = $true
$bkLbl.Location = New-Object System.Drawing.Point(16, 30)
$bkFolder = New-Object System.Windows.Forms.TextBox
$bkFolder.ReadOnly = $true; $bkFolder.Font = $form.Font; $bkFolder.Width = 400; $bkFolder.BackColor = [System.Drawing.Color]::White
$bkFolder.Location = New-Object System.Drawing.Point(16, 54)
$bkChange = New-Object System.Windows.Forms.Button
$bkChange.Text = 'Change...'; $bkChange.Font = $form.Font; $bkChange.Width = 80; $bkChange.Location = New-Object System.Drawing.Point(424, 52)
$bkDefault = New-Object System.Windows.Forms.Button
$bkDefault.Text = 'Default'; $bkDefault.Font = $form.Font; $bkDefault.Width = 70; $bkDefault.Location = New-Object System.Drawing.Point(510, 52)
$bkNow = New-Object System.Windows.Forms.Button
$bkNow.Text = 'Back up now'; $bkNow.Font = $form.Font; $bkNow.Width = 120; $bkNow.Location = New-Object System.Drawing.Point(16, 96)
$bkRestore = New-Object System.Windows.Forms.Button
$bkRestore.Text = 'Restore from backup...'; $bkRestore.Font = $form.Font; $bkRestore.Width = 170; $bkRestore.Location = New-Object System.Drawing.Point(144, 96)
$bkOpen = New-Object System.Windows.Forms.Button
$bkOpen.Text = 'Open folder'; $bkOpen.Font = $form.Font; $bkOpen.Width = 100; $bkOpen.Location = New-Object System.Drawing.Point(322, 96)
$bkInfo = New-Object System.Windows.Forms.Label
$bkInfo.Font = $form.Font; $bkInfo.ForeColor = [System.Drawing.Color]::FromArgb(105, 105, 105)
$bkInfo.Location = New-Object System.Drawing.Point(16, 136); $bkInfo.Size = New-Object System.Drawing.Size(570, 78)
foreach ($b in @($bkChange, $bkDefault, $bkNow, $bkRestore, $bkOpen)) { Set-FlatButton $b }
$grpBackup.Controls.AddRange(@($bkLbl, $bkFolder, $bkChange, $bkDefault, $bkNow, $bkRestore, $bkOpen, $bkInfo))
$settingsTab.Controls.Add($grpBackup)

# Docking order: Fill first, then the edges
# Details pane on the right: notes for the selected task
$split = New-Object System.Windows.Forms.SplitContainer
$split.Dock = 'Fill'; $split.Orientation = 'Vertical'; $split.FixedPanel = 'Panel2'
# The tab strip is hidden: the TabControl sits in a host panel that clips it to just the page area.
# Switching pages is done from the sidebar.
$tabsHost = New-Object System.Windows.Forms.Panel
$tabsHost.Dock = 'Fill'; $tabsHost.BackColor = [System.Drawing.Color]::White
$tabs.Dock = 'None'
$tabsHost.Controls.Add($tabs)
# Sizes the hidden-tab TabControl so only its page area shows (the sidebar replaces the tabs)
function Fit-Tabs {
    $w = $tabsHost.ClientSize.Width; $h = $tabsHost.ClientSize.Height
    if ($w -lt 10 -or $h -lt 10) { return }
    $tabs.SetBounds(0, 0, $w + 20, $h + 60)
    $dr = $tabs.DisplayRectangle
    $tabs.SetBounds(-$dr.X, -$dr.Y, $w + ($tabs.Width - $dr.Width), $h + ($tabs.Height - $dr.Height))
}
$tabsHost.Add_Resize({ Fit-Tabs })
$split.Panel1.Controls.Add($tabsHost)
$split.Panel1.Padding = '0,0,0,0'
$split.BackColor = $lineColor                                      # the divider line
$split.Panel1.BackColor = [System.Drawing.Color]::White
$split.Panel2.BackColor = [System.Drawing.Color]::White
foreach ($pg in $tabs.TabPages) { $pg.UseVisualStyleBackColor = $false; $pg.BackColor = [System.Drawing.Color]::White }
# Line the card up with the tab content (just below the tab strip), with a small gap from the list
$split.Panel2.Padding = New-Object System.Windows.Forms.Padding(10, 10, 10, 10)
$split.SplitterWidth = 1

$cardBorder = [System.Drawing.Color]::FromArgb(205, 211, 220)
$drawBorder = {
    $pen = New-Object System.Drawing.Pen($cardBorder)
    $_.Graphics.DrawRectangle($pen, 0, 0, $this.Width - 1, $this.Height - 1)
    $pen.Dispose()
}

# White card that holds everything
$detCard = New-Object System.Windows.Forms.Panel
$detCard.Dock = 'Fill'; $detCard.BackColor = [System.Drawing.SystemColors]::Window
$detCard.Padding = '14,12,14,14'
$detCard.Add_Paint($drawBorder)

$detTitle = New-Object System.Windows.Forms.Label
$detTitle.Dock = 'Top'; $detTitle.AutoSize = $false; $detTitle.Height = 30
$detTitle.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$detTitle.ForeColor = [System.Drawing.Color]::FromArgb(25, 25, 25)

$detInfo = New-Object System.Windows.Forms.Label
$detInfo.Dock = 'Top'; $detInfo.AutoSize = $false; $detInfo.Height = 60
$detInfo.ForeColor = [System.Drawing.Color]::FromArgb(105, 105, 105)

$detDivider = New-Object System.Windows.Forms.Panel
$detDivider.Dock = 'Top'; $detDivider.Height = 1; $detDivider.BackColor = $cardBorder
$detGap = New-Object System.Windows.Forms.Panel
$detGap.Dock = 'Top'; $detGap.Height = 12

$detNotesLbl = New-Object System.Windows.Forms.Label
$detNotesLbl.Dock = 'Top'; $detNotesLbl.Height = 26; $detNotesLbl.Text = 'Details'
$detNotesLbl.Font = $boldFont

$detSavedLbl = New-Object System.Windows.Forms.Label
$detSavedLbl.Dock = 'Bottom'; $detSavedLbl.Height = 22; $detSavedLbl.TextAlign = 'BottomLeft'
$detSavedLbl.Text = 'Saved automatically as you type.'
$detSavedLbl.ForeColor = [System.Drawing.Color]::FromArgb(130, 130, 130)

# Notes box: borderless text box inside a padded, bordered panel
$detNotesHost = New-Object System.Windows.Forms.Panel
$detNotesHost.Dock = 'Fill'; $detNotesHost.Padding = '8,6,2,6'
$detNotesHost.BackColor = [System.Drawing.SystemColors]::Window
$detNotesHost.Add_Paint($drawBorder)
$detNotes = New-Object System.Windows.Forms.TextBox
$detNotes.Dock = 'Fill'; $detNotes.Multiline = $true; $detNotes.AcceptsReturn = $true
$detNotes.ScrollBars = 'Vertical'; $detNotes.WordWrap = $true; $detNotes.BorderStyle = 'None'
$detNotes.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$detNotesHost.Controls.Add($detNotes)

# Shown instead of the notes box when no single task is selected
$detEmpty = New-Object System.Windows.Forms.Label
$detEmpty.Dock = 'Fill'; $detEmpty.TextAlign = 'TopLeft'; $detEmpty.Padding = '0,4,0,0'
$detEmpty.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120)
$detEmpty.Font = New-Object System.Drawing.Font('Segoe UI', 10)

# Docking order: Fill first, then bottom, then the top pieces bottom-up
$detCard.Controls.Add($detNotesHost)
$detCard.Controls.Add($detEmpty)
$detCard.Controls.Add($detSavedLbl)
$detCard.Controls.Add($detNotesLbl)
$detCard.Controls.Add($detGap)
$detCard.Controls.Add($detDivider)
$detCard.Controls.Add($detInfo)
$detCard.Controls.Add($detTitle)
$split.Panel2.Controls.Add($detCard)

# Size the title and info to their (wrapped) text, with a little space below each
function Set-LabelHeight($lbl, [int]$extra, [int]$min) {
    $w = [Math]::Max(60, $detCard.ClientSize.Width - $detCard.Padding.Horizontal)
    $size = New-Object System.Drawing.Size($w, 0)
    $h = [System.Windows.Forms.TextRenderer]::MeasureText([string]$lbl.Text, $lbl.Font, $size, [System.Windows.Forms.TextFormatFlags]'WordBreak').Height
    $lbl.Height = [Math]::Max($min, $h + $extra)
}
# Resizes the title and info labels in the details pane to fit their text
function Layout-Details {
    Set-LabelHeight $detTitle 6 28
    if ($detInfo.Visible) { Set-LabelHeight $detInfo 10 20 }
}
$detCard.Add_Resize({ $this.Invalidate(); Layout-Details })
$detNotesHost.Add_Resize({ $this.Invalidate() })

$script:DetailsTask    = $null
$script:LoadingDetails = $false
$script:NotesDirty     = $false

$notesTimer = New-Object System.Windows.Forms.Timer
$notesTimer.Interval = 800
$notesTimer.Add_Tick({ $notesTimer.Stop(); Save-Notes })

# ---------- Sidebar navigation ----------
$script:NavCount   = @{}
$script:NavButtons = New-Object System.Collections.ArrayList
$sidebar = New-Object System.Windows.Forms.Panel
$sidebar.Dock = 'Left'; $sidebar.Width = 190; $sidebar.BackColor = $navBack; $sidebar.Padding = '0,0,0,10'

$sideTitle = New-Object System.Windows.Forms.Label
$sideTitle.Dock = 'Top'; $sideTitle.Height = 64; $sideTitle.Padding = '18,0,0,0'; $sideTitle.TextAlign = 'MiddleLeft'
$sideTitle.Text = $AppName; $sideTitle.ForeColor = [System.Drawing.Color]::White
$sideTitle.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)

$navFont = New-Object System.Drawing.Font('Segoe UI', 10.5)
# A sidebar button that switches to one page, with a count drawn on the right
function New-NavButton([string]$text, $page, [string]$dock = 'Top') {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text; $b.Name = $text; $b.Tag = $page; $b.Dock = $dock; $b.Height = 42
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 0; $b.UseVisualStyleBackColor = $false
    $b.FlatAppearance.MouseOverBackColor = $navHover; $b.FlatAppearance.MouseDownBackColor = $navSel
    $b.BackColor = $navBack; $b.ForeColor = $navFore; $b.Font = $navFont
    $b.TextAlign = 'MiddleLeft'; $b.Padding = '16,0,0,0'; $b.TabStop = $false
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b.Add_Click({ $tabs.SelectedTab = $this.Tag })
    $b.Add_Paint({
        $g = $_.Graphics
        if ([object]::ReferenceEquals($tabs.SelectedTab, $this.Tag)) {          # accent bar on the current page
            $br = New-Object System.Drawing.SolidBrush($navAccent)
            $g.FillRectangle($br, 0, 0, 4, $this.Height); $br.Dispose()
        }
        $n = $script:NavCount[[string]$this.Name]
        if ($n) {
            $r = New-Object System.Drawing.Rectangle(0, 0, ($this.Width - 18), $this.Height)
            [System.Windows.Forms.TextRenderer]::DrawText($g, [string]$n, $this.Font, $r, $this.ForeColor,
                [System.Windows.Forms.TextFormatFlags]'Right, VerticalCenter, SingleLine')
        }
    })
    [void]$script:NavButtons.Add($b)
    $b
}

# Highlights the sidebar button of the page on screen
function Update-Nav {
    foreach ($b in $script:NavButtons) {
        $sel = [object]::ReferenceEquals($tabs.SelectedTab, $b.Tag)
        $b.BackColor = if ($sel) { $navSel } else { $navBack }
        $b.ForeColor = if ($sel) { [System.Drawing.Color]::White } else { $navFore }
        $b.Invalidate()
    }
}

# Dock order: items docked to the top are added bottom-up
$navSettings = New-NavButton 'Settings' $settingsTab 'Bottom'
$navReports  = New-NavButton 'Reports'  $reportTab
$navSnoozed  = New-NavButton 'Snoozed'  $snoozeTab
$navProjects = New-NavButton 'Projects' $projTab
$navTasks    = New-NavButton 'Tasks'    $mainTab
# ---------- Week selector (top of the sidebar) ----------
$weekTip   = New-Object System.Windows.Forms.ToolTip
$weekPanel = New-Object System.Windows.Forms.Panel
$weekPanel.Dock = 'Top'; $weekPanel.Height = 74; $weekPanel.BackColor = $navBack

# A small arrow button for the week selector
function New-WeekArrow([string]$glyph, [int]$x) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $glyph; $b.Size = New-Object System.Drawing.Size(30, 30); $b.Location = New-Object System.Drawing.Point($x, 4)
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 0; $b.UseVisualStyleBackColor = $false
    $b.FlatAppearance.MouseOverBackColor = $navHover; $b.FlatAppearance.MouseDownBackColor = $navSel
    $b.BackColor = $navBack; $b.ForeColor = $navFore; $b.TabStop = $false
    $b.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b
}
$weekPrev = New-WeekArrow ([string][char]0x25C0) 8
$weekNext = New-WeekArrow ([string][char]0x25B6) 152
$weekTip.SetToolTip($weekPrev, 'Previous week')
$weekTip.SetToolTip($weekNext, 'Next week')

$weekLabel = New-Object System.Windows.Forms.Label
$weekLabel.Location = New-Object System.Drawing.Point(38, 4); $weekLabel.Size = New-Object System.Drawing.Size(114, 30)
$weekLabel.TextAlign = 'MiddleCenter'; $weekLabel.ForeColor = [System.Drawing.Color]::White
$weekLabel.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)

$weekSub = New-Object System.Windows.Forms.Label
$weekSub.Location = New-Object System.Drawing.Point(8, 38); $weekSub.Size = New-Object System.Drawing.Size(174, 22)
$weekSub.TextAlign = 'MiddleCenter'; $weekSub.Font = New-Object System.Drawing.Font('Segoe UI', 9)

$weekPanel.Controls.AddRange(@($weekPrev, $weekLabel, $weekNext, $weekSub))

# Updates the week selector text and the window title for the week on screen
function Update-WeekNav {
    if (-not $script:ViewWeek) { return }
    $s = [datetime]$script:ViewWeek; $e = $s.AddDays(6)
    $weekLabel.Text = $s.ToString('MMM d') + ' - ' + $(if ($s.Month -eq $e.Month) { $e.ToString('%d') } else { $e.ToString('MMM d') })
    $thisKey = Get-ThisWeekKey
    if ($script:ViewWeek -eq $thisKey) {
        $weekSub.Text = 'This week'; $weekSub.ForeColor = $navFore; $weekSub.Cursor = [System.Windows.Forms.Cursors]::Default
        $form.Text = $AppTitle
    } else {
        $weekSub.Text = 'Back to this week'; $weekSub.ForeColor = $navAccent; $weekSub.Cursor = [System.Windows.Forms.Cursors]::Hand
        $form.Text = "$AppTitle - week of " + (Format-WeekRange $script:ViewWeek)
    }
    $weekTip.SetToolTip($weekLabel, 'Week of ' + (Format-WeekRange $script:ViewWeek) + '  (Sunday to Saturday)')
    if ($script:WeekPromptLater -eq $thisKey) { $weekSub.Text = 'Start new week'; $weekSub.ForeColor = $amberBack; $weekSub.Cursor = [System.Windows.Forms.Cursors]::Hand }
    Update-StartWeekButton
}

# Show a different week everywhere in the app
function Set-ViewWeek([string]$key) {
    if (-not $key -or $key -eq $script:ViewWeek) { return }
    Save-Notes
    Use-Week $key
    Refresh-SectionCombo; Refresh-ProjectCombo
    Show-Details $null
    Update-WeekNav
    Save-Data; Request-Refresh
}

$weekPrev.Add_Click({ Set-ViewWeek (([datetime]$script:ViewWeek).AddDays(-7).ToString('yyyy-MM-dd')) })
$weekNext.Add_Click({ Set-ViewWeek (([datetime]$script:ViewWeek).AddDays(7).ToString('yyyy-MM-dd')) })
$weekSub.Add_Click({ if ($script:WeekPromptLater -eq (Get-ThisWeekKey)) { Start-NewWeek } else { Set-ViewWeek (Get-ThisWeekKey) } })

$navQuestions = New-NavButton 'Questions' $questionTab
$navLeave     = New-NavButton 'On Leave' $leaveTab
# "Start new week" (amber, just above Settings; hidden unless "Not yet" was chosen)
$startWeekBtn = New-Object System.Windows.Forms.Button
$startWeekBtn.Dock = 'Bottom'; $startWeekBtn.Height = 52; $startWeekBtn.Visible = $false
$startWeekBtn.FlatStyle = 'Flat'; $startWeekBtn.FlatAppearance.BorderSize = 0; $startWeekBtn.UseVisualStyleBackColor = $false
$startWeekBtn.BackColor = $amberBack; $startWeekBtn.ForeColor = [System.Drawing.Color]::White
$startWeekBtn.FlatAppearance.MouseOverBackColor = $amberHover; $startWeekBtn.FlatAppearance.MouseDownBackColor = $amberHover
$startWeekBtn.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$startWeekBtn.TextAlign = 'MiddleLeft'; $startWeekBtn.Padding = '14,0,0,0'; $startWeekBtn.TabStop = $false
$startWeekBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
$weekTip.SetToolTip($startWeekBtn, 'Start the new week and choose whether to bring last week''s unfinished work over')
$startWeekBtn.Add_Click({ Start-NewWeek })
$script:WeekPromptLater = $null                                        # this week's key after "Not yet" (asked again at next start)

$sidebar.Controls.AddRange(@($startWeekBtn, $navSettings, $navReports, $navSnoozed, $navLeave, $navQuestions, $navProjects, $navTasks, $weekPanel, $sideTitle))
$tabs.Add_SelectedIndexChanged({ Update-Nav; Update-BottomBar })

# Bottom bar: only show the controls that do something on the current page
function Update-BottomBar {
    $page = $tabs.SelectedTab
    # The top "add a task" bar only belongs to the Tasks page; the other pages have their own controls
    $top.Visible = [object]::ReferenceEquals($page, $mainTab)
    $noBar = [object]::ReferenceEquals($page, $leaveTab) -or [object]::ReferenceEquals($page, $settingsTab)
    $bottom.Visible = -not $noBar
    if ($noBar) { return }
    $isTasks     = [object]::ReferenceEquals($page, $mainTab)
    $isQuestions = [object]::ReferenceEquals($page, $questionTab)
    $snoozeBtn.Visible   = -not $isQuestions                            # questions can't be snoozed
    $unsnoozeBtn.Visible = -not $isQuestions
    foreach ($c in @($groupLbl, $groupBox, $showLbl, $showDone, $showSnoozed, $showComments)) { $c.Visible = $isTasks }   # Tasks page view options
    $searchLbl.Margin = if ($isTasks) { '6,7,0,0' } else { '14,7,0,0' }
}

$statusBar.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)

$form.Controls.Add($split)
$form.Controls.Add($top)
$form.Controls.Add($bottom)
$form.Controls.Add($statusBar)
$form.Controls.Add($sidebar)                                      # added last so it runs the full height
$form.AcceptButton = $addBtn

# =====================================================================
#  Columns and rows
# =====================================================================
function Get-ColumnSpec($mode) {
    $move = @{ Name = 'Move'; Width = 70; Align = 'Center' }
    if ($mode -eq 'Due date') {
        @(@{ Name = 'Task'; Width = 0 }, @{ Name = 'Section'; Width = 130 }, @{ Name = 'Priority'; Width = 75 }, @{ Name = 'Due'; Width = 95 }, $move)
    } else {
        @(@{ Name = 'Task'; Width = 0 }, @{ Name = 'Priority'; Width = 75 }, @{ Name = 'Due'; Width = 95 }, @{ Name = 'Status'; Width = 95 }, $move)
    }
}

# Adds columns to a list from a column spec (name, width, alignment)
function Add-Columns($lv, $cols) {
    foreach ($c in $cols) {
        $align = if ($c.Align) { $c.Align } else { 'Left' }
        [void]$lv.Columns.Add($c.Name, 100, [System.Windows.Forms.HorizontalAlignment]$align)
    }
}

# Sets column widths; the first column takes whatever width is left
function Set-ColumnWidths($lv, $cols, [int]$w) {
    if ($lv.Columns.Count -ne $cols.Count) { return }
    $fixed = 0; for ($i = 1; $i -lt $cols.Count; $i++) { $fixed += $cols[$i].Width }
    $lv.Columns[0].Width = [Math]::Max(150, $w - $fixed - 4)
    for ($i = 1; $i -lt $cols.Count; $i++) { $lv.Columns[$i].Width = $cols[$i].Width }
}

# Builds one list row for a task: cells, colours and fonts depend on status and priority
function New-TaskRow($t, [string]$mode) {
    if ($t.IsComment) { return New-CommentRow $t $mode }
    $status  = Get-TaskStatus $t
    $dueText = if ($t.Due) { ([datetime]$t.Due).ToString('ddd M/d') } else { '' }
    switch ($mode) {
        'Snoozed'  {
            $until = if ($t.AutoSnooze) { 'Upcoming: ' + ([datetime]$t.SnoozeUntil).ToString('ddd M/d') } else { ([datetime]$t.SnoozeUntil).ToString('ddd M/d  h:mm tt') }
            $cells = @($t.Section, $until, $dueText)
        }
        'Due date' { $cells = @($t.Section, $t.Priority, $dueText) }
        'Project'  { $cells = @($t.Section, $t.Priority, $dueText, $(if (Test-Snoozed $t) { if ($t.AutoSnooze) { 'Upcoming' } else { 'Snoozed' } } elseif ($t.Transferred) { 'Transferred' } else { $status })) }
        default    { $cells = @($t.Priority, $dueText, $(if (Test-Snoozed $t) { if ($t.AutoSnooze) { 'Upcoming' } else { 'Snoozed' } } elseif ($t.Transferred) { 'Transferred' } else { $status })) }
    }
    $hasMove = $mode -ne 'Snoozed' -and $mode -ne 'Project'
    if ($hasMove) { $cells += $MoveGlyphs }

    $item = New-Object System.Windows.Forms.ListViewItem((Get-RowTitle $t))
    foreach ($c in $cells) { [void]$item.SubItems.Add([string]$c) }
    $item.Tag = $t
    $item.ToolTipText = Get-NotePreview $t
    $item.UseItemStyleForSubItems = $false

    $color = [System.Drawing.SystemColors]::WindowText; $font = $form.Font
    if ($status -eq 'Done') {
        $color = [System.Drawing.Color]::Gray; $font = $strikeFont
    } elseif ($status -eq 'Missed') {
        $color = [System.Drawing.Color]::Gray                              # missed repeat: grey, not crossed out
    } else {
        if ($status -eq 'Overdue')   { $color = [System.Drawing.Color]::Firebrick }
        if ($status -eq 'Due today') { $color = [System.Drawing.Color]::DarkOrange }
        if ($t.Priority -eq 'High' -or $t.Priority -eq 'Critical') { $font = $boldFont }
        if (Test-Snoozed $t) { $color = [System.Drawing.Color]::SlateGray }     # snoozed (shown when "Show snoozed" is ticked)
        if ($t.Repeat) { $color = $repeatColor }                                   # repeating tasks: blue text
        if ($t.Priority -eq 'Critical') { $color = [System.Drawing.Color]::Black } # black text on the red highlight
    }
    $back = Get-PriorityBack $t
    if ($back.IsEmpty) { $back = [System.Drawing.SystemColors]::Window }
    $item.ForeColor = $color; $item.Font = $font; $item.BackColor = $back
    $last = $item.SubItems.Count - 1
    for ($i = 0; $i -le $last; $i++) {
        $item.SubItems[$i].BackColor = $back
        if ($hasMove -and $i -eq $last) {
            $item.SubItems[$i].ForeColor = [System.Drawing.Color]::SteelBlue
            $item.SubItems[$i].Font = $form.Font
        } else {
            $item.SubItems[$i].ForeColor = $color
            $item.SubItems[$i].Font = $font
        }
    }
    $item
}

# ---------------------------------------------------------------------
#  Custom row drawing: task title, then a grey preview of its details in
#  the same column, cut off with "..." a little before the next column.
# ---------------------------------------------------------------------
$criticalBack  = [System.Drawing.Color]::FromArgb(253, 228, 228)          # light red behind Critical tasks
$highBack      = [System.Drawing.Color]::FromArgb(255, 242, 212)          # light amber behind High tasks

# Background colour for a task's row by priority (none for Normal/Low or completed tasks)
function Get-PriorityBack($t) {
    if ($t.Done -or $t.Missed) { return [System.Drawing.Color]::Empty }
    switch ([string]$t.Priority) {
        'Critical' { return $criticalBack }
        'High'     { return $highBack }
    }
    [System.Drawing.Color]::Empty
}
$DetailsGap    = 24                                                   # space kept clear before the Priority column
$detailsColor  = [System.Drawing.Color]::FromArgb(120, 120, 120)
$repeatColor   = [System.Drawing.Color]::FromArgb(37, 99, 235)            # blue "(Weekly)" tag on repeating tasks
$selUnfocused  = [System.Drawing.Color]::FromArgb(204, 228, 247)
$script:Hover  = @{}

# Custom drawing for one cell of a task row (title, repeat tag, grey details preview, highlights)
function Draw-TaskSubItem($lv, $e) {
    $item = $e.Item; $sub = $e.SubItem; $g = $e.Graphics

    # Full-details lines in the report: grey text across the whole row, under their task
    if ($item.Name -eq 'detail') {
        if ($e.ColumnIndex -ne 0) { return }
        $rowRect = New-Object System.Drawing.Rectangle($e.Bounds.X, $e.Bounds.Y, [Math]::Max(0, $lv.ClientSize.Width - $e.Bounds.X), $e.Bounds.Height)
        $brush = New-Object System.Drawing.SolidBrush($lv.BackColor)
        $g.FillRectangle($brush, $rowRect); $brush.Dispose()
        $textRect = New-Object System.Drawing.Rectangle(($rowRect.X + 30), $rowRect.Y, [Math]::Max(0, $rowRect.Width - 38), $rowRect.Height)
        [System.Windows.Forms.TextRenderer]::DrawText($g, $item.Text, $form.Font, $textRect, $detailsColor,
            [System.Windows.Forms.TextFormatFlags]'VerticalCenter, SingleLine, EndEllipsis, NoPrefix')
        return
    }
    $selected = $item.Selected
    $focused  = $lv.Focused
    $col      = $lv.Columns[$e.ColumnIndex]
    $x = $e.Bounds.X
    $w = if ($e.ColumnIndex -eq 0) { $col.Width } else { $e.Bounds.Width }   # column 0 bounds can span the whole row
    $cell = New-Object System.Drawing.Rectangle($x, $e.Bounds.Y, $w, $e.Bounds.Height)

    $useItem = $item.UseItemStyleForSubItems
    $rowBack = if ($useItem) { $item.BackColor } else { $sub.BackColor }
    if ($rowBack.IsEmpty) { $rowBack = $lv.BackColor }
    $back = if ($selected) { if ($focused) { [System.Drawing.SystemColors]::Highlight } else { $selUnfocused } } else { $rowBack }
    $brush = New-Object System.Drawing.SolidBrush($back)
    $g.FillRectangle($brush, $cell)
    $brush.Dispose()

    $fore = if ($selected -and $focused) { [System.Drawing.SystemColors]::HighlightText } elseif ($useItem) { $item.ForeColor } else { $sub.ForeColor }
    $font = if ($useItem) { $item.Font } else { $sub.Font }
    $flags = [System.Windows.Forms.TextFormatFlags]'VerticalCenter, SingleLine, EndEllipsis, NoPrefix'

    if ($e.ColumnIndex -ne 0) {
        if ($col.TextAlign -eq [System.Windows.Forms.HorizontalAlignment]::Center) { $flags = $flags -bor [System.Windows.Forms.TextFormatFlags]::HorizontalCenter }
        $r = New-Object System.Drawing.Rectangle(($x + 4), $cell.Y, [Math]::Max(0, $w - 6), $cell.Height)
        [System.Windows.Forms.TextRenderer]::DrawText($g, $sub.Text, $font, $r, $fore, $flags)
        return
    }

    # Column 0: title, then details preview
    $avail = $w - 6 - $DetailsGap
    if ($avail -lt 20) { $avail = [Math]::Max(0, $w - 6) }
    $titleRect = New-Object System.Drawing.Rectangle(($x + 6), $cell.Y, $avail, $cell.Height)
    $title = $item.Text
    [System.Windows.Forms.TextRenderer]::DrawText($g, $title, $font, $titleRect, $fore, $flags)

    $t = $item.Tag
    if (-not $t -or $t.PSObject.Properties.Name -notcontains 'Notes') { return }
    $measureFlags = [System.Windows.Forms.TextFormatFlags]'SingleLine, NoPrefix, NoPadding'
    $tw = [System.Windows.Forms.TextRenderer]::MeasureText($g, $title, $font, (New-Object System.Drawing.Size(10000, 100)), $measureFlags).Width
    $dx = $titleRect.X + $tw + 18

    # Repeating tasks: small blue tag such as "(Weekly)" right after the title
    if ($t.PSObject.Properties.Name -contains 'Repeat' -and $t.Repeat -and (-not $t.Done -or [object]::ReferenceEquals($lv, $reportList))) {
        $tag = "($($t.Repeat))"
        $tagW = [System.Windows.Forms.TextRenderer]::MeasureText($g, $tag, $form.Font, (New-Object System.Drawing.Size(10000, 100)), $measureFlags).Width
        $tx = $titleRect.X + $tw + 10
        if ($tx + $tagW -le $titleRect.Right) {
            $tagColor = if ($selected -and $focused) { [System.Drawing.SystemColors]::HighlightText } else { $repeatColor }
            $tagRect = New-Object System.Drawing.Rectangle($tx, $cell.Y, ($tagW + 4), $cell.Height)
            [System.Windows.Forms.TextRenderer]::DrawText($g, $tag, $form.Font, $tagRect, $tagColor, $flags)
            $dx = $tx + $tagW + 14
        }
    }

    if ([object]::ReferenceEquals($lv, $reportList) -and (Get-ReportDetailsMode) -ne 'Partial' -and $t.Kind -ne 'Leave') { return }   # report: none, or full lines below (leave notes always show)
    $details = Get-InlineDetails $t
    if (-not $details) { return }
    $dw = $titleRect.Right - $dx
    if ($dw -lt 40) { return }                                         # not enough room: leave the title on its own
    $detailsRect = New-Object System.Drawing.Rectangle($dx, $cell.Y, $dw, $cell.Height)
    $dColor = if ($selected -and $focused) { [System.Drawing.SystemColors]::HighlightText } else { $detailsColor }
    [System.Windows.Forms.TextRenderer]::DrawText($g, $details, $form.Font, $detailsRect, $dColor, $flags)
}

# Switches a task list to custom drawing (see Draw-TaskSubItem)
function Enable-DetailsDraw($lv) {
    $lv.OwnerDraw = $true
    try {   # smoother redraws
        $prop = $lv.GetType().GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'NonPublic, Instance')
        $prop.SetValue($lv, $true, $null)
    } catch { }
    $lv.Add_DrawColumnHeader({ $_.DrawDefault = $true })
    $lv.Add_DrawItem({ })                                              # rows are drawn per cell below
    $lv.Add_DrawSubItem({ Draw-TaskSubItem $this $_ })
    $lv.Add_GotFocus({ $this.Invalidate() })
    $lv.Add_LostFocus({ $this.Invalidate() })
    # Work around a Windows quirk where hovering can repaint a row without the custom drawing
    $lv.Add_MouseMove({
        $it = $this.GetItemAt($_.X, $_.Y)
        $key = $this.GetHashCode()
        if ($it -and -not [object]::ReferenceEquals($script:Hover[$key], $it)) {
            if ($script:Hover[$key] -and $script:Hover[$key].ListView) { $this.Invalidate($script:Hover[$key].Bounds) }
            $this.Invalidate($it.Bounds)
            $script:Hover[$key] = $it
        }
    })
    $lv.Add_ColumnWidthChanged({ $this.Invalidate() })
}

# A comment row: italic purple-grey text, no priority / due / status
$commentColor = [System.Drawing.Color]::FromArgb(92, 80, 140)
$italicFont   = New-Object System.Drawing.Font($form.Font, [System.Drawing.FontStyle]::Italic)
# Builds one list row for a comment (italic, no priority/due/status)
function New-CommentRow($t, [string]$mode) {
    switch ($mode) {
        'Snoozed'  { $cells = @($t.Section, '', '') }
        'Due date' { $cells = @($t.Section, '', '') }
        'Project'  { $cells = @($t.Section, '', '', 'Comment') }
        default    { $cells = @('', '', 'Comment') }
    }
    $hasMove = $mode -ne 'Snoozed' -and $mode -ne 'Project'
    if ($hasMove) { $cells += $MoveGlyphs }
    $item = New-Object System.Windows.Forms.ListViewItem([string]$t.Title)
    foreach ($c in $cells) { [void]$item.SubItems.Add([string]$c) }
    $item.Tag = $t; $item.ToolTipText = Get-NotePreview $t
    $item.UseItemStyleForSubItems = $false
    $last = $item.SubItems.Count - 1
    for ($i = 0; $i -le $last; $i++) {
        $item.SubItems[$i].BackColor = [System.Drawing.SystemColors]::Window
        if ($hasMove -and $i -eq $last) { $item.SubItems[$i].ForeColor = [System.Drawing.Color]::SteelBlue; $item.SubItems[$i].Font = $form.Font }
        else { $item.SubItems[$i].ForeColor = $commentColor; $item.SubItems[$i].Font = $italicFont }
    }
    $item.ForeColor = $commentColor; $item.Font = $italicFont
    $item
}

# Text of a section heading: arrow, name and count
function Format-Header([string]$name, [int]$count, [bool]$collapsed) {
    $arrow = if ($collapsed) { [char]0x25B6 } else { [char]0x25BC }
    "$arrow   $name   ($count)"
}

# =====================================================================
#  Selection and actions
# =====================================================================
function Get-SelectedTasks {
    $lists = if ($tabs.SelectedTab -eq $snoozeTab) { @($snoozeList) }
             elseif ($tabs.SelectedTab -eq $projTab) { @($projTaskList) }
             elseif ($tabs.SelectedTab -eq $reportTab) { @($reportList) }
             elseif ($tabs.SelectedTab -eq $questionTab -or $tabs.SelectedTab -eq $settingsTab -or $tabs.SelectedTab -eq $leaveTab) { @() }   # not tasks
             else { @($script:MainLists) }
    foreach ($l in $lists) { foreach ($i in $l.SelectedItems) { if ($i.Tag -and -not $i.Tag.Kind) { $i.Tag } } }   # tasks only
}

# Selected tasks, or a hint in the status bar if none are selected
function Get-SelectionOrHint {
    $sel = @(Get-SelectedTasks)
    if ($sel.Count -eq 0) { $statusLabel.Text = 'Select a task first.' }
    , $sel
}

# ---------------------------------------------------------------------
#  Repeating tasks: finishing one creates the next, with the next due date
# ---------------------------------------------------------------------
function Get-NextDue([string]$repeat, [datetime]$from) {
    switch ($repeat) {
        'Daily'         { return $from.AddDays(1) }
        'Weekdays'      {
            $d = $from.AddDays(1)
            while ($d.DayOfWeek -eq [DayOfWeek]::Saturday -or $d.DayOfWeek -eq [DayOfWeek]::Sunday) { $d = $d.AddDays(1) }
            return $d
        }
        'Weekly'        { return $from.AddDays(7) }
        'Every 2 weeks' { return $from.AddDays(14) }
        'Monthly'       { return $from.AddMonths(1) }
        'Yearly'        { return $from.AddYears(1) }
    }
    $null
}

# The week list that holds this exact task record (usually the week on screen)
function Get-TaskWeekList($t) {
    foreach ($w in @($script:Weeks.Values)) {
        foreach ($x in $w.Tasks) { if ([object]::ReferenceEquals($x, $t)) { return ,$w.Tasks } }
    }
    ,$script:Tasks
}

# When the next copy of a repeating task should appear
function Get-RepeatPeriodStart([string]$repeat, [datetime]$due) {
    switch ($repeat) {
        'Weekly'        { return Get-WeekStart $due }                        # the Sunday of its week
        'Every 2 weeks' { return Get-WeekStart $due }
        'Monthly'       { return New-Object DateTime($due.Year, $due.Month, 1) }
        'Yearly'        { return New-Object DateTime($due.Year, 1, 1) }
    }
    $due.Date                                                           # Daily / Weekdays: its own day
}

# Creates the next copy of a repeating task (-CurrentPeriod: the one for this day/week/month/year)
function New-NextOccurrence($t, [switch]$CurrentPeriod, $IntoList = $null) {
    if (-not $t.Repeat) { return $null }
    $today = (Get-Date).Date
    $base  = if ($t.Due) { [datetime]$t.Due } else { $today }
    $next  = Get-NextDue $t.Repeat $base
    if (-not $next) { return $null }
    $guard = 0
    if ($CurrentPeriod) {
        # The instance for this period: this day / week / month / year (it may already be past its due day)
        $nowStart = Get-RepeatPeriodStart $t.Repeat $today
        while ((Get-RepeatPeriodStart $t.Repeat $next) -lt $nowStart -and $guard -lt 1000) { $next = Get-NextDue $t.Repeat $next; $guard++ }
    } else {
        while ($next -lt $today -and $guard -lt 1000) { $next = Get-NextDue $t.Repeat $next; $guard++ }   # skip missed dates
    }
    $copy = Copy-Record $t
    $copy.Id = [guid]::NewGuid().ToString()
    $copy.Done = $false; $copy.DoneDate = $null; $copy.SnoozeUntil = $null; $copy.NextId = $null
    $copy.Due = $next.ToString('yyyy-MM-dd')
    # Keep it out of sight until its period starts (tomorrow for Daily, next Sunday for Weekly, ...)
    $copy | Add-Member -NotePropertyName AutoSnooze -NotePropertyValue $false -Force
    $showFrom = Get-RepeatPeriodStart $t.Repeat $next
    if ($showFrom -gt (Get-Date)) {
        $copy.SnoozeUntil = $showFrom.ToString('yyyy-MM-ddTHH:mm:ss')
        Set-Field $copy 'AutoSnooze' $true
    }
    $copy.Created = $today.ToString('yyyy-MM-dd')
    if ($null -ne $IntoList) { $list = $IntoList }
    else {
        # Normally the current week, so it's seen and wakes up; otherwise the newest week that has this task
        $thisKey = Get-ThisWeekKey
        # (Assigned in each branch: "$list = if ..." would turn the list into a fixed-size array)
        if ($script:Weeks.ContainsKey($thisKey)) { $list = $script:Weeks[$thisKey].Tasks } else { $list = Get-TaskWeekList $t }
    }
    if ($list -isnot [System.Collections.IList] -or $list.IsFixedSize) { $list = $script:Tasks }   # safety net
    [void]$list.Add($copy)
    $t.NextId = $copy.Id
    $copy
}

# The week (key) whose list holds this exact record
function Get-WeekKeyOf($obj, [string]$listName = 'Tasks') {
    foreach ($k in @($script:Weeks.Keys)) {
        foreach ($x in $script:Weeks[$k].$listName) { if ([object]::ReferenceEquals($x, $obj)) { return $k } }
    }
    $script:ViewWeek
}

# Copies of the same task/question carried into LATER weeks follow its finished/answered state,
# so finishing it while looking at an earlier week doesn't leave an open copy behind.
function Sync-LaterCopies($obj, [string]$listName, [string[]]$fields) {
    $k0 = Get-WeekKeyOf $obj $listName
    foreach ($k in @($script:Weeks.Keys)) {
        if ($k -le $k0) { continue }
        foreach ($x in $script:Weeks[$k].$listName) {
            if ($x.Id -eq $obj.Id -and -not [object]::ReferenceEquals($x, $obj)) { foreach ($f in $fields) { $x.$f = $obj.$f } }
        }
    }
}

# A finished task belongs to the weeks up to the one it was finished in: hide it in later weeks
function Test-FinishedBeforeView($t, [string]$doneProp = 'Done', [string]$dateProp = 'DoneDate') {
    if (-not $t.$doneProp -or -not $t.$dateProp -or -not $script:ViewWeek) { return $false }
    (Get-WeekKey ([datetime]$t.$dateProp)) -lt $script:ViewWeek
}

# ---------------------------------------------------------------------
#  A repeating task left undone past its period (day / week / month / year) is "Missed": it can't be
#  completed any more, and the instance for the current period takes its place.
# ---------------------------------------------------------------------
$script:LastRepeatCheck = $null
# Marks repeating tasks whose period has passed as Missed and creates the current period's copy
# Makes sure every repeating task has its current copy in THIS week:
#  - the open copy is stuck in an older week (e.g. it wasn't carried over)  -> copy it into this week
#  - the last copy is done or missed and nothing comes after it              -> make the next one
# Stopping a series: set Repeat to "Does not repeat", or delete it (deleted tasks are remembered).
function Repair-RepeatSeries {
    $curKey = Get-ThisWeekKey
    if (-not $script:Weeks.ContainsKey($curKey)) { return $false }
    $curList = $script:Weeks[$curKey].Tasks
    $pool = @(Get-TaskPool)                                            # latest copy of each task, deleted ones left out
    $byId = @{}
    foreach ($t in $pool) { $byId[[string]$t.Id] = $t }
    $changed = $false
    foreach ($t in $pool) {
        if (-not $t.Repeat -or $t.IsComment -or $t.Transferred) { continue }   # transferred: the series is someone else's now
        if ($t.NextId -and ($byId.ContainsKey([string]$t.NextId) -or $script:Deleted.ContainsKey([string]$t.NextId))) { continue }   # not the end of its series
        $here = @($curList | Where-Object { $_.Id -eq $t.Id })[0]
        if (-not $t.Done -and -not $t.Missed) {
            if (-not $here) { [void]$curList.Add((Copy-Record $t)); $changed = $true }   # bring the open one into this week
            continue
        }
        $src = if ($here) { $here } else { $t }
        if (New-NextOccurrence $src -CurrentPeriod -IntoList $curList) {
            if (-not [object]::ReferenceEquals($src, $t)) { $t.NextId = $src.NextId }
            $changed = $true
        }
    }
    $changed
}

function Update-RepeatingTasks {
    $today = (Get-Date).Date
    $changed = [bool](Repair-RepeatSeries)
    foreach ($t in @(Get-CurrentWeekTasks)) {
        if (-not $t.Repeat -or $t.Done -or $t.Missed -or $t.IsComment -or -not $t.Due) { continue }
        if (Test-Snoozed $t) { continue }                                  # upcoming or snoozed: leave it alone
        $due = [datetime]$t.Due
        if ((Get-RepeatPeriodStart $t.Repeat $due) -ge (Get-RepeatPeriodStart $t.Repeat $today)) { continue }   # still its period
        Set-Field $t 'Missed' $true
        Set-Field $t 'MissedDate' $today.ToString('yyyy-MM-dd')
        if (-not $t.NextId) { [void](New-NextOccurrence $t -CurrentPeriod) }
        $changed = $true
    }
    $script:LastRepeatCheck = $today
    if ($changed) { Save-Data; Request-Refresh }
}
# Runs Update-RepeatingTasks once a day (called by the 30-second timer)
function Test-RepeatRollover { if ($script:LastRepeatCheck -ne (Get-Date).Date) { Update-RepeatingTasks } }

# Marks the selected tasks done / not done (making or taking back the next repeat)
function Toggle-Done {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $missed = @($sel | Where-Object { $_.Missed })
    $sel = @($sel | Where-Object { -not $_.IsComment -and -not $_.Missed })  # comments and missed repeats can't be done
    if (-not $sel.Count) {
        $statusLabel.Text = if ($missed.Count) { 'That one was missed and can''t be completed. Complete the current one instead.' } else { 'Comments are notes, so they can''t be marked done.' }
        return
    }
    $made = @()
    foreach ($t in $sel) {
        $t.Done = -not [bool]$t.Done
        $t.DoneDate = if ($t.Done) { (Get-Date).ToString('yyyy-MM-dd') } else { $null }
        Set-Field $t 'Transferred' $false; Set-Field $t 'TransferredTo' $null     # done/undo is never a transfer
        if ($t.Done) {
            $t.SnoozeUntil = $null
            if ($t.Repeat -and -not $t.NextId) { $n = New-NextOccurrence $t; if ($n) { $made += $n } }
        } elseif ($t.NextId) {
            # Un-ticked: take back the next one we made (from whichever week has it), if it hasn't been touched
            foreach ($w in @($script:Weeks.Values)) {
                for ($i = $w.Tasks.Count - 1; $i -ge 0; $i--) {
                    $x = $w.Tasks[$i]
                    if ($x.Id -eq $t.NextId -and -not $x.Done -and (-not $x.SnoozeUntil -or $x.AutoSnooze)) { $w.Tasks.RemoveAt($i) }
                }
            }
            $t.NextId = $null
        }
        Sync-LaterCopies $t 'Tasks' @('Done', 'DoneDate', 'SnoozeUntil', 'NextId', 'Transferred', 'TransferredTo')
    }
    Save-Data; Request-Refresh
    if ($made.Count -eq 1) {
        $statusLabel.Text = "Next '$($made[0].Title)' added, due $(([datetime]$made[0].Due).ToString('ddd M/d'))."
    } elseif ($made.Count -gt 1) {
        $statusLabel.Text = "Added the next $($made.Count) repeating tasks."
    }
}

# Sets how the selected tasks repeat
# Transfer: hand a task to someone else. It's marked completed and "Transferred" (with who to, if given).
# A transferred repeating task doesn't make a next copy: the series is now someone else's.
function Transfer-Selected {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $sel = @($sel | Where-Object { -not $_.IsComment -and -not $_.Missed })
    if (-not $sel.Count) { $statusLabel.Text = 'Comments and missed repeats can''t be transferred.'; return }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Transfer'; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.BackColor = [System.Drawing.Color]::White; $dlg.ClientSize = New-Object System.Drawing.Size(380, 140)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 14); $lbl.Size = New-Object System.Drawing.Size(350, 40)
    $lbl.Text = $(if ($sel.Count -eq 1) { "Transfer `"$($sel[0].Title)`" to:" } else { "Transfer $($sel.Count) tasks to:" }) + "`n(optional - leave empty if no one in particular)"
    $who = New-Object System.Windows.Forms.TextBox
    $who.Location = New-Object System.Drawing.Point(16, 60); $who.Width = 348
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'Transfer'; $ok.Width = 90; $ok.DialogResult = 'OK'; $ok.Location = New-Object System.Drawing.Point(178, 100)
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'; $cancel.Width = 90; $cancel.DialogResult = 'Cancel'; $cancel.Location = New-Object System.Drawing.Point(274, 100)
    Set-FlatButton $ok -Primary; Set-FlatButton $cancel
    $dlg.Controls.AddRange(@($lbl, $who, $ok, $cancel)); $dlg.AcceptButton = $ok; $dlg.CancelButton = $cancel
    $answer = $dlg.ShowDialog($form); $name = $who.Text.Trim(); $dlg.Dispose()
    if ($answer -ne 'OK') { return }

    foreach ($t in $sel) {
        $t.Done = $true
        $t.DoneDate = (Get-Date).ToString('yyyy-MM-dd')
        $t.SnoozeUntil = $null
        Set-Field $t 'AutoSnooze' $false
        Set-Field $t 'Transferred' $true
        Set-Field $t 'TransferredTo' $(if ($name) { $name } else { $null })
        Sync-LaterCopies $t 'Tasks' @('Done', 'DoneDate', 'SnoozeUntil', 'NextId', 'Transferred', 'TransferredTo')
    }
    Save-Data; Request-Refresh
    $statusLabel.Text = "Transferred $($sel.Count) task(s)" + $(if ($name) { " to $name." } else { '.' })
}

# Short text for a transferred task, e.g. "Transferred to Sam"
function Get-TransferText($t, [switch]$WithDate) {
    $txt = 'Transferred' + $(if ($t.TransferredTo) { " to $($t.TransferredTo)" } else { '' })
    if ($WithDate -and $t.DoneDate) { $txt += ' ' + ([datetime]$t.DoneDate).ToString('ddd M/d') }
    $txt
}

function Set-SelectedRepeat([string]$choice) {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $value = if (-not $choice -or $choice -eq 'Does not repeat') { $null } else { $choice }
    foreach ($t in $sel) {
        $t.Repeat = $value
        if ($value -and -not $t.Due) { $t.Due = (Get-Date).ToString('yyyy-MM-dd') }   # needs a date to repeat from
    }
    Save-Data; Request-Refresh
}

# Turns a snooze choice ("1h", "tomorrow", "pick"...) into a date and time
function Get-SnoozeTime([string]$opt) {
    $now = Get-Date
    switch ($opt) {
        '1h'       { return $now.AddHours(1) }
        '3h'       { return $now.AddHours(3) }
        'tomorrow' { return $now.Date.AddDays(1).Add((Get-SnoozeMorning)) }
        'monday'   {
            $d = $now.Date.AddDays(1)
            while ($d.DayOfWeek -ne [DayOfWeek]::Monday) { $d = $d.AddDays(1) }
            return $d.Add((Get-SnoozeMorning))
        }
        'week'     { return $now.Date.AddDays(7).Add((Get-SnoozeMorning)) }
        'month'    { return $now.Date.AddMonths(1).Add((Get-SnoozeMorning)) }
        'pick'     {
            $r = Show-DateDialog -Title 'Snooze until' -Initial $now.AddHours(1) -WithTime
            if ($r.Ok -and $r.Value) { return $r.Value }
        }
    }
    $null
}

# Snoozes the selected tasks
function Snooze-Selected([string]$opt) {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $sel = @($sel | Where-Object { -not $_.IsComment -and -not $_.Missed })   # comments and missed repeats can't be snoozed
    if (-not $sel.Count) { $statusLabel.Text = 'Comments can''t be snoozed.'; return }
    $until = Get-SnoozeTime $opt
    if (-not $until) { return }
    if ($until -le (Get-Date)) { $statusLabel.Text = 'Pick a time in the future.'; return }
    foreach ($t in $sel) { $t.SnoozeUntil = $until.ToString('yyyy-MM-ddTHH:mm:ss'); $t.Done = $false; $t.DoneDate = $null; Set-Field $t 'AutoSnooze' $false }
    Save-Data; Request-Refresh
    $statusLabel.Text = "Snoozed $($sel.Count) task(s) until $($until.ToString('ddd M/d h:mm tt'))."
}

# Brings the selected snoozed tasks back now
function Unsnooze-Selected {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    foreach ($t in $sel) { $t.SnoozeUntil = $null; Set-Field $t 'AutoSnooze' $false }
    Save-Data; Request-Refresh
}

# Deletes the selected tasks (after asking)
function Remove-Selected {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $answer = [System.Windows.Forms.MessageBox]::Show("Delete $($sel.Count) task(s)?", 'Confirm', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { return }
    # Remove exactly these task records, from whichever week holds them, and remember them as deleted
    foreach ($t in $sel) { $script:Deleted[[string]$t.Id] = $true }
    foreach ($w in @($script:Weeks.Values)) {
        for ($i = $w.Tasks.Count - 1; $i -ge 0; $i--) {
            foreach ($t in $sel) { if ([object]::ReferenceEquals($w.Tasks[$i], $t)) { $w.Tasks.RemoveAt($i); break } }
        }
    }
    Save-Data; Request-Refresh
}

# Renames the selected task
function Edit-Selected {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $t = $sel[0]
    $new = [Microsoft.VisualBasic.Interaction]::InputBox('Edit task:', 'Edit', [string]$t.Title)
    if ($new -and $new.Trim()) { $t.Title = $new.Trim(); Save-Data; Request-Refresh }
}

# Moves tasks one section up or down (the arrows and Ctrl+Up/Down)
function Move-TaskSection($tasks, [int]$dir) {
    $tasks = @($tasks | Where-Object { $_ })
    if (-not $tasks.Count) { $statusLabel.Text = 'Select a task first.'; return }
    $moved = @()
    foreach ($t in $tasks) {
        $j = $script:Sections.IndexOf([string]$t.Section) + $dir
        if ($j -lt 0 -or $j -ge $script:Sections.Count) { continue }
        $t.Section = [string]$script:Sections[$j]
        Expand-SectionPath $t.Section                        # make sure you can see where it went
        $moved += $t
    }
    if (-not $moved.Count) {
        $statusLabel.Text = if ($dir -lt 0) { 'Already in the first section.' } else { 'Already in the last section.' }
        return
    }
    $script:Reselect = @($moved | ForEach-Object { $_.Id })
    Save-Data; Request-Refresh
    $statusLabel.Text = "Moved $($moved.Count) task(s) to '$($moved[-1].Section)'."
}

# Returns -1 / 1 if a point is on the up / down arrow of a row, otherwise 0
function Get-MoveClick($lv, $pt) {
    $last = $lv.Columns.Count - 1
    if ($last -lt 1 -or $lv.Columns[$last].Text -ne 'Move') { return 0 }
    $hit = $lv.HitTest($pt)
    if (-not $hit.Item -or -not $hit.SubItem) { return 0 }
    if ($hit.Item.SubItems.IndexOf($hit.SubItem) -ne $last) { return 0 }
    $b = $hit.SubItem.Bounds
    if ($pt.X -lt ($b.X + $b.Width / 2)) { -1 } else { 1 }
}

# Sets one field (e.g. Priority, Section) on all selected tasks
function Set-SelectedProperty([string]$name, $value) {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    foreach ($t in $sel) { $t.$name = $value }
    Save-Data; Request-Refresh
}

# Asks for and sets the due date of the selected tasks
function Set-SelectedDue {
    $sel = Get-SelectionOrHint; if (-not $sel.Count) { return }
    $initial = if ($sel[0].Due) { [datetime]$sel[0].Due } else { (Get-Date).Date }
    $r = Show-DateDialog -Title 'Due date (untick for none)' -Initial $initial -AllowNone -StartChecked
    if (-not $r.Ok) { return }
    $val = if ($r.Value) { $r.Value.ToString('yyyy-MM-dd') } else { $null }
    foreach ($t in $sel) { $t.Due = $val }
    Save-Data; Request-Refresh
}

# A small dialog with one date (and optionally time) picker
function Show-DateDialog {
    param([string]$Title, [datetime]$Initial, [switch]$WithTime, [switch]$AllowNone, [switch]$StartChecked)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = $Title; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.ClientSize = New-Object System.Drawing.Size(290, 95)

    $dp = New-Object System.Windows.Forms.DateTimePicker
    $dp.Format = 'Custom'
    $dp.CustomFormat = if ($WithTime) { 'ddd M/d/yyyy   h:mm tt' } else { 'ddd M/d/yyyy' }
    $dp.Value = $Initial; $dp.Location = New-Object System.Drawing.Point(12, 12); $dp.Width = 266
    if ($AllowNone) { $dp.ShowCheckBox = $true; $dp.Checked = [bool]$StartChecked }

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'OK'; $ok.DialogResult = 'OK'; $ok.Location = New-Object System.Drawing.Point(122, 55); $ok.Width = 75
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'; $cancel.DialogResult = 'Cancel'; $cancel.Location = New-Object System.Drawing.Point(203, 55); $cancel.Width = 75
    $dlg.Controls.AddRange(@($dp, $ok, $cancel))
    $dlg.AcceptButton = $ok; $dlg.CancelButton = $cancel

    $result = @{ Ok = $false; Value = $null }
    if ($dlg.ShowDialog($form) -eq 'OK') {
        $result.Ok = $true
        if (-not $AllowNone -or $dp.Checked) { $result.Value = $dp.Value }
    }
    $dlg.Dispose()
    $result
}

# Brings back tasks whose snooze time has passed (called every 30 seconds)
function Wake-Snoozed {
    $now = Get-Date; $woken = @()
    foreach ($t in @(Get-CurrentWeekTasks)) {
        if ($t.SnoozeUntil -and -not $t.Done -and [datetime]$t.SnoozeUntil -le $now) { $woken += $t }
    }
    if ($woken.Count) {
        # Upcoming repeating tasks just appear; only tasks you snoozed get a notification
        $notify = @($woken | Where-Object { -not $_.AutoSnooze })
        foreach ($t in $woken) { $t.SnoozeUntil = $null; Set-Field $t 'AutoSnooze' $false }
        Save-Data; Request-Refresh
        if ($notify.Count) { Show-Notice 'Back from snooze' ((@($notify | ForEach-Object { $_.Title }) | Select-Object -First 5) -join "`n") }
    }
}

# =====================================================================
#  Sections
# =====================================================================
$Sep = ' ' + [char]0x203A + ' '     # joins a section and its subsection, e.g. "Work > Reports" (shown with a small arrow)

# The parent of a section path ("Work > Reports" -> "Work"), or nothing for a top-level section
function Get-SectionParent([string]$s) { $i = $s.LastIndexOf($Sep); if ($i -lt 0) { $null } else { $s.Substring(0, $i) } }
# The last part of a section path ("Work > Reports" -> "Reports")
function Get-SectionLeaf([string]$s)   { $i = $s.LastIndexOf($Sep); if ($i -lt 0) { $s } else { $s.Substring($i + $Sep.Length) } }
# How deeply a section is nested (0 = top level)
function Get-SectionDepth([string]$s)  { [regex]::Matches($s, [regex]::Escape($Sep)).Count }
# A section plus all of its subsections, in order
function Get-SectionBlock([string]$s)  { @($script:Sections | Where-Object { $_ -eq $s -or $_.StartsWith("$s$Sep") }) }   # a section plus all its subsections
# True if the section has subsections
function Test-HasSubsections([string]$s) { @($script:Sections | Where-Object { $_.StartsWith("$s$Sep") }).Count -gt 0 }

# True if any parent of the section is collapsed
function Test-AncestorCollapsed([string]$s) {
    $p = Get-SectionParent $s
    while ($p) { if ($script:Collapsed["S:$p"]) { return $true }; $p = Get-SectionParent $p }
    $false
}

# Opens a section and all its parents
function Expand-SectionPath([string]$s) {
    $p = $s
    while ($p) { $script:Collapsed["S:$p"] = $false; $p = Get-SectionParent $p }
}

# Replaces the section list of the week on screen
function Set-SectionOrder($list) {
    $script:Sections.Clear()
    foreach ($s in $list) { [void]$script:Sections.Add([string]$s) }
}

# A simple message box titled "Sections"
function Show-SectionMessage([string]$text) {
    [void][System.Windows.Forms.MessageBox]::Show($text, 'Sections', 'OK', 'Information')
}

# Asks for a section name, rejecting the separator character
function Read-SectionName([string]$prompt, [string]$title, [string]$default) {
    $name = [Microsoft.VisualBasic.Interaction]::InputBox($prompt, $title, $default)
    if (-not $name -or -not $name.Trim()) { return $null }
    $name = $name.Trim()
    if ($name.Contains([string][char]0x203A)) { Show-SectionMessage "Section names can't contain the $([char]0x203A) character."; return $null }
    $name
}

# Refills the Section dropdown in the top bar
function Refresh-SectionCombo {
    $current = $sectionBox.SelectedItem
    $sectionBox.Items.Clear()
    foreach ($s in $script:Sections) { [void]$sectionBox.Items.Add($s) }
    $sectionBox.DropDownWidth = 300
    if ($current -and $sectionBox.Items.Contains($current)) { $sectionBox.SelectedItem = $current }
    elseif ($sectionBox.Items.Count) { $sectionBox.SelectedIndex = 0 }
}

# Adds a top-level section, or a subsection when -Parent is given. Returns the new section's full name.
function Add-Section([string]$Parent) {
    $title = if ($Parent) { "Add subsection to '$(Get-SectionLeaf $Parent)'" } else { 'Add section' }
    $name = Read-SectionName 'Name:' $title ''
    if (-not $name) { return $null }
    $full = if ($Parent) { "$Parent$Sep$name" } else { $name }
    if ($script:Sections -contains $full) {
        $where = if ($Parent) { "inside '$(Get-SectionLeaf $Parent)'" } else { 'at the top level' }
        Show-SectionMessage "There's already a section called '$name' $where.`n`nTry a different name, or add your tasks to the existing '$name' section."
        return $null
    }
    if ($Parent) {
        $block = @(Get-SectionBlock $Parent)
        $script:Sections.Insert($script:Sections.IndexOf($block[-1]) + 1, $full)
        Expand-SectionPath $Parent
    } else {
        [void]$script:Sections.Add($full)
    }
    Save-Data; Refresh-SectionCombo; Request-Refresh
    return $full
}

# Renames a section (its subsections and tasks follow). Returns the section's full name afterwards.
function Rename-Section([string]$old) {
    $leaf = Get-SectionLeaf $old; $parent = Get-SectionParent $old
    $name = Read-SectionName "Rename '$leaf' to:" 'Rename section' $leaf
    if (-not $name -or $name -eq $leaf) { return $old }
    $new = if ($parent) { "$parent$Sep$name" } else { $name }
    if ($script:Sections -contains $new) {
        $where = if ($parent) { "inside '$(Get-SectionLeaf $parent)'" } else { 'at the top level' }
        Show-SectionMessage "There's already a section called '$name' $where, so '$leaf' can't be renamed to that.`n`nTry a different name."
        return $old
    }

    $map = {
        param([string]$s)
        if ($s -eq $old) { $new }
        elseif ($s.StartsWith("$old$Sep")) { $new + $s.Substring($old.Length) }
        else { $s }
    }
    Set-SectionOrder @($script:Sections | ForEach-Object { & $map $_ })
    foreach ($t in $script:Tasks) { $t.Section = & $map ([string]$t.Section) }
    $newCollapsed = @{}
    foreach ($k in @($script:Collapsed.Keys)) {
        $nk = if ($k.StartsWith('S:')) { 'S:' + (& $map $k.Substring(2)) } else { $k }
        $newCollapsed[$nk] = $script:Collapsed[$k]
    }
    $script:Collapsed = $newCollapsed
    Save-Data; Refresh-SectionCombo; Request-Refresh
    return $new
}

# Deletes a section and its subsections; their tasks move to the parent (or first section)
function Remove-Section([string]$name) {
    $block     = @(Get-SectionBlock $name)
    $remaining = @($script:Sections | Where-Object { $block -notcontains $_ })
    if (-not $remaining.Count) { Show-SectionMessage 'You need at least one section.'; return }
    $parent = Get-SectionParent $name
    $target = if ($parent) { $parent } else { $remaining[0] }
    $count  = @($script:Tasks | Where-Object { $block -contains $_.Section }).Count
    $subs   = $block.Count - 1

    $msg = "Delete section '$(Get-SectionLeaf $name)'"
    if ($subs) { $msg += " and its $subs subsection(s)" }
    $msg += '?'
    if ($count) { $msg += "`n`nIts $count task(s) will move to '$target'." }
    if ([System.Windows.Forms.MessageBox]::Show($msg, 'Delete section', 'YesNo', 'Question') -ne 'Yes') { return }

    foreach ($t in $script:Tasks) { if ($block -contains $t.Section) { $t.Section = $target } }
    Set-SectionOrder $remaining
    foreach ($s in $block) { $script:Collapsed.Remove("S:$s") }
    Save-Data; Refresh-SectionCombo; Request-Refresh
}

# Moves a section (with its subsections) up or down among the sections at the same level
function Move-Section([string]$name, [int]$delta) {
    $parent   = Get-SectionParent $name
    $siblings = @($script:Sections | Where-Object { (Get-SectionParent $_) -eq $parent })
    $i = [array]::IndexOf($siblings, $name); $j = $i + $delta
    if ($i -lt 0 -or $j -lt 0 -or $j -ge $siblings.Count) { return }

    $other  = $siblings[$j]
    $blockA = @(Get-SectionBlock $name)
    $blockB = @(Get-SectionBlock $other)
    $rest   = @($script:Sections | Where-Object { $blockA -notcontains $_ })
    $k = [array]::IndexOf($rest, $other)
    if ($delta -gt 0) { $k += $blockB.Count }

    $new = @()
    if ($k -gt 0) { $new += $rest[0..($k - 1)] }
    $new += $blockA
    if ($k -lt $rest.Count) { $new += $rest[$k..($rest.Count - 1)] }
    Set-SectionOrder $new
    Save-Data; Refresh-SectionCombo; Request-Refresh
}

# Sections that $name could be moved into: every section outside its own block
function Get-ParentChoices([string]$name) {
    $block = @(Get-SectionBlock $name)
    @($script:Sections | Where-Object { $block -notcontains $_ })
}

# Text for a section in a list or menu: indented by depth, leaf name only
function Format-SectionChoice([string]$s) { ('    ' * (Get-SectionDepth $s)) + (Get-SectionLeaf $s) }

# Moves a section (with its subsections and tasks) inside another section, or to the top level when
# $newParent is empty. It goes at the end of its new parent. Returns the section's new full name.
function Move-SectionInto([string]$name, [string]$newParent) {
    $block = @(Get-SectionBlock $name)
    if ($newParent -and $block -contains $newParent) { Show-SectionMessage "A section can't go inside itself."; return $name }
    $leaf = Get-SectionLeaf $name
    $new  = if ($newParent) { "$newParent$Sep$leaf" } else { $leaf }
    if ($new -eq $name) { return $name }
    if ($script:Sections -contains $new) {
        $where = if ($newParent) { "'$(Get-SectionLeaf $newParent)'" } else { 'the top level' }
        Show-SectionMessage "There's already a section called '$leaf' in $where. Rename one of them first."
        return $name
    }

    $map = {
        param([string]$s)
        if ($s -eq $name) { $new }
        elseif ($s.StartsWith("$name$Sep")) { $new + $s.Substring($name.Length) }
        else { $s }
    }
    $rest  = @($script:Sections | Where-Object { $block -notcontains $_ })
    $moved = @($block | ForEach-Object { & $map $_ })
    if ($newParent) {
        $pb = @($rest | Where-Object { $_ -eq $newParent -or $_.StartsWith("$newParent$Sep") })
        $k  = [array]::IndexOf($rest, $pb[-1]) + 1
    } else {
        $k = $rest.Count
    }
    $list = @()
    if ($k -gt 0) { $list += $rest[0..($k - 1)] }
    $list += $moved
    if ($k -lt $rest.Count) { $list += $rest[$k..($rest.Count - 1)] }
    Set-SectionOrder $list

    foreach ($t in $script:Tasks) { $t.Section = & $map ([string]$t.Section) }
    $newCollapsed = @{}
    foreach ($key in @($script:Collapsed.Keys)) {
        $nk = if ($key.StartsWith('S:')) { 'S:' + (& $map $key.Substring(2)) } else { $key }
        $newCollapsed[$nk] = $script:Collapsed[$key]
    }
    $script:Collapsed = $newCollapsed
    if ($newParent) { Expand-SectionPath $newParent }               # so you can see where it went
    Save-Data; Refresh-SectionCombo; Request-Refresh
    return $new
}

# Small dialog: pick where to move a section
function Show-ParentPicker([string]$name) {
    $choices = @(Get-ParentChoices $name)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Move '$(Get-SectionLeaf $name)' into"; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.ClientSize = New-Object System.Drawing.Size(320, 300)

    $lb = New-Object System.Windows.Forms.ListBox
    $lb.Location = New-Object System.Drawing.Point(12, 12); $lb.Size = New-Object System.Drawing.Size(296, 240)
    $lb.IntegralHeight = $false
    [void]$lb.Items.Add('(Top level - not inside another section)')
    foreach ($c in $choices) { [void]$lb.Items.Add((Format-SectionChoice $c)) }
    $parent = Get-SectionParent $name
    $lb.SelectedIndex = if ($parent) { [array]::IndexOf($choices, $parent) + 1 } else { 0 }

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'Move'; $ok.DialogResult = 'OK'; $ok.Width = 80; $ok.Location = New-Object System.Drawing.Point(142, 262)
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'; $cancel.DialogResult = 'Cancel'; $cancel.Width = 80; $cancel.Location = New-Object System.Drawing.Point(228, 262)
    $lb.Add_DoubleClick({ $dlg.DialogResult = 'OK' })
    $dlg.Controls.AddRange(@($lb, $ok, $cancel)); $dlg.AcceptButton = $ok; $dlg.CancelButton = $cancel

    $result = $null
    if ($dlg.ShowDialog($form) -eq 'OK' -and $lb.SelectedIndex -ge 0) {
        $target = if ($lb.SelectedIndex -eq 0) { '' } else { $choices[$lb.SelectedIndex - 1] }
        $result = Move-SectionInto $name $target
    }
    $dlg.Dispose()
    $result
}

# The Sections... window: rename, add, move, reorder and delete sections
function Show-SectionManager {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Sections'; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.ClientSize = New-Object System.Drawing.Size(400, 300)

    $lb = New-Object System.Windows.Forms.ListBox
    $lb.Location = New-Object System.Drawing.Point(12, 12); $lb.Size = New-Object System.Drawing.Size(250, 276)
    $lb.IntegralHeight = $false

    $fill = {
        param($select)
        $lb.Items.Clear()
        foreach ($s in $script:Sections) {
            $n = @($script:Tasks | Where-Object { $_.Section -eq $s -and -not $_.Done }).Count
            $indent = '      ' * (Get-SectionDepth $s)
            $mark = if (Get-SectionDepth $s) { [string][char]0x2514 + ' ' } else { '' }
            [void]$lb.Items.Add("$indent$mark$(Get-SectionLeaf $s)   ($n)")
        }
        if ($select -and $script:Sections.Contains($select)) { $lb.SelectedIndex = $script:Sections.IndexOf($select) }
        elseif ($lb.Items.Count) { $lb.SelectedIndex = 0 }
    }
    $current = { if ($lb.SelectedIndex -ge 0) { [string]$script:Sections[$lb.SelectedIndex] } }

    $script:dlgY = 12
    $mk = {
        param($text, [scriptblock]$action)
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $text; $b.Width = 120; $b.Location = New-Object System.Drawing.Point(270, $script:dlgY)
        $b.Add_Click($action)
        $script:dlgY += 34
        $dlg.Controls.Add($b)
    }
    & $mk 'Rename...'         { $s = & $current; if ($s) { $n = Rename-Section $s; & $fill $n } }
    & $mk 'Add section...'    { $n = Add-Section; if ($n) { & $fill $n } }
    & $mk 'Add subsection...' { $s = & $current; if ($s) { $n = Add-Section -Parent $s; if ($n) { & $fill $n } } }
    & $mk 'Move up'           { $s = & $current; if ($s) { Move-Section $s -1; & $fill $s } }
    & $mk 'Move down'         { $s = & $current; if ($s) { Move-Section $s 1; & $fill $s } }
    & $mk 'Move into...'      { $s = & $current; if ($s) { $n = Show-ParentPicker $s; if ($n) { & $fill $n } } }
    & $mk 'Delete...'         { $s = & $current; if ($s) { Remove-Section $s; & $fill $null } }

    $close = New-Object System.Windows.Forms.Button
    $close.Text = 'Close'; $close.Width = 120; $close.DialogResult = 'Cancel'
    $close.Location = New-Object System.Drawing.Point(270, 264)
    $dlg.Controls.Add($close); $dlg.CancelButton = $close

    $lb.Add_DoubleClick({ $s = & $current; if ($s) { $n = Rename-Section $s; & $fill $n } })
    $dlg.Controls.Add($lb)

    & $fill $null
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose()
}

# =====================================================================
#  Menus
# =====================================================================
function New-MenuItem([string]$text, [scriptblock]$onClick, $tag) {
    $mi = New-Object System.Windows.Forms.ToolStripMenuItem($text)
    $mi.Tag = $tag
    if ($onClick) { $mi.Add_Click($onClick) }
    $mi
}

# Time of day used by the "morning" snooze options (Settings > Snooze; default 6:00 AM)
function Get-SnoozeMorning {
    try { [timespan]([string]$script:Settings.SnoozeTime) } catch { [timespan]'06:00' }
}

# Adds the snooze choices to a menu
function Add-SnoozeItems($items) {
    $at = (Get-Date).Date.Add((Get-SnoozeMorning)).ToString('h:mm tt').Replace(':00', '')   # e.g. "6 AM"
    $opts = [ordered]@{
        '1h'       = 'In 1 hour'
        '3h'       = 'Later today (3 hours)'
        'tomorrow' = "Tomorrow morning ($at)"
        'monday'   = "Next Monday ($at)"
        'week'     = "In a week ($at)"
        'month'    = "In a month ($at)"
    }
    foreach ($k in $opts.Keys) { [void]$items.Add((New-MenuItem $opts[$k] { Snooze-Selected $this.Tag } $k)) }
    [void]$items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    [void]$items.Add((New-MenuItem 'Pick date and time...' { Snooze-Selected 'pick' } 'pick'))
}

# Snooze button menu
$snoozeMenu = New-Object System.Windows.Forms.ContextMenuStrip
Add-SnoozeItems $snoozeMenu.Items

# Right-click menu for tasks
$rowMenu      = New-Object System.Windows.Forms.ContextMenuStrip
$miDone       = New-MenuItem 'Done / Undo' { Toggle-Done }
$miTransfer   = New-MenuItem 'Transfer...' { Transfer-Selected }
$miSnooze     = New-MenuItem 'Snooze' $null
Add-SnoozeItems $miSnooze.DropDownItems
# Rebuilds the snooze menus (after the snooze time setting changes)
function Update-SnoozeMenus {
    $snoozeMenu.Items.Clear(); Add-SnoozeItems $snoozeMenu.Items
    $miSnooze.DropDownItems.Clear(); Add-SnoozeItems $miSnooze.DropDownItems
}
$miUnsnooze   = New-MenuItem 'Unsnooze' { Unsnooze-Selected }
$miMove       = New-MenuItem 'Move to section' $null
$miProject    = New-MenuItem 'Project' $null
$miPriority   = New-MenuItem 'Priority' $null
foreach ($p in 'Critical', 'High', 'Normal', 'Low') { [void]$miPriority.DropDownItems.Add((New-MenuItem $p { Set-SelectedProperty 'Priority' $this.Tag } $p)) }
$miDue        = New-MenuItem 'Set due date...' { Set-SelectedDue }
$miRepeat     = New-MenuItem 'Repeat' $null
$miEdit       = New-MenuItem 'Edit title...' { Edit-Selected }
$miDetails    = New-MenuItem 'Edit details' {
    Update-DetailsFromSelection
    if ($detNotes.Enabled) { $detNotes.Focus(); $detNotes.SelectionStart = $detNotes.TextLength }
}
$miDelete     = New-MenuItem 'Delete' { Remove-Selected }
$miView       = New-MenuItem 'View / edit all details...' { $o = Get-MenuItemTag $rowMenu; if ($o -and $o.Kind -ne 'Leave') { Show-ItemEditor $o } }
$miViewSep    = New-Object System.Windows.Forms.ToolStripSeparator
$rowMenu.Items.AddRange(@($miView, $miViewSep, $miDone, $miTransfer, $miSnooze, $miUnsnooze, (New-Object System.Windows.Forms.ToolStripSeparator),
                          $miMove, $miProject, $miPriority, $miDue, $miRepeat, $miEdit, $miDetails, (New-Object System.Windows.Forms.ToolStripSeparator), $miDelete))
# Right-clicking an up/down arrow: list every section in that direction to jump straight to
$arrowMenu = New-Object System.Windows.Forms.ContextMenuStrip
$script:ArrowTasks = @()
# Right-click on an up/down arrow: a menu of every section above/below to jump to
function Show-ArrowMenu($lv, $item, [int]$dir, $pt) {
    $t = $item.Tag
    if (-not $t) { return }
    $script:ArrowTasks = if ($item.Selected) { @(Get-SelectedTasks) } else { @($t) }
    $i = $script:Sections.IndexOf([string]$t.Section)
    $targets = if ($dir -lt 0) { @(for ($k = $i - 1; $k -ge 0; $k--) { $script:Sections[$k] }) }     # nearest first
               else { @(for ($k = $i + 1; $k -lt $script:Sections.Count; $k++) { $script:Sections[$k] }) }
    $arrowMenu.Items.Clear()
    $head = New-Object System.Windows.Forms.ToolStripMenuItem($(if ($dir -lt 0) { 'Move up to:' } else { 'Move down to:' }))
    $head.Enabled = $false
    [void]$arrowMenu.Items.Add($head)
    if (-not $targets.Count) {
        $none = New-Object System.Windows.Forms.ToolStripMenuItem($(if ($dir -lt 0) { '(already in the first section)' } else { '(already in the last section)' }))
        $none.Enabled = $false
        [void]$arrowMenu.Items.Add($none)
    }
    foreach ($s in $targets) {
        [void]$arrowMenu.Items.Add((New-MenuItem (Format-SectionChoice $s) { Move-TasksToSection $script:ArrowTasks $this.Tag } $s))
    }
    $arrowMenu.Show($lv, $pt)
}

# Moves tasks straight to a chosen section
function Move-TasksToSection($tasks, [string]$section) {
    $tasks = @($tasks | Where-Object { $_ })
    if (-not $tasks.Count -or -not $section) { return }
    foreach ($t in $tasks) { $t.Section = $section }
    Expand-SectionPath $section
    $script:Reselect = @($tasks | ForEach-Object { $_.Id })
    Save-Data; Request-Refresh
}

$rowMenu.Add_Opening({
    # Right-click on an arrow shows the section list instead of the normal menu
    $src = $rowMenu.SourceControl
    if ($src -is [System.Windows.Forms.ListView]) {
        $pt  = $src.PointToClient([System.Windows.Forms.Cursor]::Position)
        $dir = Get-MoveClick $src $pt
        if ($dir) {
            $_.Cancel = $true
            $item = $src.GetItemAt($pt.X, $pt.Y)
            if ($item) { Show-ArrowMenu $src $item $dir $pt }
            return
        }
    }
    foreach ($mi in $rowMenu.Items) { $mi.Visible = $true }
    $sel = @(Get-SelectedTasks)
    if ($sel.Count -eq 0) {
        # A question in a report: only the details editor applies
        $raw = Get-MenuItemTag $rowMenu
        if ($raw -and $raw.Kind -eq 'Question') {
            foreach ($mi in $rowMenu.Items) { $mi.Visible = [object]::ReferenceEquals($mi, $miView) }
            return
        }
        $_.Cancel = $true; return
    }
    $miUnsnooze.Visible = [bool](@($sel | Where-Object { $_.SnoozeUntil }).Count)
    # Comments only get the options that make sense for a note
    $allNotes = -not @($sel | Where-Object { -not $_.IsComment }).Count
    foreach ($mi in @($miDone, $miTransfer, $miSnooze, $miProject, $miPriority, $miDue, $miRepeat)) { $mi.Visible = -not $allNotes }
    if ($allNotes) { $miUnsnooze.Visible = $false }
    $miMove.DropDownItems.Clear()
    foreach ($s in $script:Sections) { [void]$miMove.DropDownItems.Add((New-MenuItem $s { Set-SelectedProperty 'Section' $this.Tag } $s)) }
    $miRepeat.DropDownItems.Clear()
    $curRepeat = if ($sel.Count -eq 1) { [string]$sel[0].Repeat } else { '-' }
    foreach ($r in $RepeatChoices) {
        $mi = New-MenuItem $r { Set-SelectedRepeat $this.Tag } $r
        $mi.Checked = ($r -eq $curRepeat) -or ($r -eq 'Does not repeat' -and $curRepeat -eq '')
        [void]$miRepeat.DropDownItems.Add($mi)
    }
    $miProject.DropDownItems.Clear()
    $current = if ($sel.Count -eq 1) { $sel[0].ProjectId } else { '-' }
    $none = New-MenuItem '(No project)' { Set-SelectedProperty 'ProjectId' $null } $null
    $none.Checked = (-not $current)
    [void]$miProject.DropDownItems.Add($none)
    foreach ($p in @($script:Projects | Where-Object { $_.Status -ne 'Completed' -or $_.Id -eq $current } | Sort-Object Name)) {
        $mi = New-MenuItem ([string]$p.Name) { Set-SelectedProperty 'ProjectId' $this.Tag } $p.Id
        $mi.Checked = ($p.Id -eq $current)
        [void]$miProject.DropDownItems.Add($mi)
    }
})

# Right-click menu for section headers
$headerTip   = New-Object System.Windows.Forms.ToolTip
$sectionMenu = New-Object System.Windows.Forms.ContextMenuStrip
$sectionMenu.Items.AddRange(@(
    (New-MenuItem 'Add a task here' { $sectionBox.SelectedItem = $script:MenuSection; $titleBox.Focus() }),
    (New-Object System.Windows.Forms.ToolStripSeparator),
    (New-MenuItem 'Rename section...' { [void](Rename-Section $script:MenuSection) }),
    (New-MenuItem 'Add subsection...' { [void](Add-Section -Parent $script:MenuSection) }),
    (New-MenuItem 'Move up' { Move-Section $script:MenuSection -1 }),
    (New-MenuItem 'Move down' { Move-Section $script:MenuSection 1 }),
    ($miMoveInto = New-MenuItem 'Move into' $null),
    (New-MenuItem 'Delete section...' { Remove-Section $script:MenuSection }),
    (New-Object System.Windows.Forms.ToolStripSeparator),
    (New-MenuItem 'Add new section...' { [void](Add-Section) })
))
$sectionMenu.Add_Opening({
    $src = $sectionMenu.SourceControl
    if (-not $src -or -not $src.Tag -or -not $src.Tag.Section) { $_.Cancel = $true; return }
    $script:MenuSection = $src.Tag.Section
    # Build "Move into": top level, then every section outside this one
    $miMoveInto.DropDownItems.Clear()
    $parent = Get-SectionParent $script:MenuSection
    $topItem = New-MenuItem '(Top level)' { [void](Move-SectionInto $script:MenuSection '') } ''
    $topItem.Checked = -not $parent
    [void]$miMoveInto.DropDownItems.Add($topItem)
    [void]$miMoveInto.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    foreach ($c in @(Get-ParentChoices $script:MenuSection)) {
        $mi = New-MenuItem (Format-SectionChoice $c) { [void](Move-SectionInto $script:MenuSection $this.Tag) } $c
        $mi.Checked = ($c -eq $parent)
        [void]$miMoveInto.DropDownItems.Add($mi)
    }
})

# =====================================================================
#  Building the views
# =====================================================================
function Clear-OtherSelections($keep) {
    if ([System.Windows.Forms.Control]::ModifierKeys -band [System.Windows.Forms.Keys]::Control) { return }
    foreach ($l in $script:MainLists) { if (-not [object]::ReferenceEquals($l, $keep)) { $l.SelectedItems.Clear() } }
}

# Wires up a task list: right-click menu, double-click, arrows, keyboard shortcuts
function Connect-ListEvents($lv) {
    $lv.ContextMenuStrip = $rowMenu
    $lv.ShowItemToolTips = $true                              # hover a task to preview its details
    $lv.Add_SelectedIndexChanged({ Update-DetailsFromSelection })
    $lv.Add_DoubleClick({
        $pt = $this.PointToClient([System.Windows.Forms.Cursor]::Position)
        if (Get-MoveClick $this $pt) { return }               # fast clicks on the arrows are not an edit
        Invoke-DoubleClick
    })
    $lv.Add_MouseDown({ Clear-OtherSelections $this })
    $lv.Add_MouseClick({
        if ($_.Button -ne [System.Windows.Forms.MouseButtons]::Left) { return }
        $dir = Get-MoveClick $this $_.Location
        if (-not $dir) { return }
        $item = $this.GetItemAt($_.X, $_.Y)
        if (-not $item) { return }
        # Move the whole selection if the clicked task is part of it, otherwise just the clicked task
        $targets = if ($item.Selected) { @(Get-SelectedTasks) } else { @($item.Tag) }
        Move-TaskSection $targets $dir
    })
    $lv.Add_KeyDown({
        $e = $_                                   # keep the key event: inside 'switch' below, $_ means the key itself
        if ($e.Control -and ($e.KeyCode -eq 'Up' -or $e.KeyCode -eq 'Down')) {
            $e.Handled = $true; $e.SuppressKeyPress = $true
            $dir = if ($e.KeyCode -eq 'Up') { -1 } else { 1 }
            Move-TaskSection @(Get-SelectedTasks) $dir
            return
        }
        switch ($e.KeyCode) {
            'Delete' { $e.Handled = $true; Remove-Selected }
            'Space'  { $e.Handled = $true; $e.SuppressKeyPress = $true; Toggle-Done }
            'F2'     { $e.Handled = $true; Edit-Selected }
            'S'      { $e.Handled = $true; $e.SuppressKeyPress = $true; $snoozeMenu.Show($snoozeBtn, 0, $snoozeBtn.Height) }
        }
    })
}

# A borderless task list for one section on the Tasks page
function New-SectionList($cols) {
    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HideSelection = $false
    $lv.HeaderStyle = 'None'; $lv.BorderStyle = 'None'; $lv.Scrollable = $false
    $lv.SmallImageList = $rowImages; $lv.Margin = '3,0,3,0'
    Add-Columns $lv $cols
    Connect-ListEvents $lv
    Enable-DetailsDraw $lv
    Connect-WheelScroll $lv
    $lv
}

# ---------------------------------------------------------------------
#  Mouse wheel: the section lists and headings pass the wheel on to the
#  main scrolling area, so it scrolls wherever the pointer is.
# ---------------------------------------------------------------------
function Scroll-Main([int]$delta) {
    $step = [int]($RowHeight * 3)                                    # about three rows per notch
    $y = [Math]::Abs($mainFlow.AutoScrollPosition.Y) - [int]([Math]::Round($delta / 120.0) * $step)
    $max = [Math]::Max(0, $mainFlow.DisplayRectangle.Height - $mainFlow.ClientSize.Height)
    $y = [Math]::Max(0, [Math]::Min($y, $max))
    $mainFlow.AutoScrollPosition = New-Object System.Drawing.Point(0, $y)
}

# Passes the mouse wheel from a list or heading on to the scrolling Tasks page
function Connect-WheelScroll($ctrl) {
    $ctrl.Add_MouseWheel({
        Scroll-Main $_.Delta
        if ($_ -is [System.Windows.Forms.HandledMouseEventArgs]) { $_.Handled = $true }
    })
}

# ---------------------------------------------------------------------
#  Size each section list to its real row height (it can differ from the
#  estimate with display scaling), so the last task isn't cut off.
# ---------------------------------------------------------------------
$script:MeasuredRowHeight = 0
# Sizes each section list to its real row height so the last row is not cut off
function Fix-ListHeights {
    foreach ($l in $script:MainLists) {
        if (-not $l.Items.Count) { continue }
        try {
            if ($l.IsHandleCreated -and $l.Visible) {
                $first = $l.GetItemRect(0)
                if ($first.Height -gt 0) { $script:MeasuredRowHeight = $first.Height }
                $last = $l.GetItemRect($l.Items.Count - 1)
                $l.Height = $last.Bottom + 4
                continue
            }
        } catch { }
        $rh = [Math]::Max($RowHeight, $script:MeasuredRowHeight)
        $l.Height = $l.Items.Count * $rh + 4
    }
}

# True if a section/group is collapsed (Completed is collapsed by default)
function Test-GroupCollapsed([string]$k) {
    if ($script:Collapsed.ContainsKey($k)) { [bool]$script:Collapsed[$k] } else { $k -eq 'Completed' }
}

# Which tasks show on the Tasks tab: open ones, plus completed and/or snoozed ones when those boxes are ticked
function Test-ShownOnTasksTab($t) {
    if (-not (Test-Match $t)) { return $false }
    if ($t.IsComment) { return [bool]$showComments.Checked }
    if ($t.Missed) {                                                   # missed repeats show with completed ones
        if (Test-FinishedBeforeView $t 'Missed' 'MissedDate') { return $false }
        return [bool]$showDone.Checked
    }
    if (Test-FinishedBeforeView $t) { return $false }                  # finished in an earlier week
    if ($t.Done) { return [bool]$showDone.Checked }
    if (Test-Snoozed $t) { return [bool]$showSnoozed.Checked }
    $true
}

# The groups shown on the Tasks page (sections, or due-date buckets) with their tasks and counts
function Get-Groups {
    $shown  = @($script:Tasks | Where-Object { Test-ShownOnTasksTab $_ })
    $groups = @()
    if ($script:GroupBy -eq 'Due date') {
        $notDone = @($shown | Where-Object { -not $_.Done -and -not $_.IsComment -and -not $_.Missed })
        foreach ($b in 'Overdue', 'Today', 'Next 7 days', 'Later', 'No due date') {
            $items = @($notDone | Where-Object { (Get-DueBucket $_) -eq $b })
            $groups += @{ Key = "D:$b"; Name = $b; Section = $null; Items = $items; Total = $items.Count; Depth = 0; HasChildren = $false; Hidden = $false }
        }
        $notes = @($shown | Where-Object { $_.IsComment })
        if ($notes.Count) {
            $groups += @{ Key = 'D:Comments'; Name = 'Comments'; Section = $null; Items = $notes; Total = $notes.Count; Depth = 0; HasChildren = $false; Hidden = $false }
        }
        $done = @($shown | Where-Object { $_.Done -or $_.Missed })    # no sections in this view, so completed get their own group
        if ($showDone.Checked) {
            $groups += @{ Key = 'Completed'; Name = 'Completed'; Section = $null; Items = $done; Total = $done.Count; Depth = 0; HasChildren = $false; Hidden = $false }
        }
    } else {
        # Completed and snoozed tasks (when shown) stay in their own section.
        # The count on each heading is open work only: active + snoozed (completed never counts).
        $openWork = @($script:Tasks | Where-Object { -not $_.Done -and -not $_.IsComment -and -not $_.Missed -and (Test-Match $_) })
        foreach ($s in $script:Sections) {
            $block = @(Get-SectionBlock $s)
            $groups += @{
                Key         = "S:$s"
                Name        = Get-SectionLeaf $s
                Section     = $s
                Items       = @($shown | Where-Object { $_.Section -eq $s })
                Total       = @($openWork | Where-Object { $block -contains $_.Section }).Count   # active + snoozed, incl. subsections
                Visible     = @($shown | Where-Object { $block -contains $_.Section }).Count     # what's on screen, for auto-collapse
                Depth       = Get-SectionDepth $s
                HasChildren = Test-HasSubsections $s
                Hidden      = Test-AncestorCollapsed $s
            }
        }
    }
    $groups
}

# Sets widths of section headings and lists on the Tasks page
function Resize-Main {
    $w = [Math]::Max(400, $mainFlow.Width - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 10)
    $cols = @(Get-ColumnSpec $script:GroupBy)
    $colHeader.Width = $w
    Set-ColumnWidths $colHeader $cols $w
    foreach ($c in $mainFlow.Controls) {
        $cw = $w - ($c.Margin.Left - 3)                       # subsections are indented via their left margin
        $c.Width = $cw
        if ($c -is [System.Windows.Forms.ListView]) { Set-ColumnWidths $c $cols $cw }
    }
}

# Rebuilds the Tasks page: one heading + list per section/group
function Refresh-Main {
    $pos  = $mainFlow.AutoScrollPosition
    $mode = $script:GroupBy
    $cols = @(Get-ColumnSpec $mode)

    $mainFlow.SuspendLayout()
    foreach ($c in @($mainFlow.Controls)) { $c.Dispose() }
    $mainFlow.Controls.Clear()
    $script:MainLists.Clear()

    $colHeader.Columns.Clear()
    Add-Columns $colHeader $cols

    $autoClosed = @{}                                          # empty sections, collapsed automatically
    foreach ($g in @(Get-Groups)) {
        if ($g.Hidden) { continue }                            # a parent section is collapsed
        if ($g.Section) {                                      # ...or a parent is empty and auto-collapsed
            $p = Get-SectionParent $g.Section; $skip = $false
            while ($p) { if ($autoClosed[$p]) { $skip = $true; break }; $p = Get-SectionParent $p }
            if ($skip) { continue }
        }
        $count = @($g.Items).Count
        if ($mode -eq 'Due date' -and $count -eq 0) { continue }

        # Sections with nothing in them (including their subsections) collapse on their own.
        # Clicking one opens it until the app is closed.
        $isEmpty = [bool]$g.Section -and $g.Visible -eq 0
        if ($isEmpty) {
            $collapsed = -not $script:OpenEmpty.ContainsKey($g.Key)
            if ($collapsed) { $autoClosed[$g.Section] = $true }
        } else {
            $collapsed = if ($script:Collapsed.ContainsKey($g.Key)) { [bool]$script:Collapsed[$g.Key] } else { $g.Key -eq 'Completed' }
        }
        $left = 3 + 22 * $g.Depth

        $body = $null
        if ($count -gt 0) {
            $body = New-SectionList $cols
            $body.BeginUpdate()
            $open = @(Sort-Tasks @($g.Items | Where-Object { -not $_.Done -and -not $_.IsComment -and -not $_.Missed }))
            $open += @($g.Items | Where-Object { $_.IsComment } | Sort-Object { [string]$_.Created }, { [string]$_.Title })   # comments under the open tasks
            $done = @(Sort-Tasks @($g.Items | Where-Object { $_.Done -or $_.Missed }))   # completed (and missed) at the bottom
            foreach ($t in $open + $done) { if ($t) { [void]$body.Items.Add((New-TaskRow $t $mode)) } }
            $body.EndUpdate()
            $body.Height = $count * [Math]::Max($RowHeight, $script:MeasuredRowHeight) + 4
            [void]$script:MainLists.Add($body)
        } elseif (-not $g.HasChildren) {
            $body = New-Object System.Windows.Forms.Label
            $body.Text = '      Nothing here yet. Add a task to this section, or use the arrows to move one in.'
            $body.ForeColor = [System.Drawing.SystemColors]::GrayText; $body.Height = $RowHeight
            $body.TextAlign = 'MiddleLeft'
            Connect-WheelScroll $body
        }
        if ($body) { $body.Margin = "$left,0,3,0"; $body.Visible = -not $collapsed }

        $hdr = New-Object System.Windows.Forms.Button
        $hdr.FlatStyle = 'Flat'; $hdr.FlatAppearance.BorderSize = 0; $hdr.UseVisualStyleBackColor = $false
        $hdr.BackColor = if ($g.Depth) { $subBack } else { $secBack }
        $hdr.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
        $hdr.ForeColor = if ($g.Name -eq 'Overdue') { [System.Drawing.Color]::Firebrick }
                         elseif ($isEmpty) { [System.Drawing.Color]::FromArgb(130, 140, 155) }
                         else { $secText }
        $hdr.Padding = '8,0,0,0'
        $hdr.Font = $boldFont; $hdr.TextAlign = 'MiddleLeft'
        $hdr.Height = if ($g.Depth) { $RowHeight + 4 } else { $RowHeight + 8 }
        $top = if ($g.Depth) { 4 } else { 10 }
        $hdr.Margin = "$left,$top,3,0"; $hdr.Cursor = [System.Windows.Forms.Cursors]::Hand; $hdr.TabStop = $false
        $hdr.Text = Format-Header $g.Name $g.Total $collapsed
        $hdr.Tag  = @{ Key = $g.Key; Section = $g.Section; IsEmpty = $isEmpty; Depth = $g.Depth }
        $hdr.Add_Paint({                                             # blue accent bar on the left of each heading
            $c = if ($this.Tag.IsEmpty) { $emptyAccent } elseif ($this.Tag.Depth) { $subAccent } else { $secAccent }
            $br = New-Object System.Drawing.SolidBrush($c)
            $_.Graphics.FillRectangle($br, 0, 0, 3, $this.Height); $br.Dispose()
        })
        if ($g.Section) {
            $hdr.ContextMenuStrip = $sectionMenu
            $headerTip.SetToolTip($hdr, 'Click to collapse or expand. Right-click to rename, add a subsection, reorder or delete.')
        }
        Connect-WheelScroll $hdr
        $hdr.Add_Click({
            $k = $this.Tag.Key
            if ($this.Tag.IsEmpty) {
                if ($script:OpenEmpty.ContainsKey($k)) { $script:OpenEmpty.Remove($k) } else { $script:OpenEmpty[$k] = $true }
            } else {
                $script:Collapsed[$k] = -not (Test-GroupCollapsed $k)
                Save-Data
            }
            Request-Refresh
        })

        $mainFlow.Controls.Add($hdr)
        if ($body) { $mainFlow.Controls.Add($body) }
    }

    Resize-Main
    $mainFlow.ResumeLayout()
    Fix-ListHeights
    $mainFlow.PerformLayout()
    $mainFlow.AutoScrollPosition = New-Object System.Drawing.Point([Math]::Abs($pos.X), [Math]::Abs($pos.Y))

    # Keep moved tasks selected so you can keep pressing the arrows / Ctrl+Up / Ctrl+Down
    if ($script:Reselect) {
        foreach ($l in $script:MainLists) {
            foreach ($it in $l.Items) {
                if ($script:Reselect -contains $it.Tag.Id) {
                    $it.Selected = $true; $it.Focused = $true
                    $l.Focus(); $mainFlow.ScrollControlIntoView($l)
                }
            }
        }
        $script:Reselect = $null
    }
}

# Sets column widths on the Snoozed page
function Resize-Snoozed { Set-ColumnWidths $snoozeList $SnoozeCols ($snoozeList.ClientSize.Width) }

# Rebuilds the Snoozed page
function Refresh-Snoozed {
    $snoozeList.BeginUpdate()
    $snoozeList.Items.Clear()
    $items = @($script:Tasks | Where-Object { (Test-Snoozed $_) -and (Test-Match $_) } | Sort-Object { [datetime]$_.SnoozeUntil })
    foreach ($t in $items) { [void]$snoozeList.Items.Add((New-TaskRow $t 'Snoozed')) }
    $snoozeList.EndUpdate()
    Resize-Snoozed
}

# Updates the status bar, page titles and sidebar counts
function Update-Status {
    $open    = @($script:Tasks | Where-Object { -not $_.Done -and -not $_.IsComment -and -not $_.Missed -and -not (Test-Snoozed $_) })
    $overdue = @($open | Where-Object { (Get-TaskStatus $_) -eq 'Overdue' }).Count
    $snoozed = @($script:Tasks | Where-Object { Test-Snoozed $_ }).Count
    $openWork = $open.Count + $snoozed                                # active + snoozed; completed doesn't count
    $mainTab.Text   = "Tasks ($openWork)"
    $snoozeTab.Text = "Snoozed ($snoozed)"
    $activeProjects = @($script:Projects | Where-Object { (Get-ProjectState $_) -eq 'Active' }).Count
    $projTab.Text   = "Projects ($activeProjects)"
    $openQuestions = @($script:Questions | Where-Object { -not $_.Answered }).Count
    $questionTab.Text = "Questions ($openQuestions)"
    $script:NavCount['Tasks'] = $openWork; $script:NavCount['Snoozed'] = $snoozed; $script:NavCount['Projects'] = $activeProjects
    $script:NavCount['Questions'] = $openQuestions
    $leaveDays = Get-LeaveDays $script:Leave
    $script:NavCount['On Leave'] = if ($leaveDays) { Format-LeaveDays $leaveDays -Short } else { $null }
    Update-Nav
    $statusLabel.Text = "$($open.Count) open  |  $overdue overdue  |  $snoozed snoozed  |  $DataFile"
}

# =====================================================================
#  Projects
# =====================================================================
function Get-Project($id) {
    if (-not $id) { return $null }
    $p = @($script:Projects | Where-Object { $_.Id -eq $id })[0]
    if ($p) { return $p }
    # Not in the week on screen: use the latest week that has it
    foreach ($k in @($script:Weeks.Keys | Sort-Object -Descending)) {
        $p = @($script:Weeks[$k].Projects | Where-Object { $_.Id -eq $id })[0]
        if ($p) { return $p }
    }
    $null
}

# A project's tasks across all weeks up to the one on screen (latest copy of each), so finished work still counts
function Get-ProjectTasks($p) { @(Get-TaskPool $script:ViewWeek | Where-Object { $_.ProjectId -eq $p.Id }) }

# How a project is shown: Completed if you marked it so, or if it has tasks and every one is done.
# (Adding a new open task, or un-ticking one, brings it back to its own status.)
function Get-ProjectState($p) {
    if ($p.Status -eq 'Completed') { return 'Completed' }
    $tasks = @(Get-ProjectTasks $p)
    if ($tasks.Count -and -not @($tasks | Where-Object { -not $_.Done -and -not $_.Missed }).Count) { return 'Completed' }
    [string]$p.Status
}

# The project selected on the Projects page
function Get-SelectedProject {
    if ($projList.SelectedItems.Count) { $projList.SelectedItems[0].Tag } else { $null }
}

# Refills the Project dropdown in the top bar (completed projects left out)
function Refresh-ProjectCombo {
    $currentId = if ($projectBox.SelectedIndex -gt 0) { $script:ProjectComboIds[$projectBox.SelectedIndex] } else { $null }
    $projectBox.Items.Clear()
    $ids = @($null)
    [void]$projectBox.Items.Add('(No project)')
    foreach ($p in @($script:Projects | Where-Object { $_.Status -ne 'Completed' } | Sort-Object Name)) {
        [void]$projectBox.Items.Add([string]$p.Name); $ids += $p.Id
    }
    $script:ProjectComboIds = $ids
    $i = [array]::IndexOf($ids, $currentId)
    $projectBox.SelectedIndex = if ($currentId -and $i -gt 0) { $i } else { 0 }
}

# Sets column widths on the Projects page
function Resize-Projects {
    Set-ColumnWidths $projList $ProjCols ($projList.ClientSize.Width)
    Set-ColumnWidths $projTaskList $ProjTaskCols ($projTaskList.ClientSize.Width)
}

# Rebuilds the project list with progress and next due task
function Refresh-Projects {
    $sel   = Get-SelectedProject
    $selId = if ($script:SelectProjectId) { $script:SelectProjectId } elseif ($sel) { $sel.Id } else { $null }
    $script:SelectProjectId = $null
    $order = @{ 'Active' = 0; 'On hold' = 1; 'Completed' = 2 }
    $today = (Get-Date).Date

    $projList.BeginUpdate()
    $projList.Items.Clear()
    $shown = @($script:Projects | Where-Object { $showDoneProj.Checked -or (Get-ProjectState $_) -ne 'Completed' } |
        Sort-Object @{ Expression = { $order[(Get-ProjectState $_)] } },
                    @{ Expression = { if ($_.Due) { [datetime]$_.Due } else { [datetime]::MaxValue } } },
                    @{ Expression = { [string]$_.Name } })
    foreach ($p in $shown) {
        $tasks = @(Get-ProjectTasks $p | Where-Object { -not $_.Missed })     # missed repeats don't count
        $total = $tasks.Count
        $done  = @($tasks | Where-Object { $_.Done }).Count
        $progress = if ($total) { "$done of $total done  ($([int](100 * $done / $total))%)" } else { 'No tasks yet' }
        $next = @($tasks | Where-Object { -not $_.Done -and $_.Due } | Sort-Object { [datetime]$_.Due })[0]
        $nextText = if ($next) { ([datetime]$next.Due).ToString('ddd M/d') + '   ' + $next.Title } else { '' }
        $dueText  = if ($p.Due) { ([datetime]$p.Due).ToString('ddd M/d/yyyy') } else { '' }

        $state = Get-ProjectState $p
        $statusText = $state

        $item = New-Object System.Windows.Forms.ListViewItem([string]$p.Name)
        foreach ($c in @($statusText, $progress, $dueText, $nextText)) { [void]$item.SubItems.Add([string]$c) }
        $item.Tag = $p
        $item.ToolTipText = Get-NotePreview $p
        if ($state -eq 'Completed') { $item.ForeColor = [System.Drawing.Color]::Gray; $item.Font = $strikeFont }
        elseif ($state -eq 'On hold') { $item.ForeColor = [System.Drawing.Color]::DimGray }
        elseif ($p.Due -and [datetime]$p.Due -lt $today) { $item.ForeColor = [System.Drawing.Color]::Firebrick }
        else { $item.Font = $boldFont }
        [void]$projList.Items.Add($item)
        if ($selId -and $p.Id -eq $selId) { $item.Selected = $true; $item.Focused = $true }
    }
    $projList.EndUpdate()
    if ($projList.SelectedItems.Count) { $projList.SelectedItems[0].EnsureVisible() }
    Refresh-ProjectTasks
}

# Lists the tasks of the selected project
function Refresh-ProjectTasks {
    $p = Get-SelectedProject
    $projTaskList.BeginUpdate()
    $projTaskList.Items.Clear()
    if ($p) {
        $tasks = @(Get-ProjectTasks $p | Where-Object { Test-Match $_ })
        $projTaskLbl.Text = "  Tasks in '$($p.Name)'   (add one with 'Add task to project', or right-click any task > Project)"
        $open = @(Sort-Tasks @($tasks | Where-Object { -not $_.Done }))
        $done = @(Sort-Tasks @($tasks | Where-Object { $_.Done }))
        foreach ($t in $open + $done) { if ($t) { [void]$projTaskList.Items.Add((New-TaskRow $t 'Project')) } }
    } elseif ($script:Projects.Count) {
        $projTaskLbl.Text = '  Select a project to see its tasks.'
    } else {
        $projTaskLbl.Text = "  No projects yet. Click 'New project...' to create one."
    }
    $projTaskList.EndUpdate()
    Resize-Projects
}

# The New/Edit project window
function Show-ProjectDialog($p) {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = if ($p) { 'Edit project' } else { 'New project' }
    $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.ClientSize = New-Object System.Drawing.Size(400, 340)

    function Add-DlgLabel($text, $x, $y) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text; $l.AutoSize = $true; $l.Location = New-Object System.Drawing.Point($x, $y)
        $dlg.Controls.Add($l)
    }
    Add-DlgLabel 'Name' 12 10
    $name = New-Object System.Windows.Forms.TextBox
    $name.Location = New-Object System.Drawing.Point(12, 30); $name.Width = 376

    Add-DlgLabel 'Status' 12 62
    $status = New-Object System.Windows.Forms.ComboBox
    $status.DropDownStyle = 'DropDownList'; $status.Location = New-Object System.Drawing.Point(12, 82); $status.Width = 160
    [void]$status.Items.AddRange(@('Active', 'On hold', 'Completed'))

    Add-DlgLabel 'Due date (optional)' 200 62
    $due = New-Object System.Windows.Forms.DateTimePicker
    $due.Format = 'Short'; $due.ShowCheckBox = $true; $due.Location = New-Object System.Drawing.Point(200, 82); $due.Width = 188

    Add-DlgLabel 'Notes' 12 114
    $notes = New-Object System.Windows.Forms.TextBox
    $notes.Multiline = $true; $notes.AcceptsReturn = $true; $notes.ScrollBars = 'Vertical'
    $notes.Location = New-Object System.Drawing.Point(12, 134); $notes.Size = New-Object System.Drawing.Size(376, 160)

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'OK'; $ok.Location = New-Object System.Drawing.Point(232, 304); $ok.Width = 75
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'; $cancel.DialogResult = 'Cancel'; $cancel.Location = New-Object System.Drawing.Point(313, 304); $cancel.Width = 75
    $ok.Add_Click({
        if (-not $name.Text.Trim()) {
            [void][System.Windows.Forms.MessageBox]::Show('Give the project a name.', 'Project')
            $name.Focus(); return
        }
        $dlg.DialogResult = 'OK'
    })
    $dlg.Controls.AddRange(@($name, $status, $due, $notes, $ok, $cancel))
    $dlg.CancelButton = $cancel

    if ($p) {
        $name.Text = [string]$p.Name; $status.SelectedItem = [string]$p.Status; $notes.Text = [string]$p.Notes
        if ($p.Due) { $due.Value = [datetime]$p.Due; $due.Checked = $true } else { $due.Checked = $false }
    } else {
        $status.SelectedIndex = 0; $due.Checked = $false
    }
    if ($status.SelectedIndex -lt 0) { $status.SelectedIndex = 0 }

    $result = $null
    if ($dlg.ShowDialog($form) -eq 'OK') {
        $result = @{
            Name   = $name.Text.Trim()
            Status = [string]$status.SelectedItem
            Due    = $(if ($due.Checked) { $due.Value.ToString('yyyy-MM-dd') } else { $null })
            Notes  = $notes.Text
        }
    }
    $dlg.Dispose()
    $result
}

# Creates a project from the project window
function New-Project {
    $r = Show-ProjectDialog $null
    if (-not $r) { return }
    $p = [pscustomobject]@{
        Id = [guid]::NewGuid().ToString(); Name = $r.Name; Status = $r.Status; Due = $r.Due
        Notes = $r.Notes; Created = (Get-Date).ToString('yyyy-MM-dd')
    }
    [void]$script:Projects.Add($p)
    if ($p.Status -eq 'Completed') { $showDoneProj.Checked = $true }
    $script:SelectProjectId = $p.Id
    Save-Data; Refresh-ProjectCombo; Request-Refresh
}

# Edits the selected project
function Edit-Project {
    $p = Get-SelectedProject
    if (-not $p) { $statusLabel.Text = 'Select a project first.'; return }
    $r = Show-ProjectDialog $p
    if (-not $r) { return }
    $p.Name = $r.Name; $p.Status = $r.Status; $p.Due = $r.Due; $p.Notes = $r.Notes
    if ($p.Status -eq 'Completed') { $showDoneProj.Checked = $true }
    $script:SelectProjectId = $p.Id
    Save-Data; Refresh-ProjectCombo; Request-Refresh
}

# Deletes the selected project (its tasks are kept, just unlinked)
function Remove-Project {
    $p = Get-SelectedProject
    if (-not $p) { $statusLabel.Text = 'Select a project first.'; return }
    $count = @(Get-ProjectTasks $p).Count
    $msg = "Delete project '$($p.Name)'?"
    if ($count) { $msg += "`n`nIts $count task(s) will be kept, just no longer linked to a project." }
    if ([System.Windows.Forms.MessageBox]::Show($msg, 'Delete project', 'YesNo', 'Question') -ne 'Yes') { return }
    foreach ($t in $script:Tasks) { if ($t.ProjectId -eq $p.Id) { $t.ProjectId = $null } }
    for ($i = $script:Projects.Count - 1; $i -ge 0; $i--) { if ($script:Projects[$i].Id -eq $p.Id) { $script:Projects.RemoveAt($i) } }
    Save-Data; Refresh-ProjectCombo; Request-Refresh
}

# Points the top bar at the selected project so the next task added goes into it
function Add-TaskToSelectedProject {
    $p = Get-SelectedProject
    if (-not $p) { $statusLabel.Text = 'Select a project first.'; return }
    if ($p.Status -eq 'Completed') { $statusLabel.Text = 'That project is completed. Set it back to Active to add tasks.'; return }
    $i = [array]::IndexOf($script:ProjectComboIds, $p.Id)
    if ($i -gt 0) { $projectBox.SelectedIndex = $i }
    $tabs.SelectedTab = $mainTab                                       # the add bar lives on the Tasks page
    $titleBox.Focus()
    $statusLabel.Text = "Type the task and press Enter. It will be added to '$($p.Name)'."
}

# =====================================================================
#  Reports
# =====================================================================
function Get-ReportRange([string]$period) {
    $today = (Get-Date).Date
    switch ($period) {
        'Today'      { $s = $today; $e = $today }
        'This week'  {
            $first = [int](Get-Culture).DateTimeFormat.FirstDayOfWeek          # Sunday in the US, Monday in many other places
            $s = $today.AddDays(-((([int]$today.DayOfWeek) - $first + 7) % 7)); $e = $s.AddDays(6)
        }
        'Last week'  {
            $first = [int](Get-Culture).DateTimeFormat.FirstDayOfWeek
            $s = $today.AddDays(-((([int]$today.DayOfWeek) - $first + 7) % 7) - 7); $e = $s.AddDays(6)
        }
        'This month' { $s = New-Object DateTime($today.Year, $today.Month, 1); $e = $s.AddMonths(1).AddDays(-1) }
        'Last month' { $s = (New-Object DateTime($today.Year, $today.Month, 1)).AddMonths(-1); $e = $s.AddMonths(1).AddDays(-1) }
        default      { $s = New-Object DateTime($today.Year, 1, 1); $e = New-Object DateTime($today.Year, 12, 31) }
    }
    @{ Name = $period; Start = $s; End = $e }
}

# True if a date falls inside a report period
function Test-InRange($value, $r) {
    if (-not $value) { return $false }
    $d = ([datetime]$value).Date
    ($d -ge $r.Start) -and ($d -le $r.End)
}

# Completed = finished during the period. Open = not done, and added or due during the period, or overdue.
function Get-Report {
    $r = Get-ReportRange ([string]$periodBox.SelectedItem)
    $today = (Get-Date).Date
    $pool = Get-TaskPool                                               # every week (latest copy of each task)
    $completed = @($pool | Where-Object { $_.Done -and -not $_.IsComment -and (Test-InRange $_.DoneDate $r) -and (Test-Match $_) } |
                   Sort-Object @{ Expression = { [datetime]$_.DoneDate }; Descending = $true }, @{ Expression = { [string]$_.Title } })
    $open = @()
    if (-not $onlyDone.Checked) {
        $showSnz = [bool]$repShowSnoozed.Checked
        $snoozedThen = if ($showSnz) { Get-SnoozedDuringIds $r } else { @{} }
        $open = @(Sort-Tasks @($pool | Where-Object {
            $isSnz = Test-Snoozed $_
            -not $_.Done -and -not $_.IsComment -and -not $_.Missed -and (Test-Match $_) -and
            ($showSnz -or -not $isSnz) -and (
                (Test-InRange $_.Created $r) -or (Test-InRange $_.Due $r) -or ($_.Due -and [datetime]$_.Due -lt $today) -or
                # still snoozed (however long ago): shown in any period from when it was added onwards
                ($showSnz -and $isSnz -and -not $_.AutoSnooze -and (-not $_.Created -or ([datetime]$_.Created).Date -le $r.End)) -or
                # snoozed during the period (seen in that week's own copy), even if it came back or was snoozed again since
                $snoozedThen.ContainsKey([string]$_.Id))
        }))
    }
    # Questions: answered during the period, plus (unless "Only show completed") those still open
    $qPool = Get-QuestionPool
    $qAnswered = @($qPool | Where-Object { $_.Answered -and (Test-InRange $_.AnsweredDate $r) -and (Test-Match $_) } |
                   Sort-Object { [string]$_.AnsweredDate } -Descending)
    $qOpen = @()
    if (-not $onlyDone.Checked) {
        $qOpen = @($qPool | Where-Object { -not $_.Answered -and (Test-Match $_) -and (-not $_.Created -or ([datetime]$_.Created).Date -le $r.End) } |
                   Sort-Object { [string]$_.Created })
    }
    $comments = if ($repShowComments.Checked) { @(Get-ReportComments $r) } else { @() }
    @{ Range = $r; Completed = $completed; Open = $open; Comments = $comments; QAnswered = $qAnswered; QOpen = $qOpen; Leave = @(Get-LeaveForRange $r) }
}

# Comments in the weeks the period touches (latest copy of each), so a comment deleted later doesn't come back
function Get-ReportComments($r) {
    $latest = [ordered]@{}
    foreach ($k in @($script:Weeks.Keys | Sort-Object)) {
        $ws = [datetime]$k
        if ($ws -gt $r.End -or $ws.AddDays(6) -lt $r.Start) { continue }
        foreach ($t in $script:Weeks[$k].Tasks) { if ($t.IsComment -and -not $script:Deleted.ContainsKey([string]$t.Id) -and (Test-Match $t)) { $latest[[string]$t.Id] = $t } }
    }
    @($latest.Values | Sort-Object { [string]$_.Created }, { [string]$_.Title })
}

# Tasks that were snoozed at some point during a report period: each week keeps its own copy of a
# task, so a week that overlaps the period still shows the snooze it had then.
function Get-SnoozedDuringIds($r) {
    $ids = @{}
    foreach ($k in @($script:Weeks.Keys)) {
        $ws = [datetime]$k
        if ($ws -gt $r.End -or $ws.AddDays(6) -lt $r.Start) { continue }
        foreach ($t in $script:Weeks[$k].Tasks) {
            if ($t.SnoozeUntil -and -not $t.AutoSnooze -and -not $t.IsComment -and -not $t.Done) {
                try { if (([datetime]$t.SnoozeUntil) -ge $r.Start) { $ids[[string]$t.Id] = $true } } catch { }
            }
        }
    }
    $ids
}

# Total leave days in a report (AM/PM count as half a day)
function Get-ReportLeaveDays($rep) {
    $n = 0.0
    foreach ($e in @($rep.Leave)) { if ($e.Part -eq 'All day') { $n += 1 } elseif ($e.Part -in 'AM', 'PM') { $n += 0.5 } }
    $n
}

# "Answered <date>" or "Open"
function Get-QuestionStatusText($q) {
    if ($q.Answered) { 'Answered ' + $(if ($q.AnsweredDate) { ([datetime]$q.AnsweredDate).ToString('ddd M/d') } else { '' }) } else { 'Open' }
}

# "N answered, M open" for the report
function Get-QuestionCountText($rep) {
    if ($onlyDone.Checked) { "$($rep.QAnswered.Count) answered" } else { "$($rep.QAnswered.Count) answered, $($rep.QOpen.Count) open" }
}

# Status text for a task in reports (completed date, snoozed until, upcoming, overdue...)
function Get-ReportStatus($t) {
    if ($t.IsComment) { return 'Comment' }
    if ($t.Transferred) { return Get-TransferText $t -WithDate }
    if ($t.Done) { return 'Completed ' + $(if ($t.DoneDate) { ([datetime]$t.DoneDate).ToString('ddd M/d') } else { '' }) }
    if ((Test-Snoozed $t) -and $t.AutoSnooze) { return 'Upcoming: ' + ([datetime]$t.SnoozeUntil).ToString('ddd M/d') }
    if (Test-Snoozed $t) {                                             # e.g. "Snoozed until Mon 12/14 6 AM"
        $u = [datetime]$t.SnoozeUntil
        $time = if ($u.Minute) { $u.ToString('h:mm tt') } else { $u.ToString('h tt') }
        return 'Snoozed until ' + $u.ToString('ddd M/d') + ' ' + $time
    }
    Get-TaskStatus $t
}

# One task as report fields (used on screen, in the copied report and in CSV)
function Get-ReportRow($t) {
    $proj = Get-Project $t.ProjectId
    [pscustomobject][ordered]@{
        Task     = [string]$t.Title
        Project  = $(if ($proj) { [string]$proj.Name } else { '' })
        Section  = [string]$t.Section
        Priority = [string]$t.Priority
        Due      = $(if ($t.Due) { ([datetime]$t.Due).ToString('ddd M/d/yyyy') } else { '' })
        Status   = Get-ReportStatus $t
        Added    = $(if ($t.Created) { ([datetime]$t.Created).ToString('M/d/yyyy') } else { '' })
        Repeats  = $(if ($t.PSObject.Properties.Name -contains 'Repeat' -and $t.Repeat) { [string]$t.Repeat } else { '' })
        Details  = Get-ReportDetails $t
    }
}

# Report details setting: None, Partial (default) or Full
function Get-ReportDetailsMode {
    switch ([string]$reportDetailsBox.SelectedItem) { "Don't show" { 'None' } 'Full' { 'Full' } default { 'Partial' } }
}

# The details text for reports, following the Details setting (none / partial / full)
function Get-ReportDetails($t) {
    switch (Get-ReportDetailsMode) {
        'None'  { '' }
        'Full'  { ([string]$t.Notes).Trim() }
        default {
            $s = Get-InlineDetails $t
            if ($s.Length -gt 120) { $s.Substring(0, 117).TrimEnd() + '...' } else { $s }
        }
    }
}

# Breaks text into lines of at most $max characters, at spaces where possible
function Split-WrapText([string]$text, [int]$max) {
    foreach ($para in ($text -split "`r?`n")) {
        $line = ''
        foreach ($word in ($para -split ' ')) {
            while ($word.Length -gt $max) {                             # very long words
                if ($line) { $line; $line = '' }
                $word.Substring(0, $max); $word = $word.Substring($max)
            }
            if (-not $line) { $line = $word }
            elseif (($line.Length + 1 + $word.Length) -le $max) { $line += ' ' + $word }
            else { $line; $line = $word }
        }
        $line
    }
}

# "N completed, M open" for a report heading
function Get-CountText($done, $open) {
    if ($onlyDone.Checked) { "$done completed" } else { "$done completed, $open open" }
}

# True if reports are grouped by section (the default)
function Test-BySection { [string]$reportGroupBox.SelectedItem -eq 'Sections' }

# The groups shown in the report list: one per section/subsection (default), or Completed / Open
function Get-ReportGroups($rep) {
    $groups = @()
    if (Test-BySection) {
        $all = @($rep.Completed) + @($rep.Open) + @($rep.Comments)
        $known = @{}
        foreach ($s in $script:Sections) {
            $known[$s] = $true
            $done = @($rep.Completed | Where-Object { $_.Section -eq $s })
            $open = @($rep.Open | Where-Object { $_.Section -eq $s })
            $notes = @($rep.Comments | Where-Object { $_.Section -eq $s })    # comments sit in their section, after the tasks
            if (-not ($done.Count + $open.Count + $notes.Count)) { continue }
            $groups += @{ Title = "$($s.ToUpper())      ($(Get-CountText $done.Count $open.Count))"; Tasks = @($done + $open + $notes) }
        }
        $other = @($all | Where-Object { -not $known.ContainsKey([string]$_.Section) })
        if ($other.Count) { $groups += @{ Title = "Other ($($other.Count))"; Tasks = $other } }
    } else {
        $groups += @{ Title = "Completed ($($rep.Completed.Count))"; Tasks = @($rep.Completed) }
        if (-not $onlyDone.Checked) { $groups += @{ Title = "Open ($($rep.Open.Count))"; Tasks = @($rep.Open) } }
        if (@($rep.Comments).Count) { $groups += @{ Title = "Comments ($(@($rep.Comments).Count))"; Tasks = @($rep.Comments) } }
    }
    $groups
}

# Rebuilds the Reports page
function Refresh-Report {
    $rep = Get-Report
    $r = $rep.Range
    $today = (Get-Date).Date
    $overdue = @($rep.Open | Where-Object { $_.Due -and [datetime]$_.Due -lt $today }).Count
    $rangeText = if ($r.Start -eq $r.End) { $r.Start.ToString('dddd M/d/yyyy') } else { $r.Start.ToString('ddd M/d/yyyy') + '  to  ' + $r.End.ToString('ddd M/d/yyyy') }
    $counts = "$($rep.Completed.Count) completed"
    if (-not $onlyDone.Checked) { $counts += "   |   $($rep.Open.Count) open ($overdue overdue)" }
    $note = if ($onlyDone.Checked) { 'Showing tasks completed in this period.' } else { 'Open = not done yet, and added or due in this period, overdue, or still snoozed.' }
    if (@($rep.QAnswered).Count + @($rep.QOpen).Count) { $counts += "   |   Questions: $(Get-QuestionCountText $rep)" }
    $leaveDays = Get-ReportLeaveDays $rep
    if ($leaveDays) { $counts = "On leave: $(Format-LeaveDays $leaveDays)   |   " + $counts }
    $reportSummary.Text = "$($r.Name):  $rangeText`n$counts`n$note"

    $reportList.BeginUpdate()
    $reportList.Items.Clear(); $reportList.Groups.Clear()

    # On leave: always the first section
    if (@($rep.Leave).Count) {
        $lg = New-Object System.Windows.Forms.ListViewGroup("ON LEAVE ($(Format-LeaveDays $leaveDays))")
        [void]$reportList.Groups.Add($lg)
        foreach ($e in $rep.Leave) {
            $item = New-Object System.Windows.Forms.ListViewItem($e.Date.ToString('dddd M/d'))
            foreach ($v in @('', '', '', '', $e.Part, '')) { [void]$item.SubItems.Add([string]$v) }
            $item.Tag = $e; $item.Group = $lg; $item.ToolTipText = $e.Notes
            $item.ForeColor = [System.Drawing.Color]::FromArgb(91, 33, 182)       # purple, so leave stands apart from tasks
            [void]$reportList.Items.Add($item)
        }
    }
    foreach ($g in @(Get-ReportGroups $rep)) {
        $lvg = New-Object System.Windows.Forms.ListViewGroup([string]$g.Title)
        [void]$reportList.Groups.Add($lvg)
        foreach ($t in $g.Tasks) {
            if (-not $t) { continue }
            $row = Get-ReportRow $t
            $item = New-Object System.Windows.Forms.ListViewItem((Get-RowTitle $t))
            foreach ($v in @($row.Project, $row.Section, $row.Priority, $row.Due, $row.Status, $row.Added)) { [void]$item.SubItems.Add([string]$v) }
            $item.Tag = $t; $item.Group = $lvg; $item.ToolTipText = Get-NotePreview $t
            $pb = Get-PriorityBack $t
            if (-not $pb.IsEmpty) { $item.BackColor = $pb; $item.Font = $boldFont }
            if ($t.Done) { $item.ForeColor = [System.Drawing.Color]::DimGray }
            elseif ($row.Status -eq 'Overdue') { $item.ForeColor = [System.Drawing.Color]::Firebrick }
            elseif ($row.Status -eq 'Due today') { $item.ForeColor = [System.Drawing.Color]::DarkOrange }
            if ($t.Repeat -and -not $t.Done) { $item.ForeColor = $repeatColor }        # repeating tasks: blue text
            if ($t.Priority -eq 'Critical' -and -not $t.Done) { $item.ForeColor = [System.Drawing.Color]::Black }
            if ($t.IsComment) { $item.ForeColor = $commentColor; $item.Font = $italicFont }   # comments: italic purple-grey
            [void]$reportList.Items.Add($item)

            # Full details: extra grey lines under the task, wrapped to the list width
            if ((Get-ReportDetailsMode) -eq 'Full' -and $row.Details) {
                $max = [Math]::Max(40, [int](($reportList.ClientSize.Width - 60) / 7))
                foreach ($line in @(Split-WrapText $row.Details $max)) {
                    $d = New-Object System.Windows.Forms.ListViewItem([string]$line)
                    $d.Name = 'detail'; $d.Group = $lvg
                    [void]$reportList.Items.Add($d)
                }
            }
        }
    }

    # Questions section, always at the end of the report
    $allQ = @($rep.QAnswered) + @($rep.QOpen)
    if ($allQ.Count) {
        $qg = New-Object System.Windows.Forms.ListViewGroup("Questions ($(Get-QuestionCountText $rep))")
        [void]$reportList.Groups.Add($qg)
        foreach ($q in $allQ) {
            if (-not $q) { continue }
            $item = New-Object System.Windows.Forms.ListViewItem([string]$q.Title)
            $askText = if ($q.Ask) { "Ask: $($q.Ask)" } else { '' }
            $asked = if ($q.Created) { ([datetime]$q.Created).ToString('M/d/yyyy') } else { '' }
            foreach ($v in @('', $askText, '', '', (Get-QuestionStatusText $q), $asked)) { [void]$item.SubItems.Add([string]$v) }
            $item.Tag = $q; $item.Group = $qg; $item.ToolTipText = Get-NotePreview $q
            if ($q.Answered) { $item.ForeColor = [System.Drawing.Color]::DimGray } else { $item.Font = $boldFont }
            [void]$reportList.Items.Add($item)
            $answer = Get-ReportDetails $q
            if ((Get-ReportDetailsMode) -eq 'Full' -and $answer) {
                $max = [Math]::Max(40, [int](($reportList.ClientSize.Width - 60) / 7))
                foreach ($line in @(Split-WrapText $answer $max)) {
                    $d = New-Object System.Windows.Forms.ListViewItem([string]$line)
                    $d.Name = 'detail'; $d.Group = $qg
                    [void]$reportList.Items.Add($d)
                }
            }
        }
    }

    if (-not $reportList.Items.Count) {
        $empty = New-Object System.Windows.Forms.ListViewItem('  No tasks in this period.')
        $empty.ForeColor = [System.Drawing.SystemColors]::GrayText
        [void]$reportList.Items.Add($empty)
    }
    $reportList.EndUpdate()
    Set-ColumnWidths $reportList $ReportCols ($reportList.ClientSize.Width)
}

# Check boxes for the copied report: same-width symbols so the lines line up in any font
$BoxChecked = [string][char]0x2611                                     # ballot box with check
$BoxEmpty   = [string][char]0x2610                                     # empty ballot box

# ---------------------------------------------------------------------
#  Copied report. The report is first turned into a simple list of
#  "blocks" (On leave, each section, Questions), then written out twice:
#    - as formatted HTML, for pasting into Outlook, Word or Teams
#    - as plain text with underlined headings, for pasting into Notepad
#  Copy report puts both on the clipboard; the app you paste into picks one.
# ---------------------------------------------------------------------

# Everything the copied report shows for one task, comment or question
function Get-ReportItemInfo($t) {
    if ($t.Kind -eq 'Question') {
        $status = Get-QuestionStatusText $t
        return @{
            Mark = $(if ($t.Answered) { $BoxChecked } else { $BoxEmpty }); Title = [string]$t.Title; Tag = ''
            Status = $status; StatusKind = $(if ($t.Answered) { 'done' } else { 'open' })
            Extra = $(if ($t.Ask) { "Ask: $($t.Ask)" } else { '' }); Details = (Get-ReportDetails $t)
            Priority = ''; IsComment = $false
        }
    }
    $row = Get-ReportRow $t
    if ($t.IsComment) {
        return @{ Mark = [string][char]0x2022; Title = $row.Task; Tag = ''; Status = ''; StatusKind = 'comment'
                  Extra = ''; Details = $row.Details; Priority = ''; IsComment = $true }
    }
    $kindOf = if ($t.Transferred) { 'transferred' } elseif ($t.Done) { 'done' } elseif ($row.Status -eq 'Overdue') { 'overdue' } elseif ($row.Status -eq 'Due today') { 'today' }
              elseif ($row.Status -like 'Snoozed*' -or $row.Status -like 'Upcoming*') { 'snoozed' } else { 'open' }
    $status = if ($t.Done) { $row.Status }
              elseif ($kindOf -in 'overdue', 'today') { "Due $($row.Due) - $($row.Status)" }
              elseif ($kindOf -eq 'snoozed') { $row.Status }
              elseif ($row.Due) { "Due $($row.Due)" } else { 'Open' }
    @{
        Mark = $(if ($t.Done) { $BoxChecked } else { $BoxEmpty }); Title = $row.Task
        Tag = $(if ($row.Repeats) { "($($row.Repeats))" } else { '' })
        Status = $status; StatusKind = $kindOf
        Extra = $(if ($row.Project) { "Project: $($row.Project)" } else { '' })
        Details = $row.Details; Priority = $(if (-not $t.Done) { [string]$t.Priority } else { '' }); IsComment = $false
    }
}

# The report as blocks: @{ Type; Title; Counts; Depth; Items }
function Get-ReportBlocks($rep) {
    $blocks = @()
    if (@($rep.Leave).Count) {
        $blocks += @{ Type = 'Leave'; Title = 'ON LEAVE'; Counts = (Format-LeaveDays (Get-ReportLeaveDays $rep)); Depth = 0; Items = @($rep.Leave) }
    }
    if (Test-BySection) {
        $known = @{}
        foreach ($s in $script:Sections) {
            $known[$s] = $true
            $block  = @(Get-SectionBlock $s)
            $bDone  = @($rep.Completed | Where-Object { $block -contains $_.Section })
            $bOpen  = @($rep.Open | Where-Object { $block -contains $_.Section })
            $bNotes = @($rep.Comments | Where-Object { $block -contains $_.Section })
            if (-not ($bDone.Count + $bOpen.Count + $bNotes.Count)) { continue }   # nothing here or in its subsections
            $own = @($rep.Completed | Where-Object { $_.Section -eq $s }) + @($rep.Open | Where-Object { $_.Section -eq $s }) +
                   @($rep.Comments | Where-Object { $_.Section -eq $s })
            $blocks += @{ Type = 'Section'; Title = (Get-SectionLeaf $s).ToUpper(); Counts = (Get-CountText $bDone.Count $bOpen.Count)
                          Depth = (Get-SectionDepth $s); Items = @($own | Where-Object { $_ }) }
        }
        $other = @(@($rep.Completed) + @($rep.Open) + @($rep.Comments) | Where-Object { $_ -and -not $known.ContainsKey([string]$_.Section) })
        if ($other.Count) { $blocks += @{ Type = 'Section'; Title = 'OTHER'; Counts = ''; Depth = 0; Items = $other } }
    } else {
        foreach ($g in @(Get-ReportGroups $rep)) {
            $blocks += @{ Type = 'Section'; Title = ([string]$g.Title).ToUpper(); Counts = ''; Depth = 0; Items = @($g.Tasks | Where-Object { $_ }) }
        }
    }
    $allQ = @(@($rep.QAnswered) + @($rep.QOpen) | Where-Object { $_ })
    if ($allQ.Count) { $blocks += @{ Type = 'Questions'; Title = 'QUESTIONS'; Counts = (Get-QuestionCountText $rep); Depth = 0; Items = $allQ } }
    $blocks
}

# The summary parts at the top of a copied report
function Get-ReportSummaryLine($rep) {
    $today = (Get-Date).Date
    $parts = @("$($rep.Completed.Count) completed")
    if (-not $onlyDone.Checked) {
        $overdue = @($rep.Open | Where-Object { $_.Due -and [datetime]$_.Due -lt $today }).Count
        $parts += "$($rep.Open.Count) open ($overdue overdue)"
    }
    $ld = Get-ReportLeaveDays $rep
    if ($ld) { $parts += "On leave: $(Format-LeaveDays $ld)" }
    if (@($rep.QAnswered).Count + @($rep.QOpen).Count) { $parts += "Questions: $(Get-QuestionCountText $rep)" }
    $parts
}

# A report period as readable dates
function Get-ReportRangeText($r) {
    if ($r.Start -eq $r.End) { $r.Start.ToString('dddd, MMMM d, yyyy') }
    else { $r.Start.ToString('ddd MMM d, yyyy') + ' to ' + $r.End.ToString('ddd MMM d, yyyy') }
}

# ---------- Plain text ----------
function Format-ReportText($rep, $blocks) {
    $sb = New-Object System.Text.StringBuilder
    $nl = "`r`n"
    $title = "TASK REPORT - $(([string]$rep.Range.Name).ToUpper())"
    [void]$sb.Append($title + $nl)
    [void]$sb.Append((Get-ReportRangeText $rep.Range) + $nl)
    [void]$sb.Append(((Get-ReportSummaryLine $rep) -join '  |  ') + $nl)
    [void]$sb.Append(('=' * 64) + $nl)

    foreach ($b in $blocks) {
        $indent = '    ' * $b.Depth
        $head = if ($b.Counts) { "$($b.Title)  ($($b.Counts))" } else { $b.Title }
        [void]$sb.Append($nl + $indent + $head + $nl)
        [void]$sb.Append($indent + ('-' * $head.Length) + $nl)
        switch ($b.Type) {
            'Leave' {
                foreach ($e in $b.Items) {
                    $line = '  ' + $e.Date.ToString('ddd M/d').PadRight(11) + ([string]$e.Part).PadRight(10)
                    if ($e.Notes) { $line += $e.Notes }
                    [void]$sb.Append($line.TrimEnd() + $nl)
                }
            }
            default {
                foreach ($t in $b.Items) {
                    $i = Get-ReportItemInfo $t
                    $name = "$($i.Mark) $($i.Title)"
                    if ($i.Tag) { $name += " $($i.Tag)" }
                    if ($i.Priority -in 'Critical', 'High') { $name += " [$($i.Priority)]" }
                    $line = "$indent  $name"
                    $right = @($i.Status, $i.Extra | Where-Object { $_ }) -join '   '
                    if ($right) { $line = $line.PadRight([Math]::Max(52, $line.Length + 3)) + $right }
                    [void]$sb.Append($line.TrimEnd() + $nl)
                    if ($i.Details) {
                        foreach ($dl in @(Split-WrapText $i.Details 90)) { [void]$sb.Append("$indent      $dl" + $nl) }
                    }
                }
                if (-not @($b.Items).Count) { [void]$sb.Append("$indent  (none)" + $nl) }
            }
        }
    }
    if (-not @($blocks | Where-Object { $_.Type -ne 'Leave' }).Count) { [void]$sb.Append($nl + '(no tasks in this period)' + $nl) }
    $sb.ToString()
}

# ---------- HTML (for Outlook / Word / Teams) ----------
# HTML-escape, and turn every non-ASCII character into &#NNNN; so the clipboard bytes are plain ASCII
function ConvertTo-HtmlText([string]$s) {
    $e = [System.Net.WebUtility]::HtmlEncode($s)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $e.ToCharArray()) { if ([int]$ch -gt 127) { [void]$sb.Append("&#$([int]$ch);") } else { [void]$sb.Append($ch) } }
    $sb.ToString()
}

# The copied report as formatted HTML (for Outlook, Word, Teams)
function Format-ReportHtml($rep, $blocks) {
    $H = { param($s) ConvertTo-HtmlText ([string]$s) }
    $font = "font-family:'Segoe UI',Arial,sans-serif;"
    $statusColors = @{ transferred = '#6d28d9'; done = '#15803d'; overdue = '#b91c1c'; today = '#c2410c'; snoozed = '#64748b'; open = '#334155'; comment = '#5c508c' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("<div style=`"$font font-size:10.5pt;color:#1e293b`">")
    [void]$sb.Append("<div style=`"font-size:16pt;font-weight:bold;color:#1e2a3d`">Task report &ndash; $(& $H $rep.Range.Name)</div>")
    [void]$sb.Append("<div style=`"color:#64748b;margin:2px 0 8px 0`">$(& $H (Get-ReportRangeText $rep.Range))</div>")
    [void]$sb.Append("<div style=`"background:#f1f5f9;border-left:4px solid #3b82f6;padding:6px 10px;margin-bottom:6px`">" +
                     ((@(Get-ReportSummaryLine $rep) | ForEach-Object { & $H $_ }) -join ' &nbsp;&middot;&nbsp; ') + '</div>')

    foreach ($b in $blocks) {
        $pad = 24 * $b.Depth
        $size = if ($b.Depth) { '11pt' } else { '12.5pt' }
        $line = if ($b.Depth) { '1px solid #93c5fd' } else { '2px solid #3b82f6' }
        $counts = if ($b.Counts) { " <span style=`"font-weight:normal;color:#64748b;font-size:10pt`">($(& $H $b.Counts))</span>" } else { '' }
        [void]$sb.Append("<div style=`"margin:14px 0 4px ${pad}px;padding-bottom:2px;border-bottom:$line;font-size:$size;font-weight:bold;color:#1e2a3d`">$(& $H $b.Title)$counts</div>")
        [void]$sb.Append("<table style=`"border-collapse:collapse;margin-left:${pad}px;$font font-size:10.5pt`">")
        if ($b.Type -eq 'Leave') {
            foreach ($e in $b.Items) {
                [void]$sb.Append('<tr>' +
                    "<td style=`"padding:3px 16px 3px 4px;white-space:nowrap;font-weight:bold`">$(& $H $e.Date.ToString('dddd M/d'))</td>" +
                    "<td style=`"padding:3px 16px 3px 4px;white-space:nowrap;color:#5b21b6`">$(& $H $e.Part)</td>" +
                    "<td style=`"padding:3px 4px;color:#475569`">$(& $H $e.Notes)</td></tr>")
            }
        } else {
            foreach ($t in $b.Items) {
                $i = Get-ReportItemInfo $t
                $titleStyle = if ($i.IsComment) { 'font-style:italic;color:#5c508c;' } elseif ($i.StatusKind -in 'done', 'transferred') { 'color:#475569;' } else { '' }
                $pill = switch ($i.Priority) {
                    'Critical' { ' <span style="background:#fde4e4;color:#991b1b;font-size:8.5pt;padding:0 5px">Critical</span>' }
                    'High'     { ' <span style="background:#fff2d4;color:#854d0e;font-size:8.5pt;padding:0 5px">High</span>' }
                    default    { '' }
                }
                $tag = if ($i.Tag) { " <span style=`"color:#2563eb`">$(& $H $i.Tag)</span>" } else { '' }
                $details = if ($i.Details) {
                    $lines = @(([string]$i.Details) -split "`r?`n" | ForEach-Object { & $H $_ })
                    "<div style=`"color:#6b7280;font-size:9.5pt;margin-top:1px`">$($lines -join '<br>')</div>"
                } else { '' }
                $color = $statusColors[$i.StatusKind]
                [void]$sb.Append('<tr>' +
                    "<td style=`"padding:3px 6px 3px 4px;vertical-align:top;color:#475569`">$(& $H $i.Mark)</td>" +
                    "<td style=`"padding:3px 18px 3px 0;vertical-align:top`"><span style=`"$titleStyle`">$(& $H $i.Title)</span>$tag$pill$details</td>" +
                    "<td style=`"padding:3px 14px 3px 0;vertical-align:top;white-space:nowrap;color:$color`">$(& $H $i.Status)</td>" +
                    "<td style=`"padding:3px 4px;vertical-align:top;white-space:nowrap;color:#64748b`">$(& $H $i.Extra)</td></tr>")
            }
        }
        [void]$sb.Append('</table>')
    }
    if (-not @($blocks | Where-Object { $_.Type -ne 'Leave' }).Count) {
        [void]$sb.Append('<p style="color:#64748b">No tasks in this period.</p>')
    }
    [void]$sb.Append('</div>')
    $sb.ToString()
}

# Wrap an HTML fragment in the clipboard's "HTML Format" header (byte offsets; the HTML is pure ASCII)
function New-ClipboardHtml([string]$fragment) {
    $pre  = '<html><head><meta charset="utf-8"></head><body><!--StartFragment-->'
    $post = '<!--EndFragment--></body></html>'
    $tpl  = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
    $enc  = [System.Text.Encoding]::UTF8
    $startHtml = $enc.GetByteCount(($tpl -f 0, 0, 0, 0))
    $startFrag = $startHtml + $enc.GetByteCount($pre)
    $endFrag   = $startFrag + $enc.GetByteCount($fragment)
    $endHtml   = $endFrag + $enc.GetByteCount($post)
    ($tpl -f $startHtml, $endHtml, $startFrag, $endFrag) + $pre + $fragment + $post
}

# The copied report as plain text
function Get-ReportText {
    $rep = Get-Report
    Format-ReportText $rep @(Get-ReportBlocks $rep)
}

# Copy report: puts both the formatted and the plain-text report on the clipboard
function Copy-Report {
    $rep    = Get-Report
    $blocks = @(Get-ReportBlocks $rep)
    $text   = Format-ReportText $rep $blocks
    try {
        $data = New-Object System.Windows.Forms.DataObject
        $data.SetData([System.Windows.Forms.DataFormats]::Html, (New-ClipboardHtml (Format-ReportHtml $rep $blocks)))
        $data.SetData([System.Windows.Forms.DataFormats]::UnicodeText, $text)
        [System.Windows.Forms.Clipboard]::SetDataObject($data, $true)
        $statusLabel.Text = 'Report copied. Paste into Outlook, Word or Teams for the formatted version, or into Notepad for plain text.'
    } catch {
        # Formatted copy not possible here (e.g. clipboard busy): fall back to plain text
        try { Set-Clipboard -Value $text } catch { [System.Windows.Forms.Clipboard]::SetText($text) }
        $statusLabel.Text = 'Report copied as plain text.'
    }
}

# Export CSV: saves the report as a CSV file
function Export-Report {
    $rep = Get-Report
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV file (*.csv)|*.csv'
    $dlg.FileName = "Task report - $($rep.Range.Name) - $((Get-Date).ToString('yyyy-MM-dd')).csv"
    $dlg.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    if ($dlg.ShowDialog($form) -ne 'OK') { return }

    $rows = @()
    if (Test-BySection) {
        # Rows in section order, with the top-level section and subsection in their own columns
        foreach ($g in @(Get-ReportGroups $rep)) {
            foreach ($t in $g.Tasks) {
                if (-not $t) { continue }
                $row = Get-ReportRow $t
                $parts = ([string]$t.Section) -split [regex]::Escape($Sep)
                $rows += [pscustomobject][ordered]@{
                    'Top section' = $parts[0]
                    Subsection    = $(if ($parts.Count -gt 1) { ($parts[1..($parts.Count - 1)]) -join ' > ' } else { '' })
                    Group         = $(if ($t.IsComment) { 'Comment' } elseif ($t.Done) { 'Completed' } else { 'Open' })
                    Task = $row.Task; Repeats = $row.Repeats; Project = $row.Project; Priority = $row.Priority; Due = $row.Due
                    Status = $row.Status; Added = $row.Added; Details = $row.Details
                }
            }
        }
    } else {
        foreach ($t in $rep.Completed) { $rows += (Get-ReportRow $t | Select-Object @{ n = 'Group'; e = { 'Completed' } }, *) }
        foreach ($t in $rep.Open)      { $rows += (Get-ReportRow $t | Select-Object @{ n = 'Group'; e = { 'Open' } }, *) }
        foreach ($t in @($rep.Comments)) { $rows += (Get-ReportRow $t | Select-Object @{ n = 'Group'; e = { 'Comment' } }, *) }
    }
    # Questions go at the end, using the same columns as the task rows
    $qs = @($rep.QAnswered) + @($rep.QOpen)
    if ($qs.Count) {
        $names = if ($rows.Count) { @($rows[0].PSObject.Properties.Name) } else { @('Group', 'Task', 'Section', 'Status', 'Added', 'Details') }
        foreach ($q in $qs) {
            if (-not $q) { continue }
            $h = [ordered]@{}
            foreach ($n in $names) { $h[$n] = '' }
            $askText = if ($q.Ask) { "Ask: $($q.Ask)" } else { '' }
            $vals = @{
                'Group' = 'Question'; 'Top section' = 'Questions'; 'Subsection' = $askText; 'Section' = $askText
                'Task' = [string]$q.Title; 'Status' = (Get-QuestionStatusText $q)
                'Added' = $(if ($q.Created) { ([datetime]$q.Created).ToString('M/d/yyyy') } else { '' })
                'Details' = (Get-ReportDetails $q)
            }
            foreach ($k in $vals.Keys) { if ($h.Contains($k)) { $h[$k] = $vals[$k] } }
            $rows += [pscustomobject]$h
        }
    }
    # On leave rows go first, using the same columns
    if (@($rep.Leave).Count) {
        $names = if ($rows.Count) { @($rows[0].PSObject.Properties.Name) } else { @('Group', 'Task', 'Status', 'Details') }
        $leaveRows = @()
        foreach ($e in $rep.Leave) {
            $h = [ordered]@{}
            foreach ($n in $names) { $h[$n] = '' }
            $vals = @{ 'Group' = 'On leave'; 'Top section' = 'On leave'; 'Task' = $e.Date.ToString('ddd M/d/yyyy'); 'Status' = $e.Part; 'Details' = $e.Notes }
            foreach ($k in $vals.Keys) { if ($h.Contains($k)) { $h[$k] = $vals[$k] } }
            $leaveRows += [pscustomobject]$h
        }
        $rows = @($leaveRows) + @($rows)
    }
    if (-not $rows.Count) { $rows = @([pscustomobject]@{ Group = ''; Task = '(no tasks in this period)' }) }
    if ((Get-ReportDetailsMode) -eq 'None') { $rows = @($rows | Select-Object -Property * -ExcludeProperty Details) }
    $rows | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8
    $statusLabel.Text = "Report saved to $($dlg.FileName)"
}

# =====================================================================
#  Daily briefing (Critical and High priority tasks)
# =====================================================================
function Get-BriefingTasks {
    $rank = @{ Critical = 0; High = 1 }
    @(Get-CurrentWeekTasks | Where-Object { -not $_.Done -and -not $_.Missed -and -not ($_.AutoSnooze -and (Test-Snoozed $_)) -and ($_.Priority -eq 'Critical' -or $_.Priority -eq 'High') } |
        Sort-Object @{ Expression = { $rank[[string]$_.Priority] } },
                    @{ Expression = { if ($_.Due) { [datetime]$_.Due } else { [datetime]::MaxValue } } },
                    @{ Expression = { [string]$_.Title } })
}

# The daily briefing time from Settings
function Get-BriefingTime {
    try { [timespan]([string]$script:Settings.BriefingTime) } catch { [timespan]'06:00' }
}

# Opens the task in the main window: Tasks tab, its section expanded, selected, details showing
function Open-Task($t) {
    if (-not $t) { return }
    # Switch to the week that holds this task if it isn't the one on screen
    $inView = $false
    foreach ($x in $script:Tasks) { if ([object]::ReferenceEquals($x, $t)) { $inView = $true; break } }
    if (-not $inView) {
        foreach ($k in @($script:Weeks.Keys)) {
            foreach ($x in $script:Weeks[$k].Tasks) { if ([object]::ReferenceEquals($x, $t)) { Set-ViewWeek $k; break } }
        }
    }
    if ($form.WindowState -eq 'Minimized') { $form.WindowState = 'Normal' }
    $form.Activate()
    if (Test-Snoozed $t) { $tabs.SelectedTab = $snoozeTab }
    else {
        $tabs.SelectedTab = $mainTab
        if ($script:GroupBy -eq 'Section') { Expand-SectionPath $t.Section }
        $script:Reselect = @($t.Id)
    }
    Show-Details $t
    Request-Refresh
}

# The daily briefing window: open Critical and High tasks
function Show-Briefing([switch]$Manual, [switch]$Startup) {
    $tasks = @(Get-BriefingTasks)
    if (-not $tasks.Count) {
        if ($Manual) { [void][System.Windows.Forms.MessageBox]::Show('You have no open Critical or High priority tasks.', 'Daily briefing') }
        elseif (-not $Startup) { Show-Notice 'Daily briefing' 'No Critical or High priority tasks today.' }
        return
    }
    $crit  = @($tasks | Where-Object { $_.Priority -eq 'Critical' }).Count
    $high  = $tasks.Count - $crit
    $today = (Get-Date).Date

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Daily briefing'; $dlg.StartPosition = 'CenterScreen'; $dlg.TopMost = $true
    $dlg.Font = $form.Font; $dlg.Size = New-Object System.Drawing.Size(980, 520)
    $dlg.MinimumSize = New-Object System.Drawing.Size(600, 300); $dlg.ShowInTaskbar = $true
    $dlg.BackColor = [System.Drawing.SystemColors]::Window

    $head = New-Object System.Windows.Forms.Label
    $head.Dock = 'Top'; $head.Height = 40; $head.Padding = '12,12,12,0'
    $head.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $head.Text = (Get-Date).ToString('dddd, MMMM d')
    $sub = New-Object System.Windows.Forms.Label
    $sub.Dock = 'Top'; $sub.Height = 30; $sub.Padding = '14,4,12,0'
    $sub.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $sub.Text = "$crit Critical and $high High priority task(s) open.   Double-click a task to open it."

    $cols = @(@{ Name = 'Task'; Width = 0 }, @{ Name = 'Priority'; Width = 75 }, @{ Name = 'Due'; Width = 110 },
              @{ Name = 'Status'; Width = 90 }, @{ Name = 'Section'; Width = 150 }, @{ Name = 'Project'; Width = 120 },
              @{ Name = 'Details'; Width = 230 })
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = 'Fill'; $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.HeaderStyle = 'Nonclickable'
    $lv.SmallImageList = $rowImages; $lv.ShowGroups = $true; $lv.ShowItemToolTips = $true; $lv.BorderStyle = 'None'
    foreach ($c in $cols) { [void]$lv.Columns.Add($c.Name, 100) }
    $gCrit = New-Object System.Windows.Forms.ListViewGroup("Critical ($crit)")
    $gHigh = New-Object System.Windows.Forms.ListViewGroup("High ($high)")
    [void]$lv.Groups.Add($gCrit); [void]$lv.Groups.Add($gHigh)

    foreach ($t in $tasks) {
        $proj   = Get-Project $t.ProjectId
        $status = if (Test-Snoozed $t) { 'Snoozed' } else { Get-TaskStatus $t }
        $due    = if ($t.Due) { ([datetime]$t.Due).ToString('ddd M/d/yyyy') } else { '' }
        $item = New-Object System.Windows.Forms.ListViewItem([string]$t.Title)
        foreach ($v in @($t.Priority, $due, $status, $t.Section, $(if ($proj) { $proj.Name } else { '' }), (Get-InlineDetails $t))) {
            [void]$item.SubItems.Add([string]$v)
        }
        $item.Tag = $t; $item.ToolTipText = Get-NotePreview $t; $item.Font = $boldFont
        if ($t.Priority -eq 'Critical') { $item.Group = $gCrit } else { $item.Group = $gHigh }
        $item.BackColor = Get-PriorityBack $t
        if ($status -eq 'Overdue') { $item.ForeColor = [System.Drawing.Color]::Firebrick }
        elseif ($status -eq 'Due today') { $item.ForeColor = [System.Drawing.Color]::DarkOrange }
        if ($t.Priority -eq 'Critical') { $item.ForeColor = [System.Drawing.Color]::Black }
        [void]$lv.Items.Add($item)
    }
    $lv.Add_Resize({ Set-ColumnWidths $this $cols ($this.ClientSize.Width) })

    $bottomBar = New-Object System.Windows.Forms.FlowLayoutPanel
    $bottomBar.Dock = 'Bottom'; $bottomBar.Height = 46; $bottomBar.FlowDirection = 'RightToLeft'; $bottomBar.Padding = '8,8,8,0'
    $okBtn = New-Object System.Windows.Forms.Button
    $okBtn.Text = 'OK'; $okBtn.Width = 90; $okBtn.DialogResult = 'OK'
    $openBtn = New-Object System.Windows.Forms.Button
    $openBtn.Text = 'Open task'; $openBtn.Width = 100
    $bottomBar.Controls.AddRange(@($okBtn, $openBtn))

    $script:BriefingPick = $null
    $pick = { if ($lv.SelectedItems.Count) { $script:BriefingPick = $lv.SelectedItems[0].Tag; $dlg.Close() } }
    $lv.Add_DoubleClick($pick)
    $openBtn.Add_Click($pick)

    $dlg.Controls.Add($lv)
    $dlg.Controls.Add($sub)
    $dlg.Controls.Add($head)
    $dlg.Controls.Add($bottomBar)
    $dlg.AcceptButton = $okBtn; $dlg.CancelButton = $okBtn
    $dlg.Add_Shown({ Set-ColumnWidths $lv $cols ($lv.ClientSize.Width); $dlg.Activate() })

    [void]$dlg.ShowDialog()
    $dlg.Dispose()
    if ($script:BriefingPick) { Open-Task $script:BriefingPick }
}

# Called every 30 seconds: show the briefing once a day, at or after the chosen time
function Test-DailyBriefing {
    if (-not $script:Settings.BriefingEnabled) { return }
    $now = Get-Date
    $todayText = $now.ToString('yyyy-MM-dd')
    if ((ConvertTo-DateText $script:Settings.LastBriefing) -eq $todayText) { return }
    if ($now -lt $now.Date.Add((Get-BriefingTime))) { return }
    $script:Settings.LastBriefing = $todayText
    Save-Data
    Show-Briefing
}

# Settings tab controls
$script:LoadingSettings = $false
# Puts the saved settings into the Settings page controls
function Load-SettingsUi {
    $script:LoadingSettings = $true
    $chkBrief.Checked  = [bool]$script:Settings.BriefingEnabled
    $briefTime.Value   = (Get-Date).Date.Add((Get-BriefingTime))
    $briefTime.Enabled = $chkBrief.Checked
    $dblBox.SelectedItem = [string]$script:Settings.DoubleClick
    $snzTime.Value = (Get-Date).Date.Add((Get-SnoozeMorning))
    if ($dblBox.SelectedIndex -lt 0) { $dblBox.SelectedIndex = 0 }
    $script:LoadingSettings = $false
}

# =====================================================================
#  Backups: a copy of the save file every day at 6:00 AM (or when the app next starts after 6),
#  plus "Back up now" and "Restore from backup..." on the Settings page.
#  Files are named TaskManager.backup-<date>.json; the newest 60 are kept.
# =====================================================================
$BackupKeep = 60
function Get-BackupFolder {
    $f = [string]$script:Settings.BackupFolder
    if ($f) { $f } else { Split-Path -Parent $DataFile }
}

function Get-BackupFiles {
    $dir = Get-BackupFolder
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    @(Get-ChildItem -LiteralPath $dir -Filter 'TaskManager.backup-*.json' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
}

# Copies the save file into the backup folder. Returns the backup's full path (or $null if it failed).
function Invoke-Backup([switch]$Manual) {
    try {
        Save-Data                                                      # back up exactly what's on screen
        $dir = Get-BackupFolder
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $stamp = if ($Manual) { (Get-Date).ToString('yyyy-MM-dd_HHmmss') } else { (Get-Date).ToString('yyyy-MM-dd') }
        $dest = Join-Path $dir "TaskManager.backup-$stamp.json"
        Copy-Item -LiteralPath $DataFile -Destination $dest -Force
        # Keep the newest $BackupKeep backups
        $old = @(Get-BackupFiles | Select-Object -Skip $BackupKeep)
        foreach ($f in $old) { Remove-Item -LiteralPath $f.FullName -ErrorAction SilentlyContinue }
        $script:Settings.LastBackup = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
        Save-Data
        Update-BackupInfo
        return $dest
    } catch {
        if ($Manual) { [void][System.Windows.Forms.MessageBox]::Show("The backup couldn't be saved:`n`n$($_.Exception.Message)", 'Backup', 'OK', 'Warning') }
        else { Show-Notice 'Backup' "Today's backup couldn't be saved. Check the backup folder in Settings." }
        return $null
    }
}

# Called every 30 seconds (and at start-up): one backup a day, at or after 6:00 AM
function Test-DailyBackup {
    $now = Get-Date
    if ($now -lt $now.Date.AddHours(6)) { return }
    $last = $null
    if ($script:Settings.LastBackup) { try { $last = ([datetime]$script:Settings.LastBackup).Date } catch { } }
    if ($last -eq $now.Date) { return }
    [void](Invoke-Backup)
}

function Update-BackupInfo {
    $bkFolder.Text = Get-BackupFolder
    $files = @(Get-BackupFiles)
    $last = if ($script:Settings.LastBackup) { try { ([datetime]$script:Settings.LastBackup).ToString('ddd M/d/yyyy h:mm tt') } catch { 'unknown' } } else { 'not yet' }
    $where = if ($script:Settings.BackupFolder) { 'a folder you chose' } else { 'the same folder as your save file' }
    $bkInfo.Text = "Last backup: $last.   Backups in the folder: $($files.Count) (the newest $BackupKeep are kept).`n" +
                   "Backups go to $where. Your save file: $DataFile"
}

# Replaces the current data with a backup (after backing up the current data first)
function Restore-FromBackup {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Restore from backup'
    $dlg.Filter = 'Task Manager data (*.json)|*.json|All files (*.*)|*.*'
    $dir = Get-BackupFolder
    if (Test-Path -LiteralPath $dir) { $dlg.InitialDirectory = $dir }
    if ($dlg.ShowDialog($form) -ne 'OK') { return }
    $file = $dlg.FileName

    # Check it really is Task Manager data before touching anything
    try {
        $raw = Get-Content -LiteralPath $file -Raw
        $test = $raw | ConvertFrom-Json
        $names = @($test.PSObject.Properties.Name)
        if (-not ($test -is [array]) -and $names -notcontains 'Weeks' -and $names -notcontains 'Tasks') { throw 'not task data' }
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show("That file doesn't look like Task Manager data, so nothing was changed.", 'Restore', 'OK', 'Warning')
        return
    }
    $when = (Get-Item -LiteralPath $file).LastWriteTime.ToString('ddd M/d/yyyy h:mm tt')
    $msg = "Replace your current data with this backup?`n`n$file`n(saved $when)`n`nYour current data is backed up first, so you can undo this by restoring that backup."
    if ([System.Windows.Forms.MessageBox]::Show($msg, 'Restore from backup', 'YesNo', 'Question') -ne 'Yes') { return }

    $safety = Invoke-Backup -Manual                                    # the current data, just in case
    if (-not $safety) { return }
    try {
        Copy-Item -LiteralPath $file -Destination $DataFile -Force
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show("The backup couldn't be restored:`n`n$($_.Exception.Message)", 'Restore', 'OK', 'Warning')
        return
    }
    # Reload everything from the restored file, keeping this computer's backup settings
    $keepFolder = $script:Settings.BackupFolder; $keepLast = $script:Settings.LastBackup
    Show-Details $null
    Load-Data
    $script:Settings.BackupFolder = $keepFolder; $script:Settings.LastBackup = $keepLast
    $script:WeekPromptLater = $null
    Use-Week (Get-ThisWeekKey)
    Refresh-SectionCombo; Refresh-ProjectCombo; Load-SettingsUi; Update-WeekNav
    Save-Data; Request-Refresh; Update-BackupInfo
    [void][System.Windows.Forms.MessageBox]::Show("Restored. Your previous data was saved as:`n`n$safety", 'Restore from backup', 'OK', 'Information')
}

$bkChange.Add_Click({
    $fb = New-Object System.Windows.Forms.FolderBrowserDialog
    $fb.Description = 'Choose where daily backups are saved'
    $fb.SelectedPath = Get-BackupFolder
    if ($fb.ShowDialog($form) -eq 'OK' -and $fb.SelectedPath) {
        $script:Settings.BackupFolder = $fb.SelectedPath
        Save-Data; Update-BackupInfo
    }
})
$bkDefault.Add_Click({ $script:Settings.BackupFolder = ''; Save-Data; Update-BackupInfo })
$bkNow.Add_Click({
    $f = Invoke-Backup -Manual
    if ($f) { $statusLabel.Text = "Backed up to $f" }
})
$bkRestore.Add_Click({ Restore-FromBackup })
$bkOpen.Add_Click({
    $dir = Get-BackupFolder
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    Start-Process explorer.exe -ArgumentList "`"$dir`""
})

$snzTime.Add_ValueChanged({
    if ($script:LoadingSettings) { return }
    $script:Settings.SnoozeTime = $snzTime.Value.ToString('HH:mm')
    Save-Data
    Update-SnoozeMenus                                                 # menus show the new time
})

$dblBox.Add_SelectedIndexChanged({
    if ($script:LoadingSettings) { return }
    $script:Settings.DoubleClick = [string]$dblBox.SelectedItem
    Save-Data
})

# What a double-click does, from Settings (default: Rename)
function Invoke-DoubleClick([switch]$Question) {
    $choice = [string]$script:Settings.DoubleClick
    if ($Question) {
        switch ($choice) {
            'Mark done / undone' { Toggle-Answered }
            'Edit details'       { Update-QuestionDetails; if ($detNotes.Enabled) { $detNotes.Focus(); $detNotes.SelectionStart = $detNotes.TextLength } }
            default              { Edit-QuestionText }
        }
        return
    }
    switch ($choice) {
        'Mark done / undone' { Toggle-Done }
        'Edit details'       { Update-DetailsFromSelection; if ($detNotes.Enabled) { $detNotes.Focus(); $detNotes.SelectionStart = $detNotes.TextLength } }
        default              { Edit-Selected }
    }
}

$chkBrief.Add_CheckedChanged({
    $briefTime.Enabled = $chkBrief.Checked
    if ($script:LoadingSettings) { return }
    $script:Settings.BriefingEnabled = $chkBrief.Checked
    Save-Data
})
$briefTime.Add_ValueChanged({
    if ($script:LoadingSettings) { return }
    $script:Settings.BriefingTime = $briefTime.Value.ToString('HH:mm')
    # Moved to a later time today? Then today's briefing can still happen at the new time.
    if ((Get-Date) -lt (Get-Date).Date.Add((Get-BriefingTime))) { $script:Settings.LastBriefing = $null }
    Save-Data
})
$briefNowBtn.Add_Click({ Show-Briefing -Manual })

# =====================================================================
#  New week: offer to bring unfinished work over from the most recent week
# =====================================================================
$script:InWeekPrompt = $false
$script:LastSeenWeek = $null

# Projects still in progress at the end of a week (not marked Completed, and not all of their tasks done)
function Get-OpenProjects($w) {
    @($w.Projects | Where-Object {
        $p = $_
        if ($p.Status -eq 'Completed') { return $false }
        $pt = @($w.Tasks | Where-Object { $_.ProjectId -eq $p.Id })
        -not ($pt.Count -and -not @($pt | Where-Object { -not $_.Done }).Count)
    })
}

# The "It's a new week" window; returns 'Yes', 'No' or 'Later' (Not yet)
function Show-NewWeekPrompt([string]$cur, [string]$prev, $tasks, $projects, $questions = @()) {
    $active  = @($tasks | Where-Object { -not (Test-Snoozed $_) -and -not $_.IsComment }).Count
    $notes   = @($tasks | Where-Object { $_.IsComment }).Count
    $snoozed = @($tasks | Where-Object { Test-Snoozed $_ }).Count
    $weeksAgo = [int](([datetime]$cur - [datetime]$prev).TotalDays / 7)

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'New week'; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterScreen'; $dlg.TopMost = $true
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $true
    $dlg.Font = $form.Font; $dlg.BackColor = [System.Drawing.Color]::White
    $dlg.ClientSize = New-Object System.Drawing.Size(460, 314)

    $head = New-Object System.Windows.Forms.Label
    $head.Location = New-Object System.Drawing.Point(20, 18); $head.Size = New-Object System.Drawing.Size(420, 28)
    $head.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $head.Text = "It's a new week: " + (Format-WeekRange $cur)

    $lines = @("Bring your unfinished work over from the week of $(Format-WeekRange $prev)?")
    if ($weeksAgo -gt 1) { $lines += "(That's your most recent week with tasks, $weeksAgo weeks ago.)" }
    $lines += ''
    if ($active)          { $lines += "    -  $active active task(s)" }
    if ($snoozed)         { $lines += "    -  $snoozed snoozed task(s)" }
    if ($notes)           { $lines += "    -  $notes comment(s)" }
    if ($projects.Count)  { $lines += "    -  $($projects.Count) project(s)" }
    if (@($questions).Count) { $lines += "    -  $(@($questions).Count) unanswered question(s)" }
    $lines += ''
    $lines += 'Your sections come along either way. Completed tasks stay with the week they were in, and you can still see that week with the arrows in the sidebar.'
    $lines += ''
    $lines += 'Not yet keeps you in last week until you click Start new week in the sidebar.'
    $body = New-Object System.Windows.Forms.Label
    $body.Location = New-Object System.Drawing.Point(20, 54); $body.Size = New-Object System.Drawing.Size(420, 210)
    $body.ForeColor = [System.Drawing.Color]::FromArgb(60, 70, 85)
    $body.Text = $lines -join "`n"

    $yes = New-Object System.Windows.Forms.Button
    $yes.Text = 'Yes, bring them over'; $yes.Width = 170; $yes.DialogResult = 'Yes'
    $no = New-Object System.Windows.Forms.Button
    $no.Text = 'No, start fresh'; $no.Width = 130; $no.DialogResult = 'No'
    $later = New-Object System.Windows.Forms.Button
    $later.Text = 'Not yet'; $later.Width = 100; $later.DialogResult = 'Ignore'
    Set-FlatButton $yes -Primary; Set-FlatButton $no; Set-AmberButton $later
    $yes.Location = New-Object System.Drawing.Point(20, 270); $no.Location = New-Object System.Drawing.Point(198, 270)
    $later.Location = New-Object System.Drawing.Point(340, 270)
    $tip = New-Object System.Windows.Forms.ToolTip
    $tip.SetToolTip($later, 'Keep working in last week for now. Start the new week later with the button above Settings.')
    $dlg.Controls.AddRange(@($head, $body, $yes, $no, $later))
    $dlg.AcceptButton = $yes                                           # Yes is the default (Enter)
    $dlg.Add_Shown({ $yes.Focus(); $dlg.Activate() })

    $answer = [string]$dlg.ShowDialog()
    $tip.Dispose(); $dlg.Dispose()
    switch ($answer) { 'No' { 'No' } 'Ignore' { 'Later' } default { 'Yes' } }   # closing the window counts as yes
}

# At the start of a new week, offers to bring unfinished work over from the most recent week
# -Force: asked again from the "Start new week" button after choosing "Not yet"
function Test-NewWeek([switch]$Force) {
    if ($script:InWeekPrompt) { return }
    $cur = Get-ThisWeekKey
    if ($script:WeekPromptLater -eq $cur -and -not $Force) { return }  # "Not yet": wait for the sidebar button
    if ([string]$script:Settings.LastWeekPrompt -eq $cur) { $script:WeekPromptLater = $null; Update-StartWeekButton; return }  # already asked this week
    if ($script:Weeks.ContainsKey($cur) -and (Test-WeekHasData $script:Weeks[$cur])) {
        $script:Settings.LastWeekPrompt = $cur; $script:WeekPromptLater = $null; Update-StartWeekButton; Save-Data; return
    }
    $prev = Get-NearestWeekKey $cur -BeforeOnly
    if (-not $prev) { [void](Ensure-Week $cur); $script:Settings.LastWeekPrompt = $cur; Save-Data; return }

    $pw = $script:Weeks[$prev]
    $tasks    = @($pw.Tasks | Where-Object { -not $_.Done -and -not $_.Missed })   # active + snoozed
    $projects = @(Get-OpenProjects $pw)
    $questions = @($pw.Questions | Where-Object { -not $_.Answered })
    if (-not $tasks.Count -and -not $projects.Count -and -not $questions.Count) {
        [void](Ensure-Week $cur); $script:Settings.LastWeekPrompt = $cur
        $script:WeekPromptLater = $null; Update-StartWeekButton; Save-Data; return
    }

    $script:InWeekPrompt = $true
    try {
        if ($form.WindowState -eq 'Minimized') { Show-Notice 'New week' 'Do you want to bring last week''s unfinished tasks over?' }
        $answer = Show-NewWeekPrompt $cur $prev $tasks $projects $questions
    } finally { $script:InWeekPrompt = $false }

    if ($answer -eq 'Later') {
        # Stay in last week. The empty new week is removed so nothing lands in it by accident.
        $script:WeekPromptLater = $cur
        if ($script:Weeks.ContainsKey($cur) -and -not (Test-WeekHasData $script:Weeks[$cur])) {
            if ($script:ViewWeek -eq $cur) { Use-Week $prev; $script:ViewWeek = $null }
            [void]$script:Weeks.Remove($cur)
        }
        if ($script:ViewWeek -ne $prev) { $script:ViewWeek = $null; Set-ViewWeek $prev }
        Update-StartWeekButton; Update-WeekNav
        Save-Data; Request-Refresh
        return
    }

    $w = Ensure-Week $cur                                              # gets the sections of the most recent week
    $script:Settings.LastWeekPrompt = $cur
    $script:WeekPromptLater = $null
    if ($answer -eq 'Yes') {
        foreach ($p in $projects) {
            if (-not @($w.Projects | Where-Object { $_.Id -eq $p.Id }).Count) { [void]$w.Projects.Add((Copy-Record $p)) }
        }
        foreach ($t in $tasks) {
            if (@($w.Tasks | Where-Object { $_.Id -eq $t.Id }).Count) { continue }
            $copy = Copy-Record $t
            if ($w.Sections -notcontains $copy.Section) { [void]$w.Sections.Add([string]$copy.Section) }
            [void]$w.Tasks.Add($copy)
        }
        foreach ($q in $questions) {
            if (-not @($w.Questions | Where-Object { $_.Id -eq $q.Id }).Count) { [void]$w.Questions.Add((Copy-Record $q)) }
        }
    }
    Update-StartWeekButton
    Save-Data
    Request-Refresh
}

# The amber "Start new week" button above Settings shows only after "Not yet"
function Update-StartWeekButton {
    $cur = Get-ThisWeekKey
    $on = ($script:WeekPromptLater -eq $cur)
    if ($on) {
        $s = [datetime]$cur; $e = $s.AddDays(6)
        $range = $s.ToString('MMM d') + ' - ' + $(if ($s.Month -eq $e.Month) { $e.ToString('%d') } else { $e.ToString('MMM d') })
        $startWeekBtn.Text = ([string][char]0x25B6) + "  Start new week`n      " + $range
    }
    if ($startWeekBtn.Visible -ne $on) { $startWeekBtn.Visible = $on }
}

# Clicked "Start new week": ask again, then show the new week
function Start-NewWeek {
    $cur = Get-ThisWeekKey
    Save-Notes
    Test-NewWeek -Force
    if ($script:WeekPromptLater -ne $cur) {                            # they chose Yes or No this time
        if ($script:ViewWeek -eq $cur) {
            Use-Week $cur; Refresh-SectionCombo; Refresh-ProjectCombo; Update-WeekNav; Request-Refresh
        } else { Set-ViewWeek $cur }
        Update-RepeatingTasks
    }
}

function Test-WeekRollover {
    $cur = Get-ThisWeekKey
    if ($script:LastSeenWeek -eq $cur) { return }
    $wasViewingThisWeek = (-not $script:LastSeenWeek) -or ($script:ViewWeek -eq $script:LastSeenWeek)
    $script:LastSeenWeek = $cur
    Test-NewWeek
    if ($script:WeekPromptLater -eq $cur) { return }                   # "Not yet": stay in last week
    if ($wasViewingThisWeek) {
        if ($script:ViewWeek -eq $cur) {                               # same week objects: just refresh what's shown
            Use-Week $cur; Refresh-SectionCombo; Refresh-ProjectCombo; Update-WeekNav; Request-Refresh
        } else {
            Set-ViewWeek $cur
        }
    }
}

# =====================================================================
#  Questions
# =====================================================================
function Get-SelectedQuestions { @(foreach ($i in $questionList.SelectedItems) { if ($i.Tag) { $i.Tag } }) }

# Rebuilds the Questions page
function Refresh-Questions {
    $keep = @(Get-SelectedQuestions | ForEach-Object { $_.Id })
    if ($script:SelectQuestionId) { $keep = @($script:SelectQuestionId); $script:SelectQuestionId = $null }
    $questionList.BeginUpdate()
    $questionList.Items.Clear()
    $shown = @($script:Questions | Where-Object {
        (Test-Match $_) -and ($qShowAnswered.Checked -or -not $_.Answered) -and -not (Test-FinishedBeforeView $_ 'Answered' 'AnsweredDate')
    })
    $open     = @($shown | Where-Object { -not $_.Answered } | Sort-Object { [string]$_.Created }, { [string]$_.Title })
    $answered = @($shown | Where-Object { $_.Answered } | Sort-Object { [string]$_.AnsweredDate } -Descending)
    foreach ($q in $open + $answered) {
        if (-not $q) { continue }
        $item = New-Object System.Windows.Forms.ListViewItem([string]$q.Title)
        $asked = if ($q.Created) { ([datetime]$q.Created).ToString('ddd M/d') } else { '' }
        $done  = if ($q.AnsweredDate) { ([datetime]$q.AnsweredDate).ToString('ddd M/d') } else { '' }
        foreach ($v in @([string]$q.Ask, $(if ($q.Answered) { 'Answered' } else { 'Open' }), $asked, $done)) { [void]$item.SubItems.Add([string]$v) }
        $item.Tag = $q; $item.ToolTipText = Get-NotePreview $q
        if ($q.Answered) { $item.ForeColor = [System.Drawing.Color]::DimGray } else { $item.Font = $boldFont }
        [void]$questionList.Items.Add($item)
        if ($keep -contains $q.Id) { $item.Selected = $true; $item.Focused = $true }
    }
    if (-not $questionList.Items.Count) {
        $empty = New-Object System.Windows.Forms.ListViewItem('  No questions yet. Type one above and press Enter.')
        $empty.ForeColor = [System.Drawing.SystemColors]::GrayText
        [void]$questionList.Items.Add($empty)
    }
    $questionList.EndUpdate()
    if ($questionList.SelectedItems.Count) { $questionList.SelectedItems[0].EnsureVisible() }
    Set-ColumnWidths $questionList $QuestionCols ($questionList.ClientSize.Width)
}

# Adds the question typed in the Questions page box
function Add-Question {
    $text = $qText.Text.Trim()
    if (-not $text) { $qText.Focus(); return }
    $same = @($script:Questions | Where-Object { -not $_.Answered -and ([string]$_.Title).Trim() -ieq $text })
    if ($same.Count) {
        $who = if ($same[0].Ask) { " (to ask $($same[0].Ask))" } else { '' }
        $msg = "You already have this question open$who, asked $(([datetime]$same[0].Created).ToString('ddd M/d')).`n`nAdd it again anyway?"
        if ([System.Windows.Forms.MessageBox]::Show($msg, 'Question already open', 'YesNo', 'Information') -ne 'Yes') {
            $script:SelectQuestionId = $same[0].Id; Request-Refresh; return
        }
    }
    $q = [pscustomobject]@{
        Id = [guid]::NewGuid().ToString(); Kind = 'Question'; Title = $text; Ask = $qAsk.Text.Trim()
        Notes = ''; Answered = $false; AnsweredDate = $null; Created = (Get-Date).ToString('yyyy-MM-dd')
    }
    [void]$script:Questions.Add((Repair-Question $q))
    $script:SelectQuestionId = $q.Id
    Save-Data
    $qText.Clear(); $qText.Focus()                                     # keep "Who to ask" for the next one
    Request-Refresh
}

# Marks the selected questions answered / open
function Toggle-Answered {
    $sel = @(Get-SelectedQuestions)
    if (-not $sel.Count) { $statusLabel.Text = 'Select a question first.'; return }
    foreach ($q in $sel) {
        $q.Answered = -not [bool]$q.Answered
        $q.AnsweredDate = if ($q.Answered) { (Get-Date).ToString('yyyy-MM-dd') } else { $null }
        Sync-LaterCopies $q 'Questions' @('Answered', 'AnsweredDate')
    }
    Save-Data; Request-Refresh
}

# Deletes the selected questions (after asking)
function Remove-Questions {
    $sel = @(Get-SelectedQuestions)
    if (-not $sel.Count) { $statusLabel.Text = 'Select a question first.'; return }
    if ([System.Windows.Forms.MessageBox]::Show("Delete $($sel.Count) question(s) and their answers?", 'Confirm', 'YesNo', 'Question') -ne 'Yes') { return }
    foreach ($w in @($script:Weeks.Values)) {
        for ($i = $w.Questions.Count - 1; $i -ge 0; $i--) {
            foreach ($q in $sel) { if ([object]::ReferenceEquals($w.Questions[$i], $q)) { $w.Questions.RemoveAt($i); break } }
        }
    }
    Save-Data; Request-Refresh
}

# Edits the text of the selected question
function Edit-QuestionText {
    $sel = @(Get-SelectedQuestions); if (-not $sel.Count) { return }
    $q = $sel[0]
    $new = [Microsoft.VisualBasic.Interaction]::InputBox('Question:', 'Edit question', [string]$q.Title)
    if ($new -and $new.Trim()) { $q.Title = $new.Trim(); Save-Data; Request-Refresh }
}

# Edits "who to ask" for the selected questions
function Edit-QuestionAsk {
    $sel = @(Get-SelectedQuestions); if (-not $sel.Count) { return }
    $new = [Microsoft.VisualBasic.Interaction]::InputBox('Who to ask (leave empty for no one):', 'Who to ask', [string]$sel[0].Ask)
    foreach ($q in $sel) { $q.Ask = $new.Trim() }
    Save-Data; Request-Refresh
}

# Show the selected question (and its answer box) in the pane on the right
function Update-QuestionDetails {
    $sel = @(Get-SelectedQuestions)
    if ($sel.Count -eq 1) {
        if (-not [object]::ReferenceEquals($script:DetailsTask, $sel[0])) { Show-Details $sel[0] }
    } elseif ($sel.Count -gt 1) {
        Show-Details $null "$($sel.Count) questions selected" 'Select a single question to see and write its answer.'
    }
}

# Right-click menu for questions
$qMenu = New-Object System.Windows.Forms.ContextMenuStrip
$qMiToggle = New-MenuItem 'Mark answered' { Toggle-Answered }
$qMenu.Items.AddRange(@(
    (New-MenuItem 'View / edit all details...' { $o = @(Get-SelectedQuestions)[0]; if ($o) { Show-ItemEditor $o } }),
    (New-Object System.Windows.Forms.ToolStripSeparator),
    $qMiToggle,
    (New-MenuItem 'Write answer' { Update-QuestionDetails; if ($detNotes.Enabled) { $detNotes.Focus(); $detNotes.SelectionStart = $detNotes.TextLength } }),
    (New-Object System.Windows.Forms.ToolStripSeparator),
    (New-MenuItem 'Edit question...' { Edit-QuestionText }),
    (New-MenuItem 'Who to ask...' { Edit-QuestionAsk }),
    (New-Object System.Windows.Forms.ToolStripSeparator),
    (New-MenuItem 'Delete' { Remove-Questions })
))
$qMenu.Add_Opening({
    $sel = @(Get-SelectedQuestions)
    if (-not $sel.Count) { $_.Cancel = $true; return }
    $qMiToggle.Text = if (@($sel | Where-Object { -not $_.Answered }).Count) { 'Mark answered' } else { 'Mark as open again' }
})

$questionList.ContextMenuStrip = $qMenu
# Selecting a question in the report shows it (and its answer) on the right too
$reportList.Add_SelectedIndexChanged({
    if ($reportList.SelectedItems.Count -eq 1 -and $reportList.SelectedItems[0].Tag -and $reportList.SelectedItems[0].Tag.Kind -eq 'Question') {
        $q = $reportList.SelectedItems[0].Tag
        if (-not [object]::ReferenceEquals($script:DetailsTask, $q)) { Show-Details $q }
    }
})
Enable-DetailsDraw $questionList                                       # grey answer preview after each question
$questionList.Add_SelectedIndexChanged({ Update-QuestionDetails })
$questionList.Add_DoubleClick({ Invoke-DoubleClick -Question })
$questionList.Add_Resize({ Set-ColumnWidths $questionList $QuestionCols ($questionList.ClientSize.Width) })
$questionList.Add_KeyDown({
    $e = $_
    switch ($e.KeyCode) {
        'Space'  { $e.Handled = $true; $e.SuppressKeyPress = $true; Toggle-Answered }
        'Delete' { $e.Handled = $true; Remove-Questions }
        'F2'     { $e.Handled = $true; Edit-QuestionText }
    }
})
$qAddBtn.Add_Click({ Add-Question })
$qShowAnswered.Add_CheckedChanged({ Request-Refresh })
# Enter in the question boxes adds the question (instead of a task)
foreach ($box in @($qText, $qAsk)) {
    $box.Add_Enter({ $form.AcceptButton = $qAddBtn })
    $box.Add_Leave({ $form.AcceptButton = $addBtn })
}
$script:SelectQuestionId = $null

# =====================================================================
#  On Leave
# =====================================================================
function Get-LeaveDays($leave) {                                      # All day = 1, AM or PM = 0.5
    $n = 0.0
    foreach ($e in @($leave.Values)) { if ($e.Part -eq 'All day') { $n += 1 } elseif ($e.Part -in 'AM', 'PM') { $n += 0.5 } }
    $n
}

# Leave days as text: "1 day", "2.5 days" (-Short: just the number)
function Format-LeaveDays([double]$n, [switch]$Short) {
    $num = if ($n -eq [math]::Floor($n)) { [string][int]$n } else { $n.ToString('0.#') }
    if ($Short) { $num } elseif ($n -eq 1) { '1 day' } else { "$num days" }
}

# The date key (yyyy-MM-dd) of a weekday in the week on screen (1 = Monday)
function Get-LeaveDateKey([int]$offset) { ([datetime]$script:ViewWeek).AddDays($offset).ToString('yyyy-MM-dd') }

# The leave record for a weekday in the week on screen (-Create makes one)
function Get-LeaveEntry([int]$offset, [switch]$Create) {
    $k = Get-LeaveDateKey $offset
    if (-not $script:Leave.ContainsKey($k)) {
        if (-not $Create) { return $null }
        $script:Leave[$k] = @{ Part = ''; Note = '' }
    }
    $script:Leave[$k]
}

# Sets a weekday to Working / AM / PM / All day
function Set-LeaveDay([int]$offset, [string]$part) {
    $e = Get-LeaveEntry $offset -Create
    $e.Part = if ($part -eq 'Working') { '' } else { $part }
    Save-Data; Update-LeaveTotal; Update-Status
}

# Saves the note typed for a weekday (shortly after typing stops)
function Set-LeaveNote([int]$offset, [string]$text) {
    $e = Get-LeaveEntry $offset -Create
    $e.Note = $text
    $script:NotesDirty = $true                                         # saved shortly after you stop typing
    $notesTimer.Stop(); $notesTimer.Start()
}

# Updates the "On leave this week" total
function Update-LeaveTotal {
    $n = Get-LeaveDays $script:Leave
    $leaveTotal.Text = if ($n) { "On leave this week: $(Format-LeaveDays $n)" } else { 'No leave this week.' }
}

# Rebuilds the On Leave page for the week on screen
function Refresh-Leave {
    if (-not $script:ViewWeek) { return }
    $script:LoadingLeave = $true
    $leaveHead.Text = 'On leave: week of ' + (Format-WeekRange $script:ViewWeek)
    foreach ($r in $script:LeaveRows) {
        $d = ([datetime]$script:ViewWeek).AddDays($r.Offset)
        $r.Day.Text = $d.ToString('ddd M/d')
        $e = Get-LeaveEntry $r.Offset
        $part = if ($e -and $e.Part) { [string]$e.Part } else { 'Working' }
        foreach ($p in $LeaveParts) { $r.Radios[$p].Checked = ($p -eq $part) }
        $r.Note.Text = if ($e) { [string]$e.Note } else { '' }
    }
    $script:LoadingLeave = $false
    Update-LeaveTotal
}

$leaveAllBtn.Add_Click({
    $reason = $leaveReason.Text.Trim()
    for ($i = 1; $i -le 5; $i++) {
        $e = Get-LeaveEntry $i -Create
        $e.Part = 'All day'
        if ($reason -and -not ([string]$e.Note).Trim()) { $e.Note = $reason }
    }
    Save-Data; Refresh-Leave; Update-Status
})
$leaveClearBtn.Add_Click({
    if (-not (Get-LeaveDays $script:Leave) -and -not @($script:Leave.Values | Where-Object { $_.Note }).Count) { return }
    if ([System.Windows.Forms.MessageBox]::Show('Clear all leave (and notes) for this week?', 'Clear week', 'YesNo', 'Question') -ne 'Yes') { return }
    for ($i = 1; $i -le 5; $i++) { $script:Leave.Remove((Get-LeaveDateKey $i)) }
    Save-Data; Refresh-Leave; Update-Status
})

# Leave days in a report period, from every week
function Get-LeaveForRange($r) {
    $out = @()
    foreach ($k in @($script:Weeks.Keys)) {
        foreach ($dk in @($script:Weeks[$k].Leave.Keys)) {
            $e = $script:Weeks[$k].Leave[$dk]
            if ($e.Part -and (Test-InRange $dk $r)) {
                $out += [pscustomobject]@{ Kind = 'Leave'; Date = [datetime]$dk; Part = [string]$e.Part; Notes = [string]$e.Note; Title = ([datetime]$dk).ToString('ddd M/d') }
            }
        }
    }
    @($out | Sort-Object Date)
}

# =====================================================================
#  "View / edit all details": every field of a task, comment, question or project, all editable
# =====================================================================
function Get-ItemKind($o) {
    if ($o.Kind -eq 'Question') { return 'Question' }
    if ($o.PSObject.Properties.Name -contains 'Name' -and $o.PSObject.Properties.Name -contains 'Status') { return 'Project' }
    if ($o.IsComment) { return 'Comment' }
    'Task'
}

# Which fields the "View / edit all details" window shows for each kind of item
function Get-EditorFields([string]$kind) {
    $sections = @($script:Sections)
    switch ($kind) {
        'Question' { return @(
            @{ Prop = 'Title'; Label = 'Question'; Type = 'text' }
            @{ Prop = 'Ask'; Label = 'Who to ask'; Type = 'text' }
            @{ Prop = 'Answered'; Label = 'Answered'; Type = 'bool' }
            @{ Prop = 'AnsweredDate'; Label = 'Answered on'; Type = 'date'; Optional = $true }
            @{ Prop = 'Created'; Label = 'Asked on'; Type = 'date' }
            @{ Prop = 'Notes'; Label = 'Answer'; Type = 'multiline' }) }
        'Project' { return @(
            @{ Prop = 'Name'; Label = 'Name'; Type = 'text' }
            @{ Prop = 'Status'; Label = 'Status'; Type = 'combo'; Items = @('Active', 'On hold', 'Completed') }
            @{ Prop = 'Due'; Label = 'Due date'; Type = 'date'; Optional = $true }
            @{ Prop = 'Created'; Label = 'Created on'; Type = 'date' }
            @{ Prop = 'Notes'; Label = 'Notes'; Type = 'multiline' }) }
        'Comment' { return @(
            @{ Prop = 'Title'; Label = 'Comment'; Type = 'text' }
            @{ Prop = 'Section'; Label = 'Section'; Type = 'combo'; Items = $sections }
            @{ Prop = 'Created'; Label = 'Added on'; Type = 'date' }
            @{ Prop = 'Notes'; Label = 'Details'; Type = 'multiline' }) }
    }
    @(
        @{ Prop = 'Title'; Label = 'Task'; Type = 'text' }
        @{ Prop = 'Section'; Label = 'Section'; Type = 'combo'; Items = $sections }
        @{ Prop = 'ProjectId'; Label = 'Project'; Type = 'project' }
        @{ Prop = 'Priority'; Label = 'Priority'; Type = 'combo'; Items = @('Critical', 'High', 'Normal', 'Low') }
        @{ Prop = 'Due'; Label = 'Due date'; Type = 'date'; Optional = $true }
        @{ Prop = 'Repeat'; Label = 'Repeats'; Type = 'combo'; Items = $RepeatChoices }
        @{ Prop = 'Done'; Label = 'Completed'; Type = 'bool' }
        @{ Prop = 'DoneDate'; Label = 'Completed on'; Type = 'date'; Optional = $true }
        @{ Prop = 'Transferred'; Label = 'Transferred'; Type = 'bool' }
        @{ Prop = 'TransferredTo'; Label = 'Transferred to'; Type = 'text' }
        @{ Prop = 'SnoozeUntil'; Label = 'Snoozed until'; Type = 'datetime'; Optional = $true }
        @{ Prop = 'Created'; Label = 'Added on'; Type = 'date' }
        @{ Prop = 'Notes'; Label = 'Details'; Type = 'multiline' }
    )
}

# The "View / edit all details" window: edit every field, then keep related fields consistent
function Show-ItemEditor($obj) {
    if (-not $obj) { return }
    $kind   = Get-ItemKind $obj
    $fields = @(Get-EditorFields $kind)
    foreach ($f in $fields) { if ($obj.PSObject.Properties.Name -notcontains $f.Prop) { $obj | Add-Member -NotePropertyName $f.Prop -NotePropertyValue $null } }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "$kind - all details"; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.BackColor = [System.Drawing.Color]::White

    $controls = @{}
    $projIds = @($null)
    $y = 16
    foreach ($f in $fields) {
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $f.Label; $lbl.AutoSize = $false; $lbl.Size = New-Object System.Drawing.Size(120, 24)
        $lbl.Location = New-Object System.Drawing.Point(16, ($y + 3)); $lbl.ForeColor = $secText
        $dlg.Controls.Add($lbl)
        $val = $obj.($f.Prop)
        switch ($f.Type) {
            'text' {
                $c = New-Object System.Windows.Forms.TextBox
                $c.Width = 380; $c.Text = [string]$val; $h = 26
            }
            'multiline' {
                $c = New-Object System.Windows.Forms.TextBox
                $c.Multiline = $true; $c.AcceptsReturn = $true; $c.ScrollBars = 'Vertical'
                $c.Size = New-Object System.Drawing.Size(380, 150); $c.Text = [string]$val; $h = 156
            }
            'combo' {
                $c = New-Object System.Windows.Forms.ComboBox
                $c.DropDownStyle = 'DropDownList'; $c.Width = 240
                [void]$c.Items.AddRange([object[]]@($f.Items))
                $want = if ($f.Prop -eq 'Repeat' -and -not $val) { 'Does not repeat' } else { [string]$val }
                if ($want -and -not $c.Items.Contains($want)) { [void]$c.Items.Add($want) }
                if ($want) { $c.SelectedItem = $want } elseif ($c.Items.Count) { $c.SelectedIndex = 0 }
                $h = 26
            }
            'project' {
                $c = New-Object System.Windows.Forms.ComboBox
                $c.DropDownStyle = 'DropDownList'; $c.Width = 240
                [void]$c.Items.Add('(No project)')
                foreach ($p in @($script:Projects | Sort-Object Name)) { [void]$c.Items.Add([string]$p.Name); $projIds += $p.Id }
                $i = [array]::IndexOf($projIds, $val)
                $c.SelectedIndex = if ($val -and $i -gt 0) { $i } else { 0 }
                $h = 26
            }
            'bool' {
                $c = New-Object System.Windows.Forms.CheckBox
                $c.Text = ''; $c.AutoSize = $true; $c.Checked = [bool]$val; $h = 26
            }
            { $_ -in 'date', 'datetime' } {
                $c = New-Object System.Windows.Forms.DateTimePicker
                $c.Format = 'Custom'
                $c.CustomFormat = if ($f.Type -eq 'datetime') { 'ddd M/d/yyyy   h:mm tt' } else { 'ddd M/d/yyyy' }
                $c.Width = 240
                if ($f.Optional) { $c.ShowCheckBox = $true }
                if ($val) { try { $c.Value = [datetime]$val } catch { } } else { $c.Value = (Get-Date).Date }
                if ($f.Optional) { $c.Checked = [bool]$val }
                $h = 26
            }
        }
        $c.Location = New-Object System.Drawing.Point(140, $y)
        $dlg.Controls.Add($c)
        $controls[$f.Prop] = $c
        $y += $h + 8
    }
    $hint = New-Object System.Windows.Forms.Label
    $hint.Text = 'Untick a date to leave it empty.'; $hint.AutoSize = $true
    $hint.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120); $hint.Location = New-Object System.Drawing.Point(140, $y)
    $dlg.Controls.Add($hint)
    $y += 30

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'Save'; $ok.Width = 90; $ok.DialogResult = 'OK'; $ok.Location = New-Object System.Drawing.Point(334, $y)
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'; $cancel.Width = 90; $cancel.DialogResult = 'Cancel'; $cancel.Location = New-Object System.Drawing.Point(430, $y)
    Set-FlatButton $ok -Primary; Set-FlatButton $cancel
    $dlg.Controls.AddRange(@($ok, $cancel)); $dlg.CancelButton = $cancel
    $dlg.ClientSize = New-Object System.Drawing.Size(540, ($y + 44))

    $answer = $dlg.ShowDialog($form)
    if ($answer -ne 'OK') { $dlg.Dispose(); return }

    $wasDone = [bool]$obj.Done; $wasAnswered = [bool]$obj.Answered; $oldSnooze = $obj.SnoozeUntil
    foreach ($f in $fields) {
        $c = $controls[$f.Prop]
        switch ($f.Type) {
            'text'      { $v = $c.Text.Trim(); if ($f.Prop -in 'Title', 'Name' -and -not $v) { $v = $obj.($f.Prop) } }
            'multiline' { $v = $c.Text }
            'combo'     { $v = [string]$c.SelectedItem; if ($f.Prop -eq 'Repeat' -and $v -eq 'Does not repeat') { $v = $null } }
            'project'   { $v = if ($c.SelectedIndex -gt 0) { $projIds[$c.SelectedIndex] } else { $null } }
            'bool'      { $v = [bool]$c.Checked }
            'date'      { $v = if ($f.Optional -and -not $c.Checked) { $null } else { $c.Value.ToString('yyyy-MM-dd') } }
            'datetime'  { $v = if ($f.Optional -and -not $c.Checked) { $null } else { $c.Value.ToString('yyyy-MM-ddTHH:mm:ss') } }
        }
        $obj.($f.Prop) = $v
    }
    $dlg.Dispose()

    # Keep the related fields consistent
    switch ($kind) {
        'Task' {
            if ($obj.DoneDate -and -not $obj.Done) { $obj.Done = $true }   # a "Completed on" date means it's completed
            if ($obj.Transferred -or $obj.TransferredTo) { $obj.Transferred = $true; $obj.Done = $true }   # a transfer is completed
            if (-not $obj.Done) { $obj.Transferred = $false; $obj.TransferredTo = $null }
            if ($obj.Done) {
                if (-not $obj.DoneDate) { $obj.DoneDate = (Get-Date).ToString('yyyy-MM-dd') }
                $obj.SnoozeUntil = $null
                $obj | Add-Member -NotePropertyName Missed -NotePropertyValue $false -Force
            } else { $obj.DoneDate = $null }
            if ($obj.SnoozeUntil -ne $oldSnooze) { $obj | Add-Member -NotePropertyName AutoSnooze -NotePropertyValue $false -Force }
            if ($obj.Repeat -and -not $obj.Due) { $obj.Due = (Get-Date).ToString('yyyy-MM-dd') }
            if ($obj.Done -and -not $wasDone -and -not $obj.Transferred -and $obj.Repeat -and -not $obj.NextId) { [void](New-NextOccurrence $obj) }
            if ($obj.Section -and $script:Sections -notcontains $obj.Section) { [void]$script:Sections.Add([string]$obj.Section) }
            Sync-LaterCopies $obj 'Tasks' @('Done', 'DoneDate', 'SnoozeUntil', 'NextId', 'Transferred', 'TransferredTo')
        }
        'Comment' { }
        'Question' {
            if ($obj.AnsweredDate -and -not $obj.Answered) { $obj.Answered = $true }
            if ($obj.Answered) { if (-not $obj.AnsweredDate) { $obj.AnsweredDate = (Get-Date).ToString('yyyy-MM-dd') } }
            else { $obj.AnsweredDate = $null }
            Sync-LaterCopies $obj 'Questions' @('Answered', 'AnsweredDate')
        }
        'Project' { Refresh-ProjectCombo }
    }
    Save-Data
    if ([object]::ReferenceEquals($script:DetailsTask, $obj)) { $script:LoadingDetails = $true; $detNotes.Text = [string]$obj.Notes; $script:LoadingDetails = $false }
    Request-Refresh
    $statusLabel.Text = "$kind updated."
}

# The item under a context menu: the first selected row of the list it was opened on
function Get-MenuItemTag($menu) {
    $src = $menu.SourceControl
    if ($src -is [System.Windows.Forms.ListView] -and $src.SelectedItems.Count) { return $src.SelectedItems[0].Tag }
    $null
}

# Rebuilds every page (normally called through Request-Refresh)
function Refresh-All { Refresh-Main; Refresh-Projects; Refresh-Questions; Refresh-Leave; Refresh-Snoozed; Refresh-Report; Update-Status; Sync-Details }

# =====================================================================
#  Details pane
# =====================================================================
function Set-DetailLabels($t) {
    if ($t.Kind -eq 'Question') {                                      # a question: its answer goes in the box below
        $detTitle.Text = [string]$t.Title
        $bits = @()
        if ($t.Ask)     { $bits += "Who to ask: $($t.Ask)" }
        $bits += if ($t.Answered) { 'Answered' + $(if ($t.AnsweredDate) { ': ' + ([datetime]$t.AnsweredDate).ToString('M/d/yyyy') } else { '' }) } else { 'Status: Open' }
        if ($t.Created) { $bits += 'Asked: ' + ([datetime]$t.Created).ToString('M/d/yyyy') }
        $detInfo.Text = $bits -join "`n"
        $detNotesLbl.Text = 'Answer'
        Layout-Details
        return
    }
    if ($t.IsComment) {                                                # a comment: just where it is and when it was added
        $detTitle.Text = [string]$t.Title
        $bits = @('Comment', "Section: $($t.Section)")
        if ($t.Created) { $bits += 'Added: ' + ([datetime]$t.Created).ToString('M/d/yyyy') }
        $detInfo.Text = $bits -join "`n"
        $detNotesLbl.Text = 'Details'
        Layout-Details
        return
    }
    $detNotesLbl.Text = 'Details'
    $repeatText = if ($t.Repeat) { "Repeats: $($t.Repeat)" } else { $null }
    $detTitle.Text = [string]$t.Title
    $bits = @("Section: $($t.Section)", "Priority: $($t.Priority)")
    $proj = Get-Project $t.ProjectId
    if ($proj) { $bits += "Project: $($proj.Name)" }
    if ($t.Due)         { $bits += 'Due: ' + ([datetime]$t.Due).ToString('ddd M/d/yyyy') }
    if ($repeatText)    { $bits += $repeatText }
    if ($t.SnoozeUntil) { $bits += 'Snoozed until: ' + ([datetime]$t.SnoozeUntil).ToString('ddd M/d  h:mm tt') }
    if ($t.Transferred) { $bits += (Get-TransferText $t) + $(if ($t.DoneDate) { ': ' + ([datetime]$t.DoneDate).ToString('M/d/yyyy') } else { '' }) }
    elseif ($t.Done)    { $bits += 'Completed' + $(if ($t.DoneDate) { ': ' + ([datetime]$t.DoneDate).ToString('M/d/yyyy') } else { '' }) }
    if ($t.Created)     { $bits += 'Added: ' + ([datetime]$t.Created).ToString('M/d/yyyy') }
    $detInfo.Text = $bits -join "`n"
    Layout-Details
}

# Shows a task/comment/question in the details pane on the right (or a message if none)
function Show-Details($t, [string]$heading = 'No task selected', [string]$message = 'Select a task to see and add its details.') {
    Save-Notes
    $script:DetailsTask = $t
    $script:LoadingDetails = $true
    $has = [bool]$t
    foreach ($c in @($detInfo, $detDivider, $detGap, $detNotesLbl, $detNotesHost, $detSavedLbl)) { $c.Visible = $has }
    $detEmpty.Visible = -not $has
    if ($has) {
        Set-DetailLabels $t
        $detNotes.Enabled = $true
        $detNotes.Text = [string]$t.Notes
    } else {
        $detTitle.Text = $heading
        $detEmpty.Text = $message
        $detNotes.Text = ''; $detNotes.Enabled = $false
    }
    $script:LoadingDetails = $false
    Layout-Details
}

# Follows the selection on task lists to the details pane
function Update-DetailsFromSelection {
    $sel = @(Get-SelectedTasks)
    if ($sel.Count -eq 1) {
        if (-not $script:DetailsTask -or $script:DetailsTask.Id -ne $sel[0].Id) { Show-Details $sel[0] }
    } elseif ($sel.Count -gt 1) {
        Show-Details $null "$($sel.Count) tasks selected" 'Select a single task to see and edit its details.'
    }
}

# After a refresh: keep showing the same task (with updated info), or clear it if it was deleted
function Sync-Details {
    if (-not $script:DetailsTask) { return }
    $id = $script:DetailsTask.Id
    $t = @($script:Tasks | Where-Object { $_.Id -eq $id })[0]
    if (-not $t) {   # a task from another week (opened from Projects or Reports), or a question, is still fine to show
        foreach ($w in @($script:Weeks.Values)) {
            foreach ($x in @($w.Tasks) + @($w.Questions)) { if ([object]::ReferenceEquals($x, $script:DetailsTask)) { $t = $x; break } }
            if ($t) { break }
        }
    }
    if ($t) { $script:DetailsTask = $t; Set-DetailLabels $t } else { Show-Details $null }
}

# Save typed notes and update that task's row (title marker and hover preview) without rebuilding the lists
function Save-Notes {
    if (-not $script:NotesDirty) { return }
    $script:NotesDirty = $false
    $notesTimer.Stop()
    Save-Data
    $t = $script:DetailsTask
    if (-not $t) { return }
    foreach ($l in @($script:MainLists) + @($snoozeList, $projTaskList, $reportList, $questionList)) {
        foreach ($it in $l.Items) {
            if ($it.Tag.Id -eq $t.Id) { $it.Text = Get-RowTitle $t; $it.ToolTipText = Get-NotePreview $t; $l.Invalidate($it.Bounds) }
        }
    }
}

$detNotes.Add_TextChanged({
    if ($script:LoadingDetails -or -not $script:DetailsTask) { return }
    $wasEmpty = -not ([string]$script:DetailsTask.Notes).Trim()
    $script:DetailsTask.Notes = $detNotes.Text
    # A question gets marked answered as soon as you start writing its answer
    # (you can still mark it open again afterwards; it won't flip back while you keep typing)
    $q = $script:DetailsTask
    if ($q.Kind -eq 'Question' -and -not $q.Answered -and $wasEmpty -and $detNotes.Text.Trim()) {
        $q.Answered = $true
        $q.AnsweredDate = (Get-Date).ToString('yyyy-MM-dd')
        Sync-LaterCopies $q 'Questions' @('Answered', 'AnsweredDate')
        Save-Data; Request-Refresh
        $statusLabel.Text = 'Marked as answered. Right-click the question to mark it open again.'
    }
    $script:NotesDirty = $true
    $notesTimer.Stop(); $notesTimer.Start()
})
$detNotes.Add_Leave({ Save-Notes })

# =====================================================================
#  Events
# =====================================================================
# ---------------------------------------------------------------------
#  Duplicate check: if an open task already has this name, say where it is
#  and let the person add it anyway, jump to the existing one, or cancel.
# ---------------------------------------------------------------------
function Confirm-NewTask([string]$title) {
    $existing = @($script:Tasks | Where-Object { -not $_.Done -and -not $_.IsComment -and -not $_.Missed -and ([string]$_.Title).Trim() -ieq $title })
    if (-not $existing.Count) { return $true }
    $t = $existing[0]

    $facts = @("Section: $($t.Section)", "Priority: $($t.Priority)")
    if ($t.Due) { $facts += 'Due: ' + ([datetime]$t.Due).ToString('ddd M/d/yyyy') }
    $proj = Get-Project $t.ProjectId
    if ($proj) { $facts += "Project: $($proj.Name)" }
    if (Test-Snoozed $t) { $facts += 'Snoozed until ' + ([datetime]$t.SnoozeUntil).ToString('ddd M/d h:mm tt') }
    if ($t.Created) { $facts += 'Added: ' + ([datetime]$t.Created).ToString('M/d/yyyy') }
    $more = if ($existing.Count -gt 1) { "`n(You have $($existing.Count) open tasks with this name. This is the first one.)" } else { '' }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'This task already exists'; $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.Font = $form.Font; $dlg.BackColor = [System.Drawing.Color]::White
    $dlg.ClientSize = New-Object System.Drawing.Size(440, 250)

    $head = New-Object System.Windows.Forms.Label
    $head.Location = New-Object System.Drawing.Point(18, 16); $head.Size = New-Object System.Drawing.Size(404, 46)
    $head.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
    $head.Text = "You already have an open task called `"$($t.Title)`"."
    $body = New-Object System.Windows.Forms.Label
    $body.Location = New-Object System.Drawing.Point(18, 64); $body.Size = New-Object System.Drawing.Size(404, 120)
    $body.ForeColor = [System.Drawing.Color]::FromArgb(70, 80, 95)
    $body.Text = ($facts -join "`n") + $more + "`n`nDo you want to add another task with the same name?"

    $addAnyway = New-Object System.Windows.Forms.Button
    $addAnyway.Text = 'Add anyway'; $addAnyway.Width = 100; $addAnyway.DialogResult = 'Yes'
    $showIt = New-Object System.Windows.Forms.Button
    $showIt.Text = 'Show existing task'; $showIt.Width = 140; $showIt.DialogResult = 'No'
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Cancel'; $cancel.Width = 90; $cancel.DialogResult = 'Cancel'
    Set-FlatButton $showIt -Primary; Set-FlatButton $addAnyway; Set-FlatButton $cancel
    $showIt.Location    = New-Object System.Drawing.Point(18, 204)
    $addAnyway.Location = New-Object System.Drawing.Point(226, 204)
    $cancel.Location    = New-Object System.Drawing.Point(332, 204)

    $dlg.Controls.AddRange(@($head, $body, $showIt, $addAnyway, $cancel))
    $dlg.AcceptButton = $showIt; $dlg.CancelButton = $cancel
    $answer = $dlg.ShowDialog($form)
    $dlg.Dispose()

    switch ([string]$answer) {
        'Yes' { return $true }
        'No'  { Open-Task $t; $titleBox.Clear(); return $false }
        default { $titleBox.Focus(); $titleBox.SelectAll(); return $false }
    }
}

$addBtn.Add_Click({
    $title = $titleBox.Text.Trim()
    if (-not $title) { $titleBox.Focus(); return }
    $section = if ($sectionBox.SelectedItem) { [string]$sectionBox.SelectedItem } else { [string]$script:Sections[0] }
    if ($commentChk.Checked) {                                         # a comment: just text in a section
        [void]$script:Tasks.Add((Repair-Task ([pscustomobject]@{
            Id = [guid]::NewGuid().ToString(); Title = $title; Section = $section; IsComment = $true
            Priority = $null; Due = $null; Done = $false; DoneDate = $null; SnoozeUntil = $null; Notes = ''
            ProjectId = $null; Repeat = $null; NextId = $null; AutoSnooze = $false; Created = (Get-Date).ToString('yyyy-MM-dd')
        })))
        Expand-SectionPath $section
        if (-not $showComments.Checked) { $showComments.Checked = $true }
        Save-Data
        $titleBox.Clear()
        if ($tabs.SelectedTab -ne $mainTab) { $tabs.SelectedTab = $mainTab }
        Request-Refresh; $titleBox.Focus()
        return
    }
    if (-not (Confirm-NewTask $title)) { return }
    $due = if ($duePicker.Checked) { $duePicker.Value.ToString('yyyy-MM-dd') } else { $null }
    [void]$script:Tasks.Add((Repair-Task ([pscustomobject]@{
        Id          = [guid]::NewGuid().ToString()
        Title       = $title
        Section     = $section
        Priority    = [string]$prio.SelectedItem
        Due         = $due
        Done        = $false
        DoneDate    = $null
        SnoozeUntil = $null
        Notes       = ''
        ProjectId   = $(if ($projectBox.SelectedIndex -gt 0) { $script:ProjectComboIds[$projectBox.SelectedIndex] } else { $null })
        Repeat      = $(if ($repeatBox.SelectedIndex -gt 0) { [string]$repeatBox.SelectedItem } else { $null })
        NextId      = $null
        Created     = (Get-Date).ToString('yyyy-MM-dd')
    })))
    Expand-SectionPath $section                                                         # show where it went
    Save-Data
    $titleBox.Clear(); $duePicker.Checked = $false; $prio.SelectedItem = 'Normal'; $repeatBox.SelectedIndex = 0
    if ($tabs.SelectedTab -eq $snoozeTab) { $tabs.SelectedTab = $mainTab }   # stay on Projects if adding from there
    Request-Refresh
    $titleBox.Focus()
})

$addSectionBtn.Add_Click({ Show-SectionManager })
$doneBtn.Add_Click({ if ($tabs.SelectedTab -eq $questionTab) { Toggle-Answered } else { Toggle-Done } })
$snoozeBtn.Add_Click({ $snoozeMenu.Show($snoozeBtn, 0, $snoozeBtn.Height) })
$unsnoozeBtn.Add_Click({ Unsnooze-Selected })
$delBtn.Add_Click({ if ($tabs.SelectedTab -eq $questionTab) { Remove-Questions } else { Remove-Selected } })
$showDone.Add_CheckedChanged({ Request-Refresh })
$showSnoozed.Add_CheckedChanged({ Request-Refresh })
$showComments.Add_CheckedChanged({ Request-Refresh })
$search.Add_TextChanged({ Request-Refresh })
$groupBox.Add_SelectedIndexChanged({
    if ($script:GroupBy -ne [string]$groupBox.SelectedItem) {
        $script:GroupBy = [string]$groupBox.SelectedItem
        Save-Data; Request-Refresh
    }
})

Connect-ListEvents $snoozeList
Connect-ListEvents $projTaskList
Connect-ListEvents $reportList
foreach ($lv in @($snoozeList, $projTaskList, $reportList)) { Enable-DetailsDraw $lv }
$periodBox.Add_SelectedIndexChanged({ Refresh-Report })
$onlyDone.Add_CheckedChanged({ Refresh-Report })
$reportGroupBox.Add_SelectedIndexChanged({ Refresh-Report })
$reportDetailsBox.Add_SelectedIndexChanged({ Refresh-Report })
$repShowComments.Add_CheckedChanged({ Refresh-Report })
$repShowSnoozed.Add_CheckedChanged({ Refresh-Report })
# Re-wrap full details shortly after the report is resized
$reportWrapTimer = New-Object System.Windows.Forms.Timer
$reportWrapTimer.Interval = 300
$reportWrapTimer.Add_Tick({ $reportWrapTimer.Stop(); Refresh-Report })
$reportList.Add_Resize({ if ((Get-ReportDetailsMode) -eq 'Full') { $reportWrapTimer.Stop(); $reportWrapTimer.Start() } })
$copyReportBtn.Add_Click({ Copy-Report })
$exportReportBtn.Add_Click({ Export-Report })
$reportList.Add_Resize({ Set-ColumnWidths $reportList $ReportCols ($reportList.ClientSize.Width) })
$projList.Add_SelectedIndexChanged({ Refresh-ProjectTasks })
$projList.Add_DoubleClick({ Edit-Project })
$projMenu = New-Object System.Windows.Forms.ContextMenuStrip
$projMenu.Items.AddRange(@(
    (New-MenuItem 'View / edit all details...' { $p = Get-SelectedProject; if ($p) { Show-ItemEditor $p } }),
    (New-Object System.Windows.Forms.ToolStripSeparator),
    (New-MenuItem 'Edit project...' { Edit-Project }),
    (New-MenuItem 'Add task to project' { Add-TaskToSelectedProject }),
    (New-MenuItem 'Delete project' { Remove-Project })
))
$projMenu.Add_Opening({ if (-not (Get-SelectedProject)) { $_.Cancel = $true } })
$projList.ContextMenuStrip = $projMenu
$projList.Add_KeyDown({ if ($_.KeyCode -eq 'Delete') { Remove-Project } elseif ($_.KeyCode -eq 'F2') { Edit-Project } })
$projList.Add_Resize({ Resize-Projects })
$projTaskList.Add_Resize({ Resize-Projects })
$newProjBtn.Add_Click({ New-Project })
$editProjBtn.Add_Click({ Edit-Project })
$delProjBtn.Add_Click({ Remove-Project })
$addToProjBtn.Add_Click({ Add-TaskToSelectedProject })
$showDoneProj.Add_CheckedChanged({ Request-Refresh })
$snoozeList.Add_Resize({ Resize-Snoozed })
$mainFlow.Add_Resize({ Resize-Main })
Connect-WheelScroll $colHeader

$wakeTimer = New-Object System.Windows.Forms.Timer
$wakeTimer.Interval = 30000
$wakeTimer.Add_Tick({ Test-WeekRollover; Test-RepeatRollover; Wake-Snoozed; Test-DailyBriefing; Test-DailyBackup })

# Another copy was started: come to the front instead
$showTimer = New-Object System.Windows.Forms.Timer
$showTimer.Interval = 400
$showTimer.Add_Tick({
    if ($script:ShowSignal.WaitOne(0)) {
        if ($form.WindowState -eq 'Minimized') { $form.WindowState = 'Normal' }
        $form.Show(); $form.TopMost = $true; $form.Activate(); $form.TopMost = $false
        Show-Notice 'Task Manager' 'Task Manager is already open.'
    }
})
$showTimer.Start()

$script:ProjSplitSet = $false
$tabs.Add_SelectedIndexChanged({
    if ($tabs.SelectedTab -eq $projTab -and -not $script:ProjSplitSet) {
        try { $projSplit.SplitterDistance = [int]($projSplit.Height * 0.42); $script:ProjSplitSet = $true } catch { }
    }
    if ($tabs.SelectedTab -eq $reportTab) { Refresh-Report }       # keep "today" current if the app was left open
    if ($tabs.SelectedTab -eq $questionTab) { Update-QuestionDetails }
    Update-DetailsFromSelection
})

$form.Add_Shown({
    try {
        $split.Panel1MinSize = 450; $split.Panel2MinSize = 260
        $split.SplitterDistance = [Math]::Max(450, $split.Width - 340)
    } catch { }
    Fit-Tabs; Update-Nav; Update-BottomBar
    try { $projSplit.SplitterDistance = [int]($projSplit.Height * 0.42) } catch { }
    Show-Details $null
    Refresh-All
    Test-NewWeek                                                       # new week? offer to bring last week's work over
    Update-RepeatingTasks                                              # missed repeats -> this period's instance
    Test-DailyBackup                                                   # today's 6 AM backup, if it hasn't happened yet
    Update-BackupInfo
    $titleBox.Focus()
    Wake-Snoozed
    $overdue = @(Get-CurrentWeekTasks | Where-Object { -not (Test-Snoozed $_) -and (Get-TaskStatus $_) -eq 'Overdue' }).Count
    if ($overdue -gt 0) { Show-Notice 'Heads up' "You have $overdue overdue task(s)." }
    $wakeTimer.Start()
    if ($script:Settings.BriefingEnabled) {
        # Starting after today's briefing time counts as today's briefing, so it isn't shown twice
        if ((Get-Date) -ge (Get-Date).Date.Add((Get-BriefingTime))) {
            $script:Settings.LastBriefing = (Get-Date).ToString('yyyy-MM-dd'); Save-Data
        }
        Show-Briefing -Startup
    }
})

$form.Add_FormClosing({
    $wakeTimer.Stop(); $refreshTimer.Stop(); $notesTimer.Stop()
    Save-Data
    $tray.Visible = $false
})

# =====================================================================
#  Go
# =====================================================================
Load-Data
Use-Week (Get-ThisWeekKey)
$script:LastSeenWeek = Get-ThisWeekKey
Update-WeekNav
Refresh-SectionCombo
Refresh-ProjectCombo
Load-SettingsUi
Update-SnoozeMenus                                                     # labels follow the saved snooze time
$groupBox.SelectedItem = $script:GroupBy
if (-not $groupBox.SelectedItem) { $groupBox.SelectedIndex = 0; $script:GroupBy = 'Section' }
try {
    [void]$form.ShowDialog()
} finally {
    $showTimer.Stop()
    $tray.Dispose()
    $form.Dispose()
    try { $script:InstanceMutex.ReleaseMutex() } catch { }
    $script:InstanceMutex.Dispose(); $script:ShowSignal.Dispose()
}
