<#
.SYNOPSIS
    Searches scheduled tasks across many Windows servers in parallel, with filters you can combine.

.DESCRIPTION
    EASIEST WAY TO USE IT: edit config.json, then double-click Run-TaskFinder.bat. See README.txt.

    Settings come from config.json (next to this script, or the file given with -ConfigPath).
    Anything typed on the command line overrides the same setting in the config file.
    Every setting in config.json has a command-line parameter with the same name.

    A task is reported when it passes EVERY filter that is filled in.
    A filter with several values only needs one of them to match.
    Example:  RunAs = svc_a, svc_b  and  TriggerType = Daily   ->  (svc_a OR svc_b) AND Daily

    Filters on the task itself (fast, no file reads):
      TaskName       name or folder path            wildcards OK; plain text means "contains"
      RunAs          account the task runs as       e.g. svc_zl, DOMAIN\svc_*, SYSTEM
      Author         task author
      Command        program + arguments the task runs, e.g. *.bat, powershell*, *\Scripts\*
      TriggerType    Scheduled (any time-based trigger), Once, Daily, Weekly, Monthly, Boot, Logon,
                     Event, Idle, Registration, SessionState, None
      State          Enabled, Disabled, Running
      LastResult     Success, Failed, NeverRun
      RanWithinDays  N   last run was within N days
      NotRunInDays   N   has not run in N days (or never ran)

    Text search (slower, reads files):
      Text           searches the task's full definition AND the files it runs, through the admin
                     share (\\server\C$\...). It follows scripts that call other scripts
                     (bat -> ps1 -> config, handles %~dp0) up to MaxDepth levels. For a custom .exe
                     it searches the binary and the config files next to it.
                     Plain text by default; Regex for regular expressions; CaseSensitive available.
      DeepScan       with Text, also searches script files on DeepScanDrives that no task references.

    With no filters it lists every task.

    Each run writes a new folder under OutputDir (default: Results next to this script):
      Matches.csv        one row per task that passed all filters
      Evidence.csv       where each Text match was found (file, line, matching line)
      TaskInventory.csv  every task on every server scanned (whether or not it matched)
      ServerStatus.csv   per-server result
      Problems.csv       unreachable servers, access denied, missing script files, timeouts

    Requirements: Windows PowerShell 5.1+, an account with local admin on the target servers.
    Needs RPC (135); Text also needs SMB admin shares (445).

.EXAMPLE
    .\Find-ScheduledTask.ps1
    Uses config.json next to the script.
.EXAMPLE
    .\Find-ScheduledTask.ps1 -ConfigPath .\examples\find-vault-report.json
.EXAMPLE
    .\Find-ScheduledTask.ps1 -ConfigPath .\examples\find-vault-report.json -CheckOnly
    Shows what would be searched and checks the settings without scanning anything.
.EXAMPLE
    .\Find-ScheduledTask.ps1 -ComputerName SRV01,SRV02 -TaskName ZL
    Command-line values override config.json.
.EXAMPLE
    .\Find-ScheduledTask.ps1 -NoConfig -ServerListPath .\servers.txt -LastResult Failed -RanWithinDays 7 -PassThru | Out-GridView
#>
[CmdletBinding()]
param(
    # ---- settings file / how to run
    [string]$ConfigPath,
    [switch]$NoConfig,
    [switch]$CheckOnly,
    [switch]$AskBeforeStart,

    # ---- which servers (use one)
    [string]$ServerListPath,
    [string[]]$ComputerName,
    [switch]$FromAD,
    [string]$ADSearchBase,

    # ---- task filters (AND between settings, OR within one setting)
    [string[]]$TaskName,
    [string[]]$RunAs,
    [string[]]$Author,
    [string[]]$Command,
    [ValidateSet('Scheduled', 'Once', 'Daily', 'Weekly', 'Monthly', 'Boot', 'Logon', 'Event', 'Idle', 'Registration', 'SessionState', 'None')]
    [string[]]$TriggerType,
    [ValidateSet('Enabled', 'Disabled', 'Running')]
    [string[]]$State,
    [ValidateSet('Success', 'Failed', 'NeverRun')]
    [string[]]$LastResult,
    [int]$RanWithinDays = 0,
    [int]$NotRunInDays = 0,

    # ---- text search
    [Alias('SearchText', 'Content')]
    [string[]]$Text,
    [switch]$Regex,
    [switch]$CaseSensitive,
    [int]$MaxDepth = 3,
    [switch]$FolderScan,
    [int]$FolderScanMaxFiles = 200,
    [string[]]$ScanExtensions = @('bat', 'cmd', 'ps1', 'psm1', 'vbs', 'vbe', 'wsf', 'py', 'pl', 'sql', 'ini', 'cfg', 'config', 'txt', 'xml', 'json'),
    [switch]$DeepScan,
    [string[]]$DeepScanDrives = @('C', 'D', 'E'),
    [int]$DeepScanDepth = 4,
    [int]$DeepScanMaxFiles = 20000,

    # ---- general
    [switch]$IncludeMicrosoftTasks,
    [int]$Throttle = 48,
    [int]$TimeoutSeconds = 300,
    [string]$OutputDir,
    [string]$RunName,
    [switch]$OpenResults,
    [switch]$PassThru
)

$scriptDir = $PSScriptRoot

function Stop-WithProblem([string]$Message) {
    Write-Host ''
    Write-Host 'PROBLEM:' -ForegroundColor Red
    foreach ($line in ($Message -split "`n")) { Write-Host "  $line" -ForegroundColor Red }
    Write-Host ''
    exit 1
}

# ================================================================ settings file
# config.json is forgiving on purpose, because people will edit it in Notepad:
#   - lines starting with // or # are notes and are ignored
#   - single backslashes are fine (C:\Reports, DOMAIN\svc_account)
#   - a stray comma before } or ] is ignored
#   - keys starting with _ are ignored
#   - "" or [] means "not used"
function ConvertFrom-FriendlyJson([string]$Raw, [string]$Path) {
    $lines = @($Raw -split "`r?`n" | ForEach-Object { if ($_ -match '^\s*(//|#)') { '' } else { $_ } })
    $txt = $lines -join "`n"
    $txt = [regex]::Replace($txt, '\\\\|\\"|\\', [Text.RegularExpressions.MatchEvaluator] {
        param($m) if ($m.Value -eq '\') { '\\' } else { $m.Value } })
    $txt = [regex]::Replace($txt, ',(\s*[}\]])', '$1')
    try { return ($txt | ConvertFrom-Json -ErrorAction Stop) }
    catch {
        Stop-WithProblem ("The settings file has a typing mistake and can't be read:`n  $Path`n`n" +
            "Details: $($_.Exception.Message)`n`n" +
            "Usual causes:`n" +
            "  - a missing comma at the end of a line (every setting except the last needs one)`n" +
            "  - a missing double quote around text, e.g.  ""RunAs"": ""svc_zl""`n" +
            "  - a list written without square brackets, e.g.  [""ZL"", ""Vault""]")
    }
}

function Resolve-UserPath([string]$Path, [string[]]$Bases) {
    if ([IO.Path]::IsPathRooted($Path)) { return $Path }
    foreach ($b in $Bases) {
        if (-not $b) { continue }
        $candidate = Join-Path $b $Path
        if (Test-Path -LiteralPath $candidate) { return $candidate }
    }
    Join-Path $Bases[0] $Path
}

$settingNames = @(
    'ServerListPath', 'ComputerName', 'FromAD', 'ADSearchBase',
    'TaskName', 'RunAs', 'Author', 'Command', 'TriggerType', 'State', 'LastResult', 'RanWithinDays', 'NotRunInDays',
    'Text', 'Regex', 'CaseSensitive', 'MaxDepth', 'FolderScan', 'FolderScanMaxFiles', 'ScanExtensions', 'DeepScan', 'DeepScanDrives', 'DeepScanDepth', 'DeepScanMaxFiles',
    'IncludeMicrosoftTasks', 'Throttle', 'TimeoutSeconds', 'OutputDir', 'RunName', 'OpenResults'
)
$serverSettings = 'ServerListPath', 'ComputerName', 'FromAD', 'ADSearchBase'
$fromConfig = @{}
$configDir = $null

if (-not $NoConfig -and -not $ConfigPath) {
    $defaultConfig = Join-Path $scriptDir 'config.json'
    if (Test-Path -LiteralPath $defaultConfig) { $ConfigPath = $defaultConfig }
}

if ($ConfigPath -and -not $NoConfig) {
    if (-not (Test-Path -LiteralPath $ConfigPath)) { Stop-WithProblem "Can't find the settings file:`n  $ConfigPath" }
    $ConfigPath = (Resolve-Path -LiteralPath $ConfigPath).Path
    $configDir = Split-Path $ConfigPath -Parent
    Write-Host "Settings file: $ConfigPath" -ForegroundColor Cyan
    $json = ConvertFrom-FriendlyJson ([IO.File]::ReadAllText($ConfigPath)) $ConfigPath

    $paramInfo = $MyInvocation.MyCommand.Parameters
    $cliHasServers = @($serverSettings | Where-Object { $PSBoundParameters.ContainsKey($_) }).Count -gt 0

    foreach ($prop in $json.PSObject.Properties) {
        if ($prop.Name -like '_*') { continue }
        $name = $settingNames | Where-Object { $_ -eq $prop.Name } | Select-Object -First 1
        if (-not $name) {
            $similar = @($settingNames | Where-Object { $_ -like "*$($prop.Name)*" -or $prop.Name -like "*$_*" })
            $hint = if ($similar) { " Did you mean: $($similar -join ', ')?" } else { '' }
            Write-Host "  Note: ignoring unknown setting ""$($prop.Name)"".$hint" -ForegroundColor Yellow
            continue
        }
        if ($PSBoundParameters.ContainsKey($name)) { continue }            # command line wins
        if ($cliHasServers -and $name -in $serverSettings) { continue }    # servers given on command line

        $v = $prop.Value
        if ($null -eq $v) { continue }
        if ($v -is [string] -and $v.Trim() -eq '') { continue }
        if ($v -is [array] -and @($v | Where-Object { "$_".Trim() }).Count -eq 0) { continue }

        $type = $paramInfo[$name].ParameterType
        if ($type -eq [string[]]) {
            $v = @(@($v) | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
        } elseif ($type -eq [switch]) {
            if ($v -is [bool]) { }
            elseif ("$v" -match '^(true|yes|y|1|on)$') { $v = $true }
            elseif ("$v" -match '^(false|no|n|0|off)$') { $v = $false }
            else { Stop-WithProblem """$name"" should be true or false, but it is: $v" }
        } elseif ($type -eq [int]) {
            $n = 0
            if (-not [int]::TryParse("$v", [ref]$n)) { Stop-WithProblem """$name"" should be a whole number, but it is: $v" }
            $v = $n
        } else {
            if ($v -is [array]) { Stop-WithProblem """$name"" takes a single value, not a list. It is: $($v -join ', ')" }
            $v = "$v".Trim()
        }

        # Allowed values (TriggerType, State, LastResult): accept any capitalisation
        $allowed = $paramInfo[$name].Attributes | Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] }
        if ($allowed) {
            $v = @(foreach ($item in $v) {
                $hit = $allowed.ValidValues | Where-Object { $_ -eq $item } | Select-Object -First 1
                if (-not $hit) { Stop-WithProblem """$name"" contains ""$item"", which isn't an allowed value.`nAllowed values: $($allowed.ValidValues -join ', ')" }
                $hit
            })
        }

        $fromConfig[$name] = $true
        Set-Variable -Name $name -Value $v
    }
}

# ================================================================ servers
$serverSources = @()
if ($ComputerName) { $serverSources += 'ComputerName' }
if ($ServerListPath) { $serverSources += 'ServerListPath' }
if ($FromAD) { $serverSources += 'FromAD' }
if ($serverSources.Count -eq 0) {
    Stop-WithProblem ("No servers to check. In config.json fill in ONE of:`n" +
        "  ServerListPath  - a text file with one server name per line (e.g. ""servers.txt"")`n" +
        "  ComputerName    - a list, e.g. [""SRV01"", ""SRV02""]`n" +
        "  FromAD          - true, to check every enabled server in Active Directory")
}
if ($serverSources.Count -gt 1) {
    Stop-WithProblem ("More than one server list is filled in: $($serverSources -join ', ').`n" +
        "Use only one. Clear the others (ServerListPath = """", ComputerName = [], FromAD = false).")
}

$serverSourceText = ''
if ($ComputerName) {
    $servers = $ComputerName
    $serverSourceText = 'typed in by name'
} elseif ($ServerListPath) {
    $bases = if ($fromConfig.ServerListPath) { @($configDir, $scriptDir) } else { @((Get-Location).Path, $scriptDir) }
    $ServerListPath = Resolve-UserPath $ServerListPath $bases
    if (-not (Test-Path -LiteralPath $ServerListPath)) {
        Stop-WithProblem "Can't find the server list file:`n  $ServerListPath`nCreate it with one server name per line."
    }
    $servers = Get-Content -LiteralPath $ServerListPath
    $serverSourceText = "from $ServerListPath"
} else {
    if (-not (Get-Module -ListAvailable ActiveDirectory)) {
        Stop-WithProblem ("FromAD needs the Active Directory PowerShell module (part of RSAT), which isn't installed here.`n" +
            "Either install RSAT, or put the server names in a text file and use ServerListPath instead.")
    }
    Import-Module ActiveDirectory -ErrorAction Stop
    $adParams = @{
        Filter     = 'OperatingSystem -like "*Server*" -and Enabled -eq $true'
        Properties = 'DNSHostName', 'OperatingSystem'
    }
    if ($ADSearchBase) { $adParams.SearchBase = $ADSearchBase }
    Write-Host 'Getting the server list from Active Directory...' -ForegroundColor Cyan
    try { $servers = Get-ADComputer @adParams | ForEach-Object { if ($_.DNSHostName) { $_.DNSHostName } else { $_.Name } } }
    catch { Stop-WithProblem "Couldn't read servers from Active Directory: $($_.Exception.Message)" }
    $serverSourceText = 'from Active Directory'
}
# Accept "SRV01, SRV02" on one line and trailing # comments
$servers = @($servers | ForEach-Object { ("$_" -replace '#.*$', '') -split '[,;\s]+' } |
             Where-Object { $_ } | Sort-Object -Unique)
if ($servers.Count -eq 0) { Stop-WithProblem "The server list is empty ($serverSourceText). Lines starting with # are ignored." }

# ================================================================ check filters
# Plain words in wildcard filters mean "contains": ZL -> *ZL*
function ConvertTo-Wildcard([string[]]$p) {
    if (-not $p) { return @() }
    @($p | ForEach-Object { if ($_ -match '[\*\?\[]') { $_ } else { "*$_*" } })
}
if ($Text) {
    foreach ($p in $Text) {
        $src = if ($Regex) { $p } else { [regex]::Escape($p) }
        try { [void][regex]::new($src) }
        catch { Stop-WithProblem "The Text value ""$p"" isn't a valid regular expression: $($_.Exception.Message)`nSet ""Regex"" to false to search for it as plain text." }
    }
}
if ($Throttle -lt 1) { $Throttle = 1 }
# FolderScan is on unless turned off on the command line or in the config
if (-not $PSBoundParameters.ContainsKey('FolderScan') -and -not $fromConfig.FolderScan) { $FolderScan = $true }
$ScanExtensions = @($ScanExtensions | ForEach-Object { "$_".Trim().TrimStart('*', '.') } | Where-Object { $_ })

# ================================================================ output folder
if (-not $OutputDir) { $OutputDir = Join-Path $scriptDir 'Results' }
elseif (-not [IO.Path]::IsPathRooted($OutputDir)) {
    $OutputDir = if ($fromConfig.OutputDir) { Join-Path $scriptDir $OutputDir } else { Join-Path (Get-Location).Path $OutputDir }
}
if (-not $RunName) {
    $RunName = 'TaskSearch'
    if ($ConfigPath -and -not $NoConfig) {
        $base = [IO.Path]::GetFileNameWithoutExtension($ConfigPath)
        if ($base -ne 'config') { $RunName = $base }
    }
}
$RunName = $RunName -replace '[\\/:*?"<>|]', '_'
$OutputDir = Join-Path $OutputDir ("{0:yyyy-MM-dd_HHmmss}_{1}" -f (Get-Date), $RunName)

# ================================================================ plain-English plan
function Format-Values([string[]]$vals) {
    (@($vals | ForEach-Object { """$_""" }) -join ' or ')
}
$plan = @()
if ($TaskName)    { $plan += "the task name or folder contains $(Format-Values $TaskName)" }
if ($RunAs)       { $plan += "it runs as $(Format-Values $RunAs)" }
if ($Author)      { $plan += "it was created by $(Format-Values $Author)" }
if ($Command)     { $plan += "the program it runs matches $(Format-Values $Command)" }
if ($TriggerType) {
    $tt = @($TriggerType | ForEach-Object { if ($_ -eq 'Scheduled') { 'on a time schedule (once/daily/weekly/monthly)' } elseif ($_ -eq 'None') { 'never (no triggers)' } else { $_ } })
    $plan += "it is triggered: $($tt -join ' or ')"
}
if ($State)       { $plan += "it is currently: $($State -join ' or ')" }
if ($LastResult)  { $plan += "its last result was: $($LastResult -join ' or ')" }
if ($RanWithinDays -gt 0) { $plan += "it ran in the last $RanWithinDays days" }
if ($NotRunInDays -gt 0)  { $plan += "it has NOT run in the last $NotRunInDays days (or never ran)" }
if ($Text) {
    $how = @()
    if ($Regex) { $how += 'regular expression' }
    if ($CaseSensitive) { $how += 'case-sensitive' }
    $howText = if ($how) { " ($($how -join ', '))" } else { '' }
    $plan += "the text $(Format-Values $Text)$howText appears in the task or in the scripts it runs"
    if ($FolderScan) { $plan[-1] += ",`n        or in any $($ScanExtensions -join '/') file in the same folder as those scripts" }
}

Write-Host ''
Write-Host '================ What this run will do ================' -ForegroundColor Cyan
Write-Host ("Servers to check : {0} ({1})" -f $servers.Count, $serverSourceText)
if ($plan.Count) {
    Write-Host 'Report tasks where:'
    for ($i = 0; $i -lt $plan.Count; $i++) {
        $prefix = if ($i -eq 0) { '    ' } else { '  AND ' }
        Write-Host "$prefix$($plan[$i])"
    }
} else {
    Write-Host 'Report tasks where: (no filters set - EVERY task will be listed)' -ForegroundColor Yellow
}
if ($IncludeMicrosoftTasks) { Write-Host 'Including built-in Microsoft tasks.' } else { Write-Host 'Skipping built-in Microsoft tasks.' }
if ($Text -and ($TaskName -or $TriggerType)) {
    Write-Host 'Tip: TaskName/TriggerType are checked BEFORE the text. If you don''t know what the task is called,' -ForegroundColor Yellow
    Write-Host '     leave them empty so a task with an unexpected name (e.g. "vmon") isn''t skipped.' -ForegroundColor Yellow
}
if ($DeepScan -and $Text) { Write-Host "Also searching script files on drives $($DeepScanDrives -join ', ') (DeepScan - slower)." }
if ($DeepScan -and -not $Text) { Write-Host 'DeepScan is on but Text is empty, so DeepScan will be skipped.' -ForegroundColor Yellow }
Write-Host "Results folder   : $OutputDir"
Write-Host '=======================================================' -ForegroundColor Cyan

if ($CheckOnly) {
    Write-Host 'Settings look OK. (CheckOnly: nothing was scanned.)' -ForegroundColor Green
    exit 0
}
if ($AskBeforeStart) {
    Write-Host ''
    [void](Read-Host 'Press Enter to start, or close this window to cancel')
}

$cfg = @{
    TaskName         = ConvertTo-Wildcard $TaskName
    RunAs            = ConvertTo-Wildcard $RunAs
    Author           = ConvertTo-Wildcard $Author
    Command          = ConvertTo-Wildcard $Command
    TriggerType      = @($TriggerType)
    State            = @($State)
    LastResult       = @($LastResult)
    RanWithinDays    = $RanWithinDays
    NotRunInDays     = $NotRunInDays
    Text             = @($Text)
    Regex            = [bool]$Regex
    CaseSensitive    = [bool]$CaseSensitive
    MaxDepth         = $MaxDepth
    FolderScan       = [bool]$FolderScan
    FolderScanMaxFiles = $FolderScanMaxFiles
    ScanExtensions   = @($ScanExtensions)
    DeepScan        = [bool]($DeepScan -and $Text)
    DeepScanDrives   = @($DeepScanDrives | ForEach-Object { $_.TrimEnd(':', '\', '$') })
    DeepScanDepth    = $DeepScanDepth
    DeepScanMaxFiles = $DeepScanMaxFiles
    IncludeMicrosoft = [bool]$IncludeMicrosoftTasks
    MaxTextBytes     = 5MB
    MaxBinaryBytes   = 30MB
}

New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
Write-Host ''
Write-Host ("Scanning {0} servers, {1} at a time..." -f $servers.Count, $Throttle) -ForegroundColor Cyan

# ---------------------------------------------------------------- per-server worker
$worker = {
    param([string]$Server, [hashtable]$Cfg, [hashtable]$Sync, $Queue)

    $Sync[$Server] = [datetime]::Now
    $started = [datetime]::Now
    $ErrorActionPreference = 'Stop'

    function Emit($h) { $h['Server'] = $Server; $Queue.Enqueue([pscustomobject]$h) }
    function Clip([string]$s, [int]$n = 300) {
        if (-not $s) { return $s }
        $s = $s.Trim()
        if ($s.Length -gt $n) { $s.Substring(0, $n) + '...' } else { $s }
    }
    function Get-TaskDate($d) {
        try { $dt = [datetime]$d; if ($dt.Year -gt 1900) { return $dt } } catch {}
        $null
    }
    function Test-Port([string]$h, [int]$p, [int]$ms = 2000) {
        $c = New-Object Net.Sockets.TcpClient
        try {
            $ar = $c.BeginConnect($h, $p, $null, $null)
            if ($ar.AsyncWaitHandle.WaitOne($ms) -and $c.Connected) { $c.EndConnect($ar); return $true }
            return $false
        } catch { return $false } finally { $c.Close() }
    }
    # True when no patterns were given, or any value matches any pattern
    function Test-Wild($values, $patterns) {
        if (-not @($patterns | Where-Object { $_ }).Count) { return $true }
        foreach ($v in $values) { foreach ($p in $patterns) { if ("$v" -like $p) { return $true } } }
        $false
    }

    # Path as the target sees it (C:\x\y.bat, %SystemRoot%\...) -> \\server\C$\x\y.bat
    function ConvertTo-Unc([string]$p) {
        if (-not $p) { return $null }
        $p = $p.Trim().Trim('"', "'")
        $p = $p -replace '(?i)%systemroot%|%windir%', 'C:\Windows' `
                -replace '(?i)%systemdrive%', 'C:' `
                -replace '(?i)%programfiles\(x86\)%', 'C:\Program Files (x86)' `
                -replace '(?i)%programfiles%', 'C:\Program Files' `
                -replace '(?i)%programdata%', 'C:\ProgramData'
        if ($p -match '^\\\\') { return $p }
        if ($p -match '^([A-Za-z]):\\(.*)$') { return ('\\{0}\{1}$\{2}' -f $Server, $matches[1], $matches[2]) }
        $null
    }

    # ---- text search setup
    $rxOpt = if ($Cfg.CaseSensitive) { [Text.RegularExpressions.RegexOptions]::None } else { [Text.RegularExpressions.RegexOptions]::IgnoreCase }
    $rxList = @(foreach ($p in $Cfg.Text) {
        if (-not $p) { continue }
        $src = if ($Cfg.Regex) { $p } else { [regex]::Escape($p) }
        [pscustomobject]@{ Pattern = $p; Rx = [regex]::new($src, $rxOpt) }
    })
    $doText = $rxList.Count -gt 0

    $refExt   = 'bat|cmd|ps1|psm1|psd1|vbs|vbe|wsf|js|py|pl|sql|ini|cfg|config|xml|json|txt|exe'
    $rxQuoted = [regex]::new('"([^"\r\n]+?\.(?:' + $refExt + '))"', 'IgnoreCase')
    $rxBare   = [regex]::new('([^\s"''<>|&=,;()]+\.(?:' + $refExt + '))(?!\w)', 'IgnoreCase')
    $fileCache = @{}   # unc -> @{ Exists; Note; Hits; Children }
    $dirCache  = @{}   # unc folder -> files in it worth searching
    $scanExtRx = '(?i)^\.(' + ((@($Cfg.ScanExtensions) | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')$'
    # Folders never swept by FolderScan: drive roots, top-level system folders, anything under \Windows
    $skipDirRx = '(?i)^\\\\[^\\]+\\[a-z]\$(\\(Program Files|Program Files \(x86\)|ProgramData|Users))?\\?$|^\\\\[^\\]+\\[a-z]\$\\Windows(\\|$)'

    # Variables set inside a script, so "%LOGDIR%\x.txt" or "$dir\x.txt" can be followed:
    #   cmd:  set NAME=value / set "NAME=value"      PowerShell:  $name = "value" / $env:NAME = 'value'
    $rxCmdSet = [regex]::new('(?im)^\s*@?set\s+"?(?<n>[A-Za-z_][\w.-]*)=(?<v>[^"\r\n]*)"?\s*$')
    $rxPsSet  = [regex]::new('(?im)^\s*\$(?:env:)?(?<n>[A-Za-z_]\w*)\s*=\s*(?<q>["''])(?<v>[^"''\r\n]+)\k<q>')
    function Expand-ScriptVars([string]$c) {
        $vars = @{}
        foreach ($m in $rxCmdSet.Matches($c)) { $v = $m.Groups['v'].Value.Trim(); if ($v) { $vars[$m.Groups['n'].Value] = $v } }
        foreach ($m in $rxPsSet.Matches($c))  { $vars[$m.Groups['n'].Value] = $m.Groups['v'].Value.Trim() }
        if ($vars.Count -eq 0) { return $c }
        for ($pass = 0; $pass -lt 3; $pass++) {   # a few passes for variables built from other variables
            foreach ($k in @($vars.Keys)) {
                $e = [regex]::Escape($k)
                $c = [regex]::Replace($c, "%$e%|\`$\{$e\}|\`$(?:env:)?$e\b", $vars[$k].Replace('$', '$$'), 'IgnoreCase')
            }
        }
        $c
    }

    function Get-FolderFiles([string]$dir) {
        if ($dirCache.ContainsKey($dir)) { return $dirCache[$dir] }
        $list = @(Get-ChildItem -LiteralPath $dir -File -Force -ErrorAction SilentlyContinue |
            Where-Object { $_.Extension -match $scanExtRx -and $_.Length -le $Cfg.MaxTextBytes } |
            Select-Object -First $Cfg.FolderScanMaxFiles | ForEach-Object { $_.FullName })
        $dirCache[$dir] = $list
        $list
    }

    function Get-Refs([string]$t) {
        $set = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        if (-not $t) { return @() }
        foreach ($m in $rxQuoted.Matches($t)) { [void]$set.Add($m.Groups[1].Value) }
        # Blank out quoted paths first, or "C:\Program Files\X\a.ps1" also yields the bogus fragment "Files\X\a.ps1"
        $rest = $rxQuoted.Replace($t, ' ')
        foreach ($m in $rxBare.Matches($rest)) { [void]$set.Add($m.Groups[1].Value) }
        @($set) | Select-Object -First 40
    }
    function Resolve-Ref([string]$ref, [string]$baseDir) {
        $r = $ref.Trim().Trim('"', "'")
        $b = $null
        if ($baseDir) { $b = $baseDir.TrimEnd('\') + '\' }
        if ($b) {
            $safe = $b.Replace('$', '$$')
            $r = $r -replace '(?i)%~dp0\\?', $safe -replace '(?i)\$PSScriptRoot\\?', $safe -replace '(?i)\$\(Split-Path[^)]*\)\\?', $safe
        }
        $r = $r -replace '/', '\'
        if ($r -match '^[A-Za-z]:\\' -or $r -match '^\\\\') { return $r }
        if ($r -match '^%|^\$') { return $null }
        if ($b) { try { return [IO.Path]::GetFullPath($b + $r) } catch { return $null } }
        $null
    }

    # Read + search one file once per server; results cached for every task that uses it
    function Get-FileResult([string]$unc, [string]$local) {
        if ($fileCache.ContainsKey($unc)) { return $fileCache[$unc] }
        $res = @{ Exists = $false; Note = $null; Hits = @(); Children = @() }
        $fileCache[$unc] = $res
        if (-not [IO.File]::Exists($unc)) { return $res }
        $res.Exists = $true
        $isBinary = $unc -match '(?i)\.(exe|dll)$'
        $len = (New-Object IO.FileInfo $unc).Length
        $limit = if ($isBinary) { $Cfg.MaxBinaryBytes } else { $Cfg.MaxTextBytes }
        if ($len -gt $limit) { $res.Note = "Skipped, too large ($len bytes)"; return $res }

        $hits = New-Object System.Collections.Generic.List[object]
        try {
            if ($isBinary) {
                $bytes = [IO.File]::ReadAllBytes($unc)
                $views = @([Text.Encoding]::ASCII.GetString($bytes), [Text.Encoding]::Unicode.GetString($bytes))
                if ($bytes.Length -gt 1) { $views += [Text.Encoding]::Unicode.GetString($bytes, 1, $bytes.Length - 1) }
                foreach ($r in $rxList) {
                    foreach ($v in $views) {
                        $m = $r.Rx.Match($v)
                        if ($m.Success) { $hits.Add(@{ Pattern = $r.Pattern; LineNo = $null; Text = "string inside binary: '$($m.Value)'" }); break }
                    }
                }
                # config files beside a custom exe
                $dir = [IO.Path]::GetDirectoryName($unc)
                $res.Children = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.Extension -match '^\.(config|ini|xml|json|cfg|properties)$' } |
                    Select-Object -First 40 | ForEach-Object { $_.FullName })
            } else {
                $content = [IO.File]::ReadAllText($unc)
                $lines = $content -split "`r?`n"
                for ($i = 0; $i -lt $lines.Count; $i++) {
                    foreach ($r in $rxList) {
                        if ($r.Rx.IsMatch($lines[$i])) { $hits.Add(@{ Pattern = $r.Pattern; LineNo = $i + 1; Text = (Clip $lines[$i]) }) }
                    }
                }
                $baseDir = [IO.Path]::GetDirectoryName($local.Trim('"'))
                $res.Children = @(foreach ($ref in (Get-Refs (Expand-ScriptVars $content))) { $c = Resolve-Ref $ref $baseDir; if ($c) { $c } })
            }
        } catch { $res.Note = "Read failed: $($_.Exception.Message)" }
        $res.Hits = $hits.ToArray()
        $res
    }

    # Walk a file and the files it calls, adding text matches to $Evidence
    function Search-FileTree([string]$Local, [int]$Depth, $Seen, $Evidence, [string]$Via, [string]$TaskPath, [bool]$ReportMissing) {
        $unc = ConvertTo-Unc $Local
        if (-not $unc) { return }
        if ($unc -match '(?i)\\Windows\\' -and $unc -match '(?i)\.(exe|dll)$') { return }
        if ($unc -match '(?i)\\(pythonw?|py|node|java|javaw|perl|wscript|cscript|pwsh|powershell|cmd|php|ruby|sqlcmd|osql)\.exe$') { return }
        if (-not $Seen.Add($unc)) { return }

        $r = Get-FileResult $unc $Local
        if (-not $r.Exists) {
            if ($ReportMissing) { Emit @{ RecordType = 'Info'; TaskPath = $TaskPath; File = $unc; Note = "Referenced file not found or not readable ($Via)" } }
            return
        }
        if ($r.Note) { Emit @{ RecordType = 'Info'; TaskPath = $TaskPath; File = $unc; Note = $r.Note } }
        foreach ($h in $r.Hits) {
            $Evidence.Add([pscustomobject]@{ File = $unc; LineNo = $h.LineNo; Pattern = $h.Pattern; Text = $h.Text; Via = $Via })
        }
        if ($Depth -lt $Cfg.MaxDepth) {
            foreach ($c in $r.Children) { Search-FileTree $c ($Depth + 1) $Seen $Evidence ("called from " + $Local) $TaskPath $false }
        }
    }

    $trigNames  = @{ 0 = 'Event'; 1 = 'Once'; 2 = 'Daily'; 3 = 'Weekly'; 4 = 'Monthly'; 5 = 'Monthly'; 6 = 'Idle'; 7 = 'Registration'; 8 = 'Boot'; 9 = 'Logon'; 11 = 'SessionState'; 12 = 'Custom' }
    $stateNames = @{ 0 = 'Unknown'; 1 = 'Disabled'; 2 = 'Queued'; 3 = 'Ready'; 4 = 'Running' }
    $logonNames = @{ 0 = 'None'; 1 = 'Password'; 2 = 'S4U'; 3 = 'InteractiveToken'; 4 = 'Group'; 5 = 'ServiceAccount'; 6 = 'InteractiveTokenOrPassword' }
    $wellKnown  = @{ 'S-1-5-18' = 'SYSTEM'; 'S-1-5-19' = 'LOCAL SERVICE'; 'S-1-5-20' = 'NETWORK SERVICE'; 'S-1-5-32-544' = 'Administrators'; 'S-1-5-32-545' = 'Users' }
    $now = [datetime]::Now

    function Process-Task($t, [bool]$smbOk) {
        $def = $t.Definition

        # ---- gather facts
        $runAs = $def.Principal.UserId
        if (-not $runAs) { $runAs = $def.Principal.GroupId }
        if ($runAs -and $wellKnown.ContainsKey($runAs)) { $runAs = $wellKnown[$runAs] }
        $author = $def.RegistrationInfo.Author

        $trigTypes = @()
        $trigText = @(foreach ($tr in $def.Triggers) {
            $n = $trigNames[[int]$tr.Type]; if (-not $n) { $n = "Type$($tr.Type)" }
            $trigTypes += $n
            $s = $n
            if ($tr.StartBoundary -match 'T(\d\d:\d\d)') { $s += " $($matches[1])" }
            if ($tr.Repetition -and $tr.Repetition.Interval) { $s += " every $($tr.Repetition.Interval)" }
            if (-not $tr.Enabled) { $s += ' (trigger disabled)' }
            $s
        }) -join '; '

        $actionText = @(); $cmdStrings = @(); $workDirs = @(); $execActions = @()
        foreach ($a in @($def.Actions)) {
            switch ([int]$a.Type) {
                0 {
                    $s = ("$($a.Path) $($a.Arguments)").Trim()
                    $actionText += $s; $cmdStrings += $s; $cmdStrings += "$($a.Path)".Trim('"')
                    # each script/file named in the arguments, so "*.ps1" matches "powershell -File x.ps1 -Foo"
                    $cmdStrings += @(Get-Refs $a.Arguments | ForEach-Object { $_.Trim('"', "'") })
                    if ($a.WorkingDirectory) { $workDirs += $a.WorkingDirectory }
                    $execActions += $a
                }
                5 { $actionText += "COM handler $($a.ClassId) $($a.Data)" }
                6 { $actionText += "SEND E-MAIL to $($a.To) via $($a.Server), Subject: $($a.Subject)" }
                7 { $actionText += "SHOW MESSAGE $($a.Title)" }
            }
        }

        $lastRun = Get-TaskDate $t.LastRunTime
        $nextRun = Get-TaskDate $t.NextRunTime
        $code = [int64]$t.LastTaskResult
        if ($code -lt 0) { $code += 4294967296 }
        $resultClass = if (-not $lastRun -or $code -eq 0x41303) { 'NeverRun' }
                       elseif ($code -in 0, 0x41301, 0x41325) { 'Success' }
                       else { 'Failed' }

        $row = [ordered]@{
            RecordType = 'Task'
            TaskPath   = $t.Path
            TaskName   = $t.Name
            Enabled    = $t.Enabled
            State      = $stateNames[[int]$t.State]
            RunAs      = $runAs
            LogonType  = $logonNames[[int]$def.Principal.LogonType]
            Author     = $author
            Triggers   = $trigText
            LastRun    = if ($lastRun) { $lastRun.ToString('yyyy-MM-dd HH:mm') } else { '' }
            LastResult = ('0x{0:X} ({1})' -f $code, $resultClass)
            NextRun    = if ($nextRun) { $nextRun.ToString('yyyy-MM-dd HH:mm') } else { '' }
            Actions    = $actionText -join ' || '
            WorkingDir = $workDirs -join ' || '
        }
        Emit $row   # inventory copy (Emit snapshots it into a new object)

        # ---- metadata filters (cheap)
        if (-not (Test-Wild @($t.Name, $t.Path) $Cfg.TaskName)) { return }
        if (-not (Test-Wild @($runAs) $Cfg.RunAs)) { return }
        if (-not (Test-Wild @($author) $Cfg.Author)) { return }
        if (-not (Test-Wild $cmdStrings $Cfg.Command)) { return }
        if ($Cfg.TriggerType -and @($Cfg.TriggerType | Where-Object { $_ }).Count) {
            $ok = $false
            foreach ($want in $Cfg.TriggerType) {
                if ($want -eq 'None' -and $trigTypes.Count -eq 0) { $ok = $true }
                elseif ($want -eq 'Scheduled' -and @($trigTypes | Where-Object { $_ -in 'Once', 'Daily', 'Weekly', 'Monthly' }).Count) { $ok = $true }
                elseif ($trigTypes -contains $want) { $ok = $true }
            }
            if (-not $ok) { return }
        }
        if ($Cfg.State -and @($Cfg.State | Where-Object { $_ }).Count) {
            $ok = ($Cfg.State -contains 'Enabled' -and $t.Enabled) -or
                  ($Cfg.State -contains 'Disabled' -and -not $t.Enabled) -or
                  ($Cfg.State -contains 'Running' -and [int]$t.State -eq 4)
            if (-not $ok) { return }
        }
        if ($Cfg.LastResult -and @($Cfg.LastResult | Where-Object { $_ }).Count -and $Cfg.LastResult -notcontains $resultClass) { return }
        if ($Cfg.RanWithinDays -gt 0 -and (-not $lastRun -or $lastRun -lt $now.AddDays(-$Cfg.RanWithinDays))) { return }
        if ($Cfg.NotRunInDays -gt 0 -and $lastRun -and $lastRun -ge $now.AddDays(-$Cfg.NotRunInDays)) { return }

        # ---- text search (definition + files it runs)
        $evidence = New-Object System.Collections.Generic.List[object]
        if ($doText) {
            $xmlLines = "$($t.Xml)" -split "`r?`n"
            foreach ($line in $xmlLines) {
                $plain = [System.Net.WebUtility]::HtmlDecode($line)
                foreach ($r in $rxList) {
                    if ($r.Rx.IsMatch($plain)) { $evidence.Add([pscustomobject]@{ File = '(task definition)'; LineNo = $null; Pattern = $r.Pattern; Text = (Clip $plain); Via = '' }) }
                }
            }
            if ($smbOk) {
                $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
                foreach ($a in $execActions) {
                    $exe = "$($a.Path)".Trim().Trim('"')
                    $base = $a.WorkingDirectory
                    if (-not $base) {
                        if ($exe -match '^[A-Za-z]:\\|^\\\\|^%') { $base = [IO.Path]::GetDirectoryName(($exe -replace '(?i)%systemroot%|%windir%', 'C:\Windows')) }
                        else { $base = 'C:\Windows\System32' }
                    }
                    foreach ($ref in (Get-Refs ('"' + $exe + '" ' + $a.Arguments))) {
                        $local = Resolve-Ref $ref $base
                        if ($local) { Search-FileTree $local 0 $seen $evidence 'task action' $t.Path $true }
                    }
                }
                # FolderScan: also search the other files sitting next to the task's scripts and in its
                # working folder (lists, templates, message text), even if no script names them clearly.
                if ($Cfg.FolderScan) {
                    $dirs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
                    foreach ($f in @($seen)) {
                        if ($fileCache.ContainsKey($f) -and $fileCache[$f].Exists) { [void]$dirs.Add([IO.Path]::GetDirectoryName($f)) }
                    }
                    foreach ($w in $workDirs) { $u = ConvertTo-Unc $w; if ($u) { [void]$dirs.Add($u.TrimEnd('\')) } }
                    foreach ($d in $dirs) {
                        if ($d -match $skipDirRx) { continue }
                        foreach ($f in (Get-FolderFiles $d)) {
                            Search-FileTree $f $Cfg.MaxDepth $seen $evidence 'same folder as the task''s script' $t.Path $false
                        }
                    }
                }
            }
            if ($evidence.Count -eq 0) { return }
        }

        # ---- it matched
        $row['RecordType'] = 'Match'
        $row['MatchedText'] = (@($evidence | ForEach-Object {
            if ($_.LineNo) { "$($_.File):$($_.LineNo)" } else { $_.File }
        } | Select-Object -Unique) -join ' | ')
        Emit $row
        foreach ($e in $evidence) {
            Emit @{ RecordType = 'Evidence'; TaskPath = $t.Path; File = $e.File; LineNo = $e.LineNo; Pattern = $e.Pattern; Text = $e.Text; Via = $e.Via }
        }
    }

    # ------------------------------------------------ main body for this server
    $taskCount = 0
    try {
        if (-not (Test-Port $Server 135)) {
            Emit @{ RecordType = 'Error'; Note = 'Unreachable: RPC port 135 closed or host down / DNS failure' }
            Emit @{ RecordType = 'Status'; Note = 'UNREACHABLE' }
            return
        }
        $smbOk = $false
        if ($doText) {
            $smbOk = Test-Port $Server 445
            if (-not $smbOk) { Emit @{ RecordType = 'Error'; Note = 'SMB 445 closed: only task definitions searched, script contents NOT checked' } }
        }

        $svc = New-Object -ComObject Schedule.Service
        try { $svc.Connect($Server) }
        catch {
            Emit @{ RecordType = 'Error'; Note = "Task Scheduler connect failed: $($_.Exception.Message)" }
            Emit @{ RecordType = 'Status'; Note = 'CONNECT FAILED' }
            return
        }

        $folders = New-Object System.Collections.Queue
        $folders.Enqueue($svc.GetFolder('\'))
        while ($folders.Count -gt 0) {
            $folder = $folders.Dequeue()
            try {
                foreach ($sub in $folder.GetFolders(0)) {
                    if ($Cfg.IncludeMicrosoft -or $sub.Path -notlike '\Microsoft*') { $folders.Enqueue($sub) }
                }
            } catch {}
            try { $tasks = @($folder.GetTasks(1)) }   # 1 = include hidden
            catch {
                Emit @{ RecordType = 'Error'; TaskPath = $folder.Path; Note = "Cannot list folder: $($_.Exception.Message)" }
                continue
            }
            foreach ($t in $tasks) {
                $taskCount++
                try { Process-Task $t $smbOk }
                catch { Emit @{ RecordType = 'Error'; TaskPath = $t.Path; Note = "Task read failed: $($_.Exception.Message)" } }
            }
        }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($svc)

        # Optional: script files no task points to
        $deepCount = 0
        if ($Cfg.DeepScan -and $smbOk) {
            $deepExt = $scanExtRx
            $skipTop = '^(Windows|Windows\.old|Program Files|Program Files \(x86\)|ProgramData|Users|\$Recycle\.Bin|System Volume Information|Recovery|PerfLogs|Config\.Msi|MSOCache)$'
            $deepEvidence = New-Object System.Collections.Generic.List[object]
            $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($d in $Cfg.DeepScanDrives) {
                $root = '\\{0}\{1}$' -f $Server, $d
                if (-not [IO.Directory]::Exists($root)) { continue }
                $files = @(Get-ChildItem -LiteralPath $root -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.Extension -match $deepExt })
                $roots = @(Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue |
                           Where-Object { $_.Name -notmatch $skipTop } | ForEach-Object { $_.FullName })
                foreach ($pf in 'Program Files', 'Program Files (x86)') {
                    $roots += @(Get-ChildItem -LiteralPath (Join-Path $root $pf) -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
                }
                foreach ($f in $files) { $deepCount++; Search-FileTree $f.FullName $Cfg.MaxDepth $seen $deepEvidence 'DeepScan' '' $false }
                foreach ($r in $roots) {
                    $left = $Cfg.DeepScanMaxFiles - $deepCount
                    if ($left -le 0) { break }
                    Get-ChildItem -LiteralPath $r -Recurse -Depth $Cfg.DeepScanDepth -File -Force -ErrorAction SilentlyContinue |
                        Where-Object { $_.Extension -match $deepExt -and $_.FullName -notmatch '\\node_modules\\' } |
                        Select-Object -First $left |
                        ForEach-Object { $deepCount++; Search-FileTree $_.FullName $Cfg.MaxDepth $seen $deepEvidence 'DeepScan' '' $false }
                }
            }
            foreach ($e in $deepEvidence) {
                Emit @{ RecordType = 'Evidence'; TaskPath = '(DeepScan - no task)'; File = $e.File; LineNo = $e.LineNo; Pattern = $e.Pattern; Text = $e.Text; Via = $e.Via }
            }
        }

        $secs = [int]([datetime]::Now - $started).TotalSeconds
        Emit @{ RecordType = 'Status'; Note = "OK: $taskCount tasks, deep-scanned files=$deepCount, ${secs}s" }
    } catch {
        Emit @{ RecordType = 'Error'; Note = "Unhandled: $($_.Exception.Message)" }
        Emit @{ RecordType = 'Status'; Note = "FAILED after $taskCount tasks" }
    }
}

# ---------------------------------------------------------------- run pool
$sync  = [hashtable]::Synchronized(@{})
$queue = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
$all   = [System.Collections.Generic.List[object]]::new()

$pool = [runspacefactory]::CreateRunspacePool(1, $Throttle)
$pool.ApartmentState = 'STA'   # Schedule.Service COM object
$pool.Open()

$jobs = @(foreach ($s in $servers) {
    $ps = [powershell]::Create().AddScript($worker).AddArgument($s).AddArgument($cfg).AddArgument($sync).AddArgument($queue)
    $ps.RunspacePool = $pool
    [pscustomobject]@{ Server = $s; PS = $ps; Handle = $ps.BeginInvoke(); Done = $false }
})

function Receive-Results {
    $item = $null
    while ($queue.TryDequeue([ref]$item)) {
        $all.Add($item)
        if ($item.RecordType -eq 'Match') {
            Write-Host ("[MATCH] {0}  {1}  runas={2}  {3}" -f $item.Server, $item.TaskPath, $item.RunAs, $item.Triggers) -ForegroundColor Green
            if ($item.MatchedText) { Write-Host ("        found in: {0}" -f (($item.MatchedText).Substring(0, [Math]::Min(250, $item.MatchedText.Length)))) -ForegroundColor DarkGray }
        } elseif ($item.RecordType -eq 'Evidence' -and $item.TaskPath -like '(DeepScan*') {
            Write-Host ("[FILE ] {0}  {1}:{2}  {3}" -f $item.Server, $item.File, $item.LineNo, $item.Text) -ForegroundColor Yellow
        }
    }
}

$total = $jobs.Count
$done = 0
$startTime = Get-Date
try {
    while ($done -lt $total) {
        foreach ($j in $jobs) {
            if ($j.Done) { continue }
            if ($j.Handle.IsCompleted) {
                try { [void]$j.PS.EndInvoke($j.Handle) }
                catch { $queue.Enqueue([pscustomobject]@{ Server = $j.Server; RecordType = 'Error'; Note = "Runspace error: $($_.Exception.Message)" }) }
                foreach ($e in $j.PS.Streams.Error) {
                    $queue.Enqueue([pscustomobject]@{ Server = $j.Server; RecordType = 'Error'; Note = "$e" })
                }
                $j.PS.Dispose()
                $j.Done = $true; $done++
            } elseif ($sync.ContainsKey($j.Server) -and ((Get-Date) - $sync[$j.Server]).TotalSeconds -gt $TimeoutSeconds) {
                [void]$j.PS.BeginStop($null, $null)
                $queue.Enqueue([pscustomobject]@{ Server = $j.Server; RecordType = 'Error'; Note = "Timed out after $TimeoutSeconds s (partial results kept)" })
                $queue.Enqueue([pscustomobject]@{ Server = $j.Server; RecordType = 'Status'; Note = 'TIMEOUT' })
                $j.Done = $true; $done++
            }
        }
        Receive-Results
        $matchCount = @($all | Where-Object { $_.RecordType -eq 'Match' }).Count
        $elapsed = [int]((Get-Date) - $startTime).TotalSeconds
        Write-Progress -Activity 'Searching scheduled tasks' `
                       -Status ("{0}/{1} servers done, {2} matching tasks, {3}s elapsed" -f $done, $total, $matchCount, $elapsed) `
                       -PercentComplete ([int](100 * $done / $total))
        Start-Sleep -Milliseconds 400
    }
} finally {
    Receive-Results
    Write-Progress -Activity 'Searching scheduled tasks' -Completed
    [void]$pool.BeginClose($null, $null)

    $taskCols = 'Server', 'TaskPath', 'TaskName', 'Enabled', 'State', 'RunAs', 'LogonType', 'Author', 'Triggers',
                'LastRun', 'LastResult', 'NextRun', 'Actions', 'WorkingDir'
    # ---- link results to the other tasks that use the same folder (one job is often split over several tasks)
    $invByServer = @{}
    foreach ($row in @($all | Where-Object RecordType -eq 'Task')) {
        if (-not $invByServer.ContainsKey($row.Server)) { $invByServer[$row.Server] = New-Object System.Collections.Generic.List[object] }
        $invByServer[$row.Server].Add($row)
    }
    function Get-TasksUsingFolder([string]$Server, [string]$UncFile) {
        if ($UncFile -notmatch '^\\\\[^\\]+\\([A-Za-z])\$\\(.+)\\[^\\]+$') { return @() }
        $dir = "$($matches[1]):\$($matches[2])"
        if (-not $invByServer.ContainsKey($Server)) { return @() }
        $rx = [regex]::new([regex]::Escape($dir) + '(\\|"|''|\s|$)', 'IgnoreCase')
        @($invByServer[$Server] | Where-Object { $rx.IsMatch("$($_.Actions) || $($_.WorkingDir)") } | ForEach-Object { $_.TaskPath })
    }
    $evidenceRows = @($all | Where-Object RecordType -eq 'Evidence')
    foreach ($e in $evidenceRows) {
        $e | Add-Member -NotePropertyName TasksUsingFolder -NotePropertyValue ((Get-TasksUsingFolder $e.Server $e.File | Select-Object -Unique) -join ' | ') -Force
    }
    $matchRows = @($all | Where-Object RecordType -eq 'Match' | Sort-Object Server, TaskPath)
    foreach ($m in $matchRows) {
        $related = @($evidenceRows | Where-Object { $_.Server -eq $m.Server -and $_.TaskPath -eq $m.TaskPath } |
            ForEach-Object { Get-TasksUsingFolder $m.Server $_.File } | Where-Object { $_ -ne $m.TaskPath } | Select-Object -Unique)
        $m | Add-Member -NotePropertyName RelatedTasks -NotePropertyValue ($related -join ' | ') -Force
        if ($related) { Write-Host ("[LINK ] {0}  {1}  also see: {2}" -f $m.Server, $m.TaskPath, ($related -join ', ')) -ForegroundColor Cyan }
    }
    $matchRows | Select-Object ($taskCols + 'MatchedText', 'RelatedTasks') | Export-Csv (Join-Path $OutputDir 'Matches.csv') -NoTypeInformation
    $all | Where-Object RecordType -eq 'Task' | Sort-Object Server, TaskPath | Select-Object $taskCols |
        Export-Csv (Join-Path $OutputDir 'TaskInventory.csv') -NoTypeInformation
    if ($Text) {
        $evidenceRows | Sort-Object Server, TaskPath, File, LineNo |
            Select-Object Server, TaskPath, File, LineNo, Pattern, Text, Via, TasksUsingFolder |
            Export-Csv (Join-Path $OutputDir 'Evidence.csv') -NoTypeInformation
    }
    $all | Where-Object { $_.RecordType -in 'Error', 'Info' } | Select-Object Server, RecordType, TaskPath, File, Note |
        Export-Csv (Join-Path $OutputDir 'Problems.csv') -NoTypeInformation
    $all | Where-Object RecordType -eq 'Status' | Select-Object Server, @{ n = 'Status'; e = { $_.Note } } | Sort-Object Server |
        Export-Csv (Join-Path $OutputDir 'ServerStatus.csv') -NoTypeInformation

    $status = @($all | Where-Object RecordType -eq 'Status')
    $okCount = @($status | Where-Object { $_.Note -like 'OK*' }).Count
    $notChecked = $servers.Count - $okCount
    Write-Host ''
    Write-Host '======================= Finished =======================' -ForegroundColor Cyan
    Write-Host ("Servers checked       : {0} of {1}" -f $okCount, $servers.Count)
    if ($notChecked -gt 0) {
        Write-Host ("Servers NOT checked   : {0}  (unreachable {1}, no access {2}, timed out {3}, stopped early {4})" -f $notChecked,
            @($status | Where-Object { $_.Note -eq 'UNREACHABLE' }).Count,
            @($status | Where-Object { $_.Note -eq 'CONNECT FAILED' }).Count,
            @($status | Where-Object { $_.Note -eq 'TIMEOUT' }).Count,
            ($servers.Count - $status.Count)) -ForegroundColor Yellow
        Write-Host '                        see ServerStatus.csv for which ones' -ForegroundColor Yellow
    }
    Write-Host ("Tasks looked at       : {0}" -f @($all | Where-Object RecordType -eq 'Task').Count)
    Write-Host ("Tasks that MATCHED    : {0}  -> Matches.csv" -f $matchRows.Count) -ForegroundColor Green
    if ($Text) { Write-Host  '  where the text was found -> Evidence.csv' }
    if ($cfg.DeepScan) { Write-Host ("Script files with the text (not tied to a task): {0}  -> Evidence.csv" -f @($all | Where-Object { $_.RecordType -eq 'Evidence' -and $_.TaskPath -like '(DeepScan*' }).Count) -ForegroundColor Yellow }
    Write-Host "Results folder        : $OutputDir" -ForegroundColor Cyan
    if ($OpenResults) { try { Invoke-Item -LiteralPath $OutputDir } catch {} }
}

if ($PassThru) { $matchRows | Select-Object ($taskCols + 'MatchedText', 'RelatedTasks') }
