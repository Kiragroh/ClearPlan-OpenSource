<# Tests the export without a database. With -CoreAssembly it also feeds the CSV to the real ClearPlan rule. #>
[CmdletBinding()]
param([string]$CoreAssembly)
$ErrorActionPreference = 'Stop'
$script:count = 0
function Check([bool]$Condition, [string]$Name) { if (-not $Condition) { throw "FAILED: $Name" }; $script:count++ }
function Fails([scriptblock]$Action, [string]$Name) { $failed = $false; try { & $Action | Out-Null } catch { $failed = $true }; Check $failed $Name }
. (Join-Path $PSScriptRoot 'Export-ClearPlanSchedule.ps1')
$scriptPath = Join-Path $PSScriptRoot 'Export-ClearPlanSchedule.ps1'
$query = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'appointments.sql'))

function Table([object[]]$Rows, [string[]]$Columns = @('PatientId', 'Start', 'Machine')) {
    $table = New-Object System.Data.DataTable
    foreach ($column in $Columns) { [void]$table.Columns.Add($column, [string]) }
    foreach ($row in $Rows) { [void]$table.Rows.Add([object[]]$row) }
    return , $table
}

# Query
Assert-ReadOnlyQuery $query
Check $true 'bundled query is accepted'
foreach ($bad in 'DELETE FROM dbo.Patient', 'SELECT 1; DROP TABLE x', 'SELECT * INTO y FROM x', 'EXEC sp_who', "SELECT 1 /* a */; UPDATE x SET y=1", '') { Fails { Assert-ReadOnlyQuery $bad } "rejected: $bad" }
Assert-ReadOnlyQuery "SELECT 'delete' AS [Update] -- drop"
Check $true 'keywords in text, names and comments are ignored'

# Report and connector must not drift apart.
[xml]$rdl = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ClearPlanSchedule.rdl'))
$normal = { param($text) ($text -replace "`r`n", "`n").Trim() }
Check ((& $normal $rdl.Report.DataSets.DataSet.Query.CommandText) -ceq (& $normal $query)) 'report uses the same query'

# CSV
$good = Table @(, @('SYN-0815', '2026-01-16 08:00', 'Linac 1'))
Check ((ConvertTo-ScheduleCsv $good ';' 1) -ceq "PatientId;Start;Machine`r`nSYN-0815;2026-01-16 08:00;Linac 1`r`n") 'plain CSV'
Check ((ConvertTo-ScheduleCsv (Table @(, @('S', '2026-01-16 08:00', "L;`"1`"`n"))) ';' 1).Contains('"L;""1"""')) 'quoting'
Fails { ConvertTo-ScheduleCsv (Table @()) ';' 1 } 'empty result'
Fails { ConvertTo-ScheduleCsv (Table @(, @('S', '16.01.2026', 'L'))) ';' 1 } 'wrong date'
Fails { ConvertTo-ScheduleCsv (Table @(, @('S', '2026-01-16 08:00', ''))) ';' 1 } 'missing machine'
Fails { ConvertTo-ScheduleCsv (Table @(, @('S', '2026-01-16 08:00', 'L')) @('PatientId', 'Start', 'Room')) ';' 1 } 'wrong column'

# Connection settings
$connection = New-ScheduleConnection 'sql.example' 'VARIAN' '' $false
Check ($connection.ConnectionString -match 'Integrated Security=True' -and $connection.ConnectionString -match 'ApplicationIntent=ReadOnly' -and $connection.ConnectionString -match 'Encrypt=True' -and $connection.ConnectionString -notmatch 'TrustServerCertificate=True') 'safe connection defaults'

$folder = Join-Path ([IO.Path]::GetTempPath()) ('clearplan-schedule-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $folder)
try {
    # Login by credential file: the password must not reach the connection string.
    $secret = [guid]::NewGuid().ToString('N')
    New-Object pscredential('reader', (ConvertTo-SecureString $secret -AsPlainText -Force)) | Export-Clixml -LiteralPath (Join-Path $folder 'login.xml')
    $login = New-ScheduleConnection 'sql.example' 'VARIAN' (Join-Path $folder 'login.xml') $false
    Check ($login.Credential.UserId -eq 'reader' -and $login.ConnectionString -notmatch $secret) 'credential file'

    # File replacement
    $file = Join-Path $folder 'appointments.csv'
    [IO.File]::WriteAllText($file, 'old'); [IO.File]::SetLastWriteTime($file, (Get-Date).AddDays(-2))
    Save-ScheduleCsv 'new' $file
    Check ([IO.File]::ReadAllText($file) -eq 'new' -and ((Get-Date) - [IO.File]::GetLastWriteTime($file)).TotalMinutes -lt 5) 'replacement renews content and file time'
    Check (@(Get-ChildItem -LiteralPath $folder -Filter '*.tmp').Count -eq 0) 'no temporary file left'

    # A failed run must leave the old file untouched, so that it can become too old for ClearPlan.
    $before = [IO.File]::GetLastWriteTimeUtc($file)
    $previous = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $scriptPath -Server '127.0.0.1,1' -OutputPath $file 2>&1 | Out-Null
    $code = $LASTEXITCODE; $ErrorActionPreference = $previous
    Check ($code -eq 1 -and [IO.File]::ReadAllText($file) -eq 'new' -and [IO.File]::GetLastWriteTimeUtc($file) -eq $before) 'failed run keeps the old file'

    if ($CoreAssembly) {
        [void][Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $CoreAssembly).ProviderPath)
        $starter = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\ClearPlan.Script\Distribution\LocalPlanRules.json')) | ConvertFrom-Json
        $observationType = [AppDomain]::CurrentDomain.GetAssemblies() | ForEach-Object { try { $_.GetTypes() } catch { } } | Where-Object { $_.Name -eq 'LocalPlanObservation' } | Select-Object -First 1
        $rulesType = $observationType.Assembly.GetType('ClearPlan.Core.Review.LocalPlanRules', $false)
        if (-not $rulesType) { $rulesType = $observationType.Assembly.GetTypes() | Where-Object { $_.Name -eq 'LocalPlanRules' } | Select-Object -First 1 }
        foreach ($delimiter in ';', ',') {
            $rule = [ordered]@{ schemaVersion = 1; appointment = $starter.appointment }
            $rule.appointment.enabled = $true; $rule.appointment.csvPath = $file; $rule.appointment.separator = $delimiter
            foreach ($case in @(@('Linac 1', 'pass'), @('Linac 2', 'fail'))) {
                $day = (Get-Date).Date.AddDays(1).ToString('yyyy-MM-dd') + ' 08:00'
                Save-ScheduleCsv (ConvertTo-ScheduleCsv (Table @(, @('SYN-0815', $day, $case[0]))) $delimiter 1) $file
                $plan = [Activator]::CreateInstance($observationType)
                $plan.PatientId = 'SYN-0815'; $plan.PlanId = 'Test'; $plan.PlanLabel = 'Test'
                $units = New-Object 'System.Collections.Generic.List[string]'; $units.Add('Linac 1'); $plan.TreatmentUnits = $units
                $rows = $rulesType.GetMethod('Parse').Invoke($null, [object[]]@([string]($rule | ConvertTo-Json -Depth 6))).Evaluate($plan, (Get-Date), $null)
                Check (@($rows).Count -eq 1 -and @($rows)[0].Status -eq $case[1]) "ClearPlan rule reads the export ($delimiter, $($case[1])), got '$(@($rows)[0].Status)': $(@($rows)[0].Message)"
            }
        }
    }
}
finally { Remove-Item -LiteralPath $folder -Recurse -Force }
Write-Output "Schedule export: $script:count checks passed."
