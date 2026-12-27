<#
.SYNOPSIS
Writes upcoming appointments from the ARIA database to the CSV file read by the ClearPlan appointment rule.
.DESCRIPTION
Runs one SELECT and replaces the CSV file only after a complete, plausible result. After any error the old
file stays; ClearPlan stops using it once it is older than maximumFileAgeHours. The database is never changed.
Use a dedicated account that can only read. Without -CredentialPath the Windows account of the task is used.
.EXAMPLE
.\Export-ClearPlanSchedule.ps1 -Server sql.example -OutputPath D:\ClearPlan\appointments.csv
.EXAMPLE
.\Export-ClearPlanSchedule.ps1 -Server sql.example -CheckOnly
#>
[CmdletBinding()]
param(
    [string]$Server,
    [string]$Database = 'VARIAN',
    [string]$OutputPath,
    # File from: Get-Credential | Export-Clixml <file>. Only the same Windows user on the same computer can read it.
    [string]$CredentialPath,
    [ValidateRange(0, 366)][int]$DaysAhead = 30,
    [ValidateLength(1, 1)][string]$Delimiter = ';',
    [ValidateRange(1, 1000000)][int]$MinimumRows = 1,
    [string]$QueryPath,
    [switch]$TrustServerCertificate,
    # Runs the query and reports the number of rows. Writes no file.
    [switch]$CheckOnly
)

$ErrorActionPreference = 'Stop'
$ScheduleColumns = @('PatientId', 'Start', 'Machine')

function Assert-ReadOnlyQuery([string]$Query) {
    # Guards against an accidental edit. The protection is the read-only database account.
    $code = [regex]::Replace($Query, "(?s)/\*.*?\*/|--[^\r\n]*|'(?:[^']|'')*'|\[[^\]]*\]", ' ')
    if ($code -notmatch '^\s*SELECT\b') { throw 'The query must start with SELECT.' }
    if ($code -match ';\s*\S') { throw 'The query must be a single statement.' }
    if ($code -match '\b(INSERT|UPDATE|DELETE|MERGE|TRUNCATE|DROP|ALTER|CREATE|EXEC|EXECUTE|GRANT|REVOKE|DENY|INTO|BACKUP|RESTORE|SHUTDOWN|OPENROWSET|OPENQUERY)\b') {
        throw "The query contains the keyword '$($Matches[1])'. Only reading is allowed."
    }
}

function New-ScheduleConnection([string]$Server, [string]$Database, [string]$CredentialPath, [bool]$TrustServerCertificate) {
    $builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $builder['Data Source'] = $Server
    $builder['Initial Catalog'] = $Database
    $builder['Application Name'] = 'ClearPlan schedule export'
    $builder['ApplicationIntent'] = 'ReadOnly'
    $builder['Connect Timeout'] = 10
    $builder['Encrypt'] = $true
    $builder['TrustServerCertificate'] = $TrustServerCertificate
    if ([string]::IsNullOrWhiteSpace($CredentialPath)) {
        $builder['Integrated Security'] = $true
        return New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString)
    }
    $credential = Import-Clixml -LiteralPath $CredentialPath
    if ($credential -isnot [pscredential]) { throw 'The credential file does not contain a credential.' }
    $password = $credential.Password.Copy()
    $password.MakeReadOnly()
    $login = New-Object System.Data.SqlClient.SqlCredential($credential.UserName, $password)
    return New-Object System.Data.SqlClient.SqlConnection($builder.ConnectionString, $login)
}

function Read-Schedule($Connection, [string]$Query, [int]$DaysAhead) {
    $table = New-Object System.Data.DataTable
    $command = $Connection.CreateCommand()
    try {
        $Connection.Open()
        $command.CommandTimeout = 60
        # Give up instead of waiting for a lock held by clinical work.
        $command.CommandText = 'SET LOCK_TIMEOUT 5000'
        [void]$command.ExecuteNonQuery()
        $command.CommandText = $Query
        [void]$command.Parameters.Add('@DaysAhead', [System.Data.SqlDbType]::Int)
        $command.Parameters['@DaysAhead'].Value = $DaysAhead
        $reader = $command.ExecuteReader()
        try { $table.Load($reader) } finally { $reader.Dispose() }
    }
    finally { $command.Dispose(); $Connection.Dispose() }
    return , $table
}

function ConvertTo-ScheduleCsv([System.Data.DataTable]$Table, [string]$Delimiter, [int]$MinimumRows) {
    $names = @($Table.Columns | ForEach-Object { $_.ColumnName })
    if (($names -join '|') -ne ($ScheduleColumns -join '|')) { throw "The query must return exactly: $($ScheduleColumns -join ', ')." }
    if ($Table.Rows.Count -lt $MinimumRows) { throw "The query returned $($Table.Rows.Count) rows, expected at least $MinimumRows." }
    $special = ($Delimiter + "`"").ToCharArray()
    $text = New-Object System.Text.StringBuilder
    [void]$text.Append(($ScheduleColumns -join $Delimiter)).Append("`r`n")
    $number = 0
    foreach ($row in $Table.Rows) {
        $number++
        $values = foreach ($name in $ScheduleColumns) {
            $value = ([string]$row[$name] -replace '[\r\n\t]+', ' ').Trim()
            if ($value.Length -eq 0) { throw "Row $number has no value for $name." }
            if ($name -eq 'Start') {
                $when = [datetime]::MinValue
                if (-not [datetime]::TryParseExact($value, 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture,
                        [Globalization.DateTimeStyles]::None, [ref]$when)) { throw "Row $number has no start in the form yyyy-MM-dd HH:mm." }
            }
            if ($value.IndexOfAny($special) -ge 0) { '"' + $value.Replace('"', '""') + '"' } else { $value }
        }
        [void]$text.Append(($values -join $Delimiter)).Append("`r`n")
    }
    return $text.ToString()
}

function Save-ScheduleCsv([string]$Text, [string]$Path) {
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if (-not (Test-Path -LiteralPath (Split-Path -Parent $full) -PathType Container)) { throw 'The output folder does not exist.' }
    $temporary = $full + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    try {
        [IO.File]::WriteAllText($temporary, $Text, (New-Object System.Text.UTF8Encoding($false)))
        for ($attempt = 1; ; $attempt++) {
            try {
                # Replacing in one step means that ClearPlan never reads a half-written file.
                if ([IO.File]::Exists($full)) { [IO.File]::Replace($temporary, $full, [NullString]::Value) } else { [IO.File]::Move($temporary, $full) }
                break
            }
            catch { if ($attempt -ge 5) { throw }; Start-Sleep -Milliseconds 400 }
        }
    }
    finally { if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) } }
}

# Dot-sourcing loads the functions for the tests without connecting.
if ($MyInvocation.InvocationName -eq '.') { return }

try {
    if ([string]::IsNullOrWhiteSpace($Server)) { throw 'Set -Server.' }
    if (-not $CheckOnly -and [string]::IsNullOrWhiteSpace($OutputPath)) { throw 'Set -OutputPath or use -CheckOnly.' }
    if ([string]::IsNullOrWhiteSpace($QueryPath)) { $QueryPath = Join-Path $PSScriptRoot 'appointments.sql' }
    $query = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $QueryPath).ProviderPath)
    Assert-ReadOnlyQuery $query
    $table = Read-Schedule (New-ScheduleConnection $Server $Database $CredentialPath $TrustServerCertificate.IsPresent) $query $DaysAhead
    $csv = ConvertTo-ScheduleCsv $table $Delimiter $MinimumRows
    if ($CheckOnly) { Write-Output "Check passed: $($table.Rows.Count) appointments. No file was written." }
    else { Save-ScheduleCsv $csv $OutputPath; Write-Output "Export written: $($table.Rows.Count) appointments." }
    exit 0
}
catch {
    [Console]::Error.WriteLine('Schedule export failed: ' + $_.Exception.GetBaseException().Message)
    exit 1
}
