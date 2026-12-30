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
. (Join-Path $PSScriptRoot 'ScheduleCsv.ps1')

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
