<#
.SYNOPSIS
Writes upcoming appointments from the ARIA FHIR service to the CSV file read by the ClearPlan appointment rule.
.DESCRIPTION
Only reads: devices of the type RadiationDevice, their appointments and the ID of each patient. The CSV file is
replaced only after a complete result. After any error the old file stays; ClearPlan stops using it once it is
older than maximumFileAgeHours. Needs a FHIR client with the scopes named in -Scope and nothing more.
.EXAMPLE
.\Export-ClearPlanScheduleFhir.ps1 -BaseUrl https://aria.example:55370/fhir/r4 -TokenUrl https://aria.example:44333/tokenservice/connect/token -CredentialPath D:\ClearPlan\fhir-client.xml -OutputPath D:\ClearPlan\appointments.csv
#>
#requires -Version 5.1
#requires -PSEdition Desktop
[CmdletBinding()]
param(
    [string]$BaseUrl,
    [string]$TokenUrl,
    # File from: Get-Credential | Export-Clixml <file>, with client ID and client secret.
    # Only the same Windows user on the same computer can read it.
    [string]$CredentialPath,
    [string]$OutputPath,
    # The service needs about 0.1 to 0.3 s per appointment, so a longer period takes noticeably longer.
    [ValidateRange(0, 366)][int]$DaysAhead = 14,
    # Machine IDs as in ARIA, separated by commas. Default: all treatment machines.
    [string]$Machine,
    [ValidateLength(1, 1)][string]$Delimiter = ';',
    [ValidateRange(1, 1000000)][int]$MinimumRows = 1,
    [string]$Scope = 'system/Appointment.rs system/Device.rs system/Patient.rs',
    [string]$PatientIdentifierSystem = 'http://varian.com/fhir/identifier/Patient/ARIAID1',
    # SHA-256 fingerprints, only for a server certificate that Windows does not trust. Ask your administrator.
    [string]$FhirCertificateSha256,
    [string]$TokenCertificateSha256,
    # Reads the appointments and reports their number. Writes no file.
    [switch]$CheckOnly
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScheduleCsv.ps1')

if (-not ('ClearPlanFhirTls' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Linq;
using System.Net;
using System.Net.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
public static class ClearPlanFhirTls
{
    // Applies to this request only. The setting of the process stays unchanged.
    public static void Bind(HttpWebRequest request, string sha256)
    { request.ServerCertificateValidationCallback = (sender, certificate, chain, errors) => Accept(sha256, certificate, chain, errors); }

    // Without a fingerprint Windows decides. With one, only this certificate is accepted, and only an unknown issuer is tolerated.
    public static bool Accept(string sha256, X509Certificate certificate, X509Chain chain, SslPolicyErrors errors)
    {
        if (certificate == null) return false;
        if (string.IsNullOrEmpty(sha256)) return errors == SslPolicyErrors.None;
        string actual;
        using (var sha = SHA256.Create()) actual = BitConverter.ToString(sha.ComputeHash(certificate.GetRawCertData())).Replace("-", "");
        if (!string.Equals(actual, sha256, StringComparison.OrdinalIgnoreCase)) return false;
        if (errors == SslPolicyErrors.None) return true;
        return errors == SslPolicyErrors.RemoteCertificateChainErrors && chain != null && chain.ChainStatus.Length > 0
            && chain.ChainStatus.All(item => item.Status == X509ChainStatusFlags.UntrustedRoot || item.Status == X509ChainStatusFlags.NoError);
    }
}
'@
}

function Get-HttpsAddress([string]$Text, [string]$Name) {
    $address = $null
    if (-not [uri]::TryCreate(([string]$Text).Trim().TrimEnd('/'), [UriKind]::Absolute, [ref]$address) -or $address.Scheme -ne 'https' -or
        $address.UserInfo -or $address.Query -or $address.Fragment) { throw "Set -$Name to an https address without login or parameters." }
    return $address
}

function Invoke-FhirRequest([uri]$Address, [string]$CertificateSha256, [string]$Token, [string]$Form) {
    $request = [Net.WebRequest]::CreateHttp($Address)
    $request.AllowAutoRedirect = $false
    $request.Timeout = 120000; $request.ReadWriteTimeout = 120000
    $request.Accept = 'application/json'
    [ClearPlanFhirTls]::Bind($request, ($CertificateSha256 -replace '[:\s]', ''))
    if ($Token) { $request.Headers.Add('Authorization', "Bearer $Token") }
    try {
        if ($Form) {
            $request.Method = 'POST'; $request.ContentType = 'application/x-www-form-urlencoded'
            $bytes = [Text.Encoding]::UTF8.GetBytes($Form)
            $stream = $request.GetRequestStream(); try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
        }
        $response = $request.GetResponse()
    }
    catch {
        # Name the status only. The answer of the server could contain patient data.
        $failure = $_.Exception.GetBaseException(); $answer = $failure.Response
        if ($answer) { $status = [int]$answer.StatusCode; $answer.Dispose(); throw "$($Address.Host) answered with HTTP $status." }
        throw "$($Address.Host): $($failure.Message)"
    }
    try {
        if ([int]$response.StatusCode -ne 200) { throw "$($Address.Host) answered with HTTP $([int]$response.StatusCode)." }
        $reader = New-Object IO.StreamReader($response.GetResponseStream(), [Text.Encoding]::UTF8)
        try { return ($reader.ReadToEnd() | ConvertFrom-Json) } finally { $reader.Dispose() }
    }
    finally { $response.Dispose() }
}

function New-FhirReader([uri]$TokenAddress, [pscredential]$Client, [string]$Scope, [string]$FhirCertificateSha256, [string]$TokenCertificateSha256) {
    $state = @{ Token = ''; Until = [datetime]::MinValue }
    $send = ${function:Invoke-FhirRequest}
    return {
        param([uri]$Address)
        # A token is valid for some minutes only. Get a new one before it ends.
        if ([datetime]::UtcNow -ge $state.Until) {
            $values = [ordered]@{ grant_type = 'client_credentials'; client_id = $Client.UserName; client_secret = $Client.GetNetworkCredential().Password; scope = $Scope }
            $form = @($values.Keys | ForEach-Object { $_ + '=' + [uri]::EscapeDataString($values[$_]) }) -join '&'
            $answer = & $send $TokenAddress $TokenCertificateSha256 '' $form
            if (-not $answer.access_token) { throw 'The token service returned no token.' }
            $state.Token = $answer.access_token
            $state.Until = [datetime]::UtcNow.AddSeconds([Math]::Max(0, [int]$answer.expires_in - 150))
        }
        & $send $Address $FhirCertificateSha256 $state.Token ''
    }.GetNewClosure()
}

function Read-FhirPages([scriptblock]$Get, [uri]$Base, [string]$Search) {
    $next = [uri]($Base.AbsoluteUri + '/' + $Search)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    while ($next) {
        if (-not $seen.Add($next.AbsoluteUri)) { throw 'The service returned the same page twice.' }
        if ($seen.Count -gt 2000) { throw 'The service returned too many pages.' }
        $bundle = & $Get $next
        $resources = if ($bundle.resourceType -eq 'Bundle') { @($bundle.entry | Where-Object { $_ } | ForEach-Object { $_.resource }) } else { @($bundle) }
        foreach ($message in @($resources | Where-Object { $_.resourceType -eq 'OperationOutcome' })) {
            $serious = @($message.issue | Where-Object { $_.severity -in 'error', 'fatal' })
            if ($serious.Count -gt 0) { throw "The service answered '$($serious[0].code)' instead of data." }
        }
        if ($bundle.resourceType -ne 'Bundle') { throw 'The service did not return a search result.' }
        $resources
        $link = @($bundle.link | Where-Object { $_.relation -eq 'next' } | ForEach-Object { $_.url })
        $next = if ($link.Count -gt 0) { [uri]$link[0] } else { $null }
        # The token must never reach another server.
        if ($next -and ($next.Scheme -ne $Base.Scheme -or $next.Authority -ne $Base.Authority)) { throw 'The next page is on another server and was not requested.' }
    }
}

function Read-FhirSchedule([scriptblock]$Get, [uri]$Base, [datetime]$FirstDay, [int]$DaysAhead, [string]$PatientIdentifierSystem, [string[]]$Machine) {
    $devices = [ordered]@{}
    foreach ($device in @(Read-FhirPages $Get $Base 'Device?_count=100')) {
        # Treatment machines only. A planning CT is also a device and would look like a mismatch.
        if ($device.resourceType -ne 'Device' -or @($device.type.coding | ForEach-Object { $_.code }) -notcontains 'RadiationDevice') { continue }
        $name = @($device.identifier | Where-Object { $_.system -like '*/identifier/Device/Id' } | ForEach-Object { $_.value })
        if ($name.Count -ne 1) { throw 'A treatment machine has no unique ID.' }
        $devices[[string]$device.id] = [string]$name[0]
    }
    if ($Machine) {
        foreach ($name in $Machine) { if (@($devices.Values) -notcontains $name) { throw "The service has no treatment machine '$name'." } }
        foreach ($id in @($devices.Keys)) { if ($Machine -notcontains $devices[$id]) { $devices.Remove($id) } }
    }
    if ($devices.Count -eq 0) { throw 'The service returned no treatment machine.' }

    $invariant = [Globalization.CultureInfo]::InvariantCulture
    $range = 'date=ge{0}&date=lt{1}' -f $FirstDay.ToString('yyyy-MM-dd', $invariant), $FirstDay.AddDays($DaysAhead + 1).ToString('yyyy-MM-dd', $invariant)
    $rows = New-Object 'System.Collections.Generic.SortedSet[string]'([StringComparer]::Ordinal)
    foreach ($id in $devices.Keys) {
        $found = @(Read-FhirPages $Get $Base "Appointment?actor=Device/$id&$range&_count=50&_include=Appointment:patient")
        $patients = @{}
        foreach ($patient in @($found | Where-Object { $_.resourceType -eq 'Patient' })) {
            $patients["Patient/$($patient.id)"] = @($patient.identifier | Where-Object { $_.system -eq $PatientIdentifierSystem } | ForEach-Object { $_.value })
        }
        foreach ($appointment in @($found | Where-Object { $_.resourceType -eq 'Appointment' })) {
            if ($appointment.status -in 'cancelled', 'noshow', 'entered-in-error') { continue }
            $who = @($appointment.participant | ForEach-Object { $_.actor.reference } | Where-Object { $_ -like 'Patient/*' })
            # Machine blocks, for example for maintenance, have no patient.
            if ($who.Count -eq 0) { continue }
            if ($who.Count -gt 1 -or -not $patients.ContainsKey($who[0])) { throw 'An appointment came without its patient.' }
            if ($patients[$who[0]].Count -ne 1) { throw 'A patient has no unique patient ID in the configured identifier system.' }
            $when = [datetimeoffset]::MinValue
            if ([string]$appointment.start -notmatch 'T\d\d:\d\d.*(Z|[+-]\d\d:\d\d)$' -or
                -not [datetimeoffset]::TryParse($appointment.start, $invariant, [Globalization.DateTimeStyles]::None, [ref]$when)) { throw 'An appointment has no readable start.' }
            [void]$rows.Add(($when.LocalDateTime.ToString('yyyy-MM-dd HH:mm', $invariant), $patients[$who[0]][0], $devices[$id]) -join "`t")
        }
    }
    $table = New-Object System.Data.DataTable
    foreach ($column in $ScheduleColumns) { [void]$table.Columns.Add($column, [string]) }
    foreach ($row in $rows) { $part = $row.Split("`t"); [void]$table.Rows.Add([object[]]@($part[1], $part[0], $part[2])) }
    return , $table
}

# Dot-sourcing loads the functions for the tests without connecting.
if ($MyInvocation.InvocationName -eq '.') { return }

try {
    if (-not $CheckOnly -and [string]::IsNullOrWhiteSpace($OutputPath)) { throw 'Set -OutputPath or use -CheckOnly.' }
    if ([string]::IsNullOrWhiteSpace($CredentialPath)) { throw 'Set -CredentialPath.' }
    $base = Get-HttpsAddress $BaseUrl 'BaseUrl'
    $tokenAddress = Get-HttpsAddress $TokenUrl 'TokenUrl'
    $client = Import-Clixml -LiteralPath $CredentialPath
    if ($client -isnot [pscredential]) { throw 'The credential file does not contain a credential.' }
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $names = @(([string]$Machine).Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $get = New-FhirReader $tokenAddress $client $Scope $FhirCertificateSha256 $TokenCertificateSha256
    $table = Read-FhirSchedule $get $base (Get-Date).Date $DaysAhead $PatientIdentifierSystem $names
    $csv = ConvertTo-ScheduleCsv $table $Delimiter $MinimumRows
    if ($CheckOnly) { Write-Output "Check passed: $($table.Rows.Count) appointments. No file was written." }
    else { Save-ScheduleCsv $csv $OutputPath; Write-Output "Export written: $($table.Rows.Count) appointments." }
    exit 0
}
catch {
    [Console]::Error.WriteLine('Schedule export failed: ' + $_.Exception.GetBaseException().Message)
    exit 1
}
