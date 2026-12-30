<# Tests the FHIR export without a server. The answers follow the ARIA API implementation guide. All data are invented. #>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$script:count = 0
function Check([bool]$Condition, [string]$Name) { if (-not $Condition) { throw "FAILED: $Name" }; $script:count++ }
function Fails([scriptblock]$Action, [string]$Pattern, [string]$Name) {
    $message = ''; try { & $Action | Out-Null } catch { $message = $_.Exception.GetBaseException().Message }
    if ($message -notmatch $Pattern) { throw "FAILED: $Name (message: '$message')" }; $script:count++
}
$scriptPath = Join-Path $PSScriptRoot 'Export-ClearPlanScheduleFhir.ps1'
. $scriptPath

$base = 'https://fhir.example:55370/fhir/r4'
$idSystem = 'http://varian.com/fhir/identifier/Patient/ARIAID1'
function Device($Id, $Name, $Type = 'RadiationDevice') {
    @{ resourceType = 'Device'; id = $Id; status = 'active'; type = @{ coding = @(@{ code = $Type }) }
        identifier = @(@{ system = 'http://varian.com/fhir/identifier/Device/Id'; value = $Name }) }
}
function Patient($Id, $Number) {
    @{ resourceType = 'Patient'; id = $Id; identifier = @(@{ system = 'urn:dicom:uid'; value = '1.2.3' }, @{ system = $idSystem; value = $Number }) }
}
function Appointment($Start, $Patient, [string[]]$Devices, $Status = 'booked') {
    $actors = @(@{ actor = @{ reference = 'HealthcareService/HealthcareService-1' } }) + @($Devices | ForEach-Object { @{ actor = @{ reference = "Device/$_" } } })
    if ($Patient) { $actors += @{ actor = @{ reference = "Patient/$Patient" } } }
    @{ resourceType = 'Appointment'; id = [guid]::NewGuid().ToString(); status = $Status; start = $Start; participant = $actors }
}
function Bundle([object[]]$Resources, [string]$Next) {
    $links = @(@{ relation = 'self'; url = $base }); if ($Next) { $links += @{ relation = 'next'; url = $Next } }
    @{ resourceType = 'Bundle'; type = 'searchset'; link = $links; entry = @($Resources | ForEach-Object { @{ resource = $_ } }) } | ConvertTo-Json -Depth 12
}
# Answers by address. An unexpected address fails the test.
$script:answers = @{}; $script:asked = @()
$get = { param([uri]$Address) $script:asked += $Address.AbsoluteUri
    if (-not $script:answers.ContainsKey($Address.AbsoluteUri)) { throw "Unexpected address $($Address.AbsoluteUri)" }
    $script:answers[$Address.AbsoluteUri] | ConvertFrom-Json }
$range = 'date=ge2026-01-16&date=lt2026-01-24&_count=50&_include=Appointment:patient'
function Start-Case([hashtable]$More) { $script:asked = @(); $script:answers = @{ "$base/Device?_count=100" = (Bundle @((Device 'D-1' 'Linac 1'), (Device 'D-2' 'Linac 2'), (Device 'D-3' 'CT' 'ImagingDevice'))) }
    foreach ($key in $More.Keys) { $script:answers[$key] = $More[$key] } }
function Read-Case([string[]]$Machine) { Read-FhirSchedule $get ([uri]$base) ([datetime]'2026-01-16') 7 $idSystem $Machine }
function Lines($Table) { @($Table.Rows | ForEach-Object { "$($_.PatientId)|$($_.Start)|$($_.Machine)" }) -join ' ' }
$one = "$base/Appointment?actor=Device/D-1&$range"; $two = "$base/Appointment?actor=Device/D-2&$range"
$offset = [TimeZoneInfo]::Local.GetUtcOffset([datetime]'2026-01-16 08:00'); $zone = '{0}{1:hh\:mm}' -f $(if ($offset -lt [timespan]::Zero) { '-' } else { '+' }), $offset
$eight = "2026-01-16T08:00:00.000$zone"; $nine = "2026-01-17T09:30:00.000$zone"

# Two machines, two pages
Start-Case @{ $one = (Bundle @((Appointment $nine 'P-1' 'D-1'), (Patient 'P-1' '000815')) "${base}?_getpages=abc&_getpagesoffset=50")
    "${base}?_getpages=abc&_getpagesoffset=50" = (Bundle @((Appointment $eight 'P-1' 'D-1'), (Patient 'P-1' '000815'))); $two = (Bundle @((Appointment $eight 'P-2' 'D-2'), (Patient 'P-2' '42'))) }
$table = Read-Case
Check ((Lines $table) -ceq '000815|2026-01-16 08:00|Linac 1 42|2026-01-16 08:00|Linac 2 000815|2026-01-17 09:30|Linac 1') "all pages and machines, sorted, IDs unchanged: $(Lines $table)"
Check ((ConvertTo-ScheduleCsv $table ';' 1) -ceq "PatientId;Start;Machine`r`n000815;2026-01-16 08:00;Linac 1`r`n42;2026-01-16 08:00;Linac 2`r`n000815;2026-01-17 09:30;Linac 1`r`n") 'same CSV as the SQL connector'
Check (@($script:asked | Where-Object { $_ -match 'D-3' }).Count -eq 0) 'a planning CT is not queried'

# Status, blocks without a patient, duplicates, time zone
Start-Case @{ $one = (Bundle @((Appointment $eight 'P-1' 'D-1' 'cancelled'), (Appointment $eight 'P-1' 'D-1' 'noshow'), (Appointment $eight 'P-1' 'D-1' 'entered-in-error'),
        (Appointment $eight $null @('D-1', 'D-2')), (Appointment $nine 'P-1' 'D-1' 'fulfilled'), (Appointment $nine 'P-1' 'D-1'), (Patient 'P-1' '7'))); $two = (Bundle @()) }
Check ((Lines (Read-Case)) -ceq '7|2026-01-17 09:30|Linac 1') 'cancelled entries, blocks and duplicates are left out'
$utc = ([datetimeoffset]$eight).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
Start-Case @{ $one = (Bundle @((Appointment $utc 'P-1' 'D-1'), (Patient 'P-1' '7'))); $two = (Bundle @()) }
Check ((Lines (Read-Case)) -ceq '7|2026-01-16 08:00|Linac 1') 'time in UTC is converted to local time'

# Selected machines
Start-Case @{ $two = (Bundle @((Appointment $eight 'P-2' 'D-2'), (Patient 'P-2' '42'))) }
Check ((Lines (Read-Case 'Linac 2')) -ceq '42|2026-01-16 08:00|Linac 2') 'only the selected machine is queried'
Start-Case @{}; Fails { Read-Case 'Linac 9' } 'Linac 9' 'unknown machine'

# An incomplete answer must stop the export instead of shortening the file.
$good = Bundle @()
Start-Case @{ $one = (Bundle @((Appointment $eight 'P-9' 'D-1'))); $two = $good }; Fails { Read-Case } 'patient' 'patient missing in the answer'
Start-Case @{ $one = (Bundle @((Appointment $eight 'P-1' 'D-1'), @{ resourceType = 'Patient'; id = 'P-1'; identifier = @(@{ system = 'other'; value = '1' }) })); $two = $good }; Fails { Read-Case } 'patient ID' 'patient without the configured ID'
Start-Case @{ $one = (Bundle @((Appointment '2026-01-16' 'P-1' 'D-1'), (Patient 'P-1' '7'))); $two = $good }; Fails { Read-Case } 'start' 'appointment without a time'
Start-Case @{ $one = (Bundle @(@{ resourceType = 'OperationOutcome'; issue = @(@{ severity = 'error'; code = 'too-costly' }) })); $two = $good }; Fails { Read-Case } 'too-costly' 'server message instead of data'
Start-Case @{ $one = '{"resourceType":"OperationOutcome","issue":[{"severity":"error","code":"invalid"}]}'; $two = $good }; Fails { Read-Case } 'invalid' 'server message instead of a bundle'
Start-Case @{ $one = (Bundle @() "$base`?_getpages=x"); "$base`?_getpages=x" = (Bundle @() "$base`?_getpages=x"); $two = $good }; Fails { Read-Case } 'page' 'repeated page'
Start-Case @{ $one = (Bundle @() 'https://other.example/fhir/r4?_getpages=x'); $two = $good }; Fails { Read-Case } 'another server' 'link to another server is not followed'
Check (@($script:asked | Where-Object { $_ -match 'other\.example' }).Count -eq 0) 'nothing is sent to another server'
$script:answers = @{ "$base/Device?_count=100" = (Bundle @((Device 'D-3' 'CT' 'ImagingDevice'))) }; Fails { Read-Case } 'treatment machine' 'no treatment machine'

# Certificates: normal trust, or exactly the certificate named by the department
$rsa = [Security.Cryptography.RSA]::Create(2048)
$request = New-Object Security.Cryptography.X509Certificates.CertificateRequest('CN=fhir.example', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
$certificate = $request.CreateSelfSigned([datetimeoffset]::Now.AddDays(-1), [datetimeoffset]::Now.AddDays(1))
$expired = $request.CreateSelfSigned([datetimeoffset]::Now.AddDays(-9), [datetimeoffset]::Now.AddDays(-1))
function Sha($Item) { [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($Item.RawData)).Replace('-', '') }
function Chain($Item) { $chain = New-Object Security.Cryptography.X509Certificates.X509Chain; $chain.ChainPolicy.RevocationMode = 'NoCheck'; [void]$chain.Build($Item); return , $chain }
$root = [Net.Security.SslPolicyErrors]::RemoteCertificateChainErrors
Check ([ClearPlanFhirTls]::Accept('', $certificate, $null, [Net.Security.SslPolicyErrors]::None)) 'trusted certificate'
Check (-not [ClearPlanFhirTls]::Accept('', $certificate, (Chain $certificate), $root)) 'untrusted certificate without a fingerprint'
Check ([ClearPlanFhirTls]::Accept((Sha $certificate), $certificate, (Chain $certificate), $root)) 'named private certificate'
Check (-not [ClearPlanFhirTls]::Accept(('0' * 64), $certificate, (Chain $certificate), $root)) 'other fingerprint'
Check (-not [ClearPlanFhirTls]::Accept((Sha $certificate), $certificate, (Chain $certificate), ($root -bor [Net.Security.SslPolicyErrors]::RemoteCertificateNameMismatch))) 'wrong host name'
Check (-not [ClearPlanFhirTls]::Accept((Sha $expired), $expired, (Chain $expired), $root)) 'expired certificate'

# Addresses and the whole script
Fails { Get-HttpsAddress 'http://fhir.example/fhir/r4' 'BaseUrl' } 'https' 'unencrypted address'
Fails { Get-HttpsAddress 'https://user:x@fhir.example/fhir/r4' 'BaseUrl' } 'https' 'login in the address'
Check ((Get-HttpsAddress "$base/" 'BaseUrl').AbsoluteUri -ceq $base) 'trailing slash is removed'
$folder = Join-Path ([IO.Path]::GetTempPath()) ('clearplan-fhir-' + [guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory -Path $folder)
try {
    $secret = [guid]::NewGuid().ToString('N')
    New-Object pscredential('client', (ConvertTo-SecureString $secret -AsPlainText -Force)) | Export-Clixml -LiteralPath (Join-Path $folder 'client.xml')
    $file = Join-Path $folder 'appointments.csv'; [IO.File]::WriteAllText($file, 'old'); $before = [IO.File]::GetLastWriteTimeUtc($file)
    $arguments = "-BaseUrl https://127.0.0.1:1/fhir/r4 -TokenUrl https://127.0.0.1:1/token -CredentialPath '$folder\client.xml' -OutputPath '$file'"
    foreach ($call in "& '$scriptPath' $arguments", "function Start-Export { & '$scriptPath' $arguments }; Start-Export") {
        $previous = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$call; exit `$LASTEXITCODE" 2>&1 | Out-String
        $code = $LASTEXITCODE; $ErrorActionPreference = $previous
        Check ($code -eq 1 -and $output -match 'failed: 127\.0\.0\.1: ' -and $output -notmatch $secret) "failed run ends with code 1, names the server and shows no secret: $output"
    }
    Check ([IO.File]::ReadAllText($file) -eq 'old' -and [IO.File]::GetLastWriteTimeUtc($file) -eq $before) 'failed run keeps the old file'
}
finally { Remove-Item -LiteralPath $folder -Recurse -Force }
Write-Output "FHIR schedule export: $script:count checks passed."
