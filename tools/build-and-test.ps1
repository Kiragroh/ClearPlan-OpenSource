[CmdletBinding()]
param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Debug",

    [ValidateSet("x64", "AnyCPU")]
    [string]$Platform = "x64",

    [switch]$SkipPaperArtifacts,
    [string]$PublicationCaptureDirectory = "",
    [string]$NodeExecutable = "node"
)

$ErrorActionPreference = "Stop"
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..")).ProviderPath
if ($Configuration -eq 'Release' -and -not $SkipPaperArtifacts -and
    [string]::IsNullOrWhiteSpace($PublicationCaptureDirectory)) {
    throw 'Paper figures require -PublicationCaptureDirectory with reviewed publication-dual-layer captures, or use -SkipPaperArtifacts.'
}
$msbuild = & (Join-Path $PSScriptRoot "resolve-msbuild.ps1")

if ([string]::IsNullOrWhiteSpace($msbuild) -or
    -not (Test-Path -LiteralPath $msbuild -PathType Leaf)) {
    throw "The MSBuild resolver did not return an existing executable."
}

& (Join-Path $PSScriptRoot "build-and-test-dicom.ps1") -Configuration $Configuration -Platform $Platform
if ($LASTEXITCODE -ne 0) {
    throw "Locked RTPLAN build and tests failed with exit code $LASTEXITCODE."
}

& $msbuild `
    (Join-Path $root "ClearPlan.sln") `
    /t:Build `
    "/p:Configuration=$Configuration" `
    "/p:Platform=$Platform" `
    /m
if ($LASTEXITCODE -ne 0) {
    throw "ClearPlan solution build failed with exit code $LASTEXITCODE."
}

$testExecutable = Join-Path $root "artifacts\bin\$Configuration\ClearPlan.Core.Tests.exe"
if (-not (Test-Path -LiteralPath $testExecutable -PathType Leaf)) {
    throw "Core test executable is missing after the build: $testExecutable"
}

& $testExecutable
if ($LASTEXITCODE -ne 0) {
    throw "ClearPlan.Core.Tests failed with exit code $LASTEXITCODE."
}

& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "schedule-export\test-schedule-export.ps1") `
    -CoreAssembly (Join-Path $root "artifacts\bin\$Configuration\ClearPlan.Core.dll")
if ($LASTEXITCODE -ne 0) {
    throw "Schedule export tests failed with exit code $LASTEXITCODE."
}

& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "schedule-export\test-fhir-export.ps1")
if ($LASTEXITCODE -ne 0) {
    throw "FHIR schedule export tests failed with exit code $LASTEXITCODE."
}

$workbookValidator = Join-Path $PSScriptRoot "validate-constraint-workbook.py"
# The native report tools stay at the authors' site and are not part of the public tree.
$nativeReportTools = Join-Path $PSScriptRoot "clinical-report"
if (Test-Path -LiteralPath $nativeReportTools -PathType Container) {
    & python -B -m unittest discover -s $nativeReportTools -p "test_report_delivery_gate.py"
    if ($LASTEXITCODE -ne 0) {
        throw "Native report delivery guard tests failed with exit code $LASTEXITCODE."
    }
}
else {
    Write-Host "Native report delivery guard tests skipped: tools/clinical-report is not part of this tree."
}
if (Test-Path -LiteralPath $workbookValidator -PathType Leaf) {
    & python $workbookValidator
    if ($LASTEXITCODE -ne 0) {
        throw "Constraint workbook validation failed with exit code $LASTEXITCODE."
    }
}
else {
    Write-Host "Constraint workbook validation skipped until the validator is introduced."
}

$conversionTests = Join-Path $PSScriptRoot "test-constraint-csv-conversion.py"
& python $conversionTests
if ($LASTEXITCODE -ne 0) {
    throw "Constraint CSV conversion tests failed with exit code $LASTEXITCODE."
}

$rayStationTests = Join-Path $root "examples\raystation\tests"
& python -m unittest discover -s $rayStationTests -v
if ($LASTEXITCODE -ne 0) {
    throw "Illustrative RayStation adapter tests failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "test-raystation-contract.ps1") `
    -Root $root `
    -TestExecutable $testExecutable
if ($LASTEXITCODE -ne 0) {
    throw "RayStation-to-C# contract test failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-public-release.ps1") -Root $root
if ($LASTEXITCODE -ne 0) {
    throw "Public release validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-vendor-free-assemblies.ps1") -Root $root
if ($LASTEXITCODE -ne 0) {
    throw "Vendor-free assembly validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-ui-distinctiveness.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "UI distinctiveness validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-readonly-field-preview.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Read-only field preview validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-runner-skin.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Essentials runner skin validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-runner-resilience.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Runner path resilience validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-pqm-mousemove-safety.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "PQM mouse initialization safety validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-simulator-actions.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Simulator action validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-responsive-review.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Responsive review validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-clinical-plancheck-build.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Clinical PlanCheck build provenance validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-clinical-review-snapshot-builder.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Clinical review snapshot builder validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-clinical-shared-workspace.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Clinical shared workspace validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-network-source-bounds.ps1")
if ($LASTEXITCODE -ne 0) {
    throw "Network source bounds validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "validate-pqm-transaction-safety.ps1")
if ($LASTEXITCODE -ne 0) {
    throw "PQM transaction safety validation failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "test-public-simulator-package-input.ps1") `
    -Root $root
if ($LASTEXITCODE -ne 0) {
    throw "Simulator package-input tests failed with exit code $LASTEXITCODE."
}

& (Join-Path $PSScriptRoot "test-settings-ini-integration.ps1") -RepositoryRoot $root
if ($LASTEXITCODE -ne 0) {
    throw "Settings INI integration failed with exit code $LASTEXITCODE."
}

if ($Configuration -eq "Release") {
    $simulatorDirectory = Join-Path $root "artifacts\simulator\Release"
    & (Join-Path $PSScriptRoot "test-simulator.ps1") `
        -SimulatorDirectory $simulatorDirectory
    if ($LASTEXITCODE -ne 0) {
        throw "Simulator smoke test failed with exit code $LASTEXITCODE."
    }

    if (-not $SkipPaperArtifacts) {
    & python (Join-Path $PSScriptRoot "collect-paper-evidence.py")
    if ($LASTEXITCODE -ne 0) {
        throw "Paper evidence collection failed with exit code $LASTEXITCODE."
    }

    & python (Join-Path $PSScriptRoot "build-paper-figures.py") `
        --capture-dir $PublicationCaptureDirectory --output-dir (Join-Path $root 'paper\figures') `
        --node-executable $NodeExecutable
    if ($LASTEXITCODE -ne 0) {
        throw "Paper figure build failed with exit code $LASTEXITCODE."
    }

    & python (Join-Path $PSScriptRoot "build-technical-note-docx.py")
    if ($LASTEXITCODE -ne 0) {
        throw "Technical-note DOCX build failed with exit code $LASTEXITCODE."
    }
    }

    & (Join-Path $PSScriptRoot "validate-release-version.ps1") -Root $root -DevelopmentPreview
    if ($LASTEXITCODE -ne 0) {
        throw "Release version validation failed with exit code $LASTEXITCODE."
    }
}
else {
    & (Join-Path $PSScriptRoot "validate-release-version.ps1") `
        -Root $root `
        -SkipBinaries `
        -DevelopmentPreview
    if ($LASTEXITCODE -ne 0) {
        throw "Source version validation failed with exit code $LASTEXITCODE."
    }
}

Write-Host "ClearPlan build and test pipeline passed."
