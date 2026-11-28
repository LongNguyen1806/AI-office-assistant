# -SkipPerfGate: build without the Word performance gate (machine without Office). Not for a release build.
param([switch]$SkipPerfGate)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$webDir = Join-Path $repoRoot 'src\OfficeAiChat.UI\web'
$slnPath = Join-Path $repoRoot 'OfficeAiChat.slnx'
$addInProj = Join-Path $repoRoot 'src\OfficeAiChat.AddIn\OfficeAiChat.AddIn.csproj'
$publishDir = Join-Path $repoRoot 'artifacts\publish'

Write-Host '=== 0. Building Frontend (React + TypeScript + Vite) ==='
Push-Location $webDir
try {
    if (-not (Test-Path (Join-Path $webDir 'node_modules'))) {
        if (Test-Path (Join-Path $webDir 'package-lock.json')) {
            npm ci
        }
        else {
            npm install
        }
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    }

    npm run typecheck
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

    npm run build
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
finally {
    Pop-Location
}

Write-Host '=== 1. Restoring NuGet packages ==='
dotnet restore $slnPath
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host '=== 2. Building Release (TreatWarningsAsErrors=true) ==='
dotnet build $slnPath -c Release --no-restore
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host '=== 3. Running Unit Tests ==='
dotnet test $slnPath -c Release --no-build
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host '=== 3b. Performance gate (DOC/large-document-performance-process.md) ==='
# Every add-in entry point is timed on the Word corpus (+ the real files listed in artifacts\perf-corpus\real-files.txt)
# against the budgets of section 2, in hidden Word instances the harness starts itself. Over budget or Word dying
# fails the build.
if ($SkipPerfGate) {
    Write-Host 'SKIPPED (-SkipPerfGate)'
}
else {
    $perfExe = Join-Path $repoRoot 'tests\OfficeAiChat.RealOfficeTests\bin\Release\net10.0-windows\OfficeAiChat.RealOfficeTests.exe'
    $corpusDir = Join-Path $repoRoot 'artifacts\perf-corpus'
    if (-not (Test-Path (Join-Path $corpusDir 'W-M.docx')) -or -not (Test-Path (Join-Path $corpusDir 'X-L.xlsx')) -or -not (Test-Path (Join-Path $corpusDir 'P-L.pptx'))) {
        & $perfExe --make-corpus
        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    }

    & $perfExe --perf '--perf-timeout=60'
    if ($LASTEXITCODE -ne 0) {
        Write-Host 'Performance gate FAILED - see artifacts\perf-results (newest file).'
        exit $LASTEXITCODE
    }
}

Write-Host '=== 4. Publishing OfficeAiChat.AddIn (win-x64) ==='
if (Test-Path $publishDir) {
    Remove-Item -Path $publishDir -Recurse -Force
}
dotnet publish $addInProj -c Release -r win-x64 --self-contained false -o $publishDir
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host '=== 5. Building Installer (Inno Setup 6) ==='
$iscc = Get-Command 'ISCC.exe' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source
if (-not $iscc) {
    $candidates = @(
        (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'),
        'C:\Program Files (x86)\Inno Setup 6\ISCC.exe',
        'C:\Program Files\Inno Setup 6\ISCC.exe'
    )
    $iscc = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
}

if ($iscc) {
    $issPath = Join-Path $PSScriptRoot 'setup.iss'
    & $iscc $issPath
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    Write-Host "Installer created in $repoRoot\artifacts\OfficeAiChat-Setup.exe"
}
else {
    Write-Host "NOTE: Inno Setup 6 (ISCC.exe) not found. Publish output is ready at: $publishDir"
    Write-Host "Install Inno Setup 6 and re-run build.ps1 to generate OfficeAiChat-Setup.exe."
}
