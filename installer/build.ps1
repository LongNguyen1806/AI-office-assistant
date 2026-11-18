$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$slnPath = Join-Path $repoRoot 'OfficeAiChat.slnx'
$addInProj = Join-Path $repoRoot 'src\OfficeAiChat.AddIn\OfficeAiChat.AddIn.csproj'
$publishDir = Join-Path $repoRoot 'artifacts\publish'

Write-Host '=== 1. Restoring NuGet packages ==='
dotnet restore $slnPath
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host '=== 2. Building Release (TreatWarningsAsErrors=true) ==='
dotnet build $slnPath -c Release --no-restore
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host '=== 3. Running Unit Tests ==='
dotnet test $slnPath -c Release --no-build
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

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
