$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$publishDll = Join-Path $repoRoot 'artifacts\publish\OfficeAiChat.AddIn.comhost.dll'
$binDll = Join-Path $repoRoot 'src\OfficeAiChat.AddIn\bin\Release\net10.0-windows\OfficeAiChat.AddIn.comhost.dll'

$candidates = @($publishDll, $binDll) | Where-Object { Test-Path $_ }
if (-not $candidates) {
    throw "Cannot find OfficeAiChat.AddIn.comhost.dll. Run dotnet build or installer\build.ps1 first."
}

$newestDll = $candidates | Sort-Object { (Get-Item $_).LastWriteTimeUtc } -Descending | Select-Object -First 1
$comhostPath = (Resolve-Path $newestDll).Path

Write-Host "Registering COM host (HKCU): $comhostPath"

$connectClsid = '{7A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D}'
$paneClsid = '{8F1D2C3A-4B5E-4C6D-9E8F-1A2B3C4D5E6F}'

function Register-ComClass {
    param(
        [string]$ProgId,
        [string]$Clsid,
        [string]$Description,
        [switch]$IsActiveXControl
    )

    $progIdKey = "HKCU:\Software\Classes\$ProgId"
    New-Item -Path "$progIdKey\CLSID" -Force | Out-Null
    Set-ItemProperty -Path $progIdKey -Name '(Default)' -Value $Description
    Set-ItemProperty -Path "$progIdKey\CLSID" -Name '(Default)' -Value $Clsid

    $clsidKey = "HKCU:\Software\Classes\CLSID\$Clsid"
    New-Item -Path "$clsidKey\InprocServer32" -Force | Out-Null
    New-Item -Path "$clsidKey\ProgID" -Force | Out-Null
    New-Item -Path "$clsidKey\Programmable" -Force | Out-Null

    Set-ItemProperty -Path $clsidKey -Name '(Default)' -Value $Description
    Set-ItemProperty -Path "$clsidKey\InprocServer32" -Name '(Default)' -Value $comhostPath
    Set-ItemProperty -Path "$clsidKey\InprocServer32" -Name 'ThreadingModel' -Value 'Both'
    Set-ItemProperty -Path "$clsidKey\ProgID" -Name '(Default)' -Value $ProgId

    if ($IsActiveXControl) {
        New-Item -Path "$clsidKey\Control" -Force | Out-Null
    }
}

Register-ComClass -ProgId 'OfficeAiChat.Connect' -Clsid $connectClsid -Description 'Office AI Assistant Add-in'
Register-ComClass -ProgId 'OfficeAiChat.TaskPaneControl' -Clsid $paneClsid -Description 'Office AI Assistant Task Pane' -IsActiveXControl

foreach ($app in @('Word', 'Excel', 'PowerPoint')) {
    $addinKey = "HKCU:\Software\Microsoft\Office\$app\Addins\OfficeAiChat.Connect"
    New-Item -Path $addinKey -Force | Out-Null
    Set-ItemProperty -Path $addinKey -Name 'FriendlyName' -Value 'Office AI Assistant'
    Set-ItemProperty -Path $addinKey -Name 'Description' -Value 'AI Chat Sidebar integrated with agy CLI'
    Set-ItemProperty -Path $addinKey -Name 'LoadBehavior' -Value 3 -Type DWord
}

Write-Host "Registered OfficeAiChat.Connect for Word, Excel, and PowerPoint under HKCU."
