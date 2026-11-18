$ErrorActionPreference = 'Stop'

$connectClsid = '{7A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D}'
$paneClsid = '{8F1D2C3A-4B5E-4C6D-9E8F-1A2B3C4D5E6F}'

$keys = @(
    'HKCU:\Software\Classes\OfficeAiChat.Connect',
    'HKCU:\Software\Classes\OfficeAiChat.TaskPaneControl',
    "HKCU:\Software\Classes\CLSID\$connectClsid",
    "HKCU:\Software\Classes\CLSID\$paneClsid",
    'HKCU:\Software\Microsoft\Office\Word\Addins\OfficeAiChat.Connect',
    'HKCU:\Software\Microsoft\Office\Excel\Addins\OfficeAiChat.Connect',
    'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\OfficeAiChat.Connect'
)

foreach ($key in $keys) {
    if (Test-Path $key) {
        Remove-Item -Path $key -Recurse -Force -ErrorAction SilentlyContinue
        Write-Host "Removed $key"
    }
}

Write-Host "Unregistered OfficeAiChat COM Add-in from HKCU."
