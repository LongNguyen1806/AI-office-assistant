$ErrorActionPreference = 'Stop'

$connectClsid = '{E7B452E6-B2C7-4F43-85ED-ED5A72FCF3A3}'
$paneClsid = '{45F9E94E-062B-4167-9936-9D6CE8476D14}'
# CLSIDs used by versions before the GUID change; removed too so no stale registration remains.
$legacyConnectClsid = '{7A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D}'
$legacyPaneClsid = '{8F1D2C3A-4B5E-4C6D-9E8F-1A2B3C4D5E6F}'

$keys = @(
    'HKCU:\Software\Classes\OfficeAiChat.Connect',
    'HKCU:\Software\Classes\OfficeAiChat.TaskPaneControl',
    "HKCU:\Software\Classes\CLSID\$connectClsid",
    "HKCU:\Software\Classes\CLSID\$paneClsid",
    "HKCU:\Software\Classes\CLSID\$legacyConnectClsid",
    "HKCU:\Software\Classes\CLSID\$legacyPaneClsid",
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
