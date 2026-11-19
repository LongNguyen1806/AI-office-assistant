; Office AI Assistant - Per-User Inno Setup 6 Installer Script (no Admin required)

#define MyAppName "Office AI Assistant"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "OfficeAiChat"
#define ConnectClsid "{{E7B452E6-B2C7-4F43-85ED-ED5A72FCF3A3}"
#define PaneClsid "{{45F9E94E-062B-4167-9936-9D6CE8476D14}"
; CLSIDs of versions before 1.0 (placeholder GUIDs) - removed on install/upgrade.
#define LegacyConnectClsid "{{7A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D}"
#define LegacyPaneClsid "{{8F1D2C3A-4B5E-4C6D-9E8F-1A2B3C4D5E6F}"

[Setup]
; AppId intentionally keeps the original value so upgrades replace the existing install.
AppId={{7A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\Programs\OfficeAiChat
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\artifacts
OutputBaseFilename=OfficeAiChat-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
CloseApplicationsFilter=winword.exe,excel.exe,powerpnt.exe

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "..\artifacts\publish\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Registry]
; Remove registrations left by older builds that used placeholder CLSIDs
Root: HKCU; Subkey: "Software\Classes\CLSID\{#LegacyConnectClsid}"; ValueType: none; Flags: deletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#LegacyPaneClsid}"; ValueType: none; Flags: deletekey

; ProgIDs and CLSIDs for Native .NET COM Hosting (HKCU)
Root: HKCU; Subkey: "Software\Classes\OfficeAiChat.Connect"; ValueType: string; ValueData: "Office AI Assistant Add-in"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\OfficeAiChat.Connect\CLSID"; ValueType: string; ValueData: "{#ConnectClsid}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ConnectClsid}"; ValueType: string; ValueData: "Office AI Assistant Add-in"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ConnectClsid}\InprocServer32"; ValueType: string; ValueData: "{app}\OfficeAiChat.AddIn.comhost.dll"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ConnectClsid}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ConnectClsid}\ProgID"; ValueType: string; ValueData: "OfficeAiChat.Connect"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ConnectClsid}\Programmable"; Flags: uninsdeletekey

Root: HKCU; Subkey: "Software\Classes\OfficeAiChat.TaskPaneControl"; ValueType: string; ValueData: "Office AI Assistant Task Pane"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\OfficeAiChat.TaskPaneControl\CLSID"; ValueType: string; ValueData: "{#PaneClsid}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#PaneClsid}"; ValueType: string; ValueData: "Office AI Assistant Task Pane"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#PaneClsid}\InprocServer32"; ValueType: string; ValueData: "{app}\OfficeAiChat.AddIn.comhost.dll"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#PaneClsid}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU; Subkey: "Software\Classes\CLSID\{#PaneClsid}\ProgID"; ValueType: string; ValueData: "OfficeAiChat.TaskPaneControl"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#PaneClsid}\Control"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{#PaneClsid}\Programmable"; Flags: uninsdeletekey

; Office Add-in Registration (Word, Excel, PowerPoint)
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeAiChat.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Office AI Assistant"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeAiChat.Connect"; ValueType: string; ValueName: "Description"; ValueData: "AI Chat Sidebar integrated with agy CLI"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeAiChat.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3; Flags: uninsdeletekey

Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeAiChat.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Office AI Assistant"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeAiChat.Connect"; ValueType: string; ValueName: "Description"; ValueData: "AI Chat Sidebar integrated with agy CLI"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeAiChat.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3; Flags: uninsdeletekey

Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeAiChat.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Office AI Assistant"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeAiChat.Connect"; ValueType: string; ValueName: "Description"; ValueData: "AI Chat Sidebar integrated with agy CLI"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeAiChat.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3; Flags: uninsdeletekey

[Code]
function IsWebView2Installed(): Boolean;
var
  Version: String;
begin
  Result :=
    RegQueryStringValue(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', Version) or
    RegQueryStringValue(HKCU, 'Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', Version);
end;

function IsDotNet10DesktopInstalled(): Boolean;
var
  Subkeys: TArrayOfString;
  I: Integer;
  RegKey: String;
  FindRec: TFindRec;
begin
  Result := False;
  RegKey := 'SOFTWARE\dotnet\Setup\InstalledVersions\x64\sharedfx\Microsoft.WindowsDesktop.App';
  if RegGetValueNames(HKLM64, RegKey, Subkeys) then
  begin
    for I := 0 to GetArrayLength(Subkeys) - 1 do
    begin
      if Pos('10.', Subkeys[I]) = 1 then
      begin
        Result := True;
        Exit;
      end;
    end;
  end;

  // Fallback: look for any 10.x folder of the Desktop runtime (an older 6/8/9 runtime must NOT count).
  if FindFirst(ExpandConstant('{commonpf64}\dotnet\shared\Microsoft.WindowsDesktop.App\10.*'), FindRec) then
  begin
    try
      repeat
        if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0 then
        begin
          Result := True;
          Exit;
        end;
      until not FindNext(FindRec);
    finally
      FindClose(FindRec);
    end;
  end;
end;

function InitializeSetup(): Boolean;
begin
  if not IsDotNet10DesktopInstalled() then
  begin
    if MsgBox('Microsoft .NET 10 Desktop Runtime (x64) was not detected. This Add-in requires .NET 10 Desktop Runtime (x64) and 64-bit Office.'#13#10#13#10'Continue installation anyway?', mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  end;

  if not IsWebView2Installed() then
  begin
    if MsgBox('Microsoft Edge WebView2 Runtime is not detected on this machine.'#13#10#13#10'Continue installation anyway?', mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  end;

  Result := True;
end;
