; Office AI Assistant - Per-User Inno Setup 6 Installer Script (no Admin required for the add-in itself;
; a missing .NET 10 Desktop Runtime is installed over the network with one UAC prompt, a missing agy per-user)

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
; Optional Python runtime for the sandbox (office_run_python), prepared by installer\fetch-python.ps1
Source: "..\artifacts\python\*"; DestDir: "{app}\python"; Flags: ignoreversion recursesubdirs createallsubdirs skipifsourcedoesntexist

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
const
  // Prerequisites installed over the network when missing (both official sources).
  DotNetWingetId = 'Microsoft.DotNet.DesktopRuntime.10';
  DotNetDownloadUrl = 'https://aka.ms/dotnet/10.0/windowsdesktop-runtime-win-x64.exe';
  DotNetDownloadName = 'windowsdesktop-runtime-10-win-x64.exe';
  AgyInstallCommand = 'irm https://antigravity.google/cli/install.ps1 | iex';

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

{ First folder of PATH holding FileName, or '' }
function FindOnPath(const FileName: String): String;
var
  Rest, Dir: String;
  P: Integer;
begin
  Result := '';
  Rest := GetEnv('PATH');
  while Rest <> '' do
  begin
    P := Pos(';', Rest);
    if P > 0 then
    begin
      Dir := Copy(Rest, 1, P - 1);
      Delete(Rest, 1, P);
    end
    else
    begin
      Dir := Rest;
      Rest := '';
    end;

    Dir := Trim(RemoveQuotes(Dir));
    if (Dir <> '') and FileExists(AddBackslash(Dir) + FileName) then
    begin
      Result := AddBackslash(Dir) + FileName;
      Exit;
    end;
  end;
end;

{ Same places the add-in looks: the official install folder, then PATH }
function IsAgyInstalled(): Boolean;
begin
  Result := FileExists(ExpandConstant('{localappdata}\agy\bin\agy.exe')) or (FindOnPath('agy.exe') <> '');
end;

function PowerShellExe(): String;
begin
  Result := ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe');
end;

procedure SetStatus(const Text: String);
begin
  WizardForm.StatusLabel.Caption := Text;
  WizardForm.FilenameLabel.Caption := '';
end;

{ winget installs the official package (download + SHA-256 check); the runtime's own installer asks for UAC once }
function InstallDotNetWithWinget(): Boolean;
var
  Winget: String;
  Code: Integer;
begin
  Result := False;
  Winget := ExpandConstant('{localappdata}\Microsoft\WindowsApps\winget.exe');
  if not FileExists(Winget) then
    Winget := FindOnPath('winget.exe');
  if Winget = '' then
  begin
    Log('winget not found');
    Exit;
  end;

  if Exec(Winget, 'install --id ' + DotNetWingetId + ' --exact --architecture x64 --silent ' +
          '--accept-package-agreements --accept-source-agreements --disable-interactivity',
          '', SW_HIDE, ewWaitUntilTerminated, Code) then
    Log(Format('winget exit code %d', [Code]))
  else
    Log('winget could not be started');
  Result := IsDotNet10DesktopInstalled();
end;

function OnDotNetDownloadProgress(const Url, FileName: String; const Progress, ProgressMax: Int64): Boolean;
begin
  if ProgressMax > 0 then
    WizardForm.FilenameLabel.Caption := Format('Đã tải %d / %d MB', [Integer(Progress div 1048576), Integer(ProgressMax div 1048576)]);
  Result := True;
end;

{ Fallback without winget: Microsoft's official installer, run only when Microsoft's signature on it is valid }
function InstallDotNetFromDownload(): Boolean;
var
  FilePath: String;
  Code: Integer;
begin
  Result := False;
  try
    DownloadTemporaryFile(DotNetDownloadUrl, DotNetDownloadName, '', @OnDotNetDownloadProgress);
  except
    Log('.NET download failed: ' + GetExceptionMessage);
    Exit;
  end;

  FilePath := ExpandConstant('{tmp}\' + DotNetDownloadName);
  if not Exec(PowerShellExe(),
              '-NoProfile -ExecutionPolicy Bypass -Command "$s = Get-AuthenticodeSignature -LiteralPath ''' + FilePath + '''; ' +
              'if ($s.Status -eq ''Valid'' -and $s.SignerCertificate.Subject -like ''*O=Microsoft Corporation*'') { exit 0 } else { exit 1 }"',
              '', SW_HIDE, ewWaitUntilTerminated, Code) or (Code <> 0) then
  begin
    Log('.NET installer signature check failed');
    Exit;
  end;

  WizardForm.FilenameLabel.Caption := '';
  if ShellExec('runas', FilePath, '/install /quiet /norestart', '', SW_SHOW, ewWaitUntilTerminated, Code) then
    Log(Format('.NET installer exit code %d', [Code]))
  else
    Log('.NET installer was not started (UAC declined?)');
  Result := IsDotNet10DesktopInstalled();
end;

procedure EnsureDotNet();
begin
  if IsDotNet10DesktopInstalled() then
    Exit;

  SetStatus('Đang cài Microsoft .NET 10 Desktop Runtime (x64) qua mạng — Windows sẽ hỏi quyền quản trị (UAC), hãy bấm Yes...');
  if InstallDotNetWithWinget() then
    Exit;

  SetStatus('Đang tải Microsoft .NET 10 Desktop Runtime (x64) từ Microsoft...');
  if InstallDotNetFromDownload() then
    Exit;

  SuppressibleMsgBox(
    'Chưa cài được Microsoft .NET 10 Desktop Runtime (x64) — thiếu nó thì Office không nạp được add-in.' + #13#10#13#10 +
    'Kiểm tra kết nối mạng rồi chạy lại file cài này, hoặc tự cài bằng lệnh PowerShell:' + #13#10 +
    '  winget install --id ' + DotNetWingetId + ' --exact --architecture x64' + #13#10 +
    'hoặc tải tại: https://dotnet.microsoft.com/download/dotnet/10.0 (mục .NET Desktop Runtime, x64).',
    mbError, MB_OK, IDOK);
end;

procedure EnsureAgy();
var
  Code: Integer;
begin
  if IsAgyInstalled() then
    Exit;

  // Per-user install (no admin) into %LOCALAPPDATA%\agy\bin, exactly as the add-in's own "Cài agy" button does.
  SetStatus('Đang cài Antigravity CLI (agy) qua mạng...');
  if Exec(PowerShellExe(), '-NoProfile -ExecutionPolicy Bypass -Command "' + AgyInstallCommand + '"',
          '', SW_SHOWMINNOACTIVE, ewWaitUntilTerminated, Code) then
    Log(Format('agy install exit code %d', [Code]))
  else
    Log('agy installer could not be started');

  if not IsAgyInstalled() then
    SuppressibleMsgBox(
      'Chưa cài được Antigravity CLI (agy).' + #13#10#13#10 +
      'Kiểm tra kết nối mạng rồi chạy lại file cài này, hoặc mở Word → AI Assistant → bấm "Cài agy" trong khung chat, ' +
      'hoặc tự chạy lệnh PowerShell:' + #13#10 + '  ' + AgyInstallCommand,
      mbError, MB_OK, IDOK);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    EnsureDotNet();
    EnsureAgy();
  end;
end;

{ The Ready page lists what will also be installed, so the UAC prompt is expected }
function UpdateReadyMemo(Space, NewLine, MemoUserInfoInfo, MemoDirInfo, MemoTypeInfo, MemoComponentsInfo,
  MemoGroupInfo, MemoTasksInfo: String): String;
var
  Extra: String;
begin
  Result := MemoDirInfo;
  Extra := '';
  if not IsDotNet10DesktopInstalled() then
    Extra := Extra + Space + 'Microsoft .NET 10 Desktop Runtime (x64) — tải qua mạng, Windows hỏi quyền quản trị (UAC) 1 lần' + NewLine;
  if not IsAgyInstalled() then
    Extra := Extra + Space + 'Antigravity CLI (agy) — tải qua mạng, cài cho tài khoản Windows này' + NewLine;
  if Extra <> '' then
    Result := Result + NewLine + NewLine + 'Sẽ cài thêm (máy đang thiếu):' + NewLine + Extra;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  if not IsWebView2Installed() then
  begin
    if SuppressibleMsgBox('Máy chưa có Microsoft Edge WebView2 Runtime (khung chat cần nó để hiển thị).' + #13#10 +
                          'Tải tại: https://developer.microsoft.com/microsoft-edge/webview2' + #13#10#13#10 +
                          'Vẫn tiếp tục cài?', mbConfirmation, MB_YESNO, IDYES) = IDNO then
      Result := False;
  end;
end;
