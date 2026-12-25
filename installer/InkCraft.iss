#define MyAppName "墨语 · InkCraft"
#define MyAppVersion "0.1.0-poc1"
#define MyAppPublisher "andy127"
#define MyAppURL "https://github.com/Andyang127/"

[Setup]
AppId={{8D6B2A1E-7E49-4F08-941D-772A8C1490E5}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
DefaultDirName={localappdata}\InkCraft
DisableProgramGroupPage=yes
LicenseFile=..\LICENSE
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=InkCraft-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName={#MyAppName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "..\src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn64.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\InkCraft.Wps\dist\*"; DestDir: "{app}\wps"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\InkCraft.InstallerCli.exe"; DestDir: "{app}\tools"; Flags: ignoreversion
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\InkCraft.Core.dll"; DestDir: "{app}\tools"; Flags: ignoreversion
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\Newtonsoft.Json.dll"; DestDir: "{app}\tools"; Flags: ignoreversion

[Run]
Filename: "{app}\tools\InkCraft.InstallerCli.exe"; Parameters: "install-excel --install-dir ""{app}"" --version ""{#MyAppVersion}"""; Flags: runhidden waituntilterminated
Filename: "{app}\tools\InkCraft.InstallerCli.exe"; Parameters: "install-wps --install-dir ""{app}"" --wps-dir ""{app}\wps"" --version ""{#MyAppVersion}"""; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "{app}\tools\InkCraft.InstallerCli.exe"; Parameters: "uninstall-excel --install-dir ""{app}"""; RunOnceId: "InkCraftUninstallExcel"; Flags: runhidden waituntilterminated
Filename: "{app}\tools\InkCraft.InstallerCli.exe"; Parameters: "uninstall-wps --install-dir ""{app}"""; RunOnceId: "InkCraftUninstallWps"; Flags: runhidden waituntilterminated

[Code]
function IsProcessRunning(const ExeName: string): Boolean;
var
  ResultCode: Integer;
begin
  Result := False;
  if Exec(ExpandConstant('{cmd}'), '/C tasklist /FI "IMAGENAME eq ' + ExeName + '" | find /I "' + ExeName + '" >nul', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    Result := (ResultCode = 0);
end;

function EnsureHostsClosed(): Boolean;
var
  RunningList: string;
begin
  Result := True;
  while True do
  begin
    RunningList := '';
    if IsProcessRunning('EXCEL.EXE') then RunningList := RunningList + 'EXCEL.EXE ';
    if IsProcessRunning('et.exe') then RunningList := RunningList + 'et.exe ';
    if IsProcessRunning('wps.exe') then RunningList := RunningList + 'wps.exe ';
    if IsProcessRunning('wpsoffice.exe') then RunningList := RunningList + 'wpsoffice.exe ';

    if RunningList = '' then
    begin
      Result := True;
      Exit;
    end;

    if MsgBox('检测到以下宿主程序正在运行：' + RunningList + #13#10 +
              '请先手动保存并关闭后点击“重试”（安装程序严禁强制结束进程）。',
              mbConfirmation, MB_RETRYCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

function InitializeSetup(): Boolean;
begin
  Result := EnsureHostsClosed();
end;

function InitializeUninstall(): Boolean;
begin
  Result := EnsureHostsClosed();
end;
