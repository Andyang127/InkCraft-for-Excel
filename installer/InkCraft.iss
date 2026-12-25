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
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Files]
Source: "..\src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn64.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\InkCraft.Wps\dist\*"; DestDir: "{app}\wps"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\InkCraft.InstallerCli.exe"; DestDir: "{app}\tools"; Flags: ignoreversion
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\InkCraft.Core.dll"; DestDir: "{app}\tools"; Flags: ignoreversion
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\Newtonsoft.Json.dll"; DestDir: "{app}\tools"; Flags: ignoreversion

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

function RunCliAndHandleResult(const ActionLabel, Params: string): Integer;
var
  CliPath: string;
  ResultCode: Integer;
begin
  CliPath := ExpandConstant('{app}\tools\InkCraft.InstallerCli.exe');
  if not Exec(CliPath, Params, '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    MsgBox(ActionLabel + ' 失败：无法启动 InkCraft.InstallerCli.exe。', mbError, MB_OK);
    Result := -1;
    Exit;
  end;

  if ResultCode = 4 then
  begin
    MsgBox(ActionLabel + ' 已中止（只读修复指引模式）：' + #13#10 +
           '检测到安装清单 %LOCALAPPDATA%\InkCraft\install-manifest.json 损坏。' + #13#10 +
           '为防止误删其他加载项，安装程序已拒绝自动重排 OPENx。' + #13#10 +
           '请手动检查注册表 HKCU\Software\Microsoft\Office\16.0\Excel\Options 与 %APPDATA%\kingsoft\wps\jsaddons\publish.xml。',
           mbCriticalError, MB_OK);
  end
  else if ResultCode <> 0 then
  begin
    MsgBox(ActionLabel + ' 返回非零退出码 (' + IntToStr(ResultCode) + ')。请确认 Excel / WPS 已完全关闭后重试。', mbError, MB_OK);
  end;

  Result := ResultCode;
end;

function InitializeSetup(): Boolean;
begin
  Result := EnsureHostsClosed();
end;

function PrepareToInstall(var NeedsRestart: Boolean): string;
begin
  if not EnsureHostsClosed() then
    Result := '检测到 Excel 或 WPS 仍在运行，已取消安装。'
  else
    Result := '';
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  AppDir: string;
begin
  if CurStep = ssPostInstall then
  begin
    AppDir := ExpandConstant('{app}');
    RunCliAndHandleResult('注册 Excel 加载项', 'install-excel --install-dir "' + AppDir + '" --version "{#MyAppVersion}"');
    RunCliAndHandleResult('注册 WPS 加载项', 'install-wps --install-dir "' + AppDir + '" --wps-dir "' + AppDir + '\wps" --version "{#MyAppVersion}"');
  end;
end;

function InitializeUninstall(): Boolean;
var
  AppDir: string;
  CodeExcel, CodeWps: Integer;
begin
  if not EnsureHostsClosed() then
  begin
    Result := False;
    Exit;
  end;

  AppDir := ExpandConstant('{app}');
  CodeExcel := RunCliAndHandleResult('卸载 Excel 加载项', 'uninstall-excel --install-dir "' + AppDir + '"');
  CodeWps := RunCliAndHandleResult('卸载 WPS 加载项', 'uninstall-wps --install-dir "' + AppDir + '"');
  if (CodeExcel = 4) or (CodeWps = 4) then
  begin
    Result := False;
    Exit;
  end;

  Result := True;
end;
