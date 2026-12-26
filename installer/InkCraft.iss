#define MyAppName "墨语 · InkCraft"
#define MyAppVersion "0.1.0"
#define MyAppNumericVersion "0.1.0.0"
#define MyAppPublisher "Andy127"
#define MyAppURL "https://github.com/Andyang127/InkCraft-for-Excel"
#define MyAppGuid "{8D6B2A1E-7E49-4F08-941D-772A8C1490E5}"

[Setup]
AppId={{8D6B2A1E-7E49-4F08-941D-772A8C1490E5}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}
AppComments=Excel / WPS 图表增强插件
VersionInfoVersion={#MyAppNumericVersion}
VersionInfoCompany={#MyAppPublisher}
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#MyAppNumericVersion}
VersionInfoProductTextVersion={#MyAppVersion}
VersionInfoDescription={#MyAppName} 安装程序
MinVersion=10.0
ArchitecturesAllowed=x64compatible x86compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=commandline
SetupMutex=Local\InkCraft_Setup_Mutex
DefaultDirName={localappdata}\InkCraft
DefaultGroupName={#MyAppName}
UsePreviousAppDir=yes
DisableDirPage=auto
DisableProgramGroupPage=yes
LicenseFile=..\LICENSE
OutputDir=Output
OutputBaseFilename=InkCraft-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=no
RestartApplications=no
SetupLogging=yes
CreateUninstallRegKey=yes
UninstallDisplayName={#MyAppName}
SetupIconFile=..\shared\assets\inkcraft.ico
UninstallDisplayIcon={app}\inkcraft.ico
UninstallFilesDir={app}\uninstall

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Files]
Source: "..\src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn64.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\shared\assets\inkcraft.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\InkCraft.Wps\dist\*"; DestDir: "{app}\wps"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\InkCraft.InstallerCli.exe"; DestDir: "{app}\tools"; Flags: ignoreversion
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\InkCraft.Core.dll"; DestDir: "{app}\tools"; Flags: ignoreversion
Source: "tools\InkCraft.InstallerCli\bin\Release\net48\Newtonsoft.Json.dll"; DestDir: "{app}\tools"; Flags: ignoreversion

[Icons]
Name: "{group}\卸载 墨语 · InkCraft"; Filename: "{uninstallexe}"; IconFilename: "{app}\inkcraft.ico"; Comment: "卸载 墨语 · InkCraft Excel & WPS 图表增强插件"
Name: "{group}\打开 墨语 安装目录"; Filename: "{app}"; IconFilename: "{app}\inkcraft.ico"; Comment: "打开 墨语 · InkCraft 本地程序与配置目录"

[UninstallDelete]
Type: filesandordirs; Name: "{app}\tools"
Type: filesandordirs; Name: "{app}\wps"
Type: filesandordirs; Name: "{app}\uninstall"
Type: files; Name: "{app}\*.tmp"

[Code]
const
  TH32CS_SNAPPROCESS = $00000002;
  INVALID_HANDLE_VALUE = $FFFFFFFF;
  UNINSTALL_SUBKEY = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{#MyAppGuid}_is1';

type
  TProcessEntry32W = record
    dwSize: DWORD;
    cntUsage: DWORD;
    th32ProcessID: DWORD;
    th32DefaultHeapID: DWORD;
    th32ModuleID: DWORD;
    cntThreads: DWORD;
    th32ParentProcessID: DWORD;
    pcPriClassBase: LongInt;
    dwFlags: DWORD;
    szExeFile: array[0..259] of WideChar;
  end;

function CreateToolhelp32Snapshot(dwFlags, th32ProcessID: DWORD): THandle;
  external 'CreateToolhelp32Snapshot@kernel32.dll stdcall';
function Process32FirstW(hSnapshot: THandle; var lppe: TProcessEntry32W): BOOL;
  external 'Process32FirstW@kernel32.dll stdcall';
function Process32NextW(hSnapshot: THandle; var lppe: TProcessEntry32W): BOOL;
  external 'Process32NextW@kernel32.dll stdcall';
function CloseHandle(hObject: THandle): BOOL;
  external 'CloseHandle@kernel32.dll stdcall';

function WideCharArrayToString(const Buf: array of WideChar): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to GetArrayLength(Buf) - 1 do
  begin
    if Buf[I] = #0 then
      Break;
    Result := Result + Buf[I];
  end;
end;

function DetectRunningHostsList(): string;
var
  Snapshot: THandle;
  Entry: TProcessEntry32W;
  ExeName: string;
  HasExcel, HasEt, HasWps, HasWpsOffice: Boolean;
begin
  Result := '';
  HasExcel := False;
  HasEt := False;
  HasWps := False;
  HasWpsOffice := False;

  Snapshot := CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
  if Snapshot = INVALID_HANDLE_VALUE then
    Exit;

  try
    Entry.dwSize := SizeOf(Entry);
    if Process32FirstW(Snapshot, Entry) then
    begin
      repeat
        ExeName := LowerCase(WideCharArrayToString(Entry.szExeFile));
        if ExeName = 'excel.exe' then HasExcel := True
        else if ExeName = 'et.exe' then HasEt := True
        else if ExeName = 'wps.exe' then HasWps := True
        else if ExeName = 'wpsoffice.exe' then HasWpsOffice := True;
      until not Process32NextW(Snapshot, Entry);
    end;
  finally
    CloseHandle(Snapshot);
  end;

  if HasExcel then Result := Result + 'EXCEL.EXE ';
  if HasEt then Result := Result + 'et.exe ';
  if HasWps then Result := Result + 'wps.exe ';
  if HasWpsOffice then Result := Result + 'wpsoffice.exe ';
  Result := Trim(Result);
end;

function EnsureHostsClosed(): Boolean;
var
  RunningList: string;
begin
  Result := True;
  while True do
  begin
    RunningList := DetectRunningHostsList();
    if RunningList = '' then
    begin
      Result := True;
      Exit;
    end;

    if SuppressibleMsgBox(
         '检测到以下宿主程序正在运行：' + RunningList + #13#10 +
         '请先手动保存文档并完全关闭 Excel / WPS（含后台托盘进程），然后点击“重试”。' + #13#10 +
         '（为保障文档安全，安装程序严禁强制结束进程。）',
         mbConfirmation, MB_RETRYCANCEL, IDCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

procedure SplitSemVer(const Raw: string; var Maj, Min, Pat: Integer; var Pre: string);
var
  S, Core: string;
  DashPos, PlusPos, DotPos: Integer;
begin
  Maj := 0;
  Min := 0;
  Pat := 0;
  Pre := '';
  S := Trim(Raw);
  if (Length(S) > 0) and ((S[1] = 'v') or (S[1] = 'V')) then
    Delete(S, 1, 1);

  PlusPos := Pos('+', S);
  if PlusPos > 0 then
    S := Copy(S, 1, PlusPos - 1);

  DashPos := Pos('-', S);
  if DashPos > 0 then
  begin
    Core := Copy(S, 1, DashPos - 1);
    Pre := Copy(S, DashPos + 1, Length(S));
  end
  else
    Core := S;

  DotPos := Pos('.', Core);
  if DotPos > 0 then
  begin
    Maj := StrToIntDef(Copy(Core, 1, DotPos - 1), 0);
    Delete(Core, 1, DotPos);
  end
  else
  begin
    Maj := StrToIntDef(Core, 0);
    Exit;
  end;

  DotPos := Pos('.', Core);
  if DotPos > 0 then
  begin
    Min := StrToIntDef(Copy(Core, 1, DotPos - 1), 0);
    Delete(Core, 1, DotPos);
    Pat := StrToIntDef(Core, 0);
  end
  else
    Min := StrToIntDef(Core, 0);
end;

function CompareSemVer(const Left, Right: string): Integer;
var
  LMaj, LMin, LPat, RMaj, RMin, RPat: Integer;
  LPre, RPre: string;
begin
  SplitSemVer(Left, LMaj, LMin, LPat, LPre);
  SplitSemVer(Right, RMaj, RMin, RPat, RPre);

  if LMaj <> RMaj then begin if LMaj < RMaj then Result := -1 else Result := 1; Exit; end;
  if LMin <> RMin then begin if LMin < RMin then Result := -1 else Result := 1; Exit; end;
  if LPat <> RPat then begin if LPat < RPat then Result := -1 else Result := 1; Exit; end;

  if (LPre = '') and (RPre = '') then begin Result := 0; Exit; end;
  if (LPre = '') and (RPre <> '') then begin Result := 1; Exit; end;
  if (LPre <> '') and (RPre = '') then begin Result := -1; Exit; end;

  Result := CompareText(LPre, RPre);
end;

function TryReadInstalledInfo(var InstalledVer, UninstallCmd: string): Boolean;
var
  ManifestPath, FallbackUnins: string;
  ManifestText: AnsiString;
  KeyPos, Quote1, Quote2: Integer;
  S: string;
begin
  InstalledVer := '';
  UninstallCmd := '';
  Result := False;

  // Note: On Windows, HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall is SHARED
  // between 32-bit and 64-bit views (not redirected to WOW6432Node). Always query HKCU directly.
  if RegQueryStringValue(HKCU, UNINSTALL_SUBKEY, 'DisplayVersion', InstalledVer) then
  begin
    RegQueryStringValue(HKCU, UNINSTALL_SUBKEY, 'UninstallString', UninstallCmd);
    Result := InstalledVer <> '';
    Exit;
  end;

  // Fallback: if Uninstall registry key was cleared while local manifest & unins000.exe still exist
  ManifestPath := ExpandConstant('{localappdata}\InkCraft\install-manifest.json');
  FallbackUnins := ExpandConstant('{localappdata}\InkCraft\uninstall\unins000.exe');
  if FileExists(ManifestPath) and FileExists(FallbackUnins) and LoadStringFromFile(ManifestPath, ManifestText) then
  begin
    S := string(ManifestText);
    KeyPos := Pos('"appVersion"', S);
    if KeyPos > 0 then
    begin
      Delete(S, 1, KeyPos + 11);
      Quote1 := Pos('"', S);
      if Quote1 > 0 then
      begin
        Delete(S, 1, Quote1);
        Quote2 := Pos('"', S);
        if Quote2 > 1 then
        begin
          InstalledVer := Copy(S, 1, Quote2 - 1);
          UninstallCmd := '"' + FallbackUnins + '"';
          Result := InstalledVer <> '';
        end;
      end;
    end;
  end;
end;

procedure LaunchExistingUninstaller(const UninstallCmd: string);
var
  ExePath, Params: string;
  ResultCode: Integer;
begin
  ExePath := RemoveQuotes(Trim(UninstallCmd));
  Params := '';
  if WizardSilent() then
    Params := '/SILENT';

  if (ExePath <> '') and FileExists(ExePath) then
  begin
    if not Exec(ExePath, Params, '', SW_SHOW, ewWaitUntilTerminated, ResultCode) then
      SuppressibleMsgBox('无法启动卸载程序：' + ExePath, mbError, MB_OK, IDOK);
  end
  else
  begin
    SuppressibleMsgBox(
      '未找到现有卸载程序文件（' + ExePath + '），请前往 Windows“设置 → 应用 → 已安装的应用”或重新运行安装程序选择“修复 / 重新安装”。',
      mbError, MB_OK, IDOK);
  end;
end;

function RunCliAndHandleResult(const ActionLabel, Params: string): Integer;
var
  CliPath: string;
  ResultCode: Integer;
begin
  CliPath := ExpandConstant('{app}\tools\InkCraft.InstallerCli.exe');
  if not FileExists(CliPath) then
  begin
    SuppressibleMsgBox(
      ActionLabel + ' 无法自动执行：缺少 ' + CliPath + '。' + #13#10 +
      '请手动核对注册表 HKCU\Software\Microsoft\Office\16.0\Excel\Options 与 %APPDATA%\kingsoft\wps\jsaddons\publish.xml。',
      mbError, MB_OK, IDOK);
    Result := -2;
    Exit;
  end;

  if not Exec(CliPath, Params, '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    SuppressibleMsgBox(ActionLabel + ' 失败：无法启动 InkCraft.InstallerCli.exe。', mbError, MB_OK, IDOK);
    Result := -1;
    Exit;
  end;

  if ResultCode = 4 then
  begin
    SuppressibleMsgBox(
      ActionLabel + ' 已中止（只读修复指引模式）：' + #13#10 +
      '检测到安装清单 %LOCALAPPDATA%\InkCraft\install-manifest.json 损坏。' + #13#10 +
      '为防止误删其他加载项，程序已拒绝自动重排 OPENx。' + #13#10 +
      '请手动检查 HKCU\Software\Microsoft\Office\16.0\Excel\Options 与 %APPDATA%\kingsoft\wps\jsaddons\publish.xml。',
      mbCriticalError, MB_OK, IDOK);
  end
  else if ResultCode <> 0 then
  begin
    SuppressibleMsgBox(
      ActionLabel + ' 返回非零退出码 (' + IntToStr(ResultCode) + ')。请确认 Excel / WPS 已完全关闭后重试。',
      mbError, MB_OK, IDOK);
  end;

  Result := ResultCode;
end;

function InitializeSetup(): Boolean;
var
  InstalledVer, UninstallCmd: string;
  Cmp, Choice: Integer;
  ButtonLabels: TArrayOfString;
begin
  Result := True;

  if TryReadInstalledInfo(InstalledVer, UninstallCmd) then
  begin
    Cmp := CompareSemVer('{#MyAppVersion}', InstalledVer);
    if Cmp = 0 then
    begin
      SetArrayLength(ButtonLabels, 2);
      ButtonLabels[0] := '修复 / 重新安装（推荐）';
      ButtonLabels[1] := '卸载当前版本';
      Choice := SuppressibleTaskDialogMsgBox(
        '检测到已安装相同版本的 {#MyAppName}（' + InstalledVer + '）',
        '您可以选择覆盖修复/重新安装（个人设置与配色方案将被保留），或直接卸载当前版本。',
        mbInformation,
        MB_YESNOCANCEL,
        ButtonLabels,
        0,
        IDYES);

      if Choice = IDNO then
      begin
        LaunchExistingUninstaller(UninstallCmd);
        Result := False;
        Exit;
      end
      else if Choice <> IDYES then
      begin
        Result := False;
        Exit;
      end;
    end
    else if Cmp > 0 then
    begin
      if SuppressibleMsgBox(
           '检测到已安装旧版本 {#MyAppName}（' + InstalledVer + '），即将覆盖升级至 {#MyAppVersion}。' + #13#10 +
           '您的个人配置（settings.json）与配色方案将被保留，是否继续升级？',
           mbConfirmation, MB_YESNO, IDYES) <> IDYES then
      begin
        Result := False;
        Exit;
      end;
    end
    else
    begin
      if SuppressibleMsgBox(
           '检测到当前已安装更新版本 {#MyAppName}（' + InstalledVer + '），您正在运行较旧版本安装包（{#MyAppVersion}）。' + #13#10 +
           '降级可能导致配置文件不兼容，确定要继续降级安装吗？',
           mbError, MB_YESNO, IDNO) <> IDYES then
      begin
        Result := False;
        Exit;
      end;
    end;
  end;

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

  if ((CodeExcel <> 0) or (CodeWps <> 0)) and (CodeExcel <> -2) then
  begin
    if SuppressibleMsgBox(
         '卸载宿主注册项时出现异常，是否仍要继续移除本地程序文件？' + #13#10 +
         '建议选择“否”，排查后再重试以免残留无效加载项引用。',
         mbConfirmation, MB_YESNO, IDNO) <> IDYES then
    begin
      Result := False;
      Exit;
    end;
  end;

  Result := True;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  AppDir, SettingsFile, LogsDir: string;
begin
  if CurUninstallStep = usPostUninstall then
  begin
    AppDir := ExpandConstant('{app}');
    SettingsFile := AddBackslash(AppDir) + 'settings.json';
    LogsDir := AddBackslash(AppDir) + 'logs';

    if FileExists(SettingsFile) or DirExists(LogsDir) then
    begin
      if SuppressibleMsgBox(
           '是否同时清除您的个人配置（settings.json）与本地日志？' + #13#10 +
           '选择“否”将保留配置，下次重装时可自动延续当前偏好设置。',
           mbConfirmation, MB_YESNO, IDNO) = IDYES then
      begin
        if FileExists(SettingsFile) then DeleteFile(SettingsFile);
        if DirExists(LogsDir) then DelTree(LogsDir, True, True, True);
      end;
    end;

    RemoveDir(AddBackslash(AppDir) + 'tools');
    RemoveDir(AddBackslash(AppDir) + 'wps');
    RemoveDir(AddBackslash(AppDir) + 'uninstall');
    RemoveDir(AppDir);
  end;
end;
