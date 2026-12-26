param(
    [string]$Version = "0.1.0"
)
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$outDir = Join-Path $repoRoot 'installer\Output'
$stageDir = Join-Path $outDir "InkCraft-Portable-$Version"
$zipPath = Join-Path $outDir "InkCraft-Portable-$Version.zip"

$xll32 = Join-Path $repoRoot 'src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn.xll'
$xll64 = Join-Path $repoRoot 'src\InkCraft.Excel\bin\Release\net48\publish\InkCraft-AddIn64.xll'
$wpsDist = Join-Path $repoRoot 'src\InkCraft.Wps\dist'
$cliDir = Join-Path $repoRoot 'installer\tools\InkCraft.InstallerCli\bin\Release\net48'

foreach ($req in @($xll32, $xll64, $wpsDist, (Join-Path $cliDir 'InkCraft.InstallerCli.exe'))) {
    if (-not (Test-Path $req)) {
        throw "Required build artifact missing: $req. Build Release solution & WPS bundle first."
    }
}

New-Item -ItemType Directory -Force -Path $outDir | Out-Null
if (Test-Path $stageDir) { Remove-Item $stageDir -Recurse -Force }
if (Test-Path $zipPath) { Remove-Item $zipPath -Force }

New-Item -ItemType Directory -Force -Path (Join-Path $stageDir 'excel') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir 'wps') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir 'tools') | Out-Null

Copy-Item $xll32 (Join-Path $stageDir 'excel\')
Copy-Item $xll64 (Join-Path $stageDir 'excel\')
Copy-Item (Join-Path $wpsDist '*') (Join-Path $stageDir 'wps\') -Recurse -Force
Copy-Item (Join-Path $cliDir 'InkCraft.InstallerCli.exe') (Join-Path $stageDir 'tools\')
Copy-Item (Join-Path $cliDir 'InkCraft.Core.dll') (Join-Path $stageDir 'tools\')
Copy-Item (Join-Path $cliDir 'Newtonsoft.Json.dll') (Join-Path $stageDir 'tools\')
Copy-Item (Join-Path $repoRoot 'LICENSE') $stageDir
Copy-Item (Join-Path $repoRoot 'THIRD-PARTY-NOTICES.txt') $stageDir

$registerCmd = @"
@echo off
chcp 65001 >nul
setlocal
set ROOT=%~dp0
if "%ROOT:~-1%"=="\" set ROOT=%ROOT:~0,-1%
echo [InkCraft] 正在免管理员注册 Excel 与 WPS 绿色版插件...
"%ROOT%\tools\InkCraft.InstallerCli.exe" install --app-dir "%ROOT%" --xll32 "%ROOT%\excel\InkCraft-AddIn.xll" --xll64 "%ROOT%\excel\InkCraft-AddIn64.xll" --wps-dir "%ROOT%\wps" --version "$Version"
if %ERRORLEVEL% NEQ 0 (
  echo [InkCraft] 注册未完成，请先关闭 Excel / WPS 表格后重试。
  pause
  exit /b %ERRORLEVEL%
)
echo [InkCraft] 注册成功！现在可以打开 Excel 或 WPS 表格使用「墨语」选项卡。
pause
"@
[System.IO.File]::WriteAllText((Join-Path $stageDir 'register.cmd'), $registerCmd, [System.Text.UTF8Encoding]::new($false))

$unregisterCmd = @"
@echo off
chcp 65001 >nul
setlocal
set ROOT=%~dp0
if "%ROOT:~-1%"=="\" set ROOT=%ROOT:~0,-1%
echo [InkCraft] 正在安全反注册墨语插件（不会影响原有其他插件）...
"%ROOT%\tools\InkCraft.InstallerCli.exe" uninstall --app-dir "%ROOT%"
if %ERRORLEVEL% NEQ 0 (
  echo [InkCraft] 反注册未完成，请先关闭 Excel / WPS 表格后重试。
  pause
  exit /b %ERRORLEVEL%
)
echo [InkCraft] 反注册成功！
pause
"@
[System.IO.File]::WriteAllText((Join-Path $stageDir 'unregister.cmd'), $unregisterCmd, [System.Text.UTF8Encoding]::new($false))

$portableReadme = @"
墨语 · InkCraft v$Version 绿色免安装包
====================================
项目主页：https://github.com/Andyang127/InkCraft-for-Excel
开源协议：MIT（纯本地离线 · 零联网 · 零提权）

使用方法：
1. 将本压缩包解压至固定目录（请勿解压后移动目录）；
2. 关闭正在运行的 Excel 与 WPS 表格；
3. 双击运行 register.cmd 完成当前用户态免提权注册（自动探测 Excel 32/64 位，完整保留原有其他插件）；
4. 如需移除，关闭 Excel / WPS 后双击运行 unregister.cmd 即可安全还原。
"@
[System.IO.File]::WriteAllText((Join-Path $stageDir 'README-PORTABLE.txt'), $portableReadme, [System.Text.UTF8Encoding]::new($false))

Compress-Archive -Path (Join-Path $stageDir '*') -DestinationPath $zipPath -CompressionLevel Optimal
Remove-Item $stageDir -Recurse -Force

# Update SHA256SUMS.txt for v$Version deliverables
$sums = @()
foreach ($file in @("InkCraft-Setup-$Version.exe", "InkCraft-Portable-$Version.zip")) {
    $full = Join-Path $outDir $file
    if (Test-Path $full) {
        $h = (Get-FileHash $full -Algorithm SHA256).Hash
        $sums += "$h  $file"
    }
}
[System.IO.File]::WriteAllLines((Join-Path $outDir 'SHA256SUMS.txt'), $sums, [System.Text.UTF8Encoding]::new($false))
Write-Output "Built portable ZIP: $zipPath"
$sums | ForEach-Object { Write-Output $_ }
