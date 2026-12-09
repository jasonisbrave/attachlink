# =====================================================================
# AttachLinkSetup.exe 构建脚本（分发方使用，非同事机器步骤）
# 前置：python + pyinstaller（本机已验证 6.21.0 + Python 3.14 + tkinter）
# 产物：release\AttachLink-<版本>\AttachLinkSetup.exe（单文件，内嵌全部载荷）
# 语义：版本号唯一来源 = src\AttachLink.bas 的 ATTACHLINK_VERSION 常量
# 测试包（测试用，不是正式发布）：加 -TestKit，额外把「测试记录」工具打进安装器（一键安装结束后自动开始记录），
#   产物改到 release\AttachLink-<版本>-test\，并多带安装包根目录用的 Stop-and-Pack.cmd 与 TEST-README.txt。
#   测试包不要跑 make-manifest.ps1、不要发 Release。正式发布包不带这个开关，行为与之前一致。
# =====================================================================
param(
    [switch]$TestKit,
    [string]$ReFilingExe = ''   # 随包分发的第三方 Re-Filing 工具 exe；缺省自动取 vendor\Re-Filing\ → shake-hand\（含一层子目录 v1\、v2\…）下版本最新的 Re-Filing*.exe
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$root = Split-Path -Parent $PSScriptRoot
$srcBas = Join-Path $root 'src\AttachLink.bas'
if (-not (Test-Path $srcBas)) { throw "未找到 $srcBas" }

# 版本号从 .bas 唯一来源读取
$basText = [IO.File]::ReadAllText($srcBas, [Text.Encoding]::UTF8)
if ($basText -notmatch 'ATTACHLINK_VERSION\s+As\s+String\s*=\s*"([^"]+)"') { throw '未能从 AttachLink.bas 提取 ATTACHLINK_VERSION' }
$ver = $Matches[1]
Write-Host "版本：v$ver"

# Re-Filing 第三方工具（每次构建必带，进 payload\refiling\；一键安装时复制到用户级目录并建开始菜单快捷方式）
# 来源优先级：显式 -ReFilingExe > vendor\Re-Filing\ > shake-hand\；同目录多个时按文件名里的版本号组取最新（并列取修改时间新者）
function Compare-RefilingNums([long[]]$a, [long[]]$b) {
    $n = [Math]::Max($a.Count, $b.Count)
    for ($i = 0; $i -lt $n; $i++) {
        $x = if ($i -lt $a.Count) { $a[$i] } else { 0 }
        $y = if ($i -lt $b.Count) { $b[$i] } else { 0 }
        if ($x -ne $y) { return ($x - $y) }
    }
    return 0
}
if (-not $ReFilingExe) {
    $rfCands = @()
    # shake-hand\ 自 2026-12-02 起按版本分子目录（v1\、v2\…），所以向下多找一层；vendor\Re-Filing 仍是首选位置
    foreach ($rfBase in @((Join-Path $root 'vendor\Re-Filing'), (Join-Path $root 'shake-hand'))) {
        if (Test-Path -LiteralPath $rfBase) {
            $rfCands += @(Get-ChildItem -LiteralPath $rfBase -Filter 'Re-Filing*.exe' -File -Recurse -Depth 1 -ErrorAction SilentlyContinue)
        }
    }
    $best = $null; $bestNums = $null
    foreach ($c in $rfCands) {
        $nums = [long[]](@([regex]::Matches($c.Name, '\d+') | ForEach-Object { [long]$_.Value }))
        if ($nums.Count -eq 0) { $nums = [long[]]@(0) }
        if ($null -eq $best) { $best = $c; $bestNums = $nums; continue }
        $cmp = Compare-RefilingNums $nums $bestNums
        if ($cmp -gt 0 -or ($cmp -eq 0 -and $c.LastWriteTime -gt $best.LastWriteTime)) { $best = $c; $bestNums = $nums }
    }
    if ($best) { $ReFilingExe = $best.FullName }
}
if (-not ($ReFilingExe -and (Test-Path -LiteralPath $ReFilingExe))) {
    throw ("未找到 Re-Filing 工具：请把 Re-Filing*.exe 放到 vendor\Re-Filing\ 或 shake-hand\（含其一层子目录，如 shake-hand\v2\）下（会自动取版本最新的），" +
           "或用 -ReFilingExe <exe 路径> 显式指定")
}
Write-Host "Re-Filing 工具：$ReFilingExe"

# 组装 payload（与 exe 内嵌布局一致）。清单：VERSION.txt + dist\AttachLink.xlam + dist\AttachLink.WatchdogLauncher.exe
# + dist\AttachLink.Watchdog.exe（v1.7.0 起 .NET 看门狗）+ scripts\{setup,watchdog,healthcheck}.ps1
# + build\{install,install-elevated}.ps1 + run-elevated.ps1 + elevated-capture.ps1
# + refiling\Re-Filing*.exe（第三方工具，vendor\Re-Filing\ → shake-hand\ 自动取最新，或 -ReFilingExe 指定）
$stage = Join-Path $env:TEMP "AttachLink_exe_payload"
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force -Path "$stage\dist", "$stage\scripts", "$stage\build", "$stage\refiling" | Out-Null
$distXlam = Join-Path $root 'dist\AttachLink.xlam'
if (-not (Test-Path $distXlam)) { throw "未找到 $distXlam，请先运行 build.ps1" }
Copy-Item $distXlam "$stage\dist\AttachLink.xlam" -Force
$distLauncher = Join-Path $root 'dist\AttachLink.WatchdogLauncher.exe'
if (-not (Test-Path $distLauncher)) { throw "未找到 $distLauncher，请先运行 build.ps1" }
Copy-Item $distLauncher "$stage\dist\AttachLink.WatchdogLauncher.exe" -Force
$distNetWd = Join-Path $root 'dist\AttachLink.Watchdog.exe'
if (-not (Test-Path $distNetWd)) { throw "未找到 $distNetWd，请先运行 build.ps1" }
Copy-Item $distNetWd "$stage\dist\AttachLink.Watchdog.exe" -Force
Copy-Item (Join-Path $root 'scripts\setup.ps1')            "$stage\scripts\" -Force
Copy-Item (Join-Path $root 'scripts\watchdog.ps1')         "$stage\scripts\" -Force
Copy-Item (Join-Path $root 'scripts\healthcheck.ps1')       "$stage\scripts\" -Force
Copy-Item (Join-Path $root 'build\install.ps1')            "$stage\build\" -Force
Copy-Item (Join-Path $root 'build\install-elevated.ps1')   "$stage\build\" -Force
Copy-Item (Join-Path $root 'packaging\run-elevated.ps1')      "$stage\" -Force
Copy-Item (Join-Path $root 'packaging\elevated-capture.ps1') "$stage\" -Force
$refilingName = Split-Path -Leaf $ReFilingExe
Copy-Item -LiteralPath $ReFilingExe (Join-Path "$stage\refiling" $refilingName) -Force   # 保留原文件名（工具按名字里的版本号自我更新）
[IO.File]::WriteAllText("$stage\VERSION.txt", $ver, [Text.UTF8Encoding]::new($false))
# 测试包：记录工具（清单与 packaging\setup_actions.py 的 TESTKIT_FILES 前三项一致）
$testkitData = @()
if ($TestKit) {
    New-Item -ItemType Directory -Force -Path "$stage\testkit" | Out-Null
    foreach ($n in 'AttachLinkTestRecorder.ps1', 'start-recording.cmd', 'stop-and-pack.cmd') {
        $srcT = Join-Path $root ('packaging\testkit\recorder\' + $n)
        if (-not (Test-Path -LiteralPath $srcT)) { throw "未找到 $srcT" }
        Copy-Item -LiteralPath $srcT -Destination (Join-Path "$stage\testkit" $n) -Force
    }
    [IO.File]::WriteAllText("$stage\testkit\TESTKIT_ON", 'test build ' + (Get-Date).ToString('yyyy-MM-dd HH:mm'), [Text.UTF8Encoding]::new($false))
    $testkitData = @(
        , @("$stage\testkit\AttachLinkTestRecorder.ps1", "payload\testkit")
        , @("$stage\testkit\start-recording.cmd", "payload\testkit")
        , @("$stage\testkit\stop-and-pack.cmd", "payload\testkit")
        , @("$stage\testkit\TESTKIT_ON", "payload\testkit")
    )
}
Write-Host "payload 就绪：$stage"

# pyinstaller（CLI 直调，免维护 spec 文件；--add-data 的 Windows 分隔符为分号；spec 定向到专用临时目录，不落到仓库根/CWD）
$work = Join-Path $root 'build\exe-build'
$out  = Join-Path $root 'build\exe-dist'
$specDir = Join-Path $env:TEMP 'AttachLink_exe_spec'
$releaseDir = Join-Path $root "release\AttachLink-$ver"
if ($TestKit) { $releaseDir = $releaseDir + '-test' }
if (Test-Path $work)  { Remove-Item $work -Recurse -Force }
if (Test-Path $out)   { Remove-Item $out -Recurse -Force }
if (Test-Path $specDir) { Remove-Item $specDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $specDir | Out-Null
$addData = @(
    , @("$stage\VERSION.txt", "payload")
    , @("$stage\dist\AttachLink.xlam", "payload\dist")
    , @("$stage\scripts\setup.ps1", "payload\scripts")
    , @("$stage\scripts\watchdog.ps1", "payload\scripts")
    , @("$stage\dist\AttachLink.WatchdogLauncher.exe", "payload\dist")
    , @("$stage\dist\AttachLink.Watchdog.exe", "payload\dist")
    , @("$stage\scripts\healthcheck.ps1", "payload\scripts")
    , @("$stage\build\install.ps1", "payload\build")
    , @("$stage\build\install-elevated.ps1", "payload\build")
    , @("$stage\run-elevated.ps1", "payload")
    , @("$stage\elevated-capture.ps1", "payload")
    , @("$stage\refiling\$refilingName", "payload\refiling")   # Re-Filing 第三方工具（setup_actions.py selfcheck 必需项）
)
$argList = @('-m', 'PyInstaller', '--noconfirm', '--clean', "--workpath", $work, "--distpath", $out,
    '--specpath', $specDir,
    '--onefile', '--noconsole', '--name', 'AttachLinkSetup')
if ($TestKit) { $addData += $testkitData }
foreach ($ad in $addData) { $argList += @('--add-data', "$($ad[0]);$($ad[1])") }
$argList += (Join-Path $root 'packaging\setup_gui.py')
& python @argList
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller 构建失败' }
# spec 已定向到专用临时目录（$specDir），仓库根与 CWD 不应再有 AttachLinkSetup.spec——残留即告警
foreach ($straySpec in @((Join-Path $root 'AttachLinkSetup.spec'), (Join-Path ([string](Get-Location)) 'AttachLinkSetup.spec'))) {
    if ($straySpec -and (Test-Path $straySpec)) { Write-Warning "发现残留 spec：$straySpec"; Remove-Item $straySpec -Force }
}

# 发布目录：exe + README（最终交付 zip 即此目录打包）
New-Item -ItemType Directory -Force -Path $releaseDir | Out-Null
Copy-Item (Join-Path $out 'AttachLinkSetup.exe') "$releaseDir\AttachLinkSetup.exe" -Force
Copy-Item (Join-Path $root 'README.md') "$releaseDir\README.md" -Force
if ($TestKit) {
    # 安装包根目录用的两个文件：Stop-and-Pack.cmd 按定位文件找到安装器放好的记录工具；TEST-README.txt 是给测试同事的说明
    Copy-Item (Join-Path $root 'packaging\testkit\Stop-and-Pack.cmd') "$releaseDir\Stop-and-Pack.cmd" -Force
    Copy-Item (Join-Path $root 'packaging\testkit\TEST-README.txt') "$releaseDir\TEST-README.txt" -Force
}
Write-Host "构建完成：$releaseDir\AttachLinkSetup.exe"
Write-Host "自检：AttachLinkSetup.exe /selfcheck（无窗口输出，只看退出码：0 = 齐全，3 = 有缺失或读不到版本号）"
