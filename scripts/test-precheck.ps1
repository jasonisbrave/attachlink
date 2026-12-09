# =====================================================================
# AttachLink 安装前检查（scripts\setup.ps1 的 Get-BlockingExcelProcesses）—— 单元回归（v1.7.1）
# ---------------------------------------------------------------------
# 背景（2026-12-08 用户实测）：装了 WPS 的电脑登录后，wpscloudsvr 会常驻拉起两个后台
# wps.exe 加载项宿主（命令行 Run -Entry=…，没有主窗口、也不加载 AttachLink）。预检若按
# 进程名一律算，静默安装（/install-all、/update 交接）会每次都以退出码 2 失败。
# 规则：Excel 按名字算；WPS（wps / et / wpp）只算有主窗口的（MainWindowHandle ≠ 0）；
#       「存活」= 还有线程（没有线程的是已退出的 Excel 残影——2026-12-08 卸载误报退出码 9 的教训）。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-precheck.ps1
#       期望末行 RESULT: PASS
# 编码：本文件含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$setupPath = Join-Path $PSScriptRoot 'setup.ps1'
$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }

# 只取函数定义，不执行 setup.ps1 的主体（主体会做真实的安装 / 卸载）
$ast = [System.Management.Automation.Language.Parser]::ParseFile($setupPath, [ref]$null, [ref]$null)
$fn = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -eq 'Get-BlockingExcelProcesses' })
Check ($fn.Count -eq 1) '取到 setup.ps1 的 Get-BlockingExcelProcesses（恰好一处定义）'
. ([scriptblock]::Create($fn[0].Extent.Text))

function P([string]$name, [long]$ws = 50MB, [long]$hwnd = 0, [int]$threads = 4) {
    [pscustomobject]@{ Name = $name; WorkingSet64 = $ws; MainWindowHandle = $hwnd; Threads = [pscustomobject]@{ Count = $threads } }
}

'=== 1. 只有后台 WPS 加载项宿主 → 不算占用（本机真实情况）==='
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'wps'; P 'wps' })
Check ($got.Count -eq 0) '两个无主窗口的 wps.exe → 不拦截（否则静默安装每次都 exit 2）'

'=== 2. 有主窗口的 WPS / Excel → 算占用 ==='
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'wps' 50MB 131072 })
Check ($got.Count -eq 1 -and $got[0].Name -eq 'wps') '有主窗口的 wps.exe（整合模式表格）→ 拦截'
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'et' 50MB 131072 })
Check ($got.Count -eq 1 -and $got[0].Name -eq 'et') '有主窗口的 et.exe（独立模式表格）→ 拦截'
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'EXCEL' 50MB 0 })
Check ($got.Count -eq 1) 'Excel 即使没有主窗口也拦（隐藏 / 自动化实例同样占用文件）'
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'EXCEL' 200MB 131072 0 })
Check ($got.Count -eq 0) '已退出的残影（没有线程，工作集读数还是退出前的 200 MB）不算'
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'EXCEL' 0.5MB 0 1 })
Check ($got.Count -eq 1) '刚启动、工作集还很小但有线程 → 照拦'

'=== 3. WPS 与 Excel 同时在场 → 都拦，静默文案点名 WPS ==='
$got = @(Get-BlockingExcelProcesses -ProcessSource { P 'wps' 50MB 131072; P 'et' 50MB 131072; P 'EXCEL' 50MB 131072 })
Check ($got.Count -eq 3) 'wps + et + Excel 都有主窗口 → 三个都拦'
$src = [IO.File]::ReadAllText($setupPath)
Check ($src -match 'WPS 表格、文字、演示都算') '静默失败的文案点名 WPS（不只说 Excel）'
Check ($src -match 'WPS 里如果启用过 AttachLink，会占用要替换的文件') '交互提示说清 WPS 的占用前提（启用过 AttachLink 才占用），不吓成「WPS 开着就一定装不了」'
$instSrc = [IO.File]::ReadAllText((Join-Path (Split-Path -Parent $PSScriptRoot) 'build\install.ps1'))
Check ($instSrc -match 'WPS 启动本身不加载它' -and $instSrc -notmatch '启动即加载库目录副本') '复制失败的注释口径已更正：WPS 启动本身不加载 AttachLink（启用过才加载）'

'=== 4. build\install.ps1 的进程判据（真实进程；卸载等待与收尾核验共用）==='
$installPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'build\install.ps1'
$ast2 = [System.Management.Automation.Language.Parser]::ParseFile($installPath, [ref]$null, [ref]$null)
foreach ($name in 'Get-ProcessThreadCount', 'Test-ProcessAlive', 'Test-ProcessLive', 'Get-BlockingExcelProcessIds') {
    $f = @($ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
        Where-Object { $_.Name -eq $name })
    Check ($f.Count -eq 1) ('取到 build\install.ps1 的 {0}（恰好一处定义）' -f $name)
    if ($f.Count -eq 1) { . ([scriptblock]::Create($f[0].Extent.Text)) }
}
Check (Test-ProcessAlive $PID) '自己的进程 → 还在运行'
Check (Test-ProcessLive $PID) '自己的进程 → 存活'
# 正常退出的进程：自己握着它的进程对象不放。实测（2026-12-08）进程一退出就从系统进程表里消失，进程号再
# 也取不到——所以残影不是「被句柄持有」造成的；这里验证的是「进程号已消失」这一支的判据。
$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = $env:ComSpec
$psi.Arguments = '/c exit 0'
$psi.UseShellExecute = $false
$psi.CreateNoWindow = $true
$z = [System.Diagnostics.Process]::Start($psi)
$null = $z.Handle
Check (Test-ProcessAlive $z.Id) '刚拉起的进程（句柄握在自己手里）→ 还在运行'
[void]$z.WaitForExit(10000)
$zid = $z.Id
$listed = $true
try { $q = [System.Diagnostics.Process]::GetProcessById($zid); $q.Dispose() } catch { $listed = $false }
Check (-not $listed) '前提成立：进程正常退出后，即使有人握着它的句柄，进程号也已从系统进程表里消失'
Check ((Get-ProcessThreadCount $zid) -eq -1) '进程号已消失 → 线程数 -1'
Check (-not (Test-ProcessAlive $zid)) '进程号已消失 → 不算还在运行'
Check (-not (Test-ProcessLive $zid)) '进程号已消失 → 不算存活'
$z.Dispose()
# 已退出、但进程号还列在系统进程表里的 Excel 残影（本机 2026-12-08 确有一个，成因未查明）造不出来，只能在
# 本机恰好有时对着它验；没有时这一支由 scripts\test-watchdog-units.ps1 的桩覆盖。
$tomb = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Threads.Count -eq 0 } | ForEach-Object { $_.Id })
$blocking = @(Get-BlockingExcelProcessIds)
Check (@($tomb | Where-Object { $blocking -contains $_ }).Count -eq 0) ('本机没有线程的 Excel 残影（{0} 个）都不在「还在运行」清单里' -f $tomb.Count)
foreach ($t in $tomb) {
    Check ((Get-ProcessThreadCount $t) -eq 0) ('残影 pid {0} → 线程数 0' -f $t)
    Check (-not (Test-ProcessAlive $t)) ('残影 pid {0} → 不算还在运行' -f $t)
    Check (-not (Test-ProcessLive $t)) ('残影 pid {0} → 不算存活' -f $t)
}
if ($tomb.Count -eq 0) { 'info: 本机当前没有 0 线程的 Excel 残影，残影这一支只有桩覆盖（scripts\test-watchdog-units.ps1）' }
Check (-not (Test-ProcessAlive 2147483647)) '不存在的进程号 → 不算还在运行'
$elev = @(Get-Process -Name 'AttachLink.Watchdog', 'AttachLink.WatchdogLauncher' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
foreach ($e in $elev) { Check (Test-ProcessAlive $e) ('提权进程 pid {0} → 还在运行（线程数不需要句柄权限）' -f $e) }

''
if ($ok) { 'RESULT: PASS' } else { 'RESULT: FAIL'; exit 1 }
