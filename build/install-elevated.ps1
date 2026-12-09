# =====================================================================
# AttachLink 机器级看门狗部署脚本（管理员运行一次）
# ---------------------------------------------------------------------
# 用途：鼎信诺等审计软件以 COM 自动化（CreateObject）拉起 Excel 时，Excel
# 跳过一切加载项初始化（.xlam 的 OPEN 注册、XLSTART、COM 加载项 OnConnection
# 均不触发，本机逐项实测证实）；且鼎信诺常以管理员运行，高完整性进程忽略
# HKCU per-user 注册。因此装载必须由一个外部常驻进程完成——看门狗
# （scripts\watchdog.ps1）周期枚举 Excel EXCEL7 文档窗口，通过
# AccessibleObjectFromWindow 取得 Application，强制装载 AttachLink.xlam。
#
# 本脚本做四件事：
#   1. 部署文件到 C:\Program Files\AttachLink\（xlam + 看门狗脚本 + 无窗口启动器 AttachLink.WatchdogLauncher.exe +
#      .NET 看门狗 AttachLink.Watchdog.exe（v1.7.0 起默认，预编译产物，依赖 .NET Framework 4.8，Win10 1903+ / Win11 自带）；
#      v1.6.3 起不再部署 VBS 启动器，旧版留下的 watchdog_launcher.vbs 顺手删除）
#   2. HKLM 受信任位置指向该目录（管理员控制目录，规避提权宏劫持面；
#      高完整性 Excel 不受 HKCU per-user 信任位置保障，必须走 HKLM）
#   3. 注册登录计划任务（当前用户，RunLevel=Highest）：看门狗以最高权限
#      常驻，可同时附着普通 Excel 与管理员权限的鼎信诺 Excel
#   4. 立即启动看门狗（无需注销重登），并清理旧 COM 引导器注册残留
#
# -LegacyPowerShell：部署 PowerShell 版看门狗（不部署 AttachLink.Watchdog.exe，并把机器级目录里已有的删掉）——
#   启动器的规则：旁边有 AttachLink.Watchdog.exe 就用它（默认），否则回退 Windows PowerShell 5.1 + watchdog.ps1。
#   watchdog.ps1 两种形态都照旧部署，留给回退；计划任务的直接动作不变，仍是 AttachLink.WatchdogLauncher.exe。
#
# 运行方式（管理员 PowerShell）：
#   powershell -ExecutionPolicy Bypass -File install-elevated.ps1
# 卸载：
#   powershell -ExecutionPolicy Bypass -File install-elevated.ps1 -Uninstall
#
# 退出码：0 成功；8 机器级卸载后有残留；12 使用了其他管理员账户授权（安装未执行）。
#
# 前置：普通用户级安装（install.ps1）已完成——本脚本只负责鼎信诺场景的
# 看门狗；日常双击打开的 Excel 由用户级安装直接覆盖。
# =====================================================================
param(
    [switch]$Uninstall,
    # 看门狗父进程白名单（逗号分隔进程名，如 "sjp7.exe"）：仅附着由这些进程拉起的 Excel，
    # 收敛无差别装载面（Issue #1 / T13）。默认空 = 不写配置、保留既有 watchdog.conf（升级 /
    # 一键更新不动用户已有的加固配置）；要显式清除白名单用 -ClearWatchdogParentFilter。
    # 部署后也可直接编辑 C:\Program Files\AttachLink\watchdog.conf（ParentAllowlist= 行）。
    [string]$WatchdogParentFilter = '',
    [switch]$ClearWatchdogParentFilter,
    # 带上它部署 PowerShell 版看门狗（不部署 AttachLink.Watchdog.exe 并删除机器级已有的，启动器回退 PowerShell 5.1 + watchdog.ps1）；默认部署 .NET 版
    [switch]$LegacyPowerShell,
    # 交互登录用户的 SID（调用方一般不传）：未传时自动探测与本进程同 Session 的 explorer.exe
    # 的所有者 SID。提权账户 ≠ 交互登录用户时安装分支如实失败（exit 12），不假装「已部署」。
    [string]$InteractiveUserSid = ''
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$machineDir = 'C:\Program Files\AttachLink'
$taskName   = 'AttachLink Watchdog'
$user       = "$env:USERDOMAIN\$env:USERNAME"
$officeVersions = @('16.0', '15.0', '14.0')

function Test-WatchdogCommandLine([string]$ProcName, [string]$CommandLine) {
    # 一个进程是不是看门狗（纯函数，便于单测）。2026-12-08 以前只看「命令行里同时出现 AttachLink 和 watchdog」，
    # 结果把恰好带着这两个词的任何 powershell.exe / wscript.exe 都算了进去（2026-12-07 22:43 误杀了编排者自己的
    # shell，提权包装进程随之中断）。现在：
    #   · .NET 看门狗和启动器按进程名认（AttachLink.Watchdog.exe / AttachLink.WatchdogLauncher.exe）；
    #   · 脚本宿主（powershell.exe / wscript.exe）必须在命令行里带着看门狗脚本或启动器的路径：
    #     <部署目录>\watchdog.ps1（启动器的 PowerShell 回退和旧 VBS 启动器都是这样调用它的）、
    #     <部署目录>\watchdog_launcher.vbs（v1.6.3 之前的旧启动器）、scripts\watchdog.ps1（仓库里直接运行）。
    # 2026-12-08 oracle T1：powershell.exe 分支进一步收紧——脚本路径必须紧跟在 -File（含 -f/-fi/-fil 缩写，
    # 大小写不敏感）之后；否则 `powershell -Command "Get-Content '…\watchdog.ps1'"` 这种只是读脚本的同名
    # 进程也会被误杀。wscript.exe 分支保持原判定不变（VBS 只会以参数形式带着启动器路径）。
    if ([string]::IsNullOrEmpty($ProcName)) { return $false }
    $name = [IO.Path]::GetFileName($ProcName).ToLowerInvariant()
    if ($name -eq 'attachlink.watchdoglauncher.exe' -or $name -eq 'attachlink.watchdog.exe') { return $true }
    if ($name -ne 'powershell.exe' -and $name -ne 'wscript.exe') { return $false }
    if ([string]::IsNullOrEmpty($CommandLine)) { return $false }
    if ($name -eq 'powershell.exe') {
        return [bool]($CommandLine -imatch '-(?:f|fi|fil|file)\s+"?[^"\r\n]*?\\(?:AttachLink\\watchdog\.ps1|scripts\\watchdog\.ps1)(?:"|\s|$)')
    }
    return [bool]($CommandLine -imatch '\\(AttachLink\\watchdog(_launcher\.vbs|\.ps1)|scripts\\watchdog\.ps1)(["\s]|$)')
}

function Get-ProtectedProcessIds([int]$RootPid, $Procs) {
    # 自己、自己的祖先和自己的后代进程，一律不动（纯函数：给一份进程快照即可单测）。
    # 返回 HashSet[int]；快照里没有 RootPid 时只含它自己。
    $byId = @{}
    $byParent = @{}
    foreach ($p in @($Procs)) {
        if ($null -eq $p) { continue }
        $id = [int]$p.ProcessId
        $byId[$id] = $p
        $pp = [int]$p.ParentProcessId
        if (-not $byParent.ContainsKey($pp)) { $byParent[$pp] = New-Object System.Collections.ArrayList }
        [void]$byParent[$pp].Add($id)
    }
    $set = New-Object 'System.Collections.Generic.HashSet[int]'
    [void]$set.Add($RootPid)
    $cur = $RootPid
    $guard = 0
    while ($byId.ContainsKey($cur) -and $guard -lt 64) {
        $par = [int]$byId[$cur].ParentProcessId
        if ($par -le 0 -or -not $byId.ContainsKey($par) -or $set.Contains($par)) { break }
        [void]$set.Add($par)
        $cur = $par
        $guard++
    }
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue($RootPid)
    while ($queue.Count -gt 0) {
        $id = [int]$queue.Dequeue()
        if ($byParent.ContainsKey($id)) {
            foreach ($child in $byParent[$id]) {
                if ($set.Add([int]$child)) { $queue.Enqueue([int]$child) }
            }
        }
    }
    return ,$set
}

function Get-WatchdogProcessObjects {
    # 真正的看门狗进程（规则见 Test-WatchdogCommandLine），并且绝不包含自己、自己的祖先和后代进程。
    # 2026-12-08：整份进程快照只取一次，规则判断和「受保护进程」计算都交给上面两个纯函数。
    $all = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue)
    if ($all.Count -eq 0) { return @() }
    $protected = Get-ProtectedProcessIds -RootPid $PID -Procs $all
    return @($all | Where-Object {
        (Test-WatchdogCommandLine $_.Name $_.CommandLine) -and (-not $protected.Contains([int]$_.ProcessId))
    })
}

function Stop-WatchdogProcesses {
    Get-WatchdogProcessObjects | ForEach-Object {
        try { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop } catch {}
    }
}

function Get-Sha256([string]$Path) {
    # .NET 直调哈希（安装器子进程可能加载不了 Utility 模块，Get-FileHash 不可用）
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = [System.IO.File]::OpenRead($Path)
    try { return ([System.BitConverter]::ToString($sha.ComputeHash($fs)) -replace '-', '') } finally { $fs.Close(); $sha.Dispose() }
}

function Remove-LegacyShim {
    # 旧 COM 引导器注册残留（该路线已废弃，直接删键；DLL 不存在时 RegAsm 无法反注册）
    foreach ($k in @(
        'HKLM:\SOFTWARE\Microsoft\Office\Excel\Addins\AttachLinkShim.Connect',
        'HKLM:\SOFTWARE\Microsoft\Office\Excel\AddinsData\AttachLinkShim.Connect',
        'HKCU:\Software\Microsoft\Office\Excel\Addins\AttachLinkShim.Connect',
        'HKCU:\Software\Microsoft\Office\Excel\AddinsData\AttachLinkShim.Connect',
        'Registry::HKEY_CLASSES_ROOT\AttachLinkShim.Connect',
        'Registry::HKEY_CLASSES_ROOT\CLSID\{D4F8A1C2-93B7-4E5A-8C6D-2F1E9B7A4C58}',
        'HKCU:\Software\Classes\AttachLinkShim.Connect',
        'HKCU:\Software\Classes\CLSID\{D4F8A1C2-93B7-4E5A-8C6D-2F1E9B7A4C58}'
    )) { Remove-Item $k -Recurse -Force -ErrorAction SilentlyContinue }
}

function Get-InteractiveUserSid {
    # 探测交互登录用户的 SID：取与本进程同一 SessionId 的 explorer.exe，读其所有者 SID。
    # 探测不到返回 $null（「未知」——调用方保持现有行为，只多打印一行提示）。
    try {
        $mySession = (Get-Process -Id $PID -ErrorAction Stop).SessionId
        $exp = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue |
            Where-Object { $_.SessionId -eq $mySession } | Select-Object -First 1)
        if ($exp.Count -eq 0) { return $null }
        $r = Invoke-CimMethod -InputObject $exp[0] -MethodName GetOwnerSid -ErrorAction Stop
        return [string]$r.Sid
    } catch { return $null }
}

function Test-SameUserSid([string]$InteractiveSid, [string]$ElevatedSid) {
    # 提权令牌用户 SID 与交互登录用户 SID 是否一致（用 SID 比较，不比较用户名——
    # 微软账户 / 域账户的名字格式不可靠）。任一侧未知 → 返回 $true（不拦，由调用方提示）。
    if (-not $InteractiveSid -or -not $ElevatedSid) { return $true }
    return ($InteractiveSid -ieq $ElevatedSid)
}

function Repair-WatchdogParentFilter([string]$ConfPath) {
    # 2026-12-08 自愈：旧缺陷（elevated-capture.ps1 把参数整串按一个位置参数传）曾把「-Uninstall」
    # 这类记号写进 watchdog.conf 的 ParentAllowlist=。进程名不可能以 - 开头，看到以 - 开头的词
    # 即可断定是那批缺陷留下的残迹。升级 / 一键安装默认保留既有配置，不清理的话看门狗会按这条
    # 白名单永不附着任何 Excel。这里只去掉以 - 开头的词：清完为空 → 删整个 conf（恢复默认不过滤）；
    # 还有正常进程名 → 只重写 ParentAllowlist= 行，其余行原样保留。返回做了什么的说明文字，没动就返回空。
    if (-not (Test-Path -LiteralPath $ConfPath)) { return '' }
    try {
        $lines = @(Get-Content -LiteralPath $ConfPath -ErrorAction Stop)
        $idx = -1
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match '^\s*ParentAllowlist\s*=(.*)$') { $idx = $i; break }
        }
        if ($idx -lt 0) { return '' }
        $val = $Matches[1].Trim()
        if (-not $val) { return '' }
        $tokens = @($val -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $bad = @($tokens | Where-Object { $_.StartsWith('-') })
        if ($bad.Count -eq 0) { return '' }
        $good = @($tokens | Where-Object { -not $_.StartsWith('-') })
        if ($good.Count -eq 0) {
            Remove-Item -LiteralPath $ConfPath -Force -ErrorAction Stop
            return ('看门狗父进程白名单里只有无效项（' + ($bad -join ',') + '；不是进程名，是旧版参数传递缺陷的残迹），watchdog.conf 已删除，恢复默认不过滤。')
        }
        $lines[$idx] = 'ParentAllowlist=' + ($good -join ',')
        Set-Content -LiteralPath $ConfPath -Value $lines -Encoding ASCII
        return ('看门狗父进程白名单清理：去掉了无效项 ' + ($bad -join ',') + '（不是进程名，是旧版参数传递缺陷的残迹），保留 ' + ($good -join ',') + '。')
    } catch {
        return ''
    }
}

function Get-MachineUninstallResidue([string]$Task, [string]$Dir,
    [string]$TrustedRoot = 'HKLM:\SOFTWARE\Microsoft\Office', [string[]]$OfficeVers = $officeVersions,
    [scriptblock]$GetTask = { param($n) @(Get-ScheduledTask -TaskName $n -ErrorAction SilentlyContinue) },
    [scriptblock]$TestDir = { param($p) Test-Path -LiteralPath $p },
    [scriptblock]$GetWdProcs = { Get-WatchdogProcessObjects }) {
    # 机器级卸载收尾核验（council C1/C4）：删除动作全部做完之后按事实收集残留清单，
    # 每条形如「名称：路径（原因 / 处置）」。空数组 = 干净；否则卸载入口必须非零退出。
    $residue = @()
    $taskHit = @(& $GetTask $Task)
    if ($taskHit.Count -gt 0) {
        $residue += "计划任务：$Task（任务仍存在——删除没有成功，可能是安全软件在保护它；处置：先退出安全软件，再以管理员 PowerShell 执行 Unregister-ScheduledTask -TaskName '$Task' -Confirm:`$false）"
    }
    if (& $TestDir $Dir) {
        $residue += "部署目录：$Dir（目录仍存在，可能被占用；处置：关闭全部 Excel 后重新运行卸载，仍失败请手动删除该目录）"
    }
    foreach ($v in @($OfficeVers)) {
        $k = Join-Path $TrustedRoot "$v\Excel\Security\Trusted Locations\AttachLink"
        if (Test-Path -LiteralPath $k) {
            $residue += "HKLM 受信任位置：$k（注册表键未能删除；处置：请手动删除该键）"
        }
    }
    $wd = @(& $GetWdProcs)
    if ($wd.Count -gt 0) {
        $residue += ('看门狗进程仍在运行（pid ' + (($wd | ForEach-Object { $_.ProcessId }) -join '、') + '）；处置：结束这些进程或重启后重新运行卸载')
    }
    return $residue
}

function Test-DeployedTaskConfig($Task, [string]$ExpectedExe) {
    # 计划任务登记后的回读核验，规则与 scripts\healthcheck.ps1 的 Test-TaskConfig 相同（两份脚本各自内嵌在
    # 安装器里，不能互相引用，改动要同步）：没被禁用 + 最高权限 + 动作是指定路径的启动器且不带参数 +
    # 登录触发器 + 带重复间隔且启用的非登录触发器。返回 @{ Ok = bool; Detail = string }。
    # 现场依据（2026-11-30，装了 360 的机器）：Register-ScheduledTask -Force 报「Unspecified error」却没有终止
    # 脚本，旧任务原样留着（还被前面的 Disable-ScheduledTask 禁用了），部署却报了成功。
    if (-not $Task) { return @{ Ok = $false; Detail = '读不到计划任务' } }
    if (@($Task).Count -ne 1) { return @{ Ok = $false; Detail = ('同名任务有 {0} 个' -f @($Task).Count) } }
    $problems = @()
    try { if ("$($Task.State)" -eq 'Disabled') { $problems += '任务已被禁用（State=Disabled）' } } catch {}
    try { if ("$($Task.Principal.RunLevel)" -ne 'Highest') { $problems += "RunLevel=$($Task.Principal.RunLevel)（期望 Highest）" } } catch { $problems += 'Principal.RunLevel 读不到' }
    $exe = ''; $arg = ''
    try { $exe = ([string]$Task.Actions[0].Execute).Trim().Trim('"'); $arg = ([string]$Task.Actions[0].Arguments).Trim() } catch {}
    if (-not $exe -or ($exe -ine $ExpectedExe.Trim().Trim('"'))) { $problems += "启动动作不是 $ExpectedExe（实际：$exe）" }
    if ($arg) { $problems += "启动动作带了参数（$arg）" }
    $logon = $false; $timeRepeat = $false
    try {
        foreach ($tr in @($Task.Triggers)) {
            $isLogon = (($tr.PSObject.TypeNames -join ' ') -match 'LogonTrigger')
            $trEnabled = $true
            try { if ($tr.Enabled -eq $false) { $trEnabled = $false } } catch {}
            if ($isLogon -and $trEnabled) { $logon = $true }
            $hasRepeat = $false
            try { $rep = $tr.Repetition; if ($rep -and ("$([string]$rep.Interval)").Trim()) { $hasRepeat = $true } } catch {}
            if ($hasRepeat -and -not $isLogon -and $trEnabled) { $timeRepeat = $true }
        }
    } catch {}
    if (-not $logon) { $problems += '没有启用的登录触发器' }
    if (-not $timeRepeat) { $problems += '没有带重复间隔且启用的非登录触发器（每 5 分钟重复兜底）' }
    return @{ Ok = ($problems.Count -eq 0); Detail = ($problems -join '；') }
}

function Register-WatchdogTask([string]$TaskName, $Action, [object[]]$Triggers, $Principal, $Settings, [string]$ExpectedExe,
        [scriptblock]$Register = { param($n, $a, $t, $p, $s) Register-ScheduledTask -TaskName $n -Action $a -Trigger $t -Principal $p -Settings $s -Force -ErrorAction Stop | Out-Null },
        [scriptblock]$Unregister = { param($n) Unregister-ScheduledTask -TaskName $n -Confirm:$false -ErrorAction Stop | Out-Null },
        [scriptblock]$GetTask = { param($n) @(Get-ScheduledTask -TaskName $n -ErrorAction SilentlyContinue) },
        [scriptblock]$Verify = { param($task, $exe) Test-DeployedTaskConfig $task $exe }) {
    # 登记计划任务 + 回读核验。更新既有任务出错、或登记后核对不符时，退而「删除同名旧任务 → 重新登记」
    # 再核对一次（旧任务可能处在更新不了的状态；VBS 时代的老任务尤其如此）。
    # 返回 @{ Ok; Detail; AttemptedRecreate; Errors }：核不过必须让部署失败（调用方 exit 13），不能再报成功。
    $errors = @()
    try { & $Register $TaskName $Action $Triggers $Principal $Settings } catch { $errors += ('登记：' + $_.Exception.Message) }
    $tasks = @(& $GetTask $TaskName)
    $v = & $Verify $tasks $ExpectedExe
    if ($v.Ok) { return @{ Ok = $true; Detail = ''; AttemptedRecreate = $false; Errors = $errors } }
    Write-Host ('  计划任务登记后核对不符：' + $v.Detail)
    if ($errors.Count) { Write-Host ('  登记时系统返回：' + (($errors | Select-Object -Unique) -join '；')) }
    Write-Host '  更新既有任务没有成功，改为：删除同名旧任务后重新登记…'
    try { & $Unregister $TaskName } catch { $errors += ('删除旧任务：' + $_.Exception.Message) }
    try { & $Register $TaskName $Action $Triggers $Principal $Settings } catch { $errors += ('重新登记：' + $_.Exception.Message) }
    $tasks = @(& $GetTask $TaskName)
    $v = & $Verify $tasks $ExpectedExe
    if ($v.Ok) { return @{ Ok = $true; Detail = ''; AttemptedRecreate = $true; Errors = $errors } }
    return @{ Ok = $false; Detail = ([string]$v.Detail); AttemptedRecreate = $true; Errors = $errors }
}

# =====================================================================
# 主逻辑（点源载入时不执行——单元测试只取上面的函数）
# =====================================================================
if ($MyInvocation.InvocationName -ne '.') {
    # 必须管理员
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) { throw '本脚本需要管理员权限：请在管理员 PowerShell 中运行。' }

    # 探测 Office 主版本（HKLM 受信任位置用）
    $ver = $null
    foreach ($v in $officeVersions) {
        if (Test-Path "HKCU:\Software\Microsoft\Office\$v\Excel") { $ver = $v; break }
    }
    if (-not $ver) {
        foreach ($v in $officeVersions) {
            if (Test-Path "HKLM:\Software\Microsoft\Office\$v\Excel") { $ver = $v; break }
        }
    }
    if (-not $ver) { throw '未检测到已安装的桌面版 Excel。' }
    $tl = "HKLM:\SOFTWARE\Microsoft\Office\$ver\Excel\Security\Trusted Locations\AttachLink"

    if (-not $Uninstall) {
        # ---- 0) 提权账户 ≠ 交互登录用户：如实失败（council C4 双视角命中）----
        # 标准用户用别的管理员账号过 UAC 时，任务只能登记在该管理员名下，真正使用者登录时
        # 看门狗不启动。必须在改动任何文件 / 注册表 / 计划任务之前拦下（exit 12），不能假报「已部署」。
        if (-not $InteractiveUserSid) { $InteractiveUserSid = Get-InteractiveUserSid }
        $elevatedSid = ''
        try { $elevatedSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value } catch {}
        if (-not $InteractiveUserSid) {
            Write-Host '提示：未能探测到当前登录用户的 SID，将按现有行为继续（看门狗任务登记在提权账户名下）。'
        } elseif (-not (Test-SameUserSid $InteractiveUserSid $elevatedSid)) {
            Write-Host '你使用了另一个管理员账户授权。看门狗计划任务只能登记在该管理员名下，'
            Write-Host '当前登录的用户登录时不会启动，鼎信诺环境对当前用户无效。'
            Write-Host '请用当前登录账户的管理员身份重新授权；如果当前账户不是管理员，请联系维护者。'
            exit 12
        }

        $root     = Split-Path -Parent $PSScriptRoot
        $distXlam = Join-Path $root 'dist\AttachLink.xlam'
        $srcWd    = Join-Path $root 'scripts\watchdog.ps1'
        $srcLauncher = Join-Path $root 'dist\AttachLink.WatchdogLauncher.exe'
        $srcNetWd = Join-Path $root 'dist\AttachLink.Watchdog.exe'   # v1.7.0 起的 .NET 看门狗预编译产物（-LegacyPowerShell 时不部署）
        foreach ($f in @($distXlam, $srcWd, $srcLauncher)) {
            if (-not (Test-Path $f)) { throw "未找到 $f 。" }
        }
        if (-not $LegacyPowerShell -and -not (Test-Path $srcNetWd)) { throw "未找到 $srcNetWd ，先运行 build\build.ps1。" }

        # ---- 1) 停旧看门狗、清理旧 COM 引导器、部署文件 ----
        # 先禁用旧任务再结束进程：部署的这几秒里不让时间触发器把旧的启动器再拉起来（exe 被占用，复制会失败）。
        # 重新登记（-Force）得到的是启用的新任务
        Disable-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue | Out-Null
        Stop-WatchdogProcesses
        Remove-LegacyShim

        New-Item -ItemType Directory -Force -Path $machineDir | Out-Null
        Copy-Item $distXlam (Join-Path $machineDir 'AttachLink.xlam') -Force
        Copy-Item $srcWd    (Join-Path $machineDir 'watchdog.ps1') -Force
        Copy-Item $srcLauncher (Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe') -Force
        # .NET 看门狗：默认部署（启动器优先用它）；-LegacyPowerShell 时改为删除机器级已有的，让启动器回退 PowerShell 版。
        # watchdog.ps1 两种形态都照旧部署，留给回退
        if ($LegacyPowerShell) {
            Remove-Item (Join-Path $machineDir 'AttachLink.Watchdog.exe') -Force -ErrorAction SilentlyContinue
        } else {
            Copy-Item $srcNetWd (Join-Path $machineDir 'AttachLink.Watchdog.exe') -Force
        }
        # 旧版部署留下的 VBS 启动器：计划任务已不再使用它，删掉（v1.6.3 起）
        Remove-Item (Join-Path $machineDir 'watchdog_launcher.vbs') -Force -ErrorAction SilentlyContinue
        Get-ChildItem $machineDir -File | ForEach-Object { Unblock-File $_.FullName -ErrorAction SilentlyContinue }

        # ---- 1b) 看门狗父进程过滤配置（可选；不写参数时保留既有 watchdog.conf，不清用户的加固配置）----
        $confPath = Join-Path $machineDir 'watchdog.conf'
        if ($WatchdogParentFilter) {
            "ParentAllowlist=$WatchdogParentFilter" | Set-Content -Path $confPath -Encoding ASCII
            Write-Host "看门狗父进程白名单已写入：$WatchdogParentFilter（仅附着这些进程拉起的 Excel；清空删除 watchdog.conf 即恢复不过滤）"
        } elseif ($ClearWatchdogParentFilter) {
            Remove-Item $confPath -Force -ErrorAction SilentlyContinue
            Write-Host '已删除看门狗父进程白名单配置（watchdog.conf），恢复默认不过滤。'
        } else {
            # 既没给 -WatchdogParentFilter 也没给 -Clear：清掉旧缺陷留下的「- 开头假进程名」残迹（见函数注释）
            $healedMsg = Repair-WatchdogParentFilter $confPath
            if ($healedMsg) { Write-Host $healedMsg }
        }

        # ---- 2) HKLM 受信任位置（仅该目录本身；AllowSubFolders=0 最小信任范围）----
        New-Item -Path $tl -Force | Out-Null
        Set-ItemProperty -Path $tl -Name 'Path' -Value "$machineDir\"
        Set-ItemProperty -Path $tl -Name 'AllowSubFolders' -Value 0 -Type DWORD
        Set-ItemProperty -Path $tl -Name 'Date' -Value (Get-Date -Format 'MM/dd/yyyy')
        Set-ItemProperty -Path $tl -Name 'Description' -Value 'AttachLink watchdog deployment (machine)'

        # ---- 3) 计划任务：最高权限常驻看门狗（v1.6.3 起直接以无窗口启动器为动作，不再经过 VBS）----
        # 计划任务跟踪的是启动器进程：看门狗运行期间任务状态是 Running，停止任务 / 注销时启动器被结束，
        # 看门狗随启动器的作业对象一起结束。计划任务的「失败后重启」只在动作没能启动时生效（实测进程以非 0
        # 退出码结束时不会触发），所以「看门狗异常退出后拉起」由启动器自己做。
        # 两个触发器：① 登录触发——登录即启动；② 时间触发（一次性起点 + 每 5 分钟重复）——外层兜底：任务不在
        # 运行时（启动器被人结束、或启动器放弃后），下一次重复会重新启动；运行中的新实例被 IgnoreNew 忽略。
        # 重复必须挂在时间触发器上：挂在登录触发器上时，重复只在那次登录触发之后才开始计时，而安装与升级都发生在
        # 登录之后——那次登记的登录触发器要到下次登录才触发，在那之前没有任何重复（实测：登记后 NextRunTime 为空）。
        $action    = New-ScheduledTaskAction -Execute (Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe')
        $triggerLogon  = New-ScheduledTaskTrigger -AtLogOn -User $user
        # 重复时长必须是一个任务计划程序接受得了的有限值（[TimeSpan]::MaxValue 会被判为超出范围）；到时不停止任务
        $triggerRepeat = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Days 3650)
        $triggerRepeat.Repetition.StopAtDurationEnd = $false
        $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
        # 长驻进程：不限执行时长（PT0S = 禁用时限）；失败自动重启最多 3 次；已运行则忽略新实例
        $settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Seconds 0) `
            -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
            -MultipleInstances IgnoreNew -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
        # 登记 + 回读核验（2026-11-30 起必须核验：装了 360 的机器上登记报错却被当成成功，旧任务留着、看门狗没在跑）
        $launcherPath = Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe'
        $reg = Register-WatchdogTask -TaskName $taskName -Action $action -Triggers @($triggerLogon, $triggerRepeat) -Principal $principal -Settings $settings -ExpectedExe $launcherPath
        if (-not $reg.Ok) {
            Write-Host ''
            Write-Host '✗ 计划任务没能登记成预期的样子——鼎信诺环境部署失败（现在没有看门狗在运行，鼎信诺里不会出现功能区「AttachLink」选项卡）。'
            Write-Host ('  核对结果：' + $reg.Detail)
            if ($reg.Errors.Count) { Write-Host ('  系统返回：' + (($reg.Errors | Select-Object -Unique) -join '；')) }
            Write-Host '  多半是安全软件（如 360）拦截了对计划任务的修改或创建。处置：把本安装器和 C:\Program Files\AttachLink'
            Write-Host '  加入安全软件的信任区（或先暂时退出安全软件），然后重新「一键安装」；仍不行请把日志发给维护者。'
            exit 13
        }
        Write-Host '  计划任务登记后核对一致（启动器位于部署目录、不带参数、最高权限、登录触发 + 每 5 分钟重复、未被禁用）。'
        if ($reg.AttemptedRecreate) { Write-Host '  既有任务更新不了，已删除同名旧任务后重新登记。' }
        # 回读登记账户并明示（提权账户 ≠ 交互用户时的「假部署」要能一眼看穿）
        try { Write-Host ("  任务登记账户 : " + [string](Get-ScheduledTask -TaskName $taskName).Principal.UserId) } catch {}
        # 重复兜底有没有排上：有时间才是排上了（为空 = 没有任何下一次触发，健康检查的 machine.task 会报）
        try {
            $nextRun = [string](Get-ScheduledTaskInfo -TaskName $taskName).NextRunTime
            if ($nextRun) { Write-Host ("  下次重复触发 : " + $nextRun + "（时间触发器，每 5 分钟）") }
            else { Write-Host '  下次重复触发 : （空）——重复兜底没有排上，请运行健康检查' }
        } catch {}

        # ---- 4) 立即启动（无需注销重登）----
        try { Start-ScheduledTask -TaskName $taskName -ErrorAction Stop }
        catch { Write-Host ("  启动任务时系统返回：" + $_.Exception.Message + "（可能是安全软件拦截；请运行健康检查）") }
        Start-Sleep -Seconds 2
        $state = (Get-ScheduledTask -TaskName $taskName).State

        # 版本核对：部署副本与 dist 必须一致（升级漏跑本脚本会留下旧版机器级副本）。
        # .NET 直调哈希：安装器 exe 的子 PowerShell 环境可能无法加载 Utility 模块
        $shaProv = [System.Security.Cryptography.SHA256]::Create()
        $fsA = [IO.File]::OpenRead((Join-Path $root 'dist\AttachLink.xlam'))
        try { $hDist = [BitConverter]::ToString($shaProv.ComputeHash($fsA)) -replace '-', '' } finally { $fsA.Close() }
        $fsB = [IO.File]::OpenRead((Join-Path $machineDir 'AttachLink.xlam'))
        try { $hDest = [BitConverter]::ToString($shaProv.ComputeHash($fsB)) -replace '-', '' } finally { $fsB.Close(); $shaProv.Dispose() }
        $verNote = if ($hDist -eq $hDest) { "与 dist 一致（SHA-256 前16位 $($hDist.Substring(0,16))）" } else { "警告：与 dist 不一致！升级时请务必重跑本脚本同步机器级副本" }
        $hLDist = Get-Sha256 $srcLauncher
        $hLDest = Get-Sha256 (Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe')
        $launcherNote = if ($hLDist -eq $hLDest) { "与 dist 一致（SHA-256 前16位 $($hLDist.Substring(0,16))）" } else { "警告：与 dist 不一致！" }
        # 看门狗引擎形态；.NET 版时像 xlam / 启动器那样核对部署副本与 dist 的哈希（-LegacyPowerShell 无部署副本可比）
        $wdEngine = if ($LegacyPowerShell) { 'PowerShell（watchdog.ps1，-LegacyPowerShell）' } else { '.NET（AttachLink.Watchdog.exe）' }
        $wdNetNote = ''
        if (-not $LegacyPowerShell) {
            $hWDist = Get-Sha256 $srcNetWd
            $hWDest = Get-Sha256 (Join-Path $machineDir 'AttachLink.Watchdog.exe')
            $wdNetNote = if ($hWDist -eq $hWDest) { "与 dist 一致（SHA-256 前16位 $($hWDist.Substring(0,16))）" } else { '警告：与 dist 不一致！' }
        }

        Write-Host '机器级看门狗部署完成。'
        Write-Host ("  部署目录 : $machineDir")
        Write-Host ("  受信任位置(HKLM) : $tl")
        Write-Host ("  计划任务 : $taskName（登录自启 + 每 5 分钟重复兜底，最高权限，当前任务状态: $state）")
        if ("$state" -eq 'Running') { Write-Host '             看门狗运行期间任务状态应为 Running（启动器是任务的直接动作）' } else { Write-Host '             注意：任务当前不是 Running，看门狗可能没有在运行，请运行健康检查' }
        Write-Host ("  xlam 版本核对 : $verNote")
        Write-Host ("  启动器核对 : $launcherNote")
        Write-Host ("  看门狗引擎 : $wdEngine")
        if ($wdNetNote) { Write-Host ("  .NET 看门狗核对 : $wdNetNote") }
        Write-Host '验证：%TEMP%\AttachLinkWatchdog.log 应出现「看门狗启动」且无异常。'
        Write-Host '完全退出并重新打开鼎信诺后生效：打开底稿约 2~4 秒后功能区「AttachLink」选项卡出现（排在标签行最后）。'
    }
    else {
        # ---- 卸载：停任务 → 删任务 → 杀进程 → 清注册表（全版本）→ 删目录 → 按事实核验 ----
        Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
        Stop-WatchdogProcesses
        Remove-LegacyShim
        # 受信任位置：16.0 / 15.0 / 14.0 全删（只删一个版本会让其它版本的旧键成为假成功的残留）
        foreach ($v in $officeVersions) {
            Remove-Item "HKLM:\SOFTWARE\Microsoft\Office\$v\Excel\Security\Trusted Locations\AttachLink" -Recurse -Force -ErrorAction SilentlyContinue
        }
        Remove-Item $machineDir -Recurse -Force -ErrorAction SilentlyContinue

        # 按事实核验：有残留 → 打印清单并 exit 8，不再无条件报「卸载完成」
        $residue = @(Get-MachineUninstallResidue -Task $taskName -Dir $machineDir)
        if ($residue.Count -gt 0) {
            Write-Host '⚠ 机器级卸载未完全成功，以下项目未能清除：'
            foreach ($r in $residue) { Write-Host ('  - ' + $r) }
            Write-Host '请关闭全部 Excel 后重新运行本脚本 -Uninstall；仍失败则按上方清单手动处理。'
            exit 8
        }
        Write-Host '机器级看门狗卸载完成（计划任务 / 部署目录 / HKLM 信任位置 / 看门狗进程均已核验清除；用户级安装不受影响，如需一并卸载请运行 install.ps1 -Uninstall）。'
    }
}
