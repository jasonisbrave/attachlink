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
#   1. 部署文件到 C:\Program Files\AttachLink\（xlam + 帮助手册 AttachLinkHelp.html + 看门狗脚本 +
#      无窗口启动器 AttachLink.WatchdogLauncher.exe +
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
# 退出码：0 成功；1 一般失败；4 请求/提权桥失败；8 机器级卸载后有残留；12 使用了其他管理员账户授权（安装未执行）；
#   13 计划任务登记后回读不符；14 计划任务已登记但看门狗启动器未能运行。
# 安装分支按事务执行：校验并暂存新文件 → 快照旧部署（文件 / 任务 XML / HKLM）→ 停旧 → 提交 → 配置并登记任务 →
#   启动并核验；中途失败会尝试回滚到旧部署并写 ROLLBACK 日志。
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
    [string]$InteractiveUserSid = '',
    # 提权桥传入的固定操作（InstallMachine / UninstallMachine）与结构化请求文件；手工直接以管理员运行时可不传，
    # 仍沿用原来的 -Uninstall / 安装行为。请求由管理员端重新校验，不把 JSON 当成可信输入。
    [string]$Operation = '',
    [string]$RequestPath = '',
    [string]$OperationId = ''
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$machineDir = 'C:\Program Files\AttachLink'
$taskName   = 'AttachLink Watchdog'
$user       = "$env:USERDOMAIN\$env:USERNAME"
$officeVersions = @('16.0', '15.0', '14.0')
$script:OpId = $OperationId
$script:RequestedFiles = @()
$script:InstallFailCode = 1

function Write-OpLog([string]$Stage, [string]$Event, [hashtable]$Fields = @{}) {
    if (-not $script:OpId) { return }
    $parts = @("op_id=`"$($script:OpId)`"", "stage=`"$Stage`"", "event=`"$Event`"")
    foreach ($k in @($Fields.Keys)) {
        $v = ([string]$Fields[$k]) -replace '"', "'"
        $v = $v -replace "`r|`n", ' '
        $parts += ("$k=`"$v`"")
    }
    Write-Host ('[阶段] ' + ($parts -join ' '))
}

function Exit-Operation([int]$Code, [string]$Reason = '') {
    $opName = if ($Uninstall) { 'UninstallMachine' } else { 'InstallMachine' }
    Write-OpLog 'MACHINE_DEPLOY' 'END' @{
        result = $(if ($Code -eq 0) { 'succeeded' } else { 'failed' })
        exit = $Code
        operation = $opName
        reason = $Reason
    }
    exit $Code
}

function Test-WatchdogCommandLine([string]$ProcName, [string]$CommandLine, [string]$ExecutablePath = '', [string]$ExpectedDir = '') {
    # 一个进程是不是看门狗（纯函数，便于单测）。2026-12-08 以前只看「命令行里同时出现 AttachLink 和 watchdog」，
    # 结果把恰好带着这两个词的任何 powershell.exe / wscript.exe 都算了进去（2026-12-07 22:43 误杀了编排者自己的
    # shell，提权包装进程随之中断）。现在：
    #   · .NET 看门狗和启动器：给了 ExpectedDir 时，进程映像完整路径必须精确等于部署目录下的对应 exe；
    #   · 脚本宿主（powershell.exe / wscript.exe）必须在命令行里带着看门狗脚本或启动器的路径：
    #     <部署目录>\watchdog.ps1（启动器的 PowerShell 回退和旧 VBS 启动器都是这样调用它的）、
    #     <部署目录>\watchdog_launcher.vbs（v1.6.3 之前的旧启动器）、scripts\watchdog.ps1（仓库里直接运行）。
    # 2026-12-08 oracle T1：powershell.exe 分支进一步收紧——脚本路径必须紧跟在 -File（含 -f/-fi/-fil 缩写，
    # 大小写不敏感）之后；否则 `powershell -Command "Get-Content '…\watchdog.ps1'"` 这种只是读脚本的同名
    # 进程也会被误杀。wscript.exe 分支保持原判定不变（VBS 只会以参数形式带着启动器路径）。
    if ([string]::IsNullOrEmpty($ProcName)) { return $false }
    $name = [IO.Path]::GetFileName($ProcName).ToLowerInvariant()
    if ($name -eq 'attachlink.watchdoglauncher.exe' -or $name -eq 'attachlink.watchdog.exe') {
        if (-not $ExpectedDir) { return $true }
        if (-not $ExecutablePath) { return $false }
        $dirN = ([string]$ExpectedDir).Trim().Trim('"').TrimEnd('\')
        $leaf = if ($name -eq 'attachlink.watchdoglauncher.exe') { 'AttachLink.WatchdogLauncher.exe' } else { 'AttachLink.Watchdog.exe' }
        try {
            $expFull = [IO.Path]::GetFullPath((Join-Path $dirN $leaf))
            $gotFull = [IO.Path]::GetFullPath($ExecutablePath)
            return ($gotFull -ieq $expFull)
        } catch { return $false }
    }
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

function Get-WatchdogProcessObjects([string]$ExpectedDir = '') {
    # 真正的看门狗进程（规则见 Test-WatchdogCommandLine），并且绝不包含自己、自己的祖先和后代进程。
    # 2026-12-08：整份进程快照只取一次，规则判断和「受保护进程」计算都交给上面两个纯函数。
    $all = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue)
    if ($all.Count -eq 0) { return @() }
    $protected = Get-ProtectedProcessIds -RootPid $PID -Procs $all
    $dirN = $ExpectedDir
    if (-not $dirN) {
        try { if ($script:machineDir) { $dirN = [string]$script:machineDir } } catch {}
    }
    return @($all | Where-Object {
        (Test-WatchdogCommandLine $_.Name $_.CommandLine $_.ExecutablePath $dirN) -and (-not $protected.Contains([int]$_.ProcessId))
    })
}

function Stop-WatchdogProcesses([int]$GraceSeconds = 0) {
    # 优先让任务调度器/进程自然结束；等待有限时间后只强制结束磁盘路径已核验为 AttachLink 部署目录的进程。
    $procs = @(Get-WatchdogProcessObjects)
    if ($procs.Count -eq 0) { return }
    if ($GraceSeconds -gt 0) {
        $deadline = (Get-Date).AddSeconds($GraceSeconds)
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Milliseconds 250
            $procs = @(Get-WatchdogProcessObjects)
            if ($procs.Count -eq 0) { return }
        }
    }
    foreach ($p in $procs) {
        try { Stop-Process -Id $p.ProcessId -Force -ErrorAction Stop } catch {}
    }
}

function Get-Sha256([string]$Path) {
    # .NET 直调哈希（安装器子进程可能加载不了 Utility 模块，Get-FileHash 不可用）
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = [System.IO.File]::OpenRead($Path)
    try { return ([System.BitConverter]::ToString($sha.ComputeHash($fs)) -replace '-', '') } finally { $fs.Close(); $sha.Dispose() }
}

function Test-InstallRequest($Request, [string]$Root, [string]$ExpectedOperation = '', [string]$ExpectedOperationId = '') {
    # 提权请求校验（纯函数）。JSON 不是可信输入：操作白名单、payload 根目录、版本、每个载荷的 SHA-256 都重新核对。
    if ($null -eq $Request) { return @{ Ok = $false; Detail = '请求为空'; Operation = ''; OperationId = '' } }
    $problems = @()
    $op = ''
    $opId = ''
    try { $op = [string]$Request.operation; $opId = [string]$Request.operation_id } catch {}
    if ($op -notin @('InstallMachine', 'UninstallMachine')) { $problems += "未知操作：$op" }
    if ($ExpectedOperation -and ($op -ne $ExpectedOperation)) { $problems += "操作不一致：$op（期望 $ExpectedOperation）" }
    if ($ExpectedOperationId -and ($opId -ne $ExpectedOperationId)) { $problems += '操作 ID 与命令行不一致' }
    if ($opId -notmatch '^[A-Za-z0-9_-]{1,80}$') { $problems += '操作 ID 不合法' }
    try { if ([int]$Request.schema -ne 1) { $problems += "不支持的请求 schema：$($Request.schema)" } } catch { $problems += 'schema 读不到' }
    $reqRoot = ''
    try { $reqRoot = [IO.Path]::GetFullPath([string]$Request.payload_dir).TrimEnd('\') } catch {}
    $rootN = ''
    try { $rootN = [IO.Path]::GetFullPath($Root).TrimEnd('\') } catch {}
    if (-not $reqRoot -or $reqRoot -ine $rootN) { $problems += 'payload_dir 与管理员脚本所在的安装包不一致' }
    if ($op -eq 'InstallMachine') {
        $allow = @('dist\AttachLink.xlam', 'dist\AttachLinkHelp.html', 'scripts\watchdog.ps1',
                   'dist\AttachLink.WatchdogLauncher.exe', 'dist\AttachLink.Watchdog.exe')
        $manifest = @()
        foreach ($f in @($Request.files)) {
            $rel = ''
            try { $rel = [string]$f.path } catch {}
            if ($rel -notin $allow) { $problems += "请求包含不允许的文件：$rel"; continue }
            if ($rel -match '(^|[\\/])\.\.([\\/]|$)' -or [IO.Path]::IsPathRooted($rel)) { $problems += "非法相对路径：$rel"; continue }
            $full = ''
            try { $full = [IO.Path]::GetFullPath((Join-Path $rootN $rel)) } catch { $problems += "文件路径无效：$rel"; continue }
            if (-not $full.StartsWith($rootN + '\', [StringComparison]::OrdinalIgnoreCase)) { $problems += "路径越界：$rel"; continue }
            if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { $problems += "载荷缺失：$rel"; continue }
            $actual = Get-Sha256 $full
            if ($actual -ine ([string]$f.sha256)) { $problems += "载荷哈希不符：$rel" }
            $manifest += $rel
        }
        foreach ($need in $allow) { if ($manifest -notcontains $need) { $problems += "请求缺少必需文件：$need" } }
        try {
            $verFile = Join-Path $rootN 'VERSION.txt'
            if (Test-Path -LiteralPath $verFile) {
                $localVer = (Get-Content -Raw -Encoding UTF8 -LiteralPath $verFile).Trim()
                if ($localVer -ne [string]$Request.package_version) { $problems += "版本不一致：$localVer / $($Request.package_version)" }
            }
        } catch { $problems += '读取 VERSION.txt 失败' }
    }
    return @{ Ok = ($problems.Count -eq 0); Detail = ($problems -join '；'); Operation = $op; OperationId = $opId }
}

function Copy-VerifiedFile([string]$Source, [string]$Dest) {
    Copy-Item -LiteralPath $Source -Destination $Dest -Force -ErrorAction Stop
    $hSrc = Get-Sha256 $Source
    $hDst = Get-Sha256 $Dest
    if ($hSrc -ine $hDst) { throw "复制后哈希不一致：$Dest" }
    return $hDst
}

function Unblock-XlamIfNeeded([string]$Path) {
    # 只对真正带 Zone.Identifier 的 AttachLink.xlam 处理；不再对整个部署目录的无差别 Unblock。
    try {
        $null = Get-Item -LiteralPath $Path -Stream Zone.Identifier -ErrorAction Stop
        Unblock-File -LiteralPath $Path -ErrorAction Stop
        return $true
    } catch { return $false }
}

function Get-TrustLocationSnapshot([string]$Key) {
    $s = @{ Exists = $false; Path = ''; AllowSubFolders = 0; Date = ''; Description = '' }
    if (Test-Path -LiteralPath $Key) {
        $s.Exists = $true
        try { $s.Path = [string](Get-ItemProperty -LiteralPath $Key -Name Path -ErrorAction Stop).Path } catch {}
        try { $s.AllowSubFolders = (Get-ItemProperty -LiteralPath $Key -Name AllowSubFolders -ErrorAction Stop).AllowSubFolders } catch {}
        try { $s.Date = [string](Get-ItemProperty -LiteralPath $Key -Name Date -ErrorAction Stop).Date } catch {}
        try { $s.Description = [string](Get-ItemProperty -LiteralPath $Key -Name Description -ErrorAction Stop).Description } catch {}
    }
    return $s
}

function Restore-TrustLocation([string]$Key, $Snapshot) {
    if ($Snapshot.Exists) {
        New-Item -Path $Key -Force | Out-Null
        Set-ItemProperty -LiteralPath $Key -Name 'Path' -Value ([string]$Snapshot.Path)
        Set-ItemProperty -LiteralPath $Key -Name 'AllowSubFolders' -Value ([int]$Snapshot.AllowSubFolders) -Type DWORD
        Set-ItemProperty -LiteralPath $Key -Name 'Date' -Value ([string]$Snapshot.Date)
        Set-ItemProperty -LiteralPath $Key -Name 'Description' -Value ([string]$Snapshot.Description)
    } else {
        Remove-Item -LiteralPath $Key -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Backup-MachineDirFiles([string]$Dir, [string]$BackupDir) {
    $names = @()
    if (Test-Path -LiteralPath $Dir) {
        New-Item -ItemType Directory -Force -Path $BackupDir | Out-Null
        foreach ($f in @(Get-ChildItem -LiteralPath $Dir -File -ErrorAction Stop)) {
            Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $BackupDir $f.Name) -Force -ErrorAction Stop
            $names += $f.Name
        }
    }
    return $names
}

function Restore-MachineDirFiles([string]$Dir, [string]$BackupDir, [string[]]$OldNames, [bool]$DirExisted) {
    if (-not $DirExisted) {
        Remove-Item -LiteralPath $Dir -Recurse -Force -ErrorAction SilentlyContinue
        return
    }
    New-Item -ItemType Directory -Force -Path $Dir | Out-Null
    foreach ($f in @(Get-ChildItem -LiteralPath $Dir -File -ErrorAction SilentlyContinue)) {
        if ($OldNames -notcontains $f.Name) {
            Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue
        }
    }
    foreach ($n in @($OldNames)) {
        $src = Join-Path $BackupDir $n
        if (Test-Path -LiteralPath $src) {
            Copy-Item -LiteralPath $src -Destination (Join-Path $Dir $n) -Force -ErrorAction Stop
        }
    }
}

function Wait-WatchdogLauncher([string]$ExpectedDir, [int]$TimeoutSeconds = 10) {
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $expected = ''
    try { $expected = [IO.Path]::GetFullPath((Join-Path $ExpectedDir 'AttachLink.WatchdogLauncher.exe')) } catch { $expected = '' }
    while ($true) {
        $hit = $null
        try {
            $hit = @(Get-CimInstance Win32_Process -Filter "Name='AttachLink.WatchdogLauncher.exe'" -ErrorAction SilentlyContinue |
                Where-Object {
                    $_.ExecutablePath -and
                    ([IO.Path]::GetFullPath([string]$_.ExecutablePath) -ieq $expected)
                } | Select-Object -First 1)
        } catch { $hit = @() }
        if ($hit -and $hit.Count -gt 0) { return $hit[0] }
        if ((Get-Date) -ge $deadline) { return $null }
        Start-Sleep -Milliseconds 500
    }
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

    $root = Split-Path -Parent $PSScriptRoot
    $request = $null
    if ($RequestPath) {
        if ($Operation -and ($Operation -notin @('InstallMachine', 'UninstallMachine'))) {
            Write-Host '✗ 不支持的提权操作'
            exit 4
        }
        try {
            $request = Get-Content -Raw -Encoding UTF8 -LiteralPath $RequestPath | ConvertFrom-Json -ErrorAction Stop
        } catch {
            Write-Host ("✗ 提权请求无法读取：" + $_.Exception.Message)
            exit 4
        }
        if (-not $OperationId) { $OperationId = [string]$request.operation_id }
        $script:OpId = $OperationId
        $requestCheck = Test-InstallRequest $request $root $Operation $OperationId
        if (-not $requestCheck.Ok) {
            Write-Host ('✗ 提权请求校验失败：' + $requestCheck.Detail)
            exit 4
        }
        if ($requestCheck.Operation -eq 'UninstallMachine') { $Uninstall = $true } else { $Uninstall = $false }
        $script:RequestedFiles = @($request.files)
        Write-Host ("提权请求校验通过：operation=$($requestCheck.Operation) op_id=$($requestCheck.OperationId)")
    } else {
        if (-not $OperationId) { $OperationId = 'manual-' + (Get-Date -Format 'yyyyMMddHHmmss') + '-' + $PID }
        if ($OperationId -notmatch '^[A-Za-z0-9_-]{1,80}$') {
            Write-Host '✗ OperationId 不合法'
            exit 4
        }
        if ($Operation) {
            $expectUninstall = if ($Operation -eq 'UninstallMachine') { $true } else { $false }
            if ([bool]$Uninstall -ne $expectUninstall) {
                Write-Host '✗ -Operation 与 -Uninstall 不一致'
                exit 4
            }
        }
        $script:OpId = $OperationId
    }
    $script:OpId = $OperationId

    $opName = if ($Uninstall) { 'UninstallMachine' } else { 'InstallMachine' }
    Write-OpLog 'MACHINE_DEPLOY' 'START' @{
        operation = $opName
        request_mode = $(if ($RequestPath) { 'structured' } else { 'manual' })
    }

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
    if (-not $ver) {
        Write-Host '✗ 未检测到已安装的桌面版 Excel。'
        Exit-Operation 1 'no office'
    }
    $tl = "HKLM:\SOFTWARE\Microsoft\Office\$ver\Excel\Security\Trusted Locations\AttachLink"

    if (-not $Uninstall) {
        $script:InstallFailCode = 1
        $stageDir = ''
        $backupDir = ''
        $backupReady = $false
        $snapshot = $null
        $state = ''
        $staged = @()
        $verNote = ''
        $launcherNote = ''
        $helpNote = ''
        $wdNetNote = ''
        $wdEngine = if ($LegacyPowerShell) { 'PowerShell（watchdog.ps1，-LegacyPowerShell）' } else { '.NET（AttachLink.Watchdog.exe）' }

        try {
            Write-OpLog 'VALIDATE' 'START'
            # 提权账户 ≠ 交互登录用户：必须在改动任何文件 / 注册表 / 计划任务之前拦下（exit 12）。
            if (-not $InteractiveUserSid) { $InteractiveUserSid = Get-InteractiveUserSid }
            $elevatedSid = ''
            try { $elevatedSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value } catch {}
            if (-not $InteractiveUserSid) {
                Write-Host '提示：未能探测到当前登录用户的 SID，将按现有行为继续（看门狗任务登记在提权账户名下）。'
            } elseif (-not (Test-SameUserSid $InteractiveUserSid $elevatedSid)) {
                Write-Host '你使用了另一个管理员账户授权。看门狗计划任务只能登记在该管理员名下，'
                Write-Host '当前登录的用户登录时不会启动，鼎信诺环境对当前用户无效。'
                Write-Host '请用当前登录账户的管理员身份重新授权；如果当前账户不是管理员，请联系维护者。'
                $script:InstallFailCode = 12
                throw '使用了另一个管理员账户授权'
            }

            $distXlam = Join-Path $root 'dist\AttachLink.xlam'
            $distHelp = Join-Path $root 'dist\AttachLinkHelp.html'
            $srcWd    = Join-Path $root 'scripts\watchdog.ps1'
            $srcLauncher = Join-Path $root 'dist\AttachLink.WatchdogLauncher.exe'
            $srcNetWd = Join-Path $root 'dist\AttachLink.Watchdog.exe'
            foreach ($f in @($distXlam, $distHelp, $srcWd, $srcLauncher)) {
                if (-not (Test-Path -LiteralPath $f -PathType Leaf)) { throw "未找到 $f 。" }
            }
            if (-not $LegacyPowerShell -and -not (Test-Path -LiteralPath $srcNetWd -PathType Leaf)) {
                throw "未找到 $srcNetWd ，先运行 build\build.ps1。"
            }
            Write-OpLog 'VALIDATE' 'END' @{ result = 'succeeded' }

            # ---- STAGE_FILES：先复制到临时目录并逐个核对哈希，此时还没有动旧部署 ----
            $stageDir = Join-Path $env:TEMP ('AttachLinkStage-' + $OperationId)
            if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue }
            New-Item -ItemType Directory -Force -Path $stageDir | Out-Null
            $items = @(
                @{ Src = $distXlam; Name = 'AttachLink.xlam' },
                @{ Src = $distHelp; Name = 'AttachLinkHelp.html' },
                @{ Src = $srcWd; Name = 'watchdog.ps1' },
                @{ Src = $srcLauncher; Name = 'AttachLink.WatchdogLauncher.exe' }
            )
            if (-not $LegacyPowerShell) { $items += @{ Src = $srcNetWd; Name = 'AttachLink.Watchdog.exe' } }
            Write-OpLog 'STAGE_FILES' 'START' @{ path = $stageDir }
            foreach ($it in $items) {
                $dst = Join-Path $stageDir $it.Name
                $hash = Copy-VerifiedFile $it.Src $dst
                $staged += @{ Name = $it.Name; Source = $it.Src; Stage = $dst; Sha256 = $hash }
            }
            Write-OpLog 'STAGE_FILES' 'END' @{ result = 'succeeded'; count = $staged.Count }

            # ---- SNAPSHOT：记录旧文件、旧任务 XML 和 HKLM 受信任位置，失败时用于回滚 ----
            Write-OpLog 'SNAPSHOT' 'START'
            $oldDirExisted = Test-Path -LiteralPath $machineDir
            $backupDir = Join-Path $env:TEMP ('AttachLinkBackup-' + $OperationId)
            if (Test-Path -LiteralPath $backupDir) { Remove-Item -LiteralPath $backupDir -Recurse -Force -ErrorAction SilentlyContinue }
            $oldNames = @(Backup-MachineDirFiles -Dir $machineDir -BackupDir $backupDir)
            $oldTaskXml = ''
            try {
                if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
                    $oldTaskXml = [string](Export-ScheduledTask -TaskName $taskName -ErrorAction Stop)
                }
            } catch { $oldTaskXml = '' }
            $oldTl = Get-TrustLocationSnapshot $tl
            $snapshot = @{
                OldDirExisted = [bool]$oldDirExisted
                OldNames = @($oldNames)
                OldTaskXml = $oldTaskXml
                Tl = $oldTl
            }
            $backupReady = $true
            Write-OpLog 'SNAPSHOT' 'END' @{ result = 'succeeded'; old_files = @($oldNames).Count }

            # ---- STOP_OLD：先停旧任务与旧看门狗，再替换文件 ----
            Write-OpLog 'STOP_OLD' 'START'
            Disable-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue | Out-Null
            Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
            Stop-WatchdogProcesses -GraceSeconds 5
            Remove-LegacyShim
            Write-OpLog 'STOP_OLD' 'END' @{ result = 'succeeded' }

            # ---- COMMIT_FILES：从已核验的暂存目录提交 ----
            Write-OpLog 'COMMIT_FILES' 'START'
            New-Item -ItemType Directory -Force -Path $machineDir | Out-Null
            foreach ($it in $staged) {
                $dest = Join-Path $machineDir $it.Name
                Copy-Item -LiteralPath $it.Stage -Destination $dest -Force -ErrorAction Stop
                $hash = Get-Sha256 $dest
                if ($hash -ine $it.Sha256) { throw "部署后的文件哈希不一致：$($it.Name)" }
            }
            if ($LegacyPowerShell) {
                Remove-Item -LiteralPath (Join-Path $machineDir 'AttachLink.Watchdog.exe') -Force -ErrorAction SilentlyContinue
            }
            Remove-Item -LiteralPath (Join-Path $machineDir 'watchdog_launcher.vbs') -Force -ErrorAction SilentlyContinue
            if (Unblock-XlamIfNeeded (Join-Path $machineDir 'AttachLink.xlam')) {
                Write-OpLog 'COMMIT_FILES' 'UNBLOCK' @{ file = 'AttachLink.xlam'; result = 'zone-identifier-removed' }
            }
            Write-OpLog 'COMMIT_FILES' 'END' @{ result = 'succeeded' }

            # ---- 看门狗父进程过滤配置（可选；保留既有 watchdog.conf）----
            $confPath = Join-Path $machineDir 'watchdog.conf'
            if ($WatchdogParentFilter) {
                "ParentAllowlist=$WatchdogParentFilter" | Set-Content -Path $confPath -Encoding ASCII
                Write-Host "看门狗父进程白名单已写入：$WatchdogParentFilter（仅附着这些进程拉起的 Excel；清空删除 watchdog.conf 即恢复不过滤）"
            } elseif ($ClearWatchdogParentFilter) {
                Remove-Item $confPath -Force -ErrorAction SilentlyContinue
                Write-Host '已删除看门狗父进程白名单配置（watchdog.conf），恢复默认不过滤。'
            } else {
                $healedMsg = Repair-WatchdogParentFilter $confPath
                if ($healedMsg) { Write-Host $healedMsg }
            }

            # ---- CONFIGURE：HKLM 受信任位置（仅该目录本身；AllowSubFolders=0）----
            Write-OpLog 'CONFIGURE' 'START'
            New-Item -Path $tl -Force | Out-Null
            Set-ItemProperty -Path $tl -Name 'Path' -Value "$machineDir\"
            Set-ItemProperty -Path $tl -Name 'AllowSubFolders' -Value 0 -Type DWORD
            Set-ItemProperty -Path $tl -Name 'Date' -Value (Get-Date -Format 'MM/dd/yyyy')
            Set-ItemProperty -Path $tl -Name 'Description' -Value 'AttachLink watchdog deployment (machine)'
            Write-OpLog 'CONFIGURE' 'END' @{ result = 'succeeded'; key = $tl }

            # ---- REGISTER_TASK：最高权限常驻看门狗（直接以无窗口启动器为动作）----
            Write-OpLog 'REGISTER_TASK' 'START'
            $action    = New-ScheduledTaskAction -Execute (Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe')
            $triggerLogon  = New-ScheduledTaskTrigger -AtLogOn -User $user
            $triggerRepeat = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Days 3650)
            $triggerRepeat.Repetition.StopAtDurationEnd = $false
            $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
            $settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Seconds 0) `
                -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
                -MultipleInstances IgnoreNew -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
            $launcherPath = Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe'
            $reg = Register-WatchdogTask -TaskName $taskName -Action $action -Triggers @($triggerLogon, $triggerRepeat) -Principal $principal -Settings $settings -ExpectedExe $launcherPath
            if (-not $reg.Ok) {
                Write-Host ''
                Write-Host '✗ 计划任务没能登记成预期的样子——鼎信诺环境部署失败（现在没有看门狗在运行，鼎信诺里不会出现功能区「AttachLink」选项卡）。'
                Write-Host ('  核对结果：' + $reg.Detail)
                if ($reg.Errors.Count) { Write-Host ('  系统返回：' + (($reg.Errors | Select-Object -Unique) -join '；')) }
                Write-Host '  多半是安全软件（如 360）拦截了对计划任务的修改或创建。处置：把本安装器和 C:\Program Files\AttachLink'
                Write-Host '  加入安全软件的信任区（或先暂时退出安全软件），然后重新「一键安装」；仍不行请把日志发给维护者。'
                $script:InstallFailCode = 13
                throw '计划任务登记后回读不符合预期'
            }
            Write-OpLog 'REGISTER_TASK' 'END' @{ result = 'succeeded'; recreated = [bool]$reg.AttemptedRecreate }
            Write-Host '  计划任务登记后核对一致（启动器位于部署目录、不带参数、最高权限、登录触发 + 每 5 分钟重复、未被禁用）。'
            if ($reg.AttemptedRecreate) { Write-Host '  既有任务更新不了，已删除同名旧任务后重新登记。' }
            try { Write-Host ("  任务登记账户 : " + [string](Get-ScheduledTask -TaskName $taskName).Principal.UserId) } catch {}
            try {
                $nextRun = [string](Get-ScheduledTaskInfo -TaskName $taskName).NextRunTime
                if ($nextRun) { Write-Host ("  下次重复触发 : " + $nextRun + "（时间触发器，每 5 分钟）") }
                else { Write-Host '  下次重复触发 : （空）——重复兜底没有排上，请运行健康检查' }
            } catch {}

            # ---- START：立即启动并核验启动器进程 ----
            Write-OpLog 'START' 'START'
            try { Start-ScheduledTask -TaskName $taskName -ErrorAction Stop }
            catch {
                $script:InstallFailCode = 14
                throw ("启动计划任务失败：" + $_.Exception.Message)
            }
            $launcherProc = Wait-WatchdogLauncher -ExpectedDir $machineDir -TimeoutSeconds 10
            if (-not $launcherProc) {
                $script:InstallFailCode = 14
                throw '计划任务已登记，但 AttachLink.WatchdogLauncher.exe 没有运行'
            }
            $state = [string](Get-ScheduledTask -TaskName $taskName -ErrorAction Stop).State
            Write-OpLog 'START' 'END' @{ result = 'succeeded'; pid = $launcherProc.ProcessId; path = [string]$launcherProc.ExecutablePath; task_state = $state }

            # ---- VERIFY：部署文件哈希 + 任务配置回读 + 启动器进程 ----
            Write-OpLog 'VERIFY' 'START'
            foreach ($it in $staged) {
                $hash = Get-Sha256 (Join-Path $machineDir $it.Name)
                if ($hash -ine $it.Sha256) { throw "部署文件核验失败：$($it.Name)" }
            }
            $taskObj = @(Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue)
            $vTask = Test-DeployedTaskConfig $taskObj $launcherPath
            if (-not $vTask.Ok) {
                $script:InstallFailCode = 13
                throw ("计划任务配置核验失败：" + $vTask.Detail)
            }
            $hDist = Get-Sha256 $distXlam
            $hDest = Get-Sha256 (Join-Path $machineDir 'AttachLink.xlam')
            $verNote = if ($hDist -eq $hDest) { "与 dist 一致（SHA-256 前16位 $($hDist.Substring(0,16))）" } else { '警告：与 dist 不一致！升级时请务必重跑本脚本同步机器级副本' }
            $hLDist = Get-Sha256 $srcLauncher
            $hLDest = Get-Sha256 (Join-Path $machineDir 'AttachLink.WatchdogLauncher.exe')
            $launcherNote = if ($hLDist -eq $hLDest) { "与 dist 一致（SHA-256 前16位 $($hLDist.Substring(0,16))）" } else { '警告：与 dist 不一致！' }
            $hHelpDist = Get-Sha256 $distHelp
            $hHelpDest = Get-Sha256 (Join-Path $machineDir 'AttachLinkHelp.html')
            $helpNote = if ($hHelpDist -eq $hHelpDest) { "与 dist 一致（SHA-256 前16位 $($hHelpDist.Substring(0,16))）" } else { '警告：与 dist 不一致！' }
            if (-not $LegacyPowerShell) {
                $hWDist = Get-Sha256 $srcNetWd
                $hWDest = Get-Sha256 (Join-Path $machineDir 'AttachLink.Watchdog.exe')
                $wdNetNote = if ($hWDist -eq $hWDest) { "与 dist 一致（SHA-256 前16位 $($hWDist.Substring(0,16))）" } else { '警告：与 dist 不一致！' }
            }
            Write-OpLog 'VERIFY' 'END' @{ result = 'succeeded'; task_state = $state; launcher_pid = $launcherProc.ProcessId; watchdog_engine = $wdEngine }
        }
        catch {
            $err = $_
            $code = if ($script:InstallFailCode) { [int]$script:InstallFailCode } else { 1 }
            Write-Host ('✗ 机器级部署失败：' + $err.Exception.Message)
            $rolledBack = $false
            if ($backupReady -and $snapshot) {
                Write-OpLog 'ROLLBACK' 'START' @{ reason = [string]$err.Exception.Message }
                try {
                    try { Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue } catch {}
                    try { Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue } catch {}
                    Stop-WatchdogProcesses -GraceSeconds 3
                    Remove-LegacyShim
                    Restore-MachineDirFiles -Dir $machineDir -BackupDir $backupDir -OldNames $snapshot.OldNames -DirExisted $snapshot.OldDirExisted
                    Restore-TrustLocation -Key $tl -Snapshot $snapshot.Tl
                    if ($snapshot.OldTaskXml) {
                        Register-ScheduledTask -TaskName $taskName -Xml $snapshot.OldTaskXml -Force -ErrorAction Stop | Out-Null
                        try { Start-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue } catch {}
                    }
                    $rolledBack = $true
                } catch {
                    Write-Host ('⚠ 回滚未完全成功：' + $_.Exception.Message)
                }
                Write-OpLog 'ROLLBACK' 'END' @{ result = $(if ($rolledBack) { 'succeeded' } else { 'failed' }) }
            }
            if ($stageDir -and (Test-Path -LiteralPath $stageDir)) { Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue }
            if ($rolledBack -and $backupDir -and (Test-Path -LiteralPath $backupDir)) { Remove-Item -LiteralPath $backupDir -Recurse -Force -ErrorAction SilentlyContinue }
            if (-not $rolledBack -and $backupReady) { Write-Host ("回滚备份保留在：" + $backupDir) }
            Exit-Operation $code 'failed'
        }

        if ($stageDir -and (Test-Path -LiteralPath $stageDir)) { Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue }
        if ($backupDir -and (Test-Path -LiteralPath $backupDir)) { Remove-Item -LiteralPath $backupDir -Recurse -Force -ErrorAction SilentlyContinue }
        Write-Host '机器级看门狗部署完成。'
        Write-Host ("  部署目录 : $machineDir")
        Write-Host ("  受信任位置(HKLM) : $tl")
        Write-Host ("  计划任务 : $taskName（登录自启 + 每 5 分钟重复兜底，最高权限，当前任务状态: $state）")
        if ("$state" -eq 'Running') { Write-Host '             看门狗运行期间任务状态应为 Running（启动器是任务的直接动作）' } else { Write-Host '             注意：任务当前不是 Running，看门狗可能没有在运行，请运行健康检查' }
        Write-Host ("  xlam 版本核对 : $verNote")
        Write-Host ("  启动器核对 : $launcherNote")
        Write-Host ("  帮助手册核对 : $helpNote")
        Write-Host ("  看门狗引擎 : $wdEngine")
        if ($wdNetNote) { Write-Host ("  .NET 看门狗核对 : $wdNetNote") }
        Write-Host '验证：%TEMP%\AttachLinkWatchdog.log 应出现「看门狗启动」且无异常。'
        Write-Host '完全退出并重新打开鼎信诺后生效：打开底稿约 2~4 秒后功能区「AttachLink」选项卡出现（排在标签行最后）。'
        Exit-Operation 0 'deployed'
    }
    else {
        # ---- 卸载：停任务 → 删任务 → 杀进程 → 清注册表（全版本）→ 删目录 → 按事实核验 ----
        Write-OpLog 'UNINSTALL' 'START'
        Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
        Stop-WatchdogProcesses -GraceSeconds 5
        Remove-LegacyShim
        foreach ($v in $officeVersions) {
            Remove-Item "HKLM:\SOFTWARE\Microsoft\Office\$v\Excel\Security\Trusted Locations\AttachLink" -Recurse -Force -ErrorAction SilentlyContinue
        }
        Remove-Item $machineDir -Recurse -Force -ErrorAction SilentlyContinue

        $residue = @(Get-MachineUninstallResidue -Task $taskName -Dir $machineDir)
        Write-OpLog 'UNINSTALL' 'END' @{ result = $(if ($residue.Count -gt 0) { 'failed' } else { 'succeeded' }); residue = $residue.Count }
        if ($residue.Count -gt 0) {
            Write-Host '⚠ 机器级卸载未完全成功，以下项目未能清除：'
            foreach ($r in $residue) { Write-Host ('  - ' + $r) }
            Write-Host '请关闭全部 Excel 后重新运行本脚本 -Uninstall；仍失败则按上方清单手动处理。'
            Exit-Operation 8 'residue'
        }
        Write-Host '机器级看门狗卸载完成（计划任务 / 部署目录 / HKLM 信任位置 / 看门狗进程均已核验清除；用户级安装不受影响，如需一并卸载请运行 install.ps1 -Uninstall）。'
        Exit-Operation 0 'uninstalled'
    }
}
