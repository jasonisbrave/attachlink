<#
    AttachLink 测试记录工具（v1.7.0 测试包配套）

    作用：把测试期间发生的事自动记下来，打包发回维护者。只读——不改注册表、不改任何设置、不向 Excel 发送任何消息。

    怎么用：测试版安装器在「一键安装」结束后会自动开始记录，并把本脚本和两个 cmd 放到桌面的 AttachLink_test 文件夹：
        重新开始记录.cmd       记录自动停止（最长 12 小时）之后、还想继续记时双击
        停止记录并打包.cmd     停止记录并打包（记录 + 看门狗日志 + 安装器日志 + 健康检查 + 本机环境信息 → 一个 zip）
    安装包根目录的 Stop-and-Pack.cmd 作用相同，它按 %LOCALAPPDATA%\AttachLink\testkit-dir.txt 找到这里的脚本。

    产物放在本文件夹下的 test-records 子文件夹；本文件夹不可写时改放桌面的 AttachLink_test。
    记录格式与维护者的观察程序相同（monitor-yyyyMMdd-HHmmss.log），可直接用 scripts\research\stall-report.ps1 分析。
    2.0：功能区点击不度量。AttachLink 的功能已改从 Excel 顶部功能区进入（单元格右键菜单取消）；功能区按钮点击没有可靠的
         通用信号，记录工具不去猜。摘要只汇总真实记录到的 AttachLink 对话框（出现时间、标题、正文）和 Re-Filing 的进程 / 窗口 / 对话框。

    模式：Start（启动后台记录；已在运行则不重复启动）、Run（后台循环，不用手工调用）、
          Stop（停止并打包；带 -NoPack 时只停不打包，卸载时用）、Status（查询）。
#>
param(
    [ValidateSet('Start', 'Run', 'Stop', 'Status')][string]$Mode = 'Start',
    [int]$MaxHours = 12,
    [int]$MaxLogMB = 100,
    [switch]$NoPack
)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$script:kitName = 'AttachLinkTestRecorder.ps1'
# 2.0：单元格右键菜单已取消，功能从顶部功能区进入；功能区按钮点击没有可靠的通用信号，不度量（不轮询窗口标题）。
# 摘要里按下面的标题前缀认出 AttachLink 的对话框（提示框标题以 AttachLink 开头；文件对话框是「选择要…」「第一步：选择要引用的底稿文件」）。
$script:attachLinkDialogTitles = @('AttachLink*', '选择要插入的附件*', '选择要引用的文件夹*', '选择要引用的工作簿*', '第一步：选择要引用的底稿文件*')
$script:redactCls = @('EXCEL7', 'XLMAIN', 'KPromeMainWindow', 'OpusApp')   # 这些窗口的标题是底稿名，只记长度

# ---------- 存放位置：脚本所在文件夹优先，不可写时退到桌面 ----------
function Get-RecordsDir {
    $roots = @($PSScriptRoot, (Join-Path $env:USERPROFILE 'Desktop\AttachLink_test'))
    foreach ($r in $roots) {
        if (-not $r) { continue }
        try {
            if (-not (Test-Path -LiteralPath $r)) { New-Item -ItemType Directory -Path $r -Force | Out-Null }
        } catch { continue }
        $sub = Join-Path $r 'test-records'
        try {
            if (-not (Test-Path -LiteralPath $sub)) { New-Item -ItemType Directory -Path $sub -Force | Out-Null }
            $probe = Join-Path $sub ('.probe-' + $PID + '.tmp')
            [IO.File]::WriteAllText($probe, 'ok')
            Remove-Item -LiteralPath $probe -Force
            $script:outRoot = $r
            return $sub
        } catch { }
    }
    $script:outRoot = $env:TEMP
    return $env:TEMP
}
$recordsDir = Get-RecordsDir
$stateFile = Join-Path $recordsDir 'recorder.state'
$stopFlag = Join-Path $recordsDir 'stop.flag'

function Get-RecorderProcess {
    # 正在运行的记录进程：按状态文件里的 pid 找，并核对命令行确实是本脚本的 Run 模式（pid 会被别的进程复用）
    if (-not (Test-Path -LiteralPath $stateFile)) { return $null }
    $pid0 = 0
    try { $pid0 = [int](([string](Get-Content -LiteralPath $stateFile | Select-Object -First 1)) -replace '^\s*pid\s*=\s*', '') } catch { return $null }
    if ($pid0 -le 0) { return $null }
    $p = Get-CimInstance Win32_Process -Filter "ProcessId=$pid0" -ErrorAction SilentlyContinue
    if (-not $p -or -not $p.CommandLine) { return $null }
    if ($p.CommandLine -like ('*' + $script:kitName + '*') -and $p.CommandLine -like '*-Mode*Run*') { return $p }
    return $null
}

if ($Mode -eq 'Status') {
    $p = Get-RecorderProcess
    if ($p) { Write-Output ('RUNNING pid=' + $p.ProcessId) } else { Write-Output 'STOPPED' }
    exit 0
}

if ($Mode -eq 'Start') {
    # 结尾输出 ASCII 标记行（RECORDER_STARTED / RECORDER_FAILED），安装器据此判断，不依赖控制台编码
    $p = Get-RecorderProcess
    Write-Host ''
    if ($p) {
        Write-Host ('已经在记录了（后台进程 pid=' + $p.ProcessId + '），不用重复启动。')
        Write-Host ('记录位置：' + $recordsDir)
        Write-Output 'RECORDER_STARTED'
        exit 0
    }
    Remove-Item -LiteralPath $stopFlag -Force -ErrorAction SilentlyContinue
    $argLine = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $PSCommandPath + '" -Mode Run -MaxHours ' + $MaxHours + ' -MaxLogMB ' + $MaxLogMB
    try { Start-Process -FilePath 'powershell.exe' -ArgumentList $argLine -WindowStyle Hidden | Out-Null }
    catch { Write-Host ('启动失败：' + $_.Exception.Message); Write-Output 'RECORDER_FAILED'; exit 1 }
    Start-Sleep -Seconds 2
    if (-not (Get-RecorderProcess)) { Write-Host '启动失败：后台进程没有起来。请把这条消息告诉维护者。'; Write-Output 'RECORDER_FAILED'; exit 1 }
    Write-Host '已开始记录。现在可以正常使用 Excel / 鼎信诺了，不用管这个工具。'
    Write-Host ('记录位置：' + $recordsDir)
    Write-Host ('最长记录 ' + $MaxHours + ' 小时，到时自动停止。测完请双击「停止记录并打包.cmd」。')
    Write-Host ''
    Write-Output 'RECORDER_STARTED'
    exit 0
}

# ---------- Run：后台记录循环 ----------
if ($Mode -eq 'Run') {
    Remove-Item -LiteralPath $stopFlag -Force -ErrorAction SilentlyContinue
    $log = Join-Path $recordsDir ('monitor-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + '.log')
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    function Write-RecLog([string]$s) { [IO.File]::AppendAllText($log, $s + "`r`n", $utf8) }
    function Get-RecTs([datetime]$d) { return $d.ToString('MM-dd HH:mm:ss') }
    function Get-RecDesc($w) {
        $t = $w.Title -replace "[\r\n\t]", ' '
        if ($script:redactCls -contains $w.Cls) { $t = '(len ' + $t.Length + ')' }
        elseif ($t.Length -gt 60) { $t = $t.Substring(0, 60) }
        return ('pid={0} hwnd={1} cls={2} title={3}' -f [int]$w.Pid, $w.H, $w.Cls, $t)
    }
    # Re-Filing 进程的命令行摘要（脱敏：只留 exe 文件名；有文件夹参数时只留最后一级目录名）
    function Get-RfCmd([int]$procId) {
        try {
            $ci = Get-CimInstance Win32_Process -Filter "ProcessId=$procId" -ErrorAction Stop
            if (-not $ci -or -not $ci.CommandLine) { return 'cmd=?' }
            $cl = ([string]$ci.CommandLine).Trim()
            if ($cl.Length -eq 0) { return 'cmd=?' }
            $exe = ''; $rest = ''
            if ($cl.StartsWith('"')) {
                $end = $cl.IndexOf('"', 1)
                if ($end -lt 0) { return 'cmd=?' }
                $exe = [IO.Path]::GetFileName($cl.Substring(1, $end - 1)); $rest = $cl.Substring($end + 1)
            } else {
                $sp = $cl.IndexOf(' ')
                if ($sp -lt 0) { $exe = [IO.Path]::GetFileName($cl) } else { $exe = [IO.Path]::GetFileName($cl.Substring(0, $sp)); $rest = $cl.Substring($sp) }
            }
            if ($exe.Length -eq 0) { return 'cmd=?' }
            foreach ($m in [regex]::Matches($rest, '"([^"]*)"|(\S+)')) {
                $u = $(if ($m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Groups[2].Value })
                if ($u -match '^([A-Za-z]:|\\\\)[\\/]') {
                    $segs = @($u -split '[\\/]+' | Where-Object { $_.Length -gt 0 })
                    $last = $(if ($segs.Count -gt 0) { $segs[$segs.Count - 1] } else { '?' })
                    return ('cmd="' + $exe + '" folder=Y lastdir="' + $last + '"')
                }
            }
            return ('cmd="' + $exe + '"')
        } catch { return 'cmd=?' }
    }
    # 正文脱敏：形似路径的片段（盘符绝对路径 / UNC）只保留最后一级；截断 100 字符
    function Limit-RfText([string]$s) {
        $t = $s -replace '[\r\n\t]', ' '
        $t = [regex]::Replace($t, '\\\\[^\s「」『』"“”，。]+', { param($m) '…\' + ((($m.Value -split '[\\/]') | Where-Object { $_.Length -gt 0 })[-1]) })
        $t = [regex]::Replace($t, '[A-Za-z]:\\[^\s「」『』"“”，。]+', { param($m) '…\' + ((($m.Value -split '[\\/]') | Where-Object { $_.Length -gt 0 })[-1]) })
        if ($t.Length -gt 100) { $t = $t.Substring(0, 100) }
        return $t
    }
    Write-RecLog ((Get-RecTs (Get-Date)) + ' START pid=' + $PID + ' computer=' + $env:COMPUTERNAME + ' maxHours=' + $MaxHours)
    [IO.File]::WriteAllText($stateFile, ('pid=' + $PID + "`r`nlog=" + $log + "`r`nstarted=" + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + "`r`n"), $utf8)
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class RecWin
{
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsHungAppWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);

    public struct W { public long H; public uint Pid; public uint Tid; public string Cls; public string Title; public bool Vis; }

    public static List<W> Top(uint[] pids)
    {
        HashSet<uint> set = new HashSet<uint>(pids);
        List<W> list = new List<W>();
        EnumProc cb = delegate(IntPtr h, IntPtr l)
        {
            uint pid; GetWindowThreadProcessId(h, out pid);
            if (!set.Contains(pid)) return true;
            StringBuilder c = new StringBuilder(128); GetClassName(h, c, c.Capacity);
            StringBuilder t = new StringBuilder(96); GetWindowText(h, t, t.Capacity);
            W w = new W();
            w.H = h.ToInt64();
            w.Pid = pid;
            uint unused; w.Tid = GetWindowThreadProcessId(h, out unused);
            w.Cls = c.ToString();
            w.Title = t.ToString();
            w.Vis = IsWindowVisible(h);
            list.Add(w);
            return true;
        };
        EnumWindows(cb, IntPtr.Zero);
        return list;
    }

    public static bool Hung(long h) { return IsHungAppWindow(new IntPtr(h)); }

    // 对话框正文：取 #32770 里所有 Static 子控件的文本，拼接并把换行压成空格
    public static string DialogText(long h)
    {
        StringBuilder sb = new StringBuilder();
        EnumProc cb = delegate(IntPtr ch, IntPtr l)
        {
            StringBuilder c = new StringBuilder(64); GetClassName(ch, c, c.Capacity);
            if (c.ToString() == "Static")
            {
                StringBuilder t = new StringBuilder(512); GetWindowText(ch, t, t.Capacity);
                if (t.Length > 0) { if (sb.Length > 0) sb.Append(' '); sb.Append(t.ToString()); }
            }
            return true;
        };
        EnumChildWindows(new IntPtr(h), cb, IntPtr.Zero);
        return sb.ToString().Replace("\r", " ").Replace("\n", " ");
    }
}
'@
    $tracked = @('EXCEL', 'et', 'wps', 'Re-Filing*')   # 表格类进程；wps.exe 的后台进程很多，只记它们的窗口；Re-Filing* 是第三方归档工具（PyInstaller onefile，父子同名）
    $procLines = @('EXCEL', 'et')            # 这两类进程记出现 / 消失；Re-Filing* 的出现 / 消失单独记（PROC+ 带 cmd 摘要）
    $popupCls = @('Net UI Tool Window', '#32768', '#32770', 'Qt5QWindowPopupSaveBits', 'KMenuPopupWidget', 'NUIDialog')
    $procs = @{}; $wins = @{}
    $deadline = (Get-Date).AddHours($MaxHours)
    $lastBeat = Get-Date; $tick = 0; $why = '到时自动停止'
    while ((Get-Date) -lt $deadline) {
        if (Test-Path -LiteralPath $stopFlag) { $why = '收到停止请求'; break }
        $t0 = Get-Date
        try {
            $ps = @(Get-Process -Name $tracked -ErrorAction SilentlyContinue)
            $now = @{}; $nowCpu = @{}
            foreach ($p in $ps) {
                $cpu = 0.0; try { $cpu = $p.TotalProcessorTime.TotalMilliseconds } catch {}
                $now[$p.Id] = $p; $nowCpu[$p.Id] = $cpu
            }
            foreach ($p in $ps) {
                if (-not $procs.ContainsKey($p.Id)) {
                    if ($procLines -contains $p.ProcessName) {
                        $st = ''; try { $st = $p.StartTime.ToString('HH:mm:ss') } catch {}
                        Write-RecLog ((Get-RecTs $t0) + ' PROC+ pid=' + $p.Id + ' start=' + $st + ' name=' + $p.ProcessName)
                    } elseif ($p.ProcessName -like 'Re-Filing*') {
                        $st = ''; try { $st = $p.StartTime.ToString('HH:mm:ss') } catch {}
                        Write-RecLog ((Get-RecTs $t0) + ' PROC+ pid=' + $p.Id + ' start=' + $st + ' name=' + $p.ProcessName + ' ' + (Get-RfCmd $p.Id))
                    }
                    $procs[$p.Id] = @{ Start = $t0; Cpu = $nowCpu[$p.Id]; Name = $p.ProcessName }
                }
            }
            foreach ($id0 in @($procs.Keys)) {
                if (-not $now.ContainsKey($id0)) {
                    if ($procLines -contains $procs[$id0].Name) {
                        Write-RecLog ((Get-RecTs $t0) + ' PROC- pid=' + $id0 + ' age=' + [int]($t0 - $procs[$id0].Start).TotalSeconds + 's')
                    } elseif ($procs[$id0].Name -like 'Re-Filing*') {
                        Write-RecLog ((Get-RecTs $t0) + ' PROC- pid=' + $id0 + ' name=' + $procs[$id0].Name + ' age=' + [int]($t0 - $procs[$id0].Start).TotalSeconds + 's')
                    }
                    $procs.Remove($id0)
                }
            }

            # 顶层窗口：只记「有标题的」和「菜单 / 对话框类的」，避免把看不见的辅助窗口都记下来
            $pidSet = [uint32[]](@($ps | ForEach-Object { [uint32]$_.Id }))
            $top = @()
            if ($pidSet.Length -gt 0) { $top = [RecWin]::Top($pidSet) }
            $seen = @{}; $mainH = @{}; $mainT = @{}; $visCount = @{}
            foreach ($w in $top) {
                $key = [long]$w.H
                $seen[$key] = $true
                $wpid = [int]$w.Pid
                $interesting = ($w.Title.Length -gt 0) -or ($popupCls -contains $w.Cls)
                if ($w.Vis) { $visCount[$wpid] = 1 + [int]$visCount[$wpid] }
                if ($w.Vis -and -not $mainH.ContainsKey($wpid) -and ($w.Cls -eq 'XLMAIN' -or $w.Title.Length -gt 0)) { $mainH[$wpid] = $key; $mainT[$wpid] = $w.Tid }
                if ($wins.ContainsKey($key)) {
                    $e = $wins[$key]
                    if ($w.Vis -ne $e.Vis) {
                        if ($w.Vis -and $interesting) {
                            $d = Get-RecDesc $w
                            Write-RecLog ((Get-RecTs $t0) + ' WIN~ vis=1 ' + $d)
                            if ($w.Cls -eq '#32770') { Write-RecLog ((Get-RecTs $t0) + ' DLGTEXT pid=' + [int]$w.Pid + ' hwnd=' + [long]$w.H + ' text=' + (Limit-RfText ([RecWin]::DialogText($w.H)))) }
                            $e.Logged = $true; $e.Descr = $d
                        } elseif (-not $w.Vis -and $e.Logged) {
                            Write-RecLog ((Get-RecTs $t0) + ' WIN~ vis=0 ' + (Get-RecDesc $w))
                        }
                        $e.Vis = $w.Vis
                    }
                } elseif ($w.Vis -and $interesting) {
                    $d = Get-RecDesc $w
                    Write-RecLog ((Get-RecTs $t0) + ' WIN+ vis=1 ' + $d)
                    if ($w.Cls -eq '#32770') { Write-RecLog ((Get-RecTs $t0) + ' DLGTEXT pid=' + [int]$w.Pid + ' hwnd=' + [long]$w.H + ' text=' + (Limit-RfText ([RecWin]::DialogText($w.H)))) }
                    $wins[$key] = @{ Vis = $true; Logged = $true; Descr = $d }
                } else {
                    $wins[$key] = @{ Vis = [bool]$w.Vis; Logged = $false; Descr = '' }
                }
            }
            foreach ($key in @($wins.Keys)) {
                if (-not $seen.ContainsKey($key)) {
                    if ($wins[$key].Logged) { Write-RecLog ((Get-RecTs $t0) + ' WIN- ' + $wins[$key].Descr) }
                    $wins.Remove($key)
                }
            }

            foreach ($p in $ps) {
                $id = $p.Id
                if (-not $procs.ContainsKey($id)) { continue }
                $pr = $procs[$id]
                if ($pr.Name -like 'Re-Filing*') { continue }   # Re-Filing 只记出现 / 消失和窗口，不逐秒记状态行
                $cpuDelta = '+' + [int]($nowCpu[$id] - $pr.Cpu) + 'ms'
                $pr.Cpu = $nowCpu[$id]
                if (-not $mainH.ContainsKey($id)) { continue }      # 没有可见主窗口的进程不逐秒记
                $mt = '?/?'; $hung = '-'
                try {
                    foreach ($t in $p.Threads) { if ($t.Id -eq $mainT[$id]) { $st = $t.ThreadState.ToString(); $wr = '-'; if ($st -eq 'Wait') { try { $wr = $t.WaitReason.ToString() } catch {} }; $mt = $st + '/' + $wr; break } }
                } catch { $mt = 'err' }
                try { if ([RecWin]::Hung($mainH[$id])) { $hung = 1 } else { $hung = 0 } } catch {}
                $vc = 0; if ($visCount.ContainsKey($id)) { $vc = $visCount[$id] }
                Write-RecLog ((Get-RecTs $t0) + ' S pid=' + $id + ' name=' + $pr.Name + ' cpu=' + $cpuDelta + ' main=' + $mt + ' hung=' + $hung + ' vis=' + $vc)
            }
            if ($ps.Count -eq 0 -and (($t0 - $lastBeat).TotalSeconds -ge 60)) { Write-RecLog ((Get-RecTs $t0) + ' H alive'); $lastBeat = $t0 }
        } catch {
            Write-RecLog ((Get-RecTs $t0) + ' ERR ' + $_.Exception.Message)
        }
        $tick++
        if (($tick % 120) -eq 0) {
            try { if ((Get-Item -LiteralPath $log).Length -gt ($MaxLogMB * 1MB)) { $why = '记录超过 ' + $MaxLogMB + ' MB'; break } } catch {}
        }
        $spent = [int]((Get-Date) - $t0).TotalMilliseconds
        Start-Sleep -Milliseconds ([Math]::Max(50, 1000 - $spent))
    }
    Write-RecLog ((Get-RecTs (Get-Date)) + ' END ' + $why)
    Remove-Item -LiteralPath $stopFlag -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $stateFile -Force -ErrorAction SilentlyContinue
    exit 0
}

# ---------- Stop：停止记录，收集并打包 ----------
function Get-Sha256([string]$path) {
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        $h = $sha.ComputeHash([IO.File]::ReadAllBytes($path)); $sha.Dispose()
        return ([BitConverter]::ToString($h) -replace '-', '')
    } catch { return '读不到（可能正被占用）' }
}
function Get-RegValue([string]$path, [string]$name) {
    try { return (Get-ItemProperty -Path $path -Name $name -ErrorAction Stop).$name } catch { return $null }
}
function Write-EnvInfo([string]$file) {
    $out = New-Object System.Collections.ArrayList
    $u8 = New-Object System.Text.UTF8Encoding($true)
    [void]$out.Add('AttachLink 测试环境信息  生成时间 ' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))
    [void]$out.Add('')
    [void]$out.Add('== 电脑 ==')
    [void]$out.Add('计算机名：' + $env:COMPUTERNAME + '    用户：' + $env:USERNAME)
    try { $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop; [void]$out.Add('系统：' + $os.Caption + '  版本 ' + $os.Version + '  内部版本 ' + $os.BuildNumber + '  ' + $os.OSArchitecture); [void]$out.Add('上次启动：' + $os.LastBootUpTime.ToString('yyyy-MM-dd HH:mm:ss')) } catch { [void]$out.Add('系统：读不到（' + $_.Exception.Message + '）') }
    [void]$out.Add('')
    [void]$out.Add('== .NET Framework（v1.7.0 的看门狗需要 4.8 或更高）==')
    $rel = Get-RegValue 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' 'Release'
    if ($null -eq $rel) { [void]$out.Add('.NET Framework 4.x：没有安装（没有 v4\Full Release 值）') }
    else {
        $ver = '4.6 或更低'
        if ([int]$rel -ge 533320) { $ver = '4.8.1' } elseif ([int]$rel -ge 528040) { $ver = '4.8' } elseif ([int]$rel -ge 461808) { $ver = '4.7.2' } elseif ([int]$rel -ge 460798) { $ver = '4.7.1' } elseif ([int]$rel -ge 394802) { $ver = '4.6.2' }
        [void]$out.Add('.NET Framework 4.x：' + $ver + '（Release ' + $rel + '）' + $(if ([int]$rel -lt 528040) { '   ⚠ 低于 4.8，.NET 看门狗跑不起来' } else { '' }))
    }
    [void]$out.Add('')
    [void]$out.Add('== Excel 与 WPS ==')
    $c2r = Get-RegValue 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' 'VersionToReport'
    if ($c2r) { [void]$out.Add('Microsoft 365 / Office（即点即用）：' + $c2r + '  平台 ' + (Get-RegValue 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' 'Platform') + '  组件 ' + (Get-RegValue 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' 'ProductReleaseIds')) }
    $xlPath = $null
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe') {
        try { $v = (Get-ItemProperty -Path $k -ErrorAction Stop).'(default)'; if ($v) { $xlPath = $v; break } } catch {}
    }
    if ($xlPath -and (Test-Path -LiteralPath $xlPath)) { [void]$out.Add('EXCEL.EXE：' + $xlPath + '  版本 ' + (Get-Item -LiteralPath $xlPath).VersionInfo.ProductVersion) } else { [void]$out.Add('EXCEL.EXE：没有通过「应用路径」登记找到') }
    $wpsVer = @()
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall', 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall') {
        Get-ChildItem $k -ErrorAction SilentlyContinue | ForEach-Object { $pr = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue; if ($pr.DisplayName -like 'WPS Office*') { $wpsVer += ($pr.DisplayName + ' ' + $pr.DisplayVersion) } }
    }
    [void]$out.Add('WPS：' + $(if ($wpsVer.Count -gt 0) { ($wpsVer | Sort-Object -Unique) -join '；' } else { '没有安装（或登记名不是 WPS Office）' }))
    [void]$out.Add('')
    [void]$out.Add('== Excel 启动时自动加载的加载项（OPEN 值）==')
    $opt = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options' -ErrorAction SilentlyContinue
    if ($opt) { $opt.PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' } | ForEach-Object { [void]$out.Add('  ' + $_.Name + ' = ' + $_.Value) } } else { [void]$out.Add('  （没有 16.0 的 Options 键）') }
    [void]$out.Add('')
    [void]$out.Add('== Excel 的 COM 加载项登记 ==')
    foreach ($k in 'HKCU:\Software\Microsoft\Office\Excel\Addins', 'HKLM:\Software\Microsoft\Office\Excel\Addins', 'HKLM:\Software\WOW6432Node\Microsoft\Office\Excel\Addins') {
        Get-ChildItem $k -ErrorAction SilentlyContinue | ForEach-Object { $pr = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue; [void]$out.Add('  [' + ($k -split '\\')[0] + '] ' + $_.PSChildName + '  名称=' + $pr.FriendlyName + '  LoadBehavior=' + $pr.LoadBehavior) }
    }
    [void]$out.Add('')
    [void]$out.Add('== 被 Excel 禁用的项（Resiliency\DisabledItems）==')
    $dis = @(Get-Item 'HKCU:\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems' -ErrorAction SilentlyContinue)
    $disN = 0
    if ($dis.Count -gt 0) {
        $pr = Get-ItemProperty $dis[0].PSPath
        $pr.PSObject.Properties | Where-Object { $_.Name -notmatch '^PS' } | ForEach-Object { $disN++; $s = [Text.Encoding]::Unicode.GetString([byte[]]$_.Value) -replace '[^\x20-\x7e\u4e00-\u9fff]', '.'; [void]$out.Add('  ' + $s) }
    }
    if ($disN -eq 0) { [void]$out.Add('  （无）') }
    [void]$out.Add('')
    [void]$out.Add('== AttachLink 的文件 ==')
    $ua = Join-Path $env:APPDATA 'Microsoft\AddIns\AttachLink.xlam'
    if (Test-Path -LiteralPath $ua) { $i = Get-Item -LiteralPath $ua; [void]$out.Add('用户级加载项：' + $ua + '  ' + $i.Length + ' 字节  ' + $i.LastWriteTime.ToString('yyyy-MM-dd HH:mm') + '  SHA-256 ' + (Get-Sha256 $ua)) } else { [void]$out.Add('用户级加载项：没有（' + $ua + ' 不存在）') }
    $ma = 'C:\Program Files\AttachLink'
    if (Test-Path -LiteralPath $ma) {
        Get-ChildItem -LiteralPath $ma -File | Sort-Object Name | ForEach-Object { [void]$out.Add('机器级：' + $_.Name + '  ' + $_.Length + ' 字节  ' + $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm') + '  SHA-256 ' + (Get-Sha256 $_.FullName)) }
    } else { [void]$out.Add('机器级：没有（' + $ma + ' 不存在）') }
    [void]$out.Add('')
    [void]$out.Add('== AttachLink 的进程与计划任务 ==')
    Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'AttachLink.*' } | Sort-Object CreationDate | ForEach-Object { [void]$out.Add('  ' + $_.Name + '  pid=' + $_.ProcessId + '  父进程=' + $_.ParentProcessId + '  启动=' + ($_.CreationDate.ToString('MM-dd HH:mm:ss'))) }
    try {
        $t = Get-ScheduledTask -TaskName 'AttachLink Watchdog' -ErrorAction Stop
        $i = $t | Get-ScheduledTaskInfo -ErrorAction Stop
        $hex = ('{0:X8}' -f ([uint32]([int64]$i.LastTaskResult -band 0xFFFFFFFF)))
        [void]$out.Add('计划任务 AttachLink Watchdog：状态 ' + $t.State + '  上次运行 ' + $i.LastRunTime.ToString('MM-dd HH:mm:ss') + '  上次结果 ' + $i.LastTaskResult + ' (0x' + $hex + ')')
        [void]$out.Add('  （结果 267009 = 正在运行；2147946720 = 0x800710E0，重复触发时任务已在运行、新实例被忽略，属正常）')
        foreach ($a in $t.Actions) { [void]$out.Add('  动作：' + $a.Execute + ' ' + $a.Arguments) }
        foreach ($tr in $t.Triggers) { [void]$out.Add('  触发器：' + $tr.CimClass.CimClassName + '  启用=' + $tr.Enabled + '  重复间隔=' + $tr.Repetition.Interval) }
    } catch { [void]$out.Add('计划任务 AttachLink Watchdog：读不到（' + $_.Exception.Message + '）') }
    [void]$out.Add('')
    [void]$out.Add('== 鼎信诺 ==')
    $dx = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(sjp\d*|Dinkum\w*|dxn\w*)$' })
    [void]$out.Add('正在运行的鼎信诺相关进程：' + $(if ($dx.Count -gt 0) { ($dx | ForEach-Object { $_.ProcessName + '(pid ' + $_.Id + ')' }) -join '、' } else { '没有' }))
    $dAddin = @(Get-ChildItem 'HKCU:\Software\Microsoft\Office\Excel\Addins', 'HKLM:\Software\Microsoft\Office\Excel\Addins', 'HKLM:\Software\WOW6432Node\Microsoft\Office\Excel\Addins' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match 'Dinkum' })
    [void]$out.Add('鼎信诺的 Excel 加载项登记：' + $(if ($dAddin.Count -gt 0) { ($dAddin | ForEach-Object { $_.PSChildName }) -join '、' } else { '没有' }))
    [void]$out.Add('')
    [void]$out.Add('== 安全软件（线索）==')
    $avNames = 'MsMpEng|HipsDaemon|HipsTray|HipsMain|360Tray|360Safe|ZhuDongFangYu|QQPCRTP|QQPCTray|kxescore|kxetray|^avp|ekrn|Sangfor|EDPTray|TTQClient|ipgsvc|SGTool|TrendMicro|McShield|nortonsecurity|HuorongFirewall|ksafe|kavfs'
    $av = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match $avNames } | Select-Object -ExpandProperty ProcessName -Unique | Sort-Object)
    [void]$out.Add('正在运行的、看着像安全软件的进程：' + $(if ($av.Count -gt 0) { $av -join '、' } else { '没有识别出' }))
    try { $mp = Get-MpComputerStatus -ErrorAction Stop; [void]$out.Add('Windows Defender：实时防护=' + $mp.RealTimeProtectionEnabled + '  病毒防护=' + $mp.AntivirusEnabled + '  病毒库 ' + $mp.AntivirusSignatureLastUpdated) } catch { [void]$out.Add('Windows Defender：状态读不到') }
    [void]$out.Add('')
    [void]$out.Add('== 看门狗日志 ==')
    $wl = Join-Path $env:TEMP 'AttachLinkWatchdog.log'
    if (Test-Path -LiteralPath $wl) {
        $lines = @(Get-Content -LiteralPath $wl -Encoding UTF8)
        $today = (Get-Date).ToString('MM-dd')
        $td = @($lines | Where-Object { $_.StartsWith($today) })
        [void]$out.Add($wl + '  ' + (Get-Item -LiteralPath $wl).Length + ' 字节  共 ' + $lines.Count + ' 行  最后写入 ' + (Get-Item -LiteralPath $wl).LastWriteTime.ToString('MM-dd HH:mm:ss'))
        [void]$out.Add('今天的行数：已装载并初始化 ' + @($td | Where-Object { $_ -match '已装载并初始化' }).Count + '，已在位 ' + @($td | Where-Object { $_ -match '已在位' }).Count + '，附着失败 ' + @($td | Where-Object { $_ -match '附着失败' }).Count + '，启动器 ' + @($td | Where-Object { $_ -match '启动器:' }).Count + '，异常 ' + @($td | Where-Object { $_ -match 'cycle \d+ 异常' }).Count)
    } else { [void]$out.Add('没有 ' + $wl) }
    [void]$out.Add('')
    [void]$out.Add('== 健康检查（与安装器同款 healthcheck.ps1，只读）==')
    $hcScript = Join-Path $PSScriptRoot 'hc\scripts\healthcheck.ps1'
    $exe = Join-Path $PSScriptRoot 'AttachLinkSetup.exe'
    if (Test-Path -LiteralPath $hcScript) {
        # 安装器放进来的迷你安装包：同事删掉安装器之后照样能跑；协议行（HC<TAB>id<TAB>状态<TAB>消息）翻成人读行
        $hcLines = @(); $hcCode = -1
        try {
            $hcLines = @(& powershell -NoProfile -ExecutionPolicy Bypass -File $hcScript -PayloadDir (Join-Path $PSScriptRoot 'hc') -HeartbeatWaitSeconds 15 2>&1 | ForEach-Object { ([string]$_).TrimStart([char]0xFEFF).TrimEnd() })
            $hcCode = $LASTEXITCODE
        } catch { $hcLines = @("HC`thealthcheck`tfail`t" + $_.Exception.Message) }
        $pre = @{ ok = '通过'; warn = '留意'; fail = '异常'; skip = '跳过'; info = '信息' }
        $hints = @{}
        foreach ($ln in $hcLines) { if ($ln -like "HCHINT`t*") { $seg = $ln -split "`t"; if ($seg.Count -ge 3) { $hints[$seg[1]] = $seg[2] } } }
        foreach ($ln in $hcLines) {
            $seg = $ln -split "`t"
            if ($seg.Count -eq 4 -and $seg[0] -eq 'HC' -and $pre.ContainsKey($seg[2])) {
                $s = '【' + $pre[$seg[2]] + '】' + $seg[1] + '　' + $seg[3]
                if ($hints[$seg[1]]) { $s += '（处置：' + $hints[$seg[1]] + '）' }
                [void]$out.Add($s)
            } elseif ($seg.Count -ge 3 -and $seg[0] -eq 'HC' -and $seg[1] -eq 'SUMMARY') {
                [void]$out.Add('汇总：' + (($seg | Select-Object -Skip 2) -join ' '))
            }
        }
        [void]$out.Add('退出码 ' + $hcCode + '（0 = 无异常项；10 = 发现异常项；1 = 检查脚本自身出错）')
    } elseif (Test-Path -LiteralPath $exe) {
        try {
            $proc = Start-Process -FilePath $exe -ArgumentList '/healthcheck' -PassThru
            if ($proc.WaitForExit(180000)) { [void]$out.Add('退出码 ' + $proc.ExitCode + '（0 = 无异常项；10 = 发现异常项；1 = 检查脚本自身出错）') } else { [void]$out.Add('超过 3 分钟没有结束，已不再等待') }
        } catch { [void]$out.Add('运行失败：' + $_.Exception.Message) }
        if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'AttachLinkSetup.log')) { [void]$out.Add('明细见 AttachLinkSetup.log（已随包附上）') }
    } else { [void]$out.Add('没有找到 healthcheck.ps1，也没有同目录的 AttachLinkSetup.exe，未运行') }
    [IO.File]::WriteAllLines($file, [string[]]$out.ToArray(), $u8)
}

function Write-Summary([string[]]$logs, [string]$outFile) {
    $out = New-Object System.Collections.ArrayList
    $u8 = New-Object System.Text.UTF8Encoding($true)
    # 2.0（2026-12-04）：AttachLink 的功能改从顶部功能区进入（单元格右键菜单已取消）。功能区按钮点击没有可靠的通用信号，
    # 不度量；原来的「右键菜单关闭后多久出现对话框」「菜单关闭 → Re-Filing 启动的间隔」两项随之取消。这里只汇总真实记录到的
    # 东西：AttachLink 的对话框（出现时间、标题、正文）和 Re-Filing 的进程 / 窗口 / 对话框。
    [void]$out.Add('摘要：AttachLink 对话框与 Re-Filing 观察（2.0：功能从顶部功能区进入，功能区点击不度量）')
    [void]$out.Add('')
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $events = New-Object System.Collections.ArrayList
    $excelPids = @{}          # 进程号 → $true：由 PROC+ / S 行的 name=EXCEL 认出的 Excel 进程（WPS 的 et 不算）
    $li = 0; $ei = 0
    foreach ($lf in $logs) {
        $li++
        foreach ($line in (Get-Content -LiteralPath $lf -Encoding UTF8)) {
            if ($line.Length -lt 15) { continue }
            $t = $null; try { $t = [datetime]::ParseExact($line.Substring(0, 14), 'MM-dd HH:mm:ss', $inv) } catch { continue }
            $rest = $line.Substring(15)
            $m = [regex]::Match($rest, 'pid=(\d+)'); if (-not $m.Success) { continue }
            $k = 'other'
            if ($rest -match '^PROC\+') { $k = 'PROC+' } elseif ($rest -match '^PROC-') { $k = 'PROC-' } elseif ($rest -match '^WIN\+ ') { $k = 'WIN+' } elseif ($rest -match '^WIN~ vis=1') { $k = 'WIN+' } elseif ($rest -match '^WIN- ') { $k = 'WIN-' } elseif ($rest -match '^DLGTEXT ') { $k = 'DLG' }
            $nm = [regex]::Match($rest, 'name=(\S*)').Groups[1].Value
            if (($k -eq 'PROC+' -or $rest -match '^S ') -and $nm -eq 'EXCEL') { $excelPids[$m.Groups[1].Value] = $true }
            [void]$events.Add([pscustomobject]@{ T = $t; I = ($ei++); K = $k; G = ($li.ToString() + '-' + $m.Groups[1].Value); Cls = [regex]::Match($rest, 'cls=(.*?) title=').Groups[1].Value; Title = [regex]::Match($rest, 'title=(.*)$').Groups[1].Value; Nm = $nm; HasFolder = ($rest -match 'folder=Y'); Txt = [regex]::Match($rest, 'text=(.*)$').Groups[1].Value })
        }
    }

    # ---- AttachLink 对话框小节：Excel 进程里的 #32770 对话框（AttachLink 的提示框和文件对话框都是这个窗口类）----
    # 标题按文件开头的 $script:attachLinkDialogTitles 前缀识别；正文取紧跟其后的 DLGTEXT 行（记录时已脱敏）。
    [void]$out.Add('== AttachLink 对话框 ==')
    $dlgAll = @($events | Where-Object { $_.K -eq 'WIN+' -and $_.Cls -eq '#32770' -and $excelPids.ContainsKey(($_.G -replace '^\d+-', '')) } | Sort-Object T, I)
    $dlgAl = New-Object System.Collections.ArrayList
    foreach ($d in $dlgAll) {
        $hit = $false
        foreach ($p in $script:attachLinkDialogTitles) { if ($d.Title -like $p) { $hit = $true; break } }
        if ($hit) { [void]$dlgAl.Add($d) }
    }
    [void]$out.Add(('出现次数：{0} 次（Excel 的其它对话框 {1} 次，不逐条列出）' -f $dlgAl.Count, ($dlgAll.Count - $dlgAl.Count)))
    foreach ($d in $dlgAl) {
        $body = ''
        foreach ($f in @($events | Where-Object { $_.G -eq $d.G -and $_.K -eq 'DLG' -and $_.I -gt $d.I } | Sort-Object I | Select-Object -First 1)) {
            if ([math]::Abs(($f.T - $d.T).TotalSeconds) -le 2) { $body = $f.Txt }
        }
        if (-not $body) { $body = '（未取到）' }
        [void]$out.Add(('{0}  Excel(pid {1})：「{2}」  正文：{3}' -f $d.T.ToString('MM-dd HH:mm:ss'), ($d.G -replace '^\d+-', ''), $d.Title, $body))
    }
    if ($dlgAl.Count -eq 0) { [void]$out.Add('这份记录里没有出现 AttachLink 的对话框。') }

    # ---- Re-Filing 小节（第三方归档工具的启动 / 窗口 / 对话框观察；2.0 起不再与右键菜单配对） ----
    [void]$out.Add('')
    [void]$out.Add('== Re-Filing ==')
    $rfs = @($events | Where-Object { $_.K -eq 'PROC+' -and $_.Nm -like 'Re-Filing*' } | Sort-Object T, I)
    [void]$out.Add(('启动次数（PROC+ name=Re-Filing*）：' + $rfs.Count))
    [void]$out.Add(('其中带文件夹位置参数：' + @($rfs | Where-Object { $_.HasFolder }).Count + ' 次'))
    $rfPids = @($rfs | ForEach-Object { $_.G -replace '^\d+-', '' })
    $rfWins = @($events | Where-Object { $_.K -eq 'WIN+' -and $rfPids -contains ($_.G -replace '^\d+-', '') } | Sort-Object T, I)
    [void]$out.Add(('窗口出现次数（WIN+，Re-Filing 的 pid）：' + $rfWins.Count))
    $rfDlg = @($rfWins | Where-Object { $_.Cls -eq '#32770' })
    [void]$out.Add(('其中对话框（#32770）：' + $rfDlg.Count + ' 次'))
    foreach ($d in $rfDlg) { [void]$out.Add(('{0}  Re-Filing(pid {1})：「{2}」' -f $d.T.ToString('MM-dd HH:mm:ss'), ($d.G -replace '^\d+-', ''), $d.Title)) }
    if ($rfs.Count -eq 0) { [void]$out.Add('这份记录里 Re-Filing 没有启动过。') }
    [IO.File]::WriteAllLines($outFile, [string[]]$out.ToArray(), $u8)
}

Write-Host ''
$p = Get-RecorderProcess
$ran = ''
if ($p) {
    # 先读开始时间：记录进程退出时会删掉状态文件
    $started = ''
    try { if (Test-Path -LiteralPath $stateFile) { $started = ([string](Get-Content -LiteralPath $stateFile | Where-Object { $_ -like 'started=*' } | Select-Object -First 1)) -replace '^started=', '' } } catch {}
    'stop' | Set-Content -LiteralPath $stopFlag -Encoding ASCII
    $waited = 0
    while ($waited -lt 15 -and (Get-RecorderProcess)) { Start-Sleep -Seconds 1; $waited++ }
    $q = Get-RecorderProcess
    if ($q) { Stop-Process -Id $q.ProcessId -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 1 }
    Remove-Item -LiteralPath $stopFlag -Force -ErrorAction SilentlyContinue
    $ran = '记录已停止' + $(if ($started) { '（开始于 ' + $started + '）' } else { '' }) + '。'
} else {
    $ran = '记录当前没有在运行（没有点过「开始记录」，或已到时自动停止）；已有的记录照常打包。'
}
Remove-Item -LiteralPath $stateFile -Force -ErrorAction SilentlyContinue
if ($NoPack) {
    # 只停不打包（卸载时由安装器调用）：工具文件与已有记录原地保留，之后仍可双击「停止记录并打包」
    if ($p) { Write-Output 'RECORDER_STOPPED' } else { Write-Output 'RECORDER_NOT_RUNNING' }
    exit 0
}

$stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
$stage = Join-Path $recordsDir ('collect-' + $stamp)
New-Item -ItemType Directory -Path $stage -Force | Out-Null
$logs = @(Get-ChildItem -LiteralPath $recordsDir -Filter 'monitor-*.log' -File -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object { $_.FullName })
foreach ($lf in $logs) { Copy-Item -LiteralPath $lf -Destination $stage -Force }
foreach ($n in 'AttachLinkWatchdog.log', 'AttachLinkWatchdog.prev.log') { $f = Join-Path $env:TEMP $n; if (Test-Path -LiteralPath $f) { Copy-Item -LiteralPath $f -Destination $stage -Force } }
$setupLog = Join-Path $PSScriptRoot 'AttachLinkSetup.log'
Write-Host '正在做健康检查（只读，最多等 3 分钟）…'
$envFile = Join-Path $stage ('environment-' + $stamp + '.txt')
Write-EnvInfo $envFile
foreach ($n in 'AttachLinkSetup.log', 'AttachLinkSetup-install.log') { $sl = Join-Path $PSScriptRoot $n; if (Test-Path -LiteralPath $sl) { Copy-Item -LiteralPath $sl -Destination $stage -Force } }
$sumFile = Join-Path $stage ('summary-' + $stamp + '.txt')
if ($logs.Count -gt 0) { Write-Summary $logs $sumFile } else { '没有记录文件（monitor-*.log）：测试期间没有点过「开始记录」。' | Set-Content -LiteralPath $sumFile -Encoding UTF8 }

Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$zip = Join-Path $script:outRoot ('AttachLink-test-records-' + $env:COMPUTERNAME + '-' + $stamp + '.zip')
try {
    if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
    [IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)
    Remove-Item -LiteralPath $stage -Recurse -Force
    Write-Host $ran
    Write-Host ('已打包 ' + $logs.Count + ' 个记录文件、看门狗日志、安装器日志、健康检查结果和本机环境信息。')
    Write-Host ''
    Write-Host ('请把这个文件发给维护者：')
    Write-Host ('    ' + $zip)
} catch {
    Write-Host $ran
    Write-Host ('打包失败：' + $_.Exception.Message)
    Write-Host ('文件已收集在：' + $stage)
    Write-Host '请把这个文件夹压缩后发给维护者。'
}
Write-Host ''
exit 0
