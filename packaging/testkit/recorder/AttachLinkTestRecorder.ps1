<#
    AttachLink 测试记录工具（v1.7.1 测试包配套）

    作用：把测试期间发生的事自动记下来，打包发回维护者。只读——不改注册表、不改任何设置、不模拟鼠标键盘、不发消息关窗口。
    v1.7.1 起 Excel 下的入口在功能区：记录器另外用系统无障碍接口（和读屏软件走同一条路）记功能区按钮的点击，
    记成 RIB+ 行——按钮名取自按钮的「调用」事件，点击时刻取自「按钮被调用」的系统事件（按钮按下的那一刻，不用等 Excel 把对话框弹出来，
    所以 Excel 卡住几秒才出对话框也看得出来）；摘要按「点击按钮 → 出现对话框」的间隔算。
    v1.7.0 及更早测试包的旧记录仍按「右键菜单关闭 → 出现对话框」算。

    怎么用：测试版安装器在「一键安装」结束后会自动开始记录，并把本脚本和两个 cmd 放到桌面的 AttachLink_test 文件夹：
        重新开始记录.cmd       记录自动停止（最长 12 小时）之后、还想继续记时双击
        停止记录并打包.cmd     停止记录并打包（记录 + 看门狗日志 + 安装器日志 + 健康检查 + 本机环境信息 → 一个 zip）
    安装包根目录的 Stop-and-Pack.cmd 作用相同，它按 %LOCALAPPDATA%\AttachLink\testkit-dir.txt 找到这里的脚本。

    产物放在本文件夹下的 test-records 子文件夹；本文件夹不可写时改放桌面的 AttachLink_test。
    记录格式与维护者的观察程序相同（monitor-yyyyMMdd-HHmmss.log），可直接用 scripts\research\stall-report.ps1 分析。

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
$script:excelMenu = @('Net UI Tool Window', '#32768')      # Excel 右键菜单的窗口类（只有 v1.7.0 及更早测试包的记录用得上）
$script:redactCls = @('EXCEL7', 'XLMAIN', 'KPromeMainWindow', 'OpusApp')   # 这些窗口的标题是底稿名，只记长度
# 功能区「AttachLink」选项卡上会出对话框的按钮名（功能区收窄 / 最小化后，弹出面板里的项用的是屏幕提示文字，所以两种都列）
$script:ribNames = @(
    '附件链接', '文件夹引用', '底稿引用', '重命名', '清单体检', '断链修复', '版本更新', '归档迁移', '附件删除', '清除链接', '检查更新',
    '插入附件链接（可多选）', '插入文件夹引用', '插入底稿引用', '重命名链接显示名', '附件清单 / 体检', '附件断链修复', '附件版本更新',
    '归档迁移（批量）', '附件删除（删链接+文件）', '清除选区链接'
)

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
}
'@
    # ---- 功能区按钮点击事件（只读订阅）----
    # 订阅 / 退订都在后台线程里做：Excel 卡住时无障碍查询可能要等几秒，不能拖慢上面每秒一轮的窗口轮询。
    # 事件处理里只留「名字在 AttachLink 按钮名单里」的元素，其余立即丢弃。
    $ribOk = $false; $ribAttached = @{}
    try {
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        Add-Type -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Threading;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Automation;

public static class RecRib
{
    // 队列里每项：点击时刻(HH:mm:ss.fff)|进程号|功能区窗口句柄|按钮名|滞后毫秒|时间来源(WE / UIA)
    public static ConcurrentQueue<string> Q = new ConcurrentQueue<string>();
    public static HashSet<string> Names = new HashSet<string>(StringComparer.Ordinal);
    public static string LastError = "";
    public static int AttachedCount = 0;
    public static int FailedCount = 0;
    public static int HookState = 0;       // 0 = 还没装；1 = 已装上；-1 = 装失败（这时点击时刻只能退回「调用」事件到达的时间）
    public static int WeCount = 0;         // 收到的按钮调用系统事件数（所有按钮，含不是 AttachLink 的）
    public static int PairedCount = 0;     // 用系统事件的时间当点击时刻的次数

    static BlockingCollection<long> cmds = new BlockingCollection<long>();   // 正数：订阅该窗口；-1：全部退订；其他负数：退订该窗口
    static Dictionary<long, AutomationEventHandler> handlers = new Dictionary<long, AutomationEventHandler>();
    static Thread worker;
    static Thread hookThread;
    static IntPtr hookHandle = IntPtr.Zero;
    static WinEventDelegate hookKeep;

    delegate void WinEventDelegate(IntPtr hHook, uint evt, IntPtr hwnd, int idObject, int idChild, uint idEventThread, uint dwmsEventTime);
    [StructLayout(LayoutKind.Sequential)] struct MSG { public IntPtr hwnd; public uint message; public IntPtr wParam; public IntPtr lParam; public uint time; public int x; public int y; }
    [DllImport("user32.dll")] static extern IntPtr SetWinEventHook(uint min, uint max, IntPtr mod, WinEventDelegate proc, uint pid, uint tid, uint flags);
    [DllImport("user32.dll")] static extern bool UnhookWinEvent(IntPtr hHook);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern int GetMessage(out MSG m, IntPtr h, uint a, uint b);
    [DllImport("user32.dll")] static extern bool TranslateMessage(ref MSG m);
    [DllImport("user32.dll")] static extern IntPtr DispatchMessage(ref MSG m);
    [DllImport("kernel32.dll")] static extern uint GetTickCount();

    class We { public DateTime T; public int Pid; public long Hwnd; public bool Used; }
    static List<We> weList = new List<We>();
    static object weLock = new object();

    public static void Start()
    {
        if (worker != null) { return; }
        worker = new Thread(Loop);
        worker.IsBackground = true;
        worker.Name = "RecRib";
        worker.Start();
        hookThread = new Thread(HookLoop);
        hookThread.IsBackground = true;
        hookThread.Name = "RecRibHook";
        hookThread.SetApartmentState(ApartmentState.STA);
        hookThread.Start();
    }

    // 「按钮被调用」的系统无障碍事件：由系统在按钮按下的那一刻送来，不用等 Excel 把对话框弹出来。
    // 这里只记时间和窗口，不去问 Excel 任何事（问了会被卡住的 Excel 拖住）。
    static void HookLoop()
    {
        try
        {
            hookKeep = delegate(IntPtr hh, uint evt, IntPtr hwnd, int idObject, int idChild, uint tid, uint tms)
            {
                try
                {
                    StringBuilder sb = new StringBuilder(128);
                    GetClassName(hwnd, sb, 128);
                    if (sb.ToString() != "NetUIHWND") { return; }
                    uint pid; GetWindowThreadProcessId(hwnd, out pid);
                    DateTime t = DateTime.Now.AddMilliseconds(-(int)(GetTickCount() - tms));
                    lock (weLock)
                    {
                        weList.Add(new We { T = t, Pid = (int)pid, Hwnd = hwnd.ToInt64() });
                        WeCount++;
                        if (weList.Count > 200) { weList.RemoveRange(0, 100); }
                    }
                }
                catch { }
            };
            hookHandle = SetWinEventHook(0x8013, 0x8013, IntPtr.Zero, hookKeep, 0, 0, 0);
            if (hookHandle == IntPtr.Zero) { HookState = -1; LastError = "SetWinEventHook 失败"; return; }
            HookState = 1;
            MSG m;
            while (GetMessage(out m, IntPtr.Zero, 0, 0) > 0) { TranslateMessage(ref m); DispatchMessage(ref m); }
        }
        catch (Exception ex) { HookState = -1; LastError = ex.Message; }
    }

    static void Loop()
    {
        foreach (long cmd in cmds.GetConsumingEnumerable())
        {
            if (cmd == -1)
            {
                try { Automation.RemoveAllEventHandlers(); } catch { }
                handlers.Clear();
                try { if (hookHandle != IntPtr.Zero) { UnhookWinEvent(hookHandle); } } catch { }
                continue;
            }
            long hwnd = Math.Abs(cmd);
            if (cmd < 0) { Detach(hwnd); continue; }
            if (handlers.ContainsKey(hwnd)) { continue; }
            try
            {
                AutomationElement root = AutomationElement.FromHandle(new IntPtr(hwnd));
                AutomationEventHandler eh = delegate(object sender, AutomationEventArgs e)
                {
                    try
                    {
                        AutomationElement s = sender as AutomationElement;
                        if (s == null) { return; }
                        DateTime now = DateTime.Now;
                        string name = s.Current.Name;
                        if (string.IsNullOrEmpty(name) || !Names.Contains(name)) { return; }
                        int pid = s.Current.ProcessId;
                        long nh = 0;
                        try { int[] rid = s.GetRuntimeId(); if (rid != null && rid.Length > 1) { nh = rid[1]; } } catch { }
                        // 「调用」事件要等 Excel 的对话框出来后才到；按钮名从它身上取，点击时刻配给同一窗口里最近的那条系统事件
                        DateTime click = now; string via = "UIA"; int lag = 0;
                        lock (weLock)
                        {
                            for (int i = weList.Count - 1; i >= 0; i--)
                            {
                                We w = weList[i];
                                if (w.Used || w.Pid != pid || (nh != 0 && w.Hwnd != nh) || w.T > now) { continue; }
                                if ((now - w.T).TotalSeconds > 60) { break; }
                                w.Used = true; click = w.T; via = "WE"; lag = (int)(now - w.T).TotalMilliseconds; PairedCount++;
                                break;
                            }
                        }
                        Q.Enqueue(click.ToString("HH:mm:ss.fff") + "|" + pid + "|" + nh + "|" + name + "|" + lag + "|" + via);
                    }
                    catch (Exception ex) { LastError = ex.Message; }
                };
                Automation.AddAutomationEventHandler(InvokePattern.InvokedEvent, root, TreeScope.Subtree, eh);
                handlers[hwnd] = eh;
                AttachedCount++;
            }
            catch (Exception ex) { FailedCount++; LastError = ex.Message; }
        }
    }

    static void Detach(long hwnd)
    {
        try
        {
            AutomationEventHandler eh;
            if (handlers.TryGetValue(hwnd, out eh))
            {
                try { Automation.RemoveAutomationEventHandler(InvokePattern.InvokedEvent, AutomationElement.FromHandle(new IntPtr(hwnd)), eh); } catch { }
                handlers.Remove(hwnd);
            }
        }
        catch (Exception ex) { LastError = ex.Message; }
    }

    public static void Attach(long hwnd) { cmds.TryAdd(hwnd); }
    public static void DetachAsync(long hwnd) { cmds.TryAdd(-hwnd); }
    public static void DetachAll() { cmds.TryAdd(-1); }
}
'@ -ReferencedAssemblies 'UIAutomationClient', 'UIAutomationTypes' -ErrorAction Stop
        foreach ($n in $script:ribNames) { [void][RecRib]::Names.Add($n) }
        [RecRib]::Start()
        $w0 = 0; while ([RecRib]::HookState -eq 0 -and $w0 -lt 20) { Start-Sleep -Milliseconds 100; $w0++ }
        if ([RecRib]::HookState -lt 0) { Write-RecLog ((Get-RecTs (Get-Date)) + ' RIB~ pid=' + $PID + ' 系统事件钩子没装上（' + [RecRib]::LastError + '）：点击时刻只能取「调用」事件到达的时间，Excel 卡住时看到的间隔会偏短') }
        $ribOk = $true
    } catch {
        Write-RecLog ((Get-RecTs (Get-Date)) + ' RIB? pid=' + $PID + ' 订阅不可用：功能区按钮点击不会被记下来，摘要里只能看到对话框。原因：' + $_.Exception.Message)
    }
    $tracked = @('EXCEL', 'et', 'wps')       # 表格类进程；wps.exe 的后台进程很多，只记它们的窗口
    $procLines = @('EXCEL', 'et')            # 这两类进程记出现 / 消失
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
                    }
                    $procs[$p.Id] = @{ Start = $t0; Cpu = $nowCpu[$p.Id]; Name = $p.ProcessName }
                }
            }
            foreach ($id0 in @($procs.Keys)) {
                if (-not $now.ContainsKey($id0)) {
                    if ($procLines -contains $procs[$id0].Name) {
                        Write-RecLog ((Get-RecTs $t0) + ' PROC- pid=' + $id0 + ' age=' + [int]($t0 - $procs[$id0].Start).TotalSeconds + 's')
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
                            $e.Logged = $true; $e.Descr = $d
                        } elseif (-not $w.Vis -and $e.Logged) {
                            Write-RecLog ((Get-RecTs $t0) + ' WIN~ vis=0 ' + (Get-RecDesc $w))
                        }
                        $e.Vis = $w.Vis
                    }
                } elseif ($w.Vis -and $interesting) {
                    $d = Get-RecDesc $w
                    Write-RecLog ((Get-RecTs $t0) + ' WIN+ vis=1 ' + $d)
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

            # 功能区按钮点击：给 Excel 的可见主窗口和「Net UI Tool Window」弹出面板订阅「调用」事件，把 AttachLink 按钮的点击记成 RIB+ 行
            if ($ribOk) {
                $ribSeen = @{}
                foreach ($w in $top) {
                    if (-not $w.Vis) { continue }
                    if ($w.Cls -ne 'XLMAIN' -and $w.Cls -ne 'Net UI Tool Window') { continue }
                    $wpid = [int]$w.Pid
                    if (-not $procs.ContainsKey($wpid) -or $procs[$wpid].Name -ne 'EXCEL') { continue }
                    $rkey = [long]$w.H
                    $ribSeen[$rkey] = $true
                    if (-not $ribAttached.ContainsKey($rkey)) { [RecRib]::Attach($rkey); $ribAttached[$rkey] = $t0 }
                }
                foreach ($rkey in @($ribAttached.Keys)) { if (-not $ribSeen.ContainsKey($rkey)) { [RecRib]::DetachAsync($rkey); $ribAttached.Remove($rkey) } }
                $ritem = ''
                while ([RecRib]::Q.TryDequeue([ref]$ritem)) {
                    $rf = $ritem.Split('|')
                    if ($rf.Length -lt 4) { continue }
                    Write-RecLog ((Get-Date).ToString('MM-dd ') + $rf[0].Substring(0, 8) + ' RIB+ pid=' + $rf[1] + ' hwnd=' + $rf[2] + ' at=' + $rf[0] + ' via=' + $(if ($rf.Length -ge 6) { $rf[5] } else { 'UIA' }) + ' lag=' + $(if ($rf.Length -ge 5) { $rf[4] } else { '' }) + ' name=' + $rf[3])
                }
            }

            foreach ($p in $ps) {
                $id = $p.Id
                if (-not $procs.ContainsKey($id)) { continue }
                $pr = $procs[$id]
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
    if ($ribOk) { try { [RecRib]::DetachAll(); Start-Sleep -Milliseconds 300 } catch {} }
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
    [void]$out.Add('摘要：Excel 下点击功能区「AttachLink」按钮后，多久出现对话框（0～1 秒算正常）')
    [void]$out.Add('（v1.7.0 及更早测试包的记录里没有按钮点击事件，按「右键菜单关闭 → 出现对话框」的间隔算）')
    [void]$out.Add('')
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $events = New-Object System.Collections.ArrayList
    $ribWarn = 0
    $li = 0; $ei = 0
    foreach ($lf in $logs) {
        $li++
        foreach ($line in (Get-Content -LiteralPath $lf -Encoding UTF8)) {
            if ($line.Length -lt 15) { continue }
            $t = $null; try { $t = [datetime]::ParseExact($line.Substring(0, 14), 'MM-dd HH:mm:ss', $inv) } catch { continue }
            $rest = $line.Substring(15)
            $m = [regex]::Match($rest, 'pid=(\d+)'); if (-not $m.Success) { continue }
            $k = 'other'
            if ($rest -match '^PROC-') { $k = 'PROC-' } elseif ($rest -match '^WIN\+ ') { $k = 'WIN+' } elseif ($rest -match '^WIN~ vis=1') { $k = 'WIN+' } elseif ($rest -match '^WIN- ') { $k = 'WIN-' }
            elseif ($rest -match '^RIB\+ ') { $k = 'RIB+' } elseif ($rest -match '^RIB\? ') { $k = 'RIB?'; $ribWarn++ }
            [void]$events.Add([pscustomobject]@{ T = $t; I = ($ei++); K = $k; G = ($li.ToString() + '-' + $m.Groups[1].Value); Cls = [regex]::Match($rest, 'cls=(.*?) title=').Groups[1].Value; Title = [regex]::Match($rest, 'title=(.*)$').Groups[1].Value; Name = [regex]::Match($rest, ' name=(.*)$').Groups[1].Value })
        }
    }
    $normal = 0; $delayed = 0; $none = 0
    $clickNames = @{}
    $realEvents = @($events | Where-Object { $_.K -ne 'RIB?' })
    foreach ($g in ($realEvents | Group-Object G | Sort-Object { ($_.Group | Sort-Object T, I | Select-Object -First 1).T })) {
        $items = @($g.Group | Sort-Object T, I)
        if (@($items | Where-Object { $_.K -eq 'RIB+' }).Count -gt 0) {
            # ---- v1.7.1 起（Excel 下入口在功能区）：以按钮点击为起点 ----
            # 点击时刻 = 按钮被按下那一刻（系统无障碍事件的时间），不等对话框出来。日志只精确到秒，所以：
            # 「点击那一秒或下一秒出对话框」算正常，「隔 2 秒以上才出」算卡顿。对话框按时间就近配给点击，一个对话框只算一次。
            $clicks = @($items | Where-Object { $_.K -eq 'RIB+' -and $_.Name -ne '检查更新' })      # 检查更新不在 Excel 里出对话框：结果在安装器窗口或发布页
            foreach ($c in @($items | Where-Object { $_.K -eq 'RIB+' })) { $clickNames[$c.Name] = 1 + [int]$clickNames[$c.Name] }
            $dialogs = @($items | Where-Object { $_.K -eq 'WIN+' -and $_.Cls -eq '#32770' })
            $used = @{}
            for ($ci = 0; $ci -lt $clicks.Count; $ci++) {
                $c = $clicks[$ci]
                $nextClick = $null
                if ($ci + 1 -lt $clicks.Count) { $nextClick = $clicks[$ci + 1] }
                $hit = -1
                for ($j = 0; $j -lt $dialogs.Count; $j++) {
                    $f = $dialogs[$j]
                    if (-not $used[$j] -and $f.T -ge $c.T.AddSeconds(-1) -and $f.T -le $c.T.AddSeconds(1)) { $hit = $j; break }
                }
                if ($hit -ge 0) { $used[$hit] = $true; $normal++; continue }
                $hit = -1
                for ($j = 0; $j -lt $dialogs.Count; $j++) {
                    $f = $dialogs[$j]
                    if ($used[$j] -or $f.T -lt $c.T.AddSeconds(2)) { continue }
                    if ($nextClick -and $f.T -ge $nextClick.T.AddSeconds(-1)) { break }      # 贴着下一次点击的对话框，算下一次点击的
                    $hit = $j; break
                }
                if ($hit -ge 0) {
                    $used[$hit] = $true
                    $delayed++
                    [void]$out.Add(('{0}  Excel(pid {1})：点击「{2}」 {3} 秒后才出现对话框「{4}」   <== 卡顿' -f $c.T.ToString('MM-dd HH:mm:ss'), ($c.G -replace '^\d+-', ''), $c.Name, [int]($dialogs[$hit].T - $c.T).TotalSeconds, $dialogs[$hit].Title))
                } else {
                    $none++
                    $how = '随后 Excel 关闭'
                    if ($nextClick) { $how = ([int]($nextClick.T - $c.T).TotalSeconds).ToString() + ' 秒后又点了一次（可能是点了取消，也可能第一次点击没反应）' }
                    [void]$out.Add(('{0}  Excel(pid {1})：点击「{2}」后没有出现对话框；{3}' -f $c.T.ToString('MM-dd HH:mm:ss'), ($c.G -replace '^\d+-', ''), $c.Name, $how))
                }
            }
            continue
        }
        # ---- v1.7.0 及更早测试包的记录：以右键菜单关闭为起点（原算法不变） ----
        $open = 0; $openIdx = -1
        for ($n = 0; $n -lt $items.Count; $n++) {
            $e = $items[$n]
            if ($e.K -eq 'WIN+' -and ($script:excelMenu -contains $e.Cls)) { if ($open -eq 0) { $openIdx = $n }; $open++ }
            elseif ($e.K -eq 'WIN-' -and ($script:excelMenu -contains $e.Cls)) {
                $open--
                if ($open -gt 0) { continue }
                $open = 0
                $imm = $null
                for ($q = $openIdx + 1; $q -lt $items.Count; $q++) {
                    $f = $items[$q]
                    if ($f.T -gt $e.T.AddSeconds(1)) { break }
                    if ($f.K -eq 'WIN+' -and $f.Cls -eq '#32770' -and $f.T -ge $e.T) { $imm = $f; break }
                }
                if ($imm) { $normal++; continue }
                $nextDialog = $null; $nextMenu = $null
                for ($q = $n + 1; $q -lt $items.Count; $q++) {
                    $f = $items[$q]
                    if ($f.K -eq 'WIN+' -and $f.Cls -eq '#32770' -and $f.T -ge $e.T.AddSeconds(2)) { $nextDialog = $f; break }
                    if ($f.K -eq 'WIN+' -and ($script:excelMenu -contains $f.Cls)) { $nextMenu = $f; break }
                    if ($f.K -eq 'PROC-') { break }
                }
                if ($nextDialog) {
                    $delayed++
                    [void]$out.Add(('{0}  Excel(pid {1})：右键菜单关闭 {2} 秒后才出现对话框「{3}」   <== 卡顿' -f $e.T.ToString('MM-dd HH:mm:ss'), ($e.G -replace '^\d+-', ''), [int]($nextDialog.T - $e.T).TotalSeconds, $nextDialog.Title))
                } else {
                    $none++
                    $how = '随后 Excel 关闭'
                    if ($nextMenu) { $how = ([int]($nextMenu.T - $e.T).TotalSeconds).ToString() + ' 秒后又右键了一次（可能是取消了菜单，也可能第一次点击没反应）' }
                    [void]$out.Add(('{0}  Excel(pid {1})：右键菜单关闭后没有出现对话框；{2}' -f $e.T.ToString('MM-dd HH:mm:ss'), ($e.G -replace '^\d+-', ''), $how))
                }
            }
        }
    }
    [void]$out.Add('')
    if ($clickNames.Count -gt 0) {
        $cn = @($clickNames.Keys | Sort-Object { -$clickNames[$_] } | ForEach-Object { $_ + ' ' + $clickNames[$_] })
        [void]$out.Add('点击过的按钮：' + ($cn -join '、'))
        [void]$out.Add('')
    }
    if ($ribWarn -gt 0) {
        [void]$out.Add(('注意：有 {0} 条记录显示功能区点击订阅不可用（记录里的 RIB? 行），这段时间的按钮点击没有被记下来。' -f $ribWarn))
        [void]$out.Add('')
    }
    [void]$out.Add(('合计：同秒或下一秒出对话框 {0} 次；延迟 {1} 次；没出对话框 {2} 次。' -f $normal, $delayed, $none))
    if ($delayed -eq 0) { [void]$out.Add('这份记录里没有出现卡顿。') }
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
