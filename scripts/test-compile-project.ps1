#requires -Version 5.1
<#
test-compile-project.ps1 —— 整工程编译检查（相当于在 VBE 里点「调试 → 编译 VBAProject」）

为什么要它：VBA 按需编译，只编译被调用的过程及其调用链。build.ps1 的冒烟自检和
test-compile-probe.ps1 都是「逐个入口调用」，没被入口经过的过程里的语法错误、二义性名称
发现不了（2026-12-07，2.0 线：变量 srcName 与函数 SrcName() 重名，自检没拦住，到可见实例里才弹框）。
本检查让 VBE 把被测工程从头编译一遍，任何过程里的编译错误都会暴露。

怎么做的（全程隐藏实例，不弹窗到桌面）：
  1. 把 dist\AttachLink.xlam 复制到 %TEMP%\opencode\vbecompile17\，用隐藏的 Excel 打开副本；
  2. 把副本的 IsAddin 置为 False 并激活（只在内存里，不保存），让被测工程成为 VBE 的活动工程——
     编译命令 FindControl(Id:=578) 编译的是活动工程，所以先核对 ActiveVBProject 的文件路径就是副本；
  3. 在后台线程里执行编译命令；主线程每 50 毫秒看一次这个实例有没有可见窗口 / 对话框，
     有就记下标题和正文并关掉（编译失败时 VBE 会弹「编译错误」对话框，并把光标停在出错的那一行）；
  4. 判定：没有对话框、工程停在设计状态、编译命令变为不可用（= 没有可编译的内容）才算通过。

用法：
  powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-compile-project.ps1
  powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-compile-project.ps1 -NegativeControl
      -NegativeControl：先往副本里塞一个重名过程再编译，必须弹并记下「编译错误 … 发现二义性的名称」对话框才算通过
      （证明这个检查真的会发现编译错误，不是空跑；编译命令执行后仍须可用）。-Xlam <路径> 指定别的构建。
前提：Excel「信任访问 VBA 工程对象模型」已勾选（HKCU\Software\Microsoft\Office\<版本>\Excel\Security
      的 AccessVBOM = 1）。没勾时本检查直接判不通过并说明原因，不改注册表。
期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败。
#>
param(
    [string]$Xlam = '',
    [switch]$NegativeControl,
    [int]$Seconds = 120
)
$ErrorActionPreference = 'Stop'
$script:ok = $true
$script:nPass = 0
$script:nFail = 0
function Check($cond, $label) {
    if ($cond) { $script:nPass++; Write-Output ("pass: " + $label) }
    else { $script:nFail++; Write-Output ("FAIL: " + $label) }
    $script:ok = $script:ok -and [bool]$cond
}

$repo = Split-Path -Parent $PSScriptRoot
if ($Xlam -eq '') { $Xlam = Join-Path $repo 'dist\AttachLink.xlam' }
if (-not (Test-Path -LiteralPath $Xlam)) {
    Write-Output ("FAIL: 找不到被测构建 " + $Xlam)
    Write-Output 'RESULT: FAIL'
    exit 1
}
$copy = Join-Path $env:TEMP 'opencode\vbecompile17\AttachLink17compile.xlam'
$null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $copy)
Copy-Item -LiteralPath $Xlam -Destination $copy -Force

# ---- 前提：允许访问 VBA 工程对象模型（只读核对，不改注册表）----
$secKey = Get-ChildItem 'HKCU:\Software\Microsoft\Office' -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d+\.\d+$' -and (Test-Path (Join-Path $_.PSPath 'Excel\Security')) } |
    Sort-Object { [version]$_.PSChildName } -Descending | Select-Object -First 1
$access = $null
if ($secKey) {
    $access = (Get-ItemProperty -Path (Join-Path $secKey.PSPath 'Excel\Security') -ErrorAction SilentlyContinue).AccessVBOM
}
if ($access -ne 1) {
    Write-Output 'FAIL: Excel 没有勾选「信任访问 VBA 工程对象模型」（AccessVBOM ≠ 1），无法做整工程编译；本脚本不改注册表'
    Write-Output 'RESULT: FAIL'
    exit 1
}

# ---- Win32：枚举本实例的顶层窗口、读对话框文字、关对话框 ----
if (-not ('VC.W' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
namespace VC {
    public class Dlg {
        public long H; public string Cls = ""; public string Title = ""; public bool Visible;
        public List<long> Buttons = new List<long>(); public List<string> Parts = new List<string>();
    }
    public static class W {
        delegate bool EnumProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern bool ShowWindowAsync(IntPtr h, int c);
        static string Cls(IntPtr h) { var sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
        static string Txt(IntPtr h) { var sb = new StringBuilder(4096); GetWindowText(h, sb, 4096); return sb.ToString(); }
        public static uint PidOf(IntPtr h) { uint pid; GetWindowThreadProcessId(h, out pid); return pid; }
        public static List<Dlg> Top(uint pid) {
            var r = new List<Dlg>();
            EnumWindows(delegate(IntPtr h, IntPtr l) {
                uint p; GetWindowThreadProcessId(h, out p);
                if (p != pid) return true;
                var d = new Dlg(); d.H = h.ToInt64(); d.Cls = Cls(h); d.Title = Txt(h); d.Visible = IsWindowVisible(h);
                EnumChildWindows(h, delegate(IntPtr c, IntPtr l2) {
                    string cc = Cls(c); string t = Txt(c);
                    if (cc == "Button") d.Buttons.Add(c.ToInt64());
                    if (t.Length > 0) d.Parts.Add(t);
                    return true; }, IntPtr.Zero);
                r.Add(d);
                return true; }, IntPtr.Zero);
            return r;
        }
        public static void Close(long h) { PostMessage(new IntPtr(h), 0x0010, IntPtr.Zero, IntPtr.Zero); }
        public static void Click(long h) { PostMessage(new IntPtr(h), 0x00F5, IntPtr.Zero, IntPtr.Zero); }
        public static bool Visible(long h) { return IsWindow(new IntPtr(h)) && IsWindowVisible(new IntPtr(h)); }
        public static void Hide(long h) { ShowWindowAsync(new IntPtr(h), 0); }
    }
}
'@
}

# ---- 后台线程：Excel 的建立、打开、编译、退出都在这一个 STA 线程里做；主线程只做看护 ----
$state = [hashtable]::Synchronized(@{
        Hwnd = 0; Phase = ''; Error = ''; ProjName = ''; ProjFile = ''; Components = ''
        EnabledBefore = $null; EnabledAfter = $null; Mode = $null; Where = ''; Done = $false; Inject = [bool]$NegativeControl
        ExecuteMs = $null; InjectCheck = ''
    })
$com = {
    param($state, $copy)
    $xl = $null
    $wb = $null
    try {
        $state.Phase = 'starting'
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $state.Hwnd = [int64]$xl.Hwnd
        $state.Phase = 'opening'
        $wb = $xl.Workbooks.Open($copy)
        $wb.IsAddin = $false          # 只在内存里：让副本有窗口、能成为活动工程；不保存
        $wb.Activate()
        $vbe = $xl.VBE
        # 活动工程要等一下：紧接着别的套件运行时，激活后立刻取 ActiveVBProject 偶发为空
        # （2026-12-08 编排者复测遇到一次：工程名为空、工程状态=0，编译命令对空工程执行）。
        # 取不到活动工程就不编译——否则「编译命令变为不可用」会空过；等到活动工程就是副本再往下走。
        $proj = $null
        $waitEnd = (Get-Date).AddSeconds(8)
        do {
            $proj = $null
            try {
                $proj = $vbe.ActiveVBProject
                if ($proj -and ([string]$proj.FileName -eq $copy)) { break }
            } catch { $proj = $null }
            Start-Sleep -Milliseconds 100
            try { $wb.Activate() } catch {}
        } while ((Get-Date) -lt $waitEnd)
        if (-not $proj) { throw '被测工程没能成为 VBE 的活动工程（等了 8 秒，ActiveVBProject 仍为空）；本次没有编译，不能当作通过' }
        if ([string]$proj.FileName -ne $copy) { throw ('VBE 的活动工程不是被测副本，而是「' + [string]$proj.FileName + '」；本次没有编译，不能当作通过') }
        $state.ProjName = [string]$proj.Name
        $state.ProjFile = [string]$proj.FileName
        $comps = @()
        foreach ($c in $proj.VBComponents) { $comps += ($c.Name + '(' + [int]$c.Type + ',' + $c.CodeModule.CountOfLines + ' 行)') }
        $state.Components = ($comps -join '、')
        if ($state.Inject) {
            # 反向验证：往 AttachLinkRibbon 模块开头塞一个与本模块已有过程重名的过程
            $proj.VBComponents.Item('AttachLinkRibbon').CodeModule.InsertLines(1, "Private Function GuardEditable() As Boolean`r`n    GuardEditable = True`r`nEnd Function`r`n")
        }
        $state.Phase = 'compiling'
        $ctl = $vbe.CommandBars.FindControl([Type]::Missing, 578)      # Id 578 = 调试 → 编译 VBAProject
        $state.EnabledBefore = [bool]$ctl.Enabled
        $tExec = Get-Date
        $ctl.Execute()
        $state.ExecuteMs = [int]((Get-Date) - $tExec).TotalMilliseconds
        $state.Phase = 'compiled'
        $state.Mode = [int]$proj.Mode                                   # 0 = 运行 1 = 中断 2 = 设计
        $state.EnabledAfter = [bool]($vbe.CommandBars.FindControl([Type]::Missing, 578).Enabled)
        if ($state.Inject) {
            # 诊断用：判定时回读被塞入过程的那一行还在不在（2026-12-08 03:29 反向验证偶发一次「没弹对话框、编译命令变为不可用」，原因未明，留证据）
            try {
                $cm2 = $proj.VBComponents.Item('AttachLinkRibbon').CodeModule
                $state.InjectCheck = ('回读：模块 {0} 行，第 1 行=「{1}」' -f $cm2.CountOfLines, ([string]$cm2.Lines(1, 1)).Trim())
            } catch { $state.InjectCheck = ('回读失败：' + ($_.Exception.Message -replace "`r?`n", ' ')) }
        }
        try {
            # 编译失败时 VBE 会把光标停在出错的行上：记下是哪个模块的哪个过程
            $pane = $vbe.ActiveCodePane
            $cm = $pane.CodeModule
            $sl = 0; $sc = 0; $el = 0; $ec = 0
            $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec)
            $pk = 0
            $state.Where = ($cm.Parent.Name + '.' + $cm.ProcOfLine($sl, [ref]$pk) + ' 第 ' + $sl + ' 行')
        } catch { $state.Where = '' }
    }
    catch {
        $state.Error = ($_.Exception.Message -replace "`r?`n", ' ')
    }
    finally {
        try { if ($wb) { $wb.Close($false) } } catch {}
        try { if ($xl) { $xl.Quit() } } catch {}
        $state.Done = $true
    }
}

$rs = [runspacefactory]::CreateRunspace()
$rs.ApartmentState = 'STA'
$rs.Open()
$ps = [powershell]::Create()
$ps.Runspace = $rs
$null = $ps.AddScript($com.ToString()).AddArgument($state).AddArgument($copy)
$h = $ps.BeginInvoke()

$script:dialogs = New-Object System.Collections.ArrayList
$script:xlPid = 0
$handled = @{}
function Scan-Windows {
    # 看一眼本实例的可见顶层窗口：对话框记下文字并关掉；VBE 主窗口露出来就藏回去
    if ($script:xlPid -eq 0 -and $state.Hwnd) { $script:xlPid = [int][VC.W]::PidOf([intptr]$state.Hwnd) }
    if ($script:xlPid -eq 0) { return }
    foreach ($d in [VC.W]::Top([uint32]$script:xlPid)) {
        if (-not $d.Visible) { continue }
        $key = [string]$d.H
        if ($handled.ContainsKey($key)) { continue }
        if ($d.Cls -eq '#32770' -or $d.Cls -eq 'NUIDialog' -or $d.Cls -like 'bosa_sdm*') {
            $handled[$key] = $true
            $rec = ("{0:HH:mm:ss.fff} 对话框 类={1} 标题=「{2}」正文=「{3}」" -f (Get-Date), $d.Cls, $d.Title, (($d.Parts | Where-Object { $_ -ne $d.Title }) -join ' / '))
            [void]$script:dialogs.Add($rec)
            Write-Output ("dialog: " + $rec)
            [VC.W]::Close($d.H)
            Start-Sleep -Milliseconds 400
            if ([VC.W]::Visible($d.H)) {
                if ($d.Buttons.Count -gt 0) { [VC.W]::Click($d.Buttons[0]) } else { [VC.W]::Click($d.H) }
            }
        }
        elseif ($d.Cls -eq 'wndclass_desked_gsk') {
            $handled[$key] = $true
            Write-Output ("window: {0:HH:mm:ss.fff} VBE 主窗口露出来了，已隐藏" -f (Get-Date))
            [VC.W]::Hide($d.H)
        }
    }
}

$t0 = Get-Date
$deadline = $t0.AddSeconds($Seconds)
while (-not $state.Done -and (Get-Date) -lt $deadline) {
    Scan-Windows
    Start-Sleep -Milliseconds 50
}
$timedOut = -not $state.Done
if ($timedOut) {
    Write-Output ("FAIL: {0} 秒内没有结束（阶段：{1}）" -f $Seconds, $state.Phase)
    if ($script:xlPid -ne 0) {
        Write-Output ("kill: 结束本次检查自己启动的 Excel（pid {0}）" -f $script:xlPid)
        Stop-Process -Id $script:xlPid -Force -ErrorAction SilentlyContinue
    }
    try { $null = $ps.EndInvoke($h) } catch {}
}
else {
    try { $null = $ps.EndInvoke($h) } catch { $state.Error = ($state.Error + ' | ' + $_.Exception.Message) }
}
if ($script:xlPid -ne 0) {
    # 等实例自己退出；期间继续看着有没有残留的对话框
    $limit = (Get-Date).AddSeconds(10)
    while ((Get-Process -Id $script:xlPid -ErrorAction SilentlyContinue) -and (Get-Date) -lt $limit) {
        Scan-Windows
        Start-Sleep -Milliseconds 100
    }
    if (Get-Process -Id $script:xlPid -ErrorAction SilentlyContinue) {
        Write-Output ("kill: Excel（pid {0}）退出超过 10 秒，结束它" -f $script:xlPid)
        Stop-Process -Id $script:xlPid -Force -ErrorAction SilentlyContinue
    }
}
$rs.Close()
$elapsed = [int]((Get-Date) - $t0).TotalSeconds

# ---- 判定 ----
Write-Output ("工程: {0}  文件: {1}" -f $state.ProjName, $state.ProjFile)
Write-Output ("组件: " + $state.Components)
Write-Output ("编译命令: 执行前可用={0}  执行后可用={1}  工程状态={2}（0 运行 / 1 中断 / 2 设计）  停在: {3}  编译调用耗时={4} ms" -f $state.EnabledBefore, $state.EnabledAfter, $state.Mode, $state.Where, $state.ExecuteMs)
if ($state.Inject) { Write-Output $state.InjectCheck }
$expectFail = [bool]$NegativeControl
if ($expectFail) {
    $got = @($script:dialogs | Where-Object { $_ -match '编译错误' -and $_ -match '二义性(的)?名称' })
    Check ($got.Count -gt 0) ("反向验证：塞进重名过程后，整工程编译检查弹出了「编译错误 … 发现二义性的名称」对话框（对话框 {0} 个）" -f $script:dialogs.Count)
    # 设计状态下由「编译」命令触发的编译错误不进入中断状态（工程状态仍是 2），所以不看 Mode；
    # 可靠的信号是：对话框文字、编译命令执行后仍然可用、出错位置落在被塞入重名过程的模块里
    Check ($state.EnabledAfter -eq $true) ("反向验证：编译失败后编译命令仍然可用 = 工程没有编译完（执行后可用={0}）" -f $state.EnabledAfter)
    Check ($state.Where -match 'AttachLinkRibbon\.GuardEditable') ("反向验证：出错位置落在被塞入重名过程的地方（实际：{0}）" -f $state.Where)
    Check ($timedOut -eq $false -and $state.Error -eq '') ("反向验证：检查流程本身没有异常（超时={0} 错误={1}）" -f $timedOut, $state.Error)
}
else {
    Check ($state.ProjFile -and ($state.ProjFile -eq $copy)) ("被测工程是 VBE 的活动工程（{0}）" -f $state.ProjFile)
    Check ($state.Components -match 'AttachLink\(' -and $state.Components -match 'AttachLinkRibbon\(' -and $state.Components -match 'ThisWorkbook\(100,') ("工程里有 AttachLink、AttachLinkRibbon 两个标准模块和 ThisWorkbook 文档模块（{0}）" -f $state.Components)
    Check ($timedOut -eq $false -and $state.Error -eq '') ("检查流程走完，没有异常（超时={0} 错误={1}）" -f $timedOut, $state.Error)
    Check ($script:dialogs.Count -eq 0) ("整工程编译没有弹出任何对话框（实际 {0} 个）" -f $script:dialogs.Count)
    Check ($state.Mode -eq 2) ("编译后工程停在正常的设计状态，没有进入中断状态（实际状态={0}）" -f $state.Mode)
    Check ($state.EnabledAfter -eq $false) ("编译命令变为不可用 = 整个工程已编译完，没有可编译的内容（执行后可用={0}）" -f $state.EnabledAfter)
}
Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue
Write-Output ("用时 {0} 秒；通过 {1} 条，失败 {2} 条" -f $elapsed, $script:nPass, $script:nFail)
if ($script:ok) { Write-Output 'RESULT: PASS'; exit 0 } else { Write-Output 'RESULT: FAIL'; exit 1 }
