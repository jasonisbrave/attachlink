# =====================================================================
# AttachLink「引用选定单元格」聚焦测试（1.7.3，自 2.0 移植）
# ---------------------------------------------------------------------
# 覆盖（隐藏 Excel，全部经 COM 驱动；只结束自己拉起的实例）：
#   1. SnapshotText：数值（按单元格格式）/ 日期 / 文本 / 前导零 / 空单元格 / 错误值 / 合并格 / 多行
#   2. WriteCellRef（写单元格的唯一入口）：
#      - 超链接快照（默认形式）：显示文字 = 源内容快照，数值、日期连同数字格式照搬；
#        Address = 源工作簿完整路径；SubAddress = '工作表'!$C$5（表名含单引号时双写）；
#        目标格已有链接时先移除（一格一链）；超长内容截断
#      - 外部引用公式（可切换形式）：公式 = '[源.xlsx]工作表'!$C$5，取数随源变化
#      - 各道保护都返回「失败：…」且目标单元格未被改动：
#        目标未提供 / 目标底稿未保存 / 目标不在底稿里（加载项自身）/ 源未提供 / 源不可引用（加载项自身）/
#        引用底稿自身 / 源未保存 / 工作表或地址无效 / 源单元格为空 / 目标含公式 / 目标被锁定
#   3. 拾取流程（实时预览 + 引导）：功能区预览两行 = 内容行（源格内容 +「← 取自 → 写到」）/ 提示行（下一步指引；
#      有回执或提醒时换成那一条）。StartPick 即绑定监听（AttachLinkPickListener）→ 还没点选源格之前两行都是指引
#      （打开源那一刻的活动单元格不算拾取结果）→ 点格子 / 换工作表立即显示源格与内容（真实 SelectionChange /
#      SheetActivate 事件；另以直接调用事件处理覆盖确定性路径）→ Insert 写入（在源工作簿里只写空目标、两步确认）
#      → 整批写完自动结束并释放监听，并回到底稿、选中这一批目标格（2026-12-11）；目标已有内容 / 源为空 / 源被关 /
#      底稿被关 / Cancel / Shutdown 各自有明确文案。
#      2026-12-11 另加：只「切到」别的工作簿不改源（点格子才换源）；空闲时在别的工作簿里点「插入引用」
#      不换底稿，只在提示行说明。
#      「消息去向」逐条核对：原先分散在目标行 / 内容行的每一处回执和提醒（√ / ！ 开头）现在都显示在提示行
#      （AttachLinkCellRef_TipText，State 的 msg= 里同样可查）；另经 AttachLinkRibbon_TestCallback(回调名, 控件 id) 验证
#      getLabel / getScreentip / getSupertip 的分发，证明 AttachLink.CellRef.CopyLabel / .PasteLabel 两个控件确实接在这两行上
#   4. 全程不弹窗：看护子进程把意外出现的对话框记进日志并关掉；日志里出现加载项自己的模态框
#      （#32770 / bosa_sdm_*）即判失败，Excel 自身的 NUIDialog（退出时的恢复面板）只打印不判失败
#   4b. 打开源工作簿的所有权（在「打开源工作簿」一节之后）：别名写法下 Open 交回用户开着的那一本
#      时不得接管、不得关；另以三个测试注入钩子覆盖「跳过别名查找 → 靠对象快照兜底」「快照取不到」
#      「快照漏掉用户那一本 → 计数闸门判无效」三条路径，最后回归普通路径仍由加载项打开并在结束时关闭。
# 不覆盖：StartPick 各道前置提示、OpenSource 的文件对话框、功能区真实点击
#   （需要可见实例，见 docs\AttachLink-Ribbon设计.md 的证据清单；入口存在性由 test-compile-probe 覆盖）；
#   三处提醒正常操作走不到、没有用例：WriteNext 的两处「找不到目标单元格」（目标格所在工作表被删）和
#   「源工作簿在网页路径」（需要网络位置的工作簿）——它们与其它提醒走同一条路（Note → 提示行）。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-cellref.ps1
# 期望末行 RESULT: PASS（2026-12-07 对 dist 142229 B 的构建：pass 131 条、skip 2 条、FAIL 0 条；2026-12-08 加 3 条去首尾空白断言后 pass 134 条；2026-12-11 加 4 条回跳 / 换工作簿断言后 pass 329 条）；
#   退出码 0 = 通过，1 = 有失败，2 = 关键别名用例被跳过（本卷没有 8.3 短文件名时无法验证别名归属，
#   按 SKIP 处理、不算通过；与别名无关的既有 skip 只计数）。
# 红线：只结束自己拉起的实例；夹具放在 %TEMP%\opencode\cellref，结束后清理；不触碰已安装加载项。
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
param([switch]$Watcher, [uint32]$TargetPid = 0, [string]$LogFile = '', [string]$StopFile = '', [int]$Seconds = 600)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

if ($Watcher) {
    # ---- 看护子进程：发现目标进程的模态对话框就记日志并关闭 ----
    Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class DW {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    public static List<IntPtr> Dialogs(uint pid) {
        List<IntPtr> r = new List<IntPtr>();
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid && IsWindowVisible(h)) {
                StringBuilder sb = new StringBuilder(256); GetClassName(h, sb, 256); string c = sb.ToString();
                if (c == "#32770" || c == "NUIDialog" || c.StartsWith("bosa_sdm")) r.Add(h);
            }
            return true;
        }, IntPtr.Zero);
        return r;
    }
    public static List<string> Children(IntPtr h, string wantClass) {
        List<string> r = new List<string>();
        EnumChildWindows(h, delegate(IntPtr c, IntPtr l) {
            StringBuilder sb = new StringBuilder(256); GetClassName(c, sb, 256); string cls = sb.ToString();
            if (wantClass == "" || cls == wantClass) {
                StringBuilder tb = new StringBuilder(1024); GetWindowText(c, tb, 1024);
                r.Add("[" + cls + "] " + tb.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return r;
    }
    public static string Title(IntPtr h) { StringBuilder sb = new StringBuilder(512); GetWindowText(h, sb, 512); return sb.ToString(); }
    public static string ClassName(IntPtr h) { StringBuilder sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
    public static List<IntPtr> OfClass(IntPtr h, string wantClass) {
        List<IntPtr> r = new List<IntPtr>();
        EnumChildWindows(h, delegate(IntPtr c, IntPtr l) {
            StringBuilder sb = new StringBuilder(256); GetClassName(c, sb, 256);
            if (wantClass == "" || sb.ToString() == wantClass) r.Add(c);
            return true;
        }, IntPtr.Zero);
        return r;
    }
}
'@
    $seen = @{}
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline -and -not (Test-Path $StopFile)) {
        foreach ($h in [DW]::Dialogs($TargetPid)) {
            if ($seen.ContainsKey($h)) { continue }
            $seen[$h] = $true
            $line = ('{0:HH:mm:ss.fff} DLG class={1} title={2} :: {3}' -f (Get-Date), [DW]::ClassName($h), [DW]::Title($h), (([DW]::Children($h, '')) -join ' | '))
            [IO.File]::AppendAllText($LogFile, $line + "`r`n", (New-Object System.Text.UTF8Encoding($false)))
            Start-Sleep -Milliseconds 300
            [void][DW]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)          # WM_CLOSE
            Start-Sleep -Milliseconds 600
            if ([DW]::IsWindow($h)) {
                foreach ($b in [DW]::OfClass($h, 'Button')) { [void][DW]::PostMessage($b, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) }   # BM_CLICK
            }
        }
        Start-Sleep -Milliseconds 250
    }
    exit 0
}

$repo = Split-Path -Parent $PSScriptRoot
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$work = Join-Path $env:TEMP 'opencode\cellref'

$script:ok = $true
$script:pass = 0
$script:skip = 0
$script:skipCritical = 0
$script:subDrive = $null
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; Write-Host "FAIL: $label" } else { $script:pass++; Write-Host "pass: $label" } }
# 跳过一项。$critical = 关键别名用例：被跳过时整体不算通过（RESULT: SKIP n、退出码 2）。
# 与别名无关的既有 skip（外部 COM 枚举不到加载项等）只计数，不影响退出码。
# 存到固定路径前先确认 Excel 还在静默模式：加载项会保存 / 恢复 DisplayAlerts，一旦把 True 还回来，
# SaveAs 就可能弹原生对话框落到桌面上（2026-12-09 21:46:52 那次 NUIDialog 的排查结论）。
# 这里既挡住（强制改回 False），也断言住（加载项漏还 True 会以 FAIL 暴露，而不是弹窗）。
function Save-Silent($wb, [string]$path) {
    try { if ([bool]$script:xl.DisplayAlerts) { $script:xl.DisplayAlerts = $false } } catch {}
    $wb.SaveAs($path, 51)
}
function Skip($label, [bool]$critical) {
    $script:skip++
    if ($critical) { $script:skipCritical++ }
    Write-Host "skip: $label"
}
function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class CR { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }'

function Start-Guard([uint32]$ProcId, [int]$Seconds) {
    if ($ProcId -eq 0) { return $null }
    $cmd = "Start-Sleep -Seconds $Seconds; if (Get-Process -Id $ProcId -ErrorAction SilentlyContinue) { Stop-Process -Id $ProcId -Force -ErrorAction SilentlyContinue }"
    return Start-Process -FilePath 'powershell.exe' -ArgumentList '-NoProfile', '-WindowStyle', 'Hidden', '-Command', $cmd -PassThru -WindowStyle Hidden
}
function Wait-Exit([uint32]$ProcId, [int]$Seconds) {
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        if (-not (Get-Process -Id $ProcId -ErrorAction SilentlyContinue)) { return $true }
        Start-Sleep -Seconds 1
    }
    return $false
}
$script:xl = $null
function RunX {
    # $xl.Run 按参数个数分发（COM 的 params 数组在 PowerShell 里不能直接展开）
    $a = @($args)
    switch ($a.Count) {
        1 { return $script:xl.Run($a[0]) }
        2 { return $script:xl.Run($a[0], $a[1]) }
        3 { return $script:xl.Run($a[0], $a[1], $a[2]) }
        4 { return $script:xl.Run($a[0], $a[1], $a[2], $a[3]) }
        5 { return $script:xl.Run($a[0], $a[1], $a[2], $a[3], $a[4]) }
        6 { return $script:xl.Run($a[0], $a[1], $a[2], $a[3], $a[4], $a[5]) }
        default { throw "RunX 参数个数不支持：$($a.Count)" }
    }
}

if (Test-Path $work) { Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue }
$fx = Join-Path $work '底稿 目录'
New-Item -ItemType Directory -Force $fx | Out-Null
$doc = Join-Path $fx '底稿T.xlsx'
$src = Join-Path $fx '源 工作簿.xlsx'
$log = Join-Path $work 'dialogs.log'; $stop = Join-Path $work 'stop.flag'

$procId = [uint32]0
$xl = $null; $guard = $null; $watchProc = $null
$wbS = $null; $wbT = $null; $wbU = $null; $wbO = $null
try {
    Check (Test-Path $xlam) "产物存在：$xlam"
    $xl = New-Object -ComObject Excel.Application
    $script:xl = $xl
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false
    $xl.EnableEvents = $false          # 默认关事件保持确定性；第 3 节验证真实事件时会短暂打开
    [void][CR]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    Write-Host "    测试实例 pid=$procId"
    $guard = Start-Guard $procId 600
    $watchProc = Start-Process -FilePath 'powershell.exe' -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', "`"$PSCommandPath`"", '-Watcher', '-TargetPid', $procId, '-LogFile', "`"$log`"", '-StopFile', "`"$stop`"", '-Seconds', 600 -PassThru -WindowStyle Hidden
    Start-Sleep -Milliseconds 800

    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run('AttachLink_Initialize')
    $addin = $null
    foreach ($w in $xl.Workbooks) { if ([string]$w.FullName -ieq $xlam) { $addin = $w } }

    # ---------- 夹具 ----------
    $wbS = $xl.Workbooks.Add()
    $sh = $wbS.Worksheets.Item(1); $sh.Name = '序时账'
    $sh.Range('B2').Value2 = '银行存款'
    $sh.Range('C5').Value2 = 1234567.89; $sh.Range('C5').NumberFormat = '#,##0.00'
    $sh.Range('D5').Value2 = 46360; $sh.Range('D5').NumberFormat = 'yyyy-mm-dd'
    $sh.Range('E5').Value2 = '备注：引用选定单元格预览'
    $sh.Range('A3').NumberFormat = '@'; $sh.Range('A3').Value2 = '0012'
    $sh.Range('G7').Formula = '=1/0'
    $sh.Range('H2').Value2 = "第一行`n第二行"
    $sh.Range('J2:K3').Merge(); $sh.Range('J2').Value2 = '合并格内容'
    $sh.Range('L2').Value2 = ('长' * 250)
    for ($i = 1; $i -le 100; $i++) {
        $s = $wbS.Worksheets.Add([Type]::Missing, $wbS.Worksheets.Item($wbS.Worksheets.Count))
        $s.Name = "表$i"
        Release-Com $s
    }
    $ap = $wbS.Worksheets.Add([Type]::Missing, $wbS.Worksheets.Item($wbS.Worksheets.Count)); $ap.Name = "O'Neil"; $ap.Range('B2').Value2 = 'apostrophe sheet'
    $sh.Activate()
    Save-Silent $wbS $src
    Check ($wbS.Worksheets.Count -eq 102) "源工作簿夹具有 102 张工作表（实际 $($wbS.Worksheets.Count)）"

    $wbT = $xl.Workbooks.Add()
    $wsT = $wbT.Worksheets.Item(1); $wsT.Name = '底稿表'
    $wsT.Range('A1').Value2 = '目标底稿'
    $wsT.Range('H9').Formula = '=1+1'
    $wsT.Columns.Item(8).ColumnWidth = 26
    $wsT.Activate()
    Save-Silent $wbT $doc
    $wbU = $xl.Workbooks.Add()          # 未保存的工作簿

    # ---------- 1. SnapshotText ----------
    '=== 1. 单元格内容快照 ==='
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('C5')) -eq '1,234,567.89') '数值按单元格格式（1,234,567.89）'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('D5')) -eq '2026-12-04') '日期按单元格格式（2026-12-04）'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('E5')) -eq '备注：引用选定单元格预览') '文本原样'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('A3')) -eq '0012') '文本格式的前导零不丢（0012）'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('F9')) -eq '') '空单元格返回空串'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('G7')) -eq '#DIV/0!') '错误值原样（#DIV/0!）'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('K3')) -eq '合并格内容') '合并格取左上角内容'
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('H2')) -eq '第一行 第二行') '多行文本压成一行'
    $long = [string](RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('L2'))
    Check ($long.Length -eq 200 -and $long.EndsWith('…')) "超长内容截断到 200 字并加省略号（实际长度 $($long.Length)）"
    # 2026-12-08 用户实测后定：会计格式的 * 填充会带出一串空格 -> 首尾空白去掉（中间空格保留）；只有空白的格子按空格子处理
    $sh.Range('M5').Value2 = 3501474.7
    $sh.Range('M5').NumberFormat = '_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * "-"??_ ;_ @_ '
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('M5')) -eq '3,501,474.70') '会计格式：去掉首尾的填充空格（3,501,474.70）'
    $sh.Range('M6').Value2 = '  中间 空格 ' + [char]0x3000
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('M6')) -eq '中间 空格') '文本：去掉首尾空白（含全角空格），中间空格保留'
    $sh.Range('M7').Value2 = '   ' + [char]0x3000 + [char]0xA0
    Check ((RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('M7')) -eq '') '只有空白的单元格按空格子处理（返回空串）'

    # ---------- 2. WriteCellRef ----------
    '=== 2. 写入单元格（超链接快照）==='
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H2') $wbS '序时账' '$C$5')
    Check ($res -like '已写入：*') "写入成功返回「已写入：…」（实际：$($res.Split([char]10)[0])）"
    $h = $wsT.Range('H2')
    Check ($h.Hyperlinks.Count -eq 1) '目标格有一个超链接'
    Check ([string]$h.Hyperlinks.Item(1).Address -eq $src) "超链接地址 = 源工作簿完整路径（含中文和空格；实际 $($h.Hyperlinks.Item(1).Address)）"
    Check ([string]$h.Hyperlinks.Item(1).SubAddress -eq "'序时账'!`$C`$5") "子地址 = '序时账'!`$C`$5（实际 $($h.Hyperlinks.Item(1).SubAddress)）"
    Check (([double]$h.Value2 -eq 1234567.89) -and ([string]$h.NumberFormat -eq '#,##0.00')) '数值连同数字格式一起照搬（Value2=1234567.89，#,##0.00）'
    Release-Com $h

    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H3') $wbS '序时账' '$A$3')
    $h = $wsT.Range('H3')
    Check (($res -like '已写入：*') -and ([string]$h.Value2 -eq '0012') -and ([string]$h.NumberFormat -eq '@')) '文本按文本写入，前导零不丢（0012）'
    Release-Com $h

    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H4') $wbS '序时账' '$D$5')
    $h = $wsT.Range('H4')
    Check (($res -like '已写入：*') -and ([double]$h.Value2 -eq 46360) -and ([string]$h.NumberFormat -eq 'yyyy-mm-dd')) '日期连同格式照搬（2026-12-04）'
    Release-Com $h

    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H5') $wbS "O'Neil" '$B$2')
    $h = $wsT.Range('H5')
    Check (($res -like '已写入：*') -and ([string]$h.Hyperlinks.Item(1).SubAddress -eq "'O''Neil'!`$B`$2")) "表名含单引号时双写（实际 $($h.Hyperlinks.Item(1).SubAddress)）"
    Release-Com $h

    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H2') $wbS '序时账' '$E$5')
    $h = $wsT.Range('H2')
    Check (($res -like '已写入：*') -and ($h.Hyperlinks.Count -eq 1) -and ([string]$h.Value2 -eq '备注：引用选定单元格预览')) '目标格已有链接时替换，仍是一格一链'
    Release-Com $h

    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H6') $wbS '序时账' '$L$2')
    $h = $wsT.Range('H6')
    Check (($res -like '已写入：*') -and (([string]$h.Value2).Length -eq 200)) "超长内容写入 200 字（实际 $(([string]$h.Value2).Length)）"
    Release-Com $h

    '=== 2b. 写入单元格（外部引用公式，可切换形式）==='
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H7') $wbS '序时账' '$C$5' 'formula')
    $h = $wsT.Range('H7')
    $fTxt = [string]$h.Formula
    Check (($res -like '已写入：*') -and ($fTxt.StartsWith('=') -and ($fTxt -like '*[[]源 工作簿.xlsx]*$C$5*'))) "外部引用公式正确（实际 $fTxt）"
    Check ([double]$h.Value2 -eq 1234567.89) '外部引用公式取到源值'
    Release-Com $h

    # 底稿在另一个目录（路径带空格）：外部引用公式要带完整路径，同样要合法
    $fx2 = Join-Path $work '另一个 目录'
    New-Item -ItemType Directory -Force $fx2 | Out-Null
    $wbO = $xl.Workbooks.Add(); $wsO = $wbO.Worksheets.Item(1); $wsO.Name = '底稿O'
    Save-Silent $wbO (Join-Path $fx2 '底稿O.xlsx')
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsO.Range('B2') $wbS '序时账' '$C$5' 'formula')
    $h = $wsO.Range('B2')
    Check (($res -like '已写入：*') -and ([double]$h.Value2 -eq 1234567.89)) "不同目录的底稿也能写入外部引用公式（$([string]$h.Formula -replace "`r`n", ' ')）"
    Release-Com $h
    $wbO.Close($false); Release-Com $wbO; $wbO = $null
    Release-Com $wsO
    '=== 2c. 各道保护（返回「失败：…」，目标不被改动）==='
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $null $wbS '序时账' '$C$5')
    Check ($res -eq '失败：未提供目标单元格。') "未提供目标：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $null '序时账' '$C$5')
    Check ($res -eq '失败：未提供源工作簿。') "未提供源：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $wbT '底稿表' '$A$1')
    Check ($res -eq '失败：不能引用当前底稿自身的单元格。') "引用底稿自身：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $wbU 'Sheet1' '$A$1')
    Check ($res -eq '失败：源工作簿尚未保存，请先保存源工作簿。') "源未保存：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $wbS '不存在的表' '$A$1')
    Check ($res -eq '失败：找不到源单元格（工作表或单元格地址无效）。') "工作表无效：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $wbS '序时账' '$F$9')
    Check ($res -eq '失败：源单元格为空，未写入。') "源单元格为空：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H9') $wbS '序时账' '$C$5')
    Check (($res -eq '失败：目标单元格含有公式，未覆盖。') -and ([string]$wsT.Range('H9').Formula -eq '=1+1')) "目标含公式不覆盖：$res"
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wbU.Worksheets.Item(1).Range('B2') $wbS '序时账' '$C$5')
    Check ($res -like '失败：当前底稿尚未保存*') "目标底稿未保存：$res"
    if ($null -ne $addin) {
        $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $addin.Worksheets.Item(1).Range('B5') $wbS '序时账' '$C$5')
        Check ($res -eq '失败：目标单元格不在可编辑的底稿里。') "目标在加载项里：$res"
        $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $addin 'Sheet1' '$A$1')
        Check ($res -eq '失败：源工作簿不可引用。') "源是加载项：$res"
    } else { Skip '外部 COM 枚举不到加载项工作簿，跳过「加载项自身」两条' $false }
    $wsT.Protect()
    $res = [string](RunX 'AttachLinkCellRef_WriteCellRef' $wsT.Range('H10') $wbS '序时账' '$C$5')
    $wsT.Unprotect()
    Check ($res -eq '失败：目标单元格已被锁定（工作表受保护），未写入。') "目标被锁定：$res"
    Check ([string]$wsT.Range('H10').Value2 -eq '') '以上失败都没有改动目标单元格 H10'

    # 选中单元格（带诊断）：先激活工作簿和工作表，失败时重试，仍失败则打印现场再抛出。
function Sel($ws, $addr) {
    $book = $ws.Parent
    for ($i = 1; $i -le 3; $i++) {
        try {
            [void]$book.Activate(); [void]$ws.Activate()
            $ws.Range($addr).Select()
            if ($i -gt 1) { Write-Host "    Select 重试后成功：$addr" }
            return
        } catch {
            if ($i -eq 3) {
                $diag = ''
                foreach ($e in @(@{ n = 'activeBook'; v = { $script:xl.ActiveWorkbook.Name } }, @{ n = 'activeSheet'; v = { $script:xl.ActiveSheet.Name } }, @{ n = 'protect'; v = { $ws.ProtectContents } }, @{ n = 'bookWindows'; v = { $book.Windows.Count } }, @{ n = 'visible'; v = { $script:xl.Visible } }, @{ n = 'activeWindow'; v = { $script:xl.ActiveWindow.Caption } })) {
                    try { $diag += (' {0}=[{1}]' -f $e.n, (& $e.v)) } catch { $diag += (' {0}=ERR' -f $e.n) }
                }
                Write-Host "    Select 失败诊断：$addr$diag"
                throw
            }
            Start-Sleep -Milliseconds 500
        }
    }
}

    # ---------- 3. 拾取流程（实时预览 + 引导）----------
    # 功能区预览两行：内容行（AttachLinkCellRef_ContentText）= 源格内容 +「← 取自 → 写到」；
    #               提示行（AttachLinkCellRef_TipText）= 下一步指引；有结果 / 提醒（√ / ！ 开头）时换成那一条。
    # 本节逐条核对「消息去向」：每一处给用户看的提醒和回执都必须显示在提示行（原先分散在目标行 / 内容行）。
    '=== 3. 拾取流程（实时预览：监听类 → OnSheetSelection / OnSheetActivate；两行文案：内容 / 提示；消息去向）==='
    $FW = [string][char]0x3000          # 全角空格：功能区两行的固定前缀对齐
    $SEP = ' ' + [char]0x203A + ' '     # 「 › 」
    $ARROW_L = [string][char]0x2190; $ARROW_R = [string][char]0x2192     # ← →
    $SRCW = '源 工作簿.xlsx' + $SEP     # 行内的源工作簿名（工作簿名 › ）
    function L1([string]$s) { return '内容' + $FW + $s }
    function L2([string]$s) { return '提示' + $FW + $s }
    function Route([string]$from, [string]$to) { return $FW + $ARROW_L + ' ' + $from + $FW + $ARROW_R + ' ' + $to }
    function Con() { return [string](RunX 'AttachLinkCellRef_ContentText') }
    function Tip() { return [string](RunX 'AttachLinkCellRef_TipText') }
    function ConTip() { return [string](RunX 'AttachLinkCellRef_ContentTip') }
    function TipTip() { return [string](RunX 'AttachLinkCellRef_TipTip') }
    function St() { return [string](RunX 'AttachLinkCellRef_State') }
    function DW([string]$s) {
        # 与 VBA 的 DispW 同口径：全角 1，字母数字 0.6，其余半角 0.4
        $w = 0.0
        foreach ($ch in $s.ToCharArray()) {
            $n = [int]$ch
            if ($n -gt 255) { $w += 1 }
            elseif (($n -ge 48 -and $n -le 57) -or ($n -ge 65 -and $n -le 90) -or ($n -ge 97 -and $n -le 122)) { $w += 0.6 }
            else { $w += 0.4 }
        }
        return $w
    }
    $IDLE_TIP = '选中要写入的格子，点「拾取单元格」'
    $CANCEL_TIP = L2 '！ 目标底稿已关闭，拾取已取消。再点「拾取单元格」继续'

    # 空闲：内容行说明状态，提示行是「从哪开始」的指引
    [void]$wbT.Activate(); [void]$wsT.Activate()
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound'))) '初始：未拾取、没有监听'
    Check ((Con) -eq (L1 '—（还没开始拾取）')) "空闲内容行（实际：$(Con)）"
    Check ((Tip) -eq (L2 $IDLE_TIP)) "空闲提示行：第一步指引（实际：$(Tip)）"
    Check ((TipTip) -eq '还没开始拾取。') "空闲提示行的屏幕提示（实际：$(TipTip)）"
    Check ((ConTip) -like '*内容快照*') '空闲内容行的屏幕提示说明写入的是内容快照'
    Check ((St) -notlike '*msgline=*') 'State 不再输出 msgline（提醒不再分「写到哪一行」）'
    Check ([string](RunX 'AttachLinkCellRef_PickLabel') -eq '拾取单元格') '拾取开关的文字是「拾取单元格」'
    Check ([string](RunX 'AttachLinkCellRef_PickScreentip') -like '拾取单元格*') '拾取开关的屏幕提示说明它做什么'

    # 功能区接线（运行期）：隐藏实例不装载功能区，而 Application.Run 不能把 ByRef 参数带回来，所以经
    # AttachLinkRibbon_TestCallback(回调名, 控件 id) 按控件 id 取值，证明标记里的 AttachLink.CellRef.CopyLabel / .PasteLabel
    # 确实取到两行文字和各自的屏幕提示（customUI.xml ↔ Ribbon.bas ↔ CellRef.bas 接在一起）
    function WireText([string]$proc, [string]$ctlId) {
        # 返回 "OK <回调名> => <文字>" 里 <文字> 的部分；不是这个形状（ERR …）时原样带回并加 ! 前缀
        $s = [string](RunX 'AttachLinkRibbon_TestCallback' $proc $ctlId)
        $p = 'OK ' + $proc + ' => '
        if ($s.StartsWith($p)) { return $s.Substring($p.Length) }
        return '!' + $s
    }
    $TIP_TITLE_C = '内容预览（' + $ARROW_L + ' 取自哪个源格子' + $FW + $ARROW_R + ' 写到哪个目标格）'
    $TIP_TITLE_T = '提示（下一步怎么做，或最近一次写入的结果）'
    Check (((WireText 'AttachLinkRibbon_GetLabel' 'AttachLink.CellRef.CopyLabel') -eq (Con)) -and ((WireText 'AttachLinkRibbon_GetLabel' 'AttachLink.CellRef.PasteLabel') -eq (Tip))) 'getLabel：AttachLink.CellRef.CopyLabel = 内容行、AttachLink.CellRef.PasteLabel = 提示行'
    Check (((WireText 'AttachLinkRibbon_GetScreentip' 'AttachLink.CellRef.CopyLabel') -eq $TIP_TITLE_C) -and ((WireText 'AttachLinkRibbon_GetScreentip' 'AttachLink.CellRef.PasteLabel') -eq $TIP_TITLE_T)) 'getScreentip：两行各自的标题'
    Check (((WireText 'AttachLinkRibbon_GetSupertip' 'AttachLink.CellRef.CopyLabel') -eq (ConTip)) -and ((WireText 'AttachLinkRibbon_GetSupertip' 'AttachLink.CellRef.PasteLabel') -eq (TipTip))) 'getSupertip：两行各自的完整信息'
    Check (((WireText 'AttachLinkRibbon_GetLabel' 'AttachLink.NoSuchControl') -eq '') -and ((WireText 'AttachLinkRibbon_GetSupertip' 'AttachLink.NoSuchControl') -eq '')) '别的控件 id 不会串到这两行（返回空串）'
    Check (((WireText 'AttachLinkRibbon_GetLabel' 'AttachLink.CellRef.Pick') -eq '拾取单元格') -and ((WireText 'AttachLinkRibbon_GetScreentip' 'AttachLink.CellRef.Pick') -eq ([string](RunX 'AttachLinkCellRef_PickScreentip')))) '拾取开关（AttachLink.CellRef.Pick）的文字和屏幕提示走同一套分发'

    # 开始拾取：绑定监听；还没打开源工作簿时是指引
    Sel $wsT 'J1:J3'
    $r = RunX 'AttachLinkCellRef_StartPick'
    Check ($r -eq $true) 'StartPick 返回 True'
    Check (RunX 'AttachLinkCellRef_IsPicking') '拾取中 IsPicking=True'
    Check (RunX 'AttachLinkCellRef_ListenerBound') '拾取开始即绑定监听（AttachLinkPickListener）'
    Check (-not (RunX 'AttachLinkCellRef_HasSource')) '还没有点选源格 HasSource=False'
    Check ((Con) -eq (L1 '—')) "还没点选源格：内容行只有「—」（实际：$(Con)）"
    Check ((Tip) -eq (L2 '打开或切到源工作簿；写入 底稿表!J1（1/3）')) "提示行：怎么打开源工作簿 + 当前目标 底稿表!J1（1/3）（实际：$(Tip)）"
    Check ([string](RunX 'AttachLinkCellRef_PickLabel') -eq '结束拾取') '拾取开关的文字变为「结束拾取」'
    Check ([string](RunX 'AttachLinkCellRef_PickScreentip') -like '结束拾取*') '拾取开关的屏幕提示以「结束拾取」开头（说明怎么结束）'
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([string]$wsT.Range('J1').Value2 -eq '') -and ((St) -like '*index=1;*')) '没点选源格就点「插入引用」（人在底稿）：不写入'
    Check ((Tip) -eq (L2 '打开或切到源工作簿；写入 底稿表!J1（1/3）')) '没点选源格就点「插入引用」：提示行仍是「怎么打开源工作簿」的指引'

    # 打开源工作簿（走 OpenSource 的后半段 UseSource：已打开的工作簿直接定为源）
    $r = RunX 'AttachLinkCellRef_UseSource' $wbS
    Check ($r -eq $true) '把已打开的工作簿定为源（UseSource）'
    $st = St
    Check (($st -like '*src=源 工作簿.xlsx;*') -and ($st -like '*opened=;*')) "定为源后还没点选：只记工作簿、不记格子；已打开的工作簿不算「我们打开的」（$st）"
    Check ((Con) -eq (L1 '—')) "打开源后、用户还没点选：内容行只有「—」，不把当时的活动格子当源格（实际：$(Con)）"
    Check ((Tip) -eq (L2 '在源工作簿里点选要引用的格子；写入 底稿表!J1（1/3）')) "打开源后提示行：去点格子 + 当前目标（实际：$(Tip)）"
    Check (-not (RunX 'AttachLinkCellRef_HasSource')) '仍未点选 HasSource=False'

    # 用户真的点了格子：真实 SelectionChange 经监听类进来，立刻显示源格和内容
    $xl.EnableEvents = $true
    Sel $sh 'C5'
    $xl.EnableEvents = $false
    Check ((Con) -eq (L1 ('1,234,567.89' + (Route ($SRCW + '序时账!C5') '底稿表!J1（1/3）')))) "点选后内容行：1,234,567.89 ← 源 工作簿.xlsx › 序时账!C5 → 底稿表!J1（1/3）（实际：$(Con)）"
    Check ((Tip) -eq (L2 '点「插入引用」写入 底稿表!J1（1/3）')) "点选后提示行：下一步（实际：$(Tip)）"
    Check (RunX 'AttachLinkCellRef_HasSource') '点选后 HasSource=True'
    $tip = ConTip
    Check (($tip -like '*内容（源格子里显示的内容）：*1,234,567.89*') -and $tip.Contains($src) -and ($tip -like '*取自：*序时账!C5*') -and $tip.Contains($doc) -and ($tip -like '*写到：*底稿表!J1（1/3）')) "内容行屏幕提示有完整内容、取自（源完整路径 + 序时账!C5）、写到（底稿完整路径 + 目标格）（$($tip -replace "`r`n", ' / ')）"
    $tip = TipTip
    Check (($tip -like '*底稿：*') -and $tip.Contains($doc) -and ($tip -like '*当前目标：底稿表!J1（1/3）*') -and ($tip -like '*源格子：*') -and $tip.Contains($src) -and ($tip -like '*序时账!C5')) "提示行屏幕提示有底稿完整路径、当前目标格、源格子完整路径（$($tip -replace "`r`n", ' / ')）"

    # 换工作表：真实 SheetActivate（+ 选中）经监听类进来
    $sh3 = $wbS.Worksheets.Item('表3')
    $xl.EnableEvents = $true
    Sel $sh3 'A1'
    $xl.EnableEvents = $false
    Check ((Con) -eq (L1 ('（空格子，不能引用）' + (Route ($SRCW + '表3!A1') '底稿表!J1（1/3）')))) "换到 表3!A1（空格子）：内容行说明空格子，并带出是哪个源格（实际：$(Con)）"
    Check ((Tip) -eq (L2 '空格子不能引用；写入 底稿表!J1（1/3）')) "空格子的指引（实际：$(Tip)）"
    Check ((ConTip) -like '*（空格子）*') '空格子时内容行屏幕提示写明（空格子）'
    Check (((WireText 'AttachLinkRibbon_GetLabel' 'AttachLink.CellRef.CopyLabel') -eq (Con)) -and ((WireText 'AttachLinkRibbon_GetLabel' 'AttachLink.CellRef.PasteLabel') -eq (Tip)) -and ((WireText 'AttachLinkRibbon_GetSupertip' 'AttachLink.CellRef.PasteLabel') -eq (TipTip))) 'getLabel / getSupertip 在拾取中随状态变化（与两行文字函数一致）'

    # 事件关着时直接调用事件处理（确定性路径）：点别的格子就换；底稿自己的选区 / 工作表激活不算
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('E5')
    Check ((Con) -eq (L1 ('备注：引用选定单元格预览' + (Route ($SRCW + '序时账!E5') '底稿表!J1（1/3）')))) '点别的格子就换（E5）'
    Check ((Tip) -eq (L2 '点「插入引用」写入 底稿表!J1（1/3）')) '点有内容的格子后，提示行回到「点「插入引用」写入」'
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $wsT $wsT.Range('J2')
    $null = RunX 'AttachLinkCellRef_OnSheetActivate' $wsT
    Check ((Con) -eq (L1 ('备注：引用选定单元格预览' + (Route ($SRCW + '序时账!E5') '底稿表!J1（1/3）')))) '底稿自己的选区 / 工作表激活不改变源'
    $null = RunX 'AttachLinkCellRef_OnSheetActivate' $sh3
    Check ((Con) -eq (L1 ('（空格子，不能引用）' + (Route ($SRCW + '表3!A1') '底稿表!J1（1/3）')))) "换到另一张表（直接调用 OnSheetActivate）：新表的活动格子成为当前源格（实际：$(Con)）"
    $null = RunX 'AttachLinkCellRef_OnSheetActivate' $sh3
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('E5')

    # 只「切到」另一个工作簿不改源（2026-12-11 用户反馈）：工作表激活带出来的切换只提示；真的点了格子才换源
    $shU0 = $wbU.Worksheets.Item(1)
    $null = RunX 'AttachLinkCellRef_OnSheetActivate' $shU0
    $st = St
    Check (($st -like '*src=源 工作簿.xlsx!序时账E5;*') -and ((Tip) -eq (L2 ('！ 已切到「' + $wbU.Name + '」；点它的格子才会换成新源')))) "只切到别的工作簿：源不变，只提示（$st / $(Tip)）"
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $shU0 $shU0.Range('A1')
    $st = St
    Check ($st -like ('*src=' + $wbU.Name + '!' + $shU0.Name + 'A1;*')) "真的点了别的工作簿的格子：才换成新源（$st）"
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('E5')

    # 在底稿里点「插入引用」：写进第 1 个目标 J1；回执和提醒都显示在提示行
    [void]$wbT.Activate(); [void]$wsT.Activate(); [void]$wsT.Range('J2').Select()
    $null = RunX 'AttachLinkCellRef_Insert'
    # 紧接着再点一次（0.6 秒内）：按连点处理，不写下一格，提示行说明
    $null = RunX 'AttachLinkCellRef_Insert'
    $stGuard = St
    Check (([string]$wsT.Range('J2').Value2 -eq '') -and ($stGuard -like '*msg=！ 刚写过一格*') -and ($stGuard -notlike '*msgline=*')) "写入后 0.6 秒内再点：不连写，提示「刚写入一格」（$stGuard）"
    $h = $wsT.Range('J1')
    Check ((([string]$h.Value2 -eq '备注：引用选定单元格预览')) -and ($h.Hyperlinks.Count -eq 1)) '在底稿里点「插入引用」：写进第 1 个目标 J1'
    Release-Com $h
    $st = St
    Check ($st -like '*index=2;*') "写完指向第 2 个目标（$st）"
    Check ((Tip) -eq (L2 '！ 刚写过一格，稍等再点')) "提醒显示在提示行（实际：$(Tip)）"
    $tip = TipTip
    Check (($tip -like '！ 刚写过一格*') -and ($tip -like '*底稿：*') -and ($tip -like '*当前目标：底稿表!J2（2/3）*')) "提醒的同时，提示行的屏幕提示里仍能查到当前目标格（$($tip -replace "`r`n", ' / ')）"
    Check ((Con) -eq (L1 ('备注：引用选定单元格预览' + (Route ($SRCW + '序时账!E5') '底稿表!J2（2/3）')))) '提醒不挤掉内容行；内容行里的目标换成第 2 个'
    Start-Sleep -Milliseconds 700      # 越过防双击的 0.6 秒

    # 两步确认：当前位置（D5）和功能区显示的（E5）不是同一个格子——第一次只显示，再点一次才写
    Sel $sh 'D5'
    $null = RunX 'AttachLinkCellRef_Insert'
    Check ([string]$wsT.Range('J2').Value2 -eq '') '当前位置和显示的不一致：第一次点「插入引用」只显示、不写入'
    Check ((Con) -eq (L1 ('2026-12-04' + (Route ($SRCW + '序时账!D5') '底稿表!J2（2/3）')))) "内容行显示当前格子 D5 和它的内容（实际：$(Con)）"
    Check ((Tip) -eq (L2 '已选中此格，再点「插入引用」')) "提示行提示再点一次（实际：$(Tip)）"
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([string]$wsT.Range('J2').Text -eq '2026-12-04') -and ($wsT.Range('J2').Hyperlinks.Count -eq 1)) '再点一次：写进第 2 个目标 J2（日期连同显示格式）'
    $st = St
    Check (($st -like '*index=3;*') -and ($st -like '*msg=√ 底稿表!J2 已写入;*') -and ($st -notlike '*msgline=*')) "写入后回执 √ 记在提示行（$st）"
    Check ((Tip) -eq (L2 '√ 底稿表!J2 已写入')) "提示行：回执（实际：$(Tip)）"
    Check ((Con) -eq (L1 ('2026-12-04' + (Route ($SRCW + '序时账!D5') '底稿表!J3（3/3）')))) "内容行：下一个目标 底稿表!J3（3/3）（实际：$(Con)）"
    Start-Sleep -Milliseconds 700

    # 第 3 个目标：写完最后一块 → 自动结束、监听释放；提示行 = 回执 + 写了哪些格子 + 怎么继续；已打开的工作簿不被关闭
    Sel $sh 'C5'
    $null = RunX 'AttachLinkCellRef_Insert'
    Check ((Tip) -eq (L2 '已选中此格，再点「插入引用」')) '第 3 个目标前同样是两步确认'
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([double]$wsT.Range('J3').Value2 -eq 1234567.89)) '写进第 3 个目标 J3'
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound'))) '整批写完自动结束拾取，监听释放'
    Check ((Con) -eq (L1 '—（这一批已写完）')) "结束后的内容行（实际：$(Con)）"
    Check ((Tip) -eq (L2 ('√ 已全部写完：底稿T.xlsx' + $SEP + '底稿表!J1:J3。再点「拾取单元格」继续'))) "结束后的提示行：回执 + 写了哪些格子 + 怎么继续（实际：$(Tip)）"
    $tip = TipTip
    Check (($tip -like '*这一批写入的格子：底稿T.xlsx › 底稿表!J1:J3*') -and ($tip -like '*√ 已全部写完*') -and ($tip -like '*再点「拾取单元格」继续。*')) "结束后的屏幕提示（$($tip -replace "`r`n", ' / ')）"
    Check ([string](RunX 'AttachLinkCellRef_PickLabel') -eq '拾取单元格') '拾取开关的文字恢复「拾取单元格」'
    # 结束拾取后自动回到底稿的目标区域（2026-12-11 用户反馈）：激活底稿、选中这一批目标格
    $act = ''
    try { $act = [string]$xl.ActiveWorkbook.Name } catch {}
    $selAddr = ''
    try { $selAddr = [string]$xl.Selection.Address() } catch {}
    Check ($act -eq [string]$wbT.Name) "整批写完：自动回到底稿（实际在 $act）"
    Check ($selAddr -eq '$J$1:$J$3') "整批写完：选中这一批写入的目标格（实际 $selAddr）"
    Check ([string]$wbS.Name -eq '源 工作簿.xlsx') '用户自己打开的源工作簿不会被关闭'
    Start-Sleep -Milliseconds 700      # 越过防双击的 0.6 秒

    # 目标已有内容：在源工作簿里不写，提示在提示行；回到底稿才允许覆盖
    $wsT.Range('K1').Value2 = '原有内容'
    Sel $wsT 'K1'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_UseSource' $wbS
    Sel $sh 'C5'
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('C5')
    $null = RunX 'AttachLinkCellRef_Insert'
    Check ([string]$wsT.Range('K1').Value2 -eq '原有内容') '目标已有内容时，在源工作簿里不写'
    Check ((Tip) -eq (L2 '！ 目标 底稿表!K1 已有内容，回底稿再点一次可覆盖')) "提示行：回底稿确认（实际：$(Tip)）"
    [void]$wbT.Activate(); [void]$wsT.Activate(); [void]$wsT.Range('K1').Select()
    $null = RunX 'AttachLinkCellRef_Insert'
    Check ([double]$wsT.Range('K1').Value2 -eq 1234567.89) '回到底稿再点：允许覆盖'
    Check (-not (RunX 'AttachLinkCellRef_IsPicking')) '单格目标写完自动结束'
    Check ((Tip) -eq (L2 ('√ 已全部写完：底稿T.xlsx' + $SEP + '底稿表!K1。再点「拾取单元格」继续'))) "单格写完的提示行（实际：$(Tip)）"
    Start-Sleep -Milliseconds 700

    # 软失败（不弹框，只写在提示行）：目标格含公式 / 目标格被锁定（工作表受保护）
    Sel $wsT 'H9'                                       # H9 里是公式 =1+1
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_UseSource' $wbS
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('C5')
    [void]$wbT.Activate(); [void]$wsT.Activate(); [void]$wsT.Range('H9').Select()
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([string]$wsT.Range('H9').Formula -eq '=1+1') -and ((Tip) -eq (L2 '！ 目标单元格含有公式，未覆盖。'))) "目标含公式（人在底稿）：不写入，提示行说明（实际：$(Tip)）"
    $null = RunX 'AttachLinkCellRef_Cancel'
    $wsT.Protect()
    try {
        $wsT.Range('H10').Select()
        $null = RunX 'AttachLinkCellRef_StartPick'
        Check ((Tip) -eq (L2 '打开或切到源工作簿；写入 底稿表!H10')) "受保护的工作表上也能开始拾取（实际：$(Tip)）"
        $null = RunX 'AttachLinkCellRef_UseSource' $wbS
        $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('C5')
        [void]$wbT.Activate(); [void]$wsT.Activate(); [void]$wsT.Range('H10').Select()
        $null = RunX 'AttachLinkCellRef_Insert'
        Check (([string]$wsT.Range('H10').Value2 -eq '') -and ((Tip) -eq (L2 '！ 目标单元格已被锁定（工作表受保护），未写入。'))) "目标被锁定（工作表受保护）：不写入，提示行说明（实际：$(Tip)）"
    } catch { Check $false ('受保护底稿的用例执行异常：' + $_.Exception.Message.Split("`n")[0]) }
    $wsT.Unprotect()
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 源格子是空的：内容行自己说明（并带出是哪个源格），提示行说下一步；不弹框、不写入
    Sel $wsT 'J5'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_UseSource' $wbS
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('F9')
    Check ((Con) -eq (L1 ('（空格子，不能引用）' + (Route ($SRCW + '序时账!F9') '底稿表!J5')))) "空格子：内容行说明原因并带出源格（实际：$(Con)）"
    [void]$wbT.Activate(); [void]$wsT.Activate()
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([string]$wsT.Range('J5').Value2 -eq '') -and ((Tip) -eq (L2 '空格子不能引用；写入 底稿表!J5'))) "空格子：不写入、不弹框，提示行说明原因（实际：$(Tip)）"

    # 超长内容：行内截断（最宽 56 个全角字），先保住「← 取自 → 写到」，全文在屏幕提示里
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('L2')
    $c = Con; $dw = DW $c
    $routeExp = Route ($SRCW + '序时账!L2') '底稿表!J5'
    Check ($c.StartsWith('内容') -and $c.Contains('…' + $routeExp) -and ($dw -gt 54) -and ($dw -le 56.01)) "超长内容在行内截断（… 结尾），末尾仍是完整的「← 取自 → 写到」（显示宽度 $dw）"
    $tip = ConTip
    $full = [string](RunX 'AttachLinkCellRef_SnapshotText' $sh.Range('L2'))
    Check ($full.Length -eq 200 -and $tip.Contains($full) -and ($tip -like '*取自：*序时账!L2*')) "全文（$($full.Length) 字）在内容行的屏幕提示里，并带完整路径（提示共 $($tip.Length) 字）"
    $null = RunX 'AttachLinkCellRef_Cancel'
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound'))) 'Cancel 结束拾取并释放监听'
    Check (((Con) -eq (L1 '—（还没开始拾取）')) -and ((Tip) -eq (L2 $IDLE_TIP))) "Cancel 后回到空闲指引（$(Con) / $(Tip)）"

    # 空闲时人在别的工作簿里点「插入引用」（2026-12-11 用户反馈）：不把引用区换成当时活动的那本
    $shU1 = $wbU.Worksheets.Item(1)
    Sel $shU1 'A1'
    $null = RunX 'AttachLinkCellRef_Insert'
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound'))) '空闲时在别的工作簿里点「插入引用」：不会悄悄开始拾取'
    Check ((Tip) -eq (L2 ('！ 上次的底稿是「' + $wbT.Name + '」；当前不在底稿里。再点「拾取单元格」继续'))) "空闲时在别的工作簿里点「插入引用」：提示先回底稿或显式重新拾取（实际：$(Tip)）"

    # 不能把底稿自己定为源 / 加载项不能当源：拒绝理由在提示行
    Sel $wsT 'J6'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = RunX 'AttachLinkCellRef_UseSource' $wbT
    Check (($r -eq $false) -and ((Tip) -eq (L2 '！ 不能引用当前底稿自身，请换一份工作簿'))) "把底稿自己定为源：拒绝并在提示行说明（实际：$(Tip)）"
    if ($null -ne $addin) {
        $r = RunX 'AttachLinkCellRef_UseSource' $addin
        Check (($r -eq $false) -and ((Tip) -eq (L2 '！ 所选文件不是可引用的工作簿'))) "把加载项定为源：拒绝并在提示行说明（实际：$(Tip)）"
    } else { Skip '外部 COM 枚举不到加载项工作簿，跳过「加载项不能当源」' $false }
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 未保存的工作簿当源：可以先定为源，点它的格子时拒绝，理由在提示行
    $shU = $wbU.Worksheets.Item(1)
    $shU.Range('A1').Value2 = '未保存的内容'
    Sel $wsT 'J6'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = RunX 'AttachLinkCellRef_UseSource' $wbU
    Check ($r -eq $true) '未保存的工作簿可以先定为源（UseSource 返回 True）'
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $shU $shU.Range('A1')
    Check ((Tip) -eq (L2 '！ 源工作簿尚未保存，不能引用')) "未保存的源工作簿：提示行说明（实际：$(Tip)）"
    Check ((Con) -eq (L1 ('未保存的内容' + (Route ([string]$wbU.Name + $SEP + 'Sheet1!A1') '底稿表!J6')))) "未保存的源工作簿：内容行照常显示内容（实际：$(Con)）"
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 当前位置读不到格子（源工作簿里激活的是图表工作表）：点「插入引用」只提示，不写入；
    # 选区事件报上来的是图表工作表：同样拒绝。两条的理由都在提示行
    Sel $wsT 'J6'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_UseSource' $wbS
    $chartSh = $wbS.Sheets.Add([Type]::Missing, [Type]::Missing, [Type]::Missing, 3)      # 3 = xlChartSheet
    [void]$chartSh.Activate()
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([string]$wsT.Range('J6').Value2 -eq '') -and ((Tip) -eq (L2 '！ 读不到当前格，请先点一下源格'))) "当前位置不是单元格：不写入，提示行说明（实际：$(Tip)）"
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $chartSh $sh.Range('C5')
    Check (((Tip) -eq (L2 '！ 只能引用普通工作表里的单元格')) -and ((Con) -eq (L1 '—'))) "图表工作表上的选区事件：不切换源格，提示行说明只能引用普通工作表，内容行清空（实际：$(Tip) / $(Con)）"
    [void]$sh.Activate()
    $chartSh.Delete(); Release-Com $chartSh
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 源工作簿中途被关：提示重新打开，不写入、不弹框
    Sel $wsT 'J6'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_UseSource' $wbS
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('C5')
    $wbS.Close($false); Release-Com $sh; Release-Com $sh3; Release-Com $wbS; $wbS = $null
    [void]$wbT.Activate(); [void]$wsT.Activate()
    $null = RunX 'AttachLinkCellRef_Insert'
    Check (([string]$wsT.Range('J6').Value2 -eq '') -and ((Tip) -eq (L2 '！ 源工作簿已关闭，请重新打开后再点「插入引用」'))) "源工作簿已关闭：不写入，提示行说明（实际：$(Tip)）"
    Check ((Con) -eq (L1 ('1,234,567.89' + (Route ($SRCW + '序时账!C5') '底稿表!J6')))) "源工作簿已关闭：内容行还留着刚才显示的内容（实际：$(Con)）"
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 卸载路径（Auto_Close → Shutdown）：释放监听、复位
    Sel $wsT 'J7'
    $null = RunX 'AttachLinkCellRef_StartPick'
    Check (RunX 'AttachLinkCellRef_ListenerBound') '再次拾取：监听重新绑定'
    $null = RunX 'AttachLinkCellRef_Shutdown'
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound'))) 'Shutdown 结束拾取并释放监听'
    Check (((Con) -eq (L1 '—（还没开始拾取）')) -and ((Tip) -eq (L2 $IDLE_TIP))) "Shutdown 后回到空闲指引（$(Con) / $(Tip)）"

    # 底稿在拾取途中被关：拾取被动结束（功能区取值 / 选区事件 / 工作表激活三条路径），原因留在提示行；不关闭别的工作簿
    Sel $wsT 'J8'
    $null = RunX 'AttachLinkCellRef_StartPick'
    Check (RunX 'AttachLinkCellRef_ListenerBound') '拾取中（底稿即将被关）'
    $wbT.Close($false); Release-Com $wsT; $wbT = $null
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound'))) '底稿被关：功能区取值时发现并被动结束拾取，监听释放'
    Check ((Tip) -eq $CANCEL_TIP) "被动结束的原因留在提示行（实际：$(Tip)）"
    Check ((TipTip) -like ('！ 目标底稿已关闭，拾取已取消*' + "。*")) "被动结束的原因也在提示行的屏幕提示里（$($tip = TipTip)）"
    $wbT = $xl.Workbooks.Open($doc); $wsT = $wbT.Worksheets.Item('底稿表')
    Sel $wsT 'J8'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $wbT.Close($false); Release-Com $wsT; $wbT = $null
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $shU $shU.Range('A2')
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and ((Tip) -eq $CANCEL_TIP)) '底稿被关后又点了别的工作簿的格子（OnSheetSelection）：被动结束，原因留在提示行'
    $wbT = $xl.Workbooks.Open($doc); $wsT = $wbT.Worksheets.Item('底稿表')
    Sel $wsT 'J8'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $wbT.Close($false); Release-Com $wsT; $wbT = $null
    $null = RunX 'AttachLinkCellRef_OnSheetActivate' $shU
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and ((Tip) -eq $CANCEL_TIP)) '底稿被关后又换了工作表（OnSheetActivate）：被动结束，原因留在提示行'

    # 底稿被关后，人停在源工作簿里功能区显示的那个格子上，直接点了「插入引用」：写入路径自己发现并结束拾取，原因留在提示行
    $wbT = $xl.Workbooks.Open($doc); $wsT = $wbT.Worksheets.Item('底稿表')
    $wbS = $xl.Workbooks.Open($src); $sh = $wbS.Worksheets.Item('序时账')
    Sel $wsT 'J8'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_UseSource' $wbS
    $null = RunX 'AttachLinkCellRef_OnSheetSelection' $sh $sh.Range('C5')
    $wbT.Close($false); Release-Com $wsT; $wbT = $null
    Sel $sh 'C5'                                            # 人在源工作簿里、活动格就是功能区显示的源格
    $null = RunX 'AttachLinkCellRef_Insert'
    Check ((-not (RunX 'AttachLinkCellRef_IsPicking')) -and (-not (RunX 'AttachLinkCellRef_ListenerBound')) -and ((Tip) -eq $CANCEL_TIP)) "底稿被关后直接点「插入引用」（写入路径发现）：不写入、被动结束，原因留在提示行（实际：$(Tip)）"

    $stillOpen = $false
    foreach ($w in $xl.Workbooks) { if ([string]$w.Name -eq [string]$wbU.Name) { $stillOpen = $true } }
    Check ($stillOpen -and ([string]$wbU.Worksheets.Item(1).Range('A1').Value2 -eq '未保存的内容')) '底稿被关时不关闭别的工作簿（未保存的工作簿还开着、内容还在）'
    Check ((DW (Tip)) -le 56 -and (DW (Con)) -le 56) '收尾状态：两行都不超过 56 个全角字宽'

    # ---------- 4. 打开源工作簿的所有权（别名写法下 Open 交回用户开着的那一本）----------
    # 缺陷：结束拾取时 ClearSource 会 Close SaveChanges:=False 掉「本功能打开的」源工作簿。
    # 别名路径（8.3 短文件名 / 映射盘）下 FindOpenWorkbook 按完整路径认不出、Open 又交回
    # 用户那一本，旧代码无条件 opened=True → 用户开着且未保存的源工作簿被直接关掉。
    '=== 4. 打开源工作簿的所有权（别名）==='
    $fso = New-Object -ComObject Scripting.FileSystemObject
    # 第 3 节收尾时底稿已被关掉（:647 附近），这里重新打开一份当宿主
    $wbT = $xl.Workbooks.Open($doc)
    $wsT = $wbT.Worksheets.Item('底稿表')
    function Get-Short($p) {
        # 别名写法：长目录 + 文件的 8.3 短名（本机实测：只有这一种写法 Excel 的 Open 会交回已打开的那一本；
        # 全短路径（目录也用 8.3 短名）下 Open 返回 Nothing，不能用；文件名本身没有 8.3 短名时返回 $null）
        $sp = $null
        try { $sp = [string]$fso.GetFile($p).ShortName } catch { return $null }
        if ([string]::IsNullOrWhiteSpace($sp) -or $sp -ieq (Split-Path -Leaf $p)) { return $null }
        return (Join-Path (Split-Path -Parent $p) $sp)
    }
    function WbOpen([string]$fullName) {
        foreach ($w in @($xl.Workbooks)) { if ([string]$w.FullName -ieq $fullName) { return $w } }
        return $null
    }
    $srcA = Join-Path $fx '源A.xlsx'
    # 别名用例要用有 8.3 短名的文件名：中文长名（源B.xlsx）本身没有短名，ASCII 名才有
    $srcB = Join-Path $fx 'SourceB.xlsx'
    $srcC = Join-Path $fx '源C.xlsx'
    foreach ($p in @($srcA, $srcB, $srcC)) {
        $nb = $xl.Workbooks.Add()
        $nb.Worksheets.Item(1).Name = 'Sheet1'
        $nb.Worksheets.Item(1).Range('A1').Value2 = [IO.Path]::GetFileNameWithoutExtension($p)
        Save-Silent $nb $p
        $nb.Close($false)
        Release-Com $nb
    }
    $shortB = Get-Short $srcB
    if ($null -eq $shortB) {
        Skip ('本卷没有 8.3 短文件名（' + $srcB + '），第 4 节别名用例未执行') $true
    } else {
        Write-Host ('    别名：' + $shortB)
        # 4a. 用户以读写方式打开 B 并留未保存标记 → 经别名「打开源工作簿」不接管、不关
        $uB = $xl.Workbooks.Open($srcB)
        $uB.Worksheets.Item(1).Range('A1').Value2 = '用户未保存'
        Sel $wsT 'M10'
        $null = RunX 'AttachLinkCellRef_StartPick'
        $cnt0 = $xl.Workbooks.Count
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $shortB)
        Check ($r -match 'ok=1') ("4a 别名打开源成功（$r）")
        Check ($r -match 'opened=0') ("4a 不接管用户开着的那本（$r）")
        Check ($xl.Workbooks.Count -eq $cnt0) '4a 工作簿数不变'
        $uB2 = WbOpen $srcB
        Check ($null -ne $uB2) '4a B 仍是那一本、仍开着'
        if ($null -ne $uB2) {
            Check (-not [bool]$uB2.Saved) '4a B 仍是未保存状态'
            Check ([string]$uB2.Worksheets.Item(1).Range('A1').Value2 -eq '用户未保存') '4a B 的未保存标记还在'
        }
        Release-Com $uB2
        # 结束拾取：用户那本绝不能关
        $null = RunX 'AttachLinkCellRef_Cancel'
        $uB3 = WbOpen $srcB
        Check ($null -ne $uB3) '4a 结束拾取后 B 仍开着'
        if ($null -ne $uB3) {
            Check ([string]$uB3.Worksheets.Item(1).Range('A1').Value2 -eq '用户未保存') '4a 结束拾取后 B 的标记还在'
        }
        Release-Com $uB3

        # 4b. 上一轮是加载项自己开的临时源 A，再经别名切到 B → A 被关掉、B 不动
        Sel $wsT 'M11'
        $null = RunX 'AttachLinkCellRef_StartPick'
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
        Check ($r -match 'opened=1') ("4b 普通路径：加载项自己打开 A（$r）")
        $aOpen = WbOpen $srcA
        Check ($null -ne $aOpen) '4b A 已打开'
        Release-Com $aOpen
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $shortB)
        Check ($r -match 'opened=0') ("4b 别名切到 B：不接管（$r）")
        Check ($null -eq (WbOpen $srcA)) '4b 上一轮的临时源 A 已关掉'
        $uB4 = WbOpen $srcB
        Check ($null -ne $uB4) '4b B 仍开着'
        if ($null -ne $uB4) { Check ([string]$uB4.Worksheets.Item(1).Range('A1').Value2 -eq '用户未保存') '4b B 的标记还在' }
        Release-Com $uB4
        $null = RunX 'AttachLinkCellRef_Cancel'
        Check ($null -ne (WbOpen $srcB)) '4b 结束拾取后 B 仍开着'
        # $uB 的 RCW 已被上面几次 WbOpen + Release-Com 连带释放（COM 身份规则下同一本工作簿
        # 共用同一个 RCW），释放后再 Close 会报「COM 对象与其基础 RCW 分开后就不能再使用」，
        # B 就带着未保存标记留到 Quit，Excel 会弹恢复面板。这里重新取一个引用再关。
        $uBc = WbOpen $srcB
        if ($null -ne $uBc) { try { $uBc.Close($false) } catch {} }
        Release-Com $uBc
        $uB = $null

        # 4c. 普通路径回归：C 没打开 → 只读打开，结束拾取后关闭
        Sel $wsT 'M12'
        $null = RunX 'AttachLinkCellRef_StartPick'
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
        Check ($r -match 'opened=1') ("4c 没打开的 C 由加载项以只读方式打开（$r）")
        $cWb = WbOpen $srcC
        Check ($null -ne $cWb) '4c C 已打开'
        if ($null -ne $cWb) { Check ([bool]$cWb.ReadOnly) '4c C 是只读副本' }
        Release-Com $cWb
        $null = RunX 'AttachLinkCellRef_Cancel'
        Check ($null -eq (WbOpen $srcC)) '4c 结束拾取后临时副本已关'

        # 4d. 同上，但注入「跳过别名查找」→ 别名路径真的走到 Workbooks.Open，
        #     由打开前的对象快照兜底（oracle S3：否则别名用例在 Open 之前就被认出来，没测到兜底）。
        #     oracle O2-02：原来只断言「没被接管」，Open 什么都没交回时也全过（空过）；
        #     现在 Open 必须真的交回一个「打开之前就在」的对象（nothing=0），并按交回的是哪一本分别断言。
        $uB5 = $xl.Workbooks.Open($srcB)
        $uB5.Worksheets.Item(1).Range('A1').Value2 = '兜底未保存'
        Sel $wsT 'M13'
        $null = RunX 'AttachLinkCellRef_StartPick'
        $cnt1 = $xl.Workbooks.Count
        $null = RunX 'AttachLink_TestSetSkipAlias' $true
        try {
            $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $shortB)
            Write-Host ('    4d ' + $r)
            # 跳过别名查找后真的走了 Open；Open 交回的可能是 B、也可能是别的已打开工作簿
            # （实测：不一定是活动的那本），只要快照兜底正确就不会被接管（旧代码会 opened=True → 结束拾取时关掉它）
            # Open 到底交回哪一本由 Excel 决定，实测有两种，都不算接管（opened=0 → 结束拾取时不会去关它）：
            #   交回的正是 B → 路径对得上，直接用用户那本（ok=1; src=SourceB.xlsx）；
            #   交回的是别的已打开工作簿 → 路径对不上，快照兜底：不接管，提示「已经开着」（ok=0）。
            Check ($r -match 'opened=0') ("4d Open 交回已打开的那本 → 不接管（$r）")
            if ($r -match 'nothing=1') {
                Check ($r -match '没有交回工作簿') ("4d Open 没交回工作簿时提示如实（$r）")
                Skip '4d 这台 Excel 对「长目录 + 短文件名」的 Open 没交回对象，快照兜底路径没有被实测（nothing=1）' $true
            } elseif ($r -match 'ok=1') {
                Check ($r -match 'src=SourceB\.xlsx') ("4d Open 交回的正是 B → 直接用用户那本、不接管（$r）")
            } else {
                Check ($r -match 'ok=0') ("4d Open 交回了别的已打开工作簿 → 不接管（$r）")
                Check ($r -match '已经开着') ("4d 提示如实说「已经开着」（$r）")
            }
            Check ($xl.Workbooks.Count -eq $cnt1) '4d 工作簿数不变'
            $uB6 = WbOpen $srcB
            Check ($null -ne $uB6) '4d B 仍开着'
            if ($null -ne $uB6) {
                Check (-not [bool]$uB6.Saved) '4d B 仍是未保存状态'
                Check ([string]$uB6.Worksheets.Item(1).Range('A1').Value2 -eq '兜底未保存') '4d B 的未保存标记还在'
            }
            Release-Com $uB6
            $null = RunX 'AttachLinkCellRef_Cancel'
            Check ($null -ne (WbOpen $srcB)) '4d 结束拾取后 B 仍开着'
        } finally {
            $null = RunX 'AttachLink_TestSetSkipAlias' $false
        }
        $uB7 = WbOpen $srcB
        if ($null -ne $uB7) { try { $uB7.Close($false) } catch {} }
        Release-Com $uB7
        $uB5 = $null

        # 4d2. 目录与文件名全是 8.3 短名的路径（实测：这种写法下 Open 不报错、却什么都不交回）。
        #      旧代码把它报成「所选文件在 Excel 里已经开着」（oracle O2-01）——Open 什么都没交回时
        #      文件不一定在 Workbooks 里。现在：不接管、不关任何工作簿，提示如实说「没有交回工作簿」。
        #      （这台 Excel 上 Open 返回 Nothing；别的版本若交回了对象，按 4d 的口径断言）
        $fullB = [string]$fso.GetFile($srcB).ShortPath
        $uB12 = $xl.Workbooks.Open($srcB)
        $uB12.Worksheets.Item(1).Range('A1').Value2 = '全短名未保存'
        Sel $wsT 'M16'
        $null = RunX 'AttachLinkCellRef_StartPick'
        $cnt3 = $xl.Workbooks.Count
        $null = RunX 'AttachLink_TestSetSkipAlias' $true
        try {
            $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $fullB)
            Write-Host ('    4d2 全短名 ' + $fullB + ' → ' + $r)
            Check ($r -match 'ok=0') ("4d2 没有接管（$r）")
            Check ($r -match 'opened=0') ("4d2 不认为是自己打开的（$r）")
            if ($r -match 'nothing=1') {
                Check ($r -match '没有交回工作簿') ("4d2 Open 没交回工作簿：提示如实（$r）")
                Check ($r -notmatch '已经开着（路径写法不同') ("4d2 不再误报「所选文件已经开着（路径写法不同…）」（$r）")
            } else {
                Check ($r -match '已经开着') ("4d2 这台 Excel 交回了已打开的工作簿：提示说「已经开着」（$r）")
            }
            Check ($xl.Workbooks.Count -eq $cnt3) '4d2 工作簿数不变'
            $uB13 = WbOpen $srcB
            Check ($null -ne $uB13) '4d2 B 仍开着'
            if ($null -ne $uB13) {
                Check (-not [bool]$uB13.Saved) '4d2 B 仍是未保存状态'
                Check ([string]$uB13.Worksheets.Item(1).Range('A1').Value2 -eq '全短名未保存') '4d2 B 的未保存标记还在'
            }
            Release-Com $uB13
            $null = RunX 'AttachLinkCellRef_Cancel'
            Check ($null -ne (WbOpen $srcB)) '4d2 结束拾取后 B 仍开着'
        } finally {
            $null = RunX 'AttachLink_TestSetSkipAlias' $false
        }
        $uB14 = WbOpen $srcB
        if ($null -ne $uB14) { try { $uB14.Close($false) } catch {} }
        Release-Com $uB14
        $uB12 = $null
    }

    # 4e. 注入「快照取不到」→ 一个文件都不打开、给「无法确认」提示、用户工作簿不动
    $uB8 = $xl.Workbooks.Open($srcB)
    $uB8.Worksheets.Item(1).Range('A1').Value2 = '快照失败未保存'
    Sel $wsT 'M14'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $cnt2 = $xl.Workbooks.Count
    $null = RunX 'AttachLink_TestSetSnapshotFail' $true
    try {
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
        Check ($r -match 'ok=0') ("4e 快照取不到 → 不打开（$r）")
        Check ($r -match '无法确认') ("4e 提示含「无法确认」（$r）")
        Check ($xl.Workbooks.Count -eq $cnt2) '4e 工作簿数不变'
        Check ($null -eq (WbOpen $srcC)) '4e 目标确实没被打开'
        $uB9 = WbOpen $srcB
        Check ($null -ne $uB9) '4e 用户那本仍开着'
        if ($null -ne $uB9) {
            Check (-not [bool]$uB9.Saved) '4e 用户那本仍是未保存状态'
            Check ([string]$uB9.Worksheets.Item(1).Range('A1').Value2 -eq '快照失败未保存') '4e 未保存标记还在'
        }
        Release-Com $uB9
    } finally {
        $null = RunX 'AttachLink_TestSetSnapshotFail' $false
    }

    # 4f. 注入「快照漏掉用户那一本」→ 计数闸门判为无效快照 → 同样不打开、不接管
    $idx2 = 0
    for ($i = 1; $i -le $xl.Workbooks.Count; $i++) {
        if ([string]$xl.Workbooks.Item($i).FullName -ieq $srcB) { $idx2 = $i; break }
    }
    Check ($idx2 -gt 0) ("4f 前置：找到用户那本的序号 $idx2")
    $null = RunX 'AttachLink_TestSetSnapshotDrop' $idx2
    try {
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
        Check ($r -match 'ok=0') ("4f 不完整快照 → 不打开（$r）")
        Check ($r -match '无法确认') ("4f 提示含「无法确认」（$r）")
        Check ($xl.Workbooks.Count -eq $cnt2) '4f 工作簿数不变'
        Check ($null -eq (WbOpen $srcC)) '4f 目标确实没被打开'
        $uB10 = WbOpen $srcB
        Check ($null -ne $uB10) '4f 用户那本仍开着'
        if ($null -ne $uB10) { Check ([string]$uB10.Worksheets.Item(1).Range('A1').Value2 -eq '快照失败未保存') '4f 未保存标记还在' }
        Release-Com $uB10
    } finally {
        $null = RunX 'AttachLink_TestSetSnapshotDrop' 0
    }
    $null = RunX 'AttachLinkCellRef_Cancel'
    $uB11 = WbOpen $srcB
    if ($null -ne $uB11) { try { $uB11.Close($false) } catch {} }
    Release-Com $uB11
    $uB8 = $null

    # 4g. 钩子复位后的普通路径回归：C 没打开 → 只读打开，结束拾取后关闭
    Sel $wsT 'M15'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("4g 没打开的 C 由加载项以只读方式打开（$r）")
    $cWb2 = WbOpen $srcC
    Check ($null -ne $cWb2) '4g C 已打开'
    Release-Com $cWb2
    $null = RunX 'AttachLinkCellRef_Cancel'
    Check ($null -eq (WbOpen $srcC)) '4g 结束拾取后临时副本已关'

    # 4h. 云占位符 / 离线文件（2026-12-11）：打开失败时补一句可执行的说明
    $fakeCloud = Join-Path $fx '云端占位.xlsx'
    Set-Content -LiteralPath $fakeCloud -Value 'not a real workbook' -Encoding ASCII
    Sel $wsT 'M16'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $cnt4h = $xl.Workbooks.Count
    $null = RunX 'AttachLink_TestSetCloudAttrs' 0x400000
    try {
        $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $fakeCloud)
        Check ($r -match 'ok=0') ("4h 云占位文件打不开（$r）")
        Check (($r -like '*还没下载到本机*') -and ($r -like '*始终保留在此设备上*')) ("4h 提示指出按需文件 / 离线并给出处置（$r）")
        Check ($r -like '*没有打开它*') ("4h 说明「为了避免触发自动下载，这次没有打开它」（$r）")
        Check ($xl.Workbooks.Count -eq $cnt4h) '4h 没有打开任何工作簿（不触发下载）'
    } finally {
        $null = RunX 'AttachLink_TestSetCloudAttrs' -1
    }
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $fakeCloud)
    Check (($r -match 'ok=0') -and ($r -notlike '*还没下载到本机*')) ("4h 普通文件打开失败不补云提示（$r）")
    $null = RunX 'AttachLinkCellRef_Cancel'

    # ---------- 5. 本功能打开的源副本被改过：不自动关（二轮 GLM-R2）----------
    # 缺陷：源副本只要被改过（或 SaveAs 另存过），结束拾取 / 换源 / 卸载时仍被
    # SaveChanges:=False 静默关掉，用户的修改丢失。
    '=== 5. 改过的源副本不自动关（GLM-R2）==='
    $srcD = Join-Path $fx '另存副本.xlsx'
    $srcE = Join-Path $fx 'Vola.xlsx'
    $ne = $xl.Workbooks.Add()
    $ne.Worksheets.Item(1).Range('A1').Formula = '=NOW()'
    $ne.Worksheets.Item(1).Range('A2').Formula = '=RAND()'
    Save-Silent $ne $srcE; $ne.Close($false); Release-Com $ne

    # 5.0 用户先手动关掉「没改过」的副本，再结束拾取：不误报「没有自动关闭」，不残留归属
    #     （2026-12-09 编排者探针：已关闭的工作簿对象读不出状态，曾被当成「改过」留下一条不实的提醒，
    #      并随「上一轮留下的说明」带进下一次拾取）。放在 5a 之前：此时还没有别的「留下副本」说明可混淆。
    Sel $wsT 'P9'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5.0 加载项自己打开 C（$r）")
    $c0 = WbOpen $srcC
    if ($null -ne $c0) { try { $c0.Close($false) } catch {} }
    Release-Com $c0
    Check ($null -eq (WbOpen $srcC)) '5.0 副本已被手动关掉'
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st50 = [string](RunX 'AttachLinkCellRef_State')
    Check (($st50 -match 'msg=;') -and ($st50 -match 'kept=;') -and ($st50 -match ';stale=\s*;')) ("5.0 手动关掉后结束拾取：没有留下任何「没有自动关闭」的提醒（$st50）")
    Sel $wsT 'P10'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $tip50 = [string](RunX 'AttachLinkCellRef_TipText')
    Check ($tip50 -notmatch '没有自动关闭') ("5.0 下一次拾取的提示不再带出那条提醒（$tip50）")
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5a. 副本被改（Saved=False）→ 结束拾取：不关、内容还在、提示里有「没有自动关闭」
    Sel $wsT 'N10'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5a 加载项自己打开 C（$r）")
    $c1 = WbOpen $srcC
    if ($null -ne $c1) { $c1.Worksheets.Item(1).Range('A1').Value2 = '改过的副本' }
    Release-Com $c1
    $null = RunX 'AttachLinkCellRef_Cancel'
    $c2 = WbOpen $srcC
    Check ($null -ne $c2) '5a 改过的副本没有被自动关掉'
    if ($null -ne $c2) {
        Check (-not [bool]$c2.Saved) '5a 副本仍是未保存状态'
        Check ([string]$c2.Worksheets.Item(1).Range('A1').Value2 -eq '改过的副本') '5a 改的内容还在'
    }
    Release-Com $c2
    $st5 = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5 -match '没有自动关闭') ("5a 提示说明副本没有自动关（$st5）")
    # 下一次拾取之后这条提示仍看得到（不被新会话的引导语盖掉）
    Sel $wsT 'N11'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $tip5 = [string](RunX 'AttachLinkCellRef_TipText')
    Check ($tip5 -match '没有自动关闭') ("5a 下一次拾取后提示仍带出（$tip5）")
    $null = RunX 'AttachLinkCellRef_Cancel'
    $c3 = WbOpen $srcC
    if ($null -ne $c3) { try { $c3.Close($false) } catch {} }
    Release-Com $c3

    # 5b. 副本 SaveAs 成新文件名并改过 → 同样不关、内容在新文件里
    Sel $wsT 'N12'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $tip5a3 = [string](RunX 'AttachLinkCellRef_TipText')
    Check ($tip5a3 -notmatch '没有自动关闭') ("5a 用户自己关掉留下的副本后，下一次拾取不再带出那条说明（$tip5a3）")
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5b 加载项自己打开 C（$r）")
    $c4 = WbOpen $srcC
    if ($null -ne $c4) {
        Save-Silent $c4 $srcD
        $c4.Worksheets.Item(1).Range('A1').Value2 = '另存后改过'
    }
    Release-Com $c4
    $null = RunX 'AttachLinkCellRef_Cancel'
    $d1 = WbOpen $srcD
    Check ($null -ne $d1) '5b 另存过的副本没有被自动关掉'
    if ($null -ne $d1) {
        Check (-not [bool]$d1.Saved) '5b 副本仍是未保存状态'
        Check ([string]$d1.Worksheets.Item(1).Range('A1').Value2 -eq '另存后改过') '5b 改的内容还在'
    }
    if ($null -ne $d1) { try { $d1.Close($false) } catch {} }
    Release-Com $d1
    Check ($null -eq (WbOpen $srcD)) '5b 收尾：另存过的副本已由「用户」关掉（不影响后续用例）'

    # 5c. 一打开就带未保存状态的文件（公式重算）：不关 + 第二种说法
    Sel $wsT 'N13'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcE)
    Check ($r -match 'opened=1') ("5c 加载项自己打开 V（$r）")
    $e1 = WbOpen $srcE
    $dirtyAtOpen = $false
    if ($null -ne $e1) { $dirtyAtOpen = -not [bool]$e1.Saved }
    Release-Com $e1
    if (-not $dirtyAtOpen) {
        Skip '5c 这台 Excel 只读打开带 NOW()/RAND() 的文件时 Saved 仍为 True，没能复现「一打开就脏」' $false
        $null = RunX 'AttachLinkCellRef_Cancel'
    } else {
        Write-Host '    5c 只读打开后 Saved=False（复现「一打开就脏」）'
        $null = RunX 'AttachLinkCellRef_Cancel'
        $e2 = WbOpen $srcE
        Check ($null -ne $e2) '5c 一打开就脏的副本没有被自动关掉'
        $st5c = [string](RunX 'AttachLinkCellRef_State')
        Check ($st5c -match '打开后就带着未保存状态') ("5c 提示如实说「打开后就带着未保存状态」（$st5c）")
        if ($null -ne $e2) { try { $e2.Close($false) } catch {} }
        Release-Com $e2
        Check ($null -eq (WbOpen $srcE)) '5c 收尾：一打开就脏的副本已由「用户」关掉（不影响后续用例）'
    }

    # 5d.（2026-12-09 oracle D2-01）连续两本都关不掉：两本都要留住跟踪，后一本不能顶掉前一本
    #     原先只有一个槽位（staleOwn），第二本失败时第一本就从跟踪里消失，再也没人关它。
    Sel $wsT 'N23'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5d 先自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10      # 接下来 10 次 Close 全失败（隐藏实例里没法真让文件被占用）
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st5d1 = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5d1 -match '没能自动关闭') ("5d A 关不掉：说明写进提示（$st5d1）")
    Check ($st5d1 -match (';stale=[^;]*' + [regex]::Escape((Split-Path -Leaf $srcA)))) ("5d A 进了「关不掉」集合（$st5d1）")
    Check ($null -ne (WbOpen $srcA)) '5d A 仍开着（没被关掉）'
    Sel $wsT 'N24'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcB)
    Check ($r -match 'opened=1') ("5d 再自己打开 B（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10      # 重试 A 与关 B 都失败
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st5d2 = [string](RunX 'AttachLinkCellRef_State')
    $stale2 = ''
    $m5d = [regex]::Match($st5d2, ';stale=([^;]*)')
    if ($m5d.Success) { $stale2 = $m5d.Groups[1].Value }
    Check (($stale2 -match [regex]::Escape((Split-Path -Leaf $srcA))) -and ($stale2 -match [regex]::Escape((Split-Path -Leaf $srcB)))) ("5d 两本都在跟踪里（$stale2）")
    Check (($stale2 -split '\|').Count -eq 2) ("5d 跟踪里正好两本（$stale2）")
    Check (($null -ne (WbOpen $srcA)) -and ($null -ne (WbOpen $srcB))) '5d 两本都仍开着'
    $note5d = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    Check ($note5d -match 'live=1') ("5d 说明仍说得出来（$note5d）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    Sel $wsT 'N25'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $st5d3 = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5d3 -match ';stale=\s*;') ("5d 注入放开后重试：跟踪清空（$st5d3）")
    Check (($null -eq (WbOpen $srcA)) -and ($null -eq (WbOpen $srcB))) '5d 两本都被关掉（没动过、仍只读、已保存）'
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5e.（2026-12-09 oracle D2-02）用户手动关掉「关不掉」的那本之后，留下的说明不能再挂在那里
    Sel $wsT 'N26'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5e 自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 1
    $null = RunX 'AttachLinkCellRef_Cancel'
    $note5e1 = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    Check ($note5e1 -match 'live=1') ("5e 关不掉时说明说得出来（$note5e1）")
    $a5 = WbOpen $srcA
    if ($null -ne $a5) { try { $a5.Close($false) } catch {} }
    Release-Com $a5
    Check ($null -eq (WbOpen $srcA)) '5e 用户手动关掉了那本副本'
    $note5e2 = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    Check (($note5e2 -match 'live=0') -and ($note5e2 -match ';note=\s*$') -and ($note5e2 -match ';stale=;')) ("5e 关掉之后说明与跟踪一起消失（$note5e2）")
    Sel $wsT 'N27'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $tip5e = [string](RunX 'AttachLinkCellRef_TipText')
    Check ($tip5e -notmatch '没能自动关闭') ("5e 下一次拾取不再带出这条说明（$tip5e）")
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5f.（2026-12-09 oracle D2-03）跟踪的那本被关掉、同一路径又换开了一本新的：
    #     按路径比会把「换开的新对象」当成「还在跟踪的那一本」，旧引用读不出状态还会被当成「改过」，
    #     留下一条不实的「没有自动关闭」。身份判断下不该再误报。
    Sel $wsT 'N28'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5f 自己打开 C（$r）")
    $c8 = WbOpen $srcC
    if ($null -ne $c8) { try { $c8.Close($false) } catch {} }
    Release-Com $c8
    $c9 = $xl.Workbooks.Open($srcC)                 # 同一路径、另一份引用（模拟别的加载项换开）
    Check ($null -ne $c9) '5f 同一路径换开了一本新的（旧引用作废）'
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st5f = [string](RunX 'AttachLinkCellRef_State')
    Check (($st5f -match 'msg=;') -and ($st5f -match 'kept=;') -and ($st5f -match ';stale=\s*;')) ("5f 不再对作废的旧引用误记「没有自动关闭」（$st5f）")
    if ($null -ne $c9) { try { $c9.Close($false) } catch {} }
    Release-Com $c9

    # 5g.（2026-12-09 oracle D3-01）Open「交回对象但报错」的半开分支也要走统一关闭入口：
    #     Close 失败时进「关不掉」集合继续跟踪，不能 Close 一次就把对象丢掉、也不再也没人关它。
    Sel $wsT 'N29'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_TestSetHalfOpen' $true
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'ok=0') ("5g 半开报错：按「取不到」返回（$r）")
    Check ($r -match '打开源工作簿时出错') ("5g 说明如实讲打开出错（$r）")
    $st5g = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5g -match (';stale=[^;]*' + [regex]::Escape((Split-Path -Leaf $srcA)))) ("5g 半开关不掉的那本进了跟踪（$st5g）")
    Check ($r -match '仍开着') ("5g 打开出错的说明里同时讲清副本仍开着（$r）")
    Check ($st5g -match 'kept=[^;]*仍开着') ("5g 可见说明也讲清副本仍开着（$st5g）")
    Check ($null -ne (WbOpen $srcA)) '5g 半开报错的那本仍开着（没有被静默丢下）'
    $null = RunX 'AttachLinkCellRef_TestSetHalfOpen' $false
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    $null = RunX 'AttachLinkCellRef_Cancel'
    Check ($null -eq (WbOpen $srcA)) '5g 放开注入后下一次清理把它关掉了'

    # 5h.（2026-12-09 oracle D3-02）关不掉的副本后来被用户改过：不能静默移出跟踪，
    #     要转成「已修改、保留打开」的说明；中途换成用户自己开着的另一本也不能把这条说明吞掉。
    $b0 = $xl.Workbooks.Open($srcB)                  # 模拟用户自己开着（读写）的源工作簿
    $wbT.Activate()                                  # 打开 B 会把活动工作簿切走：底稿要重新选回来，
    $wsT.Activate()                                  # 否则 StartPick 会把 B 当成底稿
    Sel $wsT 'N30'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5h 加载项先自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 3
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcB)
    Check ($r -match 'opened=0') ("5h 换成用户自己开着的 B：不接管（$r）")
    $a5h = WbOpen $srcA
    if ($null -ne $a5h) { $a5h.Worksheets.Item(1).Range('A1').Value2 = '用户改过的内容' }
    $null = RunX 'AttachLinkCellRef_Cancel'
    $note5h = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    Check ($note5h -match 'live=1') ("5h 改了旧副本之后说明仍说得出来（$note5h）")
    Check ($note5h -match '改过') ("5h 说明讲「改过、没保存」（$note5h）")
    Check ($note5h -match [regex]::Escape((Split-Path -Leaf $srcA))) ("5h 说明点名的是被改的那本（$note5h）")
    Check ($null -ne (WbOpen $srcA)) '5h 被改的副本仍开着（没有替用户关掉）'
    if ($null -ne $a5h) {
        Check (-not [bool]$a5h.Saved) '5h 副本仍是未保存状态（没有替用户保存）'
        Check ([string]$a5h.Worksheets.Item(1).Range('A1').Value2 -eq '用户改过的内容') '5h 用户的修改还在'
    }
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    if ($null -ne $a5h) { try { $a5h.Close($false) } catch {} }
    Release-Com $a5h
    if ($null -ne $b0) { try { $b0.Close($false) } catch {} }
    Release-Com $b0
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5i.（2026-12-09 oracle D3-03）多本「关不掉」时提示不点名；手动关掉其中一本后，
    #     说明要按仍在跟踪的重建，不能再提已经关掉的那本。
    Sel $wsT 'N31'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5i 先自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10
    $null = RunX 'AttachLinkCellRef_Cancel'
    Sel $wsT 'N32'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcB)
    Check ($r -match 'opened=1') ("5i 再自己打开 B（$r）")
    $null = RunX 'AttachLinkCellRef_Cancel'
    $note5i1 = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    Check ($note5i1 -match '有 2 份') ("5i 两本都没关掉：说明按份数讲、不点名（$note5i1）")
    $note5i1n = ''; $m5i1 = [regex]::Match($note5i1, ';note=(.*)$'); if ($m5i1.Success) { $note5i1n = $m5i1.Groups[1].Value }
    Check ($note5i1n -notmatch [regex]::Escape((Split-Path -Leaf $srcA))) ("5i 多本时不点名 A（$note5i1）")
    $a5i = WbOpen $srcA
    if ($null -ne $a5i) { try { $a5i.Close($false) } catch {} }
    Release-Com $a5i
    Check ($null -eq (WbOpen $srcA)) '5i 用户手动关掉了 A'
    $note5i2 = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    Check ($note5i2 -match 'live=1') ("5i 还剩一本时说明仍说得出来（$note5i2）")
    $note5i2n = ''; $m5i2 = [regex]::Match($note5i2, ';note=(.*)$'); if ($m5i2.Success) { $note5i2n = $m5i2.Groups[1].Value }
    Check ($note5i2n -notmatch [regex]::Escape((Split-Path -Leaf $srcA))) ("5i 关掉 A 之后说明不再提 A（$note5i2）")
    Check ($note5i2 -match [regex]::Escape((Split-Path -Leaf $srcB))) ("5i 说明改点名剩下那本 B（$note5i2）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    $null = RunX 'AttachLinkCellRef_Cancel'
    Check ($null -eq (WbOpen $srcB)) '5i 放开注入后剩下的 B 被关掉'

    # 5j.（2026-12-09 oracle D4-N1）两本「关不掉」的副本后来都被用户改过：两本都要继续留在跟踪里，
    #     后一本不能顶掉前一本；说明讲「改过」而不是「没能自动关闭」。
    Sel $wsT 'N33'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5j 先自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10
    $null = RunX 'AttachLinkCellRef_Cancel'
    Sel $wsT 'N34'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5j 再自己打开 C（$r）")
    $null = RunX 'AttachLinkCellRef_Cancel'
    $a5j = WbOpen $srcA
    $c5j = WbOpen $srcC
    if ($null -ne $a5j) { $a5j.Worksheets.Item(1).Range('A1').Value2 = '用户改过的 A' }
    if ($null -ne $c5j) { $c5j.Worksheets.Item(1).Range('A1').Value2 = '用户改过的 C' }
    Sel $wsT 'N35'
    $null = RunX 'AttachLinkCellRef_StartPick'          # 触发重试：两本都被改过 → 转「改过、保留打开」
    $st5j = [string](RunX 'AttachLinkCellRef_State')
    $stale5j = ''; $m5j = [regex]::Match($st5j, ';stale=([^;]*)'); if ($m5j.Success) { $stale5j = $m5j.Groups[1].Value }
    Check (($stale5j -match [regex]::Escape((Split-Path -Leaf $srcA))) -and ($stale5j -match [regex]::Escape((Split-Path -Leaf $srcC)))) ("5j 两本改过的副本都还在跟踪里（$stale5j）")
    Check ($st5j -match ';dirty=2\s*$') ("5j 两本都记为「改过、保留打开」（$st5j）")
    Check ($st5j -match '有 2 份') ("5j 多本时按份数讲（$st5j）")
    Check ($st5j -match '改过') ("5j 说明讲「改过」而不是「没能自动关闭」（$st5j）")
    Check (($null -ne (WbOpen $srcA)) -and ($null -ne (WbOpen $srcC))) '5j 两本都仍开着（没有替用户关掉）'
    if ($null -ne $a5j) {
        Check (-not [bool]$a5j.Saved) '5j A 仍是未保存状态'
        Check ([string]$a5j.Worksheets.Item(1).Range('A1').Value2 -eq '用户改过的 A') '5j A 里的修改还在'
    }
    if ($null -ne $c5j) {
        Check (-not [bool]$c5j.Saved) '5j C 仍是未保存状态'
        Check ([string]$c5j.Worksheets.Item(1).Range('A1').Value2 -eq '用户改过的 C') '5j C 里的修改还在'
    }
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    if ($null -ne $a5j) { try { $a5j.Close($false) } catch {} }
    Release-Com $a5j
    $note5j = [string](RunX 'AttachLinkCellRef_TestKeptNote')
    $note5jn = ''; $m5jn = [regex]::Match($note5j, ';note=(.*)$'); if ($m5jn.Success) { $note5jn = $m5jn.Groups[1].Value }
    Check ($note5j -match 'live=1') ("5j 关掉 A 之后说明仍说得出来（$note5j）")
    Check ($note5jn -notmatch [regex]::Escape((Split-Path -Leaf $srcA))) ("5j 说明不再提已关掉的 A（$note5j）")
    Check ($note5jn -match [regex]::Escape((Split-Path -Leaf $srcC))) ("5j 说明改点名仍在的 C（$note5j）")
    if ($null -ne $c5j) { try { $c5j.Close($false) } catch {} }
    Release-Com $c5j
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5k.（2026-12-09 oracle D4-N1）改过的「关不掉」副本 + 当前主副本也改过：两本都要留住，
    #     不能因为主副本走单份槽位就把集合里那本挤掉。
    Sel $wsT 'N36'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5k 加载项先自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5k 再换成自己打开的 C（$r）")
    $a5k = WbOpen $srcA
    $c5k = WbOpen $srcC
    if ($null -ne $a5k) { $a5k.Worksheets.Item(1).Range('A1').Value2 = '用户改过的 A' }
    if ($null -ne $c5k) { $c5k.Worksheets.Item(1).Range('A1').Value2 = '用户改过的 C' }
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st5k = [string](RunX 'AttachLinkCellRef_State')
    $stale5k = ''; $m5k = [regex]::Match($st5k, ';stale=([^;]*)'); if ($m5k.Success) { $stale5k = $m5k.Groups[1].Value }
    Check (($stale5k -match [regex]::Escape((Split-Path -Leaf $srcA))) -and ($stale5k -match [regex]::Escape((Split-Path -Leaf $srcC)))) ("5k 改过的主副本与改过的旧副本都在跟踪里（$stale5k）")
    Check ($st5k -match ';dirty=2\s*$') ("5k 两本都记为「改过、保留打开」（$st5k）")
    Check (($null -ne (WbOpen $srcA)) -and ($null -ne (WbOpen $srcC))) '5k 两本都仍开着'
    if ($null -ne $c5k) {
        Check (-not [bool]$c5k.Saved) '5k 主副本仍是未保存状态（没有替用户保存）'
        Check ([string]$c5k.Worksheets.Item(1).Range('A1').Value2 -eq '用户改过的 C') '5k 主副本里的修改还在'
    }
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    if ($null -ne $a5k) { try { $a5k.Close($false) } catch {} }
    Release-Com $a5k
    if ($null -ne $c5k) { try { $c5k.Close($false) } catch {} }
    Release-Com $c5k
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5l.（2026-12-09 oracle D4-N2）单格写完、改过的源副本仍开着：提示行要同时有完成回执和
    #     「还有副本开着」，不能因为「√ 已全部写完」把说明盖掉。
    Sel $wsT 'N37'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5l 自己打开 A（$r）")
    $a5l = WbOpen $srcA
    if ($null -ne $a5l) {
        $shA5l = $a5l.Worksheets.Item(1)
        $null = RunX 'AttachLinkCellRef_OnSheetSelection' $shA5l $shA5l.Range('A1')
        $shA5l.Range('A1').Value2 = '用户改过的内容'
        $wbT.Activate(); $wsT.Activate()
        Sel $wsT 'N37'
        $null = RunX 'AttachLinkCellRef_Insert'
    }
    $tip5l = [string](RunX 'AttachLinkCellRef_TipText')
    Check ($tip5l -like '*√ 已全部写完*') ("5l 提示行保留完成回执（$tip5l）")
    Check ($tip5l -like '*仍开着*') ("5l 提示行同时讲清源副本仍开着（$tip5l）")
    Check ($null -ne (WbOpen $srcA)) '5l 改过的源副本仍开着'
    if ($null -ne $a5l) {
        Check (-not [bool]$a5l.Saved) '5l 源副本仍是未保存状态'
        Check ([string]$a5l.Worksheets.Item(1).Range('A1').Value2 -eq '用户改过的内容') '5l 源副本里的修改还在'
        try { $a5l.Close($false) } catch {}
    }
    Release-Com $a5l
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5m.（2026-12-09 oracle D5-D4-02）改过的副本后来被用户保存 / 另存：说明改中性说法，
    #     不再讲「还没保存」，也不再点名另存前的旧文件名；类别不改、也不恢复自动关闭。
    Sel $wsT 'N38'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5m 加载项自己打开 C（$r）")
    $c5m = WbOpen $srcC
    if ($null -ne $c5m) { $c5m.Worksheets.Item(1).Range('A1').Value2 = '改过再保存' }
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st5m0 = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5m0 -match '还没保存') ("5m 保存之前说明如实讲「还没保存」（$st5m0）")
    $srcM = Join-Path $fx '另存后再保存.xlsx'
    if ($null -ne $c5m) {
        Save-Silent $c5m $srcM
        try { $c5m.Save() } catch { $c5m.Saved = $true }
    }
    Check (($null -ne $c5m) -and [bool]$c5m.Saved) '5m 副本现在是「已保存」状态'
    Release-Com $c5m
    $st5m = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5m -notmatch '还没保存') ("5m 用户保存后不再说「还没保存」（$st5m）")
    Check ($st5m -match '仍开着，不会自动关闭') ("5m 改用中性说法（$st5m）")
    Check ($st5m -match [regex]::Escape('另存后再保存.xlsx')) ("5m 用当前文件名（$st5m）")
    Check ($st5m -notmatch [regex]::Escape('源C.xlsx')) ("5m 不再点名另存前的旧文件名（$st5m）")
    $tip5m = [string](RunX 'AttachLinkCellRef_TipText')
    $tiptip5m = [string](RunX 'AttachLinkCellRef_TipTip')
    Check (($tip5m -notmatch '还没保存') -and ($tiptip5m -notmatch '还没保存')) '5m 提示行与屏幕提示都不再说「还没保存」'
    Check (($tip5m -notmatch [regex]::Escape('源C.xlsx')) -and ($tiptip5m -notmatch [regex]::Escape('源C.xlsx'))) '5m 提示行与屏幕提示都不再出现旧文件名'
    $m5m = WbOpen $srcM
    if ($null -ne $m5m) { try { $m5m.Close($false) } catch {} }
    Release-Com $m5m
    Check ($null -eq (WbOpen $srcM)) '5m 收尾：另存后的副本已由「用户」关掉'

    # 5n.（2026-12-09 oracle D5-D4-04）一本关不掉（类别 0）+ 一本改过（类别 1）：用混合那句，
    #     既不声称都会再关，也不声称都已改过。
    Sel $wsT 'N39'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("5n 先自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 10
    $null = RunX 'AttachLinkCellRef_Cancel'
    Sel $wsT 'N40'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("5n 再自己打开 C（$r）")
    $c5n = WbOpen $srcC
    if ($null -ne $c5n) { $c5n.Worksheets.Item(1).Range('A1').Value2 = '改过的 C' }
    $null = RunX 'AttachLinkCellRef_Cancel'
    $st5n = [string](RunX 'AttachLinkCellRef_State')
    Check ($st5n -match ';dirty=1$') ("5n 一本关不掉 + 一本改过（$st5n）")
    Check ($st5n -match '仍开着；已改过的请自行保存或关闭，没改过的会在下次拾取或退出时再试') ("5n 汇总用混合那句（$st5n）")
    Check ($st5n -notmatch '都会再次自动关闭') '5n 不声称多本都会再次自动关闭'
    Check (($null -ne (WbOpen $srcA)) -and ($null -ne (WbOpen $srcC))) '5n 两本都仍开着（没有替用户关掉）'
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0
    $a5n = WbOpen $srcA
    if ($null -ne $a5n) { try { $a5n.Close($false) } catch {} }
    Release-Com $a5n
    $c5n2 = WbOpen $srcC
    if ($null -ne $c5n2) { try { $c5n2.Close($false) } catch {} }
    Release-Com $c5n2
    $null = RunX 'AttachLinkCellRef_Cancel'

    # 5o.（2026-12-09 oracle D5-D4-01）长名字 + 长目标范围：短说明必须完整收尾，
    #     被截的是消息尾巴 / 目标详情，全文仍能在屏幕提示里看到。
    $srcL = Join-Path $fx ('源' + ('长名字' * 7) + '.xlsx')          # 约 22 字
    $hostL = Join-Path $fx ('底稿' + ('长名字' * 7) + '.xlsx')
    $wbl = $xl.Workbooks.Add()
    $wbl.Worksheets.Item(1).Name = 'Sheet1'
    $wbl.Worksheets.Item(1).Range('A1').Value2 = '长名源'
    Save-Silent $wbl $srcL
    $wbl.Close($false); Release-Com $wbl
    $wbh = $xl.Workbooks.Add()
    $shh = $wbh.Worksheets.Item(1); $shh.Name = '底稿表'
    $shh.Range('A1').Value2 = 'x'; $shh.Range('A2').Value2 = 'y'; $shh.Range('A3').Value2 = 'z'
    Save-Silent $wbh $hostL
    $wbh.Activate(); $shh.Activate(); $shh.Range('A1:A3').Select()
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcL)
    Check ($r -match 'opened=1') ("5o 打开长名源（$r）")
    $l5o = WbOpen $srcL
    if ($null -ne $l5o) {
        $shl = $l5o.Worksheets.Item(1)
        $null = RunX 'AttachLinkCellRef_OnSheetSelection' $shl $shl.Range('A1')
        $shl.Range('B2').Value2 = '用户改过的长名源'
        $wbh.Activate(); $shh.Activate(); $shh.Range('A1:A3').Select()
        $null = RunX 'AttachLinkCellRef_Insert'
        Start-Sleep -Milliseconds 700        # 跨过 WRITE_GUARD_SEC（0.6 秒）的防误双击闸门
        $null = RunX 'AttachLinkCellRef_Insert'
        Start-Sleep -Milliseconds 700
        $null = RunX 'AttachLinkCellRef_Insert'   # 写第 3 格时目标已写完，这一次调用里就走 EndBatch
    }
    $tip5o = [string](RunX 'AttachLinkCellRef_TipText')
    $tiptip5o = [string](RunX 'AttachLinkCellRef_TipTip')
    Check ($tip5o -like '提示*√*') ("5o 长名字下提示行仍以结果标记开头（$tip5o）")
    Check ($tip5o -like '*仍开着）*') ("5o 长名字下短说明完整收尾（$tip5o）")
    Check ($tip5o -like '*…*') ("5o 长名字下确实截掉了其它内容（$tip5o）")
    Check ($tiptip5o -match [regex]::Escape('底稿表!A1:A3')) ("5o 屏幕提示里有完整目标范围（$tiptip5o）")
    Check ($tiptip5o -match [regex]::Escape((Split-Path -Leaf $hostL))) ("5o 屏幕提示里有完整底稿名（$tiptip5o）")
    Check ($tiptip5o -match [regex]::Escape((Split-Path -Leaf $srcL))) ("5o 屏幕提示里有完整源工作簿名（$tiptip5o）")

    # 5o-b 拾取分支：lastMsg 非空 + 仍有副本开着 → 短说明同样完整
    $shh.Range('A5').Select()
    $null = RunX 'AttachLinkCellRef_StartPick'
    $null = RunX 'AttachLinkCellRef_TestOpenSource' $srcL
    $l5ob = WbOpen $srcL
    if ($null -ne $l5ob) {
        $shl2 = $l5ob.Worksheets.Item(1)
        $null = RunX 'AttachLinkCellRef_OnSheetSelection' $shl2 $shl2.Range('A1')
        $l5ob.Activate(); $shl2.Activate(); $shl2.Range('B5').Select()
        $null = RunX 'AttachLinkCellRef_Insert'      # 位置与显示的不是同一格：只提示「已选中此格，再点「插入引用」」
    }
    $tip5ob = [string](RunX 'AttachLinkCellRef_TipText')
    Check ($tip5ob -like '提示*再点「插入引用」*') ("5o-b 拾取分支有结果消息（$tip5ob）")
    Check ($tip5ob -like '*仍开着）*') ("5o-b 拾取分支短说明完整收尾（$tip5ob）")
    $null = RunX 'AttachLinkCellRef_Cancel'
    if ($null -ne $l5ob) { try { $l5ob.Close($false) } catch {} }
    Release-Com $l5ob
    $wbh.Close($false); Release-Com $wbh
    $null = RunX 'AttachLinkCellRef_TestSetCloseFail' 0

    # ---------- 6. 同名工作簿前置判定（二轮 GLM-R1：只改文案，不放开冲突判定）----------
    '=== 6. 同名工作簿的两种说法 ==='
    $fx2 = Join-Path $work '另一目录'
    New-Item -ItemType Directory -Force $fx2 | Out-Null
    Copy-Item -LiteralPath $doc -Destination (Join-Path $fx2 '底稿T.xlsx') -Force
    Copy-Item -LiteralPath $srcB -Destination (Join-Path $fx2 'SourceB.xlsx') -Force
    # 身份比对按「字节数 + 修改时间」判同一份：复制品默认与原文件同大小、同修改时间，
    # 会被判成「应当就是当前底稿自己」（那是 6c 的场景）。这里把修改时间挪开一天，
    # 让它确定是「另一份同名文件」，并断言这个前提成立（不靠运气）。
    try { (Get-Item -LiteralPath (Join-Path $fx2 '底稿T.xlsx')).LastWriteTime = (Get-Date).AddDays(-1) } catch {}
    $fi6a1 = $null; $fi6a2 = $null
    try { $fi6a1 = Get-Item -LiteralPath $doc; $fi6a2 = Get-Item -LiteralPath (Join-Path $fx2 '底稿T.xlsx') } catch {}
    Check (($null -ne $fi6a1) -and ($null -ne $fi6a2) -and (($fi6a1.Length -ne $fi6a2.Length) -or ($fi6a1.LastWriteTime -ne $fi6a2.LastWriteTime))) `
        ('6a 两份同名夹具的大小或修改时间不同（' + $(if ($null -ne $fi6a1) { [string]$fi6a1.Length + '/' + [string]$fi6a2.Length } else { 'n/a' }) + '）')
    # 6a. 同名的那一本就是当前底稿自己 → 不能说「请先关闭它」，也不能调 Workbooks.Open
    Sel $wsT 'N14'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r6a = [string](RunX 'AttachLinkCellRef_TestOpenSource' (Join-Path $fx2 '底稿T.xlsx'))
    Check ($r6a -match 'ok=0') ("6a 拒绝打开同名文件（$r6a）")
    Check ($r6a -match 'conflict=1') ("6a 标记为同名冲突（$r6a）")
    Check ($r6a -match 'nothing=0') ("6a 不是「没交回工作簿」（$r6a）")
    Check ($r6a -match '同名') ("6a 提示含「同名」（$r6a）")
    Check ($r6a -notmatch '受保护视图') ("6a 不再误报受保护视图（$r6a）")
    $null = RunX 'AttachLinkCellRef_Cancel'
    # 6b. 同名的是别的已打开工作簿 → 别名提示仍在，且要说清「请先关掉那一本」
    $oB = $xl.Workbooks.Open($srcB)
    $oB.Worksheets.Item(1).Range('A1').Value2 = '同名另一份'
    Sel $wsT 'N16'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r6b = [string](RunX 'AttachLinkCellRef_TestOpenSource' (Join-Path $fx2 'SourceB.xlsx'))
    Check ($r6b -match 'ok=0') ("6b 拒绝打开同名文件（$r6b）")
    Check ($r6b -match 'conflict=1') ("6b 标记为同名冲突（$r6b）")
    Check ($r6b -match '已经在 Excel 里开着') ("6b 提示说同名工作簿已开着（$r6b）")
    Check ($r6b -match '请先关掉那一本') ("6b 提示说清要关的是那一本（$r6b）")
    $null = RunX 'AttachLinkCellRef_Cancel'
    $oB2 = WbOpen $srcB
    if ($null -ne $oB2) { try { $oB2.Close($false) } catch {} }
    Release-Com $oB2

    # 6c. 选到当前底稿自己的映射盘写法（subst，真实别名，不注入）→ 直接说「就是当前底稿自己」
    # 实测：底稿开到 Y:\… 的映射盘写法时，路径比对与别名查找都认不出，落到 conflict；
    # 同名的那本找到的正是底稿自己，再用 SameFileIdentity 确认是同一份文件 → 不能让用户改名。
    $subDrive = $null
    foreach ($d in @('Y:', 'Z:', 'X:', 'W:')) {
        if (-not (Test-Path ($d + '\'))) { $subDrive = $d; break }
    }
    if ($null -eq $subDrive) {
        Skip '本机没有空闲盘符可 subst，6c 映射盘别名用例未执行' $true
    } else {
        $subOk = $false
        try {
            & subst $subDrive $fx
            $subOk = Test-Path -LiteralPath ($subDrive + '\' + (Split-Path -Leaf $doc))
        } catch { $subOk = $false }
        if (-not $subOk) {
            Skip ('subst ' + $subDrive + ' 映射失败，6c 未执行') $true
            try { & subst $subDrive /D } catch {}
        } else {
            $script:subDrive = $subDrive
            $aliasDoc = $subDrive + '\' + (Split-Path -Leaf $doc)
            Write-Host ("    6c 映射盘写法：" + $aliasDoc + " → " + $fx)
            Sel $wsT 'N22'
            $null = RunX 'AttachLinkCellRef_StartPick'
            $r6c = [string](RunX 'AttachLinkCellRef_TestOpenSource' $aliasDoc)
            Check ($r6c -match 'ok=0') ("6c 拒绝打开（$r6c）")
            Check ($r6c -match 'conflict=1') ("6c 标记为同名冲突（$r6c）")
            Check ($r6c -match '就是当前底稿自己') ("6c 直接说明就是当前底稿自己（$r6c）")
            Check ($r6c -match '大小和修改时间也相同') ("6c 说明依据是「同名 + 大小和修改时间也相同」（$r6c）")
            Check ($r6c -notmatch '换个文件名') ("6c 不再让用户改名（$r6c）")
            $null = RunX 'AttachLinkCellRef_Cancel'
            Check ($null -ne (WbOpen $doc)) '6c 当前底稿仍开着'
            try { & subst $subDrive /D } catch {}
            $script:subDrive = $null
        }
    }

    # ---------- 7. 卸载时改过的副本不关（Auto_Close 路径）----------
    # 7a. 没动过的副本：卸载时照旧关闭
    Sel $wsT 'N18'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcA)
    Check ($r -match 'opened=1') ("7a 加载项自己打开 A（$r）")
    $null = RunX 'AttachLinkCellRef_Shutdown'
    Check ($null -eq (WbOpen $srcA)) '7a 没动过的副本在卸载时被关掉'
    # 7b. 改过的副本：卸载也不关（留给 Excel 在退出时提示保存）
    Sel $wsT 'N19'
    $null = RunX 'AttachLinkCellRef_StartPick'
    $r = [string](RunX 'AttachLinkCellRef_TestOpenSource' $srcC)
    Check ($r -match 'opened=1') ("7b 加载项自己打开 C（$r）")
    $c6 = WbOpen $srcC
    if ($null -ne $c6) { $c6.Worksheets.Item(1).Range('A1').Value2 = '卸载前改过' }
    Release-Com $c6
    $null = RunX 'AttachLinkCellRef_Shutdown'
    $c7 = WbOpen $srcC
    Check ($null -ne $c7) '7b 改过的副本在卸载时没有被关掉'
    if ($null -ne $c7) {
        Check (-not [bool]$c7.Saved) '7b 副本仍是未保存状态'
        Check ([string]$c7.Worksheets.Item(1).Range('A1').Value2 -eq '卸载前改过') '7b 改的内容还在'
        try { $c7.Close($false) } catch {}
    }
    Release-Com $c7
    Release-Com $fso
} catch {
    Check $false ("执行异常: " + $_.Exception.Message.Split("`n")[0])
} finally {
    if ($null -ne $wbS) { try { $wbS.Close($false) } catch {} }
    if ($null -ne $wbT) { try { $wbT.Close($false) } catch {} }
    if ($null -ne $wbU) { try { $wbU.Close($false) } catch {} }
    if ($null -ne $wbO) { try { $wbO.Close($false) } catch {} }
    if ($null -ne $xl) { try { $xl.Quit() } catch {} }
    Release-Com $xl
    if ($procId -gt 0) {
        $exited = Wait-Exit $procId 30
        if (-not $exited) { try { Stop-Process -Id $procId -Force } catch {}; Write-Host "    已清理残留测试实例 pid=$procId" }
    }
    if ($null -ne $guard) { try { if (-not $guard.HasExited) { $guard.Kill() } } catch {} }
    Set-Content -Path $stop -Value 'stop' -ErrorAction SilentlyContinue
    if ($null -ne $watchProc) { try { [void]$watchProc.WaitForExit(5000); if (-not $watchProc.HasExited) { $watchProc.Kill() } } catch {} }
}
if (Test-Path $log) {
    $lines = @([IO.File]::ReadAllLines($log, (New-Object System.Text.UTF8Encoding($false))) | Where-Object { $_.Trim().Length -gt 0 })
    # 只有加载项自己的模态框算失败：#32770 = VBA MsgBox / InputBox，bosa_sdm_* = Office 文件对话框。
    # NUIDialog 是 Excel 自身的界面面板（退出时的「文档恢复」等），不是加载项弹的，只打印不判失败。
    $bad = @($lines | Where-Object { $_ -match 'DLG class=#32770' -or $_ -match 'DLG class=bosa_sdm' })
    foreach ($l in @($lines | Where-Object { $_ -notmatch 'DLG class=#32770' -and $_ -notmatch 'DLG class=bosa_sdm' })) {
        Write-Host ('    提示：出现了非加载项对话框（不计失败）：' + $l)
    }
    Check ($bad.Count -eq 0) ("全程没有弹出加载项对话框（实际 $($bad.Count) 个：$($bad -join ' ; ')）")
} else { Check $true '全程没有弹出加载项对话框' }
if ($null -ne $script:subDrive) { try { & subst $script:subDrive /D } catch {}; Write-Host ("    清理：已解除 subst " + $script:subDrive); $script:subDrive = $null }
if (Test-Path $work) { Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue }
Write-Host ("通过 " + $script:pass + " 项，跳过 " + $script:skip + " 项（其中关键别名用例 " + $script:skipCritical + " 项）")
if (-not $script:ok) { Write-Host 'RESULT: FAIL'; exit 1 }
if ($script:skipCritical -gt 0) { Write-Host ("RESULT: SKIP " + $script:skipCritical); exit 2 }
Write-Host 'RESULT: PASS'
exit 0
