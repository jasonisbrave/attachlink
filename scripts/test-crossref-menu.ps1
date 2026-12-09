# =====================================================================
# AttachLink 入口回归（2.0：功能区取代单元格右键菜单）
# ---------------------------------------------------------------------
# 背景：1.9.3 的右键菜单是平面五项；2.0 起用户决定不再保留右键菜单，这些功能只从功能区
#   「AttachLink」选项卡进入（插入附件链接另有快捷键 Ctrl+Shift+K；归档功能已整体移除，不在本套件范围）。本套件随之改写，覆盖：
#   0. 静态断言（读源码，不启动 Excel）：
#      - 三个插入入口都不再调用 EnsureAttachDirPrompted（0 次调用）
#      - 底稿引用：FileDialog 在 TypeName(Selection) 校验之后；过程体不出现 ATTACH_FOLDER_NAME
#      - 插入附件：对话框标题含「直指原文件」；插入文件夹：linkAddr = srcDir（直指原文件夹）
#      - 全模块不再出现 lastNotifiedAttachDir；审计/清单/哈希/台账等已移除的过程名不存在
#      - 快捷键：HOTKEY_INSERT 为 ^+k（Ctrl+Shift+K）；三个模块里不再出现 ^+a（既不绑定也不重置）
#      - 右键菜单已取消：不再声明 RegisterMenu / AttachLink_EnsureMenu；右键事件处理不再补挂菜单
#      - 看门狗在位标记：RegisterBeacon 只放一个不可见、无标题、无 OnAction 的临时控件
#      - 四个链接入口 + 「打开源工作簿」仍是 Public 过程，且都由功能区回调 AttachLinkRibbon_OnAction 转调；
#        归档入口（AttachLink_ArchiveWithReFiling 及其辅助过程）已整体移除
#   1. 运行期（隐藏实例，打开 dist 产物并初始化）：
#      - Cell 命令栏上带 AttachLinkCtx 标签的控件恰为 1 个：不可见、无 OnAction、无标题
#      - Cell 命令栏上没有任何 AttachLink 菜单项（旧五项的标题、OnAction 都不在）
#      - 标记被外部删掉后，AttachLink_Initialize 能补回（看门狗每轮就是这么做的）；Auto_Close 会清掉
#      - 四个链接入口 + 「打开源工作簿」各自仍能走到自己的对话框：子进程调用入口，看护子进程记下对话框标题并关掉，
#        逐个核对标题（「打开源工作簿」由子进程先开始拾取再调用）
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-crossref-menu.ps1
# 期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败
# 红线：只结束自己拉起的实例；夹具放在 %TEMP%\opencode\crossrefmenu，结束后清理；不触碰已安装加载项。
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
param(
    [switch]$Watcher, [switch]$Child, [string]$Entry = '', [string]$WorkDir = '',
    [uint32]$TargetPid = 0, [string]$LogFile = '', [string]$StopFile = '', [int]$Seconds = 120
)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$repo = Split-Path -Parent $PSScriptRoot
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$bas  = Join-Path $repo 'src\AttachLink.bas'
$tw   = Join-Path $repo 'src\AttachLink.ThisWorkbook.vba'
$rib  = Join-Path $repo 'src\AttachLinkRibbon.bas'
$cell = Join-Path $repo 'src\AttachLinkCellRef.bas'
$xml  = Join-Path $repo 'src\ribbon\customUI.xml'
$work = Join-Path $env:TEMP 'opencode\crossrefmenu'
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class CR { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }'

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
    public static string Title(IntPtr h) { StringBuilder sb = new StringBuilder(512); GetWindowText(h, sb, 512); return sb.ToString(); }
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
    while ((Get-Date) -lt $deadline -and -not (Test-Path -LiteralPath $StopFile)) {
        foreach ($h in [DW]::Dialogs($TargetPid)) {
            if ($seen.ContainsKey($h)) { continue }
            $seen[$h] = $true
            $line = ('{0:HH:mm:ss.fff} DLG title={1}' -f (Get-Date), [DW]::Title($h))
            [IO.File]::AppendAllText($LogFile, $line + "`r`n", (New-Object System.Text.UTF8Encoding($false)))
            Start-Sleep -Milliseconds 300
            [void][DW]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)          # WM_CLOSE
            Start-Sleep -Milliseconds 600
            if ([DW]::IsWindow($h)) {
                foreach ($b in [DW]::OfClass($h, 'Button')) { [void][DW]::PostMessage($b, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) }   # BM_CLICK
            }
        }
        Start-Sleep -Milliseconds 200
    }
    exit 0
}

if ($Child) {
    # ---- 子进程：打开产物并初始化，打开夹具并选中单元格，然后调用指定入口（它会弹自己的对话框，由看护进程关掉）----
    $xl = $null; $wb = $null; $ws = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $cpid = [uint32]0
        [void][CR]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$cpid)
        $q = "'" + [IO.Path]::GetFileName($xlam) + "'!"
        $null = $xl.Workbooks.Open($xlam)
        $null = $xl.Run($q + 'AttachLink_Initialize')
        $wb = $xl.Workbooks.Open((Join-Path $WorkDir '底稿M.xlsx'))
        $ws = $wb.Worksheets.Item(1)
        [void]$wb.Activate()
        $addr = 'B2'
        if ($Entry -eq 'AttachLink_RenameLink') { $addr = 'D2' }
        $ok = $false
        for ($i = 0; $i -lt 3 -and -not $ok; $i++) {
            try { $ws.Range($addr).Select(); $ok = $true } catch { Start-Sleep -Milliseconds 400 }
        }
        if (-not $ok) { throw "选中 $addr 失败" }
        if ($Entry -eq 'AttachLinkCellRef_OpenSource') { $null = $xl.Run($q + 'AttachLinkCellRef_StartPick') }   # 先开始拾取，「打开源工作簿」才会弹文件对话框
        [IO.File]::WriteAllText((Join-Path $WorkDir 'child.ready'), [string]$cpid, $utf8)
        $null = $xl.Run($q + $Entry)
        Write-Output 'ENTRY-RETURNED'
        Write-Output ('B2=[' + [string]$ws.Range('B2').Text + '] D2=[' + [string]$ws.Range('D2').Text + ']')
    } catch {
        Write-Output ('ENTRY-ERROR: ' + $_.Exception.Message.Split("`n")[0])
    } finally {
        Release-Com $ws
        if ($null -ne $wb) { try { $wb.Close($false) } catch {} }
        Release-Com $wb
        if ($null -ne $xl) { try { $xl.Quit() } catch {} }
        Release-Com $xl
    }
    Write-Output 'CHILD-COMPLETED'
    exit 0
}

$script:ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; Write-Host "FAIL: $label" } else { Write-Host "pass: $label" } }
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
function Get-ProcBody([string]$Text, [string]$ProcName) {
    # 取「Public|Private Sub|Function <名>(」到最近一个 End Sub|End Function 之间的过程体
    $lines = @($Text -split "`r?`n")
    $start = -1
    $head = '^\s*(Public |Private )?(Sub|Function) ' + [regex]::Escape($ProcName) + '\s*\('
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match $head) { $start = $i; break } }
    if ($start -lt 0) { return $null }
    $body = New-Object System.Collections.Generic.List[string]
    for ($j = $start + 1; $j -lt $lines.Count; $j++) {
        if ($lines[$j] -match '^\s*End (Sub|Function)\s*$') { break }
        $body.Add($lines[$j])
    }
    return ($body -join "`n")
}
function Get-CellBarControls($app) {
    # 返回 Cell 命令栏全部顶层控件的 @{caption; onaction; tag; type; visible} 数组
    $out = @()
    $bar = $null; $ctrls = $null
    try {
        $bar = $app.CommandBars.Item('Cell')
        $ctrls = $bar.Controls
        for ($i = 1; $i -le [int]$ctrls.Count; $i++) {
            $c = $null
            try {
                $c = $ctrls.Item($i)
                $out += @{ caption = [string]$c.Caption; onaction = [string]$c.OnAction; tag = [string]$c.Tag; type = [int]$c.Type; visible = [bool]$c.Visible }
            } finally { Release-Com $c }
        }
    } finally { Release-Com $ctrls; Release-Com $bar }
    return $out
}
function Remove-MenuTagControls($app) {
    $bar = $null; $ctrls = $null
    try {
        $bar = $app.CommandBars.Item('Cell')
        $ctrls = $bar.Controls
        for ($i = [int]$ctrls.Count; $i -ge 1; $i--) {
            $c = $null
            try { $c = $ctrls.Item($i); if ([string]$c.Tag -eq 'AttachLinkCtx') { $c.Delete() } } finally { Release-Com $c }
        }
    } finally { Release-Com $ctrls; Release-Com $bar }
}
function Read-Utf8([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return '' }
    return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
}

# 旧右键菜单五项（1.9.3）的标题——现在不应再出现在 Cell 命令栏上（归档一项虽已移除，也照样不该回来）
$oldCaptions = @('插入附件链接（可多选）', '插入文件夹引用', '插入底稿引用', '归档（Re-Filing）', '重命名链接显示名')
$entries     = @('AttachLink_Insert', 'AttachLink_InsertFolder', 'AttachLink_InsertCrossRef', 'AttachLink_RenameLink', 'AttachLinkCellRef_OpenSource')
$dialogCases = @(
    @{ entry = 'AttachLink_Insert';             title = '选择要插入的附件' },
    @{ entry = 'AttachLink_InsertFolder';       title = '选择要引用的文件夹' },
    @{ entry = 'AttachLink_InsertCrossRef';     title = '第一步：选择要引用的底稿文件' },
    @{ entry = 'AttachLink_RenameLink';         title = 'AttachLink 重命名链接显示名' },
    @{ entry = 'AttachLinkCellRef_OpenSource';  title = '选择要引用的工作簿' }
)

'=== 0. 静态断言（源码） ==='
$srcText = ''; $twText = ''; $ribText = ''; $cellText = ''; $xmlText = ''
if (Test-Path -LiteralPath $bas) {
    $srcText = [IO.File]::ReadAllText($bas, [Text.Encoding]::UTF8)
    Check $true 'A0 src\AttachLink.bas 在'
} else {
    Check $false 'A0 找不到 src\AttachLink.bas'
}
foreach ($pair in @(@($tw, 'twText'), @($rib, 'ribText'), @($cell, 'cellText'), @($xml, 'xmlText'))) {
    if (Test-Path -LiteralPath $pair[0]) { Set-Variable -Name $pair[1] -Value ([IO.File]::ReadAllText($pair[0], [Text.Encoding]::UTF8)) }
}
Check ($twText -ne '' -and $ribText -ne '' -and $cellText -ne '' -and $xmlText -ne '') 'A1 ThisWorkbook / AttachLinkRibbon.bas / AttachLinkCellRef.bas / customUI.xml 都在'
if ($srcText -ne '') {
    $bodyIns    = Get-ProcBody $srcText 'AttachLink_Insert'
    $bodyFld    = Get-ProcBody $srcText 'AttachLink_InsertFolder'
    $bodyCross  = Get-ProcBody $srcText 'AttachLink_InsertCrossRef'
    Check (($bodyIns -split "`n" | Where-Object { $_ -match 'EnsureAttachDirPrompted' }).Count -eq 0) 'S1 AttachLink_Insert 不再调用 EnsureAttachDirPrompted'
    Check (($bodyFld -split "`n" | Where-Object { $_ -match 'EnsureAttachDirPrompted' }).Count -eq 0) 'S2 AttachLink_InsertFolder 不再调用 EnsureAttachDirPrompted'
    Check (($bodyCross -split "`n" | Where-Object { $_ -match 'EnsureAttachDirPrompted' }).Count -eq 0) 'S3 AttachLink_InsertCrossRef 不再调用 EnsureAttachDirPrompted'
    $selIdx = $bodyCross.IndexOf('TypeName(Selection)')
    $dlgIdx = $bodyCross.IndexOf('FileDialog')
    Check ($selIdx -ge 0 -and $dlgIdx -gt $selIdx) 'S4 底稿引用：FileDialog 在 TypeName(Selection) 校验之后'
    Check (($bodyCross -split "`n" | Where-Object { $_ -match 'ATTACH_FOLDER_NAME' }).Count -eq 0) 'S5 底稿引用过程体不出现 ATTACH_FOLDER_NAME'
    Check ($bodyIns -match '直指原文件') 'S6 插入附件：对话框标题含「直指原文件」'
    Check ($bodyFld -match 'linkAddr = srcDir') 'S7 插入文件夹：链接直指原文件夹（linkAddr = srcDir）'
    Check ($srcText -notmatch 'lastNotifiedAttachDir') 'S8 全模块不再出现 lastNotifiedAttachDir'
    foreach ($gone in @('AUDITLOG_FILE', 'AuditLoadEx', 'AttachLink_BuildIndex', 'AttachLink_Repair', 'AttachLink_UpdateVersion',
                        'AttachLink_DeleteAttachment', 'AttachLink_LedgerRegister', 'AttachLink_HashEngine',
                        'AttachLink_FolderNotice', 'AttachLink_ClearSelection', 'AttachLink_RenameDiag',
                        'AttachLink_ArchiveMigrate', 'AttachLink_SyncSourceUpdates')) {
        # 只查过程/常量声明（变更历史注释里提到旧名不算）
        $declPattern = '(?m)^\s*(Public |Private )?(Sub|Function|Const) ' + [regex]::Escape($gone)
        Check ($srcText -notmatch $declPattern) ("S9 已移除的过程/常量不在源码声明：{0}" -f $gone)
    }
    # ---- 快捷键：Ctrl+Shift+K = 插入附件链接；Ctrl+Shift+A 不再占用（只查代码，不查注释）----
    $codeOnly = (($srcText -split "`r?`n") | Where-Object { $_ -notmatch '^\s*''' }) -join "`n"
    $codeTw   = (($twText  -split "`r?`n") | Where-Object { $_ -notmatch '^\s*''' }) -join "`n"
    $codeRib  = (($ribText -split "`r?`n") | Where-Object { $_ -notmatch '^\s*''' }) -join "`n"
    $codeCell = (($cellText -split "`r?`n") | Where-Object { $_ -notmatch '^\s*''' }) -join "`n"
    Check ($codeOnly -match 'Public Const HOTKEY_INSERT As String = "\^\+k"') 'S10a HOTKEY_INSERT 为 "^+k"（Ctrl+Shift+K）'
    Check ($codeOnly -notmatch '"\^\+a"' -and $codeOnly -notmatch "'\^\+a'" -and $codeOnly -notmatch '\^%?\+a\b') 'S10b AttachLink.bas 代码里不再出现 ^+a（不绑定，也不重置 Ctrl+Shift+A）'
    Check ($codeTw -notmatch '\^\+a\b' -and $codeRib -notmatch '\^\+a\b' -and $codeCell -notmatch '\^\+a\b') 'S10c 其余两个模块与 ThisWorkbook 里也不出现 ^+a'
    Check ($codeOnly -match 'Application\.OnKey HOTKEY_INSERT, "AttachLink_Insert"' -and $codeOnly -match '(?m)Then Application\.OnKey HOTKEY_INSERT\s*$') 'S10d 绑定与解绑都走 HOTKEY_INSERT（没有写死按键）'
    # ---- 右键菜单已取消 ----
    Check ($codeOnly -notmatch '(?m)^\s*(Public |Private )?Sub (RegisterMenu|AttachLink_EnsureMenu)\b') 'S11a 不再声明 RegisterMenu / AttachLink_EnsureMenu'
    $rc = Get-ProcBody $twText 'app_SheetBeforeRightClick'
    Check ($null -ne $rc -and $rc -match 'AttachLink_NotifyNormalizeFailure' -and $rc -notmatch 'AttachLink_EnsureMenu') 'S11b 右键事件处理只保留归一化失败提醒，不再补挂菜单'
    Check ($codeOnly -notmatch 'AttachLink_EnsureMenu' -and $codeTw -notmatch 'AttachLink_EnsureMenu' -and $codeRib -notmatch 'AttachLink_EnsureMenu' -and $codeCell -notmatch 'AttachLink_EnsureMenu') 'S11c 任何模块都不再调用 AttachLink_EnsureMenu'
    # ---- 看门狗在位标记 ----
    $beacon = Get-ProcBody $srcText 'RegisterBeacon'
    Check ($null -ne $beacon -and $beacon -match 'beacon\.Tag = MENU_TAG' -and $beacon -match 'beacon\.Visible = False') 'S12a RegisterBeacon：打 MENU_TAG 标签并设为不可见'
    Check ($null -ne $beacon -and $beacon -match 'Controls\.Add\(1, , , 1, True\)' -and $beacon -notmatch '\.Caption\s*=' -and $beacon -notmatch '\.OnAction\s*=') 'S12b 在位标记是临时控件（Temporary = True），没有标题也没有 OnAction'
    $init = Get-ProcBody $srcText 'AttachLink_Initialize'
    Check ($null -ne $init -and $init -match 'RegisterBeacon True' -and $init.IndexOf('AttachLink_BindEvents') -lt $init.IndexOf('RegisterBeacon True')) 'S12c AttachLink_Initialize 先挂事件再放标记'
    $closeBody = Get-ProcBody $srcText 'Auto_Close'
    Check ($null -ne $closeBody -and $closeBody -match 'RegisterBeacon False') 'S12d Auto_Close 清掉标记'
    # ---- 入口仍是 Public 过程，并都由功能区回调转调 ----
    $onAction = Get-ProcBody $ribText 'AttachLinkRibbon_OnAction'
    $onActions = @([regex]::Matches($xmlText, '\bonAction="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
    foreach ($e in $entries) {
        $declText = if ($e -like 'AttachLinkCellRef_*') { $codeCell } else { $codeOnly }
        Check ($declText -match ('(?m)^Public (Sub|Function) ' + $e + '\b')) ("S13a {0} 仍是 Public 过程" -f $e)
        Check ($null -ne $onAction -and $onAction -match ('(?<![A-Za-z0-9_])' + $e + '(?![A-Za-z0-9_])')) ("S13b 功能区回调 AttachLinkRibbon_OnAction 转调 {0}" -f $e)
    }
    foreach ($gone in @('AttachLink_ArchiveWithReFiling', 'AttachLink_ReFilingExe', 'AttachLink_ReFilingLaunchCmd', 'ArchiveFolderGuard', 'ReFilingRunning')) {
        Check ($codeOnly -notmatch ('(?m)^\s*(Public |Private )?(Sub|Function) ' + $gone + '\b')) ("S13e 归档相关过程已移除：{0}" -f $gone)
    }
    Check ($onActions.Count -ge 5 -and @($onActions | Where-Object { $_ -notin @('AttachLinkRibbon_OnAction', 'AttachLinkRibbon_OnToggle') }).Count -eq 0) 'S13c customUI.xml 里每个 onAction 都指向 AttachLinkRibbon 的回调过程'
    Check ($xmlText.Contains('Ctrl+Shift+K') -and (-not $xmlText.Contains('Ctrl+Shift+A'))) 'S13d 屏幕提示里写的是快捷键 Ctrl+Shift+K'
    # 2026-12-08 第八轮：最右多了「更新」组（检查更新 / 归档工具更新），两个按钮也走 AttachLinkRibbon_OnAction（接线细节在 test-ribbon.ps1）
    Check ($onActions.Count -eq 9) "S13f onAction 共 9 个：四个链接按钮 + 打开源工作簿 + 插入引用 + 拾取开关 + 检查更新 + 归档工具更新（实际 $($onActions.Count)）"
    $updIds = @([regex]::Matches($xmlText, '<button id="(AttachLink\.Update\.[A-Za-z]+)"[^>]*onAction="AttachLinkRibbon_OnAction"') | ForEach-Object { $_.Groups[1].Value })
    Check (($updIds -join '|') -eq 'AttachLink.Update.Check|AttachLink.Update.Refiling') ('S13g「更新」组两个按钮的 onAction 也指向 AttachLinkRibbon_OnAction（实际 ' + ($updIds -join '|') + '）')
}

'=== 1. 运行期：右键菜单已取消，只剩看门狗用的不可见在位标记 ==='
$xl = $null; $guard = $null
$procId = [uint32]0
$fixture = Join-Path $work '底稿M.xlsx'
$attached = Join-Path $work '示例附件.txt'
try {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
    [void](New-Item -ItemType Directory -Path $work -Force)
    [IO.File]::WriteAllText($attached, 'crossrefmenu fixture', $utf8)

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    [void][CR]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    $guard = Start-Guard $procId 600
    $q = "'" + [IO.Path]::GetFileName($xlam) + "'!"
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run($q + 'AttachLink_Initialize')

    # 夹具：已保存的底稿，D2 带一个文件链接（重命名要用），B2 留空（插入要用）
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Range('A1').Value2 = 'crossrefmenu'
    $null = $ws.Hyperlinks.Add($ws.Range('D2'), $attached)
    $wb.SaveAs($fixture, 51)
    $wb.Close($false)
    Release-Com $ws; Release-Com $wb; $wb = $null; $ws = $null
    Check (Test-Path -LiteralPath $fixture) 'R0 夹具底稿M.xlsx 已建'

    $ctrls = @(Get-CellBarControls $xl)
    $tagged = @($ctrls | Where-Object { $_.tag -eq 'AttachLinkCtx' })
    Check ($ctrls.Count -gt 5) ("R1 Cell 命令栏可读（共 {0} 个顶层控件）" -f $ctrls.Count)
    Check ($tagged.Count -eq 1) ("R1 带 AttachLinkCtx 标签的控件恰为 1 个（实际 {0} 个）" -f $tagged.Count)
    if ($tagged.Count -ge 1) {
        Check (-not $tagged[0].visible) 'R1 在位标记不可见'
        Check ($tagged[0].onaction -eq '') 'R1 在位标记没有 OnAction'
        Check ($tagged[0].caption -eq '') 'R1 在位标记没有标题'
        Check ($tagged[0].type -eq 1) 'R1 在位标记类型为 1（按钮）'
    }
    Check (@($ctrls | Where-Object { $_.onaction -like '*AttachLink_*' }).Count -eq 0) 'R2 Cell 命令栏上没有 OnAction 指向 AttachLink 过程的菜单项'
    Check (@($ctrls | Where-Object { $oldCaptions -contains $_.caption }).Count -eq 0) 'R2 旧五项的标题都不在 Cell 命令栏上'
    Check (@($ctrls | Where-Object { $_.caption -like '*附件链接*' -or $_.caption -like '*Re-Filing*' }).Count -eq 0) 'R2 没有任何 AttachLink 字样的菜单项'

    Remove-MenuTagControls $xl
    Check (@(Get-CellBarControls $xl | Where-Object { $_.tag -eq 'AttachLinkCtx' }).Count -eq 0) 'R3 外部删掉在位标记后，Cell 命令栏上不再有 AttachLinkCtx 控件'
    $null = $xl.Run($q + 'AttachLink_Initialize')
    $again = @(Get-CellBarControls $xl | Where-Object { $_.tag -eq 'AttachLinkCtx' })
    Check ($again.Count -eq 1 -and -not $again[0].visible) 'R3 重新调用 AttachLink_Initialize 能补回 1 个不可见的在位标记（看门狗就是这么做）'
    $null = $xl.Run($q + 'Auto_Close')
    Check (@(Get-CellBarControls $xl | Where-Object { $_.tag -eq 'AttachLinkCtx' }).Count -eq 0) 'R3 Auto_Close 清掉在位标记'
    $null = $xl.Run($q + 'AttachLink_Initialize')
    Check (@(Get-CellBarControls $xl | Where-Object { $_.tag -eq 'AttachLinkCtx' }).Count -eq 1) 'R3 再次初始化后在位标记回到 1 个'
} catch {
    Check $false ("执行异常: " + $_.Exception.Message.Split("`n")[0])
} finally {
    if ($null -ne $xl) { try { $xl.Quit() } catch {} }
    Release-Com $xl; $xl = $null
    if ($procId -gt 0) {
        $exited = Wait-Exit $procId 30
        if (-not $exited) { try { Stop-Process -Id $procId -Force } catch {}; Write-Host "    已清理残留测试实例 pid=$procId" }
    }
    if ($null -ne $guard) { try { if (-not $guard.HasExited) { $guard.Kill() } } catch {} }
}

'=== 2. 四个链接入口 + 「打开源工作簿」各自仍能走到自己的对话框（子进程 + 看护进程）==='
if (Test-Path -LiteralPath (Join-Path $work 'child.ready')) { Remove-Item -LiteralPath (Join-Path $work 'child.ready') -Force }
foreach ($case in $dialogCases) {
    if (-not (Test-Path -LiteralPath $fixture)) {
        Check $false ("{0}：夹具缺失，跳过" -f $case.entry)
        continue
    }
    $ready = Join-Path $work 'child.ready'
    $log   = Join-Path $work ('watch-' + $case.entry + '.log')
    $stop  = Join-Path $work ('watch-' + $case.entry + '.stop')
    $cout  = Join-Path $work ('child-' + $case.entry + '.out')
    foreach ($f in @($ready, $log, $stop, $cout)) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
    $p = $null; $w = $null; $cpid = [uint32]0
    try {
        $p = Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"", '-Child', '-Entry', $case.entry, '-WorkDir', "`"$work`"") -RedirectStandardOutput $cout -PassThru -WindowStyle Hidden
        $deadline = (Get-Date).AddSeconds(60)
        while (-not (Test-Path -LiteralPath $ready) -and -not $p.HasExited -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 250 }
        if (Test-Path -LiteralPath $ready) { $cpid = [uint32]([IO.File]::ReadAllText($ready, [Text.Encoding]::UTF8).Trim()) }
        if ($cpid -gt 0) {
            $w = Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"", '-Watcher', '-TargetPid', [string]$cpid, '-LogFile', "`"$log`"", '-StopFile', "`"$stop`"", '-Seconds', '90') -PassThru -WindowStyle Hidden
        }
        $done = $p.WaitForExit(100000)
        if (-not $done) {
            try { $p.Kill() } catch {}
            if ($cpid -gt 0) { try { Stop-Process -Id $cpid -Force -ErrorAction SilentlyContinue } catch {} }
        }
        if ($null -ne $w) {
            [IO.File]::WriteAllText($stop, 'stop', $utf8)
            [void]$w.WaitForExit(15000)
            if (-not $w.HasExited) { try { $w.Kill() } catch {} }
        }
        $logText = Read-Utf8 $log
        $outText = Read-Utf8 $cout
        Check ($done -and $outText -match 'CHILD-COMPLETED' -and $outText -match 'ENTRY-RETURNED' -and $outText -notmatch 'ENTRY-ERROR') ("{0}：可调用、正常返回" -f $case.entry)
        Check ($logText -like ('*title=' + $case.title + '*')) ("{0}：走到了自己的对话框「{1}」" -f $case.entry, $case.title)
        if ($logText -notlike ('*title=' + $case.title + '*')) { Write-Host ('    看护日志：' + ($logText -replace "`r?`n", ' ‖ ')) }
        if ($case.entry -eq 'AttachLink_Insert' -and $outText -match 'B2=\[(.*?)\] ') { Check ($Matches[1] -eq '') 'AttachLink_Insert：对话框被取消后 B2 未被改动' }
    } catch {
        Check $false ("{0}：执行异常 {1}" -f $case.entry, $_.Exception.Message.Split("`n")[0])
    } finally {
        if ($null -ne $p -and -not $p.HasExited) { try { $p.Kill() } catch {} }
        if ($null -ne $w -and -not $w.HasExited) { try { $w.Kill() } catch {} }
    }
}
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host ("RESULT: " + $(if ($script:ok) { 'PASS' } else { 'FAIL' }))
if ($script:ok) { exit 0 } else { exit 1 }
