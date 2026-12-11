# =====================================================================
# AttachLink 1.7.1 功能区（Ribbon）测试
# ---------------------------------------------------------------------
# 覆盖：
#   1. 静态（不启动 Excel）
#      a. 标记 src\ribbon\customUI.xml：build\assert-ribbon.ps1 闸门（命名空间、元素与属性白名单、keytip、
#         id 唯一、静态 / 动态提示不并存、回调签名与分发表交叉核对）+ 图标名单 build\imageMso-ok.txt
#      b. 1.7.3 结构表：选项卡 AttachLink（KeyTip K）= 链接 | 引用 | 附件管理 | 归档清理 | 更新；
#         11 个静态按钮逐项核对 id / 大小 / 标签 / KeyTip / 图标 / 屏幕提示，另核对拾取开关、
#         打开源工作簿、插入引用三个动态控件与两行实时预览（动态标签，回调逐项连对）
#      c. 中文核对：组名、按钮名、屏幕提示、超级提示都是中文；拉丁字母只允许出现在选项卡名
#         （产品名 AttachLink，用户认可）、快捷键写法 Ctrl+Shift+K、产品名 Excel
#      d. 源码约定：回调签名（button 的 onAction 一个参数、取值回调两个参数、没有 Optional、都有 On Error、
#         不读 control.Context）；分发表覆盖 1.7.0 右键菜单的九项入口 + 检查更新 + 清除链接；
#         Excel 下只注册不可见的在位标记（RegisterBeacon），右键菜单只在 WPS 表格下注册（RegisterContextMenu）；
#         快捷键 Ctrl+Shift+K 归插入、清单体检不再占快捷键；版本号 1.7.1；检查更新用 WScript.Shell.Run 异步启动（发布页走 rundll32，窗口样式 1）
#   2. 运行期（隐藏 Excel，只结束自己拉起的实例；产物先复制成不重名的文件名再打开）
#      - 回调逐个可调用；反向对照：不存在的回调名不返回 OK
#      - 可用性矩阵：没有工作簿时十个业务按钮置灰、检查更新可用；有工作簿时全部可用
#      - 在位标记：初始化后「1|0|0」（一个带 Tag 的控件，不可见，没有标题和动作）；重复初始化不叠加；
#        被外部删除后能重建；Auto_Close 后清空；单元格命令栏上没有 1.7.0 的可见菜单项
#      - 检查更新：副本路径与参数拼装；副本不在 → 走发布页（只验计划，不真的打开浏览器）；
#        副本在 → 用一个只记录参数的假安装器验证「异步启动 + 参数 /ribbon-check-update + 不阻塞 Excel」；
#        状态栏提示按时自动清除、可取消、会恢复原先的文字
#   3. -Visible：可见实例（功能区只在可见实例里加载）——窗口压到屏幕最下方、不抢焦点；逐个按钮真实点击，
#      看护子进程记录弹出的对话框并立即关闭（只用关闭消息或「取消 / 否」，从不点「确定 / 是」）；
#      -ShotDir 存截图。默认不点「检查更新」（本机没有安装器副本时会打开浏览器；-ClickUpdate 才点）
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-ribbon.ps1 [-Visible [-ShotDir 目录] [-ClickUpdate]]
# 期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败
# 前提：先运行 build\build.ps1 生成 dist\AttachLink.xlam（本测试不需要「信任访问 VBA 工程对象模型」）
# 红线：只结束自己拉起的 Excel 实例；不触碰已安装的加载项；默认不打开浏览器、不运行真的安装器
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）
# =====================================================================
param(
    [switch]$Visible,
    [string]$ShotDir = '',
    [switch]$ClickUpdate,
    [switch]$Watcher, [uint32]$TargetPid = 0, [string]$LogFile = '', [string]$StopFile = '', [int]$WatcherSeconds = 900
)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$script:ok = $true
$script:nPass = 0; $script:nFail = 0
function Check($cond, $label) {
    if (-not $cond) { $script:ok = $false; $script:nFail++; Write-Host "FAIL: $label" }
    else { $script:nPass++; Write-Host "pass: $label" }
}
function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}

# 窗口辅助（看护子进程与可见实例共用）
Add-Type -TypeDefinition @"
using System; using System.Collections.Generic; using System.Runtime.InteropServices; using System.Text;
public static class Rw {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr h, ref POINT p);
    [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr h, int cmd);
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr a, int x, int y, int cx, int cy, uint f);
    [DllImport("user32.dll")] static extern bool RedrawWindow(IntPtr h, IntPtr r, IntPtr rg, uint f);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern int GetSystemMetrics(int n);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT p);
    public static List<IntPtr> Tops(uint pid) {
        var r = new List<IntPtr>();
        EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h)) r.Add(h); return true; }, IntPtr.Zero);
        return r;
    }
    public static List<IntPtr> Kids(IntPtr p) {
        var r = new List<IntPtr>();
        EnumChildWindows(p, (h, l) => { r.Add(h); return true; }, IntPtr.Zero);
        return r;
    }
    public static string Cls(IntPtr h) { var sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
    public static string Txt(IntPtr h) { var sb = new StringBuilder(4096); GetWindowText(h, sb, 4096); return sb.ToString(); }
    public static int[] Rect(IntPtr h) { RECT r; GetWindowRect(h, out r); return new int[] { r.L, r.T, r.R - r.L, r.B - r.T }; }
    public static string DialogText(IntPtr h) {
        var parts = new List<string>();
        foreach (IntPtr c in Kids(h)) { string cls = Cls(c); if (cls == "Static" || cls == "Edit" || cls == "RichEdit" || cls == "RICHEDIT50W") { string t = Txt(c); if (t.Length > 0) parts.Add(t); } }
        return string.Join(" / ", parts.ToArray());
    }
    public static List<IntPtr> Buttons(IntPtr h) {
        var r = new List<IntPtr>();
        foreach (IntPtr c in Kids(h)) { if (Cls(c) == "Button" && IsWindowVisible(c)) r.Add(c); }
        return r;
    }
    public static string ButtonTitles(IntPtr h) {
        var parts = new List<string>();
        foreach (IntPtr c in Buttons(h)) { parts.Add(Txt(c)); }
        return string.Join("|", parts.ToArray());
    }
    public static IntPtr FindAt(IntPtr parent, string cls, int x, int y) {
        foreach (IntPtr h in Kids(parent)) {
            if (Cls(h) != cls || !IsWindowVisible(h)) continue;
            RECT r; GetWindowRect(h, out r);
            if (x >= r.L && x < r.R && y >= r.T && y < r.B) return h;
        }
        return IntPtr.Zero;
    }
    static IntPtr LParam(IntPtr h, int x, int y) { POINT p = new POINT(); p.X = x; p.Y = y; ScreenToClient(h, ref p); return (IntPtr)(((int)p.Y << 16) | ((int)p.X & 0xFFFF)); }
    public static string Click(IntPtr h, int x, int y) {
        IntPtr lp = LParam(h, x, y);
        PostMessage(h, 0x0200, (IntPtr)0, lp); System.Threading.Thread.Sleep(120);
        PostMessage(h, 0x0200, (IntPtr)0, lp); System.Threading.Thread.Sleep(60);
        PostMessage(h, 0x0201, (IntPtr)1, lp); System.Threading.Thread.Sleep(90);
        PostMessage(h, 0x0202, (IntPtr)0, lp);
        return "posted";
    }
    public static string Hover(IntPtr h, int x, int y, int times, int gapMs) {
        IntPtr lp = LParam(h, x, y);
        for (int i = 0; i < times; i++) { PostMessage(h, 0x0200, (IntPtr)0, lp); System.Threading.Thread.Sleep(gapMs); }
        return "hovered";
    }
    public static string Lower(IntPtr h, int x, int y, int cx, int cy) {
        ShowWindowAsync(h, 4); System.Threading.Thread.Sleep(300);
        bool ok = SetWindowPos(h, new IntPtr(1), x, y, cx, cy, 0x0010);
        return ok ? "lower ok" : "lower false";
    }
    public static string Raise(IntPtr h) { return SetWindowPos(h, new IntPtr(-1), 0, 0, 0, 0, 0x0053).ToString(); }
    public static string Unraise(IntPtr h) { return SetWindowPos(h, new IntPtr(-2), 0, 0, 0, 0, 0x0013).ToString(); }
    public static string Redraw(IntPtr h) { return RedrawWindow(h, IntPtr.Zero, IntPtr.Zero, 0x0185).ToString(); }
    public static void Dpi() { SetProcessDPIAware(); }
    public static int[] Cursor() { POINT p; GetCursorPos(out p); return new int[] { p.X, p.Y }; }
    public static bool MoveCursor(int x, int y) { return SetCursorPos(x, y); }
}
"@
[Rw]::Dpi() | Out-Null

# ---------------------------------------------------------------------
# 看护子进程模式：盯住测试实例弹出的对话框——记下标题和正文，随后立即关闭。
# 只用「关闭」消息（对「确定 / 取消」「是 / 否」框相当于取消或否），框还在时才去点「取消 / 否」类按钮；
# 从不点「确定」「是」（附件删除的确认框点「确定」就真删了）
# ---------------------------------------------------------------------
if ($Watcher) {
    $deadline = (Get-Date).AddSeconds($WatcherSeconds)
    $seen = New-Object 'System.Collections.Generic.HashSet[long]'
    $wlog = New-Object System.Collections.Generic.List[string]
    $utf8bom = New-Object System.Text.UTF8Encoding($true)
    $watch = { [IO.File]::WriteAllLines($LogFile, [string[]]$wlog.ToArray(), $utf8bom) }
    while ((Get-Date) -lt $deadline -and -not (Test-Path -LiteralPath $StopFile)) {
        foreach ($h in [Rw]::Tops($TargetPid)) {
            $cls = [Rw]::Cls($h)
            if ($cls -ne '#32770' -and $cls -ne 'NUIDialog' -and $cls -notlike 'bosa_sdm*') { continue }
            $key = $h.ToInt64()
            if ($seen.Contains($key)) { continue }
            [void]$seen.Add($key)
            $stamp = (Get-Date).ToString('HH:mm:ss.fff')
            $wlog.Add(('{0} DLG class={1} title=「{2}」 text=「{3}」 buttons=[{4}]' -f $stamp, $cls, [Rw]::Txt($h), [Rw]::DialogText($h), [Rw]::ButtonTitles($h)))
            . $watch
            Start-Sleep -Milliseconds 350
            if ([Rw]::IsWindow($h) -and [Rw]::IsWindowVisible($h)) {
                [void][Rw]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
                $wlog.Add(('{0} CLOSE 已发关闭消息' -f (Get-Date).ToString('HH:mm:ss.fff'))); . $watch
            }
            Start-Sleep -Milliseconds 700
            if ([Rw]::IsWindow($h) -and [Rw]::IsWindowVisible($h)) {
                $clicked = $false
                foreach ($b in [Rw]::Buttons($h)) {
                    $bt = [Rw]::Txt($b)
                    if ($bt -match '^&?(取消|否|No|Cancel|关闭)') {
                        [void][Rw]::PostMessage($b, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
                        $wlog.Add(('{0} BUTTON 框还在，点了「{1}」' -f (Get-Date).ToString('HH:mm:ss.fff'), $bt)); $clicked = $true
                        break
                    }
                }
                if (-not $clicked) { $wlog.Add(('{0} STILL-OPEN 框没关掉，也没有取消类按钮（未点任何按钮）' -f (Get-Date).ToString('HH:mm:ss.fff'))) }
                . $watch
            }
        }
        Start-Sleep -Milliseconds 150
    }
    $wlog.Add('WATCHER END'); . $watch
    exit 0
}

# ---------------------------------------------------------------------
# 路径与源码（放在点源 assert-ribbon.ps1 之后定义：它自带的 param 会覆盖同名变量）
# ---------------------------------------------------------------------
. (Join-Path $PSScriptRoot '..\build\assert-ribbon.ps1')
$repo = Split-Path -Parent $PSScriptRoot
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$srcXml = Join-Path $repo 'src\ribbon\customUI.xml'
$ribbonBas = Join-Path $repo 'src\AttachLinkRibbon.bas'
$bas = Join-Path $repo 'src\AttachLink.bas'
$twSrc = Join-Path $repo 'src\AttachLink.ThisWorkbook.vba'
$imageList = Join-Path $repo 'build\imageMso-ok.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$utf8bom = New-Object System.Text.UTF8Encoding($true)
function Read-Src([string]$p) { return [System.IO.File]::ReadAllText($p, $utf8) }
function Get-ProcBody([string]$Text, [string]$ProcName) {
    $m = [regex]::Match($Text, '(?ms)^[ \t]*(Public |Private )?(Sub|Function)[ \t]+' + [regex]::Escape($ProcName) + '[ \t]*\(.*?^[ \t]*End \2[ \t]*\r?$')
    if ($m.Success) { return $m.Value } else { return $null }
}
function Get-Const([string]$Text, [string]$name) {
    $m = [regex]::Match($Text, '(?m)^[ \t]*(Public |Private )?Const[ \t]+' + [regex]::Escape($name) + '[ \t]+As[ \t]+\w+[ \t]*=[ \t]*"([^"]*)"')
    if ($m.Success) { return $m.Groups[2].Value } else { return $null }
}

'=== 1a. 标记闸门（build\assert-ribbon.ps1）==='
$imageMsoOk = @(Get-Content -LiteralPath $imageList -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') })
Check ($imageMsoOk.Count -ge 60) "图标名单 build\imageMso-ok.txt 可读（$($imageMsoOk.Count) 个名字）"
$warn = @()
try {
    $markup = Assert-RibbonMarkup -XmlPath $srcXml -ModulePath $ribbonBas -EntryModulePath $bas -TabId 'AttachLink.Tab' -ImageMsoOk $imageMsoOk
    $warn = @($markup.Warnings | Where-Object { $_ })
    Check $true ("闸门通过：选项卡 {0}，{1} 个组、{2} 个控件、回调 {3} 个" -f $markup.TabId, $markup.Groups, $markup.Controls, $markup.Callbacks)
} catch {
    Check $false ('闸门未通过：' + $_.Exception.Message.Split("`n")[0])
}
Check ($warn.Count -eq 0) '所有 imageMso 都在本机验证过的名单里'

'=== 1b. 1.7.3 结构表 ==='
# 组 id|组名|控件 id|大小|标签|KeyTip|图标|屏幕提示|入口过程（静态按钮）
$expect = @(
    'AttachLink.Group.Link|链接|AttachLink.InsertFiles|large|附件链接|A|AttachFile|插入附件链接（可多选）|AttachLink_Insert',
    'AttachLink.Group.Link|链接|AttachLink.InsertFolder|small|文件夹引用|F|Folder|插入文件夹引用|AttachLink_InsertFolder',
    'AttachLink.Group.Link|链接|AttachLink.RenameLink|small|重命名|N|Rename|重命名链接显示名|AttachLink_RenameLink',
    'AttachLink.Group.Ref|引用|AttachLink.InsertCrossRef|large|底稿引用|R|CrossReferenceInsert|插入底稿引用|AttachLink_InsertCrossRef',
    'AttachLink.Group.Manage|附件管理|AttachLink.BuildIndex|large|清单体检|I|CreateReport|附件清单 / 体检|AttachLink_BuildIndex',
    'AttachLink.Group.Manage|附件管理|AttachLink.Repair|small|断链修复|B|HyperlinkEdit|附件断链修复|AttachLink_Repair',
    'AttachLink.Group.Manage|附件管理|AttachLink.UpdateVersion|small|版本更新|V|Import|附件版本更新|AttachLink_UpdateVersion',
    'AttachLink.Group.Archive|归档清理|AttachLink.ArchiveMigrate|large|归档迁移|G|Archive|归档迁移（批量）|AttachLink_ArchiveMigrate',
    'AttachLink.Group.Archive|归档清理|AttachLink.DeleteAttachment|small|附件删除|D|Delete|附件删除（删链接+文件）|AttachLink_DeleteAttachment',
    'AttachLink.Group.Archive|归档清理|AttachLink.ClearSelection|small|清除链接|C|HyperlinkRemove|清除选区链接|AttachLink_ClearSelection',
    'AttachLink.Group.Update|更新|AttachLink.CheckUpdate|small|检查更新|U|RefreshAll|检查更新|AttachLink_CheckUpdate'
)
# 动态控件（标签 / 屏幕提示 / 详细说明由回调取）：组 id|组名|控件 id|类型|大小|KeyTip|图标|onAction
$dyn = @(
    'AttachLink.Group.Ref|引用|AttachLink.CellRef.Pick|toggleButton|large|P|SelectCell|AttachLinkRibbon_OnToggle',
    'AttachLink.Group.Ref|引用|AttachLink.CellRef.Open|button|small|O|FileOpen|AttachLinkRibbon_OnAction',
    'AttachLink.Group.Ref|引用|AttachLink.CellRef.Insert|button|large|T|HyperlinkInsert|AttachLinkRibbon_OnAction'
)
# 实时预览两行：标签 / 屏幕提示 / 详细说明都走回调
$labelIds = @('AttachLink.CellRef.CopyLabel', 'AttachLink.CellRef.PasteLabel')
$xml = New-Object System.Xml.XmlDocument
$xml.Load($srcXml)
$nsm = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$nsm.AddNamespace('r', 'http://schemas.microsoft.com/office/2006/01/customui')
$tabs = $xml.SelectNodes('/r:customUI/r:ribbon/r:tabs/r:tab', $nsm)
Check ($tabs.Count -eq 1) '标记里恰好一个选项卡'
if ($tabs.Count -eq 1) {
    $tab = $tabs[0]
    Check ($tab.GetAttribute('id') -eq 'AttachLink.Tab') '选项卡 id = AttachLink.Tab'
    Check ($tab.GetAttribute('label') -eq 'AttachLink') '选项卡名称 = AttachLink（产品名，用户认可保留）'
    Check ($tab.GetAttribute('keytip') -eq 'K') '选项卡 KeyTip = K'
    foreach ($a in 'idQ', 'idMso', 'insertAfterQ', 'insertBeforeQ', 'insertAfterMso', 'insertBeforeMso', 'visible', 'getVisible') {
        Check (-not $tab.HasAttribute($a)) "选项卡不带定位 / 可见性属性（$a）"
    }
    $groups = @($tab.SelectNodes('r:group', $nsm))
    $expGroups = @($expect | ForEach-Object { ($_ -split '\|')[0, 1] -join '|' } | Select-Object -Unique)
    Check ($groups.Count -eq $expGroups.Count) "组数 = $($expGroups.Count)（实际 $($groups.Count)）"
    for ($i = 0; $i -lt [Math]::Min($groups.Count, $expGroups.Count); $i++) {
        $eg = $expGroups[$i] -split '\|'
        Check ($groups[$i].GetAttribute('id') -eq $eg[0] -and $groups[$i].GetAttribute('label') -eq $eg[1]) "第 $($i + 1) 组 = $($eg[1])（$($eg[0])）"
    }
    $bad = $xml.SelectNodes('//r:menu | //r:splitButton | //r:gallery | //r:checkBox | //r:dropDown | //r:editBox | //r:comboBox | //r:separator | //r:box | //r:buttonGroup | //r:dynamicMenu | //r:control', $nsm)
    Check ($bad.Count -eq 0) "没有表外的控件类型、分隔线和容器（实际 $($bad.Count)）"
    $toggles = @($xml.SelectNodes('//r:toggleButton', $nsm))
    Check ($toggles.Count -eq 1 -and $toggles[0].GetAttribute('id') -eq 'AttachLink.CellRef.Pick') '恰好一个拾取开关（toggleButton）'
    $lcs = @($xml.SelectNodes('//r:labelControl', $nsm))
    Check ($lcs.Count -eq 2) "实时预览恰好两行（labelControl，实际 $($lcs.Count)）"
    $allButtons = @($xml.SelectNodes('//r:button', $nsm))
    Check ($allButtons.Count -eq 13) "普通按钮总数 = 13（实际 $($allButtons.Count)）"
    foreach ($row in $expect) {
        $f = $row -split '\|'
        $node = $xml.SelectSingleNode("//r:group[@id='$($f[0])']/r:button[@id='$($f[2])']", $nsm)
        Check ($null -ne $node) "控件存在且在「$($f[1])」组里：$($f[2])"
        if ($null -eq $node) { continue }
        $size = 'small'; if ($node.HasAttribute('size')) { $size = $node.GetAttribute('size') }
        Check ($size -eq $f[3]) "$($f[4])：大小 = $($f[3])"
        Check ($node.GetAttribute('label') -eq $f[4]) "$($f[2])：标签 = $($f[4])"
        Check ($node.GetAttribute('keytip') -eq $f[5]) "$($f[4])：KeyTip = $($f[5])"
        Check ($node.GetAttribute('imageMso') -eq $f[6]) "$($f[4])：图标 = $($f[6])"
        Check ($node.GetAttribute('screentip') -eq $f[7]) "$($f[4])：屏幕提示 = $($f[7])"
        $super = $node.GetAttribute('supertip')
        Check ($super.Length -ge 12) "$($f[4])：超级提示已写（$($super.Length) 字）"
        foreach ($a in 'getLabel', 'getScreentip', 'getSupertip', 'getKeytip', 'getImage', 'getVisible') {
            Check (-not $node.HasAttribute($a)) "$($f[4])：提示文字是静态的，没有并存 $a（并存 = 功能区被静默丢弃）"
        }
        Check ($node.GetAttribute('getEnabled') -eq 'AttachLinkRibbon_GetEnabled') "$($f[4])：getEnabled = AttachLinkRibbon_GetEnabled"
        Check ($node.GetAttribute('onAction') -eq 'AttachLinkRibbon_OnAction') "$($f[4])：onAction = AttachLinkRibbon_OnAction"
    }
    foreach ($row in $dyn) {
        $f = $row -split '\|'
        $node = $xml.SelectSingleNode("//r:group[@id='$($f[0])']/r:$($f[3])[@id='$($f[2])']", $nsm)
        Check ($null -ne $node) "动态控件存在且在「$($f[1])」组里：$($f[2])"
        if ($null -eq $node) { continue }
        $size = 'small'; if ($node.HasAttribute('size')) { $size = $node.GetAttribute('size') }
        Check ($size -eq $f[4]) "$($f[2])：大小 = $($f[4])"
        Check (-not $node.HasAttribute('label')) "$($f[2])：标签由 getLabel 动态取（不写静态 label）"
        Check ($node.GetAttribute('getLabel') -eq 'AttachLinkRibbon_GetLabel') "$($f[2])：getLabel = AttachLinkRibbon_GetLabel"
        Check ($node.GetAttribute('keytip') -eq $f[5]) "$($f[2])：KeyTip = $($f[5])"
        Check ($node.GetAttribute('imageMso') -eq $f[6]) "$($f[2])：图标 = $($f[6])"
        Check ($node.GetAttribute('getScreentip') -eq 'AttachLinkRibbon_GetScreentip') "$($f[2])：getScreentip 已接"
        Check ($node.GetAttribute('getSupertip') -eq 'AttachLinkRibbon_GetSupertip') "$($f[2])：getSupertip 已接"
        Check (-not $node.HasAttribute('screentip') -and -not $node.HasAttribute('supertip')) "$($f[2])：静态 / 动态提示不并存"
        Check ($node.GetAttribute('getEnabled') -eq 'AttachLinkRibbon_GetEnabled') "$($f[2])：getEnabled 已接"
        Check ($node.GetAttribute('onAction') -eq $f[7]) "$($f[2])：onAction = $($f[7])"
        if ($f[3] -eq 'toggleButton') { Check ($node.GetAttribute('getPressed') -eq 'AttachLinkRibbon_GetPressed') "$($f[2])：getPressed 已接" }
    }
    foreach ($id in $labelIds) {
        $node = $xml.SelectSingleNode("//r:labelControl[@id='$id']", $nsm)
        Check ($null -ne $node) "预览行存在：$id"
        if ($null -eq $node) { continue }
        Check ($node.GetAttribute('getLabel') -eq 'AttachLinkRibbon_GetLabel') "$id：getLabel 已接"
        Check ($node.GetAttribute('getScreentip') -eq 'AttachLinkRibbon_GetScreentip') "$id：getScreentip 已接"
        Check ($node.GetAttribute('getSupertip') -eq 'AttachLinkRibbon_GetSupertip') "$id：getSupertip 已接"
        Check (-not $node.HasAttribute('label') -and -not $node.HasAttribute('screentip') -and -not $node.HasAttribute('supertip')) "$id：不写静态文字"
    }
    $keytips = @($xml.SelectNodes('//r:button | //r:toggleButton', $nsm) | ForEach-Object { $_.GetAttribute('keytip') })
    Check (($keytips | Select-Object -Unique).Count -eq $keytips.Count) '按钮 KeyTip 互不重复'
}

'=== 1c. 中文核对 ==='
Check ($tabs.Count -eq 1 -and $tabs[0].GetAttribute('label') -eq 'AttachLink') '选项卡名称是产品名 AttachLink（中文要求里用户认可的例外）'
foreach ($row in $expect) {
    $f = $row -split '\|'
    $node = $xml.SelectSingleNode("//r:button[@id='$($f[2])']", $nsm)
    if ($null -eq $node) { continue }
    foreach ($pair in @(@('组名', $f[1]), @('按钮名', $f[4]), @('屏幕提示', $node.GetAttribute('screentip')), @('超级提示', $node.GetAttribute('supertip')))) {
        $rest = $pair[1] -replace 'Ctrl\+Shift\+K', '' -replace 'Excel', ''
        Check (($pair[1] -match '[\u4E00-\u9FFF]') -and ($rest -notmatch '[A-Za-z]')) "$($f[4])：$($pair[0])是中文（$($pair[1])）"
    }
}
foreach ($row in $expect) {
    $f = $row -split '\|'
    $han = [regex]::Matches($f[4], '[\u4E00-\u9FFF]').Count
    if ($f[3] -eq 'large') { Check ($han -eq 4) "$($f[4])：大按钮标签 4 个字（折成两行，每行 2 字）" }
    else { Check ($han -ge 2 -and $han -le 5) "$($f[4])：小按钮标签一行放得下（$han 个字）" }
}

'=== 1d. 源码约定 ==='
$rb = Read-Src $ribbonBas
$bs = Read-Src $bas
$twText = Read-Src $twSrc
$sig = [ordered]@{
    OnLoad = 'Public Sub AttachLinkRibbon_OnLoad(ByVal ribbon As Object)'
    OnAction = 'Public Sub AttachLinkRibbon_OnAction(ByVal control As Object)'
    OnToggle = 'Public Sub AttachLinkRibbon_OnToggle(ByVal control As Object, ByVal pressed As Variant)'
    GetEnabled = 'Public Sub AttachLinkRibbon_GetEnabled(ByVal control As Object, ByRef enabled As Variant)'
    GetLabel = 'Public Sub AttachLinkRibbon_GetLabel(ByVal control As Object, ByRef label As Variant)'
    GetScreentip = 'Public Sub AttachLinkRibbon_GetScreentip(ByVal control As Object, ByRef screentip As Variant)'
    GetSupertip = 'Public Sub AttachLinkRibbon_GetSupertip(ByVal control As Object, ByRef supertip As Variant)'
    GetPressed = 'Public Sub AttachLinkRibbon_GetPressed(ByVal control As Object, ByRef pressed As Variant)'
}
foreach ($k in $sig.Keys) {
    $name = 'AttachLinkRibbon_' + $k
    Check ($rb.Contains($sig[$k])) "$name 签名逐字正确：$($sig[$k])"
    $body = Get-ProcBody $rb $name
    Check ($null -ne $body) "$name 有过程体"
    if ($null -ne $body) {
        Check ($body -match 'On Error') "$name 里有 On Error 兜底"
        Check ($body -notmatch 'Optional') "$name 没有 Optional 形参"
        Check ($body -notmatch '\.Context') "$name 不读 control.Context"
    }
}
Check ((Get-Const $rb 'ATTACHLINK_RIBBON_TAB_ID') -eq 'AttachLink.Tab') 'ATTACHLINK_RIBBON_TAB_ID = AttachLink.Tab'
Check ($rb -notmatch 'As[ \t]+IRibbonUI|As[ \t]+IRibbonControl') '回调模块不引用 Office 类型库（全程晚绑定）'
$stBody = Get-ProcBody $rb 'AttachLinkRibbon_SelfTest'
Check ($null -ne $stBody -and $rb.Contains('Public Function AttachLinkRibbon_SelfTest()')) 'AttachLinkRibbon_SelfTest 是无参 Public Function'

# 分发表：只解析 OnAction 的 Select Case（LabelFor / SupertipFor 里的同名 Case 目标是字符串）
$cellref = Read-Src (Join-Path $repo 'src\AttachLinkCellRef.bas')
$onActionBody = Get-ProcBody $rb 'AttachLinkRibbon_OnAction'
$disp = @{}
foreach ($m in [regex]::Matches($onActionBody, '(?m)^[ \t]*Case[ \t]+((?:ID_\w+[ \t]*,[ \t]*)*ID_\w+)[ \t]*:[ \t]*(.*?)[ \t]*\r?$')) {
    $names = [regex]::Matches($m.Groups[1].Value, 'ID_\w+') | ForEach-Object { $_.Value }
    $target = [regex]::Match($m.Groups[2].Value, '(?i)\bAttachLink[A-Za-z0-9]*_[A-Za-z0-9_]+').Value
    # LabelFor / SupertipFor 里的同名 Case 目标是字符串，不能把 OnAction 的分发目标覆盖成空
    if ($target -ne '') { foreach ($n in $names) { $disp[$n] = $target } }
}
$constOf = @{}
foreach ($m in [regex]::Matches($rb, '(?m)^[ \t]*Private Const (ID_\w+) As String = "([^"]+)"')) { $constOf[$m.Groups[2].Value] = $m.Groups[1].Value }
Check ($constOf.Count -eq 16) "ID 常量恰好 16 个（11 个静态按钮 + 拾取开关 / 打开 / 插入 / 两行预览，实际 $($constOf.Count)）"
foreach ($row in $expect) {
    $f = $row -split '\|'
    $cn = $constOf[$f[2]]
    Check ($null -ne $cn) "控件 $($f[2]) 有对应的 ID 常量"
    if ($cn) { Check ($disp[$cn] -eq $f[8]) "控件 $($f[2]) → $($f[8])（实际 $($disp[$cn])）" }
    Check ($bs.Contains("Public Sub $($f[8])()")) "入口过程存在：Public Sub $($f[8])()"
}
# 拾取相关的两个按钮分发到 AttachLinkCellRef.bas；开关走 OnToggle
Check ($disp['ID_CELLREF_OPEN'] -eq 'AttachLinkCellRef_OpenSource') "打开源工作簿 → AttachLinkCellRef_OpenSource（实际 $($disp['ID_CELLREF_OPEN'])）"
Check ($disp['ID_CELLREF_INSERT'] -eq 'AttachLinkCellRef_Insert') "插入引用 → AttachLinkCellRef_Insert（实际 $($disp['ID_CELLREF_INSERT'])）"
Check ($cellref.Contains('Public Function AttachLinkCellRef_OpenSource() As Boolean')) '入口过程存在：AttachLinkCellRef_OpenSource'
Check ($cellref.Contains('Public Sub AttachLinkCellRef_Insert()')) '入口过程存在：AttachLinkCellRef_Insert'
$toggleBody = Get-ProcBody $rb 'AttachLinkRibbon_OnToggle'
Check ($null -ne $toggleBody -and $toggleBody -match 'AttachLinkCellRef_StartPick' -and $toggleBody -match 'AttachLinkCellRef_Cancel') '拾取开关按下 / 抬起分别开始与结束拾取'
Check ($disp.Count -eq 13) "OnAction 分发表恰好 13 项（11 个静态 + 打开 / 插入，实际 $($disp.Count)）"
$legacy = @('AttachLink_Insert', 'AttachLink_InsertFolder', 'AttachLink_InsertCrossRef', 'AttachLink_ArchiveMigrate', 'AttachLink_BuildIndex', 'AttachLink_Repair', 'AttachLink_UpdateVersion', 'AttachLink_RenameLink', 'AttachLink_DeleteAttachment')
foreach ($p in $legacy) { Check ($disp.Values -contains $p) "1.7.0 右键菜单的入口在功能区有按钮：$p" }
$onActionBody = Get-ProcBody $rb 'AttachLinkRibbon_OnAction'
Check ($onActionBody -match 'ID_CHECK_UPDATE:\s+AttachLink_CheckUpdate') '检查更新不经 GuardEditable（与底稿无关，没有工作簿也能用）'
$enFor = Get-ProcBody $rb 'EnabledFor'
Check ((Get-ProcBody $rb 'AttachLinkRibbon_GetEnabled') -match 'EnabledFor\(CStr\(control\.Id\)\)') 'GetEnabled 按控件 id 取值'
Check ($enFor -match 'ID_CHECK_UPDATE' -and $enFor -match 'IsEditable\(ActiveWorkbook\)') '检查更新按钮不随工作簿置灰'
Check ($onActionBody -match 'MsgBox "执行功能区命令时出错："') '执行出错时用对话框报告，不把异常抛回 Excel'

# Excel：在位标记；WPS 表格：右键菜单
Check ((Get-Const $bs 'MENU_TAG') -eq 'AttachLinkCtx') 'MENU_TAG 仍是 AttachLinkCtx（看门狗只认这个 Tag）'
$regMenu = Get-ProcBody $bs 'RegisterMenu'
Check ($regMenu -match 'If IsWpsHost\(\) Then' -and $regMenu -match 'RegisterContextMenu adding' -and $regMenu -match 'RegisterBeacon adding') 'RegisterMenu 按宿主分发：WPS 表格注册右键菜单，Excel 只注册在位标记'
$beacon = Get-ProcBody $bs 'RegisterBeacon'
Check ($beacon -match 'Controls\.Add\(1, , , 1, True\)') '在位标记是临时控件（Temporary = True，不进命令栏缓存）'
Check ($beacon -match '\.Tag = MENU_TAG') '在位标记带 Tag'
Check ($beacon -match '\.Visible = False' -and $beacon -match 'If beacon\.Visible Then beacon\.Delete') '在位标记不可见；没藏住就删除'
Check ($beacon -notmatch '\.Caption|\.OnAction') '在位标记没有标题、没有动作（用户点不到）'
$ensure = Get-ProcBody $bs 'AttachLink_EnsureMenu'
Check ($ensure -match 'If Not IsWpsHost\(\) Then Exit Sub') 'AttachLink_EnsureMenu 在 Excel 下直接返回（不再补右键菜单）'
Check ($twText -match 'Sub app_SheetBeforeRightClick' -and $twText -match 'AttachLink_EnsureMenu') 'ThisWorkbook 的右键事件仍挂着（WPS 表格下自愈用）'
$initBody = Get-ProcBody $bs 'AttachLink_Initialize'
Check ($initBody -match 'RegisterMenu True') 'AttachLink_Initialize 同步注册在位标记（看门狗调完初始化立刻查 Tag；隐藏实例不加载功能区）'
$closeBody = Get-ProcBody $bs 'Auto_Close'
Check ($closeBody -match 'RegisterMenu False') 'Auto_Close 注销在位标记'
$ctx = Get-ProcBody $bs 'RegisterContextMenu'
$menu = [ordered]@{
    '插入附件链接（可多选）' = 'AttachLink_Insert'; '插入文件夹引用' = 'AttachLink_InsertFolder'; '插入底稿引用' = 'AttachLink_InsertCrossRef'
    '归档迁移（批量）' = 'AttachLink_ArchiveMigrate'; '附件清单 / 体检' = 'AttachLink_BuildIndex'; '附件断链修复' = 'AttachLink_Repair'
    '附件版本更新' = 'AttachLink_UpdateVersion'; '重命名链接显示名' = 'AttachLink_RenameLink'; '附件删除（删链接+文件）' = 'AttachLink_DeleteAttachment'
}
foreach ($cap in $menu.Keys) {
    Check ($ctx.Contains('.Caption = "' + $cap + '"') -and $ctx.Contains('.OnAction = "' + $menu[$cap] + '"')) "WPS 右键菜单保留 1.7.0 的入口：$cap → $($menu[$cap])"
}
Check ($ctx.Contains('.Caption = "附件管理"') -and $ctx.Contains('Controls.Add(10')) 'WPS 右键菜单保留「附件管理」子菜单'

# 快捷键、版本、检查更新
Check ((Get-Const $bs 'HOTKEY_INSERT') -eq '^+k') 'HOTKEY_INSERT = ^+k（Ctrl+Shift+K 归插入附件链接）'
Check ((Get-Const $bs 'HOTKEY_INDEX') -eq '') 'HOTKEY_INDEX 为空（清单体检不再占快捷键；键盘路径 Alt → K → I）'
Check ($initBody -match 'If Len\(HOTKEY_INDEX\) > 0 Then') '初始化对空快捷键是跳过而不是报错'
Check ((Get-Const $bs 'ATTACHLINK_VERSION') -match '^\d+\.\d+\.\d+$') "版本号是纯数字三段式（安装器按它比较新旧）：$(Get-Const $bs 'ATTACHLINK_VERSION')"
Check ((Get-Const $bs 'ATTACHLINK_VERSION') -eq '1.7.3') 'ATTACHLINK_VERSION = 1.7.3'
Check ((Get-Const $bs 'UPDATE_RIBBON_ARG') -eq '/ribbon-check-update') '安装器参数 = /ribbon-check-update'
Check ((Get-Const $bs 'UPDATE_INSTALLER_RELATIVE') -eq 'Programs\AttachLink\AttachLinkSetup.exe') '安装器副本相对路径 = Programs\AttachLink\AttachLinkSetup.exe'
Check ((Get-Const $bs 'UPDATE_RELEASES_URL') -eq 'https://github.com/jasonisbrave/attachlink/releases') '发布页网址 = https://github.com/jasonisbrave/attachlink/releases'
$upd = Get-ProcBody $bs 'AttachLink_CheckUpdateCore'
Check ($upd -match 'RunDetached\(AttachLink_UpdateCommand\(installerPath\), 1\)') '检查更新用 WScript.Shell.Run 直接建进程启动安装器副本（样式 1，不等它结束，不阻塞 Excel）'
Check ($upd -match 'OpenUrl\(UPDATE_RELEASES_URL\)') '副本不在时交给 OpenUrl 打开发布页'
Check ($upd -match 'ElseIf AttachLink_IsExcelElevated\(\) Then' -and $upd -match 'AttachLink_ElevatedWebNotice') '副本不在且 Excel 以管理员身份运行时不直接开浏览器（ council D 2026-12-08）：先提权判断、改走对话框给出发布页地址'
Check ($upd -match '(?s)ElseIf AttachLink_IsExcelElevated\(\) Then.*?Else\s*\r?\n\s*started = OpenUrl\(UPDATE_RELEASES_URL\)') '提权分支排在普通分支之前（非提权的 Excel 才走 OpenUrl，行为不变）'
$elevBody = Get-ProcBody $bs 'AttachLink_ElevatedWebNotice'
$elevAskIdx = $elevBody.IndexOf('要把这个地址放进剪贴板吗')
$elevCopyIdx = $elevBody.IndexOf('AttachLink_CopyToClipboard(UPDATE_RELEASES_URL)')
Check ($elevBody -match '以管理员身份运行' -and $elevBody -match 'MsgBox' -and $elevAskIdx -ge 0) 'D-1 提权且无副本：对话框给出发布页地址并问是否放进剪贴板'
Check ($elevAskIdx -ge 0 -and $elevCopyIdx -gt $elevAskIdx) 'D-1 先问后写：提问发生在 AttachLink_CopyToClipboard 之前（GLM-R3 2026-12-09）'
Check ($elevBody.Contains('vbYesNo + vbQuestion') -and $elevBody -match '替换剪贴板里现有的内容' -and $elevBody -match 'If ans <> vbYes Then Exit Sub') 'D-1 提问写明「会用上面的地址替换剪贴板里现有的内容」，答「否」直接退出、不碰剪贴板'
Check ($elevBody -match '发布页地址已放进剪贴板' -and $elevBody -match '没能放进去，请手动复制上面的地址') 'D-1 答「是」后只报结果：写得进去 / 写不进去两句如实分述'
Check ($elevBody -notmatch 'OpenUrl|RunDetached|WScript|Shell') 'D-1 提权且无副本：不启动任何外部程序（只弹框 + 剪贴板）'
Check ($upd -match '(?s)If useInstaller Then\s*\r?\n\s*started = RunDetached' -and $upd -match 'UpdateStatusShow UPDATE_MSG_LAUNCH') 'D-2 非提权且有副本：行为不变（RunDetached 启动安装器副本 + 状态栏提示）'
Check ($upd -match '(?s)Else\s*\r?\n\s*started = OpenUrl\(UPDATE_RELEASES_URL\)') 'D-3 非提权且无副本：照常交给 OpenUrl 打开浏览器（计划断言见运行期 plan 用例）'
$elevFn = Get-ProcBody $bs 'AttachLink_IsExcelElevated'
Check ($null -ne $elevFn -and $elevFn -match 'AttachLink_IsUserAnAdmin') '提权判断用 IsUserAnAdmin（查不出时按非提权处理，不拦住正常路径）'
$clipBody = Get-ProcBody $bs 'AttachLink_CopyToClipboard'
Check ($null -ne $clipBody -and $clipBody -match 'ClipSet\(13' -and $clipBody -match 'GMEM|GAlloc' -and $clipBody -notmatch "GlobalFree[^']*成功") '剪贴板写入走 CF_UNICODETEXT（13）；成功后内存归剪贴板、不再释放'
$openBody = Get-ProcBody $bs 'OpenUrl'
Check ($null -ne $openBody) '源码里有 OpenUrl（打开发布页的那一步）'
Check ($openBody -match 'rundll32\.exe url\.dll,FileProtocolHandler " & Quote\(url\), 1\)') '打开网页主路 rundll32 url.dll,FileProtocolHandler，窗口样式 1（浏览器还没开着时不会以隐藏方式启动；rundll32 自己没有窗口）'
Check ($openBody -match 'cmd\.exe /c start """" " & Quote\(url\), 0\)') '退路 cmd start，窗口样式 0（只在 rundll32 没能启动时才走）'
Check ($bs -match "(?ms)^' 窗口样式：rundll32 这一步用 1.*?^Private Function OpenUrl\(" -and $bs -match '浏览器还没开着的时候若用 0' -and $bs -match 'cmd start 退路自己会闪黑框，保持 0') '源码里紧挨着 OpenUrl 的注释写明窗口样式取 1 / 0 的原因（与 2.0 线同步）'
$runBody = Get-ProcBody $bs 'RunDetached'
Check ($null -ne $runBody -and $runBody -match 'CreateObject\("WScript\.Shell"\)' -and $runBody -match 'sh\.Run\(cmd, style, False\)') 'RunDetached：WScript.Shell.Run，不等待进程结束'
Check ($bs -notmatch 'Shell\.Application|ShellExecute') '启动不再经过 ShellExecute（不走双击运行那一路，与 2.0 线同一写法）'
$entryBody = Get-ProcBody $bs 'AttachLink_CheckUpdate'
Check ($entryBody -match 'MsgBox' -and $entryBody -match 'Left\$\(res, 3\) = "失败："') '没启动成功时弹对话框说明原因和发布页地址（状态栏那句话几秒就没了）'
        Check ($upd -notmatch 'FollowHyperlink|\.Hyperlinks') '检查更新不走 Excel 的超链接机制'
        Check ($upd -match 'UpdateStatusShow') '检查更新在状态栏给出提示'
        Check ($upd -match 'AttachLink_UpdateInstallerPresent\(installerPath\)') '检查更新先判断安装器副本在不在'

        '=== 1b. 清除链接（council E 2026-12-08）：确认框 + 整表保护前置 + 逐格隔离 ==='
        $clrBody = Get-ProcBody $bs 'AttachLink_ClearSelection'
        Check ($clrBody -match 'vbYesNo' -and $clrBody -match '只去掉链接的下划线与链接颜色' -and $clrBody -match '是否继续') '清除链接先弹确认框，写明格式影响（只去掉下划线与链接颜色、字体颜色恢复为自动；只删链接、不动文件）'
        Check ($clrBody -match 'ProtectContents' -and $clrBody -match '请先撤销工作表保护') 'E-2 整表受保护时直接提示「请先撤销工作表保护」，不进入半完成'
        Check ($clrBody.IndexOf('ProtectContents') -ge 0 -and $clrBody.IndexOf('ProtectContents') -lt $clrBody.IndexOf('CountCellLinks')) 'E-2 保护检查排在计数 / 清除之前'
        Check ($clrBody -match 'failCnt' -and $clrBody -match 'ClearLinksInRange') '清除链接逐格隔离：经 ClearLinksInRange 逐格调用，单格失败计入 failCnt、不中断整批'
        $clrRange = Get-ProcBody $bs 'ClearLinksInRange'
        Check ($null -ne $clrRange -and $clrRange -match 'ClearCellLinks\(c, failCnt\)') 'ClearLinksInRange 逐格调用 ClearCellLinks（失败计数传出）'
        Check ($clrBody -match 'SelectedSheets' -and $clrBody -match 'sh\.Range\(addr\)') '成组工作表的选区也照顾到：按同一地址处理每张被选中的表（混合选区含受保护表）'
        Check ($clrBody -match '未能清除（工作表受保护等）') '清除链接结束时汇总「已清除 N 个，M 个未能清除（工作表受保护等）」'
        $clrFn = Get-ProcBody $bs 'ClearCellLinks'
        Check ($null -ne $clrFn -and $clrFn -match 'ByRef failOut As Long' -and $clrFn -match 'On Error Resume Next' -and $clrFn -match 'Err\.Clear' -and $clrFn -match 'failOut = failOut \+ 1') 'ClearCellLinks 单格内消化 Delete 错误（On Error Resume Next + 计数），不往调用方抛'

        '=== 1d 补. 外部函数声明（2026-12-08 真机回归 R3 发现）==='
        # VBA 函数名与导出名不同的 Declare 必须写 Alias：不写时 VBA 按函数名找导出、找不到（错误 453）；
        # 调用处有 On Error Resume Next 就把错误吞成「没提权」——在非提权的测试实例里两种写法结果一样，只能静态拦
        $decls = [regex]::Matches($bs, '(?m)^[ \t]*(?:Public |Private )?Declare(?: PtrSafe)? Function (\w+) Lib "([^"]+)"(?: Alias "([^"]+)")?[ \t]*\(')
        Check ($decls.Count -ge 20) "读得到 src\AttachLink.bas 的 Declare 语句（$($decls.Count) 条）"
        $missingAlias = @($decls | Where-Object { $_.Groups[1].Value -like 'AttachLink_*' -and $_.Groups[3].Value -eq '' } | ForEach-Object { $_.Groups[1].Value })
        Check ($missingAlias.Count -eq 0) "带 AttachLink_ 前缀的 Declare 都写了 Alias（缺：$($missingAlias -join ', ')）"
        Check (([regex]::Matches($bs, 'AttachLink_IsUserAnAdmin Lib "shell32" Alias "IsUserAnAdmin" \(\) As Long')).Count -eq 2) 'IsUserAnAdmin：Win64 与 32 位两个分支都经 Alias 绑到 shell32 的导出'

'=== 2. 运行期（隐藏 Excel）==='
$hiddenOk = $true
if (-not (Test-Path -LiteralPath $xlam)) {
    Check $false "产物不存在：$xlam（先运行 build\build.ps1）"
    $hiddenOk = $false
}
if ($hiddenOk) {
    . (Join-Path $PSScriptRoot '..\build\inject-ribbon.ps1')
    $xlam = Join-Path $repo 'dist\AttachLink.xlam'   # 点源后重新赋值（它的 param 会覆盖同名变量）
    $info = Get-AttachLinkRibbonInfo -Xlam $xlam
    Check ($info.HasPart -and $info.HasRelationship) '产物里带有功能区部件和包关系'
    Check (-not $info.OverridePresent) '产物没有给 customUI 登记 Override'
    Check ($info.RelationshipCount -eq 1) "功能区的包关系恰好 1 条（实际 $($info.RelationshipCount)）"
    Check ($info.Namespace -eq 'http://schemas.microsoft.com/office/2006/01/customui') '命名空间 = 2006/01/customui'
    Check ($info.Xml -match 'AttachLink\.Group\.Update' -and $info.Xml -match 'AttachLink\.CheckUpdate') '产物里的标记是 1.7.1 的（含「更新」组和检查更新）'

    $work = Join-Path $env:TEMP 'opencode\ribbontest17'
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
    [void](New-Item -ItemType Directory -Path $work -Force)
    $copyName = 'AttachLinkR17t.xlam'
    $copy = Join-Path $work $copyName
    Copy-Item -LiteralPath $xlam -Destination $copy
    $q = "'" + $copyName + "'!"
    $xl = $null; $excelPid = [uint32]0; $guardPid = 0
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        [void][Rw]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$excelPid)
        $guardPid = (Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -WindowStyle Hidden -Command `"Start-Sleep -Seconds 240; if (Get-Process -Id $excelPid -ErrorAction SilentlyContinue) { Stop-Process -Id $excelPid -Force }`"").Id
        $opened = $xl.Workbooks.Open($copy)
        Release-Com $opened

        '--- 2a. 自检与回调 ---'
        Check (([string]$xl.Run($q + 'AttachLink_GetVersion')) -eq '1.7.3') "产物自报版本 1.7.3（Excel pid $excelPid）"
        Check ($xl.Run($q + 'AttachLink_SelfTest') -eq $true) 'AttachLink_SelfTest = True'
        Check ($xl.Run($q + 'AttachLinkRibbon_SelfTest') -eq $true) 'AttachLinkRibbon_SelfTest = True'
        $ids = @($expect | ForEach-Object { ($_ -split '\|')[2] }) + @($dyn | ForEach-Object { ($_ -split '\|')[2] }) + $labelIds
        $idsOk = 0
        foreach ($id in $ids) {
            $r = [string]$xl.Run($q + 'AttachLinkRibbon_TestCallback', 'AttachLinkRibbon_HasControl', $id)
            if ($r -eq "OK AttachLinkRibbon_HasControl => True") { $idsOk++ } else { Check $false "TestCallback HasControl 返回异常：$id → $r" }
        }
        Check ($idsOk -eq $ids.Count) "分发表认识全部 $($ids.Count) 个控件 id"
        Check (([string]$xl.Run($q + 'AttachLinkRibbon_TestCallback', 'AttachLinkRibbon_HasControl', 'AttachLink.Nope')) -eq 'OK AttachLinkRibbon_HasControl => False') '反向对照：不存在的控件 id 返回 False'
        $neg = ''
        try { $neg = [string]$xl.Run($q + 'AttachLinkRibbon_TestCallback', 'NoSuchCallback') } catch { $neg = 'THREW ' + $_.Exception.Message }
        Check ($neg -eq 'ERR NoSuchCallback 5 未知回调：NoSuchCallback') "反向对照：未知的回调名返回 ERR 而不是 OK（$neg）"
        Check (([string]$xl.Run($q + 'AttachLinkRibbon_TestCallback', 'AttachLinkRibbon_Loaded')) -eq 'OK AttachLinkRibbon_Loaded => False') '隐藏实例里功能区不加载（rib 为空）——在位标记因此不能依赖 onLoad'

        '--- 2b. 可用性矩阵（没有工作簿）---'
        foreach ($row in $expect) {
            $f = $row -split '\|'
            $r = [string]$xl.Run($q + 'AttachLinkRibbon_TestCallback', 'AttachLinkRibbon_GetEnabled', $f[2])
            if ($f[8] -eq 'AttachLink_CheckUpdate') { Check ($r -eq 'OK AttachLinkRibbon_GetEnabled => True') "没有工作簿时「$($f[4])」仍可用" }
            else { Check ($r -eq 'OK AttachLinkRibbon_GetEnabled => False') "没有工作簿时「$($f[4])」置灰" }
        }

        '--- 2c. 在位标记 ---'
        $cellBar = $xl.CommandBars.Item('Cell')
        function Get-TagControls {
            $res = New-Object System.Collections.ArrayList
            for ($i = 1; $i -le $cellBar.Controls.Count; $i++) {
                $c = $cellBar.Controls.Item($i)
                if ([string]$c.Tag -eq 'AttachLinkCtx') { [void]$res.Add($c) } else { Release-Com $c }
            }
            return ,$res
        }
        function Count-ActionControls {
            $n = 0
            for ($i = 1; $i -le $cellBar.Controls.Count; $i++) {
                $c = $cellBar.Controls.Item($i)
                if ([string]$c.OnAction -like 'AttachLink_*') { $n++ }
                Release-Com $c
            }
            return $n
        }
        Check (([string]$xl.Run($q + 'AttachLink_BeaconState')) -eq '0|0|0') '初始化前：没有在位标记'
        [void]$xl.Run($q + 'AttachLink_Initialize')
        Check (([string]$xl.Run($q + 'AttachLink_BeaconState')) -eq '1|0|0') '初始化后：在位标记「1|0|0」（一个带 Tag、不可见、没有标题）'
        [void]$xl.Run($q + 'AttachLink_Initialize')
        Check (([string]$xl.Run($q + 'AttachLink_BeaconState')) -eq '1|0|0') '重复初始化不叠加'
        $tags = Get-TagControls
        $vis = 0; $cap = 0; $act = 0
        foreach ($c in $tags) { if ($c.Visible) { $vis++ }; if ([string]$c.Caption -ne '') { $cap++ }; if ([string]$c.OnAction -ne '') { $act++ } ; Release-Com $c }
        Check ($tags.Count -eq 1 -and $vis -eq 0 -and $cap -eq 0 -and $act -eq 0) "对象模型复核：带 Tag 的控件 $($tags.Count) 个，可见 $vis 个，带标题 $cap 个，带动作 $act 个"
        Check ((Count-ActionControls) -eq 0) '单元格命令栏上没有任何 AttachLink 的菜单项（1.7.0 的可见右键菜单已迁走）'
        foreach ($c in (Get-TagControls)) { $c.Delete(); Release-Com $c }
        Check (([string]$xl.Run($q + 'AttachLink_BeaconState')) -eq '0|0|0') '外部删除后：在位标记消失'
        [void]$xl.Run($q + 'AttachLink_Initialize')
        Check (([string]$xl.Run($q + 'AttachLink_BeaconState')) -eq '1|0|0') '再次初始化：在位标记重建'

        '--- 2d. 检查更新 ---'
        $installer = [string]$xl.Run($q + 'AttachLink_UpdateInstallerPath')
        Check ($installer -ieq (Join-Path $env:LOCALAPPDATA 'Programs\AttachLink\AttachLinkSetup.exe')) "安装器副本路径 = $installer"
        $missing = Join-Path $work 'nope\AttachLinkSetup.exe'
        Check ($xl.Run($q + 'AttachLink_UpdateInstallerPresent', $missing) -eq $false) '副本不在 → False'
        Check ($xl.Run($q + 'AttachLink_UpdateInstallerPresent', '') -eq $false) '空路径 → False'
        $cmd = [string]$xl.Run($q + 'AttachLink_UpdateCommand', $missing)
        Check ($cmd -eq ('"' + $missing + '" /ribbon-check-update')) "参数拼装 = $cmd"
        $planMissing = [string]$xl.Run($q + 'AttachLink_CheckUpdateCore', $missing, 'plan')
        Check ($planMissing -eq '发布页：https://github.com/jasonisbrave/attachlink/releases') "副本不在时走发布页（只验计划，不真的打开浏览器）：$planMissing"
        $realPresent = $xl.Run($q + 'AttachLink_UpdateInstallerPresent', $installer)
        $planReal = [string]$xl.Run($q + 'AttachLink_CheckUpdateCore', $installer, 'plan')
        "info: 本机安装器副本" + $(if ($realPresent) { '存在' } else { '不存在' }) + "；真实路径的计划 = $planReal"
        if ($realPresent) { Check ($planReal -eq ('启动器：' + $xl.Run($q + 'AttachLink_UpdateCommand', $installer))) '副本在时计划是启动安装器' }
        else { Check ($planReal -eq '发布页：https://github.com/jasonisbrave/attachlink/releases') '副本不在时计划是发布页' }

        # 假安装器：一个批处理文件（WScript.Shell.Run 能直接启动），只把收到的第一个参数写进日志。
        # 目录名故意带空格：真实副本在用户目录下，路径可能含空格，这里顺带核对加引号的命令行能启动
        $fakeDir = Join-Path $work 'fake dir'
        [void](New-Item -ItemType Directory -Path $fakeDir -Force)
        $fakeLog = Join-Path $fakeDir 'launch.log'
        $fakeExe = Join-Path $fakeDir 'AttachLinkSetup.cmd'
        $cmdText = "@echo off`r`n> `"%~dp0launch.log`" echo args=[%1]`r`n"
        [IO.File]::WriteAllText($fakeExe, $cmdText, (New-Object Text.ASCIIEncoding))
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $runFake = [string]$xl.Run($q + 'AttachLink_CheckUpdateCore', $fakeExe, 'run')
        $sw.Stop()
        $gotArgs = ''
        for ($i = 0; $i -lt 40 -and $gotArgs -eq ''; $i++) { if (Test-Path -LiteralPath $fakeLog) { $gotArgs = ([IO.File]::ReadAllText($fakeLog)).Trim() }; if ($gotArgs -eq '') { Start-Sleep -Milliseconds 250 } }
        Check ($runFake -like '启动器：*') "启动分支返回：$runFake"
        Check ($sw.ElapsedMilliseconds -lt 3000) "调用立刻返回，不等安装器结束（用时 $($sw.ElapsedMilliseconds) ms）"
        Check ($gotArgs -eq 'args=[/ribbon-check-update]') "安装器以参数 /ribbon-check-update 被异步启动（假安装器收到：$gotArgs）"
        $barLaunch = [string]$xl.Run($q + 'AttachLink_UpdateCommand', $fakeExe)
        Check ($barLaunch -eq ('"' + $fakeExe + '" /ribbon-check-update')) '假安装器路径下的命令行拼装正确'
        $status = [string]$xl.StatusBar
        Check ($status -eq '正在检查更新：结果稍后在安装器窗口里显示，期间可以继续使用 Excel') "状态栏提示（启动分支）：$status"
        [void]$xl.Run($q + 'AttachLink_UpdateStatusClear')
        Check ([string]$xl.StatusBar -ne '正在检查更新：结果稍后在安装器窗口里显示，期间可以继续使用 Excel') '提示清除后状态栏不再显示这句话'
        $xl.StatusBar = '测试原有文字'
        [void]$xl.Run($q + 'AttachLink_UpdateStatusTest')
        Check ([string]$xl.StatusBar -eq 'AttachLink 状态栏计时测试') '状态栏能显示提示文字'
        [void]$xl.Run($q + 'AttachLink_UpdateStatusClear')
        Check ([string]$xl.StatusBar -eq '测试原有文字') '提示清除后恢复原先的状态栏文字'
        $xl.StatusBar = $false

        # 2d-1. 提权发布页提示：先问是否放进剪贴板（GLM-R3 2026-12-09）。代答模式不弹框、
        # 不碰真实剪贴板（用户可能正用着），只按代答推进并计数。
        # 包 try/finally：中途异常时也要把代答复位成 0（真弹框），否则同一实例里后续调用会带着非 0 代答
        $xl.StatusBar = '提权提示前的状态栏'
        try {
            [void]$xl.Run($q + 'AttachLink_TestSetElevatedAnswer', 7)   # vbNo
            [void]$xl.Run($q + 'AttachLink_TestElevatedNotice')
            Check ($xl.Run($q + 'AttachLink_TestElevatedClipWrites') -eq 0) '代答「否」：不写剪贴板，计数 0'
            Check ([string]$xl.StatusBar -eq '提权提示前的状态栏') '代答「否」：状态栏提示照旧（没有别的框）'
            [void]$xl.Run($q + 'AttachLink_TestSetElevatedAnswer', 6)   # vbYes
            [void]$xl.Run($q + 'AttachLink_TestElevatedNotice')
            Check ($xl.Run($q + 'AttachLink_TestElevatedClipWrites') -eq 1) '代答「是」：写剪贴板一次（只计数，不动真实剪贴板）'
            Check ([string]$xl.StatusBar -eq '提权提示前的状态栏') '代答「是」：状态栏提示照旧'
        } finally {
            try { [void]$xl.Run($q + 'AttachLink_TestSetElevatedAnswer', 0) } catch {}   # 复位为真弹框
        }
        Check ($xl.Run($q + 'AttachLink_TestElevatedClipWrites') -eq 0) '复位为真弹框后计数清零'
        $xl.StatusBar = $false

        '--- 2e. 卸载 ---'
        [void]$xl.Run($q + 'AttachLink_UpdateStatusTest')
        [void]$xl.Run($q + 'Auto_Close')
        Check (([string]$xl.Run($q + 'AttachLink_BeaconState')) -eq '0|0|0') 'Auto_Close 后在位标记清空'
    } catch {
        Check $false ('运行期测试抛出异常：' + $_.Exception.Message.Split("`n")[0])
    } finally {
        if ($null -ne $xl) {
            try { $xl.DisplayAlerts = $false; $xl.Quit() } catch {}
            Release-Com $xl
        }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        if ($excelPid -ne 0) {
            $t0 = Get-Date
            while (((Get-Date) - $t0).TotalSeconds -lt 10 -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 300 }
            if (Get-Process -Id $excelPid -ErrorAction SilentlyContinue) { Stop-Process -Id $excelPid -Force; "info: 自己的实例 $excelPid 没有自己退出，已结束" }
        }
        if ($guardPid -ne 0 -and (Get-Process -Id $guardPid -ErrorAction SilentlyContinue)) { Stop-Process -Id $guardPid -Force }
    }
}

# ---------------------------------------------------------------------
# 可见实例：功能区只在可见实例里加载。窗口压到屏幕下半部、不激活；
# 每次点击后由看护子进程记录并关闭对话框（只用关闭消息或「取消 / 否」）
# ---------------------------------------------------------------------
function Invoke-VisibleStage {
    '=== 3. 可见实例：功能区真实加载、逐个按钮点击、截图 ==='
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System; using System.Drawing; using System.Drawing.Imaging; using System.Runtime.InteropServices;
public static class Rw2 {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
    public static string Shot(IntPtr h, string path) {
        RECT r; GetWindowRect(h, out r); int w = r.R - r.L, ht = r.B - r.T;
        if (w <= 0 || ht <= 0) { return "empty rect"; }
        using (Bitmap b = new Bitmap(w, ht, PixelFormat.Format32bppArgb)) {
            using (Graphics g = Graphics.FromImage(b)) { IntPtr hdc = g.GetHdc(); PrintWindow(h, hdc, 2); g.ReleaseHdc(hdc); }
            b.Save(path, ImageFormat.Png);
        }
        return w + "x" + ht;
    }
    public static string Crop(string src, string dst, int x, int y, int w, int h) {
        using (Bitmap b = new Bitmap(src)) {
            if (x + w > b.Width) { w = b.Width - x; }
            if (y + h > b.Height) { h = b.Height - y; }
            using (Bitmap c = b.Clone(new Rectangle(x, y, w, h), b.PixelFormat)) { c.Save(dst, ImageFormat.Png); }
        }
        return w + "x" + h;
    }
}
"@
    $A = [System.Windows.Automation.AutomationElement]
    $T = [System.Windows.Automation.TreeScope]
    $CT = [System.Windows.Automation.ControlType]
    function Find-Named([string]$name, $type) {
        $c1 = New-Object System.Windows.Automation.PropertyCondition($A::NameProperty, $name)
        $c2 = New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, $type)
        $c = New-Object System.Windows.Automation.AndCondition($c1, $c2)
        return $script:vroot.FindAll($T::Descendants, $c)
    }
    function Read-Wlog {
        $lines = @()
        for ($k = 0; $k -lt 5; $k++) {
            try { if (Test-Path -LiteralPath $script:wlog) { $lines = @(Get-Content -LiteralPath $script:wlog -Encoding UTF8) }; break } catch { Start-Sleep -Milliseconds 150 }
        }
        return $lines
    }
    function Wait-Dlg([int]$since, [int]$seconds) {
        $t0 = Get-Date
        while (((Get-Date) - $t0).TotalSeconds -lt $seconds) {
            if ((Read-Wlog).Count -gt $since) { return $true }
            Start-Sleep -Milliseconds 200
        }
        return $false
    }
    function Click-Button([string]$label, [string]$pattern) {
        $el = @(Find-Named $label $CT::Button) | Where-Object { -not $_.Current.IsOffscreen } | Select-Object -First 1
        if ($null -eq $el) { Check $false "功能区上找不到按钮「$label」"; return }
        $rc = $el.Current.BoundingRectangle
        $before = (Read-Wlog).Count
        $net = [Rw]::FindAt($script:vmain, 'NetUIHWND', [int]($rc.X + $rc.Width / 2), [int]($rc.Y + $rc.Height / 2))
        if ($net -eq [IntPtr]::Zero) { Check $false "「$label」所在位置找不到功能区窗口"; return }
        [void][Rw]::Click($net, [int]($rc.X + $rc.Width / 2), [int]($rc.Y + $rc.Height / 2))
        $got = Wait-Dlg $before 10
        # 一次点击可能连着出两个框（首次使用的「附件」文件夹提示 → 选择框），等对话框都关掉、看护日志不再增长再判定
        $t1 = Get-Date; $quiet = 0
        while (((Get-Date) - $t1).TotalSeconds -lt 20) {
            Start-Sleep -Milliseconds 400
            $open = @([Rw]::Tops($script:vpid) | Where-Object { $c = [Rw]::Cls($_); $c -eq '#32770' -or $c -eq 'NUIDialog' -or $c -like 'bosa_sdm*' })
            if ($open.Count -eq 0) { $quiet++ } else { $quiet = 0 }
            foreach ($h in $open) { [void][Rw]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) }
            if ($got -and $quiet -ge 6) { break }
        }
        $lines = @((Read-Wlog) | Select-Object -Skip $before)
        $dlg = @($lines | Where-Object { $_ -match ' DLG ' })
        if (-not $got -or $dlg.Count -eq 0) { Check $false "点击「$label」后 10 秒内没有记录到对话框（$pattern）"; return }
        foreach ($d in $dlg) { $script:dlgLines += ($label + ' → ' + ($d -replace '^\S+ DLG ', '')) }
        $hit = @($dlg | Where-Object { $_ -match $pattern })
        $still = @($lines | Where-Object { $_ -match 'STILL-OPEN' }).Count -gt 0
        Check ($hit.Count -gt 0) ("点击「$label」→ 共 $($dlg.Count) 个对话框，最后一个：" + ($dlg[$dlg.Count - 1] -replace '^\S+ DLG ', '') + "　期望 /" + $pattern + '/')
        if ($still) { Check $false "「$label」弹出的框没被关掉（见看护日志）" }
        # 等框真正消失再继续（框还在时不能向 Excel 发对象模型调用）
        $t1 = Get-Date
        while (((Get-Date) - $t1).TotalSeconds -lt 8) {
            $open = @([Rw]::Tops($script:vpid) | Where-Object { $c = [Rw]::Cls($_); $c -eq '#32770' -or $c -eq 'NUIDialog' -or $c -like 'bosa_sdm*' })
            if ($open.Count -eq 0) { break }
            foreach ($h in $open) { [void][Rw]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) }
            Start-Sleep -Milliseconds 400
        }
    }
    function Sel-B2 {
        try { $script:ws.Activate(); $script:ws.Range('B2').Select() | Out-Null } catch { Check $false "选中测试单元格 B2 失败：$($_.Exception.Message.Trim())" }
    }

    $vwork = Join-Path $env:TEMP 'opencode\ribbontest17v'
    if (Test-Path -LiteralPath $vwork) { Remove-Item -LiteralPath $vwork -Recurse -Force }
    [void](New-Item -ItemType Directory -Path (Join-Path $vwork 'fixture') -Force)
    if ($ShotDir -ne '') { [void](New-Item -ItemType Directory -Path $ShotDir -Force); $ShotDir = (Resolve-Path -LiteralPath $ShotDir).Path }
    $vname = 'AttachLinkR17v.xlam'
    $vcopy = Join-Path $vwork $vname
    Copy-Item -LiteralPath $xlam -Destination $vcopy
    $vq = "'" + $vname + "'!"
    $script:wlog = Join-Path $vwork 'watch.log'
    $stopFile = Join-Path $vwork 'watch.stop'
    $bookName = [string]([char]0x5E95 + [char]0x7A3F) + '.xlsx'   # 底稿.xlsx
    $bookPath = Join-Path $vwork ('fixture\' + $bookName)
    $attachName = [string]([char]0x9644 + [char]0x4EF6)          # 附件
    $xl = $null; $wb = $null; $script:vpid = [uint32]0; $guardPid = 0; $watcher = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        [void][Rw]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$script:vpid)
        $guardPid = (Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -WindowStyle Hidden -Command `"Start-Sleep -Seconds 420; if (Get-Process -Id $($script:vpid) -ErrorAction SilentlyContinue) { Stop-Process -Id $($script:vpid) -Force }`"").Id
        $o = $xl.Workbooks.Open($vcopy); Release-Com $o
        [void]$xl.Run($vq + 'AttachLink_Initialize')
        $wb = $xl.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        $script:ws = $ws; $script:dlgLines = @()
        $ws.Cells.Item(1, 1).Value2 = 'AttachLink 1.7.1 功能区测试底稿'
        $wb.SaveAs($bookPath, 51)
        # 窗口先摆到屏幕下半部再显示，尽量缩短它出现在别处的时间（锁屏会话里这些设置可能被拒，失败就算了）
        try {
            $xl.WindowState = -4143          # xlNormal
            $xl.WindowLeft = 0; $xl.WindowTop = 750; $xl.WindowWidth = 1164; $xl.WindowHeight = 750   # 单位是磅：0,1000 起 1552×1000 逻辑像素
        } catch { "info: 显示前摆放窗口被拒（$($_.Exception.Message.Trim())），改为显示后再压下去" }
        $xl.Visible = $true
        $script:vmain = [IntPtr]$xl.Hwnd
        $wb.Activate()
        $low = [Rw]::Lower($script:vmain, 0, 1000, 3104, 1000)
        "info: 可见实例 pid $($script:vpid)，窗口 $low，压到屏幕下半部（不激活）"
        Start-Sleep -Milliseconds 2500
        $script:vroot = $A::FromHandle($script:vmain)
        $fg = [Rw]::GetForegroundWindow()
        "info: 前台窗口句柄 $fg；Excel 主窗口 $($script:vmain)（不相等 = 没有抢到前台）"

        # 选中自己的选项卡：同名选项卡里，哪个下面有「清单体检」就是哪个
        $tabEls = @(Find-Named 'AttachLink' $CT::TabItem)
        Check ($tabEls.Count -ge 1) "标签行里有「AttachLink」选项卡（找到 $($tabEls.Count) 个，含已安装的 2.0 副本）"
        $mine = $null
        foreach ($te in $tabEls) {
            try { $te.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select() } catch {}
            Start-Sleep -Milliseconds 1800
            if (@(Find-Named '清单体检' $CT::Button).Count -gt 0) { $mine = $te; break }
        }
        Check ($null -ne $mine) '自己的选项卡可以选中（下面有「清单体检」按钮）'

        '--- 3a. 五个组、十一个静态按钮、全部可用 ---'
        $groups = @('链接', '引用', '附件管理', '归档清理', '更新')
        foreach ($g in $groups) {
            $ge = @(Find-Named $g $CT::Group) | Where-Object { $_.Current.BoundingRectangle.Height -gt 0 } | Select-Object -First 1
            if ($null -eq $ge) { Check $false "功能区上有组「$g」" } else {
                $gr = $ge.Current.BoundingRectangle
                "MEASURE 组「$g」：x $([math]::Round($gr.X))–$([math]::Round($gr.Right))（宽 $([math]::Round($gr.Width))，逻辑像素 $([math]::Round($gr.Width / 2))）"
                Check $true "功能区上有组「$g」"
            }
        }
        foreach ($row in $expect) {
            $f = $row -split '\|'
            $el = @(Find-Named $f[4] $CT::Button) | Where-Object { -not $_.Current.IsOffscreen } | Select-Object -First 1
            if ($null -eq $el) { Check $false "功能区上有按钮「$($f[4])」" } else {
                Check $el.Current.IsEnabled "按钮「$($f[4])」已加载且可用"
                $r1 = $el.Current.BoundingRectangle
                "MEASURE 按钮「$($f[4])」：x $([math]::Round($r1.X))–$([math]::Round($r1.Right)) 高 $([math]::Round($r1.Height))（逻辑像素）"
            }
        }
        if ($ShotDir -ne '') {
            [void][Rw]::Redraw($script:vmain)
            Start-Sleep -Milliseconds 600
            $s = [Rw2]::Shot($script:vmain, (Join-Path $ShotDir 'ribbon-visible-window.png'))
            [void][Rw2]::Crop((Join-Path $ShotDir 'ribbon-visible-window.png'), (Join-Path $ShotDir 'ribbon-visible-band.png'), 0, 0, 3104, 436)
            "info: 截图 ribbon-visible-window.png（$s）"
        }

        '--- 3b. 逐个按钮真实点击（没有附件链接的底稿）---'
        $watcher = Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Watcher -TargetPid $($script:vpid) -LogFile `"$script:wlog`" -StopFile `"$stopFile`""
        Start-Sleep -Milliseconds 1200
        Sel-B2
        Click-Button '附件链接' '选择要插入的附件'
        Sel-B2
        # 这两个入口首次使用某个「附件」文件夹时先弹核对提示（确定 / 取消）。用户点「确定」本次才不再提示；
        # 看护只会关框（= 取消本次插入），所以这里用现成的测试钩子把「已核对」记上，再点一次直达选择框
        Click-Button '文件夹引用' '已存在「附件」文件夹'
        Click-Button '底稿引用' '已存在「附件」文件夹'
        $attachDir = Join-Path $vwork ('fixture\' + $attachName)
        [void]$xl.Run($vq + 'AttachLink_FolderNoticeMark', $attachDir, 'folder')
        [void]$xl.Run($vq + 'AttachLink_FolderNoticeMark', $attachDir, 'crossref')
        Sel-B2
        Click-Button '文件夹引用' '选择要引用的文件夹'
        Sel-B2
        Click-Button '底稿引用' '第一步：选择要引用的底稿文件'
        Click-Button '归档迁移' '选择编制阶段的'
        Click-Button '断链修复' '未发现断链附件'
        Click-Button '清单体检' 'title=「AttachLink 附件清单」'
        Sel-B2
        Click-Button '版本更新' '选区内未发现附件链接'
        Sel-B2
        Click-Button '重命名' '选区内未发现附件链接'
        Sel-B2
        Click-Button '附件删除' '选区内未发现附件链接'
        Sel-B2
        Click-Button '清除链接' '选区内未发现附件链接'
        Check (Test-Path -LiteralPath (Join-Path $vwork ('fixture\' + $attachName))) '插入类入口走通后，「附件」文件夹已建出来'

        '--- 3c. 有附件链接的底稿 ---'
        [void](New-Item -ItemType File -Path (Join-Path $vwork ('fixture\' + $attachName + '\a.pdf'))) 
        [void]$ws.Hyperlinks.Add($ws.Range('B2'), ($attachName + '\a.pdf'), '', 'a')
        Sel-B2
        Click-Button '清单体检' 'title=「AttachLink 附件清单」'
        Sel-B2
        Click-Button '版本更新' '选择替换'
        Sel-B2
        Click-Button '重命名' 'title=「AttachLink 重命名链接显示名」'
        Sel-B2
        Click-Button '附件删除' 'title=「AttachLink 附件删除」 text=「附件删除确认（共 1 个链接）'
        Check (Test-Path -LiteralPath (Join-Path $vwork ('fixture\' + $attachName + '\a.pdf'))) '附件删除的确认框被取消后，附件文件还在'
        Sel-B2
        Click-Button '清除链接' '将在选区内清除 1 个附件链接'
        Check ($ws.Range('B2').Hyperlinks.Count -eq 1) '清除链接弹出确认框（council E）；看护一律关闭/点否，确认没通过时链接还在、文件也没动'

        '--- 3d. 超级提示 ---'
        # 1) 界面自动化能读到每个按钮的帮助文字：核对它与标记里的 supertip 逐字一致（提示框里显示的就是这段）
        $tipInfo = Get-AttachLinkRibbonInfo -Xlam $xlam
        [xml]$tipDoc = $tipInfo.Xml
        $nsm = New-Object System.Xml.XmlNamespaceManager($tipDoc.NameTable)
        $nsm.AddNamespace('m', 'http://schemas.microsoft.com/office/2006/01/customui')
        $helpOk = 0; $helpBad = @(); $helpProp = ''; $anyBtn = $null
        foreach ($bn in $tipDoc.SelectNodes('//m:button', $nsm)) {
            $lab = $bn.GetAttribute('label'); $sup = $bn.GetAttribute('supertip')
            $el = @(Find-Named $lab $CT::Button) | Where-Object { -not $_.Current.IsOffscreen } | Select-Object -First 1
            if ($null -eq $el) { $helpBad += $lab; continue }
            $anyBtn = $el
            $foundProp = ''
            foreach ($pp in $el.GetSupportedProperties()) {
                $v = ''
                try { $v = [string]$el.GetCurrentPropertyValue($pp) } catch {}
                if ($v -eq $sup) { $foundProp = $pp.ProgrammaticName; break }
            }
            if ($foundProp -ne '') { $helpOk++; $helpProp = $foundProp } else { $helpBad += $lab }
        }
        if ($helpOk -eq 11) { Check $true "十一个按钮的超级提示已随功能区加载（界面自动化属性 $helpProp 读到的文字与标记逐字一致，11/11）" }
        else {
            "info: 界面自动化不暴露超级提示文字（只有 $helpOk/11 个按钮能读到，属性「$helpProp」；读不到的：$($helpBad -join '、')）——超级提示以静态核对（标记文字）为准"
            if ($null -ne $anyBtn) { foreach ($pp in $anyBtn.GetSupportedProperties()) { $v = ''; try { $v = [string]$anyBtn.GetCurrentPropertyValue($pp) } catch {}; if ($v.Length -gt 90) { $v = $v.Substring(0, 90) + '…' }; "  prop: $($pp.ProgrammaticName) = $v" } }
        }
        # 2) 试着真的让提示框弹出来并截图（要把鼠标指针挪到按钮上；锁屏会话里系统可能拒绝移动指针，那就以第 1 步为准）
        $tips = 0; $newW = @()
        $tipBtn = @(Find-Named '清单体检' $CT::Button) | Where-Object { -not $_.Current.IsOffscreen } | Select-Object -First 1
        if ($null -ne $tipBtn) {
            $tr = $tipBtn.Current.BoundingRectangle
            $net = [Rw]::FindAt($script:vmain, 'NetUIHWND', [int]($tr.X + $tr.Width / 2), [int]($tr.Y + $tr.Height / 2))
            $known = @([Rw]::Tops($script:vpid) | ForEach-Object { $_.ToInt64() })
            $cur = [Rw]::Cursor()
            $moved = $false
            if ($net -ne [IntPtr]::Zero) {
                $moved = [Rw]::MoveCursor([int]($tr.X + $tr.Width / 2), [int]($tr.Y + $tr.Height / 2))
                [void][Rw]::Hover($net, [int]($tr.X + $tr.Width / 2), [int]($tr.Y + $tr.Height / 2), 8, 250)
            }
            Start-Sleep -Milliseconds 2500
            $newW = @([Rw]::Tops($script:vpid) | Where-Object { $known -notcontains $_.ToInt64() })
            foreach ($w in $newW) {
                $c = [Rw]::Cls($w); $r2 = [Rw]::Rect($w)
                "info: 悬停后出现的新窗口：类 $c 标题「$([Rw]::Txt($w))」位置 $($r2 -join ',')"
                if ($c -like '*Tool*') { $tips++ }
                if ($ShotDir -ne '') { [void][Rw2]::Shot($w, (Join-Path $ShotDir ("tip-window-" + $c.Replace(' ', '_') + "-" + $w.ToInt64() + ".png"))) }
            }
            [void][Rw]::MoveCursor($cur[0], $cur[1])
            "info: 把鼠标指针挪到「清单体检」上：移动指针返回 $moved（原位置 $($cur -join ',')，已移回）；悬停后新窗口 $($newW.Count) 个，其中提示框 $tips 个"
            if ($tips -gt 0) { Check $true "悬停「清单体检」弹出提示窗口，已截图（$tips 个）" }
            else { 'info: 提示框没能弹出（锁屏会话下鼠标悬停不生效）——超级提示的实际显示留到用户在场时目视确认，本段以第 1 步的文字核对为准' }
        }
        if ($ClickUpdate) { Sel-B2; Click-Button '检查更新' '检查|更新|AttachLink' }
        else { 'info: 未点「检查更新」（默认不点：本机没有安装器副本时会打开浏览器；要测请加 -ClickUpdate）' }

        '--- 3e. 没有工作簿时置灰 ---'
        if ($null -ne $wb) { $wb.Close($false); Release-Com $wb; $wb = $null }
        [void]$xl.Run($vq + 'AttachLinkRibbon_Refresh')
        Start-Sleep -Milliseconds 1500
        $grey = 0; $live = 0; $found = 0
        foreach ($row in $expect) {
            $f = $row -split '\|'
            $el = @(Find-Named $f[4] $CT::Button) | Where-Object { -not $_.Current.IsOffscreen } | Select-Object -First 1
            if ($null -eq $el) { continue }
            $found++
            if ($el.Current.IsEnabled) { $live++ } else { $grey++ }
        }
        if ($found -eq 0) { 'info: 没有工作簿时功能区不再显示选项卡，界面上的置灰状态无从核对（回调层面的置灰已在隐藏实例里核对）' }
        else { Check ($grey -eq 10 -and $live -eq 1) "关掉所有工作簿后：10 个业务按钮置灰、检查更新可用（置灰 $grey，可用 $live）" }
        if ($ShotDir -ne '') {
            [void][Rw]::Redraw($script:vmain)
            Start-Sleep -Milliseconds 600
            [void][Rw2]::Shot($script:vmain, (Join-Path $ShotDir 'ribbon-no-workbook-window.png'))
            [void][Rw2]::Crop((Join-Path $ShotDir 'ribbon-no-workbook-window.png'), (Join-Path $ShotDir 'ribbon-no-workbook-band.png'), 0, 0, 3104, 436)
        }
        '--- 3f. 本次点击见到的对话框 ---'
        foreach ($l in $script:dlgLines) { "  dialog: $l" }
        if (Test-Path -LiteralPath $script:wlog) { Get-Content -LiteralPath $script:wlog -Encoding UTF8 | ForEach-Object { "  watch: $_" } }
    } catch {
        Check $false ('可见实例测试抛出异常：' + $_.Exception.Message.Split("`n")[0])
    } finally {
        if (Test-Path -LiteralPath $vwork) { [IO.File]::WriteAllText($stopFile, 'stop') }
        if ($null -ne $watcher) { try { [void]$watcher.WaitForExit(5000) } catch {}; if (-not $watcher.HasExited) { Stop-Process -Id $watcher.Id -Force } }
        if ($null -ne $xl) {
            try {
                foreach ($h in [Rw]::Tops($script:vpid)) { $c = [Rw]::Cls($h); if ($c -eq '#32770' -or $c -eq 'NUIDialog' -or $c -like 'bosa_sdm*') { [void][Rw]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) } }
                Start-Sleep -Milliseconds 500
                $xl.DisplayAlerts = $false
                for ($i = $xl.Workbooks.Count; $i -ge 1; $i--) { $b = $xl.Workbooks.Item($i); if (-not $b.IsAddin) { $b.Close($false) }; Release-Com $b }
                $xl.Quit()
            } catch {}
            Release-Com $xl
        }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        if ($script:vpid -ne 0) {
            $t0 = Get-Date
            while (((Get-Date) - $t0).TotalSeconds -lt 10 -and (Get-Process -Id $script:vpid -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 300 }
            if (Get-Process -Id $script:vpid -ErrorAction SilentlyContinue) { Stop-Process -Id $script:vpid -Force; "info: 自己的可见实例 $($script:vpid) 没有自己退出，已结束" }
        }
        if ($guardPid -ne 0 -and (Get-Process -Id $guardPid -ErrorAction SilentlyContinue)) { Stop-Process -Id $guardPid -Force }
        'info: 可见实例已关闭'
    }
}
if ($Visible) { Invoke-VisibleStage }

$result = if ($script:ok) { 'PASS' } else { 'FAIL' }
Write-Host ("通过 $script:nPass 项，失败 $script:nFail 项")
Write-Host "RESULT: $result"
if ($script:ok) { exit 0 } else { exit 1 }
