# =====================================================================
# AttachLink 功能区（Ribbon）聚焦测试（2.0）
# ---------------------------------------------------------------------
# 覆盖：
#   0. 静态断言（不启动 Excel）：
#      a. 源标记 src\ribbon\customUI.xml 良构、命名空间为 2006/01
#         （实测 2026-12-04：命名空间写 2009/07，或给 customUI 部件登记 Override 内容类型，
#           本机 Excel 16.0.20625 会「不报错、不出修复、静默忽略」整个功能区）
#      b. 产物 dist\AttachLink.xlam：含 customUI 部件；包级关系恰好一条且指向该部件；
#         [Content_Types].xml 以 Default xml 覆盖（没有 customUI 的 Override）；部件内容与源文件一致
#      c. 标记语义：id 唯一；keytip 唯一且不超过 3 个字符；选项卡 id = ATTACHLINK_RIBBON_TAB_ID；
#         选项卡 KeyTip 不与本机实测的内置选项卡 KeyTip 相同；大按钮标签折行后不断词
#         （自定义大按钮宽度固定，按每行 2～3 个汉字折行：宽度 2 / 4 / 6 可用，其余先看真机再登记）；
#         imageMso 都在本机真实功能区里验证过能显示的名单内（缺失的图标不报错、只是不显示）；
#         选项卡不写任何定位属性（追加到标签行末尾）——实测 Office 只对「用 idQ 声明」的选项卡解析
#         insertAfterQ / insertBeforeQ，鼎信诺的选项卡用普通 id，从 xlam 侧锚定不到它的「底稿」之后；
#         布局 = 用户 2026-12-04 定稿两块（2026-12-07 用户看过样张后确认按钮间距保持原样），2026-12-10 按用户反馈重排：
#         「附件链接」（附件链接 / 附件（文件夹）链接 / 重命名）、「引用」（底稿引用 + 拾取单元格 → 打开源工作簿 → 插入引用）；
#         「引用」里一条分隔线右侧是实时预览（两行动态 labelControl：内容 / 提示——源格、目标格并进内容行，
#         结果和提醒都显示在提示行）；操作说明不设文字块，写在「底稿引用 / 拾取单元格 / 打开源工作簿 / 插入引用」的悬停提示里
#         （2026-12-07 试过加一块「使用说明」，用户看过定稿截图后拿掉：悬停提示已经够用；2026-12-10 用户又嫌长，
#         拾取开关改成加粗首行只说按钮名、正文一句话）；其他地方不加分隔；
#         2026-12-08 第八轮按用户要求在最右加第三块「更新」（检查更新 / 归档工具更新，上下两个小按钮；前两块不动）；
#         没有归档功能、没有单独的「预览」按钮（「归档」二字只出现在「归档工具更新」这一个入口上，它只打开发布页）；
#         同一个控件上同一种提示不能既写静态属性又写动态回调（实测 supertip + getSupertip 并存 = 整个功能区被静默丢弃）
#      d. 接线：每个 onLoad / onAction / get* 回调都是 src\AttachLinkRibbon.bas 里的 Public 过程；
#         每个带 onAction 的控件 id 都有对应的常量，并出现在 OnAction / OnToggle 的分发里；
#         四个链接入口（原右键菜单项；2.0 起右键菜单已取消，只在功能区）仍是 Public 过程并都由 OnAction 转调；
#         源码里不再有右键菜单注册过程，只有看门狗用的不可见在位标记（RegisterBeacon）；
#         归档启动代码已整体移除（归档只由 Re-Filing 独立完成）；「归档工具更新」只打开发布页，不启动、不下载；
#         「更新」组的两个按钮转调 src\AttachLinkUpdate.bas：检查更新异步启动安装器副本（%LOCALAPPDATA%\Programs\AttachLink\
#         AttachLinkSetup.exe /ribbon-check-update），没有副本时改打开发布页；归档工具更新只打开发布页。两边都不占着 Excel；
#         Excel 提权（鼎信诺拉起的 Excel）且没有副本时不直接开浏览器，改弹对话框给出地址并放进剪贴板（2026-12-09 oracle O-01，
#         与 1.7.1 同一取舍；判定走纯函数 AttachLinkUpdate_DecidePlan，四格真值表在运行期用例里覆盖）；
#         副本路径与参数名和安装器一侧（packaging\setup_actions.py）逐字对表；
#         Auto_Close 同时撤掉「检查更新」状态栏提示的 OnTime 定时（否则加载项卸载后到点时，Excel 会把加载项自己重新打开；
#         2026-12-08 修复前实测：8 秒后被重新打开）；打开网页时 rundll32 这一步用正常窗口样式（隐藏样式可能让还没开着的
#         浏览器不显示窗口，而退路永远不触发）
#         实时预览用的监听类 src\AttachLinkPickListener.cls 是带导出头的类模块，只挂 SelectionChange / SheetActivate 两个事件
#   1. 运行期断言（隐藏 Excel，只结束自己拉起的实例）：
#      - 产物里逐个回调用 AttachLinkRibbon_TestCallback 真实调用成功（返回 "OK …"）
#      - 反向对照：不存在的回调名不得返回 OK（证明本测试能发现「缺回调」）
#      - AttachLinkRibbon_SelfTest / AttachLink_SelfTest / AttachLinkCellRef_SelfTest / AttachLinkUpdate_SelfTest 返回 True，
#        AttachLinkCellRef_ListenerWorks 返回 True（监听类在产物里能创建并绑定）
#      - 「检查更新」的状态栏提示：对照（OnTime 在隐藏实例里确实会触发）→ AttachLinkUpdate_Shutdown / Auto_Close
#        都立刻撤掉定时并交还状态栏；卸载加载项后 Excel 不再把它重新打开
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-ribbon.ps1
# 期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败
# 不覆盖：功能区真机渲染、按钮可用性、真实点击（需要可见实例，见 docs\AttachLink-Ribbon设计.md 的证据清单）。
# 红线：只结束自己拉起的实例；不触碰已安装加载项。
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$repo = Split-Path -Parent $PSScriptRoot
$inject = Join-Path $repo 'build\inject-ribbon.ps1'
# 先引入注入脚本的函数（它自带 param，点源时会用空串覆盖同名变量，所以路径放在它后面定义）
. $inject
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$srcXml = Join-Path $repo 'src\ribbon\customUI.xml'
$ribbonBas = Join-Path $repo 'src\AttachLinkRibbon.bas'
$bas = Join-Path $repo 'src\AttachLink.bas'
$cls = Join-Path $repo 'src\AttachLinkPickListener.cls'
$cellRefBas = Join-Path $repo 'src\AttachLinkCellRef.bas'
$inject = Join-Path $repo 'build\inject-ribbon.ps1'

$script:ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; Write-Host "FAIL: $label" } else { Write-Host "pass: $label" } }
function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class RB { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }'

$utf8 = New-Object System.Text.UTF8Encoding($false)
function Read-Text([string]$Path) {
    # 以共享方式读（Excel 打开着产物时也能读）
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try { $sr = New-Object System.IO.StreamReader($fs, $utf8); try { return $sr.ReadToEnd() } finally { $sr.Dispose() } } finally { $fs.Dispose() }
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
function Test-PublicProc([string]$Text, [string]$Name) {
    return ($Text -match ('(?m)^\s*Public\s+(Sub|Function)\s+' + [regex]::Escape($Name) + '\s*\('))
}
function Get-DisplayWidth([string]$s) {
    # 汉字等全角字符记 1，半角记 0.5
    $w = 0.0
    foreach ($ch in $s.ToCharArray()) { if ([int]$ch -gt 255) { $w += 1 } else { $w += 0.5 } }
    return $w
}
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

# 回调类属性：这些属性的值都是 VBA 过程名
$callbackAttrs = @('onLoad', 'onAction', 'getEnabled', 'getVisible', 'getLabel', 'getScreentip', 'getSupertip', 'getKeytip', 'getDescription', 'getImage', 'getPressed', 'getText', 'getTextHeight', 'onChange', 'getItemCount', 'getItemID', 'getItemLabel', 'getItemImage', 'getSelectedItemID', 'getSelectedItemIndex')
# 本机真实功能区里验证过能显示的内置图标（2026-12-04 实测，Excel 16.0.20625；Refresh / Archive 是 2026-12-07 第八轮探针实测；
# Help 是 2026-12-15 「使用帮助」新增图标；其余未验证的名字不要用：不存在的 imageMso 不报错，只是不显示图标）
$imageMsoOk = @('AttachFile', 'AttachMenu', 'AttachItem', 'Archive', 'Help', 'AutoSum', 'BookmarkInsert', 'BibliographyInsert', 'CaptionInsert', 'ChartInsert', 'ContactPictureMenu', 'CreateReport', 'CrossReferenceInsert', 'DataRefreshAll', 'Refresh', 'RefreshAll', 'DrawingCanvasInsert', 'ExcelSpreadsheetInsert', 'FieldInsert', 'FileNew', 'FileOpen', 'OpenFolder', 'Folder', 'NewFolder', 'FileProperties', 'FileSave', 'FileSaveAs', 'FileSendAsAttachment', 'FindNext', 'FilterBySelection', 'FormatPainter', 'FunctionWizard', 'GoTo', 'HyperlinkEdit', 'HyperlinkInsert', 'HyperlinkOpen', 'HyperlinkRemove', 'Import', 'ImportExcel', 'ExportExcel', 'ModuleInsert', 'MoveToFolder', 'NameCreateFromSelection', 'NameDefine', 'OrganizationChartInsert', 'Paste', 'PasteAsPicture', 'PasteFormulas', 'PasteValues', 'PasteValuesAndSourceFormatting', 'PivotTableInsert', 'PrintPreviewAndPrint', 'RefreshStatus', 'Rename', 'ReviewShareWorkbook', 'SelectCell', 'SheetInsert', 'SymbolInsert', 'TableInsert', 'TableInsertDialog', 'TableSelect', 'TableDeleteRows', 'TextBoxInsert', 'ZoomIn', 'AnimationCustom')
# 本机实测的内置选项卡 KeyTip（按 Alt 后的标签；自定义选项卡的 KeyTip 不能与之重复）
$builtinTabKeytips = @('F', 'H', 'N', 'JI', 'P', 'M', 'A', 'R', 'W', 'U', 'X', 'Y1', 'Y2', 'Y3', 'Y4', 'ZC', 'ZS', 'ZR', 'B', 'Q')
# 真机看过、折行不断词的大按钮文案（宽度 5 / 6 等；改大按钮文案 = 先看真机效果再更新这里）
#   拾取单元格 → 「拾取 / 单元格」；打开源工作簿 → 「打开源 / 工作簿」（2026-12-04 实测，200% DPI）
$largeLabelOk = @('拾取单元格', '打开源工作簿')
# 功能区（顺序即从左到右；用户 2026-12-04 定稿两块，2026-12-07 确认不再增减；2026-12-08 第八轮按用户要求在最右加第三块「更新」；
# 2026-12-10 按用户反馈重排：文件夹引用改名「附件（文件夹）链接」并与「附件链接」同组，底稿引用并入「拾取」那组、组名改「引用」）：
# 「引用」里底稿引用之后一条分隔线右侧是两行实时预览
$groupLabels = @('附件链接', '引用', '关于')

# ---------------------------------------------------------------------
# 0. 静态断言
# ---------------------------------------------------------------------
'=== 0a. 源标记 ==='
$srcText = $null
try {
    Check (Test-Path $srcXml) "源标记存在：$srcXml"
    Check (Test-Path $ribbonBas) '回调模块存在：src\AttachLinkRibbon.bas'
    Test-RibbonXml -Path $srcXml
    Check $true '源标记 XML 良构、根元素为 customUI'
    $srcText = Read-Text $srcXml
    [xml]$sx = $srcText
    $ns = [string]$sx.DocumentElement.NamespaceURI
    Check ($ns -eq 'http://schemas.microsoft.com/office/2006/01/customui') "命名空间为 2006/01（实际 $ns）"
} catch {
    Check $false ("源标记检查异常: " + $_.Exception.Message.Split("`n")[0])
}

if ($null -ne $srcText) {
    try {
        $ribbonText = Read-Text $ribbonBas
        $basText = Read-Text $bas
        $nodes = @($sx.SelectNodes('//*'))

        # ---- id / keytip ----
        $ids = @($nodes | Where-Object { $_.HasAttribute('id') } | ForEach-Object { [string]$_.GetAttribute('id') })
        Check ($ids.Count -ge 10) "带 id 的元素不少于 10 个（实际 $($ids.Count)）"
        Check (@($ids | Sort-Object -Unique).Count -eq $ids.Count) 'id 全部唯一'
        $tips = @($nodes | Where-Object { $_.HasAttribute('keytip') } | ForEach-Object { [string]$_.GetAttribute('keytip') })
        Check (@($tips | Sort-Object -Unique).Count -eq $tips.Count) ("keytip 全部唯一（{0} 个：{1}）" -f $tips.Count, ($tips -join ' '))
        Check (@($tips | Where-Object { $_ -notmatch '^[A-Z0-9]{1,3}$' }).Count -eq 0) 'keytip 都是 1–3 位大写字母或数字'

        # ---- 选项卡 ----
        $tabs = @($sx.customUI.ribbon.tabs.tab)
        Check ($tabs.Count -eq 1) "恰好一个自定义选项卡（实际 $($tabs.Count)）"
        if ($tabs.Count -ge 1) {
            $tab = $tabs[0]
            $m = [regex]::Match($ribbonText, 'ATTACHLINK_RIBBON_TAB_ID\s+As\s+String\s*=\s*"([^"]+)"')
            Check ($m.Success -and ($m.Groups[1].Value -eq [string]$tab.id)) ("选项卡 id = ATTACHLINK_RIBBON_TAB_ID（{0}）" -f $tab.id)
            Check (-not [string]::IsNullOrWhiteSpace([string]$tab.label)) ("选项卡有名称：{0}" -f $tab.label)
            # 2.0 决定（用户 2026-12-04）：选项卡排在鼎信诺「底稿」之后。实测（2026-12-04）Office 只对「用 idQ
            # 声明」的选项卡解析 insertAfterQ / insertBeforeQ，鼎信诺的选项卡用普通 id，从 xlam 侧锚定不到
            # （三种前缀写法都被静默忽略，选项卡照样落到行尾）。所以不写任何定位属性：装载时追加到标签行
            # 末尾 = 排在先装载的加载项（含鼎信诺各选项卡）之后。想改回「视图」之后：加 insertAfterMso="TabView"
            # 并同步改这条断言。
            $after = $tab.HasAttribute('insertAfterMso'); $before = $tab.HasAttribute('insertBeforeMso')
            $afterQ = $tab.HasAttribute('insertAfterQ'); $beforeQ = $tab.HasAttribute('insertBeforeQ')
            Check ((-not $after) -and (-not $before) -and (-not $afterQ) -and (-not $beforeQ) -and (-not $tab.HasAttribute('position'))) '选项卡位置：不写任何定位属性（insertAfterMso / insertBeforeMso / insertAfterQ / insertBeforeQ / position 都没有）'
            Check ([string]$sx.customUI.GetAttribute('onLoad') -eq 'AttachLinkRibbon_OnLoad') 'onLoad = AttachLinkRibbon_OnLoad'
            $tabTip = [string]$tab.GetAttribute('keytip')
            Check ($builtinTabKeytips -notcontains $tabTip) ("选项卡 KeyTip「{0}」不与实测的内置选项卡 KeyTip 重复" -f $tabTip)
        }

        # ---- 控件 ----
        $buttons = @($nodes | Where-Object { $_.LocalName -eq 'button' -or $_.LocalName -eq 'toggleButton' })
        Check ($buttons.Count -eq 9) "按钮恰好 9 个：附件链接组 3 个（附件链接 / 附件（文件夹）链接 / 重命名）+ 引用组 4 个（底稿引用 / 拾取单元格 / 打开源工作簿 / 插入引用）+ 检查更新 / 使用帮助（实际 $($buttons.Count)）"
        foreach ($b in $buttons) {
            $label = [string]$b.GetAttribute('label'); $bid = [string]$b.GetAttribute('id')
            $hasLabel = (-not [string]::IsNullOrWhiteSpace($label)) -or $b.HasAttribute('getLabel')
            Check ($hasLabel -and $b.HasAttribute('onAction')) "按钮 $bid 有标签（或 getLabel）和 onAction"
            Check (($b.HasAttribute('screentip') -or $b.HasAttribute('getScreentip')) -and ($b.HasAttribute('supertip') -or $b.HasAttribute('getSupertip'))) "按钮 $bid 有 screentip 和 supertip"
            if (([string]$b.GetAttribute('size') -eq 'large') -and (-not [string]::IsNullOrWhiteSpace($label))) {
                $w = Get-DisplayWidth $label
                # 大按钮宽度固定、按每行 2～3 个汉字折行：宽度 3（重命/名）会拦腰折断，超过 6 要三行；
                # 5 / 6 个字的只有真机看过不断词的才登记在 $largeLabelOk 里（改大按钮文案 = 先看真机效果再更新这里）
                Check ((($w -eq 2) -or ($w -eq 4)) -or ($largeLabelOk -contains $label)) ("大按钮 $bid 的标签「{0}」折行后不断词（宽度 {1}）" -f $label, $w)
            }
        }
        # 拾取开关：标签动态（拾取单元格 ↔ 结束拾取），按下态表示拾取进行中
        $pick = @($buttons | Where-Object { $_.LocalName -eq 'toggleButton' })
        Check ($pick.Count -eq 1) '恰好一个开关按钮（拾取单元格）'
        if ($pick.Count -eq 1) {
            $gl = [string]$pick[0].GetAttribute('getLabel')
            $cellText = Read-Text $cellRefBas
            Check ((Test-PublicProc $ribbonText $gl) -and ($ribbonText -match 'AttachLinkCellRef_PickLabel\b')) "开关标签走 $gl → AttachLinkCellRef_PickLabel"
            Check ($cellText -match '"拾取单元格"' -and $cellText -match '"结束拾取"') 'PickLabel 的两种文案：拾取单元格 / 结束拾取'
            Check ($pick[0].HasAttribute('getPressed')) '开关带 getPressed（拾取进行中显示按下态）'
            Check ($pick[0].HasAttribute('getSupertip') -and -not $pick[0].HasAttribute('supertip')) '拾取开关的正文走动态 getSupertip（2026-12-10：加粗首行只说按钮名，正文一句）'
            Check ($cellText -match '再点本按钮结束拾取') '正文写明怎么结束拾取（再点本按钮）'
        }
        $groups = @($sx.customUI.ribbon.tabs.tab | ForEach-Object { $_.group })
        Check ($groups.Count -eq 3) "恰好三块功能区（附件链接 / 引用 / 关于；实际 $($groups.Count)）"
        $gl2 = @($groups | ForEach-Object { [string]$_.GetAttribute('label') })
        Check (($gl2 -join '|') -eq ($groupLabels -join '|')) ("功能区名称与顺序：{0}" -f ($gl2 -join ' → '))

        # 组内顺序（2026-12-10 用户反馈）：附件链接 / 附件（文件夹）链接 / 重命名 同组；底稿引用 与 拾取三步 同组
        $linkGroup = @($groups | Where-Object { [string]$_.GetAttribute('id') -eq 'AttachLink.Group.Link' })
        Check ($linkGroup.Count -eq 1) '有且只有一个「附件链接」组（id = AttachLink.Group.Link）'
        if ($linkGroup.Count -eq 1) {
            $lgKids = @()
            foreach ($c in $linkGroup[0].ChildNodes) { if ([string]$c.NodeType -eq 'Element') { $lgKids += $c } }
            $lgIds = @($lgKids | ForEach-Object { [string]$_.GetAttribute('id') })
            Check (($lgIds -join '|') -eq 'AttachLink.InsertFiles|AttachLink.InsertFolder|AttachLink.RenameLink') ("「附件链接」组里从左到右：附件链接 → 附件（文件夹）链接 → 重命名（实际 {0}）" -f ($lgIds -join ' → '))
            $lgLabels = @($lgKids | ForEach-Object { [string]$_.GetAttribute('label') })
            Check (($lgLabels -join '|') -eq '附件链接|附件（文件夹）链接|重命名') ("「附件链接」组按钮文字：{0}" -f ($lgLabels -join ' → '))
            Check (@($lgKids | Where-Object { [string]$_.GetAttribute('size') -eq 'large' }).Count -eq 1) '「附件链接」组里只有「附件链接」是大按钮（附件（文件夹）链接 / 重命名 都是小按钮）'
        }
        $refGroup = @($groups | Where-Object { [string]$_.GetAttribute('id') -eq 'AttachLink.Group.CellRef' })
        Check ($refGroup.Count -eq 1) '有且只有一个「引用」组（id = AttachLink.Group.CellRef）'
        if ($refGroup.Count -eq 1) {
            $rgIds = @()
            foreach ($c in $refGroup[0].ChildNodes) { if ([string]$c.NodeType -eq 'Element') { $rgIds += [string]$c.GetAttribute('id') } }
            Check (($rgIds -join '|') -eq 'AttachLink.InsertCrossRef|AttachLink.CellRef.Pick|AttachLink.CellRef.OpenSource|AttachLink.CellRef.Insert|AttachLink.Sep.Preview|AttachLink.Box.Preview') ("「引用」组里从左到右：底稿引用 → 拾取单元格 → 打开源工作簿 → 插入引用 → 分隔线 → 预览（实际 {0}）" -f ($rgIds -join ' → '))
        }

        # ---- imageMso ----
        $imgs = @($nodes | Where-Object { $_.HasAttribute('imageMso') } | ForEach-Object { [string]$_.GetAttribute('imageMso') })
        Check ($imgs.Count -ge 6) "用到内置图标的控件不少于 6 个（实际 $($imgs.Count)）"
        Check (@($nodes | Where-Object { $_.HasAttribute('image') }).Count -eq 0) '没有 image= 外部图片资源（图标只用内置 imageMso）'
        foreach ($n in $imgs) { Check ($imageMsoOk -contains $n) "imageMso「$n」在本机验证过的名单内" }

        # ---- 布局（用户 2026-12-04 定稿两块；2026-12-07 实时预览改为两行；2026-12-08 加第三块「更新」）：唯一的分隔线、两行动态文字、没有文字说明块、没有归档功能 ----
        # 相邻元素（跳过注释）
        function Get-NextElement($n) { $x = $n.NextSibling; while ($null -ne $x -and [string]$x.NodeType -ne 'Element') { $x = $x.NextSibling }; return $x }
        function Get-PrevElement($n) { $x = $n.PreviousSibling; while ($null -ne $x -and [string]$x.NodeType -ne 'Element') { $x = $x.PreviousSibling }; return $x }
        # 注意：单个 XmlElement 经管道返回时会被 PowerShell 展开成它的子节点（实测 .Count 变成空），所以用数组逐个收集、整体返回
        function Get-ChildElements($b) { $r = @(); foreach ($c in $b.ChildNodes) { if ([string]$c.NodeType -eq 'Element') { $r += $c } }; return ,$r }
        function Get-LabelChildren($b) { $r = @(); foreach ($c in (Get-ChildElements $b)) { if ($c.LocalName -eq 'labelControl') { $r += $c } }; return $r }
        $labels = @($nodes | Where-Object { $_.LocalName -eq 'labelControl' })
        Check ($labels.Count -eq 2) ("labelControl 恰好 2 个：实时预览两行（内容 / 提示）；操作说明写在按钮的悬停提示里，不设文字块（实际 $($labels.Count)）")
        $boxes = @($nodes | Where-Object { $_.LocalName -eq 'box' })
        Check (($boxes.Count -eq 1) -and ([string]$boxes[0].GetAttribute('boxStyle') -eq 'vertical')) '恰好一个 box，竖向（装实时预览两行；横向 box 实测会把大按钮裁矮，不用）'
        $preview = @()
        if ($boxes.Count -eq 1) {
            Check ([string]$boxes[0].GetAttribute('id') -eq 'AttachLink.Box.Preview') ("box 的 id：{0}" -f [string]$boxes[0].GetAttribute('id'))
            $preview = @(Get-LabelChildren $boxes[0])
            Check ((Get-ChildElements $boxes[0]).Count -eq $preview.Count) '实时预览 box 里只有 labelControl'
            Check ([string]$boxes[0].ParentNode.GetAttribute('label') -eq '引用') '实时预览块在「引用」功能区里'
        }
        $seps = @($nodes | Where-Object { $_.LocalName -eq 'separator' })
        Check ($seps.Count -eq 1) ("分隔线恰好一条——只在「引用」里隔出实时预览，其余功能区不分隔（实际 $($seps.Count)）")
        if ($seps.Count -eq 1 -and $boxes.Count -eq 1) {
            $sep = $seps[0]
            $sepGroup = [string]$sep.ParentNode.GetAttribute('label')
            Check ($sepGroup -eq '引用') "分隔线在「引用」里（实际 $sepGroup）"
            Check ($sep.HasAttribute('id')) '分隔线有 id'
            Check ([object]::ReferenceEquals((Get-NextElement $sep), $boxes[0])) '分隔线在实时预览之前'
            $beforeSep = Get-PrevElement $sep
            Check (([string]$beforeSep.LocalName -eq 'button') -and ([string]$beforeSep.GetAttribute('id') -eq 'AttachLink.CellRef.Insert')) '分隔线在「插入引用」之后'
            Check ((Get-NextElement $boxes[0]) -eq $null) '实时预览是「引用」里的最后一样东西（后面没有文字说明块）'
        }
        Check ($srcText -notmatch 'AttachLink\.Group\.Help|AttachLink\.Box\.Help|AttachLink\.Help\.|使用说明') '标记里没有「使用说明」文字块（2026-12-07 用户定稿：操作说明写在按钮的悬停提示里）'
        # 「归档 / Re-Filing」只允许出现在「使用帮助」的提示里（帮助手册含 Re-Filing 说明）；归档本身仍不在 AttachLink 里
        $archiveNodes = @($nodes | Where-Object { ([string]$_.GetAttribute('label') + ' ' + [string]$_.GetAttribute('screentip') + ' ' + [string]$_.GetAttribute('supertip')) -match '归档|Re-Filing' })
        $archiveIds = @($archiveNodes | ForEach-Object { [string]$_.GetAttribute('id') })
        Check (($archiveIds -join '|') -eq 'AttachLink.Update.Help') ("提到归档 / Re-Filing 的控件只有「使用帮助」（帮助手册介绍 Re-Filing；实际：{0}）" -f ($archiveIds -join '、'))
        $allNames = (@($nodes | ForEach-Object { [string]$_.GetAttribute('onAction') + ' ' + [string]$_.GetAttribute('label') + ' ' + [string]$_.GetAttribute('id') }) -join ' ')
        Check ($allNames -notmatch 'Archive|Re-Filing') '控件的 id / 标签 / 回调名里没有归档启动或 Re-Filing（归档不由 AttachLink 执行）'
        Check ($srcText -notmatch 'AttachLink\.CellRef\.(Preview|Refresh)') '没有单独的「预览 / 刷新预览」按钮'
        # 同一种提示：静态属性与动态回调不能并存（2026-12-04 实测并存 = Excel 静默丢弃整个功能区）
        $conflicts = 0
        foreach ($el in $nodes) {
            foreach ($pair in @(@('label', 'getLabel'), @('screentip', 'getScreentip'), @('supertip', 'getSupertip'), @('enabled', 'getEnabled'), @('visible', 'getVisible'), @('pressed', 'getPressed'), @('keytip', 'getKeytip'), @('description', 'getDescription'), @('image', 'getImage'))) {
                if ($el.HasAttribute($pair[0]) -and $el.HasAttribute($pair[1])) {
                    $conflicts++
                    Check $false ("控件 {0}：{1} 与 {2} 并存（会让整个功能区被静默丢弃）" -f [string]$el.GetAttribute('id'), $pair[0], $pair[1])
                }
            }
        }
        Check ($conflicts -eq 0) '没有「静态属性 + 同名动态回调」并存的控件'
        # 实时预览两行：动态文字（标签 / 屏幕提示 / 超级提示都走回调）
        $previewIds = @($preview | ForEach-Object { [string]$_.GetAttribute('id') })
        Check (($previewIds -join '|') -eq 'AttachLink.CellRef.Content|AttachLink.CellRef.Tip') ("实时预览两行的 id 与顺序：{0}" -f ($previewIds -join ', '))
        foreach ($l in $preview) {
            $lid = [string]$l.GetAttribute('id')
            Check ([string]$l.GetAttribute('getLabel') -eq 'AttachLinkRibbon_GetLabel') "$lid 标签走 GetLabel"
            Check ([string]$l.GetAttribute('getScreentip') -eq 'AttachLinkRibbon_GetScreentip') "$lid 屏幕提示走 GetScreentip"
            Check ([string]$l.GetAttribute('getSupertip') -eq 'AttachLinkRibbon_GetSupertip') "$lid 超级提示走 GetSupertip（放全文）"
        }
        # 两行各接一个 CellRef 文字函数；分发逻辑在 LabelFor / ScreentipFor / SupertipFor（三个公开回调只做转发，
        # AttachLinkRibbon_TestCallback 借它们按控件 id 验证接线——Application.Run 不能把 ByRef 参数带回来）；旧的「源 / 目标」两行不再存在
        $lineWiring = @(
            @('AttachLink.CellRef.Content', 'AttachLinkCellRef_ContentText', 'AttachLinkCellRef_ContentTip'),
            @('AttachLink.CellRef.Tip', 'AttachLinkCellRef_TipText', 'AttachLinkCellRef_TipTip')
        )
        $bodyLabel = [string](Get-ProcBody $ribbonText 'LabelFor')
        $bodyScreentip = [string](Get-ProcBody $ribbonText 'ScreentipFor')
        $bodySupertip = [string](Get-ProcBody $ribbonText 'SupertipFor')
        foreach ($lw in $lineWiring) {
            $mc = [regex]::Match($ribbonText, '(?m)^\s*(?:Public |Private )?Const\s+([A-Za-z0-9_]+)\s+As\s+String\s*=\s*"' + [regex]::Escape($lw[0]) + '"\s*$')
            Check ($mc.Success -and ($bodyLabel -match ('Case\s+' + $mc.Groups[1].Value + '\b')) -and ($bodyLabel -match ([regex]::Escape($lw[1]) + '\b'))) "预览行 $($lw[0]) → 常量 → LabelFor → $($lw[1])"
            Check ($mc.Success -and ($bodyScreentip -match ('Case\s+' + $mc.Groups[1].Value + '\b'))) "预览行 $($lw[0]) → 常量 → ScreentipFor（该行的标题）"
            Check ($mc.Success -and ($bodySupertip -match ('Case\s+' + $mc.Groups[1].Value + '\b')) -and ($bodySupertip -match ([regex]::Escape($lw[2]) + '\b'))) "预览行 $($lw[0]) → 常量 → SupertipFor → $($lw[2])"
        }
        Check (([string](Get-ProcBody $ribbonText 'AttachLinkRibbon_GetLabel') -match 'LabelFor\(')) 'AttachLinkRibbon_GetLabel 转发给 LabelFor'
        Check (([string](Get-ProcBody $ribbonText 'AttachLinkRibbon_GetScreentip') -match 'ScreentipFor\(')) 'AttachLinkRibbon_GetScreentip 转发给 ScreentipFor'
        Check (([string](Get-ProcBody $ribbonText 'AttachLinkRibbon_GetSupertip') -match 'SupertipFor\(')) 'AttachLinkRibbon_GetSupertip 转发给 SupertipFor'
        # 拾取开关的文字也走同一条分发（2026-12-10）：加粗首行 → PickScreentip，正文 → PickSupertip
        Check (($bodyScreentip -match 'ID_CELLREF_PICK\b') -and ($bodyScreentip -match 'AttachLinkCellRef_PickScreentip\b')) '拾取开关的加粗首行 → ScreentipFor → AttachLinkCellRef_PickScreentip'
        Check (($bodySupertip -match 'ID_CELLREF_PICK\b') -and ($bodySupertip -match 'AttachLinkCellRef_PickSupertip\b')) '拾取开关的正文 → SupertipFor → AttachLinkCellRef_PickSupertip'
        Check ($ribbonText -notmatch 'CellRef\.(Caption|Value|Message)') '回调模块里不再有「源 / 目标 / 内容」三行时代的 id'
        Check ($srcText -notmatch 'CellRef\.(Caption|Value|Message)') '标记里不再有「源 / 目标 / 内容」三行时代的 id'
        # 提醒不再选行：Note 只收一个参数，一律显示在提示行
        Check ($cellText -match 'Private Sub Note\(ByVal msg As String\)') 'CellRef：Note 只收一个参数（提醒一律显示在提示行）'
        Check ($cellText -notmatch 'msgLine') 'CellRef：源码不再有 msgLine'
        Check ($cellText -notmatch 'Note\s+"[^"]*"\s*,') 'CellRef：没有带第二个参数的 Note 调用'
        # C-05：干净副本关不掉（Close 报错）时不静默丢跟踪，下次拾取 / 退出时再试
        $closeBody = [string](Get-ProcBody $cellText 'CloseIfUntouched')
        $relBody = [string](Get-ProcBody $cellText 'ReleaseOwnSource')
        Check (($null -ne $closeBody) -and ($closeBody -match 'Err\.Number') -and ($closeBody -match 'TrackOwn')) 'CellRef：Close 失败时查 Err 并保留跟踪（C-05 / D4-N1）'
        $relClose = if ($null -ne $relBody) { $relBody.IndexOf('CloseIfUntouched') } else { -1 }
        $relClear = if ($null -ne $relBody) { $relBody.IndexOf('Set openedByUs = Nothing') } else { -1 }
        Check (($null -ne $relBody) -and ($relClose -ge 0) -and ($relClear -gt $relClose)) 'CellRef：先关（或转进集合）再解除单份归属（C-05 / D4-N1 / D5-D4-04）'
        # 操作说明写在各按钮的悬停提示里（按钮名与界面文字一字不差）。2026-12-10 用户反馈「结束拾取的提示长了」：
        # 拾取开关改成动态——加粗首行只说按钮名，正文一句话，细节都在 CellRef 的 PickScreentip / PickSupertip
        $tipById = @{}
        foreach ($b in $buttons) { $tipById[[string]$b.GetAttribute('id')] = [string]$b.GetAttribute('supertip') }
        $pickSupertip = [string](Get-ProcBody $cellText 'AttachLinkCellRef_PickSupertip')
        $pickScreen = [string](Get-ProcBody $cellText 'AttachLinkCellRef_PickScreentip')
        Check (($pickSupertip -match '插入引用') -and ($pickSupertip -match '结束拾取')) '「拾取单元格」正文：点「插入引用」写入、再点本按钮结束拾取'
        Check (($pickSupertip -match '可纵向多选') -and ($pickSupertip -match '多列只算第一列') -and ($pickSupertip -match '最多 200 格')) '「拾取单元格」正文：可纵向多选、多列只算第一列、一次最多 200 格'
        Check (($pickScreen -match '"结束拾取"') -and ($pickScreen -match '"拾取单元格"')) '拾取开关的加粗首行只用按钮名（拾取单元格 / 结束拾取）'
        $openTip = [string]$tipById['AttachLink.CellRef.OpenSource']
        Check (($openTip -match '只读') -and ($openTip -match '没改过的副本在结束拾取时自动关闭、不保存') -and ($openTip -match '改过的保留') -and ($openTip -match '直接切到已打开的源工作簿')) '「打开源工作簿」悬停提示：只读打开、没改过的副本结束拾取时自动关闭不保存、改过的保留、也可直接切到已打开的源工作簿（D2-04）'
        $insTip = [string]$tipById['AttachLink.CellRef.Insert']
        Check (($insTip -match '先开始拾取') -and ($insTip -match '每点一次写下一格') -and ($insTip -match '写完自动结束') -and ($insTip -match '内容快照') -and ($insTip -match '跳回源格')) '「插入引用」悬停提示：没拾取时先开始拾取、多目标逐格写入、写完自动结束、内容快照不随源更新、点写好的单元格跳回源格'
        # 按钮自己的名字不必出现在自己的提示里；提示里点到的别的按钮，名字要与界面文字一字不差
        Check ($pickSupertip.Contains('「插入引用」')) '「拾取单元格」正文提到的下一步按钮「插入引用」与界面文字一字不差'
        $crossTip = [string]$tipById['AttachLink.InsertCrossRef']
        Check (($crossTip -match '底稿') -and ($crossTip -match '工作表')) '「底稿引用」悬停提示：选另一份底稿和工作表'
        # ---- 第三块「关于」（原「更新」，2026-12-15 按要求改名并去掉归档工具更新）：两个小按钮；检查更新不占着 Excel，使用帮助弹框显示离线手册 ----
        $updateBas = Join-Path $repo 'src\AttachLinkUpdate.bas'
        Check (Test-Path $updateBas) '更新入口模块存在：src\AttachLinkUpdate.bas'
        $updText = ''; if (Test-Path $updateBas) { $updText = Read-Text $updateBas }
        $updGroup = @($groups | Where-Object { [string]$_.GetAttribute('id') -eq 'AttachLink.Group.Update' })
        Check ($updGroup.Count -eq 1) '有且只有一个「关于」组（id = AttachLink.Group.Update）'
        if ($updGroup.Count -eq 1) {
            Check ([string]$updGroup[0].GetAttribute('label') -eq '关于') '「关于」组的标题就是「关于」'
            Check ([object]::ReferenceEquals($groups[2], $updGroup[0])) '「关于」组排在最后（附件链接 → 引用 → 关于）'
            # 逐个收集（不套一层：@(函数返回 ,数组) 在 PS 5.1 下会把两个元素包成一个，见 r8\psarr8.ps1 实测）
            $ub = New-Object System.Collections.Generic.List[object]
            foreach ($c in $updGroup[0].ChildNodes) { if ([string]$c.NodeType -eq 'Element') { $ub.Add($c) } }
            $ubIds = @($ub | ForEach-Object { [string]$_.GetAttribute('id') })
            Check ((($ubIds -join '|') -eq 'AttachLink.Update.Check|AttachLink.Update.Help') -and (@($ub | Where-Object { $_.LocalName -ne 'button' }).Count -eq 0)) ("「关于」组里恰好两个 button，从上到下：{0}" -f ($ubIds -join ' → '))
            $ubLabels = @($ub | ForEach-Object { [string]$_.GetAttribute('label') })
            Check (($ubLabels -join '|') -eq '检查更新|使用帮助') ("「关于」组按钮文字：{0}" -f ($ubLabels -join ' → '))
            Check (@($ub | Where-Object { $_.HasAttribute('size') }).Count -eq 0) '「关于」组两个都是小按钮（不写 size：低频操作不抢分量）'
            $ubTips = @($ub | ForEach-Object { [string]$_.GetAttribute('keytip') })
            Check (($ubTips -join '|') -eq 'U|H') ("「关于」组 KeyTip：{0}" -f ($ubTips -join ' / '))
            $ubImgs = @($ub | ForEach-Object { [string]$_.GetAttribute('imageMso') })
            Check (($ubImgs -join '|') -eq 'Refresh|Help') ("「关于」组图标：{0}" -f ($ubImgs -join ' / '))
            foreach ($u in $ub) {
                $uid = [string]$u.GetAttribute('id')
                Check ((-not [string]::IsNullOrWhiteSpace([string]$u.GetAttribute('screentip'))) -and (-not [string]::IsNullOrWhiteSpace([string]$u.GetAttribute('supertip')))) "$uid 的屏幕提示和超级提示都是非空的静态文字"
                Check ((-not $u.HasAttribute('getLabel')) -and (-not $u.HasAttribute('getScreentip')) -and (-not $u.HasAttribute('getSupertip'))) "$uid 的文字不走动态回调（静态文字就够）"
                Check ([string]$u.GetAttribute('getEnabled') -eq 'AttachLinkRibbon_GetEnabled') "$uid 可用状态走 GetEnabled"
            }
        }
        $checkTip = [string]$tipById['AttachLink.Update.Check']
        Check (($checkTip -match '单独的安装器窗口') -and ($checkTip -match '继续用 Excel') -and ($checkTip -match '没有安装器副本') -and ($checkTip -match '发布页')) '「检查更新」超级提示：在单独的安装器窗口里进行、期间可以继续用 Excel、没有副本时改打开发布页'
        Check ($checkTip -match '保存并关闭 Excel') '「检查更新」超级提示：更新前先保存并关闭 Excel'
        $helpTip = [string]$tipById['AttachLink.Update.Help']
        Check (($helpTip -match '弹框') -and ($helpTip -match '离线帮助手册') -and ($helpTip -match 'AttachLink') -and ($helpTip -match 'Re-Filing') -and ($helpTip -match '不启动浏览器') -and ($helpTip -match '不联网')) '「使用帮助」超级提示：弹框打开离线帮助手册，涵盖 AttachLink 与 Re-Filing，不启动浏览器、不联网'
        # 接线：两个按钮 → OnAction → AttachLinkUpdate 模块；没有可编辑的底稿时也可用（它们不占着 Excel）
        # （$onAction 在后面的回调段才赋值，这里自己取 OnAction 的过程体）
        $oaUpd = [string](Get-ProcBody $ribbonText 'AttachLinkRibbon_OnAction')
        Check (($oaUpd -match 'Case\s+ID_UPDATE_CHECK\s*\r?\n\s*AttachLinkUpdate_CheckUpdate\b') -and ($ribbonText -match 'ID_UPDATE_CHECK\s+As String\s*=\s*"AttachLink\.Update\.Check"')) '检查更新 → Case ID_UPDATE_CHECK → AttachLinkUpdate_CheckUpdate'
        Check (-not ($ribbonText -match 'ID_UPDATE_REFILING|AttachLink\.Update\.Refiling|AttachLinkUpdate_OpenRefiling')) '加载项里已去掉归档工具更新入口（无 ID / 常量 / 回调）'
        Check (($oaUpd -match 'Case\s+ID_UPDATE_HELP\s*\r?\n\s*AttachLinkUpdate_OpenHelp\b') -and ($ribbonText -match 'ID_UPDATE_HELP\s+As String\s*=\s*"AttachLink\.Update\.Help"')) '使用帮助 → Case ID_UPDATE_HELP → AttachLinkUpdate_OpenHelp'
        $enabledBody = [string](Get-ProcBody $ribbonText 'AttachLinkRibbon_GetEnabled')
        Check ($enabledBody -match 'Case\s+ID_UPDATE_CHECK\s*,\s*ID_UPDATE_HELP\s*\r?\n\s*enabled\s*=\s*True') 'GetEnabled：「关于」组两个按钮恒可用（没有工作簿时也能点）'
        if ($updText -ne '') {
            # 只看代码行（注释里会提到 FollowHyperlink 这类「不这么做」的名字）
            $updCode = (@(($updText -split "`r?`n") | Where-Object { $_.TrimStart() -notlike "'*" }) -join "`n")
            $checkBody = [string](Get-ProcBody $updCode 'AttachLinkUpdate_CheckUpdate')
            Check ((Test-PublicProc $updCode 'AttachLinkUpdate_CheckUpdate') -and (Test-PublicProc $updCode 'AttachLinkUpdate_OpenHelp') -and (Test-PublicProc $updCode 'AttachLinkUpdate_HelpPath') -and (Test-PublicProc $updCode 'AttachLinkUpdate_SelfTest')) 'AttachLinkUpdate：检查更新 / 使用帮助 / 帮助路径 / 自检都是 Public 过程'
            Check (-not (Test-PublicProc $updCode 'AttachLinkUpdate_OpenRefiling')) 'AttachLinkUpdate：归档工具更新过程已移除'
            Check (($updCode -match 'CHECK_ARG\s+As\s+String\s*=\s*"/ribbon-check-update"') -and ($checkBody -match 'CHECK_ARG\b')) '检查更新：启动安装器副本时带参数 /ribbon-check-update（安装器一打开就自动检查）'
            Check ($checkBody -match 'AttachLinkUpdate_Plan\b') '检查更新：经判定函数 AttachLinkUpdate_Plan 决定走哪条路'
            $decBody = [string](Get-ProcBody $updCode 'AttachLinkUpdate_DecidePlan')
            Check (($null -ne $decBody) -and ($decBody -match 'hasInstaller') -and ($decBody -match 'elevated') -and ($decBody -match 'ATTACHLINK_UPDATE_PLAN_INSTALLER') -and ($decBody -match 'ATTACHLINK_UPDATE_PLAN_NOTICE') -and ($decBody -match 'ATTACHLINK_UPDATE_PLAN_WEB')) '判定函数 AttachLinkUpdate_DecidePlan：副本在 → installer；没有副本且提权 → notice；其余 → web'
            $noticeSeg = [regex]::Match($checkBody, '(?s)Case\s+ATTACHLINK_UPDATE_PLAN_NOTICE(.*?)(?=Case\s+ATTACHLINK_UPDATE_PLAN_WEB|Case\s+Else|\Z)')
            Check ($noticeSeg.Success -and $noticeSeg.Groups[1].Value -match 'AttachLinkUpdate_ElevatedWebNotice' -and $noticeSeg.Groups[1].Value -notmatch 'OpenUrl') 'O-01 提权且无副本：走对话框 AttachLinkUpdate_ElevatedWebNotice，不开浏览器'
            Check (($checkBody.IndexOf('ATTACHLINK_UPDATE_PLAN_NOTICE') -ge 0) -and ($checkBody.IndexOf('ATTACHLINK_UPDATE_PLAN_NOTICE') -lt $checkBody.IndexOf('AttachLinkUpdate_OpenUrl'))) 'O-01 提权分支排在开浏览器之前'
            Check (($updCode -match '(?m)^#If Win64 Then') -and ($updCode -match '(?m)^#Else\s*$') -and ($updCode -match '(?m)^#End If\s*$')) 'Declare 双分支：#If Win64 Then / #Else / #End If'
            Check ($updCode -match 'Alias "IsUserAnAdmin"') 'Declare 写 Alias "IsUserAnAdmin"（不写会报 453，被 On Error 吞成「没提权」）'
            Check (($updCode.IndexOf('Alias "IsUserAnAdmin"') -ge 0) -and ($updCode.IndexOf('Alias "IsUserAnAdmin"') -lt $updCode.IndexOf('Public Function AttachLinkUpdate_BaseDir'))) 'Declare 放在模块级声明区、第一条过程之前'
            $elevBody2 = [string](Get-ProcBody $updCode 'AttachLinkUpdate_IsExcelElevated')
            Check (($null -ne $elevBody2) -and ($elevBody2 -match 'AttachLinkUpdate_IsUserAnAdmin')) 'AttachLinkUpdate_IsExcelElevated 用 IsUserAnAdmin（查不出按非提权）'
            $clipBody2 = [string](Get-ProcBody $updCode 'AttachLinkUpdate_CopyToClipboard')
            Check (($null -ne $clipBody2) -and ($clipBody2 -match 'ClipSet\(13') -and ($clipBody2 -match 'GAlloc')) '剪贴板写入走 CF_UNICODETEXT（13）'
            $noticeBody = [string](Get-ProcBody $updCode 'AttachLinkUpdate_ElevatedWebNotice')
            Check (($null -ne $noticeBody) -and ($noticeBody -match 'MsgBox') -and ($noticeBody -match '发布页地址') -and ($noticeBody -match '剪贴板')) '提权提示：先把发布页地址显示出来，并说明会替换剪贴板'
            Check (($noticeBody.IndexOf('MsgBox') -ge 0) -and ($noticeBody.IndexOf('MsgBox') -lt $noticeBody.IndexOf('AttachLinkUpdate_CopyToClipboard'))) '提权提示：先问再写——对话框排在复制之前（C-01 / G2-R3）'
            Check (($noticeBody -match 'ans\s*<>\s*vbYes') -and ($noticeBody -match 'Exit Sub')) '提权提示：点「否」直接退出，不碰剪贴板'
            Check (($noticeBody -match 'If AttachLinkUpdate_CopyToClipboard\(url\) Then') -and ($noticeBody -match '没能放进去')) '提权提示：按剪贴板的返回值分两句（写不进去如实说）'
            Check ($noticeBody -notmatch 'OpenUrl|RunDetached|WScript') '提权提示：不启动任何外部程序（只弹框 + 剪贴板）'
            Check ([string](Get-ProcBody $updCode 'RunDetached') -match '\.Run\([^)]*,\s*False\)') '启动安装器 / 网页都不等它结束（Run 的第三个参数是 False，不占着 Excel）'
            Check ($updCode -notmatch 'FollowHyperlink') '打开网页不走 Excel 的超链接机制（会触发工作簿事件）'
            $urlBody = [string](Get-ProcBody $updCode 'AttachLinkUpdate_OpenUrl')
            Check ($urlBody -match 'rundll32\.exe url\.dll,FileProtocolHandler "\s*&\s*Quote\(url\),\s*1\)') '打开网页：rundll32 这一步窗口样式是 1（用隐藏样式启动，还没开着的浏览器可能不显示窗口）'
            Check ($urlBody -match 'cmd\.exe /c start """" "\s*&\s*Quote\(url\),\s*0\)') '打开网页：cmd start 退路保持 0（它自己会闪黑框；只在 rundll32 没能启动时才走）'
            Check (($updCode -match 'ATTACHLINK_HELP_FILE_NAME\s+As\s+String\s*=\s*"AttachLinkHelp\.html"')) '帮助手册文件名约定：AttachLinkHelp.html'
            $helpBody = [string](Get-ProcBody $updCode 'AttachLinkUpdate_OpenHelp')
            $helpPathBody = [string](Get-ProcBody $updCode 'AttachLinkUpdate_HelpPath')
            Check (($helpPathBody -match 'ThisWorkbook\.Path') -and ($helpPathBody -match 'Microsoft\\AddIns') -and ($helpPathBody -match 'Program Files') -and ($helpPathBody -match 'FileExists')) '帮助路径解析：xlam 同目录 → 用户库目录 → 机器级部署目录（均实测文件存在）'
            Check (($helpBody -match 'AttachLinkHelp_Show\b') -and ($helpBody -notmatch 'OpenUrl|IsExcelElevated|rundll32|WScript')) '使用帮助：走 Excel 内弹框 AttachLinkHelp_Show，不再开浏览器'
            Check ($helpBody -notmatch 'http://|https://|URLDownloadToFile|WinHttp|XMLHTTP') '使用帮助：离线手册，不访问网络、不下载'
            $helpFile = Join-Path $repo 'help\AttachLinkHelp.html'
            Check (Test-Path $helpFile) '离线帮助手册源文件存在：help\AttachLinkHelp.html'
            if (Test-Path $helpFile) {
                $hf = Read-Text $helpFile
                Check (($hf -match 'AttachLink') -and ($hf -match 'Re-Filing') -and ($hf -match '插入附件链接') -and ($hf -match '引用选定单元格') -and ($hf -match '扫描链接') -and ($hf -match '强制重指') -and ($hf -match '离线')) '帮助手册内容覆盖 AttachLink 与 Re-Filing 的主要功能与离线说明'
            }
            $distHelp = Join-Path $repo 'dist\AttachLinkHelp.html'
            $helpSame = $false
            if ((Test-Path $helpFile) -and (Test-Path $distHelp)) {
                $helpSame = ([Convert]::ToBase64String([IO.File]::ReadAllBytes($helpFile)) -eq [Convert]::ToBase64String([IO.File]::ReadAllBytes($distHelp)))
            }
            Check $helpSame 'dist\AttachLinkHelp.html 已由构建复制且与源文件一致'
            Check (($updCode -match 'ATTACHLINK_UPDATE_RELEASES_URL\s+As\s+String\s*=\s*"https://github\.com/jasonisbrave/attachlink/releases"') -and ($updCode -notmatch 'gitcode\.com|ATTACHLINK_REFILING_RELEASES_URL')) '发布页地址指向 GitHub，归档工具发布页常量已移除'
            Check ($updCode -notmatch 'URLDownloadToFile|WinHttp|MSXML|XMLHTTP|InternetOpen|SaveToFile|Download') 'AttachLinkUpdate 里没有任何下载代码（归档工具不替用户下载）'
            # 与安装器一侧逐字对表：副本路径、参数名（两边各改各的 = 功能区按钮启动不了安装器）
            $pyActions = Join-Path $repo 'packaging\setup_actions.py'
            Check (Test-Path $pyActions) '安装器动作模块存在：packaging\setup_actions.py'
            if (Test-Path $pyActions) {
                $pyText = Read-Text $pyActions
                Check ((($updCode -match 'INSTALLER_DIR\s+As\s+String\s*=\s*"\\Programs\\AttachLink"') -and ($updCode -match 'INSTALLER_NAME\s+As\s+String\s*=\s*"AttachLinkSetup\.exe"')) -and ($pyText -match 'INSTALLER_COPY_DIR_PARTS\s*=\s*\("Programs",\s*"AttachLink"\)') -and ($pyText -match 'INSTALLER_COPY_EXE_NAME\s*=\s*"AttachLinkSetup\.exe"')) '副本路径两边一致：%LOCALAPPDATA%\Programs\AttachLink\AttachLinkSetup.exe'
                Check ($pyText -match 'RIBBON_CHECK_MODE\s*=\s*"/ribbon-check-update"') '参数名两边一致：/ribbon-check-update'
            }
            Check ((Read-Text (Join-Path $repo 'build\build.ps1')) -match "'AttachLinkUpdate\.bas'") 'build\build.ps1 把 AttachLinkUpdate.bas 注入产物'
        }

        # 监听类：带导出头的类模块，只挂两个事件，拾取结束即释放
        Check (Test-Path $cls) '监听类存在：src\AttachLinkPickListener.cls'
        if (Test-Path $cls) {
            $ct = (Read-Text $cls) -replace "`r?`n", "`n"
            Check ($ct.StartsWith("VERSION 1.0 CLASS`nBEGIN`n  MultiUse = -1  'True`nEND`n")) '类模块带导出头的四行（否则导入后变成标准模块，WithEvents 编译失败）'
            Check ($ct -match 'Public WithEvents app As Application') '类模块声明 WithEvents app As Application'
            $handlers = @([regex]::Matches($ct, '(?m)^\s*Private Sub (app_[A-Za-z]+)\(') | ForEach-Object { $_.Groups[1].Value })
            Check (($handlers -join '|') -eq 'app_SheetSelectionChange|app_SheetActivate') ("监听类只挂 SelectionChange / SheetActivate（实际：{0}）" -f ($handlers -join ', '))
        }

        # ---- 回调存在 ----
        $callbacks = @($nodes | ForEach-Object { $el = $_; foreach ($a in $callbackAttrs) { if ($el.HasAttribute($a)) { [string]$el.GetAttribute($a) } } } | Sort-Object -Unique)
        Check ($callbacks.Count -ge 3) "回调名不少于 3 个（实际 $($callbacks.Count)：$($callbacks -join ', ')）"
        foreach ($cb in $callbacks) {
            Check ($cb -match '^[A-Za-z_][A-Za-z0-9_]*$') "回调名「$cb」是合法的过程名"
            Check (Test-PublicProc $ribbonText $cb) "回调 $cb 是 src\AttachLinkRibbon.bas 里的 Public 过程"
        }

        # ---- 分发接线 ----
        $onAction = Get-ProcBody $ribbonText 'AttachLinkRibbon_OnAction'
        $onToggle = Get-ProcBody $ribbonText 'AttachLinkRibbon_OnToggle'
        Check ($null -ne $onAction) '存在 AttachLinkRibbon_OnAction'
        Check ($null -ne $onToggle) '存在 AttachLinkRibbon_OnToggle'
        $wired = @()
        foreach ($el in $nodes) {
            if (-not $el.HasAttribute('onAction')) { continue }
            $id = [string]$el.GetAttribute('id'); $target = [string]$el.GetAttribute('onAction')
            $mc = [regex]::Match($ribbonText, '(?m)^\s*(?:Public |Private )?Const\s+([A-Za-z0-9_]+)\s+As\s+String\s*=\s*"' + [regex]::Escape($id) + '"\s*$')
            Check $mc.Success "控件 $id 在回调模块里有对应常量"
            if (-not $mc.Success) { continue }
            $const = $mc.Groups[1].Value
            if ($el.LocalName -eq 'toggleButton') {
                # 开关按钮不按 id 分发：按下 = 开始拾取，弹起 = 取消
                Check (($onToggle -match 'AttachLinkCellRef_StartPick\b') -and ($onToggle -match 'AttachLinkCellRef_Cancel\b')) "开关 $id → $target（按下开始拾取 / 弹起取消）"
            } else {
                $body = $onAction
                Check ($body -match ('Case\s+' + [regex]::Escape($const) + '\b')) "控件 $id → $target → Case $const"
            }
            $wired += $id
        }
        foreach ($entry in @('AttachLink_Insert', 'AttachLink_InsertFolder', 'AttachLink_InsertCrossRef', 'AttachLink_RenameLink')) {
            Check (Test-PublicProc $basText $entry) "入口 $entry 仍是 src\AttachLink.bas 里的 Public 过程"
            Check ($onAction -match ([regex]::Escape($entry) + '\b')) "OnAction 调用入口 $entry"
        }
        Check (($onAction -match 'AttachLinkCellRef_Insert\b') -and ($onAction -match 'AttachLinkCellRef_OpenSource\b')) '「引用」组的两个动作（插入引用 / 打开源工作簿）接在功能区上'
        Check ($onAction -notmatch 'AttachLink_ArchiveWithReFiling') 'OnAction 不再转调归档'
        Check ($basText -notmatch '(?m)^\s*(Public |Private )?(Sub|Function) (AttachLink_ArchiveWithReFiling|AttachLink_ReFilingExe|AttachLink_ReFilingLaunchCmd)\b') '源码不再有归档启动过程（归档由 Re-Filing 独立完成）'
        Check (($onAction -match 'AttachLink_Insert\b') -and ($onAction -match 'AttachLink_InsertFolder\b') -and ($onAction -match 'AttachLink_InsertCrossRef\b')) '三个插入入口都接在功能区上'
        # 2.0：右键菜单已取消——源码不再注册任何右键菜单项，只在 Cell 命令栏放一个看门狗用的不可见在位标记
        Check ($basText -notmatch '(?m)^\s*(Public |Private )?Sub (RegisterMenu|AttachLink_EnsureMenu)\b') '源码不再声明右键菜单注册过程（RegisterMenu / AttachLink_EnsureMenu）'
        $beacon = Get-ProcBody $basText 'RegisterBeacon'
        Check ($null -ne $beacon -and $beacon -match '\.Tag = MENU_TAG' -and $beacon -match '\.Visible = False' -and $beacon -notmatch '\.OnAction\s*=' -and $beacon -notmatch '\.Caption\s*=') '看门狗在位标记 RegisterBeacon：带 MENU_TAG、不可见、没有标题也没有 OnAction'
        Check ($srcText.Contains('Ctrl+Shift+K') -and (-not $srcText.Contains('Ctrl+Shift+A'))) '屏幕提示里的快捷键是 Ctrl+Shift+K'
        # 「检查更新」的状态栏提示靠一次 OnTime 定时清除：加载项卸载（Auto_Close）时必须把这个定时撤掉，
        # 否则卸载后到点时 Excel 会自己把加载项重新打开来跑那个宏（2026-12-08 修复前实测：8 秒后被重新打开）
        $autoClose = [string](Get-ProcBody $basText 'Auto_Close')
        Check (($autoClose -match 'AttachLinkCellRef_Shutdown\b') -and ($autoClose -match 'AttachLinkUpdate_Shutdown\b')) 'Auto_Close 既收尾拾取，也撤掉「检查更新」的状态栏定时'
    } catch {
        Check $false ("标记语义检查异常: " + $_.Exception.Message.Split("`n")[0])
    }
}

'=== 0b. 产物 ==='
try {
    Check (Test-Path $xlam) "产物存在：$xlam"
    $info = Get-AttachLinkRibbonInfo -Xlam $xlam
    Check ($info.HasPart) '产物含 customUI/customUI.xml 部件'
    Check ($info.HasRelationship) '包级关系含功能区扩展关系'
    Check ($info.XmlDefaultPresent) '[Content_Types].xml 有 Default Extension="xml"'
    Check (-not $info.OverridePresent) '[Content_Types].xml 没有 customUI 的 Override'
    Check ([int]$info.RelationshipCount -eq 1) ("功能区扩展关系恰好一条（实际 {0}）" -f $info.RelationshipCount)
    Check ([string]$info.Namespace -eq 'http://schemas.microsoft.com/office/2006/01/customui') ("产物里的命名空间为 2006/01（实际 $($info.Namespace)）")
    if ($null -ne $srcText) {
        $norm = { param($t) (($t -replace "`r`n", "`n").TrimStart([char]0xFEFF)) }
        Check ((& $norm ([string]$info.Xml)) -eq (& $norm $srcText)) '产物里的功能区标记与源文件一致'
    }
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($xlam)
    try {
        $names = @($zip.Entries | ForEach-Object { $_.FullName })
        Check (@($names | Where-Object { $_ -like 'customUI/*' }).Count -eq 1) "customUI 部件恰好一个（实际：$(($names | Where-Object { $_ -like 'customUI/*' }) -join ', ')）"
        Check ($names -contains 'xl/vbaProject.bin') 'VBA 工程部件仍在'
        $e = $zip.GetEntry('_rels/.rels'); $sr = New-Object System.IO.StreamReader($e.Open(), $utf8); $relsText = $sr.ReadToEnd(); $sr.Dispose()
        [xml]$rels = $relsText
        $rr = @($rels.Relationships.Relationship | Where-Object { [string]$_.Type -like '*/ui/extensibility' })
        Check ($rr.Count -eq 1) ("_rels\.rels 里功能区关系恰好一条（实际 {0}）" -f $rr.Count)
        if ($rr.Count -ge 1) { Check ([string]$rr[0].Target -like '*customUI/customUI.xml') ("关系 Target 指向 customUI/customUI.xml（实际 $($rr[0].Target)）") }
        $e = $zip.GetEntry('[Content_Types].xml'); $sr = New-Object System.IO.StreamReader($e.Open(), $utf8); $ctText = $sr.ReadToEnd(); $sr.Dispose()
        Check ($ctText -notmatch 'customUI') '[Content_Types].xml 不单独登记 customUI（交给 Default xml）'
    } finally { $zip.Dispose() }
} catch {
    Check $false ("产物检查异常: " + $_.Exception.Message.Split("`n")[0])
}

# ---------------------------------------------------------------------
# 1. 运行期断言（隐藏 Excel）
# ---------------------------------------------------------------------
'=== 1. 回调真实存在（隐藏 Excel）==='
$procId = [uint32]0
$xl = $null; $guard = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    [void][RB]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    Write-Host "    测试实例 pid=$procId"
    $guard = Start-Guard $procId 600
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run('AttachLink_Initialize')

    $v = $xl.Run('AttachLink_SelfTest')
    Check ($v -eq $true) "AttachLink_SelfTest 返回 True（实际 $v）"
    $v = $xl.Run('AttachLinkRibbon_SelfTest')
    Check ($v -eq $true) "AttachLinkRibbon_SelfTest 返回 True（实际 $v）"
    $v = $xl.Run('AttachLinkCellRef_SelfTest')
    Check ($v -eq $true) "AttachLinkCellRef_SelfTest 返回 True（实际 $v）"
    $v = $xl.Run('AttachLinkCellRef_ListenerWorks')
    Check ($v -eq $true) "AttachLinkCellRef_ListenerWorks 返回 True：监听类在产物里能创建并绑定（实际 $v）"
    $v = $xl.Run('AttachLinkUpdate_SelfTest')
    Check ($v -eq $true) "AttachLinkUpdate_SelfTest 返回 True：发布页地址、副本路径与计划自洽（实际 $v）"
    $parseHelp = [string]$xl.Run('AttachLinkHelp_ParseSelfTest', (Join-Path $repo 'dist\AttachLinkHelp.html'))
    Check ($parseHelp -like 'OK *') "AttachLinkHelp_ParseSelfTest：帮助 HTML 能拆出主题（实际 $parseHelp）"
    $helpCount = [int]$xl.Run('AttachLinkHelp_Count')
    $helpTitle0 = [string]$xl.Run('AttachLinkHelp_Title', 0)
    $helpText0 = [string]$xl.Run('AttachLinkHelp_Text', 0)
    Check (($helpCount -ge 20) -and ($helpTitle0.Length -gt 0) -and ($helpText0 -match 'AttachLink')) "AttachLinkHelp：拆出 $helpCount 个主题，首主题含 AttachLink 正文"

    # O-01（2026-12-09）：判定函数四格真值表 + 提权判断 / 剪贴板（不真提权，靠纯函数覆盖四格）
    $plans = @(
        @{ args = @($true,  $true);  want = 'installer' },
        @{ args = @($true,  $false); want = 'installer' },
        @{ args = @($false, $true);  want = 'notice' },
        @{ args = @($false, $false); want = 'web' })
    foreach ($c in $plans) {
        $got = $null
        try { $got = [string]$xl.Run('AttachLinkUpdate_DecidePlan', $c.args[0], $c.args[1]) } catch { $got = 'EXC ' + $_.Exception.Message.Split("`n")[0] }
        Check ($got -eq $c.want) ("判定函数：副本=" + $c.args[0] + "、提权=" + $c.args[1] + " → " + $c.want + "（实际 $got）")
    }
    $elev = $null
    $elevThrew = $false
    try { $elev = $xl.Run('AttachLinkUpdate_IsExcelElevated') } catch { $elevThrew = $true }
    Check ((-not $elevThrew) -and ($elev -is [bool])) "AttachLinkUpdate_IsExcelElevated 在隐藏实例里返回 Boolean 且不抛错（实际 $elev）"
    $planNow = [string]$xl.Run('AttachLinkUpdate_Plan')
    Check ($planNow -in @('installer', 'notice', 'web')) "AttachLinkUpdate_Plan 返回三值之一（实际 $planNow）"
    $helpPath = [string]$xl.Run('AttachLinkUpdate_HelpPath')
    $distHelpPath = Join-Path $repo 'dist\AttachLinkHelp.html'
    Check ((Test-Path $distHelpPath) -and ($helpPath -ieq $distHelpPath)) "AttachLinkUpdate_HelpPath 优先返回加载项同目录的离线手册（实际 $helpPath）"
    # 剪贴板函数：先看本会话能不能打开剪贴板（隐藏桌面 / 被别的程序占着时会失败，错误码 5 = 拒绝访问）
    $holdType = 'AttachLinkProbe.ClipHold' -as [type]
    if ($null -eq $holdType) {
        $holdType = Add-Type -MemberDefinition '[DllImport("user32.dll", SetLastError=true)] public static extern bool OpenClipboard(IntPtr h); [DllImport("user32.dll")] public static extern bool CloseClipboard();' -Name ClipHold -Namespace AttachLinkProbe -PassThru
    }
    $clipEnvOk = $false; $clipEnvErr = 0
    try {
        $clipEnvOk = [bool]$holdType::OpenClipboard([IntPtr]::Zero)
        if ($clipEnvOk) { [void]$holdType::CloseClipboard() } else { $clipEnvErr = [Runtime.InteropServices.Marshal]::GetLastWin32Error() }
    } catch { $clipEnvOk = $false }
    # 往返：前后保存并恢复原有文本（只在能打开剪贴板时才有意义）
    $origClip = $null
    try { $origClip = Get-Clipboard -Raw -ErrorAction Stop } catch { $origClip = $null }
    $probeText = 'AttachLink-clipboard-probe-' + [guid]::NewGuid().ToString('N')
    $clipOk = $xl.Run('AttachLinkUpdate_CopyToClipboard', $probeText)
    if ($clipEnvOk) {
        $back = $null
        try { $back = Get-Clipboard -Raw } catch { $back = $null }
        Check (($clipOk -eq $true) -and ($back -eq $probeText)) "剪贴板往返：写入后读回一致（实际 $clipOk / $back）"
        try { if ($null -ne $origClip) { Set-Clipboard -Value $origClip } } catch {}
    } else {
        Write-Host "    跳过剪贴板往返用例：本会话打不开剪贴板（OpenClipboard 失败，错误码 $clipEnvErr）——往返无从验证；下面只核对「打不开时返回 False、不抛错」"
        Check ($clipOk -eq $false) "剪贴板打不开时：CopyToClipboard 返回 False 而不抛错（实际 $clipOk）"
    }
    # 剪贴板被别的程序占着：返回 False、不抛错。占住剪贴板的一方必须是「带窗口句柄的持有」：
    # 用空句柄（NULL）打开的剪贴板，线程一让出（例如等跨进程 COM 调用返回时泵消息）就会被系统悄悄放开，
    # Excel 那边照样打得开，这条断言时过时不过（2026-12-09 实测：空句柄持有 + 跨进程调用 → VBA 返回 True；
    # 消息窗口句柄持有 + 同样的调用 → VBA 返回 False）。占用前先确认这次占用是真的；没占到就如实报跳过。
    $busyOk = $null; $busyThrew = $false; $busyHeld = $false; $busyHolder = $null
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        $busyCp = New-Object System.Windows.Forms.CreateParams
        $busyCp.Parent = [IntPtr](-3)                    # HWND_MESSAGE：只收消息的窗口，不显示
        $busyHolder = New-Object System.Windows.Forms.NativeWindow
        $busyHolder.CreateHandle($busyCp)
        $busyHeld = [bool]$holdType::OpenClipboard($busyHolder.Handle)
    } catch { $busyHeld = $false }
    if ($busyHeld) {
        # 同一线程用空句柄再开一次也必须失败，才说明剪贴板确实被占着
        if ([bool]$holdType::OpenClipboard([IntPtr]::Zero)) { [void]$holdType::CloseClipboard(); $busyHeld = $false }
    }
    if ($busyHeld) {
        try { $busyOk = $xl.Run('AttachLinkUpdate_CopyToClipboard', 'AttachLink-clipboard-busy') }
        catch { $busyThrew = $true }
        finally { [void]$holdType::CloseClipboard() }
        Check ((-not $busyThrew) -and ($busyOk -eq $false)) "剪贴板被占用：返回 False 而不抛错（实际 $busyOk）"
    } else {
        Write-Host '    跳过「剪贴板被占用」用例：本进程这次没占到剪贴板（别的程序正开着），占用分支这次没能验证'
    }
    if ($null -ne $busyHolder) { try { $busyHolder.DestroyHandle() } catch {} }
    try { if ($null -ne $origClip) { Set-Clipboard -Value $origClip } } catch {}
    # 监听类在产物里必须是类模块（Type = 2）；读 VBA 工程需要「信任访问 VBA 工程对象模型」，读不到时只提示不算失败
    try {
        $addinWb = $xl.Workbooks.Item('AttachLink.xlam')
        $ct = $addinWb.VBProject.VBComponents.Item('AttachLinkPickListener').Type
        Check ($ct -eq 2) "产物里 AttachLinkPickListener 是类模块（Type = $ct）"
        $formType = $addinWb.VBProject.VBComponents.Item('frmAttachLinkHelp').Type
        Check ($formType -eq 3) "产物里 frmAttachLinkHelp 是 UserForm（Type = $formType）"
        $helpMod = $addinWb.VBProject.VBComponents.Item('AttachLinkHelp').CodeModule
        Check ($helpMod.CountOfLines -gt 50) '产物里 AttachLinkHelp 模块在位'
    } catch {
        Write-Host ("    提示：未能读取产物的 VBA 工程（" + $_.Exception.Message.Split("`n")[0] + "），类模块类型由 build\build.ps1 的自检负责")
    }

    if ($null -ne $srcText) {
        foreach ($cb in $callbacks) {
            $res = $null
            try { $res = [string]$xl.Run('AttachLinkRibbon_TestCallback', $cb) } catch { $res = 'EXC ' + $_.Exception.Message.Split("`n")[0] }
            Check ($res -like ('OK ' + $cb + ' *')) "回调 $cb 在产物里可调用（$res）"
        }
        $neg = $null
        try { $neg = [string]$xl.Run('AttachLinkRibbon_TestCallback', 'AttachLinkRibbon_NoSuchCallback') } catch { $neg = 'EXC ' + $_.Exception.Message.Split("`n")[0] }
        Check ($neg -like 'ERR *') "反向对照：不存在的回调名不会返回 OK（实际 $neg）"
    }

    # C-01 / G2-R3：「先问再写剪贴板」——用运行期钩子代答，确认点「否」一次都不写、点「是」正好写一次
    if ($null -ne $updText -and $updText -ne '') {
        $mUpd = "'AttachLink.xlam'!"
        $null = $xl.Run($mUpd + 'AttachLinkUpdate_TestResetWebNoticeClipWrites')
        $w0 = [int]$xl.Run($mUpd + 'AttachLinkUpdate_TestWebNotice', 7, 'https://example.invalid/probe')     # vbNo
        $c0 = [int]$xl.Run($mUpd + 'AttachLinkUpdate_TestWebNoticeClipWrites')
        $w1 = [int]$xl.Run($mUpd + 'AttachLinkUpdate_TestWebNotice', 6, 'https://example.invalid/probe')     # vbYes
        $c1 = [int]$xl.Run($mUpd + 'AttachLinkUpdate_TestWebNoticeClipWrites')
        Check (($w0 -eq 0) -and ($c0 -eq 0)) "提权提示：点「否」不碰剪贴板（实际写入 $c0 次）"
        Check (($w1 -eq 1) -and ($c1 -eq 1)) "提权提示：点「是」只写一次（累计写入 $c1 次）"
        $null = $xl.Run($mUpd + 'AttachLinkUpdate_TestResetWebNoticeClipWrites')
        $null = $xl.Run($mUpd + 'AttachLinkUpdate_TestResetWebNoticeClipWrites')
    }

    # 「检查更新」的状态栏提示靠一次 OnTime 定时清除（STATUS_SECONDS 秒）。定时必须在加载项卸载前撤掉：
    # 卸载后到点时，Excel 会自己把加载项重新打开来跑那个宏（2026-12-08 修复前实测：8 秒后被重新打开）。
    # 修复前后的对照脚本：%TEMP%\opencode\ribbon\r8\ontime8.ps1（-Mode before / after）。
    if ($null -ne $updText -and $updText -ne '') {
        $rtCode = (@(($updText -split "`r?`n") | Where-Object { $_.TrimStart() -notlike "'*" }) -join "`n")
        $mSec = [regex]::Match($rtCode, 'STATUS_SECONDS\s+As\s+Long\s*=\s*(\d+)')
        $waitSec = 11; if ($mSec.Success) { $waitSec = [int]$mSec.Groups[1].Value + 3 }
        $m2 = "'AttachLink.xlam'!"
        $null = $xl.Run($m2 + 'AttachLinkUpdate_Note', 'probe-ontime-control')
        $sb0 = $xl.StatusBar
        $pend0 = $xl.Run($m2 + 'AttachLinkUpdate_HasPendingTimer')
        Start-Sleep -Seconds $waitSec
        $sb1 = $xl.StatusBar
        $pend1 = $xl.Run($m2 + 'AttachLinkUpdate_HasPendingTimer')
        Check (($sb0 -eq 'probe-ontime-control') -and ($pend0 -eq $true)) "对照：提示写到状态栏后有定时在等（状态栏 = $sb0）"
        Check (($sb1 -eq $false) -and ($pend1 -eq $false)) "对照：$waitSec 秒内定时到点、状态栏交还 Excel（OnTime 在隐藏实例里确实会触发）"
        $null = $xl.Run($m2 + 'AttachLinkUpdate_Note', 'probe-ontime-shutdown')
        $sbA0 = $xl.StatusBar
        $null = $xl.Run($m2 + 'AttachLinkUpdate_Shutdown')
        $sbA1 = $xl.StatusBar
        $pendA = $xl.Run($m2 + 'AttachLinkUpdate_HasPendingTimer')
        Check (($sbA0 -eq 'probe-ontime-shutdown') -and ($sbA1 -eq $false) -and ($pendA -eq $false)) 'AttachLinkUpdate_Shutdown：立刻撤掉定时并交还状态栏'
        $null = $xl.Run($m2 + 'AttachLinkUpdate_Note', 'probe-ontime-autoclose')
        $sbB0 = $xl.StatusBar
        $null = $xl.Run('Auto_Close')
        $sbB1 = $xl.StatusBar
        $pendB = $xl.Run($m2 + 'AttachLinkUpdate_HasPendingTimer')
        Check (($sbB0 -eq 'probe-ontime-autoclose') -and ($sbB1 -eq $false) -and ($pendB -eq $false)) 'Auto_Close：连带撤掉「检查更新」的定时并交还状态栏'
        $null = $xl.Run('AttachLink_Initialize')      # 看门狗重新装载后做的事：重新挂事件、放在位标记、绑快捷键
        # 卸载 = 关掉加载项工作簿；之后 Excel 不该为了跑那个定时把它重新打开
        $addinWb2 = $xl.Workbooks.Item('AttachLink.xlam')
        $addinWb2.Close($false)
        Start-Sleep -Seconds $waitSec
        $reopened = $false
        try { [void]$xl.Workbooks.Item('AttachLink.xlam'); $reopened = $true } catch { $reopened = $false }
        Check (-not $reopened) "卸载后 $waitSec 秒内 Excel 没有把加载项重新打开（定时已经撤掉）"
    }
} catch {
    Check $false ("执行异常: " + $_.Exception.Message.Split("`n")[0])
} finally {
    if ($null -ne $guard) { try { if (-not $guard.HasExited) { $guard.Kill() } } catch {} }
    if ($null -ne $xl) { try { $xl.Quit() } catch {} }
    Release-Com $xl
    if ($procId -gt 0) {
        $exited = Wait-Exit $procId 30
        if (-not $exited) { try { Stop-Process -Id $procId -Force } catch {}; Write-Host "    已清理残留测试实例 pid=$procId" }
    }
}
Write-Host ("RESULT: " + $(if ($script:ok) { 'PASS' } else { 'FAIL' }))
if ($script:ok) { exit 0 } else { exit 1 }
