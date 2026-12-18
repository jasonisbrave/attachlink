# =====================================================================
# AttachLink 逐入口编译探针（长期回归工具）
# ---------------------------------------------------------------------
# 背景（WORKLOG 第六坑）：VBA 按需编译只编译被调过程——构建自检
# （AttachLink_SelfTest）通过不代表其他入口可编译。本脚本从
# src\AttachLink.bas 枚举全部 Public Sub/Function，逐入口经
# Application.Run 调用一次；任何编译错误（用户定义类型未定义、
# 重名、语法错误等）都会在该入口暴露。
#
# ★ 新增公开过程必须同步登记到下方 $entryTable（脚本会校验
#   「源码枚举 ↔ 登记表」一致，缺登记即 FAIL）。
#
# 运行形态：
#   - phase1：零活动工作簿（UI 包装在 ActiveWorkbook Is Nothing 处早退）
#   - phase2：带已保存夹具工作簿（Core 函数给安全参数，走早退/失败串路径）
#   - expect：同 phase2，但要核对返回值（value 等值 / like 通配）
#   - ribbon：功能区回调——经 AttachLinkRibbon_TestCallback 逐个调用（回调形参不能直接经 Run 传入）
#   - modal ：必然弹模态框的入口（RenameLink 等）——子进程
#             运行，超时即证明「已编译、阻塞在对话框」，按 PID 清理
#   - compile-only：会启动外部程序的入口（2.0「更新」组的三个：检查更新 / 归档工具更新 / OpenUrl）——
#             登记并做源码检查（On Error 兜底），不在探针里调用；编译由 scripts\test-compile-project.ps1
#             的整工程编译覆盖（开可见实例之前必跑）
# 枚举范围：src\AttachLink.bas + 2.0 新增的 src\AttachLinkRibbon.bas、src\AttachLinkCellRef.bas、src\AttachLinkUpdate.bas。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-compile-probe.ps1
# 期望末行：RESULT: PASS
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
param(
    [string]$Child = '',          # 内部：子进程模式（探 modal 入口）
    [string]$ChildDir = ''
)
$ErrorActionPreference = 'Stop'
$attach = [string]([char]0x9644 + [char]0x4EF6)   # 附件
$xlam = (Resolve-Path (Join-Path $PSScriptRoot '..\dist\AttachLink.xlam')).Path
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
# 2.0 新增的标准模块（功能区回调、引用选定单元格、关于入口、帮助弹框数据），公开过程同样必须登记
$moreSrc = @('AttachLinkRibbon.bas', 'AttachLinkCellRef.bas', 'AttachLinkUpdate.bas', 'AttachLinkHelp.bas') | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" }
foreach ($s in @($basSrc) + $moreSrc) { if (-not (Test-Path $s)) { throw "未找到源码 $s" } }

Add-Type -Namespace WP -Name U32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
function Get-XlPid($xl) {
    $procId = 0
    [void][WP.U32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    return $procId
}

# ---------------------------------------------------------------------
# 子进程模式：探测必然弹模态框的入口。能跑到对话框 = 编译通过。
# ---------------------------------------------------------------------
if ($Child -ne '') {
    New-Item -ItemType Directory -Force -Path $ChildDir | Out-Null
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    (Get-XlPid $xl) | Out-File (Join-Path $ChildDir 'child.pid') -Encoding ascii
    $null = $xl.Workbooks.Open($xlam)          # 第一时间装载 dist 副本（防常驻看门狗抢装）
    $attDir = Join-Path $ChildDir $attach
    New-Item -ItemType Directory -Force -Path $attDir | Out-Null
    Set-Content (Join-Path $attDir 'a.pdf') -Value 'probe-content'
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $null = $ws.Hyperlinks.Add($ws.Cells.Item(1, 1), ($attach + '\a.pdf'), '', 'PROBE')
    $wb.SaveAs((Join-Path $ChildDir 'child.xlsx'), 51)
    $ws.Range('A1').Select()
    # ready 标志：子进程已抵达入口调用点。父进程超时判定必须以此为据——
    # 仅当标志已写且子进程仍存活（阻塞在模态框）时才判「已编译」；
    # 无声卡死/启动即崩溃不得被误判为通过
    Set-Content (Join-Path $ChildDir 'child.ready') -Value '1'
    switch ($Child) {
        'AttachLink_RenameLink'     { $xl.Run('AttachLink_RenameLink') }
        default                     { $xl.Run($Child) }
    }
    'CHILD-COMPLETED'                          # 未阻塞（入口自己早退）也算编译通过
    try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
    exit 0
}

# ---------------------------------------------------------------------
# 入口登记表：名称 → 运行形态与参数（新增公开过程必须同步登记）
# 参数令牌：WB=夹具工作簿  RANGE=夹具选区  SRCFILE=源文件  SRCXLSX=源底稿
#           NODIR=不存在目录  OUTSIDE=附件夹外路径  ADDIN=dist 加载项工作簿  其余为字面字符串
# ---------------------------------------------------------------------
$entryTable = [ordered]@{
    # v1.9.3 轻量版：附件管理功能集已删除，仅登记现存的公开过程
    'Auto_Open'                       = @{ mode = 'phase1' }
    'AttachLink_Initialize'           = @{ mode = 'phase1' }   # 2.0：放看门狗在位标记 + 绑定快捷键（右键菜单已取消）
    'AttachLink_Insert'               = @{ mode = 'phase1' }
    'AttachLink_InsertFolder'         = @{ mode = 'phase1' }
    'AttachLink_InsertCrossRef'       = @{ mode = 'phase1' }
    # 2026-12-09 评审会：底稿引用取得 / 关闭目标底稿（回归见 scripts\test-crossref-open.ps1）
    'AttachLink_TargetOpenState'      = @{ mode = 'expect'; args = @('SRCXLSX'); value = 'none' }
    'AttachLink_OpenTargetReadOnly'   = @{ mode = 'compile-only' }   # ByRef 输出只能由 Excel 传入：查源码，不调用
    'AttachLink_CloseTarget'          = @{ mode = 'phase2'; args = @('WB', 'BOOL:False') }   # openedByUs=False：空操作
    'AttachLink_TestOpenTarget'       = @{ mode = 'phase2'; args = @('SRCXLSX', 'BOOL:True') }   # 只读打开夹具后立刻关闭
    # 2026-12-09 所有权判定：按对象身份而不是路径 / 工作簿数（别名写法下 Open 交回用户那一本）
    'AttachLink_SnapshotWorkbooks'    = @{ mode = 'phase2' }   # 打开前快照：返回 Collection，不弹框
    'AttachLink_WasOpenBefore'        = @{ mode = 'compile-only' }   # ByVal Collection 入参：非 Collection 会在调用点报类型不匹配，查源码不调用
    'AttachLink_WorkbookByAliasPath'  = @{ mode = 'compile-only' }   # 别名同一性查找：没打开时返回 Nothing，查源码不调用
    'AttachLink_PathMatchesWorkbook'  = @{ mode = 'compile-only' }   # 路径 / 短路径同一性：查源码不调用
    # 2026-12-09 二轮 GLM-R1：同名工作簿的两条文案（同名的是底稿自己 / 别的同名文件）
    'AttachLink_SameNameWorkbook'     = @{ mode = 'compile-only' }   # 按文件名找已打开的同名簿：查源码不调用
    'AttachLink_ConflictNote'         = @{ mode = 'compile-only' }   # 文案函数，需宿主工作簿对象：查源码不调用
    'CrossRefObtainTarget'            = @{ mode = 'compile-only' }   # ByRef 输出只能由 Excel 传入：查源码，不调用
    'CrossRefFinishInsert'            = @{ mode = 'compile-only' }   # 同上
    'AttachLink_TestCrossRefFlow'     = @{ mode = 'phase2'; args = @('SRCXLSX', 'STR:Sheet1', 'RANGE2') }   # 底稿引用端到端（回归见 scripts\test-crossref-open.ps1）
    # 2026-12-09 故障注入（生产不调用；调用完立刻复位）
    'AttachLink_TestSetSnapshotFail'  = @{ mode = 'phase2'; args = @('BOOL:False') }   # 快照取不到 → Nothing
    'AttachLink_TestSetSnapshotDrop'  = @{ mode = 'phase2'; args = @('NUM:0') }        # 快照跳过第 n 本（0=不跳）
    'AttachLink_TestSetSkipAlias'     = @{ mode = 'phase2'; args = @('BOOL:False') }   # 跳过别名查找，逼调用方真的去 Open
    'AttachLink_SelfTest'             = @{ mode = 'phase1' }
    'AttachLink_GetVersion'           = @{ mode = 'phase1' }
    'AttachLink_RenameLink'           = @{ mode = 'modal' }
    'NormalizeAttachmentLinks'        = @{ mode = 'phase2'; args = @('WB') }
    'AttachLink_InsertCore'           = @{ mode = 'phase2'; args = @('SRCFILE', 'RANGE') }
    'AttachLink_InsertFolderCore'     = @{ mode = 'phase2'; args = @('NODIR') }
    'AttachLink_InsertCrossRefCore'   = @{ mode = 'phase2'; args = @('SRCXLSX', 'STR:Sheet1', 'RANGE2') }
    'AttachLink_GetProgressCount'     = @{ mode = 'phase2' }
    'AttachLink_ResetProgressCount'   = @{ mode = 'phase2' }
    'AttachLink_NotifyNormalizeFailure' = @{ mode = 'phase2' }   # 无参形态；带 WB 形态见 phase2b
    'AttachLink_TestRepointFail'      = @{ mode = 'phase2'; args = @('NUM:0') }   # 测试钩子归零（生产语义）
    'AttachLink_TestReentryProbe'     = @{ mode = 'phase2' }   # 重入演练置位（生产不调用）
    'AttachLink_TestReentrySeen'      = @{ mode = 'phase2' }   # 重入拦截结果读取
    'AttachLink_TestThrowAtInsert'    = @{ mode = 'phase2'; args = @('NUM:0') }   # 包装器兜底注入归零
    'AttachLink_TestWebPathGate'      = @{ mode = 'phase2'; args = @('STR:https://example.test/wb.xlsx') }   # 网页闸
    'AttachLink_CloudHintForPath'     = @{ mode = 'phase2'; args = @('STR:C:\no-such-cloud-file.txt') }   # 云占位符提示：文件不存在 → 空串
    'AttachLink_CloudRefusalNote'    = @{ mode = 'phase2'; args = @('STR:C:\no-such-cloud-file.txt') }   # 云占位符拒绝说明：文件不存在 → 空串
    'AttachLink_TestSetCloudAttrs'    = @{ mode = 'compile-only' }   # 测试钩子：注入文件属性，由 test-cellref.ps1 调用
    # ---- 2.0 功能区回调（src\AttachLinkRibbon.bas）：经自检驱动逐个调用，返回必须是 OK ----
    'AttachLinkRibbon_OnLoad'         = @{ mode = 'ribbon' }
    'AttachLinkRibbon_OnAction'       = @{ mode = 'ribbon' }
    'AttachLinkRibbon_OnToggle'       = @{ mode = 'ribbon' }
    'AttachLinkRibbon_GetEnabled'     = @{ mode = 'ribbon' }
    'AttachLinkRibbon_GetLabel'       = @{ mode = 'ribbon' }
    'AttachLinkRibbon_GetScreentip'   = @{ mode = 'ribbon' }
    'AttachLinkRibbon_GetSupertip'    = @{ mode = 'ribbon' }
    'AttachLinkRibbon_GetPressed'     = @{ mode = 'ribbon' }
    'AttachLinkRibbon_Refresh'        = @{ mode = 'ribbon' }
    'AttachLinkRibbon_IsEditable'     = @{ mode = 'ribbon' }
    'AttachLinkRibbon_SelfTest'       = @{ mode = 'ribbon' }
    'AttachLinkRibbon_TestCallback'   = @{ mode = 'phase2'; args = @('STR:AttachLinkRibbon_SelfTest') }   # 自检驱动本身
    # ---- 2.0 引用选定单元格（src\AttachLinkCellRef.bas）：监听类 AttachLinkPickListener 只在拾取期间存在 ----
    'AttachLinkCellRef_IsPicking'     = @{ mode = 'expect'; value = $false }
    'AttachLinkCellRef_HasSource'     = @{ mode = 'expect'; value = $false }
    'AttachLinkCellRef_ListenerBound' = @{ mode = 'expect'; value = $false }   # 没在拾取：没有监听
    'AttachLinkCellRef_ListenerWorks' = @{ mode = 'expect'; value = $true }    # 监听类能实例化并绑到 Application
    'AttachLinkCellRef_ContentText'   = @{ mode = 'phase1' }   # 功能区预览第 1 行：内容 + ← 取自 → 写到（2026-12-07 取代 Caption / PreviewText）
    'AttachLinkCellRef_TipText'       = @{ mode = 'phase1' }   # 第 2 行：下一步指引 / 结果 / 提醒（取代 MessageText）
    'AttachLinkCellRef_PickLabel'     = @{ mode = 'phase1' }
    'AttachLinkCellRef_PickScreentip' = @{ mode = 'phase1' }
    'AttachLinkCellRef_PickSupertip'  = @{ mode = 'phase1' }   # 悬停提示的正文（2026-12-10：加粗首行只说按钮名）
    'AttachLinkCellRef_ContentTip'    = @{ mode = 'phase1' }
    'AttachLinkCellRef_TipTip'        = @{ mode = 'phase1' }   # 取代 SourceTip / TargetTip
    'AttachLinkCellRef_State'         = @{ mode = 'phase1' }
    'AttachLinkCellRef_SelfTest'      = @{ mode = 'expect'; value = $true }
    'AttachLinkCellRef_SnapshotText'  = @{ mode = 'expect'; args = @('EMPTY'); value = '' }   # 空单元格 → 空串
    'AttachLinkCellRef_WriteCellRef'  = @{ mode = 'expect'; args = @('RANGE2', 'ADDIN', 'STR:Sheet1', 'STR:A1'); like = '失败：*源工作簿*' }   # 加载项自身不能当源：走失败串，不写单元格
    'AttachLinkCellRef_UseSource'     = @{ mode = 'expect'; args = @('WB'); value = $false }   # 没在拾取：不能定为源
    'AttachLinkCellRef_OnSheetSelection' = @{ mode = 'phase2'; args = @('WB', 'RANGE') }   # 没在拾取：事件处理直接返回
    'AttachLinkCellRef_OnSheetActivate'  = @{ mode = 'phase2'; args = @('WB') }
    'AttachLinkCellRef_Shutdown'      = @{ mode = 'phase2' }   # 卸载收尾：没在拾取时是无副作用的复位
    'AttachLinkCellRef_Cancel'        = @{ mode = 'phase2' }
    'AttachLinkCellRef_StartPick'     = @{ mode = 'modal' }   # 子进程里正常完成（夹具已保存、选区是单元格 → 真的进入拾取态）；若弹框则阻塞=已编译
    'AttachLinkCellRef_Insert'        = @{ mode = 'modal' }   # 无会话 → 自动开始拾取，不弹框
    'AttachLinkCellRef_OpenSource'    = @{ mode = 'modal' }   # 无会话 → 弹提示后阻塞
    # 2026-12-09 所有权判定：路径已定之后的动作抽出来给测试钩子共用（别名写法下 Open 交回用户那一本）
    'AttachLinkCellRef_OpenSourceByPath' = @{ mode = 'compile-only' }   # 没在拾取会弹提示：查源码，不调用（回归见 scripts\test-cellref.ps1）
    'AttachLinkCellRef_TestOpenSource'   = @{ mode = 'compile-only' }   # 测试钩子：同上，由 test-cellref.ps1 在拾取态里调用
    # 2026-12-09 oracle D2-01 / D2-02：关不掉的副本可有多本、说明要跟着副本存活
    'AttachLinkCellRef_TestSetCloseFail' = @{ mode = 'compile-only' }   # 测试钩子：注入 Close 失败，由 test-cellref.ps1 调用
    'AttachLinkCellRef_TestSetHalfOpen' = @{ mode = 'compile-only' }   # 测试钩子：让 Open 交回对象但报错（半开错误分支），由 test-cellref.ps1 调用
    'AttachLinkCellRef_TestKeptNote'     = @{ mode = 'phase1' }   # 测试钩子：读「没收掉」的说明还说不说得出来（只读）
    # ---- 2.0「关于」组（src\AttachLinkUpdate.bas）：两个按钮都不占着 Excel ----
    'AttachLinkUpdate_BaseDir'        = @{ mode = 'phase1' }
    'AttachLinkUpdate_InstallerPath'  = @{ mode = 'phase1' }
    'AttachLinkUpdate_HasInstaller'   = @{ mode = 'phase1' }   # 结果取决于本机有没有安装器副本：只求编译通过，不核对返回值
    'AttachLinkUpdate_Plan'           = @{ mode = 'phase1' }
    'AttachLinkUpdate_DecidePlan'     = @{ mode = 'expect'; args = @('BOOL:True', 'BOOL:True'); value = 'installer' }   # 纯函数：四格真值表见 test-ribbon
    'AttachLinkUpdate_IsExcelElevated' = @{ mode = 'phase1' }   # 只读：查 IsUserAnAdmin（查不出按非提权）
    'AttachLinkUpdate_CopyToClipboard' = @{ mode = 'compile-only' }   # 会改剪贴板：不在探针里调用
    'AttachLinkUpdate_HasPendingTimer' = @{ mode = 'phase1' }   # 只读：还有没有没到点的清除定时
    'AttachLinkUpdate_HelpPath'       = @{ mode = 'phase1' }   # 离线帮助手册路径：优先 xlam 同目录，其次用户级 / 机器级部署目录
    'AttachLinkUpdate_OpenHelp'       = @{ mode = 'compile-only' }   # 弹框显示帮助：不在探针里调用（会打开模态窗体）
    'AttachLinkUpdate_CheckUpdate'    = @{ mode = 'compile-only' }   # 会启动安装器窗口（或打开发布页）：不在探针里调用
    'AttachLinkUpdate_OpenUrl'        = @{ mode = 'compile-only' }
    'AttachLinkUpdate_Note'           = @{ mode = 'phase2'; args = @('STR:probe') }   # 写状态栏并定下 OnTime
    'AttachLinkUpdate_ClearStatus'    = @{ mode = 'phase2' }
    'AttachLinkUpdate_Shutdown'       = @{ mode = 'phase2' }   # 紧跟在 Note 之后：撤掉刚定下的 OnTime（不让它在探针里到点）
    'AttachLinkUpdate_SelfTest'       = @{ mode = 'expect'; value = $true }
    # 2026-12-09 C-01：提权提示「先问再写剪贴板」的运行期钩子（test-ribbon 用；代答参数，真路径才写剪贴板）
    'AttachLinkUpdate_TestWebNotice'   = @{ mode = 'compile-only' }   # 代答 0 / 7（vbNo）时不碰剪贴板；由 test-ribbon 调
    'AttachLinkUpdate_TestWebNoticeClipWrites' = @{ mode = 'phase1' }   # 只读计数器：清零后应为 0
    'AttachLinkUpdate_TestResetWebNoticeClipWrites' = @{ mode = 'phase2' }   # 清零：放最后，别影响前面的只读断言
    # ---- 2026-12-15 离线帮助弹框（src\AttachLinkHelp.bas + frmAttachLinkHelp） ----
    'AttachLinkHelp_Count'            = @{ mode = 'phase1' }
    'AttachLinkHelp_Title'            = @{ mode = 'phase2'; args = @('NUM:0') }
    'AttachLinkHelp_Text'             = @{ mode = 'phase2'; args = @('NUM:0') }
    'AttachLinkHelp_Load'             = @{ mode = 'compile-only' }   # 需要帮助文件路径：由 test-ribbon / 构建自检调用
    'AttachLinkHelp_ParseSelfTest'    = @{ mode = 'compile-only' }   # 同上
    'AttachLinkHelp_Show'             = @{ mode = 'compile-only' }   # 会打开模态弹框：不在探针里调用
    'Auto_Close'                      = @{ mode = 'phase2' }   # 最后：撤掉在位标记、解绑快捷键、撤掉「检查更新」的定时（2026-12-08）
}

# ---- 源码枚举 ↔ 登记表一致性（三个标准模块一起枚举） ----
$enumerated = @{}
foreach ($s in @($basSrc) + $moreSrc) {
    $src = [IO.File]::ReadAllText($s, [Text.Encoding]::UTF8)
    foreach ($m in [regex]::Matches($src, '(?m)^\s*Public\s+(?:Sub|Function)\s+([A-Za-z0-9_]+)')) {
        $enumerated[$m.Groups[1].Value] = $s
    }
}
$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
function Get-ProcBody([string]$Text, [string]$ProcName) {
    # 过程体 =「Sub|Function <名>(」到最近的 End Sub|End Function 之间；跳过注释行
    $lines = @($Text -split "`r?`n" | Where-Object { $_.TrimStart() -notlike "'*" })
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
foreach ($name in $enumerated.Keys) {
    if (-not $entryTable.Contains($name)) { Check $false "公开过程 $name 未登记到探针表（新增公开过程必须同步登记）" }
}
foreach ($name in $entryTable.Keys) {
    if (-not $enumerated.Contains($name)) { Check $false "探针表登记的 $name 在源码中不存在（请同步清理登记表）" }
}

# ---- 夹具 ----
$base = Join-Path $env:TEMP 'opencode\compileprobe'
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
$wbDir = "$base\proj"
$attDir = "$wbDir\$attach"
New-Item -ItemType Directory -Force -Path $attDir, "$base\child" | Out-Null
Set-Content "$base\srcfile.pdf" -Value 'probe-src'
Set-Content "$attDir\probe-outside-target.pdf" -Value 'x'   # 供 OUTSIDE 令牌指向附件夹外（实际用 $base 下文件）
Set-Content "$base\outside.pdf" -Value 'outside'

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xlPid = Get-XlPid $xl
"Excel PID: $xlPid"
$null = $xl.Workbooks.Open($xlam)              # 第一时间装载 dist 副本

# 超时兜底：10 分钟后脚本仍未结束（COM 卡死）→ 按 PID 结束本实例
$sentinel = "$base\done.flag"
$killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
    "Start-Sleep -Seconds 600; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }"

function Resolve-Args($spec, $wb, $ws) {
    $out = @()
    foreach ($a in $spec) {
        switch -regex ($a) {
            '^WB$'      { $out += $wb }
            '^RANGE$'   { $out += $ws.Range('J1') }
            '^RANGE2$'  { $out += $ws.Range('J2') }
            '^EMPTY$'   { $out += $ws.Range('N1') }   # 夹具里始终为空的单元格
            '^ADDIN$'   { $out += $addinWb }     # dist 的加载项工作簿（取不到时为 $null）
            '^SRCFILE$' { $out += "$base\srcfile.pdf" }
            '^SRCXLSX$' { $out += "$base\srcwb.xlsx" }
            '^NODIR$'   { $out += "$base\no-such-dir" }
            '^OUTSIDE$' { $out += "$base\outside.pdf" }
            '^ATTFILE$' { $out += "$attDir\probe-outside-target.pdf" }
            '^STR:(.*)$' { $out += $Matches[1] }
            '^BOOL:(True|False)$' { $out += ($Matches[1] -eq 'True') }
            '^NUM:(\d+)$' { $out += [long]$Matches[1] }
            default     { $out += $a }
        }
    }
    return $out
}

try {
    '--- phase1：零活动工作簿（UI 包装早退路径） ---'
    foreach ($name in $entryTable.Keys) {
        $e = $entryTable[$name]
        if ($e.mode -ne 'phase1') { continue }
        try {
            $null = $xl.Run($name)
            "OK   $name"
        } catch {
            Check $false "$name 调用失败：$($_.Exception.Message)"
        }
    }

    '--- ribbon：功能区回调（零工作簿；经 AttachLinkRibbon_TestCallback 逐个调用） ---'
    foreach ($name in $entryTable.Keys) {
        $e = $entryTable[$name]
        if ($e.mode -ne 'ribbon') { continue }
        try {
            $res = [string]$xl.Run('AttachLinkRibbon_TestCallback', $name)
            if ($res -like 'OK *') { "OK   $name（$res）" } else { Check $false "$name 回调自检返回：$res" }
        } catch {
            Check $false "$name 调用失败：$($_.Exception.Message)"
        }
    }

    '--- compile-only：会启动外部程序的入口——登记并查源码，不调用（编译由 scripts\test-compile-project.ps1 整工程编译覆盖） ---'
    foreach ($name in $entryTable.Keys) {
        $e = $entryTable[$name]
        if ($e.mode -ne 'compile-only') { continue }
        $srcBody = [string](Get-ProcBody ([IO.File]::ReadAllText($enumerated[$name], [Text.Encoding]::UTF8)) $name)
        if ($srcBody -match 'On Error') { "SKIP $name（不在探针里调用；源码带 On Error 兜底）" } else { Check $false "$name 没有 On Error 兜底（未处理的错误会弹模态框，无人值守的实例会卡死）" }
    }
    if (Test-Path (Join-Path $PSScriptRoot 'test-compile-project.ps1')) { Check $true '整工程编译脚本在：scripts\test-compile-project.ps1（compile-only 的入口由它覆盖）' } else { Check $false '缺少 scripts\test-compile-project.ps1：compile-only 的入口没有东西覆盖它们的编译' }

    '--- phase2：夹具工作簿（Core 函数安全参数路径） ---'
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $wb.SaveAs("$wbDir\main.xlsx", 51)
    # 源底稿（InsertCrossRefCore 用）
    $swb = $xl.Workbooks.Add()
    $swb.SaveAs("$base\srcwb.xlsx", 51)
    $swb.Close($false)
    $wb.Activate()
    # dist 加载项工作簿（按完整路径找；外部 COM 有时枚举不到已加载的加载项，取不到则为 $null）
    $addinWb = $null
    try {
        foreach ($w in @($xl.Workbooks)) {
            if ([string]$w.FullName -ieq $xlam) { $addinWb = $w; break }
        }
    } catch { $addinWb = $null }

    foreach ($name in $entryTable.Keys) {
        $e = $entryTable[$name]
        if ($e.mode -ne 'phase2' -and $e.mode -ne 'expect') { continue }
        try {
            $argArr = @()
            if ($e.Contains('args')) {
                # COM 方法参数须逐个展开（数组整体传入会报 DISP_E_PARAMNOTOPTIONAL）
                $argArr = @(Resolve-Args $e.args $wb $ws)
            }
            if ($e.Contains('select')) {
                # 入口要读 Selection：先选中夹具里指定的单元格
                try { [void]$ws.Range($e.select).Select() } catch { Check $false "$name 调用前选不中单元格 $($e.select)：$($_.Exception.Message)" }
            }
            $res = $null
            switch ($argArr.Count) {
                0 { $res = $xl.Run($name) }
                1 { $res = $xl.Run($name, $argArr[0]) }
                2 { $res = $xl.Run($name, $argArr[0], $argArr[1]) }
                3 { $res = $xl.Run($name, $argArr[0], $argArr[1], $argArr[2]) }
                4 { $res = $xl.Run($name, $argArr[0], $argArr[1], $argArr[2], $argArr[3]) }
                default { throw "探针表参数个数未支持：$($argArr.Count)" }
            }
            if ($e.mode -eq 'expect') {
                if ($e.Contains('like')) { $good = ([string]$res -like [string]$e.like) }
                else { $good = ($res -eq $e.value) }
                if ($good) { "OK   $name（返回 $res）" }
                else { Check $false "$name 返回「$res」，不满足期望（$($e.like)$($e.value)）" }
            } else {
                "OK   $name"
            }
        } catch {
            Check $false "$name 调用失败：$($_.Exception.Message)"
        }
    }

    '--- phase2b：同一过程的其它调用形态 ---'
    try {
        $null = $xl.Run('AttachLink_NotifyNormalizeFailure', $wb)
        "OK   AttachLink_NotifyNormalizeFailure(WB)"
    } catch {
        Check $false "AttachLink_NotifyNormalizeFailure(WB) 调用失败：$($_.Exception.Message)"
    }

    '--- modal：必然弹模态框的入口（子进程 + 超时判定已编译） ---'
    foreach ($name in $entryTable.Keys) {
        $e = $entryTable[$name]
        if ($e.mode -ne 'modal') { continue }
        $cDir = "$base\child\$name"
        $outF = "$cDir.out"; $errF = "$cDir.err"
        $proc = Start-Process powershell -PassThru -WindowStyle Hidden `
            -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"", '-Child', $name, '-ChildDir', "`"$cDir`"" `
            -RedirectStandardOutput $outF -RedirectStandardError $errF
        $exited = $proc.WaitForExit(30000)
        if ($exited) {
            $outText = [string](Get-Content $outF -Raw -ErrorAction SilentlyContinue)
            if ($outText -match 'CHILD-COMPLETED') {
                "OK   $name（子进程完成）"
            } else {
                $errText = [string](Get-Content $errF -Raw -ErrorAction SilentlyContinue)
                Check $false "$name 子进程异常：$errText"
            }
        } else {
            # 超时只有在「子进程已就绪（ready 标志已写）且仍存活（阻塞在模态框）」时才判
            # 「已编译」；否则视为卡死/崩溃，不得把无声卡死当作编译通过
            $ready = Test-Path "$cDir\child.ready"
            $alive = -not $proc.HasExited
            $cpid = [int](Get-Content "$cDir\child.pid" -ErrorAction SilentlyContinue)
            if ($cpid -gt 0) { Stop-Process -Id $cpid -Force -ErrorAction SilentlyContinue }
            Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            if ($ready -and $alive) {
                "OK   $name（已编译，阻塞在模态框，已按 PID $cpid 清理）"
            } else {
                Check $false "$name 子进程超时但未见就绪标志（ready=$ready alive=$alive，疑似卡死而非模态框）"
            }
        }
    }
}
finally {
    New-Item -ItemType File -Force -Path $sentinel | Out-Null
    try { Stop-Process -Id $killer.Id -Force -ErrorAction SilentlyContinue } catch {}
    try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
    Start-Sleep 2
}

if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）'; exit 1 }   # 失败时退出码 1（2026-12-09 复核 P3 同类）
