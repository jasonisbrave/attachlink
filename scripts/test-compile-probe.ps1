# =====================================================================
# AttachLink 逐入口编译探针（长期回归工具）
# ---------------------------------------------------------------------
# 背景（WORKLOG 第六坑）：VBA 按需编译只编译被调过程——构建自检
# （AttachLink_SelfTest）通过不代表其他入口可编译。本脚本从
# src\AttachLink.bas、src\AttachLinkRibbon.bas 枚举全部 Public Sub/Function，逐入口经
# Application.Run 调用一次；任何编译错误（用户定义类型未定义、
# 重名、语法错误等）都会在该入口暴露。
#
# ★ 新增公开过程必须同步登记到下方 $entryTable（脚本会校验
#   「源码枚举 ↔ 登记表」一致，缺登记即 FAIL）。
#
# 运行形态：
#   - phase1：零活动工作簿（UI 包装在 ActiveWorkbook Is Nothing 处早退）
#   - phase2：带已保存夹具工作簿（Core 函数给安全参数，走早退/失败串路径）
#   - modal ：必然弹模态框的入口（ClearSelection/RenameLink）——子进程
#             运行，超时即证明「已编译、阻塞在对话框」，按 PID 清理
#   - noexec：有外部副作用、或实参只能由 Excel 在回调时传入的公开过程——不在这里
#             调用，靠 test-compile-project.ps1 的整工程编译覆盖（v1.7.1 新增）
#   - phase3：清除链接的真实行为（2026-12-08 council E）：整表受保护时前置拒绝；
#             确认框点「是」后成组选区的链接全部清掉、格式恢复、结尾汇总计数
# v1.7.1 起同时枚举 src\AttachLink.bas 与 src\AttachLinkRibbon.bas 两个标准模块。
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
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
$ribSrc = Join-Path $PSScriptRoot '..\src\AttachLinkRibbon.bas'
if (-not (Test-Path $xlam)) { throw "未找到 $xlam，请先运行 build\build.ps1。" }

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
        'AttachLink_ClearSelection' { $xl.Run('AttachLink_ClearSelection') }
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
#           NODIR=不存在目录  OUTSIDE=附件夹外路径  其余为字面字符串
# ---------------------------------------------------------------------
$entryTable = [ordered]@{
    'Auto_Open'                       = @{ mode = 'phase1' }
    'AttachLink_Initialize'           = @{ mode = 'phase1' }
    'AttachLink_EnsureMenu'           = @{ mode = 'phase1' }
    'AttachLink_Insert'               = @{ mode = 'phase1' }
    'AttachLink_BuildIndex'           = @{ mode = 'phase1' }
    'AttachLink_Repair'               = @{ mode = 'phase1' }
    'AttachLink_InsertFolder'         = @{ mode = 'phase1' }
    'AttachLink_DeleteAttachment'     = @{ mode = 'phase1' }
    'AttachLink_InsertCrossRef'       = @{ mode = 'phase1' }
    # 2026-12-09 评审会：底稿引用取得 / 关闭目标底稿（回归见 scripts\test-crossref-open.ps1）
    'AttachLink_TargetOpenState'      = @{ mode = 'phase2'; args = @('SRCXLSX') }   # O-07：纯判定（本套件只跑 phase2，expect 模式这里不支持）
    'AttachLink_OpenSameNameWorkbook' = @{ mode = 'phase2'; args = @('SRCXLSX') }   # R3：同名且已打开的那一本（没有就返回 Nothing）
    'AttachLink_OpenTargetReadOnly'   = @{ mode = 'noexec' }   # ByRef 输出只能由 Excel 传入
    'AttachLink_CloseTarget'          = @{ mode = 'phase2'; args = @('WB', 'BOOL:False') }   # openedByUs=False：空操作
    'AttachLink_TestOpenTarget'       = @{ mode = 'phase2'; args = @('SRCXLSX', 'BOOL:True') }   # 只读打开夹具后立刻关闭
    'AttachLink_SnapshotWorkbooks'    = @{ mode = 'phase2' }   # 只读枚举已打开工作簿（返回 Collection，宿主忽略返回值）
    'AttachLink_WasOpenBefore'        = @{ mode = 'noexec' }   # 第二形参是 Collection，只能由 VBA 传入
    'CrossRefObtainTarget'            = @{ mode = 'noexec' }   # 四个 ByRef 输出，只能由界面流程 / 测试钩子传入
    'CrossRefFinishInsert'            = @{ mode = 'noexec' }   # 同上（ByRef summary），会关副本、激活宿主并写入
    'AttachLink_TestCrossRefFlow'     = @{ mode = 'phase2'; args = @('SRCXLSX', 'STR:Sheet1', 'RANGE2') }   # 真实流程钩子：取目标 → 关副本 → 回到宿主 → 写入 J2
    'AttachLink_ArchiveMigrate'       = @{ mode = 'phase1' }
    'AttachLink_UpdateVersion'        = @{ mode = 'phase1' }
    'AttachLink_SelfTest'             = @{ mode = 'phase1' }
    'AttachLink_GetVersion'           = @{ mode = 'phase1' }
    'AttachLink_ClearSelection'       = @{ mode = 'modal' }
    'AttachLink_RenameLink'           = @{ mode = 'modal' }
    'AttachLink_BuildIndexCore'       = @{ mode = 'phase2'; args = @('WB') }
    'NormalizeAttachmentLinks'        = @{ mode = 'phase2'; args = @('WB') }
    'AttachLink_InsertCore'           = @{ mode = 'phase2'; args = @('SRCFILE', 'RANGE') }
    'AttachLink_RepairCore'           = @{ mode = 'phase2'; args = @('WB', 'NODIR') }
    'AttachLink_InsertFolderCore'     = @{ mode = 'phase2'; args = @('NODIR') }
    'AttachLink_InsertCrossRefCore'   = @{ mode = 'phase2'; args = @('SRCXLSX', 'STR:Sheet1', 'RANGE2') }
    'AttachLink_DeleteAttachmentCore' = @{ mode = 'phase2'; args = @('WB', 'STR:A1|Sheet1', 'OUTSIDE') }
    'AttachLink_ArchiveMigrateCore'   = @{ mode = 'phase2'; args = @('NODIR') }
    'AttachLink_RenameDiag'           = @{ mode = 'phase2'; args = @('STR:probe') }
    'AttachLink_GetHashCount'         = @{ mode = 'phase2' }
    'AttachLink_ResetHashCount'       = @{ mode = 'phase2' }
    'AttachLink_HashEngine'           = @{ mode = 'phase2'; args = @('SRCFILE', 'NUM:0') }   # R4：engine 0=生产分派（对夹具源文件安全）
    'AttachLink_HashEngineState'      = @{ mode = 'phase2' }   # R4：capi/win64 状态
    'AttachLink_TestCapiState'        = @{ mode = 'phase2'; args = @('NUM:0') }   # R4：CAPI 状态测试钩子归零（下次使用重新自检）
    'AttachLink_GetProgressCount'     = @{ mode = 'phase2' }
    'AttachLink_ResetProgressCount'   = @{ mode = 'phase2' }
    'AttachLink_NotifyNormalizeFailure' = @{ mode = 'phase2' }   # 无参形态；带 WB 形态见 phase2b
    'AttachLink_TestRepointFail'      = @{ mode = 'phase2'; args = @('NUM:0') }   # 测试钩子归零（生产语义）
    'AttachLink_TestSetSnapshotFail'  = @{ mode = 'phase2'; args = @('BOOL:False') }   # 快照强制失败；复位传 False
    'AttachLink_TestSetSnapshotDrop'  = @{ mode = 'phase2'; args = @('NUM:0') }   # 快照漏掉第 n 本；复位传 0
    'AttachLink_TestSetSkipAlias'     = @{ mode = 'phase2'; args = @('BOOL:False') }   # 跳过别名查找；复位传 False
    'AttachLink_TestSetElevatedAnswer' = @{ mode = 'phase2'; args = @('NUM:0') }   # 提权提示代答（0=真弹框）；同时清零写入计数
    'AttachLink_TestElevatedClipWrites' = @{ mode = 'phase2' }   # 代答为「是」时的写入计数（不真的写剪贴板）
    'AttachLink_TestElevatedNotice'   = @{ mode = 'noexec' }   # 真跑提权提示会弹框；代答置位后由 test-ribbon 驱动
    'AttachLink_TestCancelInFolder'   = @{ mode = 'phase2'; args = @('NUM:0') }   # O-06 嵌套取消钩子归零
    'AttachLink_TestReentryProbe'     = @{ mode = 'phase2' }   # O-06 重入演练置位（生产不调用）
    'AttachLink_TestReentrySeen'      = @{ mode = 'phase2' }   # O-06 重入拦截结果读取
    'AttachLink_TestThrowAtInsert'    = @{ mode = 'phase2'; args = @('NUM:0') }   # V2 包装器兜底注入归零
    'AttachLink_TestGrowAfterCopy'    = @{ mode = 'phase2'; args = @('NUM:0') }   # V11b 复制后源增长注入归零
    'AttachLink_TestWebPathGate'      = @{ mode = 'phase2'; args = @('STR:https://example.test/wb.xlsx') }   # V10 网页闸
    'AttachLink_FolderNoticeNeeded'   = @{ mode = 'phase2'; args = @('STR:C:\no-such-attach-dir', 'STR:insert') }   # R5：附件夹提示去重判定（无对话框）
    'AttachLink_FolderNoticeMark'     = @{ mode = 'phase2'; args = @('STR:C:\no-such-attach-dir', 'STR:insert') }   # R5：登记某入口对某附件夹已提示
    'AttachLink_FolderNoticeReset'    = @{ mode = 'phase2' }   # R5：清空提示记录
    'AttachLink_UpdateVersionCore'    = @{ mode = 'phase2'; args = @('ATTFILE', 'SRCFILE') }   # N-07：未登记基线 → 安全早退
    # ---- v1.7.1：功能区「检查更新」与在位标记（纯函数给安全参数；有副作用的见 noexec） ----
    'AttachLink_BeaconState'           = @{ mode = 'phase1' }   # 读在位标记计数，无副作用
    'AttachLink_UpdateInstallerPath'  = @{ mode = 'phase1' }   # 只拼路径
    'AttachLink_UpdateInstallerPresent' = @{ mode = 'phase2'; args = @('NODIR') }   # 不存在的路径 → False
    'AttachLink_UpdateCommand'         = @{ mode = 'phase2'; args = @('STR:C:\no-such-dir\AttachLinkSetup.exe') }   # 只拼命令行
    'AttachLink_CheckUpdateCore'       = @{ mode = 'phase2'; args = @('NODIR', 'STR:plan') }   # plan 形态：只返回方案，不启动任何东西
    'AttachLink_CheckUpdate'           = @{ mode = 'noexec' }   # 会启动安装器副本或打开发布页（有外部副作用）
    'AttachLink_IsExcelElevated'       = @{ mode = 'phase2' }   # 只读查询当前进程是否以管理员身份运行（IsUserAnAdmin）
    'AttachLink_CopyToClipboard'       = @{ mode = 'noexec' }   # 写系统剪贴板（有外部副作用）
    'AttachLink_UpdateStatusTest'      = @{ mode = 'phase2' }   # 只写状态栏文字并挂一次性计时（Auto_Close 会取消）
    'AttachLink_UpdateStatusClear'     = @{ mode = 'phase1' }   # 清状态栏文字
    'AttachLink_UpdateStatusCancel'    = @{ mode = 'phase1' }   # 取消可能存在的计时
    # ---- v1.7.3：2.0 拾取单元格移植过来的公有辅助（源文件第 8 节） ----
    'AttachLink_WorkbookByAliasPath'  = @{ mode = 'phase2'; args = @('SRCXLSX') }   # 只按已打开工作簿的短名匹配；夹具没开着 → Nothing
    'AttachLink_PathMatchesWorkbook'  = @{ mode = 'phase2'; args = @('SRCXLSX', 'WB') }
    'AttachLink_SameNameWorkbook'     = @{ mode = 'phase2'; args = @('SRCXLSX') }
    'AttachLink_ConflictNote'         = @{ mode = 'phase2'; args = @('SRCXLSX', 'WB') }
    'AttachLink_TestSetCloudAttrs'    = @{ mode = 'noexec' }   # 会改变云属性判定钩子，只由 test-cellref 驱动并复位
    'AttachLink_CloudHintForPath'     = @{ mode = 'phase2'; args = @('SRCFILE') }   # 本地文件 → 空串
    'AttachLink_CloudRefusalNote'     = @{ mode = 'phase2'; args = @('SRCFILE') }
    # ---- v1.7.1：功能区模块（AttachLinkRibbon.bas） ----
    'AttachLinkRibbon_OnLoad'          = @{ mode = 'noexec' }   # 实参是 Excel 回调时传入的功能区对象
    'AttachLinkRibbon_OnAction'        = @{ mode = 'noexec' }   # 同上（经 TestCallback 的假控件路径覆盖，见 phase2b）
    'AttachLinkRibbon_GetEnabled'      = @{ mode = 'noexec' }   # 同上，且第二个形参是 ByRef
    'AttachLinkRibbon_IsEditable'      = @{ mode = 'phase2'; args = @('WB') }   # 夹具工作簿 → True
    'AttachLinkRibbon_HasControl'      = @{ mode = 'phase2'; args = @('STR:AttachLink.InsertFiles') }
    'AttachLinkRibbon_Refresh'         = @{ mode = 'phase1' }
    'AttachLinkRibbon_SelfTest'        = @{ mode = 'phase1' }
    'AttachLinkRibbon_TestCallback'    = @{ mode = 'phase2'; args = @('STR:AttachLinkRibbon_SelfTest') }
    # ---- v1.7.3：拾取相关的动态回调（会改拾取状态 / ByRef 回填） ----
    'AttachLinkRibbon_OnToggle'        = @{ mode = 'noexec' }
    'AttachLinkRibbon_GetLabel'        = @{ mode = 'noexec' }
    'AttachLinkRibbon_GetScreentip'    = @{ mode = 'noexec' }
    'AttachLinkRibbon_GetSupertip'     = @{ mode = 'noexec' }
    'AttachLinkRibbon_GetPressed'      = @{ mode = 'noexec' }
    'Auto_Close'                      = @{ mode = 'phase2' }   # 最后：注销在位标记、快捷键与状态栏计时
}

# ---- 源码枚举 ↔ 登记表一致性（两个标准模块） ----
$enumerated = @{}
foreach ($f in @($basSrc, $ribSrc)) {
    $src = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8)
    foreach ($m in [regex]::Matches($src, '(?m)^\s*Public\s+(?:Sub|Function)\s+([A-Za-z0-9_]+)')) {
        $enumerated[$m.Groups[1].Value] = $true
    }
}
$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
$unregistered = @($enumerated.Keys | Where-Object { -not $entryTable.Contains($_) } | Sort-Object)
Check ($unregistered.Count -eq 0) ('源码里的公开过程（{0} 个）全部登记到探针表' -f $enumerated.Count)
foreach ($name in $unregistered) { "      未登记：$name（新增公开过程必须同步登记）" }
$ghost = @($entryTable.Keys | Where-Object { -not $enumerated.Contains($_) })
Check ($ghost.Count -eq 0) '探针表登记的过程在源码里都还存在（删除公开过程时请同步清理登记表）'
foreach ($name in $ghost) { "      登记表里已不存在：$name" }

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
            '^SRCFILE$' { $out += "$base\srcfile.pdf" }
            '^SRCXLSX$' { $out += "$base\srcwb.xlsx" }
            '^NODIR$'   { $out += "$base\no-such-dir" }
            '^OUTSIDE$' { $out += "$base\outside.pdf" }
            '^ATTFILE$' { $out += "$attDir\probe-outside-target.pdf" }
            '^STR:(.*)$' { $out += $Matches[1] }
            '^NUM:(\d+)$' { $out += [long]$Matches[1] }
            '^BOOL:(True|False)$' { $out += ($Matches[1] -eq 'True') }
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

    '--- phase2：夹具工作簿（Core 函数安全参数路径） ---'
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $wb.SaveAs("$wbDir\main.xlsx", 51)
    # 源底稿（InsertCrossRefCore 用）
    $swb = $xl.Workbooks.Add()
    $swb.SaveAs("$base\srcwb.xlsx", 51)
    $swb.Close($false)
    $wb.Activate()

    foreach ($name in $entryTable.Keys) {
        $e = $entryTable[$name]
        if ($e.mode -ne 'phase2') { continue }
        try {
            if ($e.Contains('args')) {
                # COM 方法参数须逐个展开（数组整体传入会报 DISP_E_PARAMNOTOPTIONAL）
                $argArr = @(Resolve-Args $e.args $wb $ws)
                switch ($argArr.Count) {
                    1 { $null = $xl.Run($name, $argArr[0]) }
                    2 { $null = $xl.Run($name, $argArr[0], $argArr[1]) }
                    3 { $null = $xl.Run($name, $argArr[0], $argArr[1], $argArr[2]) }
                    default { throw "探针表参数个数未支持：$($argArr.Count)" }
                }
            } else {
                $null = $xl.Run($name)
            }
            "OK   $name"
        } catch {
            Check $false "$name 调用失败：$($_.Exception.Message)"
        }
    }

    '--- phase2b：同一过程的其它调用形态（T14/T8 新增签名） ---'
    try {
        # BuildIndexCore 带 cancelAfter：夹具仅 1 个链接，钩子（=2）不触发 → 正常完成
        $null = $xl.Run('AttachLink_BuildIndexCore', $wb, 2)
        "OK   AttachLink_BuildIndexCore(WB, cancelAfter=2)"
    } catch {
        Check $false "AttachLink_BuildIndexCore(WB, cancelAfter) 调用失败：$($_.Exception.Message)"
    }
    try {
        $null = $xl.Run('AttachLink_NotifyNormalizeFailure', $wb)
        "OK   AttachLink_NotifyNormalizeFailure(WB)"
    } catch {
        Check $false "AttachLink_NotifyNormalizeFailure(WB) 调用失败：$($_.Exception.Message)"
    }
    # v1.7.1：功能区回调经 TestCallback 的假控件路径各走一次（OnAction → Case Else；GetEnabled 两个形参都被赋值）
    foreach ($form in @(
            @('AttachLinkRibbon_OnAction'),
            @('AttachLinkRibbon_GetEnabled', 'AttachLink.CheckUpdate'),
            @('AttachLinkRibbon_GetEnabled', 'AttachLink.InsertFiles'),
            @('AttachLinkRibbon_HasControl', 'AttachLink.BuildIndex'))) {
        try {
            if ($form.Count -eq 1) { $r = [string]$xl.Run('AttachLinkRibbon_TestCallback', $form[0]) }
            else { $r = [string]$xl.Run('AttachLinkRibbon_TestCallback', $form[0], $form[1]) }
            Check ($r.StartsWith('OK ')) ("AttachLinkRibbon_TestCallback（{0}）走通真实回调：{1}" -f ($form -join ', '), $r)
        } catch {
            Check $false ("AttachLinkRibbon_TestCallback（{0}）调用失败：{1}" -f ($form -join ', '), $_.Exception.Message)
        }
    }

    '--- noexec：不在探针里调用的公开过程（由整工程编译 test-compile-project.ps1 覆盖） ---'
    foreach ($name in $entryTable.Keys) {
        if ($entryTable[$name].mode -eq 'noexec') { "SKIP $name（有外部副作用 / 实参只能由 Excel 传入）" }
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

    '--- phase3：清除链接的真实行为（council E 2026-12-08）：整表保护前置 + 确认后清除 ---'
    # 只对「清除链接」的确认框点「是」（删的只是链接、不动文件，安全）；其它对话框一律关闭（等同取消）
    if (-not ('WP.Dlg3' -as [type])) {
Add-Type -TypeDefinition @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
namespace WP {
  public class Dlg3 {
    public delegate bool EnumProc(IntPtr h, IntPtr lp);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lp);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string t);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    public static List<IntPtr> Dialogs(uint pid) {
      var res = new List<IntPtr>();
      EnumWindows((h, lp) => { uint p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h)) { var sb = new StringBuilder(64); GetClassName(h, sb, 64); if (sb.ToString() == "#32770") res.Add(h); } return true; }, IntPtr.Zero);
      return res;
    }
    public static string Body(IntPtr h) {
      var sb = new StringBuilder(2048); var all = new StringBuilder();
      IntPtr c = IntPtr.Zero;
      while ((c = FindWindowEx(h, c, "Static", null)) != IntPtr.Zero) { GetWindowText(c, sb, 2048); all.Append(sb.ToString()).Append(" "); }
      return all.ToString();
    }
    public static IntPtr Button(IntPtr h, string prefix) {
      IntPtr c = IntPtr.Zero, hit = IntPtr.Zero;
      while ((c = FindWindowEx(h, c, "Button", null)) != IntPtr.Zero) { var sb = new StringBuilder(64); GetWindowText(c, sb, 64); if (sb.ToString().StartsWith(prefix)) hit = c; }
      return hit;
    }
    public static void Yes(IntPtr h) { var b = Button(h, "是"); if (b != IntPtr.Zero) SendMessage(b, 0x00F5, IntPtr.Zero, IntPtr.Zero); }
    public static void Close(IntPtr h) { PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); }
  }
}
"@
    }
    $p3 = "$base\p3"
    $att3 = Join-Path $p3 $attach
    New-Item -ItemType Directory -Force -Path $att3 | Out-Null
    Set-Content (Join-Path $att3 'a.pdf') -Value 'p3-a'
    Set-Content (Join-Path $att3 'b.pdf') -Value 'p3-b'
    $wb3 = $xl.Workbooks.Add()
    $s1 = $wb3.Worksheets.Item(1); $s1.Name = 'Clr1'
    $s2 = $wb3.Worksheets.Add(); $s2.Name = 'Clr2'
    $null = $s1.Hyperlinks.Add($s1.Range('B2'), ($attach + '\a.pdf'), '', 'a')
    $null = $s2.Hyperlinks.Add($s2.Range('B2'), ($attach + '\b.pdf'), '', 'b')
    $wb3.SaveAs("$p3\p3.xlsx", 51)
    $s2.Protect()
    $wb3.Activate()

    $answer = {
        param($xlPid, $stopFile, $logFile)
        $log = New-Object System.Collections.Generic.List[string]
        $utf8 = New-Object System.Text.UTF8Encoding($true)
        $t0 = [DateTime]::Now
        while (([DateTime]::Now - $t0).TotalSeconds -lt 40) {
            if ([IO.File]::Exists($stopFile)) { break }
            foreach ($h in [WP.Dlg3]::Dialogs($xlPid)) {
                $body = [WP.Dlg3]::Body($h)
                if ($body -match '是否继续') { [WP.Dlg3]::Yes($h); $log.Add('YES ' + ($body -replace '\s+', ' ')) }
                else { $log.Add('SHOW ' + ($body -replace '\s+', ' ')); [WP.Dlg3]::Close($h) }
            }
            try { [IO.File]::WriteAllLines($logFile, $log, $utf8) } catch {}
            Start-Sleep -Milliseconds 80
        }
        try { [IO.File]::WriteAllLines($logFile, $log, $utf8) } catch {}
    }
    function Run-Answered([scriptblock]$answer, [string]$tag) {
        $stopF = "$p3\$tag.stop"; $logF = "$p3\$tag.log"
        Remove-Item $stopF, $logF -Force -ErrorAction SilentlyContinue
        $rp = [powershell]::Create()
        $null = $rp.AddScript($answer).AddArgument($xlPid).AddArgument($stopF).AddArgument($logF)
        $h = $rp.BeginInvoke()
        try { $null = $xl.Run('AttachLink_ClearSelection') }
        finally {
            New-Item -ItemType File -Force -Path $stopF | Out-Null
            try { $null = $rp.EndInvoke($h) } catch {}
            $rp.Dispose()
        }
        $lines = @()
        if (Test-Path -LiteralPath $logF) { $lines = @(Get-Content -LiteralPath $logF -Encoding UTF8) }
        return $lines
    }
    $s1.Select(); $null = $s2.Select($false)
    $null = $s1.Range('B2').Select()
    $logA = @(Run-Answered $answer 'prot')
    Check (@($logA | Where-Object { $_ -match '请先撤销工作表保护' }).Count -ge 1) 'E-2 整表受保护（混合选区）→ 提示「请先撤销工作表保护」，不进入半完成'
    Check ($s1.Range('B2').Hyperlinks.Count -eq 1 -and $s2.Range('B2').Hyperlinks.Count -eq 1) 'E-2 被拒绝时两边的链接都没动'
    $s2.Unprotect()
    $s1.Select(); $null = $s2.Select($false)
    $null = $s1.Range('B2').Select()
    $logB = @(Run-Answered $answer 'clear')
    Check (@($logB | Where-Object { $_ -match '是否继续' }).Count -ge 1) 'E-1 确认框出现'
    Check ($s1.Range('B2').Hyperlinks.Count -eq 0 -and $s2.Range('B2').Hyperlinks.Count -eq 0) 'E-1 确认后两张表的链接都清掉（成组选区）'
    Check ([int]$s1.Range('B2').Font.Underline -eq -4142) 'E-1 清除后单元格字体恢复为无下划线（默认）'
    Check (@($logB | Where-Object { $_ -match '已清除 2 个附件链接' }).Count -ge 1) 'E-1 结尾汇总「已清除 2 个附件链接」（不静默吞错）'
    $wb3.Saved = $true
}
finally {
    New-Item -ItemType File -Force -Path $sentinel | Out-Null
    try { Stop-Process -Id $killer.Id -Force -ErrorAction SilentlyContinue } catch {}
    try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
    Start-Sleep 2
}

if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）'; exit 1 }   # 失败时退出码 1（2026-12-09 复核 P3 同类）
