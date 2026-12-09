# =====================================================================
# AttachLink v1.7.1 回归：入口迁移后的在位标记（Excel）+ WPS 表格右键菜单
# 结构（静态）+ 功能区分发覆盖 + 附件夹前置提示去重 + 前置检查位置静态守卫
# ---------------------------------------------------------------------
# 背景：v1.7.1 起 Excel 下的右键菜单整体迁移到功能区，Cell 命令栏上只留一个
#       不可见的在位标记给看门狗判定；WPS 表格没有功能区，右键菜单原样保留。
# 覆盖：
#   1  Excel：AttachLink_Initialize 后 Cell 命令栏上恰有 1 个带 MENU_TAG 的控件，
#      它不可见、没有标题、没有 OnAction；命令栏上没有任何可见的、带标题的或
#      指向 AttachLink 过程的菜单项（右键菜单不再出现）
#   2  Excel：外部删掉标记后，AttachLink_EnsureMenu 不会补出菜单（Excel 下直接
#      返回，死菜单交给看门狗）；再跑 AttachLink_Initialize 标记恢复；Auto_Close
#      后标记清除
#   3  WPS 表格（静态）：RegisterMenu 按宿主分流；RegisterContextMenu 保留 v1.7.0
#      的菜单结构（一级 4 项 + 「附件管理」弹出式 5 项，全部临时控件）和 9 个入口
#   4  功能区分发（静态）：右键菜单 9 个入口在 AttachLinkRibbon_OnAction 里都有分发
#      （真实点击见 test-ribbon.ps1 -Visible）
#   5  提示记录：同入口二次不提示、异入口各自提示一次、路径大小写不敏感、
#      Reset 后恢复提示
#   6  静态守卫：AttachLink_InsertCrossRef 过程体内 EnsureAttachDirPrompted
#      恰好一次且位于 Application.FileDialog 之前（选区校验之后）；
#      另两个入口各恰好一次；旧单变量记录 lastNotifiedAttachDir 已移除
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-crossref-menu.ps1
# 期望末行：RESULT: PASS
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
$ErrorActionPreference = 'Stop'
$base = Join-Path $env:TEMP 'opencode\crossrefmenutest17'
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
$ribSrc = Join-Path $PSScriptRoot '..\src\AttachLinkRibbon.bas'
if (-not (Test-Path $xlam)) { throw "未找到 $xlam，请先运行 build\build.ps1。" }

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $base | Out-Null

# ---- 静态守卫（先于 Excel 起实例，守卫失败也不拉 Excel） ----
'--- 0) 静态守卫：EnsureAttachDirPrompted 位置与次数 ---'
$src = [IO.File]::ReadAllText($basSrc, [Text.Encoding]::UTF8)
$rib = [IO.File]::ReadAllText($ribSrc, [Text.Encoding]::UTF8)
function Get-ProcBody($text, $name) {
    # 签名允许跨行（VBA 用 " _" 续行）：括号内不限行数，只要求括号不嵌套
    $m = [regex]::Match($text, '(?ms)^(Public |Private )?(Sub|Function) ' + $name + '\s*\([^()]*\).*?^End (Sub|Function)')
    if (-not $m.Success) { throw "源码中未找到过程 $name" }
    return $m.Value
}
$bodyInsert = Get-ProcBody $src 'AttachLink_Insert'
$bodyFolder = Get-ProcBody $src 'AttachLink_InsertFolder'
$bodyCross  = Get-ProcBody $src 'AttachLink_InsertCrossRef'
Check ([regex]::Matches($bodyCross, 'EnsureAttachDirPrompted').Count -eq 1)  '底稿引用：EnsureAttachDirPrompted 恰好一次'
Check ([regex]::Matches($bodyInsert, 'EnsureAttachDirPrompted').Count -eq 1) '插入附件：EnsureAttachDirPrompted 恰好一次'
Check ([regex]::Matches($bodyFolder, 'EnsureAttachDirPrompted').Count -eq 1) '插入文件夹：EnsureAttachDirPrompted 恰好一次'
Check ($bodyCross.IndexOf('EnsureAttachDirPrompted') -ge 0 -and `
       $bodyCross.IndexOf('EnsureAttachDirPrompted') -lt $bodyCross.IndexOf('Application.FileDialog')) `
      '底稿引用：检查位于 Application.FileDialog 之前'
Check ($bodyCross.IndexOf('EnsureAttachDirPrompted') -gt $bodyCross.IndexOf('TypeName(Selection)')) `
      '底稿引用：检查位于选区校验之后'
Check ($bodyCross.Contains('"crossref"'))               '底稿引用：入口标识为 crossref'
Check (-not $src.Contains('lastNotifiedAttachDir'))     '全模块：旧单变量记录 lastNotifiedAttachDir 已移除'
# 2026-12-09 评审会：别名路径下 Open 交回的是用户已打开的那一本 —— 界面与测试钩子
# 必须共用同一段取得 / 关闭 / 恢复 / 写入代码，否则把界面改回无条件 Close 时测试发现不了
$bodyObtain = Get-ProcBody $src 'CrossRefObtainTarget'
$bodyFinish = Get-ProcBody $src 'CrossRefFinishInsert'
$bodyHook   = Get-ProcBody $src 'AttachLink_TestCrossRefFlow'
$bodyTarget = Get-ProcBody $src 'AttachLink_OpenTargetReadOnly'
$bodyMigrate = Get-ProcBody $src 'ArchiveMigrateCoreInner'
Check ([regex]::Matches($bodyHook, 'CrossRefObtainTarget\b').Count -eq 1 -and `
       [regex]::Matches($bodyHook, 'CrossRefFinishInsert\b').Count -eq 1) `
      '底稿引用：测试钩子调用界面的同一段取得 / 写入过程'
$iClean = $bodyCross.IndexOf('CleanupTarget:')
$closeHits = [regex]::Matches($bodyCross, 'AttachLink_CloseTarget\b')
Check ([regex]::Matches($bodyCross, '\.Close\b').Count -eq 0 -and `
       $iClean -ge 0 -and $closeHits.Count -ge 1 -and `
       ($closeHits | ForEach-Object { $_.Index } | Measure-Object -Minimum).Minimum -gt $iClean) `
      '底稿引用：入口自己不 Close，只有取消 / 异常清理才调共用关闭过程（只关自己打开的）'
Check ($bodyFinish.IndexOf('AttachLink_CloseTarget') -ge 0 -and `
       $bodyFinish.IndexOf('AttachLink_CloseTarget') -lt $bodyFinish.IndexOf('hostWb.Activate')) `
      '底稿引用：先关临时副本，再恢复宿主底稿'
Check ($bodyFinish.Contains('FlattenSelection(hostCells)')) '底稿引用：写入用入口保存的宿主选区'
Check ($bodyObtain.Contains('targetWb Is hostWb'))          '底稿引用：按对象身份拦截「引用当前底稿自身」（别名写法绕过字符串比对）'
Check ([regex]::Matches($bodyTarget, 'Workbooks\.Open\b').Count -eq 1 -and `
       $bodyTarget.IndexOf('AttachLink_SnapshotWorkbooks') -ge 0 -and `
       $bodyTarget.IndexOf('AttachLink_SnapshotWorkbooks') -lt $bodyTarget.IndexOf('Workbooks.Open') -and `
       $bodyTarget.IndexOf('AttachLink_WasOpenBefore') -gt $bodyTarget.IndexOf('Workbooks.Open')) `
      '底稿引用：打开前拍快照，按对象身份判定是不是自己打开的'
Check ($bodyMigrate.IndexOf('AttachLink_SnapshotWorkbooks') -ge 0 -and `
       $bodyMigrate.IndexOf('AttachLink_SnapshotWorkbooks') -lt $bodyMigrate.IndexOf('AttachLink_WasOpenBefore')) `
      '归档迁移：同样按对象身份判定（别名写法经 Open 拿到的用户底稿不关）'

# ---- WPS 表格右键菜单（静态）：结构与入口原样保留，按宿主分流 ----
'--- 1) WPS 表格右键菜单（静态）：RegisterMenu 分流 + RegisterContextMenu 结构 ---'
$bodyDispatch = Get-ProcBody $src 'RegisterMenu'
$bodyMenu = Get-ProcBody $src 'RegisterContextMenu'
$bodyEnsure = Get-ProcBody $src 'AttachLink_EnsureMenu'
$bodyInit   = Get-ProcBody $src 'AttachLink_Initialize'
$bodyClose  = Get-ProcBody $src 'Auto_Close'
$iw = $bodyDispatch.IndexOf('If IsWpsHost() Then')
Check ($iw -ge 0 -and $bodyDispatch.IndexOf('RegisterContextMenu adding') -gt $iw -and `
       $bodyDispatch.IndexOf('Else') -gt $iw -and $bodyDispatch.IndexOf('RegisterBeacon adding') -gt $bodyDispatch.IndexOf('Else')) `
      'RegisterMenu：WPS 表格走 RegisterContextMenu，否则走 RegisterBeacon'
Check ($bodyDispatch.Contains('On Error Resume Next')) 'RegisterMenu：容错，建不出标记也不让初始化失败'
Check ([regex]::IsMatch($bodyEnsure, 'If Not IsWpsHost\(\) Then Exit Sub') -and `
       $bodyEnsure.IndexOf('IsWpsHost()') -lt $bodyEnsure.IndexOf('RegisterMenu True')) `
      'AttachLink_EnsureMenu：非 WPS 直接返回（Excel 下不补可见菜单）'
Check ($bodyInit.Contains('RegisterMenu True'))  'AttachLink_Initialize：同步登记标记（不依赖功能区 onLoad）'
Check ($bodyClose.Contains('RegisterMenu False')) 'Auto_Close：撤销标记'
$other = [regex]::Matches($src, '(?m)^\s*(?!Private Sub )\w*\s*RegisterContextMenu\b').Count
Check ($other -eq 1) 'RegisterContextMenu 只由 RegisterMenu 调用（此外只有它自己的声明）'
$expCap = @('插入附件链接（可多选）', '插入文件夹引用', '插入底稿引用', '归档迁移（批量）', '附件管理',
            '附件清单 / 体检', '附件断链修复', '附件版本更新', '重命名链接显示名', '附件删除（删链接+文件）')
$expOa  = @('AttachLink_Insert', 'AttachLink_InsertFolder', 'AttachLink_InsertCrossRef', 'AttachLink_ArchiveMigrate',
            'AttachLink_BuildIndex', 'AttachLink_Repair', 'AttachLink_UpdateVersion', 'AttachLink_RenameLink', 'AttachLink_DeleteAttachment')
$caps = @([regex]::Matches($bodyMenu, '\.Caption\s*=\s*"([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
$oas  = @([regex]::Matches($bodyMenu, '\.OnAction\s*=\s*"([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
"    WPS 菜单标题: $($caps -join ' | ')"
$capOk = ($caps.Count -eq $expCap.Count)
if ($capOk) { for ($i = 0; $i -lt $expCap.Count; $i++) { if ($caps[$i] -ne $expCap[$i]) { $capOk = $false } } }
Check $capOk 'WPS 菜单：一级 4 项 + 「附件管理」+ 子菜单 5 项，标题与顺序同 v1.7.0'
$oaOk = ($oas.Count -eq $expOa.Count)
if ($oaOk) { for ($i = 0; $i -lt $expOa.Count; $i++) { if ($oas[$i] -ne $expOa[$i]) { $oaOk = $false } } }
Check $oaOk 'WPS 菜单：9 个入口的 OnAction 同 v1.7.0'
Check ($bodyMenu.Contains('Controls.Add(10, , , 5, True)')) 'WPS 菜单：「附件管理」是弹出式（Type 10）'
$nAdd = [regex]::Matches($bodyMenu, 'Controls\.Add\(').Count
$nTmp = [regex]::Matches($bodyMenu, ', True\)').Count
Check ($nAdd -eq 10 -and $nTmp -eq 10) "WPS 菜单：10 个控件全部是临时控件（不进命令栏缓存）"
Check ([regex]::Matches($bodyMenu, '(?m)^\s*(btn|pop|subBtn)\.Tag = MENU_TAG\s*$').Count -eq 10) 'WPS 菜单：10 个控件都带 MENU_TAG'
Check (([regex]::Matches($bodyMenu, '\.Enabled\s*=|\.Visible\s*=|\.State\s*=')).Count -eq 0) 'WPS 菜单：没有条件启用或状态项'

# ---- 功能区分发（静态）：9 个旧入口都能从功能区到达 ----
'--- 2) 功能区分发（静态）：9 个旧入口都有分发 ---'
$bodyOnAction = Get-ProcBody $rib 'AttachLinkRibbon_OnAction'
foreach ($e in $expOa) {
    Check ([regex]::IsMatch($bodyOnAction, '(?m)^\s*Case ID_\w+:\s+If GuardEditable\(\) Then ' + [regex]::Escape($e) + '\s*$')) "AttachLinkRibbon_OnAction 里有 $e"
}

# ---- Excel 实例（隐藏）。本机若装着同名加载项，COM 新建的隐藏实例不会装载它；这里把产物
#      复制成独一无二的文件名再打开，所有调用都带上文件名限定，绝不会打到别的副本 ----
Add-Type -Namespace WM -Name U32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$copyName = 'AttachLink17x.xlam'
$copy = Join-Path $base $copyName
Copy-Item -LiteralPath $xlam -Destination $copy -Force
$q = "'$copyName'!"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$procId = 0
[void][WM.U32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
"Excel PID: $procId"
$null = $xl.Workbooks.Open($copy)
# v1.6.4：加载项不带 Workbook_Open，打开不隐式初始化——标记、快捷键、应用事件都由显式初始化建立
$null = $xl.Run($q + 'AttachLink_Initialize')
$xl.DisplayAlerts = $false

# 超时兜底：10 分钟后脚本仍未结束（COM 卡死）→ 按 PID 结束本实例（只结束自己建的这一个）
$sentinel = "$base\done.flag"
$killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
    "Start-Sleep -Seconds 600; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue }"

# Cell 命令栏事实：带 MENU_TAG 的控件有几个、几个可见 / 带标题 / 带 OnAction；
# 另外数一遍「不属于本加载项却指向 AttachLink 过程」的控件和旧菜单标题
function Get-CellBarFacts {
    $cb = $xl.CommandBars.Item('Cell')
    $f = @{ Tagged = 0; TagVisible = 0; TagCaptioned = 0; TagAction = 0; ForeignAction = 0; LegacyCaption = 0; Total = [int]$cb.Controls.Count }
    $legacyCaps = @('插入附件链接（可多选）', '插入文件夹引用', '插入底稿引用', '归档迁移（批量）', '附件管理',
                    '附件清单 / 体检', '附件断链修复', '附件版本更新', '重命名链接显示名', '附件删除（删链接+文件）')
    for ($i = 1; $i -le $cb.Controls.Count; $i++) {
        $c = $cb.Controls.Item($i)
        $tag = [string]$c.Tag; $cap = [string]$c.Caption; $oa = [string]$c.OnAction
        $vis = $false; try { $vis = [bool]$c.Visible } catch {}
        if ($tag -eq 'AttachLinkCtx') {
            $f.Tagged++
            if ($vis) { $f.TagVisible++ }
            if ($cap -ne '') { $f.TagCaptioned++ }
            if ($oa -ne '') { $f.TagAction++ }
        } elseif ($oa -like '*AttachLink_*') { $f.ForeignAction++ }
        if ($legacyCaps -contains $cap) { $f.LegacyCaption++ }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($c)
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cb)
    return $f
}
function Remove-TagControls {
    $cb = $xl.CommandBars.Item('Cell')
    $n = 0
    for ($i = $cb.Controls.Count; $i -ge 1; $i--) {
        $c = $cb.Controls.Item($i)
        if ([string]$c.Tag -eq 'AttachLinkCtx') { $c.Delete(); $n++ }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($c)
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cb)
    return $n
}

try {
    '--- 3) Excel 在位标记：恰有 1 个、不可见、无标题、无 OnAction；没有可见菜单项 ---'
    Check ([string]$xl.Run($q + 'AttachLink_GetVersion') -eq '1.7.2') '被测副本自报版本 1.7.2（确认打的是这份副本）'
    $st = [string]$xl.Run($q + 'AttachLink_BeaconState')
    "    BeaconState（标记数|可见|带标题）: $st"
    Check ($st -eq '1|0|0') 'AttachLink_Initialize 后：在位标记 1 个、不可见、无标题'
    $f = Get-CellBarFacts
    "    Cell 命令栏：共 $($f.Total) 个控件；带标记 $($f.Tagged) 个（可见 $($f.TagVisible)、带标题 $($f.TagCaptioned)、带动作 $($f.TagAction)）；指向 AttachLink 过程的非标记控件 $($f.ForeignAction) 个；旧菜单标题 $($f.LegacyCaption) 个"
    Check ($f.Tagged -eq 1) 'Cell 命令栏上恰有 1 个带 MENU_TAG 的控件'
    Check ($f.TagVisible -eq 0 -and $f.TagCaptioned -eq 0 -and $f.TagAction -eq 0) '标记不可见、没有标题、没有 OnAction'
    Check ($f.ForeignAction -eq 0) '命令栏上没有指向 AttachLink 过程的菜单项'
    Check ($f.LegacyCaption -eq 0) '命令栏上没有 v1.7.0 右键菜单的任何标题'

    '--- 4) 标记自愈：外部删除后 EnsureMenu 不补菜单，Initialize 补回，Auto_Close 清除 ---'
    $n = Remove-TagControls
    Check ($n -eq 1) '外部删除了 1 个标记'
    Check ([string]$xl.Run($q + 'AttachLink_BeaconState') -eq '0|0|0') '删除后标记数 0'
    $null = $xl.Run($q + 'AttachLink_EnsureMenu')
    Check ([string]$xl.Run($q + 'AttachLink_BeaconState') -eq '0|0|0') 'Excel 下 EnsureMenu 不补出任何菜单项'
    $null = $xl.Run($q + 'AttachLink_Initialize')
    Check ([string]$xl.Run($q + 'AttachLink_BeaconState') -eq '1|0|0') '再次 Initialize 后标记恢复为 1 个'
    $null = $xl.Run($q + 'AttachLink_Initialize')
    Check ([string]$xl.Run($q + 'AttachLink_BeaconState') -eq '1|0|0') '重复 Initialize 不会叠出第二个标记'
    $f2 = Get-CellBarFacts
    Check ($f2.Tagged -eq 1 -and $f2.TagVisible -eq 0 -and $f2.ForeignAction -eq 0 -and $f2.LegacyCaption -eq 0) '自愈之后命令栏仍然只有 1 个不可见标记'
    $null = $xl.Run($q + 'Auto_Close')
    Check ([string]$xl.Run($q + 'AttachLink_BeaconState') -eq '0|0|0') 'Auto_Close 后标记清除'
    $null = $xl.Run($q + 'AttachLink_Initialize')

    '--- 5) 前置检查提示记录（入口 × 文件夹，会话级） ---'
    $attach = [string]([char]0x9644 + [char]0x4EF6)   # 附件
    $dirA = "$base\projA\$attach"
    $dirB = "$base\projB\$attach"
    New-Item -ItemType Directory -Force -Path $dirA, $dirB | Out-Null
    $null = $xl.Run($q + 'AttachLink_FolderNoticeReset')
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'insert') -eq $true)  '初始：insert×A 需要提示'
    $null = $xl.Run($q + 'AttachLink_FolderNoticeMark', $dirA, 'insert')
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'insert') -eq $false) '同入口二次：不再提示'
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'crossref') -eq $true) '异入口 crossref×A：各自提示一次'
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'folder') -eq $true)   '异入口 folder×A：各自提示一次'
    $null = $xl.Run($q + 'AttachLink_FolderNoticeMark', $dirA, 'folder')
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'folder') -eq $false)  'folder×A 标记后不提示'
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'crossref') -eq $true) 'folder 标记不影响 crossref'
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirB, 'insert') -eq $true)   '同入口不同文件夹：需要提示'
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA.ToUpperInvariant(), 'insert') -eq $false) '路径大小写不敏感（大写变体不重复提示）'
    $null = $xl.Run($q + 'AttachLink_FolderNoticeReset')
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'insert') -eq $true)  'Reset 后 insert×A 恢复提示'
    Check ($xl.Run($q + 'AttachLink_FolderNoticeNeeded', $dirA, 'folder') -eq $true)   'Reset 后 folder×A 恢复提示'
} finally {
    New-Item -ItemType File -Force -Path $sentinel | Out-Null
    try { Stop-Process -Id $killer.Id -Force -ErrorAction SilentlyContinue } catch {}
    try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
    # 把沿途产生的 COM 引用（命令栏、工作簿集合等）全部放掉，再等自己建的那个实例自己退出（最多 15 秒）；
    # 超时才按 PID 结束它——只动这一个
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $gone = $false
    for ($i = 0; $i -lt 30; $i++) { Start-Sleep -Milliseconds 500; if (-not (Get-Process -Id $procId -ErrorAction SilentlyContinue)) { $gone = $true; break } }
    if (-not $gone) { Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue; "自己建的 Excel 实例 PID $procId 没有自己退出，已按 PID 结束" }
}

if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS（夹具已清理）' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）' }
