# =====================================================================
# AttachLink 归档迁移功能测试（自动化夹具）
# ---------------------------------------------------------------------
# 复刻真实场景：账套附件夹（含未引用文件）+ 归档目录两个底稿（链接被
# Excel 另存重基为 ../ 相对路径指回账套）+ 归档目录残留旧手工副本。
# 验证移动语义与链接改写：源夹移除、账套根保留、同名覆盖以源为准、
# 未引用文件一并移动、多出的旧文件保留、全部链接改写为「附件\文件名」。
# V5：文件被独占占用导致移动失败时，该文件链接保持原地址不改写、汇总单列。
# 用法：powershell -ExecutionPolicy Bypass -File test-migrate.ps1
# 期望末行：RESULT: PASS（夹具自动清理；FAIL 时保留现场供检查）
# 注意：本文件含中文，必须保存为 UTF-8 with BOM（PS5.1 编码陷阱见 WORKLOG #11）。
# =====================================================================
$ErrorActionPreference = 'Stop'
$attach = [string]([char]0x9644 + [char]0x4EF6)   # 附件
$base = Join-Path $env:TEMP 'opencode\alm'
$zht  = "$base\zht\14370003000"                   # 模拟账套（编制阶段）
$srcA = "$zht\$attach"                            # 源附件文件夹
$arch = "$base\arch"                              # 模拟归档目录（如 财报底稿）
$dstA = "$arch\$attach"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
if (-not (Test-Path $xlam)) { throw "未找到 $xlam，请先运行 build\build.ps1。" }

# ---- 构造夹具 ----
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcA, $arch | Out-Null
foreach ($n in 'a.pdf','b.pdf','c.pdf') { Set-Content "$srcA\$n" -Value "dummy-$n" }   # c.pdf 未被引用
New-Item -ItemType Directory -Force -Path $dstA | Out-Null
Set-Content "$dstA\old-extra.pdf" -Value 'manual-copy-leftover'                        # 旧手工复制多出的文件应保留
Set-Content "$dstA\a.pdf" -Value 'STALE-manual-copy'                                   # 旧手工副本应被账套原件覆盖

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
# WP-A 两条绝对链接 / WP-B 一条 —— 保存时会被 Excel 重基为 ../ 相对路径（即真实归档件形态）
foreach ($pair in @(@('WP-A.xlsx', @("$srcA\a.pdf","$srcA\b.pdf")), @('WP-B.xlsx', @("$srcA\a.pdf")))) {
    $wb = $xl.Workbooks.Add()
    $i = 1
    foreach ($lnk in $pair[1]) {
        $c = $wb.Worksheets.Item(1).Cells.Item($i, 1)
        $null = $wb.Worksheets.Item(1).Hyperlinks.Add($c, $lnk, '', 'attach' + [char]0x20 + $i)
        $i++
    }
    $wb.SaveAs("$arch\$($pair[0])", 51)
    $wb.Close($false)
}

# ---- 以归档目录中的 WP-A 为宿主运行迁移核心 ----
$null = $xl.Workbooks.Open($xlam)
# v1.6.4：加载项不再带 Workbook_Open，打开不隐式初始化——菜单、快捷键、应用事件都由显式初始化建立
$null = $xl.Run('AttachLink_Initialize')
$null = $xl.Workbooks.Open("$arch\WP-A.xlsx")
"--- 迁移汇总 ---"
$xl.Run('AttachLink_ArchiveMigrateCore', $srcA)

# ---- 断言 ----
$ok = $true
$script:pass = 0
$script:skip = 0
$script:criticalSkip = 0
function Check($cond, $label) {
    if (-not $cond) { $script:ok = $false; "FAIL: $label" }
    else { $script:pass++; "pass: $label" }
}
function Skip([string]$label) { $script:skip++; 'skip: ' + $label }
function SkipCritical([string]$label) { $script:skip++; $script:criticalSkip++; 'skip: ' + $label }

Check (-not (Test-Path $srcA))                          '源附件文件夹移动后移除'
Check (Test-Path $zht)                                  '账套根目录保留'
Check (Test-Path "$dstA\a.pdf")                         '目标 a.pdf 存在'
Check ((Get-Content "$dstA\a.pdf") -eq 'dummy-a.pdf')   '目标 a.pdf 为账套原件（旧手工副本被覆盖）'
Check (Test-Path "$dstA\c.pdf")                         '未引用的 c.pdf 一并移动'
Check (Test-Path "$dstA\old-extra.pdf")                 '目标多出的旧文件保留'
Check (-not (Test-Path "$zht\$attach"))                 '账套中不再残留附件夹'

foreach ($wp in 'WP-A.xlsx','WP-B.xlsx') {
    $wb = $xl.Workbooks.Open("$arch\$wp")   # 核心已保存关闭，重开验证落盘状态
    foreach ($hl in $wb.Worksheets.Item(1).Hyperlinks) { "  $wp link -> $($hl.Address)" }
    $wb.Close($false)
}
$wbA = $xl.Workbooks.Open("$arch\WP-A.xlsx")
$addr = @($wbA.Worksheets.Item(1).Hyperlinks | ForEach-Object { $_.Address })
Check ($addr -contains "$attach\a.pdf")                 'WP-A 链接1 已改写为相对地址'
Check ($addr -contains "$attach\b.pdf")                 'WP-A 链接2 已改写为相对地址'
$wbA.Close($false)
$wbB = $xl.Workbooks.Open("$arch\WP-B.xlsx")
$addrB = @($wbB.Worksheets.Item(1).Hyperlinks | ForEach-Object { $_.Address })
Check ($addrB -contains "$attach\a.pdf")                'WP-B 链接已改写为相对地址'
$wbB.Close($false)
Check (Test-Path "$arch\$attach\b.pdf")                 '改写后相对地址可解析到文件'

'--- 归档迁移结束时自动生成「！附件目录.xlsx」（工作簿导航）---'
$cat = Join-Path $arch '！附件目录.xlsx'
Check (Test-Path -LiteralPath $cat)                        '在同级目录生成「！附件目录.xlsx」'
$cw = $xl.Workbooks.Open($cat, 0, $true)
$cs = $cw.Worksheets.Item('附件目录')
Check ($cs.Range('A2').Text -match '^共 3 条超链接')       "目录条数 = 3（$($cs.Range('A2').Text)）"
Check ($cs.Cells(4, 1).Text -eq 'WP-A.xlsx · Sheet1!A1')  "第一条导航到底稿单元格（$($cs.Cells(4,1).Text)）"
Check ($cs.Cells(4, 1).Hyperlinks.Item(1).Address -eq 'WP-A.xlsx') "导航地址是相对工作簿名（$($cs.Cells(4,1).Hyperlinks.Item(1).Address)）"
Check ($cs.Cells(4, 1).Hyperlinks.Item(1).SubAddress -eq "'Sheet1'!A1") "导航 SubAddress 指到单元格（$($cs.Cells(4,1).Hyperlinks.Item(1).SubAddress)）"
Check ($cs.Cells(4, 3).Text -eq 'a.pdf')                  "对应附件显示文件名（$($cs.Cells(4,3).Text)）"
Check ($cs.Cells(4, 5).Text -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$') '修改时间已填'
$cw.Close($false)

'--- V5：文件被独占占用 → 移动失败，链接不改写、汇总单列 ---'
$base5 = Join-Path $env:TEMP 'opencode\alm5'
$zht5 = "$base5\zht\14370003000"; $srcA5 = "$zht5\$attach"
$arch5 = "$base5\arch"; $dstA5 = "$arch5\$attach"
Remove-Item $base5 -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcA5, $arch5 | Out-Null
Set-Content "$srcA5\x.pdf" -Value 'X-content'
Set-Content "$srcA5\y.pdf" -Value 'Y-content'
$wbC = $xl.Workbooks.Add()
$i = 1
foreach ($lnk in @("$srcA5\x.pdf", "$srcA5\y.pdf")) {
    $null = $wbC.Worksheets.Item(1).Hyperlinks.Add($wbC.Worksheets.Item(1).Cells.Item($i, 1), $lnk, '', 'L' + $i)
    $i++
}
$wbC.SaveAs("$arch5\WP-C.xlsx", 51)
$wbC.Close($false)
# 迁移前链接地址基线（保存后已被 Excel 重基为相对路径）
$wbPre = $xl.Workbooks.Open("$arch5\WP-C.xlsx")
$addrXpre = [string]$wbPre.Worksheets.Item(1).Hyperlinks.Item(1).Address
$wbPre.Close($false)
# 独占占用 x.pdf 后运行迁移
$lock5 = [IO.File]::Open("$srcA5\x.pdf", 'Open', 'Read', 'None')
try {
    $null = $xl.Workbooks.Open("$arch5\WP-C.xlsx")
    $s5 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA5)
    ($s5 -split "`n") | ForEach-Object { "    $_" }
    Check ($s5 -like '*链接保持原样*' -and $s5 -like '*x.pdf*') 'V5: 汇总单列移动失败文件'
    Check (Test-Path "$srcA5\x.pdf")                          'V5: 占用文件仍在源处（移动失败）'
    Check (-not (Test-Path "$dstA5\x.pdf"))                   'V5: 归档附件夹无该文件'
    Check ((Test-Path "$dstA5\y.pdf") -and -not (Test-Path "$srcA5\y.pdf")) 'V5: 其余文件正常移动'
    $wbC2 = $xl.Workbooks.Open("$arch5\WP-C.xlsx")
    $addrXpost = [string]$wbC2.Worksheets.Item(1).Hyperlinks.Item(1).Address
    $addrYpost = [string]$wbC2.Worksheets.Item(1).Hyperlinks.Item(2).Address
    $wbC2.Close($false)
    Check ($addrXpost -eq $addrXpre)                          'V5: 失败文件链接地址保持原样'
    Check ($addrYpost -eq "$attach\y.pdf")                    'V5: 成功文件链接正常改写'
} finally { $lock5.Close() }
Remove-Item $base5 -Recurse -Force -ErrorAction SilentlyContinue

# ---- V6：已打开的底稿经 8.3 别名参与迁移 → 别名直接命中、就地改写、不关闭、不另开一份 ----
'--- V6：归档底稿已经打开（8.3 短路径）→ 别名直接命中、就地改写、不关闭 ---'
$base6 = Join-Path $env:TEMP 'opencode\alm6'
$zht6 = "$base6\zht\14370003000"; $srcA6 = "$zht6\$attach"
# 归档目录名取长名只是让「扫描到的长路径」与「打开时的短名写法」在文本上不同；
# 迁移按 OpenWorkbookForPath（精确 + 8.3 短名等可确认别名）识别，这里会直接命中，
# 不会走到 Workbooks.Open（T-07：旧注释称「必然走到快照兜底」，与实测相反）
$arch6 = "$base6\archive_directory_long_name"; $dstA6 = "$arch6\$attach"
Remove-Item $base6 -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcA6, $arch6 | Out-Null
Set-Content "$srcA6\x.pdf" -Value 'X6-content'
$wbHost6 = $xl.Workbooks.Add()
$wbHost6.Sheets.Item(1).Range('A1').Value2 = 'HOST6'
$wbHost6.SaveAs("$arch6\WP-HOST.xlsx", 51)
$wbHost6.Close($false)
$wbD = $xl.Workbooks.Add()
$null = $wbD.Worksheets.Item(1).Hyperlinks.Add($wbD.Worksheets.Item(1).Cells.Item(1, 1), "$srcA6\x.pdf", '', 'L6')
$wbD.SaveAs("$arch6\WP-D.xlsx", 51)
$wbD.Close($false)
$dLong = "$arch6\WP-D.xlsx"
$fso6 = New-Object -ComObject Scripting.FileSystemObject
$dShort = ''
try { $dShort = [string]$fso6.GetFile($dLong).ShortPath } catch { $dShort = '' }
if (($dShort.Length -eq 0) -or ($dShort -ieq $dLong)) {
    SkipCritical '本卷没有 8.3 短名（ShortPath 等于长路径），V6 别名用例无法实测'
} else {
    '    别名：' + $dShort
    # 宿主以长路径打开并保持活动 → 归档目录按长路径扫描；目标底稿用短名打开，
    # 扫描到的长路径与它的 FullName 文本不同，只能靠别名识别命中
    $wbHost6b = $xl.Workbooks.Open("$arch6\WP-HOST.xlsx")
    # 用户以读写方式打开并留下未保存的修改
    $wbD2 = $xl.Workbooks.Open($dShort)
    $wbD2.Sheets.Item(1).Range('A3').Value2 = '未保存标记D'
    $wbHost6b.Activate()
    $cnt6 = $xl.Workbooks.Count
    $s6 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA6)
    ($s6 -split "`n") | ForEach-Object { "    $_" }
    Check ($s6 -notlike '失败*') 'V6: 迁移没有整体失败'
    # R2：必须确实处理了目标，不能靠「跳过」蒙混过关
    Check ($s6 -notmatch '打开失败|无法确认') ('V6: 汇总里没有「打开失败 / 无法确认」（' + ($s6 -replace "`r`n", ' / ') + '）')
    # 该底稿仍开着（读得到名字就不算被关掉）
    $alive = $false
    try { $alive = ([string]$wbD2.Name -ne '') } catch { $alive = $false }
    Check $alive 'V6: 用户打开的底稿仍开着（没有被关闭）'
    # 只有一份（没有残留的只读副本）
    $copies = 0
    foreach ($w in @($xl.Workbooks)) {
        $nm = ''
        try { $nm = [string]$w.Name } catch { $nm = '' }
        if ($nm -ieq 'WP-D.xlsx') { $copies++ }
    }
    Check ($copies -eq 1) ('V6: 该底稿只有一份，无残留只读副本（实际 ' + $copies + '）')
    Check ($xl.Workbooks.Count -eq $cnt6) ('V6: 工作簿数不变（实际 ' + $xl.Workbooks.Count + '，迁移前 ' + $cnt6 + '）')
    $markD = ''
    try { $markD = [string]$wbD2.Sheets.Item(1).Range('A3').Value2 } catch { $markD = '<读取失败>' }
    Check ($markD -eq '未保存标记D') ('V6: 未保存标记还在（实际 ' + $markD + '）')
    $addrD = ''
    try { $addrD = [string]$wbD2.Sheets.Item(1).Hyperlinks.Item(1).Address } catch { $addrD = '<读取失败>' }
    Check ($addrD -eq "$attach\x.pdf") ('V6: 链接已就地改写为相对地址（' + $addrD + '）')
    # 该夹具的 WP-D 确实有需要改写的链接 → 按「已打开的工作簿」规则，有改写才保存
    $savedD = $null
    try { $savedD = [bool]$wbD2.Saved } catch { $savedD = $null }
    Check ($savedD -eq $true) ('V6: 有需要改写的链接 → 已就地保存（Saved=' + $savedD + '）')
    '    说明：本夹具的 WP-D 含需要改写的链接，因此走「有改写才保存」分支（Saved=True 为预期）。'
    try { $wbD2.Close($false) } catch {}
    try { $wbHost6b.Close($false) } catch {}
}
try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fso6) } catch {}
Remove-Item $base6 -Recurse -Force -ErrorAction SilentlyContinue

# ---- V7：别名直接命中、但该底稿没有需要改写的链接 → 就地不动、不保存、不关闭 ----
# （迁移先按 OpenWorkbookForPath：完整路径 + 可确认的别名写法（8.3 短名 / 正斜杠 /
#   大小写）直接命中 → 就地处理，不另开副本；认不出的别名（映射盘 / UNC）才会去
#   Workbooks.Open，届时按对象身份判定归属，见 R1 的专门文案与 V11。）
'--- V7：别名直接命中、无需改写 → 不接管、不保存、不关闭 ---'
$base7 = Join-Path $env:TEMP 'opencode\alm7'
$zht7 = "$base7\zht\14370003000"; $srcA7 = "$zht7\$attach"
# 归档目录用长名 → 扫描到的长路径与短名打开那本的 FullName 文本不同，靠别名识别命中
$arch7 = "$base7\archive_directory_long_name"
Remove-Item $base7 -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcA7, $arch7 | Out-Null
Set-Content "$srcA7\x.pdf" -Value 'X7-content'
$wbHost7 = $xl.Workbooks.Add()
$wbHost7.Sheets.Item(1).Range('A1').Value2 = 'HOST7'
$wbHost7.SaveAs("$arch7\WP-HOST.xlsx", 51)
$wbHost7.Close($false)
# WP-G 不含任何链接 → 迁移不该保存它
$wbG = $xl.Workbooks.Add()
$wbG.Sheets.Item(1).Range('A1').Value2 = 'G7'
$wbG.SaveAs("$arch7\WP-G.xlsx", 51)
$wbG.Close($false)
$gLong = "$arch7\WP-G.xlsx"
$gShort = ''
$fso7 = New-Object -ComObject Scripting.FileSystemObject
try { $gShort = [string]$fso7.GetFile($gLong).ShortPath } catch { $gShort = '' }
if (($gShort.Length -eq 0) -or ($gShort -ieq $gLong)) {
    SkipCritical '本卷没有 8.3 短名，V7 别名兜底用例无法实测'
} else {
    $wbH7 = $xl.Workbooks.Open("$arch7\WP-HOST.xlsx")
    $wbG2 = $xl.Workbooks.Open($gShort)
    $wbG2.Sheets.Item(1).Range('A3').Value2 = '未保存标记G'
    # 活动必须是长路径打开的宿主（归档目录取自活动工作簿所在目录）
    $wbH7.Activate()
    $cnt7 = $xl.Workbooks.Count
    $s7 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA7)
    ($s7 -split "`n") | ForEach-Object { "    $_" }
    Check ($s7 -notlike '失败*') 'V7: 迁移没有整体失败'
    # R2：必须确实处理了目标——不能靠「跳过 / 打开失败」空过
    Check ($s7 -notmatch '打开失败|无法确认') ('V7: 汇总里没有「打开失败 / 无法确认」（' + ($s7 -replace "`r`n", ' / ') + '）')
    Check ($s7 -match '扫描底稿 2 个') ('V7: 归档目录下的底稿都被扫描处理（' + ($s7 -replace "`r`n", ' / ') + '）')
    $aliveG = $false
    try { $aliveG = ([string]$wbG2.Name -ne '') } catch { $aliveG = $false }
    Check $aliveG 'V7: 用户打开的底稿仍开着（没有被关闭）'
    $copies7 = 0
    foreach ($w in @($xl.Workbooks)) {
        $nm = ''
        try { $nm = [string]$w.Name } catch { $nm = '' }
        if ($nm -ieq 'WP-G.xlsx') { $copies7++ }
    }
    Check ($copies7 -eq 1) ('V7: 该底稿只有一份，无残留副本（实际 ' + $copies7 + '）')
    Check ($xl.Workbooks.Count -eq $cnt7) ('V7: 工作簿数不变（实际 ' + $xl.Workbooks.Count + '，迁移前 ' + $cnt7 + '）')
    $markG = ''
    try { $markG = [string]$wbG2.Sheets.Item(1).Range('A3').Value2 } catch { $markG = '<读取失败>' }
    Check ($markG -eq '未保存标记G') ('V7: 未保存标记还在（实际 ' + $markG + '）')
    Check (-not [bool]$wbG2.Saved) 'V7: 没有需要改写的链接 → 没有被保存（Saved=False）'
    try { $wbG2.Close($false) } catch {}
    try { $wbH7.Close($false) } catch {}
}
try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fso7) } catch {}
Remove-Item $base7 -Recurse -Force -ErrorAction SilentlyContinue

# ---- V8 / V9：快照不可信 → 跳过那一本、不关任何工作簿、记进汇总 ----
# 注意：V8/V9 验的是「快照不可信时不打开任何文件」。迁移先按 OpenWorkbookForPath 找
# 已打开的那一本，短名别名会直接命中、根本走不到快照——所以这两例用
# AttachLink_TestSetSkipAlias 强制跳过别名识别（与 V11 同一手法），把流程逼到
# 「拍快照 → 快照不可信 → 跳过」这条分支上。
'--- V8：快照失败 → 跳过底稿、不关任何工作簿、汇总里注明 ---'
$base8 = Join-Path $env:TEMP 'opencode\alm8'
$zht8 = "$base8\zht\14370003000"; $srcA8 = "$zht8\$attach"
$arch8 = "$base8\archive_directory_long_name"
Remove-Item $base8 -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcA8, $arch8 | Out-Null
Set-Content "$srcA8\x.pdf" -Value 'X8-content'
# 宿主（活动工作簿）用长路径打开 → 归档目录按长路径扫描；
# 目标底稿用 8.3 短名打开 → 迁移里按短名别名本来能直接命中，V8/V9 再用
# AttachLink_TestSetSkipAlias 强制跳过别名识别，才落到「拍快照」这一步
$wbHost8 = $xl.Workbooks.Add()
$wbHost8.Sheets.Item(1).Range('A1').Value2 = 'HOST8'
$wbHost8.SaveAs("$arch8\WP-HOST.xlsx", 51)
$wbHost8.Close($false)
$wbF = $xl.Workbooks.Add()
$null = $wbF.Worksheets.Item(1).Hyperlinks.Add($wbF.Worksheets.Item(1).Cells.Item(1, 1), "$srcA8\x.pdf", '', 'L8')
$wbF.SaveAs("$arch8\WP-F.xlsx", 51)
$wbF.Close($false)
$fLong = "$arch8\WP-F.xlsx"
$fso8 = New-Object -ComObject Scripting.FileSystemObject
$fShort = ''
try { $fShort = [string]$fso8.GetFile($fLong).ShortPath } catch { $fShort = '' }
if (($fShort.Length -eq 0) -or ($fShort -ieq $fLong)) {
    SkipCritical '本卷没有 8.3 短名，V8/V9「快照不可信」用例无法实测'
} else {
    $wbH8 = $xl.Workbooks.Open("$arch8\WP-HOST.xlsx")
    $wbF2 = $xl.Workbooks.Open($fShort)
    '    目标经短名打开：' + [string]$wbF2.FullName
    $wbF2.Sheets.Item(1).Range('A3').Value2 = '未保存标记F'
    # 迁移以「活动工作簿所在目录」为归档目录：活动必须是长路径打开的宿主，
    # 目标底稿（短名打开、FullName 是短名写法）才会按路径找不到
    $wbH8.Activate()
    $cnt8 = $xl.Workbooks.Count
    $null = $xl.Run('AttachLink_TestSetSkipAlias', $true)
    $null = $xl.Run('AttachLink_TestSetSnapshotFail', $true)
    try {
        $s8 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA8)
        ($s8 -split "`n") | ForEach-Object { "    $_" }
        Check ($s8 -match '无法确认') ('V8: 汇总里注明「无法确认」（' + ($s8 -replace "`r`n", ' / ') + '）')
        $aliveF = $false
        try { $aliveF = ([string]$wbF2.Name -ne '') } catch { $aliveF = $false }
        Check $aliveF 'V8: 用户打开的底稿仍开着（没有被关闭）'
        Check ($xl.Workbooks.Count -eq $cnt8) ('V8: 工作簿数不变（实际 ' + $xl.Workbooks.Count + '，迁移前 ' + $cnt8 + '）')
        $markF = ''
        try { $markF = [string]$wbF2.Sheets.Item(1).Range('A3').Value2 } catch { $markF = '<读取失败>' }
        Check ($markF -eq '未保存标记F') ('V8: 未保存标记还在（实际 ' + $markF + '）')
        Check (-not [bool]$wbF2.Saved) 'V8: 底稿仍是未保存状态（没有被保存）'
    } finally {
        $null = $xl.Run('AttachLink_TestSetSnapshotFail', $false)
        $null = $xl.Run('AttachLink_TestSetSkipAlias', $false)
    }

    '--- V9：快照静默漏掉一本（条数闸门）→ 同样跳过、不关 ---'
    $dropIdx8 = 0
    $k8 = 0
    foreach ($w in @($xl.Workbooks)) {
        $k8++
        try { if ([string]$w.Name -ieq 'WP-F.xlsx') { $dropIdx8 = $k8; break } } catch {}
    }
    if ($dropIdx8 -eq 0) {
        Check $false 'V9 前置：在工作簿列表里找不到用户打开的 WP-F'
    } else {
        '    漏掉第 ' + $dropIdx8 + ' 本（WP-F）'
        # V8 的迁移已经把源附件夹搬走了，V9 重新造一份源（否则迁移会以「源文件夹不存在」提前失败）
        New-Item -ItemType Directory -Force -Path $srcA8 | Out-Null
        Set-Content "$srcA8\x.pdf" -Value 'X8-content-2'
        $wbH8.Activate()
        $wbF2.Sheets.Item(1).Range('A3').Value2 = '未保存标记F9'
        $cnt9 = $xl.Workbooks.Count
        $null = $xl.Run('AttachLink_TestSetSkipAlias', $true)
        $null = $xl.Run('AttachLink_TestSetSnapshotDrop', $dropIdx8)
        try {
            $s9 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA8)
            ($s9 -split "`n") | ForEach-Object { "    $_" }
            Check ($s9 -match '无法确认') 'V9: 汇总里注明「无法确认」'
            Check ($xl.Workbooks.Count -eq $cnt9) ('V9: 工作簿数不变（实际 ' + $xl.Workbooks.Count + '，迁移前 ' + $cnt9 + '）')
            $markF9 = ''
            try { $markF9 = [string]$wbF2.Sheets.Item(1).Range('A3').Value2 } catch { $markF9 = '<读取失败>' }
            Check ($markF9 -eq '未保存标记F9') ('V9: 未保存标记还在（实际 ' + $markF9 + '）')
            $aliveF9 = $false
            try { $aliveF9 = ([string]$wbF2.Name -ne '') } catch { $aliveF9 = $false }
            Check $aliveF9 'V9: 用户打开的底稿仍开着（没有被关闭）'
        } finally {
            $null = $xl.Run('AttachLink_TestSetSnapshotDrop', 0)
            $null = $xl.Run('AttachLink_TestSetSkipAlias', $false)
        }
    }
    # 复位后回归：同一条路径（短名目标 + 长名宿主）应就地改写、不关闭
    New-Item -ItemType Directory -Force -Path $srcA8 | Out-Null
    Set-Content "$srcA8\x.pdf" -Value 'X8-content-3'
    $wbH8.Activate()
    $wbF2.Sheets.Item(1).Range('A3').Value2 = '未保存标记F0'
    $cnt0 = $xl.Workbooks.Count
    $s0 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA8)
    ($s0 -split "`n") | ForEach-Object { "    $_" }
    Check ($s0 -notmatch '无法确认') 'V10: 复位后不再报「无法确认」'
    # R2：必须确实处理了目标——不能靠「跳过 / 打开失败」空过
    Check ($s0 -notmatch '打开失败|无法确认') ('V10: 汇总里没有「打开失败 / 无法确认」（' + ($s0 -replace "`r`n", ' / ') + '）')
    $aliveF0 = $false
    try { $aliveF0 = ([string]$wbF2.Name -ne '') } catch { $aliveF0 = $false }
    Check $aliveF0 'V10: 复位后用户打开的底稿仍开着（就地改写、不关闭）'
    Check ($xl.Workbooks.Count -eq $cnt0) 'V10: 复位后没有另开副本'
    $markF0 = ''
    try { $markF0 = [string]$wbF2.Sheets.Item(1).Range('A3').Value2 } catch { $markF0 = '<读取失败>' }
    Check ($markF0 -eq '未保存标记F0') ('V10: 复位后未保存标记还在（实际 ' + $markF0 + '）')
    # R2：链接确实被改写成了相对地址（V8/V9 期间它仍是绝对地址，这条能区分「处理了」与「跳过了」）
    $addrF0 = ''
    try { $addrF0 = [string]$wbF2.Sheets.Item(1).Hyperlinks.Item(1).Address } catch { $addrF0 = '<读取失败>' }
    Check ($addrF0 -eq "$attach\x.pdf") ('V10: WP-F 的链接已改写为相对地址（' + $addrF0 + '）')
    try { $wbF2.Close($false) } catch {}
    try { $wbH8.Close($false) } catch {}
}
try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fso8) } catch {}
Remove-Item $base8 -Recurse -Force -ErrorAction SilentlyContinue

# ---- V11：认不出别名（强制走 Workbooks.Open）→ 专门文案，不关闭、不丢修改 ----
# 实测（Excel 16.0.20625）：同一文件以 8.3 短名打开后，再用长路径 Workbooks.Open
# 返回 Nothing 且不置 Err——不是「交回已打开的那一本」。所以 R1 的两条分支都要有：
#   ① 有 Err → 「打开失败 - <描述>」；② Err 为空 → 「该底稿已用另一种路径写法…打开」。
# 这里用 AttachLink_TestSetSkipAlias 跳过别名识别，逼迁移走到 Workbooks.Open，
# 验证 ② 的文案，并确认这本用户开着的底稿没有被关闭、未保存的修改还在。
'--- V11：跳过别名识别 → Open 返回 Nothing（不置 Err）→ 专门文案、不关闭 ---'
$base11 = Join-Path $env:TEMP 'opencode\alm11'
$zht11 = "$base11\zht\14370003000"; $srcA11 = "$zht11\$attach"
$arch11 = "$base11\archive_directory_long_name_v11"
Remove-Item $base11 -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcA11, $arch11 | Out-Null
Set-Content "$srcA11\y.pdf" -Value 'Y11-content'
$wbHost11 = $xl.Workbooks.Add()
$wbHost11.Sheets.Item(1).Range('A1').Value2 = 'HOST11'
$wbHost11.SaveAs("$arch11\WP-HOST.xlsx", 51)
$wbHost11.Close($false)
$wbK = $xl.Workbooks.Add()
$null = $wbK.Worksheets.Item(1).Hyperlinks.Add($wbK.Worksheets.Item(1).Cells.Item(1, 1), "$srcA11\y.pdf", '', 'L11')
$wbK.SaveAs("$arch11\WP-K.xlsx", 51)
$wbK.Close($false)
$kLong = "$arch11\WP-K.xlsx"
$fso11 = New-Object -ComObject Scripting.FileSystemObject
$kShort = ''
try { $kShort = [string]$fso11.GetFile($kLong).ShortPath } catch { $kShort = '' }
if (($kShort.Length -eq 0) -or ($kShort -ieq $kLong)) {
    SkipCritical '本卷没有 8.3 短名，V11「打开失败的原因文案」用例无法实测'
} else {
    $wbHost11b = $xl.Workbooks.Open("$arch11\WP-HOST.xlsx")
    $wbK2 = $xl.Workbooks.Open($kShort)
    $wbK2.Sheets.Item(1).Range('A3').Value2 = '未保存标记K'
    $addrK0 = ''
    try { $addrK0 = [string]$wbK2.Sheets.Item(1).Hyperlinks.Item(1).Address } catch { $addrK0 = '<读取失败>' }
    $wbHost11b.Activate()
    $cnt11 = $xl.Workbooks.Count
    $null = $xl.Run('AttachLink_TestSetSkipAlias', $true)
    try {
        $s11 = [string]$xl.Run('AttachLink_ArchiveMigrateCore', $srcA11)
        ($s11 -split "`n") | ForEach-Object { "    $_" }
        Check ($s11 -notlike '失败*') 'V11: 迁移没有整体失败'
        Check ($s11 -match '已用另一种路径写法') ('V11: 说明了真实原因（另一种路径写法）（' + ($s11 -replace "`r`n", ' / ') + '）')
        Check ($s11 -notmatch '打开失败 - ') 'V11: 不再只说「打开失败 - 」而没有任何原因'
        $addrK = ''
        try { $addrK = [string]$wbK2.Sheets.Item(1).Hyperlinks.Item(1).Address } catch { $addrK = '<读取失败>' }
        Check ($addrK -eq $addrK0) ('V11: 链接保持原样（没被改写，' + $addrK + '）')
        $markK = ''
        try { $markK = [string]$wbK2.Sheets.Item(1).Range('A3').Value2 } catch { $markK = '<读取失败>' }
        Check ($markK -eq '未保存标记K') ('V11: 未保存标记还在（实际 ' + $markK + '）')
        $savedK = $null
        try { $savedK = [bool]$wbK2.Saved } catch { $savedK = $null }
        Check ($savedK -eq $false) ('V11: 底稿没有被保存（Saved=' + $savedK + '）')
        $aliveK = $false
        try { $aliveK = ([string]$wbK2.Name -ne '') } catch { $aliveK = $false }
        Check $aliveK 'V11: 用户打开的底稿仍开着（没有被关闭）'
        $copies11 = 0
        foreach ($w in @($xl.Workbooks)) {
            $nm = ''
            try { $nm = [string]$w.Name } catch { $nm = '' }
            if ($nm -ieq 'WP-K.xlsx') { $copies11++ }
        }
        Check ($copies11 -eq 1) ('V11: 该底稿只有一份，无残留只读副本（实际 ' + $copies11 + '）')
        Check ($xl.Workbooks.Count -eq $cnt11) ('V11: 工作簿数不变（实际 ' + $xl.Workbooks.Count + '，迁移前 ' + $cnt11 + '）')
    } finally {
        $null = $xl.Run('AttachLink_TestSetSkipAlias', $false)
    }
    try { $wbK2.Close($false) } catch {}
    try { $wbHost11b.Close($false) } catch {}
}
try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fso11) } catch {}
Remove-Item $base11 -Recurse -Force -ErrorAction SilentlyContinue

# ---- 清理 ----
try { foreach ($wb in @($xl.Workbooks)) { $wb.Saved = $true }; $xl.Quit() } catch {}
Start-Sleep 2
'通过 ' + $script:pass + ' 项，跳过 ' + $script:skip + ' 项'
if (-not $ok) {
    'RESULT: FAIL（夹具保留在 ' + $base + '）'
    exit 1
}
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
if ($script:criticalSkip -gt 0) {
    'RESULT: SKIP ' + $script:criticalSkip + '（关键别名用例被跳过，不能算通过）'
    exit 2
}
'RESULT: PASS（夹具已清理）'
exit 0
