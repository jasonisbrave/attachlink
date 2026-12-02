# =====================================================================
# AttachLink 文件夹引用功能测试（2.0 引用模型）
# ---------------------------------------------------------------------
# 覆盖：文件夹引用去复制化（链接直指原文件夹 + 台账 dir 条目，无副本无登记）
#       → 引用模型下的清单体检覆盖：手工构建自包含夹具（附件夹副本 + auditlog 记录），
#         文件夹行体检 / 篡改红字 / G 列串行防护 / 外部文件夹提示（读侧逻辑未变，回归保留）
#       → 右键菜单结构 → 路径防护（根目录 / 附件夹内自引用 / # 文件夹名拒绝）
#       → 重复引用幂等（同一条目不重复登记）
# 用法：powershell -ExecutionPolicy Bypass -File test-folder.ps1
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'testlib\AuditFixture.ps1')
$attach = [string]([char]0x9644 + [char]0x4EF6)
$base = Join-Path $env:TEMP 'opencode\foldertest'
$wbDir = "$base\proj"
$attDir = "$wbDir\$attach"
$srcRoot = "$base\src\合同扫描件"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$ledger = "$attDir\_history\RFsource_ledger.json"

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path "$srcRoot\2023", "$wbDir" | Out-Null
Set-Content "$srcRoot\购销合同.pdf" -Value 'contract-A'
Set-Content "$srcRoot\2023\发票.pdf" -Value 'invoice-2023'

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$null = $xl.Workbooks.Open($xlam)
# v1.6.4：加载项不再带 Workbook_Open，打开不隐式初始化——菜单、快捷键、应用事件都由显式初始化建立
$null = $xl.Run('AttachLink_Initialize')
$wb = $xl.Workbooks.Add()
$wb.SaveAs("$wbDir\main.xlsx", 51)

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
function Read-Ledger { Get-Content $ledger -Encoding UTF8 -Raw | ConvertFrom-Json }
function SrcKey([string]$p) {
    $h = [Security.Cryptography.SHA256]::Create()
    try { return (($h.ComputeHash([IO.File]::ReadAllBytes($p)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $h.Dispose() }
}

'--- 1) 插入文件夹引用核心（引用模型：不复制、无登记；台账 dir 条目） ---'
$summary = $xl.Run('AttachLink_InsertFolderCore', $srcRoot)
$summary1 = $summary -replace "`r`n", ' | '
"    $summary1"
Check ($summary1 -like '*链接指向*' -and $summary1 -like "*$srcRoot*")       '汇总「链接指向」为源文件夹绝对路径'
Check (-not (Test-Path "$attDir\合同扫描件"))                                 '未复制：附件夹内无副本文件夹'
Check (-not (Test-Path (Get-AuditLogPath $attDir)))                          '未生成归档操作记录（记录由体检/归档侧生成）'
Check (-not (Test-Path "$attDir\_attachlink_baseline.csv"))                  '旧基线 CSV 不再生成'
# UI 接续（与 AttachLink_InsertFolder 末段一致）：链接放进首格 + 登记台账
$null = $wb.Worksheets.Item(1).Hyperlinks.Add($wb.Worksheets.Item(1).Cells.Item(1,1), $srcRoot, '', '合同扫描件')
$recErr = $xl.Run('AttachLink_LedgerRegister', $wb.Worksheets.Item(1).Range('A1'), $srcRoot, '合同扫描件')
Check ($recErr -eq '')                                                       '台账登记成功（dir 条目）'
Check (Test-Path $ledger)                                                    '台账已建立（附件夹仅 _history 骨架）'
$led1 = Read-Ledger
$dirItem = @($led1.items | Where-Object { $_.key -like 'dir:*' })[0]
Check ($null -ne $dirItem -and $dirItem.kind -eq 'dir')                      '台账 dir 条目（kind=dir，hash 为空）'
if ($srcRoot.StartsWith($env:USERPROFILE, [StringComparison]::OrdinalIgnoreCase)) {
    Check ($dirItem.path -like '%USERPROFILE%*src\合同扫描件')               'dir 条目 path 为可移植占位符形式（同 Re-Filing rf_store_path）'
} else {
    Check ($dirItem.path -ieq $srcRoot)                                      'dir 条目 path = 源文件夹绝对路径'
}

'--- 2) 清单体检测文件夹行（手工构建自包含夹具：附件夹副本 + auditlog 记录；读侧逻辑未变，回归保留） ---'
New-Item -ItemType Directory -Force -Path "$attDir\合同扫描件\2023" | Out-Null
Copy-Item "$srcRoot\购销合同.pdf" "$attDir\合同扫描件\购销合同.pdf"
Copy-Item "$srcRoot\2023\发票.pdf" "$attDir\合同扫描件\2023\发票.pdf"
$h1 = Get-Sha256Hex "$attDir\合同扫描件\购销合同.pdf"
$h2 = Get-Sha256Hex "$attDir\合同扫描件\2023\发票.pdf"
# 夹内文件键 = 小写相对子路径（C2）；模拟 Re-Filing 写出的归集 v1 行
Write-AuditLog -AttachDir $attDir -Lines @(
    (New-AuditEvent -Arch '合同扫描件\购销合同.pdf' -ArchText '购销合同.pdf' -New $h1 -At '2026-11-20T09:00:00' -Created '2026-11-18T22:00:00' -Updated '2026-11-20T09:00:00'),
    (New-AuditEvent -Arch '合同扫描件\2023\发票.pdf' -ArchText '发票.pdf' -New $h2 -At '2026-11-20T09:00:00' -Created '2026-11-18T22:00:00' -Updated '2026-11-20T09:00:00')
)
$null = $wb.Worksheets.Item(1).Hyperlinks.Add($wb.Worksheets.Item(1).Cells.Item(2,1), ($attach + '\合同扫描件'), '', '合同扫描件')
$summary2 = $xl.Run('AttachLink_BuildIndexCore', $wb)
$idxName = $attach + [string]([char]0x6E05) + [string]([char]0x5355)
$sheet = $wb.Worksheets.Item($idxName)
$rowE = $null; $rowF = $null
$row = 1
while ($row -le 40) {
    $c3 = $sheet.Cells.Item($row, 3).Value2
    if ("$c3" -like '*合同扫描件') { $rowE = [string]$sheet.Cells.Item($row, 5).Value2; $rowF = [string]$sheet.Cells.Item($row, 6).Value2; break }
    $row++
}
"    E=[$rowE] F=[$rowF]"
Check ($rowE -eq '文件夹')                        '状态列显示「文件夹」'
Check ($rowF -eq '2 文件一致')                    '记录列显示「2 文件一致」'

'--- 3) 篡改夹内文件 → 红字 ---'
Set-Content "$attDir\合同扫描件\2023\发票.pdf" -Value 'TAMPERED'
$null = $xl.Run('AttachLink_BuildIndexCore', $wb)
$rowF2 = $null; $row = 1
while ($row -le 40) {
    $c3 = $sheet.Cells.Item($row, 3).Value2
    if ("$c3" -like '*合同扫描件') { $rowF2 = [string]$sheet.Cells.Item($row, 6).Value2; break }
    $row++
}
Check ($rowF2 -eq '■ 内容变更')                   '夹内篡改被检测（红字）'
Check (@(Read-AuditLog $attDir).Count -eq 2)      '篡改不追加事件（仍 2 行）'

'--- 4) 右键菜单结构（v1.6.0：AttachLink 5 顶项，第 5 项为「附件管理」子菜单 5 项；原生菜单项共存，仅做存在性断言；完整结构断言见 test-crossref-menu.ps1） ---'
$ctrls = @($xl.CommandBars.Item('Cell').Controls)
$names = $ctrls | ForEach-Object { $_.Caption }
"    顶层: $($names -join ' | ')"
Check (@($ctrls | Where-Object { $_.Caption -eq '插入附件链接（可多选）' }).Count -eq 1) '顶项1 插入附件链接'
Check (@($ctrls | Where-Object { $_.Caption -eq '插入文件夹引用' }).Count -eq 1)       '顶项2 插入文件夹引用'
Check (@($ctrls | Where-Object { $_.Caption -eq '插入底稿引用' }).Count -eq 1)        '顶项3 插入底稿引用'
Check (@($ctrls | Where-Object { $_.Caption -eq '归档（Re-Filing）' }).Count -eq 1)       '顶项4 归档（Re-Filing）（v1.8.0 起归档交给 Re-Filing）'
$popManage = @($ctrls | Where-Object { $_.Caption -eq '附件管理' })[0]
Check ($popManage.Type -eq 10 -and $popManage.Controls.Count -eq 5)          '子菜单「附件管理」=5 项'
Check (@($popManage.Controls | Where-Object { $_.Caption -eq '附件清单 / 体检' }).Count -eq 1) '  含 体检'
Check (@($popManage.Controls | Where-Object { $_.Caption -eq '附件断链修复' }).Count -eq 1)   '  含 断链修复'
Check (@($popManage.Controls | Where-Object { $_.Caption -eq '附件版本更新' }).Count -eq 1)    '  含 版本更新'
Check (@($popManage.Controls | Where-Object { $_.Caption -eq '重命名链接显示名' }).Count -eq 1) '  含 重命名链接显示名'
Check (@($popManage.Controls | Where-Object { $_.Caption -eq '附件删除（仅移除链接）' }).Count -eq 1) '  含 附件删除（2.0 起仅移除链接）'
Check (@($ctrls | Where-Object { $_.Caption -eq '归档' }).Count -eq 0)     '旧「归档」子菜单已更名为「附件管理」'
Check (@($ctrls | Where-Object { $_.Caption -eq '重命名链接显示名' }).Count -eq 0) '「重命名链接显示名」已移入子菜单（一级无残留）'

'--- 5) oracle 复核回归：G 列串行 / 路径防护（夹具手工构建，读侧逻辑未变） ---'
$wb2 = $xl.Workbooks.Add()
$null = $xl.Run('AttachLink_BuildIndexCore', $wb2)  # 先生成清单表（避免同名表归属问题，先登记再构造）
Set-Content "$attDir\v2file.pdf" -Value 'v2-content'
$h2v = Get-Sha256Hex "$attDir\v2file.pdf"
Add-AuditRawLines -AttachDir $attDir -Lines @(
    (New-AuditEvent -Arch 'v2file.pdf' -New $h2v -Ver 2 -At '2026-11-20T09:00:00' -Created '2026-11-18T22:00:00' -Updated '2026-11-20T09:00:00')
)
$ws2 = $wb2.Worksheets.Item(1)
$null = $ws2.Hyperlinks.Add($ws2.Cells.Item(1,1), ($attach + '\v2file.pdf'), '', 'V2')
$null = $ws2.Hyperlinks.Add($ws2.Cells.Item(2,1), ($attach + '\合同扫描件'), '', 'F')
$null = $ws2.Hyperlinks.Add($ws2.Cells.Item(3,1), ($attach + '\missing.pdf'), '', 'BROKEN')
$wb2.SaveAs("$wbDir\main2.xlsx", 51)
$null = $xl.Run('AttachLink_BuildIndexCore', $wb2)
$sheet2 = $wb2.Worksheets.Item($idxName)
$row = 4; $rows = @{}
while ($row -le 20) {
    $c3 = [string]$sheet2.Cells.Item($row, 3).Value2
    if ($c3) { $rows[$c3] = @{ F = [string]$sheet2.Cells.Item($row, 6).Value2; G = [string]$sheet2.Cells.Item($row, 7).Value2 } }
    $row++
}
Check ($rows["$attach\v2file.pdf"].G -like 'v1→v2*')                    'v2 文件行 G 列有更替记录'
Check ($rows["$attach\合同扫描件"].G -eq '')                            '文件夹行 G 列为空（不串行）'
Check ($rows["$attach\missing.pdf"].G -eq '')                           '断链行 G 列为空（不串行）'
Check ($rows["$attach\missing.pdf"].F -eq '—')                          '断链行 F=—'
# 外部绝对文件夹链接（父目录名恰为「附件」的外部路径）：显示「外部，未校验」
$extAttach = "$base\otherproj\附件"
New-Item -ItemType Directory -Force -Path "$extAttach\extfol" | Out-Null
Set-Content "$extAttach\extfol\x.pdf" -Value 'external'
$null = $ws2.Hyperlinks.Add($ws2.Cells.Item(4,1), "$extAttach\extfol", '', 'EXT')
$null = $xl.Run('AttachLink_BuildIndexCore', $wb2)
$sheet3 = $wb2.Worksheets.Item($idxName)
$row = 4; $extRow = $null
while ($row -le 20) {
    $c3 = [string]$sheet3.Cells.Item($row, 3).Value2
    if ($c3 -like '*extfol') { $extRow = @{ F = [string]$sheet3.Cells.Item($row, 6).Value2 }; break }
    $row++
}
Check ($extRow.F -eq '外部，未校验')                                   '外部绝对文件夹显示「外部，未校验」'
# 锁定文件（failCnt）+ 篡改并存：红字优先，不被「校验不可用」遮蔽（oracle #2）
$lockDir = "$attDir\锁定夹"
New-Item -ItemType Directory -Force -Path $lockDir | Out-Null
Set-Content "$lockDir\a.pdf" -Value 'orig'
Set-Content "$lockDir\b.pdf" -Value 'will-lock'
$null = $ws2.Hyperlinks.Add($ws2.Cells.Item(5,1), ($attach + '\锁定夹'), '', 'LK')
$null = $xl.Run('AttachLink_BuildIndexCore', $wb2)   # 先登记（锁定夹两文件入记录）
Set-Content "$lockDir\a.pdf" -Value 'TAMPERED'
$lockStream = [IO.File]::Open("$lockDir\b.pdf", 'Open', 'Read', 'None')   # 独占锁 → VBA 哈希失败
try {
    $null = $xl.Run('AttachLink_BuildIndexCore', $wb2)
    $sheet4 = $wb2.Worksheets.Item($idxName)
    $row = 4; $lkRow = $null
    while ($row -le 22) {
        $c3 = [string]$sheet4.Cells.Item($row, 3).Value2
        if ($c3 -like '*锁定夹') { $lkRow = @{ F = [string]$sheet4.Cells.Item($row, 6).Value2 }; break }
        $row++
    }
    "    锁定夹 F=[$($lkRow.F)]"
    Check ($lkRow.F -eq '■ 内容变更（含不可用）')                       '篡改红字优先于校验不可用（oracle #2）'
} finally {
    $lockStream.Close()
}
# 路径防护
$r1 = $xl.Run('AttachLink_InsertFolderCore', 'C:\')
Check ($r1 -like '失败：*根目录*')                                        '拒绝磁盘根目录'
$r2 = $xl.Run('AttachLink_InsertFolderCore', $attDir)
Check ($r2 -like '失败：*已位于*')                                        '拒绝附件夹内自引用'
$r3 = $xl.Run('AttachLink_InsertFolderCore', "$base\src\#夹名")
New-Item -ItemType Directory -Force -Path "$base\src\#夹名" | Out-Null
$r3 = $xl.Run('AttachLink_InsertFolderCore', "$base\src\#夹名")
Check ($r3 -like '失败：*#*')                                             '拒绝 # 文件夹名（引用模型：文件夹名即链接地址）'
try { $wb2.Close($false) } catch {}

'--- 6) 重复引用幂等：同一条目不重复登记、refs 随新格追加（归档时一次性复制） ---'
$cnt6a = (Read-Ledger).items.Count
$null = $xl.Run('AttachLink_InsertFolderCore', $srcRoot)
$recErr6 = $xl.Run('AttachLink_LedgerRegister', $wb.Worksheets.Item(1).Range('B1'), $srcRoot, '合同扫描件')
Check ($recErr6 -eq '')                                                     '重复引用登记成功'
$led6 = Read-Ledger
$dirItem6 = @($led6.items | Where-Object { $_.key -like 'dir:*' })[0]
$c6a = @($led6.items).Count
Check ($c6a -eq $cnt6a)                                                   "重复引用：不新建条目（前 $cnt6a / 后 $c6a；读 → 合并 → 写）"
Check (@($dirItem6.refs).Count -eq 2)                                     '新格引用同一文件夹：refs 追加 B1'
Check (-not (Test-Path "$attDir\合同扫描件(2)"))                          '重复引用：无 (2) 副本（引用模型无复制）'

try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
Start-Sleep 2
if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS（夹具已清理）' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）' }
