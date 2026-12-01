# =====================================================================
# AttachLink 删除附件功能测试（2.0 引用模型：只移除链接 + 撤台账登记）
# ---------------------------------------------------------------------
# 覆盖：登记链接识别（台账 cells[].at，不经附件夹地址）→ 链接删除 + 样式清除
#       + 边框填充保留 → 特殊表名（含 | 与单引号）重定位 → 未选项隔离
#       → 台账撤登记（格子删、refs 撤、空条目随删）→ 失败真实性（保护工作表 /
#       台账锁定）→ 遗留参数兼容（pathsJoined / confirmShared 不再使用，绝不删文件）
# 用法：powershell -ExecutionPolicy Bypass -File test-delete.ps1
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
$ErrorActionPreference = 'Stop'
$attach = [string]([char]0x9644 + [char]0x4EF6)
$base = Join-Path $env:TEMP 'opencode\deletetest'
$wbDir = "$base\proj"
$srcDir = "$base\src"
$attDir = "$wbDir\$attach"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$ledger = "$attDir\_history\RFsource_ledger.json"

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $srcDir, $wbDir | Out-Null
Set-Content "$srcDir\a.pdf" -Value 'A'
Set-Content "$srcDir\b.pdf" -Value 'B'
Set-Content "$srcDir\c.pdf" -Value 'C'
Set-Content "$srcDir\gone.pdf" -Value 'G'
Set-Content "$srcDir\p.pdf" -Value 'P'
Set-Content "$srcDir\bl.pdf" -Value 'BL'
Set-Content "$srcDir\z.pdf" -Value 'Z'

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
function Read-Ledger { Get-Content $ledger -Encoding UTF8 -Raw | ConvertFrom-Json }
function Find-Cell($doc, $at) { @($doc.cells | Where-Object { $_.at -eq $at })[0] }
function SrcKey([string]$p) {
    $h = [Security.Cryptography.SHA256]::Create()
    try { return (($h.ComputeHash([IO.File]::ReadAllBytes($p)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $h.Dispose() }
}
function Find-Doc($l) { @($l.docs | Where-Object { $_.file -eq $wbA })[0] }

try {
    $null = $xl.Workbooks.Open($xlam)
    # v1.6.4：加载项不再带 Workbook_Open，打开不隐式初始化——菜单、快捷键、应用事件都由显式初始化建立
    $null = $xl.Run('AttachLink_Initialize')
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Sheet1'
    $ws2 = $wb.Worksheets.Add()
    $ws2.Name = "S|2 'x"          # 表名含 | 与单引号：验证 Split(...,2) 重定位
    $wb.SaveAs("$wbDir\main.xlsx", 51)

    '--- 0) 引用模型插入（建立链接 + 台账登记；不复制） ---'
    $s0 = [string]$xl.Run('AttachLink_InsertCore', "$srcDir\a.pdf|$srcDir\b.pdf|$srcDir\gone.pdf", $ws.Range('A1:A3'))
    $null = $xl.Run('AttachLink_InsertCore', "$srcDir\c.pdf", $ws2.Range('A1'))
    $null = $xl.Run('AttachLink_InsertCore', "$srcDir\p.pdf", $ws.Range('A6'))
    $null = $xl.Run('AttachLink_InsertCore', "$srcDir\bl.pdf", $ws.Range('A7'))
    $null = $xl.Run('AttachLink_InsertCore', "$srcDir\z.pdf", $ws.Range('A8'))
    Check (Test-Path $ledger) '台账在 <附件夹>\_history\RFsource_ledger.json'
    Check (-not (Test-Path "$attDir\a.pdf") -and -not (Test-Path "$attDir\b.pdf")) '引用模型：附件夹内无副本（源文件留在源目录）'
    # A1 预置超链接样式 + 边框/填充（验证样式清除与格式保留）
    $ws.Cells.Item(1, 1).Font.Underline = 2                     # xlUnderlineStyleSingle
    $ws.Cells.Item(1, 1).Font.Color = 255
    $ws.Cells.Item(1, 1).Font.Bold = $true
    $ws.Cells.Item(1, 1).Borders.Item(7).LineStyle = 1          # xlEdgeLeft xlContinuous
    $ws.Cells.Item(1, 1).Borders.Item(7).Color = 16711680
    $ws.Cells.Item(1, 1).Interior.Color = 65535
    # gone.pdf 在登记之后被移走（模拟源文件后来消失；登记与链接仍在）
    Remove-Item "$srcDir\gone.pdf" -Force
    $wbA = $wb.Name
    $led0 = Read-Ledger
    Check (@($led0.items).Count -eq 7 -and @((Find-Doc $led0).cells).Count -eq 7) '台账：7 个条目、7 个格子建立'

    '--- 1) 直调 Core：移除 a.pdf / gone.pdf / 特殊表名 c.pdf 三条（不删文件） ---'
    $lf = [string][char]10
    $linksJ = "A1|Sheet1" + $lf + "A4|Sheet1" + $lf + "A1|S|2 'x"
    $summary = [string]$xl.Run('AttachLink_DeleteAttachmentCore', $wb, $linksJ, "")
    "    summary = $summary"
    Check (Test-Path "$srcDir\a.pdf") 'a.pdf（源文件）未被删除'
    Check (Test-Path "$srcDir\c.pdf") 'c.pdf（源文件）未被删除'
    Check (-not (Test-Path "$srcDir\gone.pdf")) 'gone.pdf 保持先前已被移走的状态（删除动作不碰文件）'
    $a1 = $ws.Cells.Item(1, 1)
    Check ($a1.Hyperlinks.Count -eq 0) 'A1 链接已删除'
    Check ("$($a1.Value2)" -eq '') 'A1 文本已清空'
    Check ([int]$a1.Font.Underline -eq -4142) 'A1 下划线已移除'
    Check ([int]$a1.Font.ColorIndex -eq -4105) 'A1 字体色恢复自动'
    Check (-not $a1.Font.Bold) 'A1 粗体已移除'
    Check ([int]$a1.Borders.Item(7).LineStyle -eq 1 -and [int]$a1.Borders.Item(7).Color -eq 16711680) 'A1 边框保留'
    Check ([int]$a1.Interior.Color -eq 65535) 'A1 填充保留'
    Check ($ws.Cells.Item(2, 1).Hyperlinks.Count -eq 1 -and "$($ws.Cells.Item(2, 1).Value2)" -ne '') 'A2 链接与文本未受影响'
    Check ($ws.Cells.Item(4, 1).Hyperlinks.Count -eq 0) 'A4（gone）链接已删除'
    Check ($ws2.Cells.Item(1, 1).Hyperlinks.Count -eq 0) '特殊表名页 A1 链接已删除'
    $led1 = Read-Ledger
    $doc1 = Find-Doc $led1
    Check ($null -eq (Find-Cell $doc1 "$wbA!Sheet1!A1")) '台账格子 A1 已删（a.pdf）'
    Check ($null -eq (Find-Cell $doc1 "$wbA!Sheet1!A4")) '台账格子 A4 已删（gone）'
    Check ($null -eq (Find-Cell $doc1 "$wbA!S|2 'x!A1")) '台账格子（特殊表名）已删'
    Check (@($led1.items | Where-Object { $_.key -eq (SrcKey "$srcDir\a.pdf") }).Count -eq 0) '条目 a.pdf 随 refs 清空一并删除'
    Check ($null -ne (Find-Cell $doc1 "$wbA!Sheet1!A2")) '台账格子 A2（b.pdf）保留'
    Check ($summary -like '*已移除 3 个链接*' -and $summary -like '*未删除任何文件*' -and $summary -notlike '*部分失败*') '汇总如实（3 链接、未删文件、无部分失败）'

    '--- 2) 失败真实性：保护工作表（链接删不掉 → 登记未撤，如实部分失败） ---'
    $ws.Protect()
    $s2 = [string]$xl.Run('AttachLink_DeleteAttachmentCore', $wb, "A6|Sheet1", "")
    $ws.Unprotect()
    "    summary = $s2"
    Check ($s2 -like '*1 个链接移除失败*' -and $s2 -like '*部分失败*') '保护工作表：linkDelFail 如实 + 部分失败'
    Check ($ws.Cells.Item(6, 1).Hyperlinks.Count -eq 1) '被保护单元格链接保留（如实失败而非假成功）'
    $led2 = Read-Ledger
    $doc2 = Find-Doc $led2
    Check ($null -ne (Find-Cell $doc2 "$wbA!Sheet1!A6")) '登记未撤（链接未删成不动台账）'

    '--- 3) 失败真实性：台账锁定（链接已移除，登记未撤如实报） ---'
    $fs3 = [IO.File]::Open($ledger, 'Open', 'Read', 'None')      # 独占锁定台账
    try {
        $s3 = [string]$xl.Run('AttachLink_DeleteAttachmentCore', $wb, "A7|Sheet1", "")
        "    summary = $s3"
        Check ($s3 -like '*部分失败*' -and $s3 -like '*台账登记未能撤销*') '台账锁定：如实报登记未能撤销'
        Check ($ws.Cells.Item(7, 1).Hyperlinks.Count -eq 0) 'A7 链接本体已移除'
    } finally { $fs3.Close() }
    $led3 = Read-Ledger
    $doc3 = Find-Doc $led3
    Check ($null -ne (Find-Cell $doc3 "$wbA!Sheet1!A7")) '锁定期残留登记可读（未损坏，归档端按 at 对账可清）'

    '--- 4) 遗留参数兼容：pathsJoined / confirmShared 传旧值 → 不删文件、照常移除 ---'
    $fsoObj = New-Object -ComObject Scripting.FileSystemObject
    $s4 = [string]$xl.Run('AttachLink_DeleteAttachmentCore', $wb, "A8|Sheet1", "$srcDir\z.pdf", $fsoObj, $true)
    "    summary = $s4"
    Check (Test-Path "$srcDir\z.pdf") '遗留参数：z.pdf（源文件）未被删除'
    Check ($ws.Cells.Item(8, 1).Hyperlinks.Count -eq 0) '遗留参数：A8 链接照常移除'
    $led4 = Read-Ledger
    $doc4 = Find-Doc $led4
    Check ($null -eq (Find-Cell $doc4 "$wbA!Sheet1!A8")) '遗留参数：台账格子 A8 已撤'

    '--- 5) 重复移除 / 无登记：不抛错、无残留副作用 ---'
    $s5 = [string]$xl.Run('AttachLink_DeleteAttachmentCore', $wb, "A1|Sheet1", "")
    Check ($s5 -like '*附件移除完成*' -or $s5 -like '*附件移除结束*') '重复移除：无登记格子安全处理（不抛错）'

    $wb.Close($false)
}
finally {
    if ($null -ne $xl) {
        $xl.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
}

if ($ok) { 'RESULT: PASS（删除附件全部断言通过）'; exit 0 } else { 'RESULT: FAIL'; exit 1 }
