# =====================================================================
# 附件目录（归档导航台账）—— 回归测试
# ---------------------------------------------------------------------
# 覆盖：生成「！附件目录.xlsx」、五列内容与相对超链接、纯文本单元格按文件名兜底、
#       工作簿导航（SubAddress 指到单元格）、自动筛选 / 表头批注 / 打印区域 / 缩放、
#       非本加载项文件拒绝覆盖、重跑保留 F 列以后的人工列。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-catalog.ps1
#       期望末行 RESULT: PASS
# 编码：本文件含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
if (-not (Test-Path -LiteralPath $xlam)) { throw "找不到 $xlam，请先 build\build.ps1" }

$ok = $true
function Check($cond, $label) {
    if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" }
}

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('AttachLinkCat_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$attach = Join-Path $tmp '附件'
$sub = Join-Path $attach '子文件夹'
New-Item -ItemType Directory -Force -Path $sub | Out-Null
Set-Content -LiteralPath (Join-Path $attach '报表A.xlsx') -Value 'x' -Encoding ASCII
Set-Content -LiteralPath (Join-Path $attach '说明.txt') -Value 'y' -Encoding ASCII
Set-Content -LiteralPath (Join-Path $sub '底稿B.pdf') -Value 'z' -Encoding ASCII
Set-Content -LiteralPath (Join-Path $attach '~$临时.docx') -Value 't' -Encoding ASCII

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $null = $xl.Workbooks.Open((Resolve-Path $xlam).Path)
    $null = $xl.Run('AttachLink_Initialize')

    # ---- 造归档底稿：4101 有相对链接 / 绝对链接 / 纯文本；4103 只有一条链接 ----
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = '审定表'
    $ws.Range('A1').Value2 = '报表A.xlsx'
    $null = $ws.Hyperlinks.Add($ws.Range('A1'), '附件\报表A.xlsx', '', '报表A.xlsx')
    $ws.Range('B2').Value2 = '说明.txt'
    $null = $ws.Hyperlinks.Add($ws.Range('B2'), (Join-Path $attach '说明.txt'), '', '说明.txt')
    $ws.Range('C3').Value2 = 'C:\旧电脑\项目\底稿B.pdf'
    $ws.Range('D4').Value2 = 'C:\旧电脑\项目\无关附件.docx'
    $ws2 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws)
    $ws2.Name = '明细表'
    $ws2.Range('A1').Value2 = '报表A.xlsx'
    $null = $ws2.Hyperlinks.Add($ws2.Range('A1'), '附件/子文件夹/底稿B.pdf', '', '底稿B')
    $p1 = Join-Path $tmp '4101 货币资金.xlsx'
    $wb.SaveAs($p1, 51)
    $wb.Close($false)

    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = '审定表'
    $ws.Range('A1').Value2 = '报表A.xlsx'
    $null = $ws.Hyperlinks.Add($ws.Range('A1'), '附件\报表A.xlsx', '', '报表A.xlsx')
    $p2 = Join-Path $tmp '4103 应收票据.xlsx'
    $wb.SaveAs($p2, 51)
    $wb.Close($false)

    # ---- 第一次生成 ----
    $msg = [string]$xl.Run('AttachLink_BuildCatalogCore', $tmp)
    $cat = Join-Path $tmp '！附件目录.xlsx'
    Check ($msg -like '已生成附件目录：*') "返回汇总（$msg）"
    Check (Test-Path -LiteralPath $cat) '在同级目录生成「！附件目录.xlsx」'

    $cw = $xl.Workbooks.Open($cat, 0, $true)
    $cs = $cw.Worksheets.Item('附件目录')
    Check ($cs.Range('A1').Text -eq '附件目录') 'A1 标题'
    Check ($cs.Range('A3').Text -eq '超链接位置' -and $cs.Range('B3').Text -eq '显示名称' -and $cs.Range('C3').Text -eq '对应附件') 'R3 前三列表头'
    Check ($cs.Range('D3').Text -eq '操作人' -and $cs.Range('E3').Text -eq '修改时间') 'R3 后两列表头（与参考文件一致）'
    Check ($cs.Range('A2').Text -match '^共 5 条超链接') "副标题条数（实际：$($cs.Range('A2').Text)）"

    $rows = @()
    for ($r = 4; $r -le 12; $r++) { $rows += $cs.Range("A$r").Text }
    Check ($rows[0] -eq '4101 货币资金.xlsx · 审定表!A1') "第一条=第一本底稿第一格（$($rows[0])）"
    Check ($rows[1] -eq '4101 货币资金.xlsx · 审定表!B2') "第二条=第二格（$($rows[1])）"
    Check ($rows[2] -eq '4101 货币资金.xlsx · 审定表!C3') "第三条=纯文本兜底命中附件（$($rows[2])）"
    Check ($rows[3] -eq '4101 货币资金.xlsx · 明细表!A1') "第四条=第二张表（$($rows[3])）"
    Check ($rows[4] -eq '4103 应收票据.xlsx · 审定表!A1') "第五条=第二本底稿（$($rows[4])）"
    Check ($rows[5] -eq '') '无多余行（6 条后为空）'
    Check ($cs.Cells(4, 1).Hyperlinks.Count -eq 1) 'A4 有工作簿导航超链接'
    Check ($cs.Cells(4, 1).Hyperlinks.Item(1).Address -like '*4101 货币资金.xlsx') "导航用相对地址（$($cs.Cells(4,1).Hyperlinks.Item(1).Address)）"
    Check ($cs.Cells(4, 1).Hyperlinks.Item(1).SubAddress -eq "'审定表'!A1") "SubAddress 指到单元格（$($cs.Cells(4,1).Hyperlinks.Item(1).SubAddress)）"
    Check ($cs.Cells(4, 3).Hyperlinks.Item(1).Address -like '*附件\报表A.xlsx') "附件用相对地址（$($cs.Cells(4,3).Hyperlinks.Item(1).Address)）"
    Check ($cs.Cells(4, 3).Text -eq '报表A.xlsx') 'C 列显示文件名'
    Check ($cs.Cells(5, 3).Hyperlinks.Item(1).Address -like '*附件\说明.txt') '绝对链接被改写成相对'
    Check ($cs.Cells(6, 3).Hyperlinks.Item(1).Address -like '*附件\子文件夹\底稿B.pdf') '纯文本按文件名解析到子文件夹'
    Check ($cs.Cells(7, 3).Hyperlinks.Item(1).Address -like '*附件\子文件夹\底稿B.pdf') '正斜杠链接解析'
    Check ($cs.Cells(4, 4).Text -eq '') '操作人一列留空（本加载项不记操作日志）'
    Check ($cs.Cells(4, 5).Text -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$') "修改时间取文件时间（$($cs.Cells(4,5).Text)）"
    Check ($cs.Cells(6, 5).Text -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$') "子文件夹里的附件也有修改时间（$($cs.Cells(6,5).Text)）"

    # 版式：自动筛选、表头批注、打印区域、缩放
    Check ($cs.AutoFilterMode) '自动筛选已打开'
    Check ($cs.AutoFilter.Range.Address($false, $false) -eq 'A3:E8') "筛选范围 = 表头 + 5 行数据（$($cs.AutoFilter.Range.Address($false, $false))）"
    Check ($cs.Cells(3, 1).Comment.Text() -like '*单击打开对应底稿*') 'A3 表头批注'
    Check ($cs.Cells(3, 5).Comment.Text() -like '*最后修改时间*') 'E3 表头批注'
    Check ($cs.PageSetup.PrintArea -match 'A\$1:\$E\$12') "打印区域 = A1:E12（$($cs.PageSetup.PrintArea)）"
    Check ($cw.Windows(1).Zoom -eq 95) "缩放 95%（$($cw.Windows(1).Zoom)）"
    $cw.Close($false)

    # ---- 重跑：A:E 重建、F 列以后的人工列保留、条数不变 ----
    $cw = $xl.Workbooks.Open($cat)
    $cw.Worksheets.Item('附件目录').Cells(4, 6).Value2 = '人工备注'
    $cw.Save()
    $cw.Close($false)
    $msg2 = [string]$xl.Run('AttachLink_BuildCatalogCore', $tmp)
    Check ($msg2 -like '已生成附件目录：*') '重跑成功'
    $cw = $xl.Workbooks.Open($cat, 0, $true)
    $cs = $cw.Worksheets.Item('附件目录')
    Check ($cs.Cells(4, 6).Text -eq '人工备注') '重跑保留 F 列人工内容'
    Check ($cs.Range('A2').Text -match '^共 5 条超链接') '重跑不重复登记'
    Check ($cs.Cells(4, 5).Text -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$') '重跑后修改时间仍在'
    $toolRow = ''
    $verRow = ''
    for ($r = 4; $r -le 20; $r++) {
        if ($cs.Cells($r, 1).Text -eq 'Tool') { $toolRow = $cs.Cells($r, 2).Text }
        if ($cs.Cells($r, 1).Text -eq 'Version') { $verRow = $cs.Cells($r, 2).Text }
    }
    Check ($toolRow -eq 'AttachLink') "归属标记 Tool = AttachLink（$toolRow）"
    Check ($verRow -eq [string]$xl.Run('AttachLink_GetVersion')) "归属标记 Version = $([string]$xl.Run('AttachLink_GetVersion'))（$verRow）"
    $cw.Close($false)

    # ---- 拒绝覆盖：同名文件但不是本加载项生成 ----
    $foreign = Join-Path $tmp '！附件目录.xlsx'
    Remove-Item -LiteralPath $foreign -Force
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = '附件目录'
    $ws.Range('A1').Value2 = '别人做的目录'
    $wb.SaveAs($foreign, 51)
    $wb.Close($false)
    $msg3 = [string]$xl.Run('AttachLink_BuildCatalogCore', $tmp)
    Check ($msg3 -like '*不是本加载项生成*') "拒绝覆盖外来文件（$msg3）"
    $cw = $xl.Workbooks.Open($foreign, 0, $true)
    Check ($cw.Worksheets.Item('附件目录').Range('A1').Text -eq '别人做的目录') '外来文件内容未被改动'
    $cw.Close($false)

    # ---- 外来文件连「附件目录」表都没有：拒绝时不得加表 / 改名 ----
    Remove-Item -LiteralPath $foreign -Force
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Sheet1'
    $ws.Range('A1').Value2 = '别人的工作簿'
    $wb.SaveAs($foreign, 51)
    $wb.Close($false)
    $msg4 = [string]$xl.Run('AttachLink_BuildCatalogCore', $tmp)
    Check ($msg4 -like '*没有*附件目录*工作表*') "无目录表的外来文件也被拒绝（$msg4）"
    $cw = $xl.Workbooks.Open($foreign, 0, $true)
    Check ($cw.Worksheets.Count -eq 1 -and $cw.Worksheets.Item(1).Name -eq 'Sheet1') '拒绝时没有给外来文件加表或改名'
    Check ($cw.Worksheets.Item(1).Range('A1').Text -eq '别人的工作簿') '无目录表的外来文件内容未被改动'
    $cw.Close($false)

    # ---- 空归档目录：0 条链接也能生成完整版式 ----
    $empty = Join-Path $tmp 'empty'
    New-Item -ItemType Directory -Force -Path $empty | Out-Null
    $msg5 = [string]$xl.Run('AttachLink_BuildCatalogCore', $empty)
    Check ($msg5 -like '*0 条链接*') "空目录生成 0 条链接（$msg5）"
    $catEmpty = Join-Path $empty '！附件目录.xlsx'
    Check (Test-Path -LiteralPath $catEmpty) '空目录也生成「！附件目录.xlsx」'
    $cw = $xl.Workbooks.Open($catEmpty, 0, $true)
    $cs = $cw.Worksheets.Item('附件目录')
    Check ($cs.Range('A2').Text -match '^共 0 条超链接') "空目录副标题（$($cs.Range('A2').Text)）"
    Check ($cs.AutoFilterMode) '空目录也有表头筛选'
    Check ($cs.PageSetup.PrintArea -match 'A\$1:\$E\$') "空目录打印区域（$($cs.PageSetup.PrintArea)）"
    $cw.Close($false)
} finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Start-Sleep -Milliseconds 300
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

''
if ($ok) { 'RESULT: PASS' } else { 'RESULT: FAIL'; exit 1 }
