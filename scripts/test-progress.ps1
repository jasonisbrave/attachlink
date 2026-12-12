# =====================================================================
# AttachLink 进度计数 / 归一化 / 重入守卫 / Web 路径闸门 回归（v1.9.3）
# ---------------------------------------------------------------------
# 1.9.3 轻量版：附件管理（清单/修复/删除/版本更新/迁移/哈希/台账/审计日志）已整体移除，
# 本套件只覆盖仍然存在的契约：
#   1. InsertCore 基本插入：直指原文件（绝对路径）、不建「附件」夹、不复制任何文件
#   2. 进度计数：ResetProgressCount → 插入 N 个文件 → GetProgressCount > 0
#   3. 保存前归一化：受保护工作表失败一次（TestRepointFail）→ 状态栏提醒；
#      解除保护后归一化成功，地址变为 附件\文件名 相对路径
#   4. 重入守卫：TestReentryProbe → Core 拒绝并记录；TestReentrySeen 一次性可读
#   5. 忙标志复位：TestThrowAtInsert 注入错误后，重试插入成功（忙标志已清）
#   6. 受保护工作表插入：明确拒绝、未复制任何文件；解除保护后重试成功
#   7. Web 路径闸门：TestWebPathGate 对 http(s) 拒绝；插入三个 Core 不再走该闸、仍写绝对地址
#   8. 批量排列：选中多少格写多少格（行优先）；不够时默认向下续排——多列连续选区按其列宽逐行，
#      单格 / 单列 / 不连续选区按末格所在列；续排跳过非空格
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-progress.ps1
# 期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败
# 红线：只结束自己拉起的实例；不触碰 %APPDATA% / %LOCALAPPDATA% 里的已安装加载项；不启动 Re-Filing*.exe。
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$repo = Split-Path -Parent $PSScriptRoot
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$bas  = Join-Path $repo 'src\AttachLink.bas'
$base = Join-Path $env:TEMP ('opencode\progresstest_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $base | Out-Null

$script:ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; Write-Host "FAIL: $label" } else { Write-Host "pass: $label" } }
function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class WG { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }'

function Start-Guard([uint32]$ProcId, [int]$Seconds) {
    # 防卡死：到点由独立隐藏进程按记下的进程号结束实例，测试记 FAIL 而不是无限期挂起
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
function Save-AllWorkbooks($wbs) {
    $n = 0
    try { $n = [int]$wbs.Count } catch { $n = 0 }
    for ($i = 1; $i -le $n; $i++) {
        $w = $null
        try { $w = $wbs.Item($i); $w.Saved = $true } catch {} finally { Release-Com $w }
    }
}

# 测试夹具：两份源文件
$srcDir  = Join-Path $base 'src'
New-Item -ItemType Directory -Force -Path $srcDir | Out-Null
$f1 = Join-Path $srcDir 'fd.pdf'
$f2 = Join-Path $srcDir 'report.docx'
Set-Content -LiteralPath $f1 -Value 'pdf'
Set-Content -LiteralPath $f2 -Value 'docx'

# 保存过的工作簿（InsertCore 要求 wb.Path 非空）
$projDir = Join-Path $base 'proj'
New-Item -ItemType Directory -Force -Path $projDir | Out-Null

$xl = $null; $wbs = $null; $guard = $null
$procId = [uint32]0
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    [void][WG]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    $guard = Start-Guard $procId 900
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run('AttachLink_Initialize')

    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $wb.SaveAs((Join-Path $projDir 'main.xlsx'), 51)

    '=== 1. InsertCore 基本插入：直指原文件，不建「附件」夹、不复制 ==='
    $cell = $ws.Cells.Item(1, 1)
    $summary = [string]$xl.Run('AttachLink_InsertCore', ($f1 + '|' + $f2), $cell)
    Check ($summary -like '已插入 2*') ("插入 2 个文件成功（实际：{0}）" -f ($summary -split "`r?`n")[0])
    $hlCount = [int]$ws.Hyperlinks.Count
    Check ($hlCount -eq 2) ("写入 2 条超链接（实际 {0} 条）" -f $hlCount)
    $addr1 = ''
    try { $addr1 = [string]$ws.Hyperlinks.Item(1).Address } catch {}
    Check ($addr1 -like ($f1 + '*')) ("链接地址直指原文件绝对路径（实际：{0}）" -f $addr1)
    Check (-not (Test-Path (Join-Path $projDir '附件'))) '不再创建「附件」文件夹'

    '=== 2. 进度计数：插入后 GetProgressCount > 0 ==='
    $null = $xl.Run('AttachLink_ResetProgressCount')
    $cell2 = $ws.Cells.Item(5, 1)
    $null = $xl.Run('AttachLink_InsertCore', $f1, $cell2)
    $pc = [int]$xl.Run('AttachLink_GetProgressCount')
    Check ($pc -gt 0) ("插入 1 个文件后进度计数 > 0（实际 {0}）" -f $pc)

    '=== 3. 保存前归一化：受保护表失败一次 → 状态栏提醒；解除后成功 ==='
    $wb2 = $xl.Workbooks.Add()
    $ws2 = $wb2.Worksheets.Item(1)
    $wb2.SaveAs((Join-Path $projDir 'norm.xlsx'), 51)
    $attDir2 = Join-Path $projDir ([string]([char]0x9644 + [char]0x4EF6))
    New-Item -ItemType Directory -Force -Path $attDir2 | Out-Null
    $f3 = Join-Path $attDir2 'fd.pdf'
    Set-Content -LiteralPath $f3 -Value 'pdf'
    $c2 = $ws2.Cells.Item(1, 1)
    $hl2 = $null
    try {
        $null = $ws2.Hyperlinks.Add($c2, $f3, '', 'fd')
        $hl2 = $c2.Hyperlinks.Item(1)
        $hl2.Address = $f3
    } finally { Release-Com $hl2 }
    $ws2.Protect()
    $null = $xl.Run('AttachLink_TestRepointFail', 1)
    $fixed = [int]$xl.Run('NormalizeAttachmentLinks', $wb2)
    Check ($fixed -eq 1) ("受保护表 + 注入改指失败：归一化报 1 条失败（实际 {0}）" -f $fixed)
    $null = $xl.Run('AttachLink_NotifyNormalizeFailure', $wb2)
    Check ([string]$xl.StatusBar -like '*未能归一化为相对路径*') ("失败后 NotifyNormalizeFailure 在状态栏提醒（状态栏 [{0}]）" -f [string]$xl.StatusBar)
    $null = $xl.Run('AttachLink_TestRepointFail', 0)
    $ws2.Unprotect()
    $fixed2 = [int]$xl.Run('NormalizeAttachmentLinks', $wb2)
    Check ($fixed2 -eq 0) ("解除保护后归一化成功：0 条失败（实际 {0}）" -f $fixed2)
    $addr2 = ''
    try { $addr2 = [string]$c2.Hyperlinks.Item(1).Address } catch {}
    Check ($addr2 -like '*附件\fd.pdf') ("归一化后地址变为相对路径（实际：{0}）" -f $addr2)
    $xl.StatusBar = $false
    # 无失败记录的底稿：Notify 不改状态栏（失败记录按底稿记账，norm.xlsx 的记录保留；
    # 记账键按文件夹归组，因此另存到独立目录再验）
    $projDir3 = Join-Path $base 'proj_clean'
    New-Item -ItemType Directory -Force -Path $projDir3 | Out-Null
    $wb3 = $xl.Workbooks.Add()
    $wb3.SaveAs((Join-Path $projDir3 'clean.xlsx'), 51)
    $null = $xl.Run('AttachLink_NotifyNormalizeFailure', $wb3)
    $sbAfter = [string]$xl.StatusBar
    # Excel 复位后的 StatusBar 读回可能是布尔 False 或字符串 "FALSE"，按内容判断
    Check (-not ($sbAfter -like '*未能归一化*')) ("无失败记录的底稿：Notify 不改状态栏（实际 [{0}]）" -f $sbAfter)
    try { $wb3.Saved = $true; $wb3.Close($false) } catch {}
    Release-Com $wb3; $wb3 = $null
    try { $wb2.Saved = $true; $wb2.Close($false) } catch {}
    Release-Com $wb2; $wb2 = $null
    Release-Com $ws2; $ws2 = $null

    '=== 4. 重入守卫：探测 → Core 拒绝 → Seen 一次性可读 ==='
    $null = $xl.Run('AttachLink_TestReentryProbe')
    $cell3 = $ws.Cells.Item(9, 1)
    $summary3 = [string]$xl.Run('AttachLink_InsertCore', $f1, $cell3)
    Check ($summary3 -like '*[重入探测]*' -and $summary3 -like '*已有操作正在进行*') ("探测被消费且记入摘要（实际：{0}）" -f (($summary3 -split "`r?`n")[0]))
    $seen = [string]$xl.Run('AttachLink_TestReentrySeen')
    Check ($seen -like '*已有操作正在进行*') ("TestReentrySeen 读到拒绝文案（实际：{0}）" -f $seen)
    $seen2 = [string]$xl.Run('AttachLink_TestReentrySeen')
    Check ($seen2 -eq '') ('TestReentrySeen 一次性：再读为空')
    $xr = [string]$xl.Run('AttachLink_InsertCrossRefCore', (Join-Path $base 'no-such.xlsx'), 'Sheet1', $ws.Cells.Item(21, 1))
    Check ($xr -like '失败：*目标底稿不存在*') ("忙标志已复位：底稿引用正常拒绝缺文件（实际：{0}）" -f $xr)

    '=== 5. 忙标志复位：注入错误后重试成功 ==='
    $null = $xl.Run('AttachLink_TestThrowAtInsert', 1)
    $cell4 = $ws.Cells.Item(13, 1)
    $summary4 = [string]$xl.Run('AttachLink_InsertCore', $f2, $cell4)
    Check ($summary4 -like '失败：AttachLink_InsertCore*测试注入的未处理错误*') ("注入错误被包装为失败（实际：{0}）" -f $summary4)
    $summary5 = [string]$xl.Run('AttachLink_InsertCore', $f2, $cell4)
    Check ($summary5 -like '已插入 1*') ('忙标志已复位：重试插入成功')

    '=== 6. 受保护工作表插入：明确拒绝、未复制任何文件 ==='
    $ws.Protect()
    $cell5 = $ws.Cells.Item(17, 1)
    $summary6 = [string]$xl.Run('AttachLink_InsertCore', $f1, $cell5)
    Check ($summary6 -like '*未复制任何文件*') ("受保护表拒绝并声明未复制任何文件（实际：{0}）" -f (($summary6 -split "`r?`n")[0]))
    Check ($summary6 -like '*受保护*') ('拒绝文案点明工作表受保护')
    Check ([int]$ws.Hyperlinks.Count -eq 5) '受保护表没有写入超链接（仍为此前累计的 5 条）'
    $ws.Unprotect()
    $summary7 = [string]$xl.Run('AttachLink_InsertCore', $f1, $cell5)
    Check ($summary7 -like '已插入 1*') ('解除保护后重试插入成功')

    '=== 7. Web 路径闸门 ==='
    $gateWeb = [string]$xl.Run('AttachLink_TestWebPathGate', 'https://example.com/a.xlsx')
    Check ($gateWeb -like '*网页路径*' -and $gateWeb -like '*另存到本地*') ("http(s) 被闸门拒绝（实际：{0}）" -f $gateWeb)
    $gateLocal = [string]$xl.Run('AttachLink_TestWebPathGate', 'C:\a\b.xlsx')
    Check ($gateLocal -eq '') ("本地路径不受闸门限制（实际：[{0}]）" -f $gateLocal)
    $srcText = ''
    if (Test-Path -LiteralPath $bas) { $srcText = [IO.File]::ReadAllText($bas, [Text.Encoding]::UTF8) }
    $crossCore = ''
    $m = [regex]::Match($srcText, '(?s)Function InsertCrossRefCoreInner.*?End Function')
    if ($m.Success) { $crossCore = $m.Value }
    Check ($crossCore.Length -gt 0) '源码：能定位 InsertCrossRefCoreInner'
    Check ($crossCore -notmatch 'IsWebPathWorkbook') ('源码：底稿引用 Core 不再走网页路径闸门（{0}）' -f $crossCore.Length)
    Check ($crossCore -match 'GetAbsolutePathName\(targetPath\)') '源码：底稿引用仍写目标底稿的绝对地址'

    '=== 8. 批量排列：选中多少格写多少格；不够时默认向下续排 ==='
    function Link-Addrs($sheet) {
        $out = @()
        $n = [int]$sheet.Hyperlinks.Count
        for ($i = 1; $i -le $n; $i++) { $out += [string]$sheet.Hyperlinks.Item($i).Range.Address($false, $false) }
        return ($out -join ',')
    }
    function First-Line([string]$s) { return ($s -split "`r?`n")[0] }
    $wb4 = $xl.Workbooks.Add()
    $ws4 = $wb4.Worksheets.Item(1)
    $wb4.SaveAs((Join-Path $projDir 'dir.xlsx'), 51)
    # a. 单格 + 3 个文件：向下
    $s8a = [string]$xl.Run('AttachLink_InsertCore', (@($f1, $f2, $f1) -join '|'), $ws4.Cells.Item(10, 2))
    Check ($s8a -like '已插入 3*') ("单格选区插入 3 个文件成功（实际：{0}）" -f (First-Line $s8a))
    Check ((Link-Addrs $ws4) -eq 'B10,B11,B12') ("单格选区：向下排列（实际：{0}）" -f (Link-Addrs $ws4))
    Check ($s8a -like '*已自动向下扩展 2 格*') '单格选区：汇总说明已向下扩展 2 格'
    # b. 单列三格 + 5 个文件：选区 3 格 + 向下 2 格
    $col = $ws4.Range($ws4.Cells.Item(20, 2), $ws4.Cells.Item(22, 2))
    $s8b = [string]$xl.Run('AttachLink_InsertCore', (@($f1, $f2, $f1, $f2, $f1) -join '|'), $col)
    Check ((Link-Addrs $ws4) -like '*B20,B21,B22,B23,B24') ("单列选区：填满选区后向下（实际：{0}）" -f (Link-Addrs $ws4))
    Check ($s8b -like '*已自动向下扩展 2 格*') '单列选区：汇总说明已向下扩展 2 格'
    # c. 一行三格 + 5 个文件：填满该行后，在下一行按同样的列宽续排（不向右）
    $row = $ws4.Range($ws4.Cells.Item(2, 2), $ws4.Cells.Item(2, 4))
    $s8c = [string]$xl.Run('AttachLink_InsertCore', (@($f1, $f2, $f1, $f2, $f1) -join '|'), $row)
    Check ((Link-Addrs $ws4) -like '*B2,C2,D2,B3,C3*') ("一行选区：下一行按同样列宽续排（实际：{0}）" -f (Link-Addrs $ws4))
    Check ($s8c -like '*已自动向下扩展 2 格*') '一行选区：汇总说明已向下扩展 2 格'
    Check ((Link-Addrs $ws4) -notlike '*E2*') '一行选区：没有向右写到 E2'
    # d. 两行两列的块 + 7 个文件：块内 4 格 + 下方同样列宽 3 格
    $blk = $ws4.Range($ws4.Cells.Item(30, 2), $ws4.Cells.Item(31, 3))
    $s8d = [string]$xl.Run('AttachLink_InsertCore', (@($f1, $f2, $f1, $f2, $f1, $f2, $f1) -join '|'), $blk)
    Check ((Link-Addrs $ws4) -like '*B30,C30,B31,C31,B32,C32,B33*') ("块选区：按行优先填满后下方续排（实际：{0}）" -f (Link-Addrs $ws4))
    Check ($s8d -like '*已自动向下扩展 3 格*') '块选区：汇总说明已向下扩展 3 格'
    # e. 续排跳过非空格（选中的格子照常写入）
    $ws4.Cells.Item(41, 2).Value2 = 'x'
    $row2 = $ws4.Range($ws4.Cells.Item(40, 2), $ws4.Cells.Item(40, 4))
    $null = $xl.Run('AttachLink_InsertCore', (@($f1, $f2, $f1, $f2, $f1) -join '|'), $row2)
    Check ((Link-Addrs $ws4) -like '*B40,C40,D40,C41,D41*') ("续排跳过非空格 B41（实际：{0}）" -f (Link-Addrs $ws4))
    Check ([string]$ws4.Cells.Item(41, 2).Value2 -eq 'x') '非空格 B41 未被覆盖'
    # f. 同一行里 Ctrl 多选的两段：不连续选区按末格所在列向下
    $multi = $ws4.Range('G50,I50')   # 多段地址直接拼成字符串；PowerShell 调不了 Application.Union
    $null = $xl.Run('AttachLink_InsertCore', (@($f1, $f2, $f1) -join '|'), $multi)
    Check ((Link-Addrs $ws4) -like '*G50,I50,I51*') ("不连续选区：末格所在列向下（实际：{0}）" -f (Link-Addrs $ws4))
    # g. 汇总不再出现向右扩展的说法
    Check (($s8a + $s8b + $s8c + $s8d) -notlike '*向右*') '汇总不再出现「向右」'
    try { $wb4.Saved = $true; $wb4.Close($false) } catch {}
    Release-Com $wb4; $wb4 = $null
    Release-Com $ws4; $ws4 = $null

    try { $wb.Saved = $true; $wb.Close($false) } catch {}
    Release-Com $wb; $wb = $null
    Release-Com $ws; $ws = $null
} catch {
    Check $false ("执行异常: " + $_.Exception.Message.Split("`n")[0])
} finally {
    if ($null -ne $guard) { try { if (-not $guard.HasExited) { $guard.Kill() } } catch {} }
    if ($null -ne $xl) { try { Save-AllWorkbooks $xl.Workbooks } catch {}; try { $xl.Quit() } catch {} }
    Release-Com $xl
    if ($procId -gt 0) {
        $exited = Wait-Exit $procId 30
        if (-not $exited) { try { Stop-Process -Id $procId -Force } catch {}; Write-Host "    已清理残留测试实例 pid=$procId" }
    }
    Start-Sleep -Seconds 1
    try { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue } catch {}
}
Write-Host ("RESULT: " + $(if ($script:ok) { 'PASS' } else { 'FAIL' }))
if ($script:ok) { exit 0 } else { exit 1 }
