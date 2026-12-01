# =====================================================================
# AttachLink v1.8.1 源文件更新同步回归（联合作者 YehOlt 的 Issue #3）
# 场景：登记路径上的源文件被新版覆盖 → 体检提示 → 确认后走受控替换（链接不变、基线 +1、更替记录留痕、不另存）。
# 覆盖：未变化不提示 / 源已更新（替换副本）/ 触碰不改内容（不算变化）/ Re-Filing 同步过的副本（只登记更替）/
#       真篡改仍是「■ 内容变更」不碰 / 登记路径失效（跳过并说明）/ 多单元格引用同一副本只算一个 /
#       基线损坏时拒绝执行 / 台账条目原地更新（key、recorded 不变）/ 不留临时文件 / 版本
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-source-sync.ps1 [-Python C:\Python314\python.exe]
# 期望末行：RESULT: PASS
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
param([string]$Python = 'C:\Python314\python.exe')
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# ---------------------------------------------------------------------
# 2.0 引用模型（1.9.0 预研）：插入不再复制入附件夹，本套件所测的「源文件更新
# 同步（受控替换附件夹副本）」失去前提，随特性一并挂起：待 J5（附件版本更新 /
# 同步的去留与重定义）决策后重写或移除。当前直接跳过，不计入失败。
# 详见 docs\AttachLink-1.9.0预研-引用登记与归档一次切换模型.md §3。
# ---------------------------------------------------------------------
Write-Host 'SKIP: 源文件更新同步（SyncSourceUpdates）建立在插入即复制模型上；2.0 引用模型下挂起，待 J5 决策后重写或移除。'
exit 0

$attach = [string]([char]0x9644 + [char]0x4EF6)   # 附件
$base = Join-Path $env:TEMP 'opencode\sourcessynctest'
$proj = "$base\proj"
$attDir = "$proj\$attach"
$histDir = "$attDir\_history"
$logPath = "$histDir\RFsource_ledger.json"
$basePath = "$attDir\_attachlink_baseline.csv"
$wbAName = [string]([char]0x5E95) + [char]0x7A3F + 'A.xlsx'      # 底稿A.xlsx
$idxName = $attach + [string]([char]0x6E05) + [string]([char]0x5355)   # 附件清单
$srcA = "$base\s\a.pdf"; $srcB = "$base\s\b.pdf"; $srcC = "$base\s\c.pdf"; $srcD = "$base\s\d.pdf"; $srcE = "$base\s\sub\e.pdf"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path "$base\s\sub", $proj | Out-Null
Set-Content $srcA -Value 'A-v1' -NoNewline
Set-Content $srcB -Value 'B-v1' -NoNewline
Set-Content $srcC -Value 'C-v1' -NoNewline
Set-Content $srcD -Value 'D-v1' -NoNewline
Set-Content $srcE -Value 'E-v1' -NoNewline

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
function Sha([string]$p) {
    $h = [Security.Cryptography.SHA256]::Create()
    try { return (($h.ComputeHash([IO.File]::ReadAllBytes($p)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $h.Dispose() }
}
function Read-Text([string]$p) { return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) }
function Baseline([string]$key) {   # 返回 @{ hash; ver; t1; t2 } 或 $null
    foreach ($l in (Read-Text $basePath) -split "`r?`n") { $p = $l -split '\|'; if ($p.Count -ge 4 -and $p[0] -ceq $key) { return @{ hash = $p[1]; ver = [int]$p[2]; t1 = $p[3]; t2 = $p[4] } } }
    return $null
}
function Ledger() { return (Read-Text $logPath) | ConvertFrom-Json }
function LedgerItem($led, [string]$arch) { return @($led.items | Where-Object { $_.arch -ceq $arch })[0] }
function IndexRow([string]$rel, [string]$loc) {   # 按相对路径 + 所在位置找清单行：返回 @{ F; G } 或 $null
    $xl = $script:xl; $sheet = $script:wbA.Worksheets.Item($idxName)
    $row = 4
    while ($row -le 200) {
        $c = [string]$sheet.Cells.Item($row, 3).Value2; $d = [string]$sheet.Cells.Item($row, 4).Value2
        if ($c -ceq $rel -and $d -ceq $loc) { return @{ F = [string]$sheet.Cells.Item($row, 6).Value2; G = [string]$sheet.Cells.Item($row, 7).Value2 } }
        if ($c -eq '' -and $d -eq '' -and $row -gt 6) { break }
        $row++
    }
    return $null
}
function Build-Index { return [string]$script:xl.Run('AttachLink_BuildIndexCore', $script:wbA) }
function Sync-Plan { return [string]$script:xl.Run('AttachLink_SyncSourceUpdatesCore', $script:wbA) }
function Sync-Apply { return [string]$script:xl.Run('AttachLink_SyncSourceUpdatesCore', $script:wbA, 1) }

$xl = $null
$killer = $null
$sentinel = "$base\done.flag"
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    Add-Type -Namespace WP -Name U32g -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
    [uint32]$xlPid = 0
    [void][WP.U32g]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
    # 超时兜底：4 分钟后脚本仍未结束（COM 卡死在模态框）→ 按 PID 结束本实例
    $killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
        "Start-Sleep -Seconds 240; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }"
    $null = $xl.Workbooks.Open($xlam)                  # 第一时间装载 dist 副本（防常驻看门狗抢装）
    $null = $xl.Run('AttachLink_Initialize')           # v1.6.4：显式初始化
    $xl.DisplayAlerts = $false

    $wbA = $xl.Workbooks.Add()
    $wbA.SaveAs("$proj\$wbAName", 51)
    $ws = $wbA.Worksheets.Item(1)
    $wbA.Activate()
    $null = $xl.Run('AttachLink_InsertCore', "$srcA|$srcB|$srcC|$srcD", $ws.Range('A1:A4'))
    $null = $xl.Run('AttachLink_InsertCore', $srcE, $ws.Range('C1'))

    '--- 0) 版本 ---'
    $ver = [string]$xl.Run('AttachLink_GetVersion')
    $expectVer = [regex]::Match([IO.File]::ReadAllText($basSrc, [Text.Encoding]::UTF8), 'ATTACHLINK_VERSION As String = "([0-9.]+)"').Groups[1].Value
    Check ($ver -eq '1.8.1' -and $expectVer -eq '1.8.1') "GetVersion=1.8.1（实际 $ver，源码 $expectVer）"

    '--- 1) 源文件未变化：体检不多话，同步无事可做 ---'
    $msg = Build-Index
    Check ($msg -like '*内容基线全部一致*' -and $msg -notlike '*登记路径*') '1 体检汇总不提登记路径'
    $r = IndexRow "$attach\a.pdf" 'Sheet1!A1'
    Check ($r.F -ceq '一致 v1' -and $r.G -eq '') '1 a.pdf：一致 v1，无更替记录'
    $plan = Sync-Plan
    Check ($plan -like '无需同步*' -and $plan -notlike '*登记路径失效*') "1 比对：无需同步（$($plan -replace "`r`n", ' | '))"
    $applied = Sync-Apply
    Check ($applied -like '无需同步*') '1 没有候选时 apply 也不做任何事'
    $keyA = (LedgerItem (Ledger) 'a.pdf').key
    $recA = (LedgerItem (Ledger) 'a.pdf').recorded

    '--- 2) 源文件已被新版覆盖：体检提示 → 同步走受控替换 ---'
    Start-Sleep -Milliseconds 1100            # 让修改时间可测
    Set-Content $srcA -Value 'A-v2-longer-content' -NoNewline
    $msg = Build-Index
    Check ($msg -like '*登记路径上的文件发生变化 1 个（a.pdf）*') '2 体检汇总：登记路径上的文件发生变化 1 个（a.pdf）'
    $r = IndexRow "$attach\a.pdf" 'Sheet1!A1'
    Check ($r.F -ceq '一致 v1 ■ 源文件已更新') "2 a.pdf 行：一致 v1 ■ 源文件已更新（实际：$($r.F)）"
    $r2 = IndexRow "$attach\b.pdf" 'Sheet1!A2'
    Check ($r2.F -ceq '一致 v1') '2 b.pdf 行不受影响'
    $plan = Sync-Plan
    $mtA = (Get-Item $srcA).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); $mtCopy = (Get-Item "$attDir\a.pdf").LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
    Check ($plan -like "*`n· a.pdf：源文件 $mtA，副本 $mtCopy*") "2 候选清单列出附件名与两边修改时间"
    Check ($plan -like '*同步将走受控替换流程*' -and $plan -notlike '失败：*') '2 只比对不改动：返回清单而非执行'
    Check ((Get-Content "$attDir\a.pdf" -Raw) -ceq 'A-v1') '2 比对后副本未动'
    $applied = Sync-Apply
    Check ($applied -like '已同步 1 个附件*' -and $applied -like "*`n· a.pdf v1→v2*") "2 同步：已同步 1 个，a.pdf v1→v2（$($applied -replace "`r`n", ' | '))"
    Check ((Get-Content "$attDir\a.pdf" -Raw) -ceq 'A-v2-longer-content') '2 副本已用源文件当前内容替换'
    Check (-not (Test-Path "$attDir\a(2).pdf") -and @(Get-ChildItem $attDir -Filter 'a*.pdf').Count -eq 1) '2 没有另存 (2)，附件夹里只有一份 a.pdf'
    $bl = Baseline 'a.pdf'
    Check ($bl.ver -eq 2 -and $bl.hash -ceq (Sha $srcA) -and $bl.t2 -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$') '2 基线：版本 2、哈希 = 新内容、记下更替时间（分钟精度）'
    Check ([string]$ws.Range('A1').Hyperlinks.Item(1).Address -ceq "$attach\a.pdf") '2 链接地址不变'
    $itA = LedgerItem (Ledger) 'a.pdf'
    Check ($itA.key -ceq $keyA -and $itA.recorded -ceq $recA) '2 台账条目 key 与 recorded 不变'
    Check ($itA.hash -ceq (Sha $srcA) -and [long]$itA.size -eq (Get-Item $srcA).Length) '2 台账条目 hash / size 更新为源文件当前值'
    $msg = Build-Index
    Check ($msg -notlike '*登记路径*') '2 再体检：不再提示'
    $r = IndexRow "$attach\a.pdf" 'Sheet1!A1'
    Check ($r.F -ceq '一致 v2' -and $r.G -like "v1→v2 *$($bl.t2)*" -and $r.G -like '*（源文件更新，经同步）*') "2 清单：一致 v2，更替记录留痕并注明来源（实际 G=$($r.G)）"
    Check ((Sync-Plan) -like '无需同步*') '2 再比对：无需同步'

    '--- 3) 源文件被触碰但内容没变：不算变化 ---'
    Start-Sleep -Milliseconds 1100
    Set-Content $srcA -Value 'A-v2-longer-content' -NoNewline
    Check ((Sync-Plan) -like '无需同步*') '3 改了修改时间、内容相同：无需同步'
    Check ((Build-Index) -notlike '*登记路径*') '3 体检不提示'

    '--- 4) Re-Filing 同步过：副本已是源文件当前内容、基线未登记 → 待登记更替（只登记，不动文件） ---'
    Start-Sleep -Milliseconds 1100
    Set-Content $srcB -Value 'B-v2' -NoNewline
    Set-Content "$attDir\b.pdf" -Value 'B-v2' -NoNewline        # 相当于 Re-Filing 的 rf_ledger_sync 直接覆盖副本
    $copyMtimeB = (Get-Item "$attDir\b.pdf").LastWriteTimeUtc
    $msg = Build-Index
    $r = IndexRow "$attach\b.pdf" 'Sheet1!A2'
    Check ($r.F -ceq '■ 内容变更（与源文件当前内容一致，待登记更替）') "4 b.pdf 行：仍是红字，但说明与源文件一致、待登记更替（实际：$($r.F)）"
    Check ($msg -like '*内容变更 1 个*' -and $msg -like '*登记路径上的文件发生变化 1 个（b.pdf）*') '4 体检汇总：既报内容变更，也报登记路径变化 1 个（b.pdf）'
    $plan = Sync-Plan
    Check ($plan -like '*副本已同步待登记 1 个*' -and $plan -like '*b.pdf：副本已是源文件当前内容（待登记更替）*') '4 候选清单：副本已同步待登记'
    $applied = Sync-Apply
    Check ($applied -like '已同步 1 个附件*' -and $applied -like "*b.pdf v1→v2（副本已是源文件当前内容，已登记更替）*") "4 同步：只登记更替（$($applied -replace "`r`n", ' | '))"
    Check ((Get-Item "$attDir\b.pdf").LastWriteTimeUtc -eq $copyMtimeB -and (Get-Content "$attDir\b.pdf" -Raw) -ceq 'B-v2') '4 副本文件没被动过'
    $bl = Baseline 'b.pdf'
    Check ($bl.ver -eq 2 -and $bl.hash -ceq (Sha $srcB)) '4 基线：版本 2、哈希 = 当前内容'
    $msg = Build-Index
    $r = IndexRow "$attach\b.pdf" 'Sheet1!A2'
    Check ($r.F -ceq '一致 v2' -and $msg -like '*内容基线全部一致*') '4 再体检：一致 v2，全部一致'
    Check ((LedgerItem (Ledger) 'b.pdf').hash -ceq (Sha $srcB)) '4 台账条目 hash 更新'

    '--- 5) 真篡改：副本既不是基线、也不是源文件当前内容 → 仍是「■ 内容变更」，不碰 ---'
    Set-Content "$attDir\c.pdf" -Value 'TAMPERED' -NoNewline
    $msg = Build-Index
    $r = IndexRow "$attach\c.pdf" 'Sheet1!A3'
    Check ($r.F -ceq '■ 内容变更') "5 c.pdf 行：■ 内容变更，没有待登记后缀（实际：$($r.F)）"
    Check ($msg -like '*内容变更 1 个*' -and $msg -notlike '*登记路径上的文件发生变化*') '5 体检汇总：报内容变更，不把它算作登记路径变化'
    Check ((Sync-Plan) -like '无需同步*') '5 不是候选'
    Check ((Sync-Apply) -like '无需同步*') '5 不同步'
    Check ((Get-Content "$attDir\c.pdf" -Raw) -ceq 'TAMPERED' -and (Baseline 'c.pdf').ver -eq 1) '5 副本与基线都未动'

    '--- 6) 登记路径失效：源文件被删 → 跳过并说明，不报错 ---'
    Remove-Item $srcD -Force
    $msg = Build-Index
    Check ($msg -like '*登记路径失效 1 个*' -and $msg -notlike '*登记路径上的文件发生变化*') '6 体检汇总：登记路径失效 1 个，不算变化'
    $r = IndexRow "$attach\d.pdf" 'Sheet1!A4'
    Check ($r.F -ceq '一致 v1') '6 d.pdf 行照常一致 v1'
    Check ((Sync-Plan) -like "无需同步*`r`n登记路径失效 1 个*") '6 比对：无需同步 + 失效说明'

    '--- 7) 多个单元格引用同一副本：只算一个候选，两行都标注 ---'
    $null = $xl.Run('AttachLink_InsertCore', $srcA, $ws.Range('F1'))     # 源与副本内容相同 → 复用 a.pdf
    Start-Sleep -Milliseconds 1100
    Set-Content $srcA -Value 'A-v3' -NoNewline
    $msg = Build-Index
    Check ($msg -like '*登记路径上的文件发生变化 1 个（a.pdf）*') '7 两个单元格引用同一副本：只提示 1 个'
    $r1 = IndexRow "$attach\a.pdf" 'Sheet1!A1'; $r6 = IndexRow "$attach\a.pdf" 'Sheet1!F1'
    Check ($r1.F -ceq '一致 v2 ■ 源文件已更新' -and $r6.F -ceq '一致 v2 ■ 源文件已更新') '7 两行都标注 ■ 源文件已更新'
    $applied = Sync-Apply
    Check ($applied -like '已同步 1 个附件*' -and (Baseline 'a.pdf').ver -eq 3) '7 同步一次：a.pdf v3'
    $msg = Build-Index
    $r1 = IndexRow "$attach\a.pdf" 'Sheet1!A1'; $r6 = IndexRow "$attach\a.pdf" 'Sheet1!F1'
    Check ($r1.F -ceq '一致 v3' -and $r6.F -ceq '一致 v3') '7 两行都变成一致 v3'

    '--- 8) 基线损坏：拒绝执行同步，不做任何改动 ---'
    $good = [IO.File]::ReadAllBytes($basePath)
    Set-Content $basePath -Value 'this is not a baseline' -NoNewline -Encoding ASCII
    $applied = Sync-Apply
    Check ($applied -like '失败：基线文件损坏*') "8 基线损坏 → 失败，不执行（$($applied -replace "`r`n", ' | '))"
    Check ((Get-Content "$attDir\a.pdf" -Raw) -ceq 'A-v3') '8 副本未动'
    [IO.File]::WriteAllBytes($basePath, $good)
    Check ((Baseline 'a.pdf').ver -eq 3) '8 基线已恢复'

    '--- 9) 不留临时文件；台账仍是合法 JSON 且与 Python 序列化一致 ---'
    Check (@(Get-ChildItem $attDir -File | Where-Object { $_.Name -like '*.synctmp' -or $_.Name -like '*.tmp' -or $_.Name -like '*.bak' -or $_.Name -like '*.updtmp' }).Count -eq 0) '9 附件夹里没有临时文件 / 备份残留'
    Check (@(Get-ChildItem $attDir -Filter 'a*.pdf').Count -eq 1) '9 始终只有一份 a.pdf（从未另存）'
    if ((Test-Path $Python) -and (Test-Path (Join-Path $PSScriptRoot 'test-rfledger.ps1'))) {
        $py = @'
# -*- coding: utf-8 -*-
import sys, json, os
p = sys.argv[1]
t = open(p, encoding="utf-8", newline="").read()
d = json.loads(t)
s = json.dumps(d, ensure_ascii=False, indent=2).replace("\n", "\r\n") + "\r\n"
print("CONFORM OK" if t == s else "CONFORM DIFF")
'@
        $helper = "$base\conform.py"; [IO.File]::WriteAllText($helper, $py, (New-Object Text.UTF8Encoding $false))
        $out = & $Python $helper $logPath 2>&1
        Check ("$out" -match 'CONFORM OK') "9 台账与 Python json.dumps(indent=2) 逐字节一致（$out）"
    } else { 'SKIP: 没有 Python，台账字节比对不执行' }
}
finally {
    New-Item -ItemType File -Force -Path $sentinel | Out-Null
    if ($null -ne $killer) { try { Stop-Process -Id $killer.Id -Force -ErrorAction SilentlyContinue } catch {} }
    if ($null -ne $xl) {
        try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
    }
    Start-Sleep 2
}

if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS（夹具已清理）' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）' }
if (-not $ok) { exit 1 }
