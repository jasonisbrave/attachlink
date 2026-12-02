# =====================================================================
# AttachLink v1.9.1 归档操作记录 auditlog.jsonl 回归（共通字段规格 §十二 验收清单）
# 契约来源：shake-hand\v2\归档操作记录_共通字段规格.md（2026-12-02 定稿）
# 覆盖：§12.1 两单元格同一附件只登记一次 / §12.2+4 受控替换字段与台账不动 /
#   §12.3 哈希接力纠正（同哈希缺 ver 不虚增、异哈希按最大 ver +1）/
#   §12.5 只登记更替（old==new、文件不动、台账就地更新）/ §12.6 双向接力（Python 互操作）/
#   §12.7 64 位小写哈希 + arch 小写（大写历史行归一）/ §12.8 LF/CRLF/坏行 /
#   §12.9 tool 四种写法都认 / 字节形态（15 键序、UTF-8 无 BOM、CRLF）/
#   读取健壮性（3 键残行、→/（…）归一、缺 ver、同 ver 双哈希冲突）/
#   RFsync.lock（新锁等待失败、陈旧锁打破、写后清锁）/ 记录不可读四入口拒绝 /
#   旧 CSV 忽略 / 取消丢弃缓冲 / 子目录键
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-auditlog.ps1 [-Python C:\Python314\python.exe]
# 期望末行：RESULT: PASS
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
param([string]$Python = 'C:\Python314\python.exe')
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
. (Join-Path $PSScriptRoot 'testlib\AuditFixture.ps1')

$attach = '附件'
$idxName = '附件清单'
$base = Join-Path $env:TEMP 'opencode\auditlogtest'
$proj = "$base\proj";  $attDir = "$proj\$attach";  $histDir = "$attDir\_history";  $logPath = "$histDir\auditlog.jsonl"
$src = "$base\s"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
$rfPy = Join-Path $PSScriptRoot '..\shake-hand\v2\Re-Filing_v0.3.0.py'
$wbName = '底稿.xlsx'

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path "$attDir\sub", $src | Out-Null

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
function Test-BytesEq([byte[]]$a, [byte[]]$b) { [Convert]::ToBase64String($a) -ceq [Convert]::ToBase64String($b) }
function Set-File([string]$p, [string]$t) { [IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($false))) }
function IdxRow($wb, [string]$rel, [string]$loc) {   # 附件清单按 相对路径+所在位置 找行 → @{F;G} 或 $null
    $sheet = $wb.Worksheets.Item($idxName)
    $row = 4
    while ($row -le 300) {
        $c = [string]$sheet.Cells.Item($row, 3).Value2; $d = [string]$sheet.Cells.Item($row, 4).Value2
        if ($c -ceq $rel -and $d -ceq $loc) { return @{ F = [string]$sheet.Cells.Item($row, 6).Value2; G = [string]$sheet.Cells.Item($row, 7).Value2 } }
        if ($c -eq '' -and $d -eq '' -and $row -gt 6) { break }
        $row++
    }
    return $null
}
function Run-Index($wb) { return [string]$script:xl.Run('AttachLink_BuildIndexCore', $wb) }
function Log-Count([string]$dir) { return @(Read-AuditLog $dir).Count }
function Last-Rec([string]$dir, [string]$arch) { $r = @(Get-AuditRecordsByArch $dir $arch); if ($r.Count -gt 0) { return $r[$r.Count - 1] } return $null }
function Add-Link($ws, [string]$cell, [string]$rel, [string]$disp) {
    $hl = $ws.Hyperlinks.Add($ws.Range($cell), $rel)
    $hl.TextToDisplay = $disp
}

# ---- 主工作簿夹具：附件夹文件（模拟已归档副本） ----
Set-File "$attDir\a.pdf" 'Alpha-v1';  Set-File "$attDir\b.pdf" 'Beta-v1'
Set-File "$attDir\c.pdf" 'Charlie-v1'; Set-File "$attDir\d.pdf" 'Delta-v1'
Set-File "$attDir\e.pdf" 'Echo-v1';   Set-File "$attDir\g.pdf" 'Golf-v1'
Set-File "$attDir\h.pdf" 'Hotel-v1';  Set-File "$attDir\x.pdf" 'Xray-v1'
Set-File "$attDir\s.txt" 'Same-v1';   Set-File "$attDir\sub\y.txt" 'SubY-v1'
Set-File "$attDir\p.pdf" 'Py-v1';     Set-File "$attDir\q.pdf" 'PyQ-v1'
Set-File "$src\c-v2.pdf" 'Charlie-v2'; Set-File "$src\h-v2.pdf" 'Hotel-v2'
Set-File "$src\g-src.txt" 'Golf-v1';   Set-File "$src\h-src.txt" 'Hotel-v1'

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
    $killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
        "Start-Sleep -Seconds 300; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }"
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run('AttachLink_Initialize')
    $xl.DisplayAlerts = $false

    $wb = $xl.Workbooks.Add()
    $wb.SaveAs("$proj\$wbName", 51)
    $ws = $wb.Worksheets.Item(1)
    $wb.Activate()
    $wsName = $ws.Name
    Add-Link $ws 'D4' "$attach\a.pdf" 'a'
    Add-Link $ws 'D5' "$attach\b.pdf" 'b'
    Add-Link $ws 'D6' "$attach\b.pdf" 'b2'
    Add-Link $ws 'D7' "$attach\c.pdf" 'c'
    Add-Link $ws 'D8' "$attach\d.pdf" 'd'

    '--- 0) 版本 ---'
    $ver = [string]$xl.Run('AttachLink_GetVersion')
    $expectVer = [regex]::Match([IO.File]::ReadAllText($basSrc, [Text.Encoding]::UTF8), 'ATTACHLINK_VERSION As String = "([0-9.]+)"').Groups[1].Value
    Check ($ver -ceq '1.9.1' -and $expectVer -ceq '1.9.1') "0 GetVersion=1.9.1（实际 $ver，源码 $expectVer）"
    $toolAL = "AttachLink v$ver"

    '--- 1) §12.1 同一附件两个单元格：只登记一次，两行都显示已登记 v1 ---'
    $msg = Run-Index $wb
    $ra = IdxRow $wb "$attach\a.pdf" "$wsName!D4"
    Check ($ra.F -ceq '已登记 v1') "1 a.pdf 行：已登记 v1（实际：$($ra.F)）"
    $rb1 = IdxRow $wb "$attach\b.pdf" "$wsName!D5"; $rb2 = IdxRow $wb "$attach\b.pdf" "$wsName!D6"
    Check ($rb1.F -ceq '已登记 v1' -and $rb2.F -ceq '已登记 v1') "1 b.pdf 两个单元格行都显示已登记 v1（不出现 v2）"
    Check ((Log-Count $attDir) -eq 4) "1 流水 4 行（a/b/c/d，b 两单元格去重；实际 $(Log-Count $attDir)）"
    $recB = Last-Rec $attDir 'b.pdf'
    Check ($recB.action -ceq '归集' -and [int]$recB.ver -eq 1 -and $recB.note -ceq '（AttachLink 体检新登记）') '1 b.pdf 事件：归集 v1、体检登记 note'

    '--- 10) AttachLink 写出行的字节形态（规格 §二/§三） ---'
    Check (Test-Utf8NoBom $logPath) '10 流水 UTF-8 无 BOM'
    Check (Test-EndsWithCRLF $logPath) '10 流水以 CRLF 结尾'
    Check (Test-OnlyCRLF $logPath) '10 流水行尾全部 CRLF（无裸 LF/CR）'
    $recA = Last-Rec $attDir 'a.pdf'
    Check (Test-AuditKeys $recA) '10 a.pdf 行 15 键齐全且顺序固定'
    Check (Test-AuditBy ([string]$recA.by)) "10 by 为电脑用户名或「姓名（用户名）」（实际：$($recA.by)）"
    $rawA = @((Get-AuditRawLines $attDir | Where-Object { $_.Trim() }))[0]
    $expectA = New-AuditEvent -At $recA.at -Tool $toolAL -By ([string]$recA.by) -Action '归集' -Ver 1 `
        -Created $recA.created -Updated $recA.updated -Cell $recA.cell -Display $recA.display `
        -Arch 'a.pdf' -ArchText 'a.pdf' -Src '' -Old '' -New ([string]$recA.new) -Note '（AttachLink 体检新登记）'
    Check ($rawA -ceq $expectA) '10 a.pdf 行逐字节等于 15 键规范重建（键序/分隔符/转义）'
    $hA1 = Get-Sha256Hex "$attDir\a.pdf"
    Check ($recA.arch -ceq 'a.pdf' -and $recA.arch_text -ceq 'a.pdf' -and $recA.action -ceq '归集' -and [int]$recA.ver -eq 1 -and `
           $recA.old -ceq '' -and $recA.new -ceq $hA1 -and $recA.src -ceq '' -and $recA.note -ceq '（AttachLink 体检新登记）') `
        '10 a.pdf 行字段值：arch 小写 / old 空 / new=副本哈希 / src 空（无台账）'
    Check ($recA.cell -ceq "$wbName!$wsName!D4" -and $recA.display -ceq 'a') "10 cell/display 字段（实际：$($recA.cell) / $($recA.display)）"
    Check ((Test-Iso $recA.at) -and (Test-Iso $recA.created) -and (Test-Iso $recA.updated) -and $recA.created -ceq $recA.at -and $recA.updated -ceq $recA.at) `
        '10 at/created/updated ISO 秒级且首登三者相同'

    '--- 2) §12.2+4 受控替换（手动版本更新）：字段齐备、台账不动 ---'
    $hC1 = Get-Sha256Hex "$attDir\c.pdf"
    $wb.Activate()      # UpdateVersionCore 从 ActiveWorkbook 定位附件夹
    $r = [string]$xl.Run('AttachLink_UpdateVersionCore', "$attDir\c.pdf", "$src\c-v2.pdf")
    Check ($r -like '附件版本更新完成：c.pdf 已更替为 v2。*') "2 版本更新返回成功文案（实际：$($r -replace "`r`n", ' | ')）"
    Check ((Get-Content "$attDir\c.pdf" -Raw) -ceq 'Charlie-v2') '2 副本内容已替换为 v2'
    $recC = Last-Rec $attDir 'c.pdf'
    $hC2 = Get-Sha256Hex "$attDir\c.pdf"
    $recC0 = @(Get-AuditRecordsByArch $attDir 'c.pdf')[0]
    Check ($recC.action -ceq '受控替换' -and [int]$recC.ver -eq 2 -and $recC.old -ceq $hC1 -and $recC.new -ceq $hC2 -and `
           $recC.note -ceq '（附件版本更新）' -and (Test-Iso $recC.updated) -and $recC.created -ceq $recC0.created) `
        '2 受控替换事件：ver 2、old 接上条 new、note（附件版本更新）、created 沿用首登'
    Check (-not (Test-Path "$histDir\RFsource_ledger.json")) '2 手动版本更新不写源文件台账（§12.4）'
    $null = Run-Index $wb
    $rc = IdxRow $wb "$attach\c.pdf" "$wsName!D7"
    Check ($rc.F -ceq '一致 v2' -and $rc.G -match '^v1→v2 \d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} （附件版本更新）$') `
        "2 体检：一致 v2，更替记录 v1→v2 <时间> （附件版本更新）（实际 G：$($rc.G)）"
    Check ((Log-Count $attDir) -eq 5) '2 一致后不重复登记（流水仍 5 行）'

    '--- 3) §12.3 哈希接力：同哈希缺 ver 不虚增；异哈希按最大 ver +1 ---'
    $hD1 = Get-Sha256Hex "$attDir\d.pdf"
    # 形态一：旧==新（哈希）而 ver 字段缺失（旧数据无 ver）→ 读取不受影响、不虚增
    Add-AuditRawLines $attDir @((New-AuditEvent -Tool 'Re-Filing v0.3.0' -Action '只登记更替' -Ver 0 -Arch 'd.pdf' -Old $hD1 -New $hD1 -Note '（旧数据无 ver）'))
    $null = Run-Index $wb
    $rd = IdxRow $wb "$attach\d.pdf" "$wsName!D8"
    Check ($rd.F -ceq '一致 v1') "3 同哈希 + ver 缺失行：仍一致 v1（不显示未记录/不虚增；实际：$($rd.F)）"
    Check ((Log-Count $attDir) -eq 6) '3 该次体检未新写（流水 6 行 = 5 + 夹具 1）'
    Set-File "$src\d-v2.pdf" 'Delta-v2'
    $wb.Activate()      # UpdateVersionCore 从 ActiveWorkbook 定位附件夹
    $r = [string]$xl.Run('AttachLink_UpdateVersionCore', "$attDir\d.pdf", "$src\d-v2.pdf")
    $recD = Last-Rec $attDir 'd.pdf'
    $hD2 = Get-Sha256Hex "$attDir\d.pdf"
    Check ($r -like '附件版本更新完成：d.pdf 已更替为 v2。*' -and [int]$recD.ver -eq 2 -and $recD.old -ceq $hD1 -and $recD.new -ceq $hD2) `
        '3 异哈希写入：按链上最大 ver(1) +1 = v2，old 接 H(v1)'
    # 形态二：旧==新（哈希）而 ver 字段异常偏小（未迁移工具重复写 v1）→ 不重复出 v1、不回退
    Add-AuditRawLines $attDir @((New-AuditEvent -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'd.pdf' -New $hD2 -Note '（重复 v1 异常行）'))
    $null = Run-Index $wb
    $rd = IdxRow $wb "$attach\d.pdf" "$wsName!D8"
    Check ($rd.F -ceq '一致 v2' -and (Log-Count $attDir) -eq 8) "3 重复 v1 异常行：仍一致 v2、不重复登记（实际：$($rd.F)，流水 $(Log-Count $attDir) 行）"

    '--- 4) §12.6 顺序B + §12.4 内容变更/版本更新时台账不动（e/g/h） ---'
    Add-Link $ws 'D9' "$attach\e.pdf" 'e'
    Add-Link $ws 'D10' "$attach\g.pdf" 'g'
    Add-Link $ws 'D11' "$attach\h.pdf" 'h'
    $null = Run-Index $wb
    $re = IdxRow $wb "$attach\e.pdf" "$wsName!D9"
    Check ((Log-Count $attDir) -eq 11 -and $re.F -ceq '已登记 v1') "4 e/g/h 登记（流水 11 行；e 行：$($re.F)）"
    # 顺序 B 真篡改：事件在先、内容后变 → ■ 内容变更，不写流水
    Set-File "$attDir\e.pdf" 'Echo-tampered'
    $null = Run-Index $wb
    $re = IdxRow $wb "$attach\e.pdf" "$wsName!D9"
    Check ($re.F -ceq '■ 内容变更' -and (Log-Count $attDir) -eq 11) "4 e.pdf 内容变更：红字警示、不写流水（实际：$($re.F)）"
    # §12.4 之三：有台账的附件内容变更 → 体检只警示，台账逐字节不动
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $ws.Range('D10'), "$src\g-src.txt", 'g.pdf')
    if ($r -like '失败：*') { throw "夹具 LedgerRegister(g) 失败：$r" }
    $ledG0 = [IO.File]::ReadAllBytes("$histDir\RFsource_ledger.json")
    Set-File "$attDir\g.pdf" 'Golf-tampered'
    $null = Run-Index $wb
    $rg = IdxRow $wb "$attach\g.pdf" "$wsName!D10"
    Check ($rg.F -ceq '■ 内容变更') "4 g.pdf 内容变更：红字（实际：$($rg.F)）"
    Check (Test-BytesEq ([IO.File]::ReadAllBytes("$histDir\RFsource_ledger.json")) $ledG0) '4 内容变更体检后源文件台账逐字节未动'
    # §12.4 之四：有台账的附件走版本更新 → 受控替换，台账仍不动
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $ws.Range('D11'), "$src\h-src.txt", 'h.pdf')
    if ($r -like '失败：*') { throw "夹具 LedgerRegister(h) 失败：$r" }
    $ledH0 = [IO.File]::ReadAllBytes("$histDir\RFsource_ledger.json")
    Set-File "$attDir\h.pdf" 'Hotel-tampered'
    $wb.Activate()      # UpdateVersionCore 从 ActiveWorkbook 定位附件夹
    $r = [string]$xl.Run('AttachLink_UpdateVersionCore', "$attDir\h.pdf", "$src\h-v2.pdf")
    $recH = Last-Rec $attDir 'h.pdf'
    Check ($r -like '附件版本更新完成：h.pdf 已更替为 v2。*' -and $recH.action -ceq '受控替换' -and [int]$recH.ver -eq 2 -and $recH.note -ceq '（附件版本更新）') `
        "4 h.pdf 版本更新：受控替换 v2（实际：$($r -replace "`r`n", ' | ')）"
    Check (Test-BytesEq ([IO.File]::ReadAllBytes("$histDir\RFsource_ledger.json")) $ledH0) '4 版本更新后源文件台账逐字节未动'

    '--- 7) §12.7 64 位小写哈希；arch 大写扩展名历史行归一为小写键 ---'
    Add-Link $ws 'D12' "$attach\x.pdf" 'x'
    Add-Link $ws 'D13' "$attach\s.txt" 's'
    $hX = Get-Sha256Hex "$attDir\x.pdf"; $hS = Get-Sha256Hex "$attDir\s.txt"
    $fxX = New-AuditEvent -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'x.PDF' -ArchText 'x.pdf' -New $hX
    $fxS = New-AuditEvent -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'S.TXT' -ArchText 's.txt' -New $hS
    Add-AuditRawLines $attDir @($fxX, $fxS)
    $c0 = Log-Count $attDir
    $null = Run-Index $wb
    $rx = IdxRow $wb "$attach\x.pdf" "$wsName!D12"; $rs = IdxRow $wb "$attach\s.txt" "$wsName!D13"
    Check ($rx.F -ceq '一致 v1' -and $rs.F -ceq '一致 v1') "7 大写 arch 历史行：x.pdf/s.txt 一致 v1（实际：$($rx.F) / $($rs.F)）"
    Check ((Log-Count $attDir) -eq $c0) '7 已识别为大写键的登记，不重复写'
    $raws = Get-AuditRawLines $attDir
    Check (($raws -contains $fxX) -and ($raws -contains $fxS)) '7 大写 arch 原始行逐字保留（只追加不清洗）'
    $recX = Last-Rec $attDir 'x.pdf'
    Check ($recX.new -match '^[0-9a-f]{64}$' -and $recX.new -ceq $recX.new.ToLower()) '7 流水哈希为 64 位小写（无 16 位截断）'

    '--- 16) 子目录文件：键 = 小写相对子路径 ---'
    Add-Link $ws 'D14' "$attach\sub\y.txt" 'y'
    $null = Run-Index $wb
    $ry = IdxRow $wb "$attach\sub\y.txt" "$wsName!D14"
    $recY = Last-Rec $attDir 'sub\y.txt'
    Check ($ry.F -ceq '已登记 v1') "16 子目录文件登记（实际：$($ry.F)）"
    Check ($null -ne $recY -and $recY.arch -ceq 'sub\y.txt' -and $recY.arch_text -ceq 'sub\y.txt' -and $recY.note -ceq '（AttachLink 体检新登记）') `
        "16 子目录事件：arch=小写相对子路径（实际 arch：$(if ($recY) { $recY.arch } else { '（缺）' })）"

    '--- 6) §12.6 双向接力：Python（Re-Filing 侧函数）互操作 ---'
    $pyOk = $false
    if ((Test-Path $Python) -and (Test-Path $rfPy)) {
        $probe = "$base\rfprobe.py"
        Set-File $probe @"
import importlib.util
spec = importlib.util.spec_from_file_location("rf", r"$rfPy")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
print("RF-IMPORT-OK")
"@
        $out = & $Python $probe 2>&1
        $pyOk = ("$out" -match 'RF-IMPORT-OK')
        if (-not $pyOk) { "SKIP: Re-Filing 模块导入失败，§12.6 互操作不执行（$out）" }
    } else { "SKIP: 没有 Python 或 Re-Filing 脚本，§12.6 互操作不执行" }
    if ($pyOk) {
        Add-Link $ws 'D15' "$attach\p.pdf" 'p'
        Add-Link $ws 'D16' "$attach\q.pdf" 'q'
        $hP = Get-Sha256Hex "$attDir\p.pdf"
        $rfw = "$base\rfwrite.py"
        Set-File $rfw @"
import importlib.util
spec = importlib.util.spec_from_file_location("rf", r"$rfPy")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
m.rf_op_log(r"$proj", "归集", ["附件名称：p.pdf", "底稿位置：$wbName!$wsName!D15", "显示名称：p", "内容标记完整：$hP"])
print("RF-WRITE-OK")
"@
        $out = & $Python $rfw 2>&1
        Check ("$out" -match 'RF-WRITE-OK') "6 Re-Filing 侧 rf_op_log 写入 p.pdf 归集事件（$out）"
        $null = Run-Index $wb
        $rp = IdxRow $wb "$attach\p.pdf" "$wsName!D15"
        $recsP = @(Get-AuditRecordsByArch $attDir 'p.pdf')
        Check ($rp.F -ceq '一致 v1' -and $recsP.Count -eq 1 -and ([string]$recsP[0].tool) -like 'Re-Filing*') `
            "6 顺序B：RF 归集 → 体检一致 v1、不重复登记（实际：$($rp.F)，p 行数 $($recsP.Count)）"
        $rq = IdxRow $wb "$attach\q.pdf" "$wsName!D16"
        Check ($rq.F -ceq '已登记 v1') "6 q.pdf 由 AttachLink 登记（实际：$($rq.F)）"
        $hQ = Get-Sha256Hex "$attDir\q.pdf"
        $rfr = "$base\rfread.py"
        Set-File $rfr @"
import importlib.util
spec = importlib.util.spec_from_file_location("rf", r"$rfPy")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
text = open(r"$logPath", encoding="utf-8").read()
recs = [r for r in m.rf_history_records(text) if str(r.get("arch", "")).lower() == "q.pdf"]
st = m.rf_op_log_state(r"$logPath", "q.pdf")
ok = (len(recs) == 1 and str(recs[0].get("tool", "")).startswith("AttachLink")
      and st[0] == 1 and st[3] == "$hQ" and m.rf_log_arch_key("q.pdf").lower() == "q.pdf")
print("RF-READ-OK" if ok else "RF-READ-DIFF %r %r" % (recs, st))
"@
        $out = & $Python $rfr 2>&1
        Check ("$out" -match 'RF-READ-OK') "6 顺序A：AttachLink 归集 → RF 读到 ver=1 与同哈希（$out）"
    }

    '--- 5) §12.5 只登记更替：old==new、ver 按哈希接力、文件不动、台账就地更新 ---'
    $projS = "$base\projS"; $attDirS = "$projS\$attach"; $histDirS = "$attDirS\_history"
    New-Item -ItemType Directory -Force -Path $attDirS | Out-Null
    Set-File "$attDirS\f.pdf" 'Foxtrot-v1'; Set-File "$src\f-src.txt" 'Foxtrot-v1'
    $wbS = $xl.Workbooks.Add()
    $wbS.SaveAs("$projS\底稿S.xlsx", 51)
    $wsS = $wbS.Worksheets.Item(1)
    Add-Link $wsS 'E4' "$attach\f.pdf" 'f'
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $wsS.Range('E4'), "$src\f-src.txt", 'f.pdf')
    if ($r -like '失败：*') { throw "夹具 LedgerRegister(f) 失败：$r" }
    $hF1 = Get-Sha256Hex "$attDirS\f.pdf"
    Write-AuditLog $attDirS @((New-AuditEvent -Arch 'f.pdf' -New $hF1))   # 归集 v1（Re-Filing 风格）
    $null = Run-Index $wbS
    $rf1 = IdxRow $wbS "$attach\f.pdf" "$($wsS.Name)!E4"
    Check ($rf1.F -ceq '一致 v1') "5 夹具就绪：f.pdf 一致 v1（实际：$($rf1.F)）"
    $ledF = (Get-Content "$histDirS\RFsource_ledger.json" -Raw -Encoding UTF8 | ConvertFrom-Json).items[0]
    Set-File "$src\f-src.txt" 'Foxtrot-v2'      # 源文件出新版
    Set-File "$attDirS\f.pdf" 'Foxtrot-v2'      # 副本已被（Re-Filing 式）同步成当前内容
    $mtF = (Get-Item "$attDirS\f.pdf").LastWriteTimeUtc
    $msg = Run-Index $wbS
    $rf1 = IdxRow $wbS "$attach\f.pdf" "$($wsS.Name)!E4"
    Check ($rf1.F -ceq '■ 内容变更（与源文件当前内容一致，待登记更替）') "5 f.pdf 行：内容变更 + 待登记更替后缀（实际：$($rf1.F)）"
    Check ($msg -like '*内容变更 1 个*' -and $msg -like '*登记路径上的文件发生变化 1 个（f.pdf）*') '5 体检汇总：内容变更 1 个 + 登记路径变化 1 个'
    $plan = [string]$xl.Run('AttachLink_SyncSourceUpdatesCore', $wbS)
    Check ($plan -like '*副本已同步待登记 1 个*' -and $plan -like '*f.pdf：副本已是源文件当前内容（待登记更替）*') `
        "5 比对清单：副本已同步待登记（$($plan -replace "`r`n", ' | ')）"
    $applied = [string]$xl.Run('AttachLink_SyncSourceUpdatesCore', $wbS, 1)
    Check ($applied -like '已同步 1 个附件*' -and $applied -like '*· f.pdf v2（副本已是源文件当前内容，已登记更替）*') `
        "5 同步：只登记更替 v2（$($applied -replace "`r`n", ' | ')）"
    Check ((Get-Item "$attDirS\f.pdf").LastWriteTimeUtc -eq $mtF -and (Get-Content "$attDirS\f.pdf" -Raw) -ceq 'Foxtrot-v2') '5 副本文件没被动过'
    $recF = Last-Rec $attDirS 'f.pdf'
    $hF2 = Get-Sha256Hex "$attDirS\f.pdf"
    Check ($recF.action -ceq '只登记更替' -and $recF.old -ceq $hF2 -and $recF.new -ceq $hF2 -and [int]$recF.ver -eq 2 -and `
           $recF.note -ceq '（副本已是源文件当前内容，已登记更替）') '5 事件：只登记更替 old==new=当前哈希、ver 按接力 v2'
    $ledF2 = (Get-Content "$histDirS\RFsource_ledger.json" -Raw -Encoding UTF8 | ConvertFrom-Json).items[0]
    Check ($ledF2.key -ceq $ledF.key -and $ledF2.recorded -ceq $ledF.recorded -and $ledF2.hash -ceq $hF2) '5 台账就地更新：hash 变、key/recorded 不变'
    $null = Run-Index $wbS
    $rf1 = IdxRow $wbS "$attach\f.pdf" "$($wsS.Name)!E4"
    Check ($rf1.F -ceq '一致 v2') "5 再体检：一致 v2（实际：$($rf1.F)）"

    '--- 12) RFsync.lock：新锁等待失败、陈旧锁打破、写后清锁 ---'
    $projL = "$base\projL"; $attDirL = "$projL\$attach"; $histDirL = "$attDirL\_history"; $logL = Get-AuditLogPath $attDirL
    New-Item -ItemType Directory -Force -Path $histDirL | Out-Null
    Set-File "$attDirL\l1.pdf" 'Lock-v1'
    $wbL = $xl.Workbooks.Add()
    $wbL.SaveAs("$projL\底稿L.xlsx", 51)
    $wsL = $wbL.Worksheets.Item(1)
    Add-Link $wsL 'A1' "$attach\l1.pdf" 'l1'
    Set-File "$histDirL\RFsync.lock" 'other-process'
    $t0 = Get-Date
    $msg = Run-Index $wbL
    $elapsed = ((Get-Date) - $t0).TotalSeconds
    $rl = IdxRow $wbL "$attach\l1.pdf" "$($wsL.Name)!A1"
    Check ($msg -like '*归档操作记录写入失败*' -and $msg -like '*RFsync.lock*') "12 新锁在场：写入失败并点名 RFsync.lock（$($msg -replace "`r`n", ' | ')）"
    Check ($elapsed -ge 8) "12 取锁等待约 10 秒后放弃（实际 $([int]$elapsed) 秒）"
    Check ($rl.F -ceq '已登记 v1' -and -not (Test-Path $logL)) '12 内存显示已登记但流水未落盘（锁释放前不写）'
    Check (Test-Path "$histDirL\RFsync.lock") '12 他人新锁不被删除'
    Remove-Item "$histDirL\RFsync.lock" -Force
    $null = Run-Index $wbL
    Check ((Log-Count $attDirL) -eq 1 -and -not (Test-Path "$histDirL\RFsync.lock")) '12 锁释放后登记成功，己方锁写后即清'
    Set-File "$histDirL\RFsync.lock" 'stale'
    (Get-Item "$histDirL\RFsync.lock").LastWriteTime = (Get-Date).AddSeconds(-120)
    Set-File "$attDirL\l2.pdf" 'Lock2-v1'
    Add-Link $wsL 'A2' "$attach\l2.pdf" 'l2'
    $null = Run-Index $wbL
    Check ((Log-Count $attDirL) -eq 2 -and -not (Test-Path "$histDirL\RFsync.lock")) '12 超 60 秒陈旧锁被打破，登记完成且锁已清'
    'SKIP: 写入中途观察锁（追加瞬间无法稳定采样，不强制）'

    '--- 13) 记录不可读：清单标记录损坏，修复/版本更新/同步全部拒绝 ---'
    $preBytes = [IO.File]::ReadAllBytes($logPath)
    $fsLock = [IO.File]::Open($logPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::None)
    try {
        $msg = Run-Index $wb
        Check ($msg -like '■ 归档操作记录不可读（*') "13 体检汇总：记录不可读（$(($msg -replace "`r`n", ' | ').Substring(0, [Math]::Min(80, $msg.Length)))…）"
        $ra2 = IdxRow $wb "$attach\a.pdf" "$wsName!D4"
        Check ($ra2.F -ceq '■ 记录损坏') "13 a.pdf 行：■ 记录损坏（实际：$($ra2.F)）"
        $r = [string]$xl.Run('AttachLink_RepairCore', $wb, $src)
        Check ($r -like '失败：归档操作记录无法读取*') "13 断链修复拒绝（$($r -replace "`r`n", ' | ')）"
        $wb.Activate()      # UpdateVersionCore 从 ActiveWorkbook 定位附件夹（§12 的 wbL 可能仍在前台）
        $r = [string]$xl.Run('AttachLink_UpdateVersionCore', "$attDir\a.pdf", "$src\c-v2.pdf")
        Check ($r -like '失败：归档操作记录无法读取*') "13 版本更新拒绝（$($r -replace "`r`n", ' | ')）"
        $r = [string]$xl.Run('AttachLink_SyncSourceUpdatesCore', $wb, 1)
        Check ($r -like '失败：归档操作记录无法读取*') "13 源文件同步拒绝（$($r -replace "`r`n", ' | ')）"
    } finally { $fsLock.Close() }
    Check ((Test-BytesEq ([IO.File]::ReadAllBytes($logPath)) $preBytes) -and (Get-Content "$attDir\a.pdf" -Raw) -ceq 'Alpha-v1') '13 解锁后流水逐字节未动、a.pdf 未被替换'

    '--- 14) 旧 _attachlink_baseline.csv 不再读取：忽略且不改动 ---'
    $projC = "$base\projC"; $attDirC = "$projC\$attach"; $histDirC = "$attDirC\_history"
    New-Item -ItemType Directory -Force -Path $histDirC | Out-Null
    Set-File "$attDirC\csv1.pdf" 'Csv-v1'
    $csvPath = "$histDirC\_attachlink_baseline.csv"
    Set-File $csvPath "csv1.pdf|deadbeef|1|2026-01-01 00:00|2026-01-01 00:00"
    $csv0 = [IO.File]::ReadAllBytes($csvPath)
    $wbC = $xl.Workbooks.Add()
    $wbC.SaveAs("$projC\底稿C.xlsx", 51)
    $wsC = $wbC.Worksheets.Item(1)
    Add-Link $wsC 'A1' "$attach\csv1.pdf" 'csv1'
    $null = Run-Index $wbC
    $rc1 = IdxRow $wbC "$attach\csv1.pdf" "$($wsC.Name)!A1"
    Check ($rc1.F -ceq '已登记 v1') "14 旧 CSV 不作为真相源：重新登记 v1（实际：$($rc1.F)）"
    Check (Test-BytesEq ([IO.File]::ReadAllBytes($csvPath)) $csv0) '14 旧 CSV 逐字节未动'
    $recCsv = Last-Rec $attDirC 'csv1.pdf'
    Check ($null -ne $recCsv -and $recCsv.new -ceq (Get-Sha256Hex "$attDirC\csv1.pdf")) '14 新登记写入 auditlog（哈希为当前副本）'

    '--- 15) 取消：缓冲的登记全部丢弃，流水未改动 ---'
    $projX = "$base\projX"; $attDirX = "$projX\$attach"
    New-Item -ItemType Directory -Force -Path $attDirX | Out-Null
    Set-File "$attDirX\c1.pdf" 'C1-v1'; Set-File "$attDirX\c2.pdf" 'C2-v1'
    $wbX = $xl.Workbooks.Add()
    $wbX.SaveAs("$projX\底稿X.xlsx", 51)
    $wsX = $wbX.Worksheets.Item(1)
    Add-Link $wsX 'A1' "$attach\c1.pdf" 'c1'
    Add-Link $wsX 'A2' "$attach\c2.pdf" 'c2'
    $r = [string]$xl.Run('AttachLink_BuildIndexCore', $wbX, 1)
    Check ($r -like '已取消：*' -and $r -like '*归档操作记录未改动*') "15 取消返回（$($r -replace "`r`n", ' | ')）"
    Check (-not (Test-Path (Get-AuditLogPath $attDirX))) '15 取消后流水不存在（缓冲登记被丢弃）'
    $null = Run-Index $wbX
    $rx1 = IdxRow $wbX "$attach\c1.pdf" "$($wsX.Name)!A1"; $rx2 = IdxRow $wbX "$attach\c2.pdf" "$($wsX.Name)!A2"
    Check ($rx1.F -ceq '已登记 v1' -and $rx2.F -ceq '已登记 v1' -and (Log-Count $attDirX) -eq 2) '15 再次体检正常登记两个'

    '--- 8/9/11) LF 与坏行 / tool 四写法 / 读取健壮性（proj2 一次体检） ---'
    $proj2 = "$base\proj2"; $attDir2 = "$proj2\$attach"
    New-Item -ItemType Directory -Force -Path $attDir2 | Out-Null
    foreach ($n in 'lf', 'cr', 'bad', 't1', 't2', 't3', 't4', 'part', 'arrow', 'nover', 'conf') {
        Set-File "$attDir2\$n.pdf" ($n.Substring(0, 1).ToUpper() + $n.Substring(1) + '-v1')
    }
    $wb2 = $xl.Workbooks.Add()
    $wb2.SaveAs("$proj2\底稿2.xlsx", 51)
    $ws2 = $wb2.Worksheets.Item(1)
    $ws2Name = $ws2.Name
    $row = 1
    foreach ($n in 'lf', 'cr', 'bad', 't1', 't2', 't3', 't4', 'part', 'arrow', 'nover', 'conf') {
        Add-Link $ws2 "A$row" "$attach\$n.pdf" $n
        $row++
    }
    $hConf = Get-Sha256Hex "$attDir2\conf.pdf"
    Write-AuditLog $attDir2 @(
        (New-AuditEvent -Arch 'cr.pdf' -New (Get-Sha256Hex "$attDir2\cr.pdf")),
        (New-AuditEvent -Arch 'bad.pdf' -New (Get-Sha256Hex "$attDir2\bad.pdf")),
        (New-AuditEvent -Tool 'Re-Filing v0.3.0' -Arch 't1.pdf' -New (Get-Sha256Hex "$attDir2\t1.pdf")),
        (New-AuditEvent -Tool 'Re-Filing' -Arch 't2.pdf' -New (Get-Sha256Hex "$attDir2\t2.pdf")),
        (New-AuditEvent -Tool 'AttachLink' -Arch 't3.pdf' -New (Get-Sha256Hex "$attDir2\t3.pdf")),
        (New-AuditEvent -Tool 'AttachLink v1.9.1' -Arch 't4.pdf' -New (Get-Sha256Hex "$attDir2\t4.pdf")),
        (New-AuditEvent -Arch '旧名.pdf → arrow.pdf（2026 年归档）' -ArchText 'arrow.pdf' -New (Get-Sha256Hex "$attDir2\arrow.pdf")),
        (New-AuditEvent -Action '归集' -Ver 1 -Arch 'conf.pdf' -New $hConf),
        (New-AuditEvent -Action '受控替换' -Ver 1 -Arch 'conf.pdf' -Old $hConf -New ('0' * 64))
    )
    # lf.pdf：裸 LF 行（Re-Filing open(...,"a") 的落盘形态）
    $lfLine = New-AuditEvent -Arch 'lf.pdf' -New (Get-Sha256Hex "$attDir2\lf.pdf")
    $lfBytes = (New-Object Text.UTF8Encoding($false)).GetBytes($lfLine + "`n")
    $fsA = [IO.File]::Open((Get-AuditLogPath $attDir2), [IO.FileMode]::Append, [IO.FileAccess]::Write)
    try { $fsA.Write($lfBytes, 0, $lfBytes.Length) } finally { $fsA.Close() }
    # 坏行 3 条 + 3 键残行 + 缺 ver 行
    $hPart = Get-Sha256Hex "$attDir2\part.pdf"; $hNover = Get-Sha256Hex "$attDir2\nover.pdf"
    $bad1 = '这不是 JSON 行'
    $bad2 = '{"arch": "x.pdf", "new": '
    $bad3 = '[1, 2, 3]'
    $partLine = '{"arch": "part.pdf", "new": "' + $hPart + '", "ver": 1}'
    $noverLine = '{"at": "2026-12-02T12:00:00", "tool": "Re-Filing v0.3.0", "by": "张三（zhangsan）", "action": "归集", "created": "2026-12-02T12:00:00", "updated": "2026-12-02T12:00:00", "cell": "", "display": "nover", "arch": "nover.pdf", "arch_text": "nover.pdf", "src": "", "old": "", "new": "' + $hNover + '", "note": ""}'
    Add-AuditRawLines $attDir2 @($bad1, $bad2, $bad3, $partLine, $noverLine)
    Set-File "$attDir2\bad.pdf" 'Bad-v2-tampered'      # 有效行在先、内容后变 → 内容变更
    $msg = Run-Index $wb2
    $r2 = IdxRow $wb2 "$attach\lf.pdf" "$ws2Name!A1"
    Check ($r2.F -ceq '一致 v1') "8 LF 行可解析：lf.pdf 一致 v1（实际：$($r2.F)）"
    $r2 = IdxRow $wb2 "$attach\cr.pdf" "$ws2Name!A2"
    Check ($r2.F -ceq '一致 v1') "8 CRLF 行可解析：cr.pdf 一致 v1（实际：$($r2.F)）"
    $r2 = IdxRow $wb2 "$attach\bad.pdf" "$ws2Name!A3"
    Check ($r2.F -ceq '■ 内容变更') "8 坏行跳过不中断：bad.pdf 取有效行判内容变更（实际：$($r2.F)）"
    $tAll = $true
    foreach ($t in 't1', 't2', 't3', 't4') { if ((IdxRow $wb2 "$attach\$t.pdf" "$ws2Name!A$([array]::IndexOf(@('lf','cr','bad','t1','t2','t3','t4','part','arrow','nover','conf'), $t) + 1)").F -cne '一致 v1') { $tAll = $false } }
    Check $tAll '9 tool 四写法（Re-Filing v0.3.0 / Re-Filing / AttachLink / AttachLink v1.9.1）都显示一致 v1'
    $r2 = IdxRow $wb2 "$attach\part.pdf" "$ws2Name!A8"
    Check ($r2.F -ceq '一致 v1') "11 3 键残行（arch/new/ver）可读取：part.pdf 一致 v1（实际：$($r2.F)）"
    $r2 = IdxRow $wb2 "$attach\arrow.pdf" "$ws2Name!A9"
    Check ($r2.F -ceq '一致 v1') "11 arch 带「→」与「（…）」归一：arrow.pdf 一致 v1（实际：$($r2.F)）"
    $r2 = IdxRow $wb2 "$attach\nover.pdf" "$ws2Name!A10"
    Check ($r2.F -ceq '一致（版本未记录）') "11 缺 ver 旧行：一致（版本未记录）（实际：$($r2.F)）"
    $r2 = IdxRow $wb2 "$attach\conf.pdf" "$ws2Name!A11"
    Check ($r2.F -ceq '■ 版本冲突') "11 同 ver 双哈希：■ 版本冲突（实际：$($r2.F)）"
    Check ($msg -like '*版本冲突 1 个*') '11 体检汇总报版本冲突 1 个'
    $inc = Read-AuditLog $attDir2 -IncludeBad
    Check ($inc.records.Count -eq 12 -and $inc.bad.Count -eq 3) "11 解析口径：12 条有效 + 3 条坏行（实际 $($inc.records.Count)/$($inc.bad.Count)）"
    $raws2 = Get-AuditRawLines $attDir2
    Check (($raws2 -contains $bad1) -and ($raws2 -contains $bad2) -and ($raws2 -contains $bad3) -and `
           (@(Get-AuditRecordsByArch $attDir2 'conf.pdf')).Count -eq 2) '11 坏行逐字保留、冲突附件不被改写（仍 2 行）'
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
