# =====================================================================
# AttachLink v1.9.2 归档操作记录 auditlog.jsonl 回归（归档中介契约 v1 验收）
# 契约来源：shake-hand\v3\归档中介契约_v1.md（2026-12-02 实现基线，对接 Re-Filing v0.4.3）
# 覆盖：§12.1 两单元格同一附件只登记一次 / §12.2+4 受控替换字段与台账不动 /
#   §12.3 哈希接力纠正（同哈希缺 ver 不虚增、异哈希按最大 ver +1、整组冲突不豁免 legacy 组）/
#   §12.5 只登记更替（old==new、文件不动、台账就地更新）/ §12.6 双向接力（Python 互操作）/
#   §12.7 64 位小写哈希 + arch 小写（大写历史行归一）/ §12.8 LF/CRLF/坏行 /
#   §12.9 tool 四种写法都认 / 字节形态（17 键序、UTF-8 无 BOM、CRLF）/
#   读取健壮性（3 键残行、→/（…）归一、缺 ver、同 ver 双哈希冲突）/
#   RFsync.lock（新锁等待失败不显示已登记、陈旧锁打破、写后清锁）/ 记录不可读四入口拒绝 /
#   旧 CSV 忽略 / 取消丢弃缓冲 / 子目录键 /
#   契约 v1 新增：attachment_id 分组与 UUID（CoCreateGuid）/ 插入即写「登记引用」（§3）/
#   同内容异名追加同 ID 别名登记引用（同 ver/created/hash）→ RF job 预检不再 REGISTRATION_REQUIRED（§18，
#   真实 rf_job_run）/ 同 arch 多格不重复 / 锁失败登记引用不持久化且不显示已登记 / 台账 attachment_id 投影 /
#   共同锁 owner token + 可重入 + 跨语言释放与竞争 + 父快照复核失败关闭（§19）/
#   M8 归一与 RF 对齐：多箭头取末段、连接键以 rec.arch 为准（arch_text 仅人话）、唯一 legacy 被新 ID
#   收养（双端一致）、同名异身份失败关闭（§20）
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
$rfPy = Join-Path $PSScriptRoot '..\shake-hand\v3\Re-Filing_v0.4.3.py'
$wbName = '底稿.xlsx'

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path "$attDir\sub", $src | Out-Null

# 跨语言锁测试助手（与 AL/RF 同方案：CreateFileW share=0 持句柄互斥 + SetFileInformationByHandle 删除）：
#   rfhold.py <lock路径> <秒>      —— 独占持锁 N 秒后关闭（不写删除标记，留陈旧文件）
#   rfwait.py <lock路径> <秒>      —— 循环等锁（最多 20 秒），拿到后写自己 token、停 N 秒、验证内容、
#                                    标记删除并关闭，打印 WAITER=OK
#   rfrace.py <lock路径> <秒>      —— 在 N 秒内循环 取锁/放锁，打印 RACE=ok:<次数>
$rfholdPy = "$base\rfhold.py"; $rfwaitPy = "$base\rfwait.py"; $rfracePy = "$base\rfrace.py"
@'
import ctypes, os, sys, time, uuid
k = ctypes.windll.kernel32
k.CreateFileW.restype = ctypes.c_void_p
def acquire(path):
    h = k.CreateFileW(str(path), 0x80000000 | 0x40000000 | 0x10000, 0, None, 4, 0x80, None)
    if not h or h == 0xFFFFFFFFFFFFFFFF:
        return None
    return h
def write_token(h, tok):
    b = tok.encode("ascii"); w = ctypes.c_ulong(0)
    k.SetFilePointer(ctypes.c_void_p(h), 0, None, 0)
    k.WriteFile(ctypes.c_void_p(h), b, len(b), ctypes.byref(w), None)
    k.SetEndOfFile(ctypes.c_void_p(h)); k.FlushFileBuffers(ctypes.c_void_p(h))
def release_delete(h):
    class DISP(ctypes.Structure):
        _fields_ = [("DeleteFile", ctypes.c_byte)]
    d = DISP(1)
    k.SetFileInformationByHandle(ctypes.c_void_p(h), 4, ctypes.byref(d), 1)
    k.CloseHandle(ctypes.c_void_p(h))
def token():
    return "%s|%d|%s" % (uuid.uuid4().hex, os.getpid(), time.strftime("%Y-%m-%dT%H:%M:%S"))
mode = os.path.basename(sys.argv[0])
path = sys.argv[1]
if mode.startswith("rfhold"):
    h = acquire(path)
    if h is None:
        print("HOLD=fail:%d" % k.GetLastError()); sys.exit(1)
    write_token(h, token())
    print("HOLD=ok", flush=True)
    time.sleep(float(sys.argv[2]))
    k.CloseHandle(ctypes.c_void_p(h))
elif mode.startswith("rfwait"):
    end = time.time() + 20
    h = None
    while time.time() < end:
        h = acquire(path)
        if h is not None:
            break
        time.sleep(0.05)
    if h is None:
        print("WAITER=timeout"); sys.exit(1)
    tok = token()
    write_token(h, tok)
    time.sleep(float(sys.argv[2]))
    k.SetFilePointer(ctypes.c_void_p(h), 0, None, 0)
    buf = ctypes.create_string_buffer(256); got = ctypes.c_ulong(0)
    k.ReadFile(ctypes.c_void_p(h), buf, 256, ctypes.byref(got), None)
    print("WAITER=" + ("OK" if buf.raw[:got.value].decode("ascii") == tok else "TOKEN_MISMATCH"))
    release_delete(h)
else:
    end = time.time() + float(sys.argv[2]); n = 0
    while time.time() < end:
        t0 = time.time(); h = None
        while time.time() - t0 < 10:              # 与 AL 同口径：sharing violation 重试，最多等 10 秒
            h = acquire(path)
            if h is not None:
                break
            time.sleep(0.05)
        if h is None:
            print("RACE=fail:acquire"); sys.exit(1)
        write_token(h, token())
        release_delete(h)
        n += 1
    print("RACE=ok:%d" % n)
'@ | Out-File $rfholdPy -Encoding utf8
Copy-Item $rfholdPy $rfwaitPy; Copy-Item $rfholdPy $rfracePy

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
    Check ($ver -ceq '1.9.2' -and $expectVer -ceq '1.9.2') "0 GetVersion=1.9.2（实际 $ver，源码 $expectVer）"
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
    Check (Test-AuditKeys $recA) '10 a.pdf 行 17 键齐全且顺序固定（旧 15 字段 + attachment_id + job_id）'
    Check ([string]$recA.attachment_id -match '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$' -and [string]$recA.job_id -ceq '') `
        '10 attachment_id 为 CoCreateGuid UUID（小写带连字符）、job_id 空'
    Check (Test-AuditBy ([string]$recA.by)) "10 by 为电脑用户名或「姓名（用户名）」（实际：$($recA.by)）"
    $rawA = @((Get-AuditRawLines $attDir | Where-Object { $_.Trim() }))[0]
    $expectA = New-AuditEvent -At $recA.at -Tool $toolAL -By ([string]$recA.by) -Action '归集' -Ver 1 `
        -Created $recA.created -Updated $recA.updated -Cell $recA.cell -Display $recA.display `
        -Arch 'a.pdf' -ArchText 'a.pdf' -Src '' -Old '' -New ([string]$recA.new) -Note '（AttachLink 体检新登记）' `
        -AttachmentId ([string]$recA.attachment_id) -JobId ''
    Check ($rawA -ceq $expectA) '10 a.pdf 行逐字节等于 17 键规范重建（键序/分隔符/转义）'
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
    '--- 3b) 契约 §2 整组冲突不豁免 legacy 组（与 RF v0.4.3 rf_audit_check_conflicts 同口径） ---'
    # 「重复 v1 异常行」（ver 偏小、与 v1 哈希不同）在旧规格下宽容、契约 v1 起为整组冲突：只读不写。
    # 独立 projM：冲突组会让 RF 侧拒绝写（失败关闭），不能留在主 proj 影响 §12.6 互操作
    $projM = "$base\projM"; $attDirM = "$projM\$attach"
    New-Item -ItemType Directory -Force -Path $attDirM | Out-Null
    Set-File "$attDirM\m.pdf" 'Mike-v2'
    $hM1 = Get-Sha256HexText 'Mike-v1'
    $hM2 = Get-Sha256Hex "$attDirM\m.pdf"
    $wbM = $xl.Workbooks.Add()
    $wbM.SaveAs("$projM\底稿M.xlsx", 51)
    $wsM = $wbM.Worksheets.Item(1)
    Add-Link $wsM 'A1' "$attach\m.pdf" 'm'
    Write-AuditLog $attDirM @(
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'm.pdf' -New $hM1 -Note '（旧行）'),
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '受控替换' -Ver 2 -Arch 'm.pdf' -Old $hM1 -New $hM2),
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'm.pdf' -New $hM2 -Note '（重复 v1 异常行）'))
    $msgM = Run-Index $wbM
    $rm = IdxRow $wbM "$attach\m.pdf" "$($wsM.Name)!A1"
    Check ($rm.F -ceq '■ 版本冲突' -and $msgM -like '*版本冲突 1 个*' -and (Log-Count $attDirM) -eq 3) `
        "3b legacy 组同 ver 异 hash：整组冲突、只读不写（实际：$($rm.F)，流水 $(Log-Count $attDirM) 行）"

    '--- 4) §12.6 顺序B + §12.4 内容变更/版本更新时台账不动（e/g/h） ---'
    Add-Link $ws 'D9' "$attach\e.pdf" 'e'
    Add-Link $ws 'D10' "$attach\g.pdf" 'g'
    Add-Link $ws 'D11' "$attach\h.pdf" 'h'
    $null = Run-Index $wb
    $re = IdxRow $wb "$attach\e.pdf" "$wsName!D9"
    Check ((Log-Count $attDir) -eq 10 -and $re.F -ceq '已登记 v1') "4 e/g/h 登记（流水 10 行；e 行：$($re.F)）"
    # 顺序 B 真篡改：事件在先、内容后变 → ■ 内容变更，不写流水
    Set-File "$attDir\e.pdf" 'Echo-tampered'
    $null = Run-Index $wb
    $re = IdxRow $wb "$attach\e.pdf" "$wsName!D9"
    Check ($re.F -ceq '■ 内容变更' -and (Log-Count $attDir) -eq 10) "4 e.pdf 内容变更：红字警示、不写流水（实际：$($re.F)）"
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

    '--- 12) RFsync.lock：他进程持句柄等待失败、强杀后 OS 释放即接任、陈旧文件直接复用、写后清锁 ---'
    $projL = "$base\projL"; $attDirL = "$projL\$attach"; $histDirL = "$attDirL\_history"; $logL = Get-AuditLogPath $attDirL
    New-Item -ItemType Directory -Force -Path $histDirL | Out-Null
    Set-File "$attDirL\l1.pdf" 'Lock-v1'
    $wbL = $xl.Workbooks.Add()
    $wbL.SaveAs("$projL\底稿L.xlsx", 51)
    $wsL = $wbL.Worksheets.Item(1)
    Add-Link $wsL 'A1' "$attach\l1.pdf" 'l1'
    if (Test-Path $Python) {
        # 他进程持句柄（Python ctypes CreateFileW share=0，与 AL/RF 同方案）：AL 等 10 秒失败关闭
        $holder = Start-Process -FilePath $Python -ArgumentList "`"$base\rfhold.py`" `"$histDirL\RFsync.lock`" 30" -PassThru -NoNewWindow -RedirectStandardOutput "$base\hold_out.txt" -RedirectStandardError "$base\hold_err.txt"
        Start-Sleep -Milliseconds 1500
        Check ((Get-Content "$base\hold_out.txt" -Raw -ErrorAction SilentlyContinue) -match 'HOLD=ok') '12 前置：Python 侧已持独占句柄'
        $t0 = Get-Date
        $msg = Run-Index $wbL
        $elapsed = ((Get-Date) - $t0).TotalSeconds
        $rl = IdxRow $wbL "$attach\l1.pdf" "$($wsL.Name)!A1"
        Check ($msg -like '*归档操作记录写入失败*' -and $msg -like '*RFsync.lock*') "12 他进程持锁：写入失败并点名 RFsync.lock（$($msg -replace "`r`n", ' | ')）"
        Check ($elapsed -ge 8) "12 取锁等待约 10 秒后放弃（实际 $([int]$elapsed) 秒）"
        Check ($rl.F -ceq '■ 登记未持久化' -and -not (Test-Path $logL)) '12 锁失败：行改标「■ 登记未持久化」，不显示已登记、流水未落盘'
        Check (Test-Path "$histDirL\RFsync.lock") '12 他人持有的锁文件不被删除'
        # 持有者被强杀（模拟崩溃）：OS 回收句柄，AL 立即打开接任，不等 10 秒
        Stop-Process -Id $holder.Id -Force
        Start-Sleep -Milliseconds 500
        $t0 = Get-Date
        $null = Run-Index $wbL
        $elapsed2 = ((Get-Date) - $t0).TotalSeconds
        Check ((Log-Count $attDirL) -eq 1 -and $elapsed2 -lt 8) "12 持有者强杀后：句柄由 OS 释放，AL 立即接任登记成功（$([int]$elapsed2) 秒）"
        Check (-not (Test-Path "$histDirL\RFsync.lock")) '12 登记完成后己方锁写后即清（句柄内标记删除）'
    } else { "SKIP: 没有 Python，§12 持句柄互斥段不执行" }
    # 陈旧锁文件（无活句柄）：直接打开复用，不按 60 秒强抢、不等待
    Set-File "$histDirL\RFsync.lock" 'stale'
    (Get-Item "$histDirL\RFsync.lock").LastWriteTime = (Get-Date).AddSeconds(-120)
    Set-File "$attDirL\l2.pdf" 'Lock2-v1'
    Add-Link $wsL 'A2' "$attach\l2.pdf" 'l2'
    $t0 = Get-Date
    $null = Run-Index $wbL
    $elapsed3 = ((Get-Date) - $t0).TotalSeconds
    Check ((Log-Count $attDirL) -eq 2 -and $elapsed3 -lt 8 -and -not (Test-Path "$histDirL\RFsync.lock")) "12 陈旧锁文件（无活句柄）直接复用：登记完成、不等待、写后清（$([int]$elapsed3) 秒）"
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

    '--- 17) 契约 v1 §3 登记引用：插入即写、同内容复用、锁失败不显示已登记、台账投影 ---'
    $projR = "$base\projR"; $attDirR = "$projR\$attach"; $histDirR = "$attDirR\_history"
    New-Item -ItemType Directory -Force -Path $attDirR, "$base\srcR" | Out-Null
    Set-File "$base\srcR\r1.pdf" 'RegOne-v1'
    Set-File "$base\srcR\r2.pdf" 'RegTwo-v1'
    Set-File "$base\srcR\r1b.pdf" 'RegOne-v1'          # 与 r1 同内容（异目录）
    $wbR = $xl.Workbooks.Add()
    $wbR.SaveAs("$projR\底稿R.xlsx", 51)
    $wsR = $wbR.Worksheets.Item(1)
    $r = [string]$xl.Run('AttachLink_InsertCore', "$base\srcR\r1.pdf", $wsR.Range('B2'))
    Check ($r -like '已插入 1*' -and $r -like '*登记引用已写入归档操作记录*') "17 插入成功且报告登记引用已写入（$($r -replace "`r`n", ' | ')）"
    $recR = Last-Rec $attDirR 'r1.pdf'
    Check ($null -ne $recR -and $recR.action -ceq '登记引用' -and [int]$recR.ver -eq 1 -and `
           $recR.new -ceq (Get-Sha256Hex "$base\srcR\r1.pdf") -and [string]$recR.job_id -ceq '' -and `
           $recR.note -ceq '（AttachLink 插入登记）' -and [string]$recR.src -like '*r1.pdf*' -and `
           $recR.cell -ceq "$($wbR.Name)!$($wsR.Name)!B2") '17 登记引用事件：action/ver 1/new=源哈希/job_id 空/note/src/cell'
    Check ([string]$recR.attachment_id -match '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$') '17 attachment_id 为 CoCreateGuid UUID'
    Check (Test-AuditKeys $recR) '17 登记引用行 17 键齐全且顺序固定'
    $ledR = (Get-Content "$histDirR\RFsource_ledger.json" -Raw -Encoding UTF8 | ConvertFrom-Json)
    Check ([string](@($ledR.items)[0]).attachment_id -ceq [string]$recR.attachment_id) '17 台账 item 保存 attachment_id 投影'
    # 同内容异名再插入（M4 别名登记）：复用同组 attachment_id，但必须追加同 ID 的别名登记引用
    # （同 ver/created/hash、job_id 空）——否则 Re-Filing job 预检按新 arch 找不到登记
    $cR = Log-Count $attDirR
    $null = [string]$xl.Run('AttachLink_InsertCore', "$base\srcR\r1b.pdf", $wsR.Range('B3'))
    $recR1b = Last-Rec $attDirR 'r1b.pdf'
    Check ((Log-Count $attDirR) -eq $cR + 1 -and $null -ne $recR1b -and `
           [string]$recR1b.attachment_id -ceq [string]$recR.attachment_id -and `
           $recR1b.action -ceq '登记引用' -and [int]$recR1b.ver -eq 1 -and `
           $recR1b.new -ceq [string]$recR.new -and [string]$recR1b.job_id -ceq '' -and `
           [string]$recR1b.created -ceq [string]$recR.created) `
        '17 同内容异名：追加同 ID 别名登记引用（同 ver/created/hash、job_id 空，不虚增版本）'
    $ledR2 = (Get-Content "$histDirR\RFsource_ledger.json" -Raw -Encoding UTF8 | ConvertFrom-Json)
    Check ([string](@($ledR2.items)[0].attachment_id) -ceq [string]$recR.attachment_id) '17 同内容复用：台账条目仍共享同一 attachment_id'
    # 同 arch 多格（同一文件再插一次）：不重复写事件
    $cR2 = Log-Count $attDirR
    $null = [string]$xl.Run('AttachLink_InsertCore', "$base\srcR\r1.pdf", $wsR.Range('B5'))
    Check ((Log-Count $attDirR) -eq $cR2) '17 同 arch 再插入：不重复写登记引用（同 arch 多格不重复）'
    # 锁被占用（他进程持句柄）：链接仍插入，但如实提示未持久化、不写事件（契约 §3：持久化失败不得显示已登记）
    if (Test-Path $Python) {
        $holderR = Start-Process -FilePath $Python -ArgumentList "`"$rfholdPy`" `"$histDirR\RFsync.lock`" 20" -PassThru -NoNewWindow -RedirectStandardOutput "$base\holdR_out.txt" -RedirectStandardError "$base\holdR_err.txt"
        Start-Sleep -Milliseconds 1500
        $r = [string]$xl.Run('AttachLink_InsertCore', "$base\srcR\r2.pdf", $wsR.Range('B4'))
        Stop-Process -Id $holderR.Id -Force -ErrorAction SilentlyContinue
        Remove-Item "$histDirR\RFsync.lock" -Force -ErrorAction SilentlyContinue
        Check ($r -like '已插入 1*' -and $r -like '*登记引用未持久化*') "17 锁占用：插入成功但明示未持久化（$($r -replace "`r`n", ' | ')）"
        Check ((Log-Count $attDirR) -eq $cR2) '17 锁占用：登记引用事件未写入（不冒充已登记）'
    } else { "SKIP: 没有 Python，§17 锁占用段不执行" }

    '--- 18) 同内容异名 → Re-Filing job 预检不再 REGISTRATION_REQUIRED（真实 Excel + rf_job_run）+ src 可移植接续 ---'
    if ((Test-Path $Python) -and (Test-Path $rfPy)) {
        $projA = "$base\projA"; $attDirA = "$projA\$attach"; $histDirA = "$attDirA\_history"
        New-Item -ItemType Directory -Force -Path $attDirA, "$base\srcA" | Out-Null
        Set-File "$base\srcA\a1.pdf" 'Alias-Shared-Content'
        Set-File "$base\srcA\a2.pdf" 'Alias-Shared-Content'      # 同内容、不同 basename
        $wbA = $xl.Workbooks.Add()
        $wbA.SaveAs("$projA\底稿A.xlsx", 51)
        $wsA = $wbA.Worksheets.Item(1)
        $null = [string]$xl.Run('AttachLink_InsertCore', "$base\srcA\a1.pdf", $wsA.Range('C2'))
        $null = [string]$xl.Run('AttachLink_InsertCore', "$base\srcA\a2.pdf", $wsA.Range('C3'))
        $recA2 = Last-Rec $attDirA 'a2.pdf'
        Check ($null -ne $recA2 -and $recA2.action -ceq '登记引用') '18 同内容异名 a2.pdf 有别名登记引用'
        $recA1 = Last-Rec $attDirA 'a1.pdf'
        $idA1 = [string]$recA1.attachment_id; $idA2 = [string]$recA2.attachment_id
        $wbA.Save()
        $wbA.Close()                                              # RF 改写底稿链接，须先关闭
        # M2：job 走 AL 真实 ReFilingCreateJob——attachment_ids 从当前登记快照收集（显式快照，不靠时间猜顺序）
        $r = [string]$xl.Run('AttachLink_TestCreateJob', $projA, $attDirA)
        Check ($r -like 'ok|*') "18 AL 真实 ReFilingCreateJob 生成 job（$($r.Substring(0, [Math]::Min(60, $r.Length)))…）"
        $jobPath = $r.Substring(3)
        $jobJson = Get-Content $jobPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $jobIds = @($jobJson.attachment_ids)
        $wantIds = @(@($idA1, $idA2) | Where-Object { $_ } | Sort-Object -Unique)
        Check ($jobIds.Count -eq $wantIds.Count -and -not (Compare-Object $jobIds $wantIds)) "18 job attachment_ids = 当前登记快照全部 ID（含插入的 ID；实际：$($jobIds -join ', ')）"
        Check ($jobJson.schema -eq 1 -and $jobJson.stage -ceq 'inserted' -and $jobJson.job_id) '18 job schema/stage/job_id 合法'
        $probe = "$base\rfjob_probe.py"
        @"
import importlib.util, json, os, sys
spec = importlib.util.spec_from_file_location("rf", r"$rfPy")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
res = m.rf_job_run(r"$projA", r"$jobPath")
print("STATUS=" + str(res.get("status")))
print("CODE=" + str(res.get("code")))
# M4：AL 写出的可移植 src 必须能被 RF 展开接续（%USERPROFILE% 等占位符）
recs = m.rf_audit_load(r"$projA")
srcs = [r.get("src") for r in recs if r.get("action") == "登记引用" and "a2.pdf" in str(r.get("arch_text") or "")]
if srcs:
    resolved = m.rf_resolve_path(srcs[0])
    want = os.path.normcase(os.path.abspath(r"$base\srcA\a2.pdf"))
    print("SRC_RESOLVED=" + ("OK" if os.path.normcase(os.path.abspath(resolved)) == want else "MISMATCH:" + resolved))
else:
    print("SRC_RESOLVED=MISSING")
"@ | Out-File $probe -Encoding utf8
        $out = & $Python $probe 2>&1 | Out-String
        Check ("$out" -match 'STATUS=completed') "18 RF job 执行完成（同内容异名不再卡登记；$($out.Trim() -replace "`r?`n", ' | ')）"
        Check ("$out" -notmatch 'REGISTRATION_REQUIRED') '18 RF 预检不再 REGISTRATION_REQUIRED（别名登记生效）'
        Check ("$out" -match 'SRC_RESOLVED=OK') '18 AL 写出的可移植 src 经 rf_resolve_path 正确接续（M4）'
    } else { "SKIP: 没有 Python 或 Re-Filing 脚本，§18 job 预检不执行" }

    # 18b M2 空快照：无任何登记时 job 的 attachment_ids 是合法 []
    $projE2 = "$base\projE2"; $attDirE2 = "$projE2\$attach"
    New-Item -ItemType Directory -Force -Path $attDirE2 | Out-Null
    $r = [string]$xl.Run('AttachLink_TestCreateJob', $projE2, $attDirE2)
    Check ($r -like 'ok|*') "18b 空目录也能生成 job（$($r.Substring(0, [Math]::Min(60, $r.Length)))…）"
    if ($r -like 'ok|*') {
        $rawJ = [IO.File]::ReadAllText($r.Substring(3))
        Check ($rawJ -match '"attachment_ids":\s*\[\]') '18b 无登记时 attachment_ids 输出合法 []'
    }

    '--- 19) 共同锁（Win32 持句柄互斥）：owner token、可重入、跨语言排他/竞争/崩溃接管/等待者、父快照复核 ---'
    $projL2 = "$base\projL2"; $attDirL2 = "$projL2\$attach"
    New-Item -ItemType Directory -Force -Path $attDirL2 | Out-Null
    # 19a 可重入 + owner 释放（VBA 内演练：重入不等待、深度未归零不删、非 owner 不删他人锁）
    $r = [string]$xl.Run('AttachLink_TestLockReentrant', $attDirL2)
    Check ($r -ceq 'ok') "19a 锁可重入与 owner 释放演练（$r）"
    # 19b 跨语言 owner：AL 持锁（share=0）——外部读不开锁文件、错误 token 释放失败、锁保留；token 形如 uuid|pid|时间
    $r = [string]$xl.Run('AttachLink_TestLockHold', $attDirL2)
    Check ($r -like 'ok|*') "19b AL 持锁（$($r.Substring(0, [Math]::Min(20, $r.Length)))…）"
    $heldToken = $r.Substring(3)
    Check ($heldToken -match '^[0-9a-f]{32}\|\d+\|\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$') "19b AL 锁 token 与 RF 同格式（uuid|pid|时间；$heldToken）"
    if (Test-Path $Python) {
        $probe = "$base\rflock_probe.py"
        @"
import importlib.util, os
spec = importlib.util.spec_from_file_location("rf", r"$rfPy")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
hist = r"$attDirL2\_history"
lp = hist + r"\RFsync.lock"
try:
    open(lp, "rb").read()
    print("EXCLUSIVE=NOT_ENFORCED")
except OSError:
    print("EXCLUSIVE=OK")                              # share=0：持句柄期间外部读不开
print("RF_RELEASE_WRONG=" + str(m.rf_sync_lock_release(hist, "0" * 32 + "|1|2000-01-01T00:00:00")))
print("LOCK_STILL=" + str(os.path.exists(lp)))
"@ | Out-File $probe -Encoding utf8
        $out = & $Python $probe 2>&1 | Out-String
        Check ("$out" -match 'EXCLUSIVE=OK') "19b share=0 排他：AL 持锁期间外部进程读不开锁文件（$($out.Trim() -replace "`r?`n", ' | ')）"
        Check ("$out" -match 'RF_RELEASE_WRONG=False' -and "$out" -match 'LOCK_STILL=True') '19b 旧/错误 token 释放 AL 的锁：失败且锁保留（非 owner 不删）'
    } else { "SKIP: 没有 Python，19b 跨语言排他校验不执行" }
    $r = [string]$xl.Run('AttachLink_TestLockReleaseHeld', $attDirL2)
    Check ($r -ceq 'ok') "19b AL 自己释放：句柄内标记删除 + 关句柄，锁清除（$r）"
    if (Test-Path $Python) {
        # 19c 跨语言竞争：Python（ctypes 同方案）循环取/放，同时 AL 循环取/放——互斥真实生效、双方零失败
        $race = Start-Process -FilePath $Python -ArgumentList "`"$rfracePy`" `"$attDirL2\_history\RFsync.lock`" 6" -NoNewWindow -PassThru -RedirectStandardOutput "$base\race_out.txt" -RedirectStandardError "$base\race_err.txt"
        Start-Sleep -Milliseconds 300
        $r = [string]$xl.Run('AttachLink_TestLockLoop', $attDirL2, 60)
        $race.WaitForExit(20000) | Out-Null
        $rfRace = (Get-Content "$base\race_out.txt" -Raw -ErrorAction SilentlyContinue)
        Check ($r -like 'ok:*') "19c AL 与外部进程并发抢锁：AL 60 次取/放零失败（$r）"
        Check ("$rfRace" -match 'RACE=ok') "19c 外部进程侧并发取/放零失败（$($rfRace.Trim())）"
        Check (-not (Test-Path "$attDirL2\_history\RFsync.lock")) '19c 竞争结束后无残留锁'
        # 19e 崩溃/强杀接管：持锁进程被强杀，OS 回收句柄，AL 立即接任（不等 10 秒）
        $holderE = Start-Process -FilePath $Python -ArgumentList "`"$rfholdPy`" `"$attDirL2\_history\RFsync.lock`" 30" -PassThru -NoNewWindow -RedirectStandardOutput "$base\holdE_out.txt" -RedirectStandardError "$base\holdE_err.txt"
        Start-Sleep -Milliseconds 1500
        Stop-Process -Id $holderE.Id -Force
        Start-Sleep -Milliseconds 500
        $t0 = Get-Date
        $r = [string]$xl.Run('AttachLink_TestLockHold', $attDirL2)
        $elapsedE = ((Get-Date) - $t0).TotalSeconds
        Check ($r -like 'ok|*' -and $elapsedE -lt 8) "19e 持锁进程强杀后：AL 立即接任（$([int]$elapsedE) 秒）"
        $null = [string]$xl.Run('AttachLink_TestLockReleaseHeld', $attDirL2)
        # 19f 正常释放 + 等待者：AL 持锁时外部等待；AL 释放（句柄内标记删除）后等待者接任并写自己的
        # token——AL 的删除绝不可能删到等待者新建的锁
        $r = [string]$xl.Run('AttachLink_TestLockHold', $attDirL2)
        Check ($r -like 'ok|*') '19f 前置：AL 持锁'
        $waiter = Start-Process -FilePath $Python -ArgumentList "`"$rfwaitPy`" `"$attDirL2\_history\RFsync.lock`" 1" -PassThru -NoNewWindow -RedirectStandardOutput "$base\wait_out.txt" -RedirectStandardError "$base\wait_err.txt"
        Start-Sleep -Milliseconds 800
        $r = [string]$xl.Run('AttachLink_TestLockReleaseHeld', $attDirL2)
        Check ($r -ceq 'ok') "19f AL 正常释放（有等待者在场）（$r）"
        $waiter.WaitForExit(25000) | Out-Null
        $w = (Get-Content "$base\wait_out.txt" -Raw -ErrorAction SilentlyContinue)
        Check ("$w" -match 'WAITER=OK') "19f 等待者接任并持有自己的新锁，未被 AL 的释放删除（$($w.Trim())）"
        Check (-not (Test-Path "$attDirL2\_history\RFsync.lock")) '19f 等待者释放后无残留锁'
    } else { "SKIP: 没有 Python，19c/19e/19f 跨语言锁测试不执行" }
    # 19d 父快照复核：排队后第三方插队改动同 arch → 落盘失败关闭、不静默接着写
    $projP = "$base\projP"; $attDirP = "$projP\$attach"
    New-Item -ItemType Directory -Force -Path $attDirP | Out-Null
    $r = [string]$xl.Run('AttachLink_TestFlushStaleParent', $attDirP, 'p.pdf', ('0' * 64))
    Check ($r -like 'blocked:*') "19d 父版本被第三方改动：落盘失败关闭（$($r.Substring(0, [Math]::Min(80, $r.Length)))…）"
    $recsP = @(Read-AuditLog $attDirP)
    Check ($recsP.Count -eq 1 -and [string]$recsP[0].new -ceq ('0' * 64)) '19d 失败关闭：只有第三方行落盘，被阻断的事件未写入'


    '--- 20) M8 归一与 RF 对齐：多箭头取末段、连接键以 rec.arch 为准、唯一 legacy 被新 ID 收养、同名异身份失败关闭 ---'
    $projN = "$base\projN"; $attDirN = "$projN\$attach"
    New-Item -ItemType Directory -Force -Path $attDirN | Out-Null
    Set-File "$attDirN\multi.pdf" 'Multi-v1'
    Set-File "$attDirN\zzz.pdf" 'Zed-v1'
    Set-File "$attDirN\y.pdf" 'Why-v1'
    Set-File "$attDirN\adopt.pdf" 'Adopt-v2'
    Set-File "$attDirN\amb.pdf" 'Amb-v1'
    Set-File "$attDirN\hijack.pdf" 'Hijack-v1'
    Set-File "$attDirN\oj.pdf" 'OldJoin-v2'
    $hMulti = Get-Sha256Hex "$attDirN\multi.pdf"; $hZzz = Get-Sha256Hex "$attDirN\zzz.pdf"
    $hAdoptV1 = '1' * 64; $hAdoptV2 = Get-Sha256Hex "$attDirN\adopt.pdf"; $hAmb = Get-Sha256Hex "$attDirN\amb.pdf"
    $hOjV1 = '4' * 64; $hOjV2 = Get-Sha256Hex "$attDirN\oj.pdf"
    $idX = 'aaaaaaaa-1111-2222-3333-444444444444'; $idY = 'bbbbbbbb-1111-2222-3333-444444444444'
    $idZ = 'cccccccc-1111-2222-3333-444444444444'; $idW = 'dddddddd-1111-2222-3333-444444444444'
    $idV = 'eeeeeeee-1111-2222-3333-444444444444'; $idO = 'ffffffff-1111-2222-3333-444444444444'
    Write-AuditLog $attDirN @(
        # 多箭头旧改名链（legacy 15 字段）：取【末段】multi.pdf 作连接键（与 RF split("→")[-1] 同口径）
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch '旧名a.pdf → 中名b.pdf → multi.pdf（2026 年归档）' -New $hMulti),
        # arch ≠ arch_text：连接键以 rec.arch 为准（arch_text 仅人话，不参与 legacy 身份）→ zzz.pdf
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '归集' -Ver 1 -Arch 'zzz.pdf' -ArchText 'y.pdf' -New $hZzz -AttachmentId $idX),
        # 同 arch 唯一 legacy 组被唯一新 ID 收养（RF 判据：legacy 哈希须出现在该 ID 的任一 new 里）：
        # 旧 15 字段行 + 收养桥（同 hash 归集）+ 同 ID 受控替换 → 整组以 idW 接续
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'adopt.pdf' -New $hAdoptV1),
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '归集' -Ver 1 -Arch 'adopt.pdf' -New $hAdoptV1 -AttachmentId $idW -Note '（旧记录接续收养：legacy 组以新 attachment_id 继承）'),
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '受控替换' -Ver 2 -Arch 'adopt.pdf' -Old $hAdoptV1 -New $hAdoptV2 -AttachmentId $idW),
        # old 接续收养（无收养桥）：legacy hash == 新事件 old 即证明父子接续（M8：new 或 old 皆可），
        # 旧 15 字段行 + 同 ID 受控替换（old=legacy hash，无桥行）→ 整组以 idO 接续
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'oj.pdf' -New $hOjV1),
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '受控替换' -Ver 2 -Arch 'oj.pdf' -Old $hOjV1 -New $hOjV2 -AttachmentId $idO),
        # 同名异身份：同一 arch 两个不同 ID（哈希相同、纯身份歧义）→ 整组冲突、失败关闭
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '归集' -Ver 1 -Arch 'amb.pdf' -New $hAmb -AttachmentId $idZ),
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '归集' -Ver 1 -Arch 'amb.pdf' -New $hAmb -AttachmentId $idY),
        # 无内容/哈希接续的「收养」：新 ID 行的 new/old 都接不上 legacy 组最新 new → 不收养，失败关闭
        (New-AuditEvent -Legacy15 -Tool 'Re-Filing v0.3.0' -Action '归集' -Ver 1 -Arch 'hijack.pdf' -New ('2' * 64)),
        (New-AuditEvent -Tool 'Re-Filing v0.4.3' -Action '归集' -Ver 1 -Arch 'hijack.pdf' -New ('3' * 64) -AttachmentId $idV))
    $wbN = $xl.Workbooks.Add()
    $wbN.SaveAs("$projN\底稿N.xlsx", 51)
    $wsN = $wbN.Worksheets.Item(1)
    Add-Link $wsN 'A1' "$attach\multi.pdf" 'multi'
    Add-Link $wsN 'A2' "$attach\zzz.pdf" 'zzz'
    Add-Link $wsN 'A3' "$attach\amb.pdf" 'amb'
    Add-Link $wsN 'A4' "$attach\adopt.pdf" 'adopt'
    Add-Link $wsN 'A5' "$attach\y.pdf" 'y'
    Add-Link $wsN 'A6' "$attach\hijack.pdf" 'hijack'
    Add-Link $wsN 'A7' "$attach\oj.pdf" 'oj'
    $msgN = Run-Index $wbN
    $rn1 = IdxRow $wbN "$attach\multi.pdf" "$($wsN.Name)!A1"
    Check ($rn1.F -ceq '一致 v1') "20 多箭头旧改名链取末段：multi.pdf 一致 v1（实际：$($rn1.F)）"
    $rn2 = IdxRow $wbN "$attach\zzz.pdf" "$($wsN.Name)!A2"
    Check ($rn2.F -ceq '一致 v1') "20 arch≠arch_text：连接键以 rec.arch 为准——zzz.pdf 一致 v1（实际：$($rn2.F)）"
    $rn3 = IdxRow $wbN "$attach\amb.pdf" "$($wsN.Name)!A3"
    Check ($rn3.F -ceq '■ 版本冲突') "20 同名异身份（同 arch 两个 ID）：失败关闭 ■ 版本冲突（实际：$($rn3.F)）"
    $rn4 = IdxRow $wbN "$attach\adopt.pdf" "$($wsN.Name)!A4"
    Check ($rn4.F -ceq '一致 v2') "20 唯一 legacy 组被新 ID 收养：adopt.pdf 一致 v2（实际：$($rn4.F)）"
    # arch_text 不得认领身份：y.pdf 与 zzz.pdf 的登记无关 → 作为未登记附件新登记 v1（而非沿用 idX 组）
    $rn5 = IdxRow $wbN "$attach\y.pdf" "$($wsN.Name)!A5"
    Check ($rn5.F -ceq '已登记 v1') "20 arch_text 不参与身份：y.pdf 未被 zzz.pdf 的登记认领，新登记 v1（实际：$($rn5.F)）"
    $rn6 = IdxRow $wbN "$attach\hijack.pdf" "$($wsN.Name)!A6"
    Check ($rn6.F -ceq '■ 版本冲突') "20 无内容/哈希接续的新 ID：不收养 legacy 组，失败关闭 ■ 版本冲突（实际：$($rn6.F)）"
    $rn7 = IdxRow $wbN "$attach\oj.pdf" "$($wsN.Name)!A7"
    Check ($rn7.F -ceq '一致 v2') "20 old 接续收养（无桥）：oj.pdf 一致 v2（实际：$($rn7.F)）"
    Check ((Log-Count $attDirN) -eq 12) '20 流水 12 行（11 条夹具 + y.pdf 新登记；收养与歧义组均不写）'
    # 双端一致：RF 侧读取同一流水——hijack（无哈希接续）使 rf_audit_load 整档失败关闭；
    # 逐行 normalize 后 adopt.pdf 唯一 ID = idW（收养成立）、zzz.pdf 归 idX（rec.arch 为准）、amb.pdf 多身份失败关闭
    if ((Test-Path $Python) -and (Test-Path $rfPy)) {
        $probe = "$base\rfadopt_probe.py"
        @"
import importlib.util, json
spec = importlib.util.spec_from_file_location("rf", r"$rfPy")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
try:
    recs = m.rf_audit_load(r"$projN")
    print("LOAD=OK")
except m.RFAuditError:
    print("LOAD=FAILCLOSED")                    # hijack.pdf：legacy hash 与新 ID 的 new 接不上 → RF 拒绝整档
    recs = []
    for ln in open(r"$attDirN\_history\auditlog.jsonl", encoding="utf-8"):
        ln = ln.strip()
        if ln:
            try:
                recs.append(m.rf_audit_normalize(json.loads(ln)))
            except ValueError:
                pass
print("ADOPT_ID=" + m.rf_audit_lookup_id(recs, "adopt.pdf"))
print("OJ_ID=" + m.rf_audit_lookup_id(recs, "oj.pdf"))
print("ZZZ_ID=" + m.rf_audit_lookup_id(recs, "zzz.pdf"))
try:
    m.rf_audit_lookup_id(recs, "amb.pdf")
    print("AMB=NOT_CLOSED")
except m.RFAuditError:
    print("AMB=FAILCLOSED")
"@ | Out-File $probe -Encoding utf8
        $out = & $Python $probe 2>&1 | Out-String
        Check ("$out" -match 'LOAD=FAILCLOSED') '20 双端一致：无哈希接续的 hijack.pdf 使 RF 整档失败关闭（AL 侧为同组 ■ 版本冲突）'
        Check ("$out" -match "ADOPT_ID=$idW") "20 双端一致：RF 认定 adopt.pdf 唯一 ID 为收养的新 ID（$($out.Trim() -replace "`r?`n", ' | ')）"
        Check ("$out" -match "OJ_ID=$idO") '20 双端一致：old 接续（无桥）收养 RF 同样成立——oj.pdf 归 idO'
        Check ("$out" -match "ZZZ_ID=$idX") '20 双端一致：RF 认定 zzz.pdf 连接键归 idX（rec.arch 为准）'
        Check ("$out" -match 'AMB=FAILCLOSED') '20 双端一致：RF 对 amb.pdf 同名异身份同样失败关闭'
    } else { "SKIP: 没有 Python 或 Re-Filing 脚本，§20 双端一致断言不执行" }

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
