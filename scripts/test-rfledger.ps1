# =====================================================================
# AttachLink v1.8.0 源文件台账回归（与归档程序 Re-Filing 的对接，中介机制）
# 规格：shake-hand\Re-Filing_源文件记录日志_对接规格(1).md
# 覆盖：文件位置 / UTF-8 无 BOM / CRLF / 末尾换行 / 与 Python json.dumps(indent=2) 逐字节一致 /
#       顶层与条目字段顺序 / cells[].at = 底稿!工作表!单元格 / items[] 身份键、refs、可移植路径、
#       size、mtime / 同源共用条目 / 同位置换源 / 内容更新只改 hash / 附件夹内源不登记（forget）/
#       文件夹条目 / 底稿引用 / .xls 底稿 / 与 Re-Filing 写出的台账合并、未知字段与其他底稿原样保留 /
#       写入失败只提示不影响链接 / 坏台账失败关闭 / 哈希不可用不登记 /
#       ■ 互通：直接调用 Re-Filing_v0.1.0.py 的 rf_ledger_load / rf_ledger_check /
#         rf_ledger_find_by_arch / rf_ledger_save 读取、核对、回写 AttachLink 生成的台账
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-rfledger.ps1 [-Python C:\Python314\python.exe]
# 期望末行：RESULT: PASS
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
param(
    [string]$Python = 'C:\Python314\python.exe'
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$attach = [string]([char]0x9644 + [char]0x4EF6)   # 附件
$base = Join-Path $env:TEMP 'opencode\rfledgertest'
$proj = "$base\proj"
$attDir = "$proj\$attach"
$histDir = "$attDir\_history"
$logPath = "$histDir\RFsource_ledger.json"
$wbAName = [string]([char]0x5E95) + [char]0x7A3F + 'A.xlsx'      # 底稿A.xlsx
$wbBName = [string]([char]0x5E95) + [char]0x7A3F + 'B.xls'       # 底稿B.xls
$srcTName = [string]([char]0x5E95) + [char]0x7A3F + 'T.xlsx'     # 底稿T.xlsx
$sheetOld = 'Sheet1'
$sheetRen = [string]([char]0x5BA1) + [char]0x5B9A + [char]0x8868               # 审定表
$sheetNew = [string]([char]0x6570) + [char]0x636E                             # 数据
$srcA = "$base\src\a.pdf"
$srcB = "$base\src\b.pdf"
$srcC = "$base\src\c.pdf"
$srcSubA = "$base\src\sub\a.pdf"
$srcFolder = "$base\src\folderX"
$srcT = "$base\src\$srcTName"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
$rfPy = Join-Path $PSScriptRoot '..\shake-hand\Re-Filing_v0.1.0.py'

# ---- 夹具 ----
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path "$base\src\sub", $srcFolder, $proj | Out-Null
Set-Content $srcA -Value 'content-a' -NoNewline
Set-Content $srcB -Value 'content-b' -NoNewline
Set-Content $srcC -Value 'content-c' -NoNewline
Set-Content $srcSubA -Value 'content-a-but-different' -NoNewline      # 与 a.pdf 同名异内容 → 副本另存 a(2).pdf
Set-Content "$srcFolder\f1.txt" -Value 'f1' -NoNewline

$ok = $true
$script:nPass = 0
function Check($cond, $label) {
    if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { $script:nPass++; "pass: $label" }
}
function Sha([string]$p) {
    $h = [Security.Cryptography.SHA256]::Create()
    try { return (($h.ComputeHash([IO.File]::ReadAllBytes($p)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $h.Dispose() }
}
function EpochSeconds([string]$p) { return ([DateTimeOffset](Get-Item $p).LastWriteTimeUtc).ToUnixTimeMilliseconds() / 1000.0 }
# 与 AttachLink / Re-Filing 同一规则（规格第 9 节）：最长匹配根 → %同名%；都不匹配原样
function ExpectedPortable([string]$p) {
    $best = ''; $bestLen = 0
    $roots = @(@($env:USERPROFILE, '%USERPROFILE%'), @($env:OneDrive, '%OneDrive%'), @($env:OneDriveConsumer, '%OneDrive%'), @($env:OneDriveCommercial, '%OneDrive%'))
    foreach ($pair in $roots) {
        $root = [string]$pair[0]
        if ($root.Length -gt 3 -and $root.EndsWith('\')) { $root = $root.TrimEnd('\') }
        if ($root.Length -gt $bestLen -and $p.Length -ge $root.Length -and $p.Substring(0, $root.Length).ToLower() -eq $root.ToLower() `
            -and ($p.Length -eq $root.Length -or $p.Substring($root.Length, 1) -eq '\')) { $best = [string]$pair[1]; $bestLen = $root.Length }
    }
    if ($best -eq '') { return $p }
    return $best + $p.Substring($bestLen)
}
function PortableJson([string]$p) { return (ExpectedPortable $p) -replace '\\', '\\' }   # JSON 里反斜杠双写
function Same-Bytes([byte[]]$a, [byte[]]$b) { return ([Convert]::ToBase64String($a) -ceq [Convert]::ToBase64String($b)) }
function Read-Ledger {
    $bytes = [IO.File]::ReadAllBytes($logPath)
    $text = [Text.Encoding]::UTF8.GetString($bytes)
    return @{ Bytes = $bytes; Text = $text; Led = ($text | ConvertFrom-Json) }
}
function Find-Doc($led, [string]$file) { return @($led.docs | Where-Object { $_.file -ceq $file })[0] }
function Find-Cell($doc, [string]$at) { if ($null -eq $doc) { return $null }; return @($doc.cells | Where-Object { $_.at -ceq $at })[0] }
function Find-ItemByKey($led, [string]$key) { return @($led.items | Where-Object { $_.key -ceq $key })[0] }
$isoRx = '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$'
function Assert-ByteFormat($log, $label) {
    Check ($log.Bytes.Length -gt 0 -and $log.Bytes[0] -eq 0x7B) "$label：UTF-8 无 BOM（首字节是 {）"
    Check ($log.Bytes[$log.Bytes.Length - 2] -eq 0x0D -and $log.Bytes[$log.Bytes.Length - 1] -eq 0x0A) "$label：末尾保留一个换行（CRLF）"
    Check (-not [regex]::IsMatch($log.Text, "(?<!`r)`n")) "$label：全部 CRLF、没有裸 LF"
    Check ($log.Text -notmatch '\\u[0-9a-fA-F]{4}') "$label：中文直接写、未转义"
    Check ($log.Text.StartsWith("{`r`n  `"schema`": 2,`r`n")) "$label：indent=2，顶层以 schema: 2 开头"
}
function Assert-Item($it, [string]$src, [string]$arch, [string[]]$refs, $label) {
    if ($null -eq $it) { Check $false "$label：找不到条目"; return }
    $itNames = $it.PSObject.Properties.Name -join ','
    Check (($itNames -eq 'key,recorded,refs,path,hash,size,mtime,synced,arch,kind,status') -or `
           ($itNames -eq 'key,recorded,refs,path,hash,size,mtime,synced,arch,kind,status,attachment_id')) "$label：条目字段顺序（attachment_id 仅可追加在末尾）"
    Check ($it.key -ceq (Sha $src)) "$label：key = 首次登记的 SHA-256"
    Check ($it.hash -ceq (Sha $src)) "$label：hash = 源文件当前 SHA-256"
    Check ($it.recorded -match $isoRx -and $it.synced -match $isoRx) "$label：recorded / synced 为本地时间"
    Check ($it.path -ceq (ExpectedPortable $src)) "$label：path 为可移植路径（实际 $($it.path)）"
    Check ([long]$it.size -eq (Get-Item $src).Length) "$label：size = 源文件字节数"
    Check ([math]::Abs([double]$it.mtime - (EpochSeconds $src)) -lt 0.01) "$label：mtime = 源文件修改时间（UTC 浮点秒）"
    Check ($it.arch -ceq $arch -and $it.kind -eq 'file' -and $it.status -eq 'active') "$label：arch / kind / status"
    Check ((@($it.refs) -join '|') -ceq ($refs -join '|')) "$label：refs = $($refs -join ', ')（实际 $(@($it.refs) -join ', ')）"
}
function Assert-Cell($c, [string]$at, [string]$key, [string]$display, [string]$arch, $label) {
    if ($null -eq $c) { Check $false "$label：找不到单元格 $at"; return }
    $cNames = $c.PSObject.Properties.Name -join ','
    Check (($cNames -eq 'at,kind,source,display,arch') -or `
           ($cNames -eq 'at,kind,source,display,arch,attachment_id')) "$label：单元格字段顺序（attachment_id 仅可追加在末尾）"
    Check ($c.at -ceq $at -and $c.kind -eq 'rel') "$label：at = $at"
    Check ($c.source -ceq $key) "$label：source = 条目 key"
    Check ($c.display -ceq $display -and $c.arch -ceq $arch) "$label：display / arch"
}
# Re-Filing 互通助手：直接调用它的台账函数
$pyHelper = "$base\rf_interop.py"
$pyCode = @'
# -*- coding: utf-8 -*-
import sys, os, json, importlib.util
folder, rf_py, mode = sys.argv[1], sys.argv[2], sys.argv[3]
def load_rf():
    spec = importlib.util.spec_from_file_location("refiling", rf_py)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m
def path():
    return os.path.join(folder, "附件", "_history", "RFsource_ledger.json")
def redump():
    d = json.load(open(path(), encoding="utf-8"))
    return json.dumps(d, ensure_ascii=False, indent=2)
if mode == "conform":
    t = open(path(), encoding="utf-8", newline="").read()
    print("CONFORM OK" if t == redump().replace("\n", "\r\n") + "\r\n" else "CONFORM DIFF")
elif mode == "conform-loose":              # Re-Filing 自己的 json.dump 不写末尾换行：两种都算一致
    t = open(path(), encoding="utf-8", newline="").read()
    body = redump().replace("\n", "\r\n")
    print("CONFORM OK" if t in (body, body + "\r\n") else "CONFORM DIFF")
elif mode == "load":
    rf = load_rf()
    led = rf.rf_ledger_load(folder)
    print("LOADED docs=%d items=%d schema=%s" % (len(led["docs"]), len(led["items"]), led.get("schema")))
    for it in led["items"]:
        print("ITEM %s refs=%d path=%s size=%r mtime=%r arch=%s kind=%s status=%s" % (
            it["key"][:12], len(it.get("refs", [])), it["path"], it["size"], it["mtime"], it["arch"], it["kind"], it["status"]))
    for d in led["docs"]:
        for c in d["cells"]:
            print("CELL %s source=%s arch=%s" % (c["at"], (c.get("source") or "")[:12], c.get("arch")))
elif mode == "check":
    rf = load_rf()
    led, changes = rf.rf_ledger_check(folder)
    print("CHANGES", len(changes))
    for c in changes:
        print("CHANGE %s %s %s" % (c["kind"], c["key"][:12], c.get("path", "")))
    it = rf.rf_ledger_find_by_arch(folder, os.path.join(folder, "附件", "a.pdf"), None, led)
    print("BYARCH", (it["path"] if it else None), (it["key"][:12] if it else None))
elif mode == "save":                      # Re-Filing 用它自己的 writer 回写一遍
    rf = load_rf()
    led = rf.rf_ledger_load(folder)
    rf.rf_ledger_save(folder, led)
    print("SAVED")
elif mode == "decorate":                  # 加一个未知字段与一本别人登记的底稿，供「原样保留」断言
    p = path()
    led = json.load(open(p, encoding="utf-8"))
    led["note_from_other_tool"] = "keep me"
    led["docs"].append({"file": "别人的底稿.xlsx", "sheets": {"sheet3": "目录"}, "extra_doc_field": 7,
                        "cells": [{"at": "别人的底稿.xlsx!目录!B2", "kind": "rel", "source": "9" * 64, "display": "外来的", "arch": "外来.pdf", "extra_cell_field": True}]})
    led["items"].append({"key": "9" * 64, "recorded": "2026-01-01T09:00:00", "refs": ["别人的底稿.xlsx!目录!B2"],
                         "path": "C:\\elsewhere\\外来.pdf", "hash": "9" * 64, "size": 8103, "mtime": 1720000000.0,
                         "synced": "2026-01-01T09:00:00", "arch": "外来.pdf", "kind": "file", "status": "active", "extra_item_field": None})
    open(p, "w", encoding="utf-8", newline="").write(json.dumps(led, ensure_ascii=False, indent=2).replace("\n", "\r\n") + "\r\n")
    print("DECORATED")
'@
[IO.File]::WriteAllText($pyHelper, $pyCode, (New-Object Text.UTF8Encoding $false))
$pyAvailable = (Test-Path $Python) -and (Test-Path $rfPy)
if (-not $pyAvailable) { "SKIP: 找不到 Python（$Python）或 Re-Filing 源码（$rfPy），互通段与逐字节比对不执行" }
function Invoke-Rf([string]$mode) {
    if (-not $pyAvailable) { return @() }
    $env:PYTHONIOENCODING = 'utf-8'
    $out = & $Python $pyHelper $proj $rfPy $mode 2>&1
    if ($LASTEXITCODE -ne 0) { throw "Re-Filing 互通助手（$mode）失败：$($out -join ' ')" }
    return @($out | ForEach-Object { [string]$_ })
}
function Conforms($label) { if ($pyAvailable) { Check ((Invoke-Rf 'conform') -contains 'CONFORM OK') "$label：与 Python json.dumps(indent=2) 逐字节一致" } }

Add-Type -Namespace WP -Name U32c -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
function Get-XlPid($xl) { $procId = 0; [void][WP.U32c]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId); return $procId }

$xl = $null
$killer = $null
$sentinel = "$base\done.flag"
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xlPid = Get-XlPid $xl
    # 超时兜底：3 分钟后脚本仍未结束（COM 卡死在模态框，如编译错误提示）→ 按 PID 结束本实例
    $killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
        "Start-Sleep -Seconds 180; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }"
    $null = $xl.Workbooks.Open($xlam)                  # 第一时间装载 dist 副本（防常驻看门狗抢装）
    # v1.6.4：加载项不再带 Workbook_Open，打开不隐式初始化——菜单、快捷键、应用事件都由显式初始化建立
    $null = $xl.Run('AttachLink_Initialize')
    $xl.DisplayAlerts = $false                         # 红线：设在打开加载项之后

    $swb = $xl.Workbooks.Add()
    $swb.SaveAs($srcT, 51)
    $swb.Close($false)

    $wbA = $xl.Workbooks.Add()
    $wbA.SaveAs("$proj\$wbAName", 51)
    $ws = $wbA.Worksheets.Item(1)
    $wbA.Activate()

    '--- 0) 版本 ---'
    $ver = [string]$xl.Run('AttachLink_GetVersion')
    $basText = [IO.File]::ReadAllText($basSrc, [Text.Encoding]::UTF8)
    $expectVer = [regex]::Match($basText, 'ATTACHLINK_VERSION As String = "([0-9.]+)"').Groups[1].Value
    Check ($ver -eq '1.9.2' -and $expectVer -eq '1.9.2') "GetVersion=1.9.2（实际 $ver，源码 $expectVer）"

    '--- 1) 首次插入（一批两文件）：位置 / 字节样式 / 结构 ---'
    $s = [string]$xl.Run('AttachLink_InsertCore', "$srcA|$srcB", $ws.Range('A1:B1'))
    "    $($s -replace "`r`n", ' | ')"
    Check ($s -notlike '*台账未完整写入*') '汇总不带台账失败提示（引用模型：成功提示含「源文件台账」字样，只查失败标记）'
    Check (Test-Path $logPath) "台账在 <附件夹>\_history\RFsource_ledger.json"
    $log = Read-Ledger
    Assert-ByteFormat $log '首次写入'
    Conforms '首次写入'
    $led = $log.Led
    Check (($led.PSObject.Properties.Name -join ',') -eq 'schema,created,updated,root,docs,items') '顶层字段顺序 schema, created, updated, root, docs, items'
    Check ($led.schema -eq 2 -and $led.created -match $isoRx -and $led.updated -match $isoRx) 'schema = 2，created / updated 为本地时间'
    Check ($led.root -ceq $proj) "root = 项目根目录（实际 $($led.root)）"
    Check (@($led.docs).Count -eq 1 -and @($led.items).Count -eq 2) '一本底稿、两个条目'
    $doc = Find-Doc $led $wbAName
    Check ($null -ne $doc -and $doc.file -ceq $wbAName -and @($doc.PSObject.Properties.Name).Count -eq 3) 'docs[0]：file / sheets / cells'
    Check ($null -ne $doc -and @($doc.sheets.PSObject.Properties).Count -eq 0) 'sheets 为空对象 {}'
    Assert-Cell (Find-Cell $doc "$wbAName!$sheetOld!A1") "$wbAName!$sheetOld!A1" (Sha $srcA) 'a' 'a.pdf' 'A1'
    Assert-Cell (Find-Cell $doc "$wbAName!$sheetOld!B1") "$wbAName!$sheetOld!B1" (Sha $srcB) 'b' 'b.pdf' 'B1'
    Assert-Item (Find-ItemByKey $led (Sha $srcA)) $srcA 'a.pdf' @("$wbAName!$sheetOld!A1") '条目 a.pdf'
    Assert-Item (Find-ItemByKey $led (Sha $srcB)) $srcB 'b.pdf' @("$wbAName!$sheetOld!B1") '条目 b.pdf'
    Check ([string](Find-ItemByKey $led (Sha $srcA)).attachment_id -match '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$') '条目 a.pdf 带 attachment_id 投影（插入登记引用生成的 UUID）'
    if ($base.StartsWith($env:USERPROFILE, [StringComparison]::OrdinalIgnoreCase)) {
        Check ((Find-ItemByKey $led (Sha $srcA)).path -like '%USERPROFILE%\*') '夹具在用户目录下 → path 用 %USERPROFILE% 占位符'
    } else { "SKIP: 夹具不在用户目录下（$base），占位符改由第 6 段的纯函数断言覆盖" }
    if ($pyAvailable) {
        $out = Invoke-Rf 'load'
        Check (@($out | Where-Object { $_ -like 'LOADED docs=1 items=2*' }).Count -eq 1) "互通：Re-Filing 的 rf_ledger_load 读出 1 本底稿、2 个条目（实际：$($out[0])）"
        $out = Invoke-Rf 'check'
        Check (($out -contains 'CHANGES 0')) "互通：rf_ledger_check 判定源文件无变化（实际：$($out -join ' ; ')）"
        $keyA12 = (Sha $srcA).Substring(0, 12)
        Check (@($out | Where-Object { $_ -like "BYARCH *a.pdf $keyA12" }).Count -eq 1) "互通：rf_ledger_find_by_arch 按副本名找回原始源路径（实际：$($out[-1])）"
    }

    '--- 2) at 与合并语义 ---'
    # 2a 同名异内容：引用模型不复制——各自直指原文件，arch 预填源文件名（归档时校正）
    $null = $xl.Run('AttachLink_InsertCore', $srcSubA, $ws.Range('C1'))
    $led = (Read-Ledger).Led
    Check (-not (Test-Path "$attDir\a(2).pdf") -and -not (Test-Path "$attDir\a.pdf")) '2a 不复制副本（同名异内容各自直指原文件）'
    Assert-Item (Find-ItemByKey $led (Sha $srcSubA)) $srcSubA 'a.pdf' @("$wbAName!$sheetOld!C1") '2a 条目（同名异内容）'
    Assert-Cell (Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetOld!C1") "$wbAName!$sheetOld!C1" (Sha $srcSubA) 'a' 'a.pdf' '2a 单元格'
    # 2b 同内容再插一格 → 共用同一条目，refs 追加
    $null = $xl.Run('AttachLink_InsertCore', $srcA, $ws.Range('D1'))
    $led = (Read-Ledger).Led
    Check (@($led.items).Count -eq 3) '2b 同内容不新建条目'
    Assert-Item (Find-ItemByKey $led (Sha $srcA)) $srcA 'a.pdf' @("$wbAName!$sheetOld!A1", "$wbAName!$sheetOld!D1") '2b 条目 refs 追加 D1'
    # 2c 表改名后插入：at 用当时的真实表名
    $ws.Name = $sheetRen
    $null = $xl.Run('AttachLink_InsertCore', $srcA, $ws.Range('E5'))
    $led = (Read-Ledger).Led
    Assert-Cell (Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetRen!E5") "$wbAName!$sheetRen!E5" (Sha $srcA) 'a' 'a.pdf' '2c at 用真实表名'
    # 2d 新工作表
    $ws2 = $wbA.Worksheets.Add([System.Reflection.Missing]::Value, $ws)
    $ws2.Name = $sheetNew
    $null = $xl.Run('AttachLink_InsertCore', $srcB, $ws2.Range('B2'))
    $led = (Read-Ledger).Led
    Assert-Cell (Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetNew!B2") "$wbAName!$sheetNew!B2" (Sha $srcB) 'b' 'b.pdf' '2d 新表的单元格'
    Assert-Item (Find-ItemByKey $led (Sha $srcB)) $srcB 'b.pdf' @("$wbAName!$sheetOld!B1", "$wbAName!$sheetNew!B2") '2d 条目 refs 跨表累加'
    # 2e 同一位置换源：单元格改指新条目，旧条目的 refs 去掉该位置
    #（2c 已把 Sheet1 改名为「审定表」：旧单元格的 at 保留插入时的表名、不重写——与 Re-Filing 的 at 口径一致；
    #  换源用改名后插入的 E5 来测）
    $null = $xl.Run('AttachLink_InsertCore', $srcB, $ws.Range('E5'))
    $led = (Read-Ledger).Led
    $cE5 = Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetRen!E5"
    Check ($null -ne $cE5 -and $cE5.source -ceq (Sha $srcB) -and $cE5.arch -ceq 'b.pdf' -and $cE5.display -ceq 'b') '2e 同位置换源：source / arch / display 更新'
    Assert-Item (Find-ItemByKey $led (Sha $srcA)) $srcA 'a.pdf' @("$wbAName!$sheetOld!A1", "$wbAName!$sheetOld!D1") '2e 旧条目 refs 不再含 E5'
    Check (@($led.items).Count -eq 3) '2e 条目数不变'
    Assert-Item (Find-ItemByKey $led (Sha $srcB)) $srcB 'b.pdf' @("$wbAName!$sheetOld!B1", "$wbAName!$sheetNew!B2", "$wbAName!$sheetRen!E5") '2e 新条目 refs 追加 E5'
    # 2f 源文件内容变了、路径没变：按路径找到条目，key 与 recorded 不变，hash / size / mtime 更新
    $oldKey = Sha $srcSubA                          # 变更前的身份键
    $recBefore = (Find-ItemByKey $led $oldKey).recorded
    Start-Sleep -Milliseconds 1100                 # 确保 mtime 变化可测
    Set-Content $srcSubA -Value 'content-a-but-different-AGAIN-longer' -NoNewline
    $null = $xl.Run('AttachLink_InsertCore', $srcSubA, $ws.Range('F1'))
    $led = (Read-Ledger).Led
    $itF = Find-ItemByKey $led $oldKey
    Check ($null -ne $itF) '2f 仍按原 key 找到条目（key 不随内容改）'
    if ($null -ne $itF) {
        Check ($itF.hash -ceq (Sha $srcSubA) -and [long]$itF.size -eq (Get-Item $srcSubA).Length) '2f hash / size 更新为新内容'
        Check ($itF.recorded -ceq $recBefore) '2f recorded 保留首次登记时间'
        Check ((@($itF.refs) -join '|') -ceq "$wbAName!$sheetOld!C1|$wbAName!$sheetRen!F1") "2f refs 追加 F1（实际：$(@($itF.refs) -join ', ')）"
        Check ((Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetRen!F1").source -ceq $oldKey) '2f 单元格 source 指向原 key'
    }
    # 2g 源文件就在附件夹里：不登记外部源（规格 7.9）
    $null = $xl.Run('AttachLink_InsertCore', $srcA, $ws.Range('H1'))          # 先让 H1 指向外部源
    $led = (Read-Ledger).Led
    Check ((Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetRen!H1").source -ceq (Sha $srcA)) '2g H1 先指向外部 a.pdf'
    $null = $xl.Run('AttachLink_InsertCore', "$attDir\a.pdf", $ws.Range('H1'))  # 再插入附件夹内的副本
    $led = (Read-Ledger).Led
    $cH1 = Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetRen!H1"
    Check ($null -ne $cH1 -and $cH1.source -ceq '' -and $cH1.arch -ceq 'a.pdf') '2g 附件夹内源：单元格 source 清空、arch 照记'
    Assert-Item (Find-ItemByKey $led (Sha $srcA)) $srcA 'a.pdf' @("$wbAName!$sheetOld!A1", "$wbAName!$sheetOld!D1") '2g 旧条目 refs 去掉 H1'
    Check (@($led.items).Count -eq 3) '2g 不新建条目'
    Conforms '合并后'

    '--- 3) 文件夹 / 底稿引用 / .xls ---'
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $ws.Range('C3'), $srcFolder, 'folderX')
    Check ($r -eq '') "3a 文件夹登记返回空（实际：$r）"
    $led = (Read-Ledger).Led
    $dirKey = 'dir:' + $srcFolder.ToLower()
    $itDir = Find-ItemByKey $led $dirKey
    Check ($null -ne $itDir) '3a 文件夹条目 key = dir:<小写绝对路径>'
    if ($null -ne $itDir) {
        Check ($itDir.kind -eq 'dir' -and $itDir.hash -ceq '' -and [long]$itDir.size -eq 0 -and [double]$itDir.mtime -eq 0) '3a kind=dir、hash 空、size / mtime 为 0'
        Check ($itDir.path -ceq (ExpectedPortable $srcFolder) -and $itDir.arch -ceq 'folderX') '3a path 可移植、arch 为副本文件夹名'
        Check ((@($itDir.refs) -join '|') -ceq "$wbAName!$sheetRen!C3") '3a refs'
        Check ((Find-Cell (Find-Doc $led $wbAName) "$wbAName!$sheetRen!C3").source -ceq $dirKey) '3a 单元格 source 指向 dir 条目'
    }
    $rawDir = [regex]::Match((Read-Ledger).Text, '"key": "dir:[^"]+",\r\n\s+"recorded": "[^"]+",\r\n\s+"refs": \[\r\n\s+"[^"]+"\r\n\s+\],\r\n\s+"path": "[^"]+",\r\n\s+"hash": "",\r\n\s+"size": 0,\r\n\s+"mtime": 0,')
    Check ($rawDir.Success) '3a 文件夹条目：size / mtime 写整数 0（不是 0.0）'
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $ws.Range('C3'), "$srcFolder\", 'folderX')
    $led = (Read-Ledger).Led
    Check ($r -eq '' -and @($led.items).Count -eq 4) '3a 带尾部反斜杠的同一文件夹：同位置合并、不新增条目'
    $wbB = $xl.Workbooks.Add()
    $wbB.SaveAs("$proj\$wbBName", 56)
    $wsB = $wbB.Worksheets.Item(1)
    $wbB.Activate()
    $s = [string]$xl.Run('AttachLink_InsertCrossRefCore', $srcT, 'Sheet1', $wsB.Range('A1'))
    "    $($s -replace "`r`n", ' | ')"
    Check ($s -notlike '*台账未写入*') '3b 底稿引用汇总不带台账失败提示'
    $led = (Read-Ledger).Led
    $docB = Find-Doc $led $wbBName
    Assert-Cell (Find-Cell $docB "$wbBName!Sheet1!A1") "$wbBName!Sheet1!A1" (Sha $srcT) ($srcTName -replace '\.xlsx$', '-Sheet1') $srcTName '3b .xls 底稿的底稿引用'
    Assert-Item (Find-ItemByKey $led (Sha $srcT)) $srcT $srcTName @("$wbBName!Sheet1!A1") '3b 条目记原始目标底稿'
    Check (@($led.docs).Count -eq 2) '3b docs 两本底稿'
    Conforms '文件夹 / 底稿引用之后'

    '--- 4) 与 Re-Filing 共用一份：对方写回、未知字段与其他底稿原样保留 ---'
    if ($pyAvailable) {
        $createdBefore = $led.created
        Invoke-Rf 'save' | Out-Null                       # Re-Filing 用它的 writer 回写（updated / root 刷新；它不写末尾换行）
        Check ((Invoke-Rf 'conform-loose') -contains 'CONFORM OK') '4 Re-Filing 回写后仍与 json.dumps 一致（末尾换行可有可无）'
        Invoke-Rf 'decorate' | Out-Null                   # 再混入未知字段与别人登记的底稿 / 条目
        $null = $xl.Run('AttachLink_InsertCore', $srcC, $wsB.Range('J1'))
        $led = (Read-Ledger).Led
        Check ($led.note_from_other_tool -ceq 'keep me') '4 未知顶层字段原样保留'
        $docX = Find-Doc $led '别人的底稿.xlsx'
        Check ($null -ne $docX -and $docX.extra_doc_field -eq 7 -and $docX.sheets.sheet3 -ceq '目录' -and $docX.cells[0].extra_cell_field -eq $true) '4 别人的底稿（含未知字段）原样保留'
        $itX = Find-ItemByKey $led ('9' * 64)
        Check ($null -ne $itX -and $itX.extra_item_field -eq $null -and $itX.path -ceq 'C:\elsewhere\外来.pdf') '4 别人的条目（含 null 字段、不改写的 path）原样保留'
        Check ($led.created -ceq $createdBefore) '4 created 不被改写'
        Assert-Cell (Find-Cell (Find-Doc $led $wbBName) "$wbBName!Sheet1!J1") "$wbBName!Sheet1!J1" (Sha $srcC) 'c' 'c.pdf' '4 新单元格并入既有台账'
        Conforms '与 Re-Filing 交替写入后'
    }

    '--- 5) 失败路径 ---'
    # 5a _history 被同名文件占住 → 只提示，链接照常
    Remove-Item $histDir -Recurse -Force
    Set-Content "$attDir\_history" -Value 'iam-a-file' -NoNewline
    $s = [string]$xl.Run('AttachLink_InsertCore', $srcA, $wsB.Range('B2'))
    "    $($s -replace "`r`n", ' | ')"
    Check ($s -like '*源文件台账未完整写入*无法创建目录*') '5a 汇总如实提示台账未写入及原因'
    Check ($wsB.Range('B2').Hyperlinks.Count -eq 1) '5a 链接照常建立、不受台账失败影响'
    Remove-Item "$attDir\_history" -Force
    $null = $xl.Run('AttachLink_InsertCore', $srcA, $wsB.Range('B2'))     # 同位置再插：台账与目录重建
    Check (Test-Path $logPath) '5a 目录恢复后可重建台账'
    # 5b 坏台账：失败关闭，不改动文件
    Set-Content $logPath -Value '{ this is not json' -NoNewline -Encoding ASCII
    $badBytes = [IO.File]::ReadAllBytes($logPath)
    $s = [string]$xl.Run('AttachLink_InsertCore', $srcA, $wsB.Range('C2'))
    "    $($s -replace "`r`n", ' | ')"
    Check ($s -like '*源文件台账未完整写入*无法解析*未改动*') '5b 坏台账：提示无法解析、未改动'
    Check (Same-Bytes $badBytes ([IO.File]::ReadAllBytes($logPath))) '5b 坏台账文件字节未变'
    Check ($wsB.Range('C2').Hyperlinks.Count -eq 1) '5b 链接照常建立'
    # 5c 顶层不是对象 / items 不是数组
    Set-Content $logPath -Value '[1, 2]' -NoNewline -Encoding ASCII
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $wsB.Range('C3'), $srcA, 'a.pdf')
    Check ($r -like '失败：*顶层不是 JSON 对象*') "5c 顶层数组（实际：$r）"
    Set-Content $logPath -Value '{"schema": 2, "items": {}}' -NoNewline -Encoding ASCII
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $wsB.Range('C3'), $srcA, 'a.pdf')
    Check ($r -like '失败：*items 不是数组*') "5c items 不是数组（实际：$r）"
    # 5d 源文件算不出哈希：不登记这一条，台账不动
    Remove-Item $logPath -Force
    $null = $xl.Run('AttachLink_InsertCore', $srcA, $wsB.Range('D2'))     # 重建一份干净的台账
    $null = $xl.Run('AttachLink_LedgerRegister', $wsB.Range('E5'), $srcC, 'c.pdf')   # 给第 7 段留一条 c.pdf
    $bytesBefore = [IO.File]::ReadAllBytes($logPath)
    $lockStream = [IO.File]::Open($srcB, 'Open', 'Read', 'None')            # 独占锁 → 哈希失败
    try {
        $r = [string]$xl.Run('AttachLink_LedgerRegister', $wsB.Range('C3'), $srcB, 'b.pdf')
        "    $r"
        Check ($r -like '失败：*b.pdf*哈希不可用*') "5d 哈希不可用时返回失败说明并点名文件（实际：$r）"
    } finally { $lockStream.Close() }
    Check (Same-Bytes $bytesBefore ([IO.File]::ReadAllBytes($logPath))) '5d 台账字节未变'
    $r = [string]$xl.Run('AttachLink_LedgerRegister', $wsB.Range('C3'), $srcB, 'b.pdf')
    Check ($r -eq '') '5d 解锁后同一位置可登记'

    '--- 6) 可移植路径纯函数（规格第 9 节） ---'
    $up = $env:USERPROFILE
    $r = [string]$xl.Run('AttachLink_TestPortablePath', "$up\Desktop\x.pdf")
    Check ($r -eq '%USERPROFILE%\Desktop\x.pdf') "USERPROFILE 根 → %USERPROFILE%（实际：$r）"
    $r = [string]$xl.Run('AttachLink_TestPortablePath', ($up.ToUpper() + '\Desktop\x.pdf'))
    Check ($r -eq '%USERPROFILE%\Desktop\x.pdf') "根的匹配不区分大小写（实际：$r）"
    $r = [string]$xl.Run('AttachLink_TestPortablePath', ($up + '2\x.pdf'))
    Check ($r -eq ($up + '2\x.pdf')) "只做目录边界匹配，同名前缀的兄弟目录不替换（实际：$r）"
    $r = [string]$xl.Run('AttachLink_TestPortablePath', 'C:\Windows\x.pdf')
    Check ($r -eq 'C:\Windows\x.pdf') "不在根下原样保留（实际：$r）"
    $r = [string]$xl.Run('AttachLink_TestPortablePath', '\\srv\share\a.pdf')
    Check ($r -eq '\\srv\share\a.pdf') "UNC 路径原样保留（实际：$r）"
    foreach ($v in @('OneDrive', 'OneDriveConsumer', 'OneDriveCommercial')) {
        if ([Environment]::GetEnvironmentVariable($v)) {
            $r = [string]$xl.Run('AttachLink_TestPortablePath', "$([Environment]::GetEnvironmentVariable($v))\Documents\a.pdf")
            Check ($r -eq '%OneDrive%\Documents\a.pdf') "$v 根 → %OneDrive%（实际：$r）"
        }
    }
    if (-not ($env:OneDrive -or $env:OneDriveConsumer -or $env:OneDriveCommercial)) { 'SKIP: 本机没有 OneDrive 环境变量，%OneDrive% 分支未实测' }

    '--- 7) 互通：源文件变化后 Re-Filing 的变更检测 ---'
    if ($pyAvailable) {
        $keyB = (Sha $srcB).Substring(0, 12)
        $keyC = (Sha $srcC).Substring(0, 12)
        Set-Content $srcB -Value 'content-b-CHANGED' -NoNewline
        $out = Invoke-Rf 'check'
        Check (@($out | Where-Object { $_ -like "CHANGE replaced $keyB*" }).Count -eq 1) "7 源文件内容变了：rf_ledger_check 报 replaced（实际：$($out -join ' ; ')）"
        Set-Content $srcB -Value 'content-b' -NoNewline
        Remove-Item $srcC -Force
        $out = Invoke-Rf 'check'
        Check (@($out | Where-Object { $_ -like "CHANGE missing $keyC*" }).Count -eq 1) "7 源文件被删：rf_ledger_check 报 missing（实际：$($out -join ' ; ')）"
        Set-Content $srcC -Value 'content-c' -NoNewline
        $out = Invoke-Rf 'check'
        Check (($out -contains 'CHANGES 0')) "7 恢复后：无变化（实际：$($out -join ' ; ')）"
    }

    '--- 8) 不留临时文件与备份 ---'
    Check (@(Get-ChildItem $histDir -File | Where-Object { $_.Name -like '*.tmp' -or $_.Name -like '*.bak' }).Count -eq 0) '_history 下没有 .tmp / .bak 残留'
    Check (@(Get-ChildItem $histDir -File | Where-Object { $_.Name -ne 'RFsource_ledger.json' -and $_.Name -ne 'auditlog.jsonl' }).Count -eq 0) '_history 下只有台账与归档操作记录（无其他残留）'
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

"断言通过：$script:nPass"
if ($script:ok) {
    Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host 'RESULT: PASS（夹具已清理）'; exit 0
} else {
    Write-Host ('RESULT: FAIL（夹具保留在 ' + $base + '）'); exit 1
}
