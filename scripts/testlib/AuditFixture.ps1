# =====================================================================
# AttachLink 测试共用：归档操作记录 auditlog.jsonl 夹具与断言助手（v1.9.2）
# ---------------------------------------------------------------------
# 用法：在测试脚本里 . (Join-Path $PSScriptRoot 'testlib\AuditFixture.ps1')
# 契约来源：shake-hand\v3\归档中介契约_v1.md（2026-12-02 实现基线，AttachLink 1.9.2 / Re-Filing 0.4.1）
#   位置   <附件夹>\_history\auditlog.jsonl    UTF-8 无 BOM   每行一条 JSON   CRLF
#   新记录 17 字段（顺序固定）：旧 15 字段 + attachment_id + job_id；
#   旧 15 字段行按 legacy:<规范化arch> 兼容读取（-Legacy15 生成）
#   arch = 小写文件名（子目录文件 = 小写相对子路径）；ver 整数；old/new 完整 64 位小写哈希
# 注意：含中文，必须 UTF-8 with BOM。纯函数，不改任何全局状态。
# =====================================================================

# JSON 字符串转义（与 Python json.dumps(ensure_ascii=False) 同口径：中文原样，只转义 \ " 与控制字符）
function ConvertTo-AuditJsonString([string]$s) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    foreach ($ch in $s.ToCharArray()) {
        $code = [int]$ch
        switch ($code) {
            34    { [void]$sb.Append('\"') }
            92    { [void]$sb.Append('\\') }
            8     { [void]$sb.Append('\b') }
            12    { [void]$sb.Append('\f') }
            10    { [void]$sb.Append('\n') }
            13    { [void]$sb.Append('\r') }
            9     { [void]$sb.Append('\t') }
            default {
                if ($code -lt 32) { [void]$sb.Append(('\u{0:x4}' -f $code)) } else { [void]$sb.Append($ch) }
            }
        }
    }
    [void]$sb.Append('"')
    $sb.ToString()
}

# 生成一行事件（Re-Filing 风格的默认值；AttachLink 写出的行用 -Tool 'AttachLink v1.9.2' -Note …）
# 恒输出 17 键（attachment_id 空 = legacy 语义兼容行）；-Legacy15 生成旧 15 字段行（测 legacy 兼容读取用）
function New-AuditEvent {
    param(
        [string]$At = '2026-12-02T12:00:00',
        [string]$Tool = 'Re-Filing v0.4.1',
        [string]$By = '张三（zhangsan）',
        [string]$Action = '归集',
        [int]$Ver = 1,
        [string]$Created = '',
        [string]$Updated = '',
        [string]$Cell = '',
        [string]$Display = '',
        [Parameter(Mandatory)][string]$Arch,
        [string]$ArchText = '',
        [string]$Src = '',
        [string]$Old = '',
        [string]$New = '',
        [string]$Note = '',
        [string]$AttachmentId = '',
        [string]$JobId = '',
        [switch]$Legacy15
    )
    if (-not $Created) { $Created = $At }
    if (-not $Updated) { $Updated = $At }
    if (-not $ArchText) { $ArchText = $Arch }
    $parts = @(
        (ConvertTo-AuditJsonString $At), (ConvertTo-AuditJsonString $Tool), (ConvertTo-AuditJsonString $By),
        (ConvertTo-AuditJsonString $Action), [string]$Ver, (ConvertTo-AuditJsonString $Created), (ConvertTo-AuditJsonString $Updated),
        (ConvertTo-AuditJsonString $Cell), (ConvertTo-AuditJsonString $Display), (ConvertTo-AuditJsonString $Arch),
        (ConvertTo-AuditJsonString $ArchText), (ConvertTo-AuditJsonString $Src), (ConvertTo-AuditJsonString $Old),
        (ConvertTo-AuditJsonString $New), (ConvertTo-AuditJsonString $Note)
    )
    $names = 'at', 'tool', 'by', 'action', 'ver', 'created', 'updated', 'cell', 'display', 'arch', 'arch_text', 'src', 'old', 'new', 'note'
    if (-not $Legacy15) {
        $parts += (ConvertTo-AuditJsonString $AttachmentId), (ConvertTo-AuditJsonString $JobId)
        $names += 'attachment_id', 'job_id'
    }
    $kv = for ($i = 0; $i -lt $names.Count; $i++) { '"' + $names[$i] + '": ' + $parts[$i] }
    '{' + ($kv -join ', ') + '}'
}

function Get-AuditLogPath([string]$AttachDir) { Join-Path (Join-Path $AttachDir '_history') 'auditlog.jsonl' }

# 写夹具：默认 UTF-8 无 BOM + CRLF + 末尾换行（Re-Filing 的落盘形态）
function Write-AuditLog {
    param([Parameter(Mandatory)][string]$AttachDir, [Parameter(Mandatory)][AllowEmptyString()][string[]]$Lines, [switch]$LF, [switch]$NoTrailingNewline)
    $p = Get-AuditLogPath $AttachDir
    $dir = Split-Path -Parent $p
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $nl = if ($LF) { "`n" } else { "`r`n" }
    $text = ($Lines -join $nl)
    if (-not $NoTrailingNewline) { $text += $nl }
    [System.IO.File]::WriteAllBytes($p, (New-Object System.Text.UTF8Encoding($false)).GetBytes($text))
}

# 追加若干原始行（可用来塞坏行 / 缺字段的行）；默认补末尾换行
function Add-AuditRawLines {
    param([Parameter(Mandatory)][string]$AttachDir, [Parameter(Mandatory)][string[]]$Lines)
    $p = Get-AuditLogPath $AttachDir
    $text = ($Lines -join "`r`n") + "`r`n"
    $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($text)
    $fs = [System.IO.File]::Open($p, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write)
    try { $fs.Write($bytes, 0, $bytes.Length) } finally { $fs.Close() }
}

# 读原始行（去掉行尾 CR/LF；末尾换行之后的空串不算一行；文件中间的空行保留）
function Get-AuditRawLines([string]$AttachDir) {
    $p = Get-AuditLogPath $AttachDir
    if (-not (Test-Path -LiteralPath $p)) { return @() }
    $text = [System.IO.File]::ReadAllText($p, (New-Object System.Text.UTF8Encoding($false)))
    $lines = @($text -split "\r\n|\n|\r")
    while ($lines.Count -gt 0 -and $lines[$lines.Count - 1] -eq '' -and $text -match '(\r\n|\n|\r)$') { $lines = @($lines[0..($lines.Count - 2)]) }
    return $lines
}

# 逐行解析为对象（坏行跳过，与双方读取口径一致）；-IncludeBad 时返回 @{ records; bad }，否则直接返回记录数组
function Read-AuditLog {
    param([string]$AttachDir, [switch]$IncludeBad)
    $recs = New-Object System.Collections.ArrayList
    $bad = New-Object System.Collections.ArrayList
    foreach ($l in (Get-AuditRawLines $AttachDir)) {
        $t = $l.Trim()
        if (-not $t) { continue }
        try { $o = $t | ConvertFrom-Json; if ($o -is [array]) { [void]$bad.Add($l); continue }; [void]$recs.Add($o) }
        catch { [void]$bad.Add($l) }
    }
    if ($IncludeBad) { @{ records = $recs; bad = $bad } } else { $recs }
}

# 快照：按 arch（小写）分组，取该组最后一条（与规格第七节一致）
function Get-AuditSnapshot([string]$AttachDir) {
    $snap = @{}
    foreach ($r in (Read-AuditLog $AttachDir)) {
        $k = ([string]$r.arch).ToLower()
        if (-not $k) { continue }
        $snap[$k] = $r
    }
    $snap
}

function Get-AuditRecordsByArch([string]$AttachDir, [string]$Arch) {
    $k = $Arch.ToLower()
    @((Read-AuditLog $AttachDir) | Where-Object { ([string]$_.arch).ToLower() -eq $k })
}

# ---- 字节形态断言 ----
function Test-Utf8NoBom([string]$Path) {
    $b = [System.IO.File]::ReadAllBytes($Path)
    -not ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
}
function Test-EndsWithCRLF([string]$Path) {
    $b = [System.IO.File]::ReadAllBytes($Path)
    $b.Length -ge 2 -and $b[$b.Length - 2] -eq 13 -and $b[$b.Length - 1] -eq 10
}
function Test-OnlyCRLF([string]$Path) {
    # 每个 LF 前面必须是 CR（不出现裸 LF）
    $b = [System.IO.File]::ReadAllBytes($Path)
    for ($i = 0; $i -lt $b.Length; $i++) { if ($b[$i] -eq 10 -and ($i -eq 0 -or $b[$i - 1] -ne 13)) { return $false } }
    $true
}

# SHA-256 小写十六进制（.NET 直调，不依赖 Get-FileHash 模块）
function Get-Sha256Hex([string]$Path) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = [System.IO.File]::OpenRead($Path)
    try { ($sha.ComputeHash($fs) | ForEach-Object { $_.ToString('x2') }) -join '' } finally { $fs.Close(); $sha.Dispose() }
}
function Get-Sha256HexText([string]$Text) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { ($sha.ComputeHash((New-Object System.Text.UTF8Encoding($false)).GetBytes($Text)) | ForEach-Object { $_.ToString('x2') }) -join '' } finally { $sha.Dispose() }
}

# ISO 本地时间 yyyy-MM-ddTHH:mm:ss
function Get-IsoNow { Get-Date -Format 'yyyy-MM-ddTHH:mm:ss' }
function Test-Iso([string]$s) { $s -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$' }

# AttachLink 写出的 by：仅电脑用户名，或「姓名（电脑用户名）」（Re-Filing 的归档人姓名存在时）
function Test-AuditBy([string]$by) {
    $u = $env:USERNAME
    ($by -ceq $u) -or ($by -like "*（$u）")
}

# 17 个键齐全且顺序正确（ConvertFrom-Json 的 PSCustomObject 保留键顺序）；旧 15 字段行请用 -Legacy15 生成、
# 以 Test-AuditKeysLegacy 断言
function Test-AuditKeys($rec) {
    $want = 'at', 'tool', 'by', 'action', 'ver', 'created', 'updated', 'cell', 'display', 'arch', 'arch_text', 'src', 'old', 'new', 'note', 'attachment_id', 'job_id'
    $got = @($rec.PSObject.Properties.Name)
    if ($got.Count -ne $want.Count) { return $false }
    for ($i = 0; $i -lt $want.Count; $i++) { if ($got[$i] -ne $want[$i]) { return $false } }
    $true
}

# 旧 15 字段行的键序断言（legacy 兼容读取场景）
function Test-AuditKeysLegacy($rec) {
    $want = 'at', 'tool', 'by', 'action', 'ver', 'created', 'updated', 'cell', 'display', 'arch', 'arch_text', 'src', 'old', 'new', 'note'
    $got = @($rec.PSObject.Properties.Name)
    if ($got.Count -ne $want.Count) { return $false }
    for ($i = 0; $i -lt $want.Count; $i++) { if ($got[$i] -ne $want[$i]) { return $false } }
    $true
}
