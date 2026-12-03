# =====================================================================
# AttachLink 2.0 引用模型测试：插入去复制化 + 台账登记 + 断链修复回归
# （原 T2/T3 复制身份规则的断言随复制模型移出，将由归档侧（Re-Filing）
#   的归档实现重新覆盖；本套件保留：插入直指原文件 / 台账登记语义 /
#   # 拒绝 / 断链修复七场景与哈希去重 / 体检记录读取稳健性 / O-04 修复失败关闭）
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-identity.ps1
# 期望末行：RESULT: PASS（夹具自动清理；FAIL 保留现场）
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'testlib\AuditFixture.ps1')
$attach = [string]([char]0x9644 + [char]0x4EF6)   # 附件
$idxName = $attach + [string]([char]0x6E05) + [string]([char]0x5355)   # 附件清单
$base = Join-Path $env:TEMP 'opencode\identitytest'
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
if (-not (Test-Path $xlam)) { throw "未找到 $xlam，请先运行 build\build.ps1。" }

Add-Type -Namespace WI -Name U32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }
function Sha($p) { (Get-FileHash $p -Algorithm SHA256).Hash.ToLower() }
function SrcKey($p) { Sha $p }

# ---- 夹具 ----
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
$wbDir = "$base\proj";  $attDir = "$wbDir\$attach"
$ledger = "$attDir\_history\RFsource_ledger.json"
$srcA = "$base\srcA"; $srcB = "$base\srcB"; $srcC = "$base\srcC"; $srcD = "$base\srcD"
New-Item -ItemType Directory -Force -Path $wbDir, $srcA, $srcB, $srcC, $srcD | Out-Null
Set-Content "$srcA\new1.pdf" -Value 'N1-original'
Set-Content "$srcB\new1.pdf" -Value 'N1-original'          # 与 A 同内容（同 key）
Set-Content "$srcC\new1.pdf" -Value 'N1-DIFFERENT-content' # 异内容（异 key）
Set-Content "$srcD\new1.pdf" -Value 'N1-DIFFERENT-content' # 与 C 同内容

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$procId = 0
[void][WI.U32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
"Excel PID: $procId"
$null = $xl.Workbooks.Open($xlam)     # 第一时间装载 dist 副本（防常驻看门狗抢装）
$null = $xl.Run('AttachLink_Initialize')

# 超时兜底：15 分钟后脚本仍未结束（COM 卡死/意外模态）→ 按 PID 结束本实例
$sentinel = "$base\done.flag"
$killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
    "Start-Sleep -Seconds 900; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue }"

function Read-LedgerJ { Get-Content $ledger -Encoding UTF8 -Raw | ConvertFrom-Json }

# 体检行读取：相对路径 → F 列文本 + 字体色
function Get-IndexRows($wb) {
    $null = $xl.Run('AttachLink_BuildIndexCore', $wb)
    $sheet = $wb.Worksheets.Item($idxName)
    $out = @{}
    $row = 4
    while ($row -le 60) {
        $c3 = [string]$sheet.Cells.Item($row, 3).Value2
        if ($c3) {
            $out[$c3] = @{ F = [string]$sheet.Cells.Item($row, 6).Value2; Color = [int]$sheet.Cells.Item($row, 6).Font.Color }
        }
        $row++
    }
    $out
}

try {
    $wb1 = $xl.Workbooks.Add()
    $ws1 = $wb1.Worksheets.Item(1)
    $wb1.SaveAs("$wbDir\main.xlsx", 51)

    '--- 1) 插入新文件：链接直指原文件（绝对地址）+ 台账登记 + 零复制 ---'
    $s1 = [string]$xl.Run('AttachLink_InsertCore', "$srcA\new1.pdf", $ws1.Range('A1'))
    "    $s1"
    Check (-not (Test-Path "$attDir\new1.pdf"))                        '1: 无副本（不复制）'
    Check (Test-Path (Get-AuditLogPath $attDir))                       '1: 插入即写归档操作记录（契约 v1 §3 登记引用）'
    $recsI = @(Get-AuditRecordsByArch $attDir 'new1.pdf'); $recI = $recsI[$recsI.Count - 1]
    Check ($null -ne $recI -and $recI.action -ceq '登记引用' -and [int]$recI.ver -eq 1 -and `
           [string]$recI.job_id -ceq '' -and [string]$recI.new -ceq (SrcKey "$srcA\new1.pdf") -and `
           [string]$recI.attachment_id -match '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$') `
        '1: 登记引用事件（ver 1 / job_id 空 / new=源哈希 / attachment_id UUID）'
    $hl1 = $ws1.Cells.Item(1, 1).Hyperlinks.Item(1)
    Check ($hl1.Address -ieq "$srcA\new1.pdf")                          '1: 链接地址为原文件绝对路径'
    Check ($s1 -like '*已插入 1*' -and $s1 -like '*直指原文件*')          '1: 汇总明示直指原文件'
    $led1 = Read-LedgerJ
    $it1 = @($led1.items | Where-Object { $_.key -eq (SrcKey "$srcA\new1.pdf") })[0]
    $cell1 = @((@($led1.docs | Where-Object { $_.file -eq $wb1.Name })[0]).cells | Where-Object { $_.at -eq "$($wb1.Name)!Sheet1!A1" })[0]
    Check ($null -ne $it1 -and $it1.arch -eq 'new1.pdf' -and $it1.kind -eq 'file') '1: 台账条目（arch 预填源文件名）'
    Check ($it1.hash -eq (SrcKey "$srcA\new1.pdf") -and @($it1.refs).Count -eq 1) '1: 条目哈希与 refs 正确'
    Check ($null -ne $cell1 -and $cell1.arch -eq 'new1.pdf')            '1: 台账格子登记（arch 同步预填）'
    Check ([string]$it1.attachment_id -ceq [string]$recI.attachment_id -and [string]$cell1.attachment_id -ceq [string]$recI.attachment_id) '1: 台账 item/cell 保存 attachment_id 投影'

    '--- 2) 同名同内容（异目录）：同 key 共用条目，refs 追加 ---'
    $s2 = [string]$xl.Run('AttachLink_InsertCore', "$srcB\new1.pdf", $ws1.Range('A2'))
    $led2 = Read-LedgerJ
    $it2 = @($led2.items | Where-Object { $_.key -eq (SrcKey "$srcA\new1.pdf") })[0]
    Check (@($led2.items).Count -eq 1)                                 '2: 同内容不新建条目'
    Check (@($it2.refs).Count -eq 2 -and @($it2.refs) -contains "$($wb1.Name)!Sheet1!A2") '2: refs 追加 A2'
    Check ($ws1.Cells.Item(2, 1).Hyperlinks.Item(1).Address -ieq "$srcB\new1.pdf") '2: 链接指向自己的原文件（不共享地址）'

    '--- 3) 同名异内容：独立条目，无 (2) 副本 ---'
    $s3 = [string]$xl.Run('AttachLink_InsertCore', "$srcC\new1.pdf", $ws1.Range('A3'))
    $led3 = Read-LedgerJ
    $it3 = @($led3.items | Where-Object { $_.key -eq (SrcKey "$srcC\new1.pdf") })[0]
    Check (@($led3.items).Count -eq 2)                                 '3: 异内容 → 新条目'
    Check ($it3.arch -eq 'new1.pdf' -and $it3.kind -eq 'file')          '3: arch 同为预期副本名（归档时按去重校正）'
    Check (-not (Test-Path "$attDir\new1(2).pdf"))                     '3: 无 (2) 副本'
    Check ($ws1.Cells.Item(3, 1).Hyperlinks.Item(1).Address -ieq "$srcC\new1.pdf") '3: 链接指向异内容原文件'

    '--- 4) 与 3 同内容（异目录）：共用条目，refs 追加 ---'
    $s4 = [string]$xl.Run('AttachLink_InsertCore', "$srcD\new1.pdf", $ws1.Range('A4'))
    $led4 = Read-LedgerJ
    $it4 = @($led4.items | Where-Object { $_.key -eq (SrcKey "$srcC\new1.pdf") })[0]
    Check (@($led4.items).Count -eq 2)                                 '4: 同内容不新建条目'
    Check (@($it4.refs).Count -eq 2 -and @($it4.refs) -contains "$($wb1.Name)!Sheet1!A4") '4: refs 追加 A4'

    '--- 5) V7：文件名含 # → 插入拒绝、零写入 ---'
    Set-Content "$srcA\bad#name.pdf" -Value 'HASH-content'
    $s5 = [string]$xl.Run('AttachLink_InsertCore', "$srcA\bad#name.pdf", $ws1.Range('A9'))
    "    $($s5 -split "`n" | Select-Object -First 1)"
    Check ($s5 -like '失败：以下文件名含有 #*' -and $s5 -like '*bad#name.pdf*') '5: 拒绝并列出清单'
    Check ([int]$ws1.Cells.Item(9, 1).Hyperlinks.Count -eq 0)           '5: 链接未插入'
    Check ((Read-LedgerJ).items.Count -eq 2)                           '5: 台账无新增（拒绝在登记之前）'

    # ================= 断链修复（proj2，夹具手工构建自包含态） =================
    $wbDir2 = "$base\proj2"; $attDir2 = "$wbDir2\$attach"
    $repDir = "$base\repair"
    New-Item -ItemType Directory -Force -Path $attDir2, $repDir, "$base\foldersrc\foldC", "$base\foldersrc\foldA" | Out-Null
    $wb2 = $xl.Workbooks.Add()
    $ws2 = $wb2.Worksheets.Item(1)
    $wb2.SaveAs("$wbDir2\main2.xlsx", 51)

    foreach ($n in 'ra', 'rb', 'rc', 'rd', 'dup', 'rf') { Set-Content "$srcA\$n.pdf" -Value "$n-original-content" }
    Set-Content "$srcA\re.pdf" -Value 're-original-content'
    # 手工放置自包含态：附件夹副本 + 链接（引用模型下 1.x 自包含归档件的等价物）
    foreach ($n in 'ra', 'rb', 'rc', 'rd', 'dup', 'rf', 're') { Copy-Item "$srcA\$n.pdf" "$attDir2\$n.pdf" }
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(1, 1), ($attach + '\ra.pdf'), '', 'RA')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(2, 1), ($attach + '\rb.pdf'), '', 'RB')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(3, 1), ($attach + '\rc.pdf'), '', 'RC')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(4, 1), ($attach + '\rd.pdf'), '', 'RD')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(5, 1), ($attach + '\re.pdf'), '', 'RE')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(6, 1), ($attach + '\rf.pdf'), '', 'RF')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(7, 1), ($attach + '\dup.pdf'), '', 'DUP')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(8, 1), ($attach + '\dup.pdf'), '', 'DUP2')
    # 文件夹：foldC（将一致）、foldA（将不符）手工放置；foldB 无登记
    New-Item -ItemType Directory -Force -Path "$attDir2\foldC", "$attDir2\foldA" | Out-Null
    Set-Content "$base\foldersrc\foldC\c1.pdf" -Value 'FC-content'
    Set-Content "$base\foldersrc\foldA\f1.pdf" -Value 'FA-orig'
    Copy-Item "$base\foldersrc\foldC\c1.pdf" "$attDir2\foldC\c1.pdf"
    Copy-Item "$base\foldersrc\foldA\f1.pdf" "$attDir2\foldA\f1.pdf"
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(9, 1), ($attach + '\foldC'), '', 'FC')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(10, 1), ($attach + '\foldA'), '', 'FA')
    $null = $ws2.Hyperlinks.Add($ws2.Cells.Item(11, 1), ($attach + '\foldB'), '', 'FB')
    $null = $xl.Run('AttachLink_BuildIndexCore', $wb2)                  # 全量登记（生产同路径）
    $ws2.Cells.Item(1, 1).Hyperlinks.Item(1).TextToDisplay = 'RA-显示名'
    $dispBefore = $ws2.Cells.Item(1, 1).Hyperlinks.Item(1).TextToDisplay

    # 修复源目录：同名同内容 ra/dup；rb 同名异内容 + 同内容异名候选；rc 只有同名异内容；
    # rd 两个同内容异名候选；re 无登记按名；foldC 一致 / foldA 不符 / foldB 无登记
    Set-Content "$repDir\ra.pdf" -Value 'ra-original-content'
    Set-Content "$repDir\rb.pdf" -Value 'RB-DIFFERENT'
    Set-Content "$repDir\renamed-rb.pdf" -Value 'rb-original-content'
    Set-Content "$repDir\rc.pdf" -Value 'RC-DIFFERENT'
    Set-Content "$repDir\x1.pdf" -Value 'rd-original-content'
    Set-Content "$repDir\x2.pdf" -Value 'rd-original-content'
    Set-Content "$repDir\re.pdf" -Value 're-original-content'
    Set-Content "$repDir\dup.pdf" -Value 'dup-original-content'
    New-Item -ItemType Directory -Force -Path "$repDir\foldC", "$repDir\foldA", "$repDir\foldB" | Out-Null
    Set-Content "$repDir\foldC\c1.pdf" -Value 'FC-content'
    Set-Content "$repDir\foldA\f1.pdf" -Value 'FA-TAMPERED'
    Set-Content "$repDir\foldB\f2.pdf" -Value 'FB-content'

    # 制造断链：移走附件（保持登记）
    foreach ($n in 'ra', 'rb', 'rc', 'rd', 're', 'dup') { Remove-Item "$attDir2\$n.pdf" -Force }
    Remove-Item "$attDir2\foldA", "$attDir2\foldB", "$attDir2\foldC" -Recurse -Force -ErrorAction SilentlyContinue

    '--- 6) 断链修复七场景（读侧逻辑未变，回归保留） ---'
    $s6 = [string]$xl.Run('AttachLink_RepairCore', $wb2, $repDir)
    ($s6 -split "`n") | ForEach-Object { "    $_" }
    Check ((Test-Path "$attDir2\ra.pdf") -and ((Sha "$attDir2\ra.pdf") -eq (Sha "$srcA\ra.pdf"))) '6a: ra.pdf 已落回'
    Check ($ws2.Cells.Item(1, 1).Hyperlinks.Item(1).Address -eq "$attach\ra.pdf") '6a: 链接地址不变'
    Check ($s6 -like '*内容一致（同名）*')                              '6a: 汇总含「内容一致（同名）」'
    Check ((Test-Path "$attDir2\rb.pdf") -and ((Sha "$attDir2\rb.pdf") -eq (Sha "$srcA\rb.pdf"))) '6b: rb.pdf 以原名落回（内容=原件）'
    Check ($ws2.Cells.Item(2, 1).Hyperlinks.Item(1).Address -eq "$attach\rb.pdf") '6b: 链接地址不变'
    Check ($s6 -like '*按内容找回*' -and $s6 -like '*rb.pdf*renamed-rb.pdf*') '6b: 汇总注明源文件名'
    Check (-not (Test-Path "$attDir2\rc.pdf"))                          '6c: rc.pdf 未复制'
    Check ($ws2.Cells.Item(3, 1).Hyperlinks.Item(1).Address -eq "$attach\rc.pdf") '6c: 链接保持断链（地址未动）'
    Check ($s6 -like '*同名但内容不同*')                                '6c: 汇总含「同名但内容不同」'
    Check (-not (Test-Path "$attDir2\rd.pdf"))                          '6d: rd.pdf 未复制'
    Check ($s6 -like '*候选不唯一*' -and $s6 -like '*x1.pdf*' -and $s6 -like '*x2.pdf*') '6d: 汇总列出候选'
    Check (Test-Path "$attDir2\re.pdf")                                 '6e: re.pdf 已落回'
    Check ($ws2.Cells.Item(5, 1).Hyperlinks.Item(1).Address -eq "$attach\re.pdf") '6e: 链接已重连'
    Check ($s6 -like '*未校验*')                                        '6e: 汇总标注未校验'
    $snapR = Get-AuditSnapshot $attDir2
    Check ($snapR.ContainsKey('re.pdf') -and [int]$snapR['re.pdf'].ver -eq 1 -and [string]$snapR['re.pdf'].new -match '^[0-9a-f]{64}$') '6e: 记录登记 v1（建立身份）'
    Check ($ws2.Cells.Item(6, 1).Hyperlinks.Item(1).Address -eq "$attach\rf.pdf") '6f: 链接已改指本附件夹'
    Check ($s6 -like '*仅改指*')                                        '6f: 汇总含「仅改指」'
    Check (Test-Path "$attDir2\foldC\c1.pdf")                           '6g: foldC 内容一致已合并'
    Check (-not (Test-Path "$attDir2\foldA"))                           '6g: foldA 与记录不符未合并'
    Check (Test-Path "$attDir2\foldB\f2.pdf")                           '6g: foldB 无登记按名重连'
    Check ($s6 -like '*不符未合并 1*')                                  '6g: 汇总计数（不符 1）'
    $snapR2 = Get-AuditSnapshot $attDir2
    Check ($snapR2.ContainsKey('foldb\f2.pdf'))                            '6g: foldB 文件已登记（foldb\f2.pdf）'
    Check ([string]$snapR2['foldb\f2.pdf'].note -eq '（AttachLink 断链修复登记）') '6g: foldB 登记备注（AttachLink 断链修复登记）'

    '--- 7) 显示名在重连前后不变 ---'
    Check ($ws2.Cells.Item(1, 1).Hyperlinks.Item(1).TextToDisplay -eq $dispBefore) '7: 显示名不变'
    $wb2.Close($true)

    '--- 8) 底稿引用（引用模型）：链接直指原目标底稿 + 台账 arch 预填 ---'
    $wbDir3 = "$base\proj3"; $attDir3 = "$wbDir3\$attach"
    New-Item -ItemType Directory -Force -Path "$wbDir3", "$base\srcwb" | Out-Null
    $rwb = $xl.Workbooks.Add()
    $rwb.SaveAs("$base\srcwb\ref.xlsx", 51)
    $rwb.Close($false)
    $wb3 = $xl.Workbooks.Add()
    $ws3 = $wb3.Worksheets.Item(1)
    $wb3.SaveAs("$wbDir3\main3.xlsx", 51)
    $s8 = [string]$xl.Run('AttachLink_InsertCrossRefCore', "$base\srcwb\ref.xlsx", 'Sheet1', $ws3.Range('H1'))
    ($s8 -split "`n") | ForEach-Object { "    $_" }
    $hl8 = $ws3.Cells.Item(1, 8).Hyperlinks.Item(1)
    Check ($hl8.Address -ieq "$base\srcwb\ref.xlsx")                    '8: 链接指向原目标底稿（绝对地址）'
    Check ($hl8.SubAddress -eq "'Sheet1'!A1")                           '8: SubAddress 正确'
    Check (-not (Test-Path "$attDir3\ref.xlsx"))                        '8: 无副本复制'
    $led8 = Get-Content "$attDir3\_history\RFsource_ledger.json" -Encoding UTF8 -Raw | ConvertFrom-Json
    $it8 = @($led8.items | Where-Object { $_.key -eq (SrcKey "$base\srcwb\ref.xlsx") })[0]
    Check ($null -ne $it8 -and $it8.arch -eq 'ref.xlsx')                '8: 台账条目 arch 预填目标底稿名'
    $recs8 = @(Get-AuditRecordsByArch $attDir3 'ref.xlsx')
    Check ($recs8.Count -eq 1 -and $recs8[0].action -ceq '登记引用' -and [string]$it8.attachment_id -ceq [string]$recs8[0].attachment_id) '8: 底稿引用也写登记引用并投影 attachment_id'
    Check ($s8 -like '*未复制任何文件*')                                '8: 汇总明示未复制'
    $wb3.Close($true)

    '--- 9) 哈希去重：同一文件被多条断链命中只真实计算一次 ---'
    $wbDir4 = "$base\proj4"; $attDir4 = "$wbDir4\$attach"; $repDir4 = "$base\repair4"
    New-Item -ItemType Directory -Force -Path $attDir4, $repDir4 | Out-Null
    Set-Content "$srcA\dup2.pdf" -Value 'dup2-content'
    $wb4 = $xl.Workbooks.Add()
    $ws4 = $wb4.Worksheets.Item(1)
    $wb4.SaveAs("$wbDir4\main4.xlsx", 51)
    Copy-Item "$srcA\dup2.pdf" "$attDir4\dup2.pdf"
    $null = $ws4.Hyperlinks.Add($ws4.Cells.Item(1, 1), ($attach + '\dup2.pdf'), '', 'D1')
    $null = $ws4.Hyperlinks.Add($ws4.Cells.Item(2, 1), ($attach + '\dup2.pdf'), '', 'D2')
    $null = $xl.Run('AttachLink_BuildIndexCore', $wb4)                  # 登记
    Remove-Item "$attDir4\dup2.pdf" -Force
    Set-Content "$repDir4\dup2.pdf" -Value 'dup2-content'
    $null = $xl.Run('AttachLink_ResetHashCount')
    $s9 = [string]$xl.Run('AttachLink_RepairCore', $wb4, $repDir4)
    ($s9 -split "`n") | ForEach-Object { "    $_" }
    $hashCnt = [int]$xl.Run('AttachLink_GetHashCount')
    Check ($hashCnt -eq 1)                                              "9: 同一文件只真实计算一次（实际 $hashCnt）"
    Check ((Test-Path "$attDir4\dup2.pdf") -and ($ws4.Cells.Item(2, 1).Hyperlinks.Item(1).Address -eq "$attach\dup2.pdf")) '9: 两条断链均已重连'
    $wb4.Close($true)

    '--- 10) O-04：归档操作记录不可读 = 修复失败关闭（插入仍成功，但登记引用不持久化并如实提示） ---'
    $wbDir5 = "$base\proj5"; $attDir5 = "$wbDir5\$attach"; $auditLog5 = Get-AuditLogPath $attDir5
    New-Item -ItemType Directory -Force -Path $attDir5 | Out-Null
    Set-Content "$srcA\m1.pdf" -Value 'M1-content'
    Copy-Item "$srcA\m1.pdf" "$attDir5\m1.pdf"
    $wb5 = $xl.Workbooks.Add()
    $ws5 = $wb5.Worksheets.Item(1)
    $wb5.SaveAs("$wbDir5\main5.xlsx", 51)
    $null = $ws5.Hyperlinks.Add($ws5.Cells.Item(1, 1), ($attach + '\m1.pdf'), '', 'M1')
    # 预置一条正常登记（m1 归集 v1），再独占锁定 → 整个文件不可读（C7 唯一的「损坏」语义）
    Write-AuditLog -AttachDir $attDir5 -Lines @((New-AuditEvent -Arch 'm1.pdf' -New (Get-Sha256Hex "$attDir5\m1.pdf") -Cell "$($wb5.Name)!Sheet1!A1" -Display 'M1'))
    $snap10 = [IO.File]::ReadAllBytes($auditLog5)
    $lock10 = [IO.File]::Open($auditLog5, 'Open', 'Read', 'None')
    try {
        $s10 = [string]$xl.Run('AttachLink_RepairCore', $wb5, $srcA)
        "    $($s10 -split "`n" | Select-Object -First 1)"
        Check ($s10 -like '失败：归档操作记录无法读取*')                     '10: 修复被失败关闭'
    } finally { $lock10.Close() }
    Check ([Convert]::ToBase64String([IO.File]::ReadAllBytes($auditLog5)) -eq [Convert]::ToBase64String($snap10)) '10: 不可读记录未被覆盖'
    # 对照①：坏行（无法解析的 JSON）只跳过、不失败关闭
    Add-AuditRawLines -AttachDir $attDir5 -Lines @('{ this is not json')
    $s10c = [string]$xl.Run('AttachLink_RepairCore', $wb5, $srcA)
    Check ($s10c -notlike '失败：归档操作记录无法读取*')                    '10c: 坏行跳过、不失败关闭'
    # 对照②：记录不可读不阻断插入（引用模型），但登记引用无法持久化、汇总如实提示（契约 v1 §3）
    $lock10b = [IO.File]::Open($auditLog5, 'Open', 'Read', 'None')
    try {
        $s10b = [string]$xl.Run('AttachLink_InsertCore', "$srcA\m1.pdf", $ws5.Range('A2'))
    } finally { $lock10b.Close() }
    Check ($s10b -like '已插入 1*' -and $s10b -like '*未持久化*')          '10b: 插入不受记录不可读影响，但如实提示登记引用未持久化'
    $wb5.Close($true)

    '--- 11) O-02：子目录断链不回退借根目录同名键（防张冠李戴；读侧逻辑未变） ---'
    $wbDir7 = "$base\proj7"; $attDir7 = "$wbDir7\$attach"; $repDir11 = "$base\repair16"
    New-Item -ItemType Directory -Force -Path "$attDir7\sub", $repDir11 | Out-Null
    Set-Content "$attDir7\a.pdf" -Value 'ROOT-content'
    Set-Content "$attDir7\sub\a.pdf" -Value 'SUB-original-content'
    $wb7 = $xl.Workbooks.Add()
    $ws7 = $wb7.Worksheets.Item(1)
    $null = $ws7.Hyperlinks.Add($ws7.Cells.Item(1, 1), ($attach + '\a.pdf'), '', 'ROOT')
    $null = $ws7.Hyperlinks.Add($ws7.Cells.Item(2, 1), ($attach + '\sub\a.pdf'), '', 'SUB')
    $wb7.SaveAs("$wbDir7\main7.xlsx", 51)
    # 只登记 root 键（sub 键不登记：等价于旧场景「登记后删 sub 键」的终态——修复不得借 root 键张冠李戴）
    Write-AuditLog -AttachDir $attDir7 -Lines @(
        (New-AuditEvent -Arch 'a.pdf' -New (Get-Sha256Hex "$attDir7\a.pdf") -Cell "$($wb7.Name)!Sheet1!A1" -Display 'ROOT')
    )
    Remove-Item "$attDir7\sub\a.pdf" -Force                                  # 子目录断链
    Set-Content "$repDir11\a.pdf" -Value 'ROOT-content'                      # 修复源只有「根目录内容」同名文件
    $s11 = [string]$xl.Run('AttachLink_RepairCore', $wb7, $repDir11)
    ($s11 -split "`n") | ForEach-Object { "    $_" }
    Check (-not (Test-Path "$attDir7\sub\a.pdf"))                            '11: 子目录未被张冠李戴落回'
    Check ($ws7.Cells.Item(2, 1).Hyperlinks.Item(1).Address -eq "$attach\sub\a.pdf") '11: 链接保持断链（地址未动）'
    Check ($s11 -like '*同名但内容不同*')                                     '11: 如实归类「同名但内容不同」'
    $wb7.Close($true)

    '--- 12) V7：文件夹名含 # → 文件夹引用拒绝（引用模型：文件夹名即地址） ---'
    $wbDir8 = "$base\proj8"; $attDir8 = "$wbDir8\$attach"
    New-Item -ItemType Directory -Force -Path $attDir8, "$base\srcHash", "$base\foldHash", "$base\srcwbHash" | Out-Null
    Set-Content "$base\srcHash\bad#name.pdf" -Value 'HASH-content'
    Set-Content "$base\srcwbHash\re#f.xlsx" -Value 'dummy-wb'
    $wb8 = $xl.Workbooks.Add()
    $ws8 = $wb8.Worksheets.Item(1)
    $wb8.SaveAs("$wbDir8\main8.xlsx", 51)
    # 12a 单文件插入
    $s12a = [string]$xl.Run('AttachLink_InsertCore', "$base\srcHash\bad#name.pdf", $ws8.Range('A1'))
    "    $($s12a -split "`n" | Select-Object -First 1)"
    Check ($s12a -like '失败：以下文件名含有 #*' -and $s12a -like '*bad#name.pdf*') '12a: 单文件插入拒绝并列出清单'
    Check ([int]$ws8.Cells.Item(1, 1).Hyperlinks.Count -eq 0)                 '12a: 链接未插入'
    # 12b 文件夹引用（文件夹自身名含 # → 拒绝；夹内文件名不再检查）
    New-Item -ItemType Directory -Force -Path "$base\foldHash" | Out-Null
    Set-Content "$base\foldHash\ok.pdf" -Value 'OK-content'
    $foldBad = "$base\foldHash 父\bad#fold"
    New-Item -ItemType Directory -Force -Path $foldBad | Out-Null
    Set-Content "$foldBad\ok.pdf" -Value 'OK-content'
    $s12b = [string]$xl.Run('AttachLink_InsertFolderCore', $foldBad)
    "    $($s12b -split "`n" | Select-Object -First 1)"
    Check ($s12b -like '失败：*含有 #*' -and $s12b -like '*bad#fold*')        '12b: 文件夹引用按文件夹名拒绝'
    # 12c 底稿引用（目标底稿文件名含 #）
    $s12c = [string]$xl.Run('AttachLink_InsertCrossRefCore', "$base\srcwbHash\re#f.xlsx", 'Sheet1', $ws8.Range('A2'))
    "    $($s12c -split "`n" | Select-Object -First 1)"
    Check ($s12c -like '失败：以下文件名含有 #*' -and $s12c -like '*re#f.xlsx*') '12c: 底稿引用拒绝并列出文件名'
    $wb8.Close($true)
}
finally {
    New-Item -ItemType File -Force -Path $sentinel | Out-Null
    try { Stop-Process -Id $killer.Id -Force -ErrorAction SilentlyContinue } catch {}
    try { foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }; $xl.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
    Start-Sleep 2
}

if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS（夹具已清理）' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）' }
