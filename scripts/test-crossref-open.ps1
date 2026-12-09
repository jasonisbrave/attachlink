# =====================================================================
# AttachLink 底稿引用：取得 / 关闭目标底稿（2026-12-09 评审会回归）
# ---------------------------------------------------------------------
# 缺陷（真机实测）：插入底稿引用时无条件 Workbooks.Open(目标, ReadOnly:=True)
#   再无条件 Close SaveChanges:=False——目标底稿若已由用户打开（带未保存修改），
#   Open 返回的是已打开的那一本，Close 会把用户的修改连同工作簿一起丢掉。
# 修复：先判定状态（AttachLink_TargetOpenState），只关本功能打开的只读副本
#   （AttachLink_CloseTarget）；用户自己开着的不 Open、不 Close。
#   别名写法（8.3 短名 / 映射盘 / subst / 符号链接）下 Excel 的 Open 也会直接交回
#   已打开的那一本（实测：工作簿数不变、同一对象、并被激活），路径比对认不出，
#   所以「是不是自己打开的」改由打开前的对象快照判定（AttachLink_SnapshotWorkbooks
#   / AttachLink_WasOpenBefore）。
# 用例（隐藏实例，打开 ..\dist\AttachLink.xlam）：
#   C1 目标以读写方式打开且带未保存的值 → same；钩子 opened=0；不关、修改还在
#   C2 目标没开 → 只读打开（ReadOnly=True、opened=1）；关闭后不在；应用状态前后相同
#   C3 路径不存在 → Nothing、opened=0；应用状态还原
#   C4 另一目录下的同名 B.xlsx 已打开 → conflict；不 Open、note 含「同名工作簿」；
#      原来那本还开着（没有被第二份替换）
#   C5 同一个文件换了个名字（NTFS 硬链接）已打开时，路径比对认不出：实测 Excel 把它当另一本
#      以只读方式打开、用完关掉；用户开着的那本与未保存的值不受影响
#   C6 别名写法（8.3 短名 / 正斜杠，先探针实测哪一种能把已打开的那一本交回）→
#      opened=0、不关、Save 状态与标记不变
#   C7 真实流程（普通路径）：AttachLink_TestCrossRefFlow → 链接落在宿主底稿，活动工作簿回宿主
#   C8 真实流程（别名）：同上，目标底稿（用户开着、带未保存修改）不受影响
#   C9 引用自身（别名）：拦下并提示「不能引用当前底稿自身」，宿主不被关闭
#   C10 跳过别名识别（强制走到 Open）：Open 交回用户那一本也不接管、不关闭
#   C11 快照不可信：不打开、不关闭任何工作簿，提示「无法确认」
#   C12 快照静默漏一本（条数闸门）：同上
#   C13 钩子复位后的普通路径回归：仍以只读方式打开临时副本并关掉
#   C14 目标与当前底稿同名（另一目录的同名文件）：拦下、给专门文案、不打开任何文件
#   C15 模拟无法识别的路径别名（置 testSkipAlias 跳过别名识别，强制走这条）：选到的是当前底稿
#       自己时提示「当前底稿自己」、不给改名建议；真实的映射盘 / UNC 路径写法由人工真机验证，本套不覆盖
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-crossref-open.ps1
# 期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败，2 = 关键用例因环境被跳过（不算通过）
# 红线：只结束自己拉起的实例；夹具放在 %TEMP%\opencode\crossrefopen_<随机串>（每次运行一个
#   新目录，两条产品线并行跑也不会互删夹具），结束后清理；
#   不触碰已安装加载项；不开可见窗口（实例隐藏）。
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$repo = Split-Path -Parent $PSScriptRoot
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$work = Join-Path $env:TEMP ('opencode\crossrefopen_' + [guid]::NewGuid().ToString('N'))
$utf8 = New-Object System.Text.UTF8Encoding($false)

$script:ok = $true
$script:pass = 0
$script:skip = 0
$script:criticalSkip = 0
function Check([bool]$cond, [string]$label) {
    if ($cond) { $script:pass++; Write-Output ('pass: ' + $label) }
    else { $script:ok = $false; Write-Output ('FAIL: ' + $label) }
}
function Skip([string]$label) {
    $script:skip++
    Write-Output ('skip: ' + $label)
}
function SkipCritical([string]$label) {
    $script:skip++
    $script:criticalSkip++
    Write-Output ('skip: ' + $label)
}
function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}
function Get-AppState($app) {
    $sec = ''
    try { $sec = [string]$app.AutomationSecurity } catch { $sec = 'n/a' }
    return ([string]$app.EnableEvents) + '|' + ([string]$app.DisplayAlerts) + '|' + ([string]$app.ScreenUpdating) + '|' + $sec
}
function Find-Wb($app, [string]$fullName) {
    $r = $null
    try { foreach ($w in @($app.Workbooks)) { if ([string]$w.FullName -ieq $fullName) { $r = $w; break } } } catch { $r = $null }
    return $r
}
Add-Type -Namespace WP -Name U32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
function Get-XlPid($app) {
    $procId = 0
    try { [void][WP.U32]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$procId) } catch { $procId = 0 }
    return $procId
}

if (-not (Test-Path -LiteralPath $xlam)) {
    Write-Output ('FAIL: 找不到 ' + $xlam + '（先跑 build\build.ps1）')
    Write-Output 'RESULT: FAIL'
    exit 1
}
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -ItemType Directory -Force -Path (Join-Path $work 'a'), (Join-Path $work 'b') | Out-Null

$mk = $null; $xl = $null
try {
    # ---- 夹具（另起一个隐藏实例建文件，建完就退出，避免占用） ----
    $mk = New-Object -ComObject Excel.Application
    $mk.Visible = $false
    $mk.DisplayAlerts = $false
    try {
        $w = $mk.Workbooks.Add()
        $w.Sheets.Item(1).Range('A1').Value2 = '目标底稿'
        $w.SaveAs((Join-Path $work 'a\B.xlsx'), 51)
        $w.Close($false)
        $w = $mk.Workbooks.Add()
        $w.Sheets.Item(1).Range('A1').Value2 = '另一目录同名'
        $w.SaveAs((Join-Path $work 'b\B.xlsx'), 51)
        $w.Close($false)
        $w = $mk.Workbooks.Add()
        $w.Sheets.Item(1).Range('A1').Value2 = '独立文件'
        $w.SaveAs((Join-Path $work 'C.xlsx'), 51)
        $w.Close($false)
        # C14：与宿主同名、但路径不同的一份（宿主 a\R.xlsx 打开时选它 → 同名冲突）
        $w = $mk.Workbooks.Add()
        $w.Sheets.Item(1).Range('A1').Value2 = '宿主同名'
        $w.SaveAs((Join-Path $work 'a\R.xlsx'), 51)
        $w.Close($false)
        $w = $mk.Workbooks.Add()
        $w.Sheets.Item(1).Range('A1').Value2 = '另一目录同名R'
        # 让 b\R.xlsx 与 a\R.xlsx 的大小必然不同：C15 的身份比对按「字节数 + 修改时间」认同一份文件，
        # 两份夹具若恰好大小与时间都相同就会被误判成同一份（C14 里另有断言钉住这一点）
        $w.Sheets.Item(1).Range('A2').Value2 = ('填充 ' * 200)
        $w.SaveAs((Join-Path $work 'b\R.xlsx'), 51)
        $w.Close($false)
        # C15：宿主自己（换个别名写法被选中时，要按「当前底稿自己」拦下）
        $w = $mk.Workbooks.Add()
        $w.Sheets.Item(1).Range('A1').Value2 = 'C15 宿主'
        $w.SaveAs((Join-Path $work 'a\S.xlsx'), 51)
        $w.Close($false)
    } finally {
        $mk.Quit()
        Release-Com $mk
        $mk = $null
    }
    Start-Sleep -Milliseconds 800

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $q = "'" + [IO.Path]::GetFileName($xlam) + "'!"
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run($q + 'AttachLink_Initialize')

    $aPath = Join-Path $work 'a\B.xlsx'
    $bPath = Join-Path $work 'b\B.xlsx'
    $cPath = Join-Path $work 'C.xlsx'
    # 别名写法：同一个文件的另一种路径写法（8.3 短名 / 正斜杠）下，Excel 的
    # Workbooks.Open 会把用户已经打开的那一本直接交回（不新开、不变只读）。
    # 注意 8.3 短名并非在所有卷/格式上都交回（本机实测 .xlsx 短名让 Open 返回 Nothing），
    # 所以 C6 里先实测「直接 Open 是否交回已打开的那一本」，选不到就明确 skip，不悄悄算通过。
    $fso = New-Object -ComObject Scripting.FileSystemObject
    $aShort = ''
    try { $aShort = [string]$fso.GetFile($aPath).ShortPath } catch { $aShort = '' }
    $aliasMode = ''          # 'short' / 'slash' / '' = 本机没有可复现的别名写法
    $aAlias = ''

    '--- C1：目标已由用户打开（带未保存修改）→ same；不 Open、不关、修改还在 ---'
    $b = $xl.Workbooks.Open($aPath)
    $b.Sheets.Item(1).Range('A1').Value2 = '未保存的值'
    $cnt0 = $xl.Workbooks.Count
    Check (([string]$xl.Run($q + 'AttachLink_TargetOpenState', $aPath)) -eq 'same') 'C1 状态判定 same'
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $aPath, $true)
    Check ($r -match 'opened=0') ('C1 钩子 opened=0（' + $r + '）')
    Check ($xl.Workbooks.Count -eq $cnt0) 'C1 工作簿数不变'
    $b2 = Find-Wb $xl $aPath
    Check ($null -ne $b2) 'C1 目标底稿仍开着'
    if ($null -ne $b2) {
        Check (-not [bool]$b2.Saved) 'C1 仍是未保存状态'
        Check ([string]$b2.Sheets.Item(1).Range('A1').Value2 -eq '未保存的值') 'C1 未保存的值还在'
    }
    # 让出目标（后面 C4 需要「同名但没打开」的场景）
    try { $b2.Close($false) } catch {}
    Release-Com $b2
    Release-Com $b

    '--- C2：目标没开 → 只读打开、opened=1；关闭后不在；应用状态前后相同 ---'
    $st0 = Get-AppState $xl
    $cnt1 = $xl.Workbooks.Count
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $false)
    Check ($r -match 'opened=1') ('C2 钩子 opened=1（' + $r + '）')
    Check ($r -match 'nothing=0') 'C2 取到了工作簿'
    Check ($xl.Workbooks.Count -eq ($cnt1 + 1)) 'C2 工作簿数 +1'
    $c = Find-Wb $xl $cPath
    Check ($null -ne $c) 'C2 已打开'
    if ($null -ne $c) { Check ([bool]$c.ReadOnly) 'C2 以只读方式打开（ReadOnly=True）' }
    Check ((Get-AppState $xl) -eq $st0) 'C2 应用状态前后相同'
    if ($null -ne $c) { try { $c.Close($false) } catch {} }
    Release-Com $c
    $cnt2 = $xl.Workbooks.Count
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
    Check ($r -match 'opened=1') 'C2 钩子（doClose=True）opened=1'
    Check ($r -match ('count_after_close=' + [string]$cnt2)) ('C2 关闭后工作簿数回到 ' + [string]$cnt2 + '（' + $r + '）')
    Check ($null -eq (Find-Wb $xl $cPath)) 'C2 关闭后目标不在'

    '--- C3：路径不存在 → Nothing、opened=0；应用状态还原 ---'
    $st1 = Get-AppState $xl
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', (Join-Path $work 'no-such-file.xlsx'), $false)
    Check ($r -match 'nothing=1') ('C3 取不到（Nothing）（' + $r + '）')
    Check ($r -match 'opened=0') 'C3 opened=0'
    Check ((Get-AppState $xl) -eq $st1) 'C3 应用状态还原'

    '--- C4：另一目录下的同名 B.xlsx 已打开 → conflict；不 Open；原来那本还开着 ---'
    $other = $xl.Workbooks.Open($bPath)
    $cnt3 = $xl.Workbooks.Count
    Check (([string]$xl.Run($q + 'AttachLink_TargetOpenState', $aPath)) -eq 'conflict') 'C4 状态判定 conflict'
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $aPath, $true)
    Check ($r -match 'nothing=1') 'C4 不 Open（Nothing）'
    Check ($r -match '同名工作簿') ('C4 note 提示先关闭同名工作簿（' + $r + '）')
    Check ($xl.Workbooks.Count -eq $cnt3) 'C4 工作簿数不变'
    $other2 = Find-Wb $xl $bPath
    Check ($null -ne $other2) 'C4 原来那本（另一目录的同名文件）还开着'
    if ($null -ne $other2) {
        Check ([string]$other2.Sheets.Item(1).Range('A1').Value2 -eq '另一目录同名') 'C4 原来那本的内容没有被替换'
        try { $other2.Close($false) } catch {}
    }
    Release-Com $other2
    Release-Com $other

    '--- C5：同一个文件换了名字（硬链接）已打开时，路径比对认不出 → 不动用户那一本 ---'
    # NTFS 硬链接：另一个文件名指向同一个文件。实测 Excel 把它当成另一本以只读方式打开（工作簿数 +1），
    # 用完关掉的是这本只读副本；用户开着的 B.xlsx 与未保存的值不受影响。
    $b3 = $xl.Workbooks.Open($aPath)
    $b3.Sheets.Item(1).Range('A1').Value2 = '未保存的值'
    $link = Join-Path $work 'BL.xlsx'
    $hasLink = $true
    try { New-Item -ItemType HardLink -Path $link -Target $aPath -ErrorAction Stop | Out-Null } catch { $hasLink = $false }
    if ($hasLink) {
        $cnt4 = $xl.Workbooks.Count
        $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $link, $true)
        Check ($xl.Workbooks.Count -ge $cnt4) ('C5 调用后工作簿数不减（' + $r + '）')
        $b4 = Find-Wb $xl $aPath
        Check ($null -ne $b4) 'C5 用户开着的那本还开着'
        if ($null -ne $b4) {
            Check (-not [bool]$b4.Saved) 'C5 仍是未保存状态'
            Check ([string]$b4.Sheets.Item(1).Range('A1').Value2 -eq '未保存的值') 'C5 未保存的值还在'
        }
        Check ($xl.Workbooks.Count -eq $cnt4) 'C5 调用结束后没有留下只读副本'
        if ($null -ne $b4) { try { $b4.Close($false) } catch {} }
        Release-Com $b4
    } else {
        Check $false 'C5 夹具：建不了硬链接（文件系统不支持）'
    }
    Release-Com $b3

    # ---- 选一种本机真实可复现的别名写法（8.3 短名 / 正斜杠）----
    # 判据不依赖被测代码：用一本带未保存标记的探针工作簿，看 Workbooks.Open(别名)
    # 是否把「用户已经打开的那一本」交回来（工作簿数不变 且 仍能看到只在内存里的标记）。
    $pPath = Join-Path $work 'P.xlsx'
    $pWb = $xl.Workbooks.Add()
    $pWb.Sheets.Item(1).Range('A1').Value2 = '探针'
    $pWb.SaveAs($pPath, 51)
    $pWb.Sheets.Item(1).Range('A2').Value2 = '别名探针标记'
    $pShort = ''
    try { $pShort = [string]$fso.GetFile($pPath).ShortPath } catch { $pShort = '' }
    foreach ($cand in @($pShort, $pPath.Replace('\', '/'))) {
        if ([string]::IsNullOrEmpty($cand)) { continue }
        if ($cand -ieq $pPath) { continue }
        $cntP = $xl.Workbooks.Count
        $p2 = $null
        $handedBack = $false
        try {
            $p2 = $xl.Workbooks.Open($cand, 0, $true)
            if ($null -ne $p2) {
                $mkP = ''
                try { $mkP = [string]$p2.Sheets.Item(1).Range('A2').Value2 } catch { $mkP = '' }
                $handedBack = ($xl.Workbooks.Count -eq $cntP) -and ($mkP -eq '别名探针标记')
            }
        } catch { $handedBack = $false }
        if ($null -ne $p2) {
            if ($xl.Workbooks.Count -gt $cntP) { try { $p2.Close($false) } catch {} }
            Release-Com $p2
        }
        if ($handedBack) {
            $aliasMode = $(if ($cand -ieq $pShort) { 'short' } else { 'slash' })
            break
        }
    }
    try { $pWb.Close($false) } catch {}
    Release-Com $pWb
    # 用探针定下的「写法」构造 B.xlsx 的别名路径（探针文件只用来选写法，不当目标）
    if ($aliasMode -eq 'short') {
        $aAlias = $aShort
    } elseif ($aliasMode -eq 'slash') {
        $aAlias = $aPath.Replace('\', '/')
    }
    if (($aliasMode -ne '') -and (($aAlias.Length -eq 0) -or ($aAlias -ieq $aPath))) { $aliasMode = '' }
    if ($aliasMode -eq '') {
        SkipCritical '本机没有能把「已打开的那一本」交回的别名写法（8.3 短名与正斜杠均不交回），C6/C8/C9 别名用例无法实测'
    } else {
        '    C6–C9 的别名写法：' + $aliasMode + ' → ' + $aAlias
    }

    if ($aliasMode -eq '') {
        '--- C6/C8/C9：没有可复现的别名写法，跳过（见上方 skip 行）---'
    } else {
        '--- C6：别名路径 → Open 交回已打开的那一本；opened=0、不关、状态不变 ---'
        $b6 = $xl.Workbooks.Open($aPath)
        $b6.Sheets.Item(1).Range('A2').Value2 = '未保存标记6'
        $cnt6 = $xl.Workbooks.Count
        $st6 = Get-AppState $xl
        $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $aAlias, $true)
        Check ($r -match 'opened=0') ('C6 别名 opened=0（' + $r + '）')
        Check ($r -match 'nothing=0') 'C6 取到了工作簿'
        Check ($xl.Workbooks.Count -eq $cnt6) 'C6 工作簿数不变（没有另开一份）'
        $b6b = Find-Wb $xl $aPath
        Check ($null -ne $b6b) 'C6 用户开着的那本仍开着'
        if ($null -ne $b6b) {
            Check (-not [bool]$b6b.Saved) 'C6 仍是未保存状态'
            Check ([string]$b6b.Sheets.Item(1).Range('A2').Value2 -eq '未保存标记6') 'C6 未保存标记还在'
        }
        Check ((Get-AppState $xl) -eq $st6) 'C6 应用状态前后相同'
        # 保留给 C8（复用同一本，标记仍是「未保存」）
        Release-Com $b6b
        Release-Com $b6
        '    C8 将复用同一本（已打开、带未保存标记）'

        '--- C7：真实流程（普通路径）→ 链接落在宿主底稿 ---'
        $hWB = $xl.Workbooks.Add()
        $hPath = Join-Path $work 'H.xlsx'
        $hWB.SaveAs($hPath, 51)
        $hWB.Activate()
        $hCells7 = $hWB.Sheets.Item(1).Range('B5')
        try { $null = $hCells7.Select() } catch {}
        $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $cPath, 'Sheet1', $hCells7)
        '    C7 钩子返回：' + ($r -replace "`r`n", ' / ')
        Check ($r -notlike '失败*') 'C7 插入成功（返回不是失败）'
        $has7 = $false; $addr7 = ''; $sub7 = ''
        try {
            if ($hCells7.Hyperlinks.Count -gt 0) {
                $has7 = $true
                $addr7 = [string]$hCells7.Hyperlinks.Item(1).Address
                $sub7 = [string]$hCells7.Hyperlinks.Item(1).SubAddress
            }
        } catch {}
        Check $has7 'C7 宿主底稿 B5 上出现了链接（没有写到目标底稿自身）'
        Check ($addr7 -like '*C.xlsx*') ('C7 链接指向 C.xlsx 的副本（' + $addr7 + '）')
        Check ($sub7 -eq "'Sheet1'!A1") ('C7 SubAddress 为 ''Sheet1''!A1（' + $sub7 + '）')
        try {
            Check ([bool](([string]$xl.ActiveWorkbook.FullName) -ieq $hPath)) ('C7 调用后活动工作簿仍是宿主（' + [string]$xl.ActiveWorkbook.FullName + '）')
        } catch { Check $false 'C7 读取活动工作簿失败' }
        Check ($null -eq (Find-Wb $xl $cPath)) 'C7 临时副本已关（C.xlsx 不在打开列表）'
        Release-Com $hCells7
        # H 留给 C8 / C9；B（C6 开的）留给 C8

        '--- C8：真实流程（别名目标）→ 链接落在宿主底稿；目标（用户开着）不受影响 ---'
        $b8 = Find-Wb $xl $aPath
        if ($null -eq $b8) {
            Check $false 'C8 前置：用户开着的那本 B.xlsx 不在了'
        } else {
            $cnt8 = $xl.Workbooks.Count
            $st8 = Get-AppState $xl
            $hCells8 = $hWB.Sheets.Item(1).Range('B7')
            $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $aAlias, 'Sheet1', $hCells8)
            '    C8 钩子返回：' + ($r -replace "`r`n", ' / ')
            Check ($r -notlike '失败*') 'C8 插入成功（返回不是失败）'
            $has8 = $false; $addr8 = ''
            try {
                if ($hCells8.Hyperlinks.Count -gt 0) { $has8 = $true; $addr8 = [string]$hCells8.Hyperlinks.Item(1).Address }
            } catch {}
            Check $has8 'C8 链接落在宿主底稿（没有写到目标底稿 B）'
            Check ($addr8 -like '*B.xlsx*') ('C8 链接指向 B.xlsx 的副本（' + $addr8 + '）')
            # 目标底稿 B：没有新增链接、仍开着、仍是未保存、标记还在
            $hasB = $false
            try { foreach ($wsB in @($b8.Worksheets)) { if (@($wsB.Hyperlinks).Count -gt 0) { $hasB = $true } } } catch {}
            Check (-not $hasB) 'C8 目标底稿 B 里没有新增链接'
            $b8b = Find-Wb $xl $aPath
            Check ($null -ne $b8b) 'C8 目标底稿 B 仍开着'
            if ($null -ne $b8b) {
                Check (-not [bool]$b8b.Saved) 'C8 目标底稿 B 仍是未保存状态'
                Check ([string]$b8b.Sheets.Item(1).Range('A2').Value2 -eq '未保存标记6') 'C8 目标底稿 B 的未保存标记还在'
            }
            Check ($xl.Workbooks.Count -eq $cnt8) 'C8 工作簿数不变'
            Check ((Get-AppState $xl) -eq $st8) 'C8 应用状态前后相同'
            try {
                Check ([bool](([string]$xl.ActiveWorkbook.FullName) -ieq $hPath)) ('C8 活动工作簿回到宿主（' + [string]$xl.ActiveWorkbook.FullName + '）')
            } catch { Check $false 'C8 读取活动工作簿失败' }
            Release-Com $b8b
            Release-Com $b8
            Release-Com $hCells8
        }

        '--- C9：引用自身（别名）→ 拦下，宿主不被关闭 ---'
        $hAlias = ''
        try {
            $hWB.Save()
            If ($aliasMode -eq 'short') { $hAlias = [string]$fso.GetFile($hPath).ShortPath } Else { $hAlias = $hPath.Replace('\', '/') }
        } catch { $hAlias = '' }
        if (($hAlias.Length -eq 0) -or ($hAlias -ieq $hPath)) {
            SkipCritical 'H.xlsx 取不到别名写法，C9 无法用别名实测'
        } else {
            $hCells9 = $hWB.Sheets.Item(1).Range('D9')
            $cnt9 = $xl.Workbooks.Count
            $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $hAlias, 'Sheet1', $hCells9)
            '    C9 钩子返回：' + ($r -replace "`r`n", ' / ')
            Check ($r -match '不能引用当前底稿自身') ('C9 返回「不能引用当前底稿自身」（' + $r + '）')
            $has9 = $false
            try { if ($hCells9.Hyperlinks.Count -gt 0) { $has9 = $true } } catch {}
            Check (-not $has9) 'C9 宿主没有新增链接'
            Check ($null -ne (Find-Wb $xl $hPath)) 'C9 宿主仍开着（没有被关）'
            Check ($xl.Workbooks.Count -eq $cnt9) 'C9 工作簿数不变'
            Release-Com $hCells9
        }
        '--- C10：跳过别名识别 → 真的走 Workbooks.Open → 按对象身份兜底（不接管） ---'
        $b10 = Find-Wb $xl $aPath
        if ($null -eq $b10) {
            Check $false 'C10 前置：用户开着的那本 B.xlsx 不在了'
        } else {
            $cnt10 = $xl.Workbooks.Count
            $null = $xl.Run($q + 'AttachLink_TestSetSkipAlias', $true)
            try {
                # 取得路径：别名没被认出 → Open 交回用户那一本 → 对象身份兜底必须判成「不是我们的」
                $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $aAlias, $true)
                '    C10 钩子返回：' + $r
                Check ($r -match 'opened=0') ('C10 跳过别名识别后仍不接管（' + $r + '）')
                Check ($r -match 'nothing=0') 'C10 取到了工作簿'
                Check ($r -match ('count_after_close=' + [string]$cnt10)) ('C10 关闭动作没有动用户的工作簿（' + $r + '）')
                Check ($xl.Workbooks.Count -eq $cnt10) 'C10 工作簿数不变'
                $b10b = Find-Wb $xl $aPath
                Check ($null -ne $b10b) 'C10 用户开着的那本仍开着'
                if ($null -ne $b10b) {
                    Check (-not [bool]$b10b.Saved) 'C10 仍是未保存状态'
                    Check ([string]$b10b.Sheets.Item(1).Range('A2').Value2 -eq '未保存标记6') 'C10 未保存标记还在'
                }
                # 整条流程同样不能把 B 关掉
                $hCells10 = $hWB.Sheets.Item(1).Range('B10')
                $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $aAlias, 'Sheet1', $hCells10)
                '    C10 流程返回：' + ($r -replace "`r`n", ' / ')
                Check ($r -notlike '失败*') 'C10 整条流程仍能插入（没有因兜底而失败）'
                $has10 = $false
                try { if ($hCells10.Hyperlinks.Count -gt 0) { $has10 = $true } } catch {}
                Check $has10 'C10 链接落在宿主底稿'
                $b10c = Find-Wb $xl $aPath
                Check ($null -ne $b10c) 'C10 流程结束后 B 仍开着'
                if ($null -ne $b10c) {
                    Check (-not [bool]$b10c.Saved) 'C10 流程结束后 B 仍未保存'
                    Check ([string]$b10c.Sheets.Item(1).Range('A2').Value2 -eq '未保存标记6') 'C10 流程结束后 B 的标记还在'
                }
                Check ($xl.Workbooks.Count -eq $cnt10) 'C10 流程结束后工作簿数不变'
                Release-Com $b10c
                Release-Com $hCells10
            } finally {
                $null = $xl.Run($q + 'AttachLink_TestSetSkipAlias', $false)
            }
            Release-Com $b10b
            Release-Com $b10
        }

        try { $hWB.Close($false) } catch {}
        Release-Com $hWB
    }

    # ---- C11 / C12：快照不可信时不打开任何文件、不关任何工作簿 ----
    '--- C11：快照失败 → 不打开、不关、明确提示 ---'
    $h11 = $xl.Workbooks.Add()
    $h11Path = Join-Path $work 'H11.xlsx'
    $h11.SaveAs($h11Path, 51)
    $h11.Sheets.Item(1).Range('A1').Value2 = 'H11 宿主'
    $h11.Activate()
    $cnt11 = $xl.Workbooks.Count
    $null = $xl.Run($q + 'AttachLink_TestSetSnapshotFail', $true)
    try {
        $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
        '    C11 钩子返回：' + $r
        Check ($r -match 'state=none') 'C11 状态为 none（未走 same/conflict）'
        Check ($r -match 'opened=0') 'C11 没有接管任何工作簿'
        Check ($r -match 'nothing=1') 'C11 没有拿到工作簿（放弃打开）'
        Check ($r -match '无法确认') ('C11 提示语含「无法确认」（' + $r + '）')
        Check ($xl.Workbooks.Count -eq $cnt11) 'C11 工作簿数不变（没有打开任何文件）'
        $hCells11 = $h11.Sheets.Item(1).Range('B5')
        $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $cPath, 'Sheet1', $hCells11)
        '    C11 流程返回：' + ($r -replace "`r`n", ' / ')
        Check ($r -like '失败*') 'C11 流程失败返回（不是静默成功）'
        Check ($r -match '无法确认') ('C11 流程提示含「无法确认」（' + $r + '）')
        Check ($xl.Workbooks.Count -eq $cnt11) 'C11 流程后工作簿数不变'
        Check ($null -eq (Find-Wb $xl $cPath)) 'C11 流程后没有残留的临时副本'
        $has11 = $false
        try { if ($hCells11.Hyperlinks.Count -gt 0) { $has11 = $true } } catch {}
        Check (-not $has11) 'C11 宿主没有写入任何链接'
        Check ($null -ne (Find-Wb $xl $h11Path)) 'C11 宿主仍开着'
        Release-Com $hCells11
    } finally {
        $null = $xl.Run($q + 'AttachLink_TestSetSnapshotFail', $false)
    }

    '--- C12：快照静默漏掉一本（条数闸门）→ 同样不打开、不关 ---'
    $dropIdx = 0
    $k12 = 0
    foreach ($w in @($xl.Workbooks)) {
        $k12++
        try { if ([string]$w.FullName -ieq $h11Path) { $dropIdx = $k12; break } } catch {}
    }
    if ($dropIdx -eq 0) {
        Check $false 'C12 前置：在工作簿列表里找不到宿主 H11'
    } else {
        '    漏掉第 ' + $dropIdx + ' 本（宿主 H11）'
        $cnt12 = $xl.Workbooks.Count
        $null = $xl.Run($q + 'AttachLink_TestSetSnapshotDrop', $dropIdx)
        try {
            $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
            '    C12 钩子返回：' + $r
            Check ($r -match 'opened=0') 'C12 没有接管任何工作簿'
            Check ($r -match 'nothing=1') 'C12 没有拿到工作簿（放弃打开）'
            Check ($r -match '无法确认') ('C12 提示语含「无法确认」（' + $r + '）')
            Check ($xl.Workbooks.Count -eq $cnt12) 'C12 工作簿数不变（没有打开任何文件）'
            $hCells12 = $h11.Sheets.Item(1).Range('B7')
            $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $cPath, 'Sheet1', $hCells12)
            Check ($r -like '失败*' -and $r -match '无法确认') ('C12 流程按「无法确认」失败（' + ($r -replace "`r`n", ' / ') + '）')
            $has12 = $false
            try { if ($hCells12.Hyperlinks.Count -gt 0) { $has12 = $true } } catch {}
            Check (-not $has12) 'C12 宿主没有写入任何链接'
            Check ($xl.Workbooks.Count -eq $cnt12) 'C12 流程后工作簿数不变'
            Release-Com $hCells12
        } finally {
            $null = $xl.Run($q + 'AttachLink_TestSetSnapshotDrop', 0)
        }
    }
    # 钩子复位后的普通路径回归（C7 已覆盖一次，这里确认复位干净）
    $cnt13 = $xl.Workbooks.Count
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
    Check ($r -match 'opened=1') ('C13 复位后普通路径仍能正常只读打开（' + $r + '）')
    Check ($xl.Workbooks.Count -eq $cnt13) 'C13 复位后关闭动作正常（工作簿数回到原位）'
    try { $h11.Close($false) } catch {}
    Release-Com $h11

    # ---- C14：目标与宿主同名（另一目录的同名文件）→ 拒绝并给出路，不打开任何文件 ----
    # Excel 不允许同一实例同时打开两个同名工作簿（这是 Excel 的限制，不是本工具的取舍）：
    # 宿主 a\R.xlsx 开着时选 b\R.xlsx，不能照常 Open，只能拒绝并说明该怎么办
    '--- C14：目标与当前底稿同名 → 拦下、不打开、不关宿主 ---'
    $aRPath = Join-Path $work 'a\R.xlsx'
    $bRPath = Join-Path $work 'b\R.xlsx'
    $rHost = $xl.Workbooks.Open($aRPath)
    $rHost.Sheets.Item(1).Range('B2').Value2 = '宿主同名底稿'
    $rHost.Activate()
    $cnt14 = $xl.Workbooks.Count
    # 身份比对按「字节数 + 修改时间」认同一份文件：两份同名夹具必须至少在其中一个上不同，
    # 否则 C14 会被 C15 的新逻辑误判成「就是当前底稿自己」（把夹具做扎实，不靠运气）
    $fA14 = $fso.GetFile($aRPath)
    $fB14 = $fso.GetFile($bRPath)
    Check (($fA14.Size -ne $fB14.Size) -or ($fA14.DateLastModified -ne $fB14.DateLastModified)) _
        ('C14 两个同名夹具的大小或修改时间不同（' + $fA14.Size + ' / ' + $fB14.Size + '；' + $fA14.DateLastModified + ' / ' + $fB14.DateLastModified + '）')
    $rCells14 = $rHost.Sheets.Item(1).Range('D7')
    $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $bRPath, 'Sheet1', $rCells14)
    '    C14 钩子返回：' + ($r -replace "`r`n", ' / ')
    Check ($r -like '失败*') 'C14 同名冲突时返回失败（没有静默插入）'
    Check ($r -match '同名') ('C14 提示里说明「同名」（' + $r + '）')
    Check ($r -notmatch '请先关闭它再试') 'C14 提示是「与当前底稿同名」的专门文案（不是「另一份同名文件已打开」）'
    Check ($r -match '改名|另存') ('C14 提示里给出路（改名 / 另存）（' + $r + '）')
    Check ($xl.Workbooks.Count -eq $cnt14) ('C14 没有打开任何文件（工作簿数 ' + $xl.Workbooks.Count + '，之前 ' + $cnt14 + '）')
    Check ($null -eq (Find-Wb $xl $bRPath)) 'C14 目标 b\R.xlsx 没有被打开'
    $aliveR = $false
    try { $aliveR = ([string]$rHost.Name -ne '') } catch { $aliveR = $false }
    Check $aliveR 'C14 宿主仍开着（没有被关）'
    $hasR = $false
    try { if ($rCells14.Hyperlinks.Count -gt 0) { $hasR = $true } } catch {}
    Check (-not $hasR) 'C14 宿主没有写入链接'
    try { $rHost.Close($false) } catch {}
    Release-Com $rCells14
    Release-Com $rHost

    # ---- C15：模拟无法识别的路径别名（跳过别名识别）→ 选到宿主自己时按「就是当前底稿自己」拦下 ----
    # 这是**强制进入分支的模拟用例**（置 AttachLink_TestSetSkipAlias $true 让别名识别失效），
    # 不是真实别名的识别实测：映射盘 / UNC 这类真实写法由人工真机验证，不在本套里覆盖。
    # 模拟的做法：把宿主放进一个有 8.3 短目录名的目录，用短目录 + 长文件名拼路径——文件名必须仍是
    # S.xlsx，否则连「同名」这一步都进不去（8.3 短文件名会把 basename 变成 S12345~1.XLS）。
    '--- C15：模拟无法识别的路径别名 → 选到宿主自己时按「当前底稿自己」拦下 ---'
    $sPath = Join-Path $work 'a\S.xlsx'
    $h15 = $xl.Workbooks.Open($sPath)
    $h15.Sheets.Item(1).Range('B2').Value2 = 'C15 宿主'
    $h15.Activate()
    $sDir = Split-Path -Parent $sPath
    $sShort = ''
    try { $sShort = [string]$fso.GetFolder($sDir).ShortPath } catch { $sShort = '' }
    if ($sShort -ne '' -and $sShort -ine $sDir) {
        $sAliasPath = Join-Path $sShort (Split-Path -Leaf $sPath)
    } else {
        $sAliasPath = ($sPath -replace '\\', '/')
    }
    '    C15 走这条用的路径（模拟无法识别的别名）：' + $sAliasPath
    $cnt15 = $xl.Workbooks.Count
    $cells15 = $h15.Sheets.Item(1).Range('D9')
    try {
        $null = $xl.Run($q + 'AttachLink_TestSetSkipAlias', $true)
        $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $sAliasPath, 'Sheet1', $cells15)
    } finally {
        $null = $xl.Run($q + 'AttachLink_TestSetSkipAlias', $false)
    }
    '    C15 钩子返回：' + ($r -replace "`r`n", ' / ')
    Check ($r -like '失败*') 'C15 选到宿主自己（模拟无法识别的别名写法）时返回失败'
    Check ($r -match '当前底稿自己') ('C15 提示说明「就是当前底稿自己」（' + $r + '）')
    Check ($r -notmatch '改名') 'C15 不再让用户「改名」（同一份文件改名没有意义）'
    Check ($xl.Workbooks.Count -eq $cnt15) ('C15 没有打开任何文件（工作簿数 ' + $xl.Workbooks.Count + '，之前 ' + $cnt15 + '）')
    $aliveS = $false
    try { $aliveS = ([string]$h15.Name -ne '') } catch { $aliveS = $false }
    Check $aliveS 'C15 宿主仍开着（没有被关）'
    $hasS = $false
    try { if ($cells15.Hyperlinks.Count -gt 0) { $hasS = $true } } catch {}
    Check (-not $hasS) 'C15 宿主没有写入链接'
    try { $h15.Close($false) } catch {}
    Release-Com $cells15
    Release-Com $h15
} catch {
    Check $false ('脚本异常：' + $_.Exception.Message.Split("`n")[0])
} finally {
    $ownPid = 0
    if ($null -ne $xl) {
        $ownPid = Get-XlPid $xl
        try {
            foreach ($w in @($xl.Workbooks)) { try { $w.Close($false) } catch {} }
        } catch {}
        try { $xl.Quit() } catch {}
        Release-Com $xl
        $xl = $null
    }
    if ($null -ne $mk) { try { $mk.Quit() } catch {}; Release-Com $mk }
    Start-Sleep -Milliseconds 800
    if ($ownPid -gt 0) {
        $gone = $false
        for ($k = 0; $k -lt 40; $k++) {
            if (-not (Get-Process -Id $ownPid -ErrorAction SilentlyContinue)) { $gone = $true; break }
            Start-Sleep -Milliseconds 250
        }
        if (-not $gone) {
            try { Stop-Process -Id $ownPid -Force -ErrorAction SilentlyContinue } catch {}
            # 结束进程是异步的：再等一轮并二次复核，不能只查一次就下结论
            for ($k = 0; $k -lt 20; $k++) {
                if (-not (Get-Process -Id $ownPid -ErrorAction SilentlyContinue)) { break }
                Start-Sleep -Milliseconds 250
            }
            $gone = -not [bool](Get-Process -Id $ownPid -ErrorAction SilentlyContinue)
        }
        '    finally：自己拉起的 Excel 实例 pid=' + $ownPid + '，退出=' + [bool]$gone
        if (-not $gone) { Check $false ('finally：自己拉起的 Excel 实例 pid=' + $ownPid + ' 没有退出') }
    }
    try { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop } catch { 'info: 夹具目录清理失败（' + $work + '）：' + $_.Exception.Message.Split("`n")[0] }
    Release-Com $fso
}

Write-Output ('通过 ' + $script:pass + ' 项，跳过 ' + $script:skip + ' 项')
if (-not $script:ok) { Write-Output 'RESULT: FAIL'; exit 1 }
if ($script:criticalSkip -gt 0) { Write-Output ('RESULT: SKIP ' + $script:criticalSkip); exit 2 }
Write-Output 'RESULT: PASS'; exit 0
