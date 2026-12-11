# =====================================================================
# AttachLink 底稿引用：取得 / 关闭目标底稿（2026-12-09 评审会回归）
# ---------------------------------------------------------------------
# 缺陷（真机实测）：插入底稿引用时无条件 Workbooks.Open(目标, ReadOnly:=True)
#   再无条件 Close SaveChanges:=False——目标底稿若已由用户打开（带未保存修改），
#   Open 返回的是已打开的那一本，Close 会把用户的修改连同工作簿一起丢掉。
# 修复：先判定状态（AttachLink_TargetOpenState），只关本功能打开的只读副本
#   （AttachLink_CloseTarget）；用户自己开着的不 Open、不 Close。
# 用例（隐藏实例，打开 ..\dist\AttachLink.xlam）：
#   C1 目标以读写方式打开且带未保存的值 → same；钩子 opened=0；不关、修改还在
#   C2 目标没开 → 只读打开（ReadOnly=True、opened=1）；关闭后不在；应用状态前后相同
#   C3 路径不存在 → Nothing、opened=0；应用状态还原
#   C4 另一目录下的同名 B.xlsx 已打开 → conflict；不 Open、note 含「同名工作簿」；
#      原来那本还开着（没有被第二份替换）
#   C5 同一个文件换了个名字（NTFS 硬链接）已打开时，路径比对认不出：实测 Excel 把它当另一本
#      以只读方式打开、用完关掉；用户开着的那本与未保存的值不受影响
#   C6 别名（8.3 短文件名 + 长目录）：Open 交回用户开着的那一本 → opened=0、不关、修改还在
#   C6b 同上但注入「跳过别名查找」（oracle S3）：别名命中这条路被掐掉，Open 真的交回用户的
#       那一本，靠打开前的对象快照兜底 → 仍 opened=0、不关
#   C7 真实流程（普通路径）：链接落在底稿 H、临时副本关闭、活动工作簿回到 H
#   C8 真实流程（别名）：链接落在底稿 H 而不是被 Open 交回来的 B；B 不关、修改还在
#   C9 引用自身（别名）：拒绝并提示「不能引用当前底稿自身」，H 里没有新增链接
#   C10 注入「快照取不到」：一个文件都不打开、给出「无法确认」提示、应用状态不动
#   C11 注入「快照漏掉用户那一本」：计数闸门把不完整快照判为无效 → 同样不打开、不接管
#   C12 钩子复位后的普通路径回归：没打开的 C 仍由加载项只读打开、结束后关闭
#   C13 目标与当前底稿同名（另一份同名文件）→ 拒绝、说明换文件名、不 Open、不写入
#   C14 选到当前底稿自己的映射盘写法（subst，真实别名）→ 直接说明「就是当前底稿自己」
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-crossref-open.ps1
# 末行 RESULT: PASS / FAIL / SKIP n；退出码 0 = 通过，1 = 有失败，2 = 关键别名用例被跳过
#   （本卷没有 8.3 短文件名时别名用例无法执行，按 SKIP 处理，不算通过）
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
$script:subDrive = $null
$script:skipCritical = 0
function Check([bool]$cond, [string]$label) {
    if ($cond) { $script:pass++; Write-Output ('pass: ' + $label) }
    else { $script:ok = $false; Write-Output ('FAIL: ' + $label) }
}
# 跳过一项。$critical = 关键别名用例：跳过时整体不算通过（RESULT: SKIP n、退出码 2），
# 免得「本卷没有 8.3 短名」被当成 PASS 混过去。
function Skip([string]$label, [bool]$critical) {
    $script:skip++
    if ($critical) { $script:skipCritical++ }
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
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class CRX { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }' -ErrorAction SilentlyContinue
# 别名路径（8.3 短文件名 + 长目录）。本机实测（Excel 16.0.20625）：
#   短文件名 + 长目录        → Open 交回用户已打开的那一本（工作簿数不变、同一对象）← 用来复现
#   短目录 + 短文件名（全短）→ Open 返回 Nothing（拿不到工作簿），不能用来复现，故不用
# 本卷没有短名（或短名与长名相同）时返回 $null，调用方打印 skip: 并跳过（不算通过）
function Get-AliasPath($fso, [string]$path) {
    $sp = $null
    try { $sp = [string]$fso.GetFile($path).ShortName } catch { return $null }
    if ([string]::IsNullOrWhiteSpace($sp)) { return $null }
    if ($sp -ieq (Split-Path -Leaf $path)) { return $null }
    return (Join-Path (Split-Path -Parent $path) $sp)
}

if (-not (Test-Path -LiteralPath $xlam)) {
    Write-Output ('FAIL: 找不到 ' + $xlam + '（先跑 build\build.ps1）')
    Write-Output 'RESULT: FAIL'
    exit 1
}
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -ItemType Directory -Force -Path (Join-Path $work 'a'), (Join-Path $work 'b') | Out-Null

$mk = $null; $xl = $null; $fso = $null
$mkPid = [uint32]0; $xlPid = [uint32]0
try {
    # ---- 夹具（另起一个隐藏实例建文件，建完就退出，避免占用） ----
    $mk = New-Object -ComObject Excel.Application
    $mk.Visible = $false
    $mk.DisplayAlerts = $false
    try { [void][CRX]::GetWindowThreadProcessId([IntPtr]$mk.Hwnd, [ref]$mkPid) } catch {}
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
    } finally {
        $mk.Quit()
        Release-Com $mk
        $mk = $null
    }
    Start-Sleep -Milliseconds 800

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    try { [void][CRX]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid) } catch {}
    Write-Output ('    Excel 实例 pid=' + $xlPid)
    $q = "'" + [IO.Path]::GetFileName($xlam) + "'!"
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run($q + 'AttachLink_Initialize')

    $aPath = Join-Path $work 'a\B.xlsx'
    $bPath = Join-Path $work 'b\B.xlsx'
    $cPath = Join-Path $work 'C.xlsx'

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

    # ---- C6–C9 需要文件系统对象（取 8.3 短路径）----
    $fso = New-Object -ComObject Scripting.FileSystemObject

    '--- C6：别名（8.3 短文件名）→ Open 交回用户开着的那一本；opened=0、不关、修改还在 ---'
    $b6 = $xl.Workbooks.Open($aPath)
    $b6.Sheets.Item(1).Range('A1').Value2 = '别名未保存'
    $shortA = Get-AliasPath $fso $aPath
    if ($null -eq $shortA) {
        Skip ('本卷没有 8.3 短文件名（' + $aPath + '），C6/C6b 与 C8/C9 的别名用例未执行') $true
        try { $b6.Close($false) } catch {}
        Release-Com $b6
    } else {
        Write-Output ('    别名：' + $shortA)
        $st6 = Get-AppState $xl
        $cnt6 = $xl.Workbooks.Count
        $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $shortA, $true)
        Check ($r -match 'opened=0') ('C6 钩子 opened=0（' + $r + '）')
        Check ($r -match 'nothing=0') 'C6 取到了工作簿（交回的是用户那一本）'
        Check ($xl.Workbooks.Count -eq $cnt6) 'C6 工作簿数不变'
        $b6b = Find-Wb $xl $aPath
        Check ($null -ne $b6b) 'C6 用户开着的那本仍开着'
        if ($null -ne $b6b) {
            Check (-not [bool]$b6b.Saved) 'C6 仍是未保存状态'
            Check ([string]$b6b.Sheets.Item(1).Range('A1').Value2 -eq '别名未保存') 'C6 未保存的值还在'
        }
        Release-Com $b6b
        Check ((Get-AppState $xl) -eq $st6) 'C6 应用状态前后相同'

        '--- C6b：同上但注入「跳过别名查找」→ 别名路径真的走到 Workbooks.Open，由打开前的对象快照兜底 ---'
        '    （oracle S3：否则别名用例在 Open 之前就被 same 短路，没测到快照兜底。）'
        [void]$xl.Run($q + 'AttachLink_TestSetSkipAlias', $true)
        try {
            $st6b = Get-AppState $xl
            $cnt6b = $xl.Workbooks.Count
            $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $shortA, $true)
            Check ($r -match 'opened=0') ('C6b 钩子 opened=0（' + $r + '）')
            Check ($r -match 'nothing=0') ('C6b Open 交回了用户那一本（' + $r + '）')
            Check ($xl.Workbooks.Count -eq $cnt6b) 'C6b 工作簿数不变'
            $b6c = Find-Wb $xl $aPath
            Check ($null -ne $b6c) 'C6b 用户开着的那本仍开着'
            if ($null -ne $b6c) {
                Check (-not [bool]$b6c.Saved) 'C6b 仍是未保存状态'
                Check ([string]$b6c.Sheets.Item(1).Range('A1').Value2 -eq '别名未保存') 'C6b 未保存的值还在'
            }
            Release-Com $b6c
            Check ((Get-AppState $xl) -eq $st6b) 'C6b 应用状态前后相同'
        } finally {
            [void]$xl.Run($q + 'AttachLink_TestSetSkipAlias', $false)
        }
        try { $b6.Close($false) } catch {}
        Release-Com $b6
    }

    '--- C7–C9 的底稿 H（保存到夹具目录）---'
    $hPath = Join-Path $work 'H.xlsx'
    $h = $xl.Workbooks.Add()
    $hs = $h.Worksheets.Item(1); $hs.Name = 'Sheet1'
    $hs.Range('A1').Value2 = '底稿H'
    $h.SaveAs($hPath, 51)
    $shortH = Get-AliasPath $fso $hPath

    '--- C7：真实流程（普通路径）→ 链接落在底稿 H、临时副本关闭、活动工作簿回到 H ---'
    [void]$h.Activate(); [void]$hs.Activate(); [void]$hs.Range('B2').Select()
    $cnt7 = $xl.Workbooks.Count
    $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $cPath, 'Sheet1', $hs.Range('B2'))
    Check ($r -match 'ok=1') ('C7 钩子 ok=1（' + $r + '）')
    Check ($hs.Range('B2').Hyperlinks.Count -eq 1) 'C7 链接落在底稿 H 的 B2'
    if ($hs.Range('B2').Hyperlinks.Count -eq 1) {
        Check ([string]$hs.Range('B2').Hyperlinks.Item(1).Address -ieq $cPath) ('C7 链接地址指向 C.xlsx（实际 ' + [string]$hs.Range('B2').Hyperlinks.Item(1).Address + '）')
        Check ([string]$hs.Range('B2').Hyperlinks.Item(1).SubAddress -eq "'Sheet1'!A1") ('C7 子地址 = ''Sheet1''!A1（实际 ' + [string]$hs.Range('B2').Hyperlinks.Item(1).SubAddress + '）')
    }
    Check ($r -match 'host=H\.xlsx') ('C7 调用后活动工作簿仍是 H（' + $r + '）')
    Check ($null -eq (Find-Wb $xl $cPath)) 'C7 临时只读副本已关'
    Check ($xl.Workbooks.Count -eq $cnt7) 'C7 工作簿数回到调用前'

    '--- C8：真实流程（别名）→ 链接落在底稿 H 而不是被 Open 交回来的 B ---'
    '    实测补充（Excel 16.0.20625）：别名 Open 在目标已打开时交回的是【当时活动】的那一本——'
    '    B 活动就交回 B，H 活动就交回 H。所以这里先把 B 设为活动工作簿，复现「交回用户那一本」'
    '    的危险路径（旧代码会把它当临时副本关掉、并把链接写进它）。'
    '    另注：Excel 的 Activate 偶发「第一次不生效」，故带校验重试，避免用例因前置条件不稳而假失败。'
    if ($null -eq $shortA) {
        Skip '本卷没有 8.3 短文件名，C8 别名流程用例未执行' $true
    } else {
        $b8 = $xl.Workbooks.Open($aPath)
        $b8.Sheets.Item(1).Range('A1').Value2 = '别名流程未保存'
        $cnt8 = $xl.Workbooks.Count
        $activated = $false
        for ($k = 0; $k -lt 5; $k++) {
            [void]$b8.Activate()
            Start-Sleep -Milliseconds 60
            if ([string]$xl.ActiveWorkbook.Name -eq [string]$b8.Name) { $activated = $true; break }
        }
        Check $activated 'C8 前置：B 已成为活动工作簿（别名 Open 才会交回它）'
        $cell8 = $hs.Range('B3')
        $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $shortA, 'Sheet1', $cell8)
        Release-Com $cell8
        Check ($r -match 'ok=1') ('C8 钩子 ok=1（' + $r + '）')
        Check ($hs.Range('B3').Hyperlinks.Count -eq 1) 'C8 链接落在底稿 H 的 B3'
        Check ($b8.Sheets.Item(1).Range('A1').Hyperlinks.Count -eq 0) 'C8 链接没有写进被交回来的 B'
        $b8b = Find-Wb $xl $aPath
        Check ($null -ne $b8b) 'C8 B 仍开着'
        if ($null -ne $b8b) {
            Check (-not [bool]$b8b.Saved) 'C8 B 仍是未保存状态'
            Check ([string]$b8b.Sheets.Item(1).Range('A1').Value2 -eq '别名流程未保存') 'C8 B 的未保存标记还在'
        }
        Release-Com $b8b
        Check ($r -match 'host=H\.xlsx') ('C8 活动工作簿回到 H（' + $r + '）')
        Check ($xl.Workbooks.Count -eq $cnt8) 'C8 没有留下临时副本、也没关掉 B'
        try { $b8.Close($false) } catch {}
        Release-Com $b8
    }

    '--- C9：引用自身（别名）→ 拒绝并提示「不能引用当前底稿自身」，H 里没有新增链接 ---'
    if ($null -eq $shortH) {
        Skip ('本卷没有 8.3 短文件名（' + $hPath + '），C9 引用自身用例未执行') $true
    } else {
        [void]$h.Activate(); [void]$hs.Activate(); [void]$hs.Range('B4').Select()
        $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $shortH, 'Sheet1', $hs.Range('B4'))
        Check ($r -match 'ok=0') ('C9 钩子 ok=0（' + $r + '）')
        Check ($r -match '不能引用当前底稿自身') ('C9 说明含「不能引用当前底稿自身」（' + $r + '）')
        Check ($hs.Range('B4').Hyperlinks.Count -eq 0) 'C9 H 的 B4 没有新增链接'
        Check ($null -ne (Find-Wb $xl $hPath)) 'C9 H 仍开着'
    }
    '--- C9b：云占位符（按需文件未下载）→ 不打开、不触发下载，只提示 ---'
    $st9b = Get-AppState $xl
    $cnt9b = $xl.Workbooks.Count
    [void]$xl.Run($q + 'AttachLink_TestSetCloudAttrs', 0x400000)
    try {
        [void]$h.Activate(); [void]$hs.Activate(); [void]$hs.Range('B5').Select()
        $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $cPath, 'Sheet1', $hs.Range('B5'))
    } finally {
        [void]$xl.Run($q + 'AttachLink_TestSetCloudAttrs', -1)
    }
    Check ($r -match 'ok=0') ('C9b 云占位目标被拒绝（' + $r + '）')
    Check ($r -like '*没有打开它*') ('C9b 说明「为了避免触发自动下载，这次没有打开它」（' + $r + '）')
    Check ($xl.Workbooks.Count -eq $cnt9b) 'C9b 没有打开任何工作簿（不触发下载）'
    Check ($hs.Range('B5').Hyperlinks.Count -eq 0) 'C9b 目标格没有写入链接'
    Check ((Get-AppState $xl) -eq $st9b) 'C9b 应用状态前后相同'

    '--- C10：注入「快照取不到」→ 一个文件都不打开、给「无法确认」提示、不接管 ---'
    $st10 = Get-AppState $xl
    $cnt10 = $xl.Workbooks.Count
    [void]$xl.Run($q + 'AttachLink_TestSetSnapshotFail', $true)
    try {
        $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
        Check ($r -match 'opened=0') ('C10 opened=0（' + $r + '）')
        Check ($r -match 'nothing=1') 'C10 没有打开任何文件'
        Check ($r -match '无法确认') ('C10 提示含「无法确认」（' + $r + '）')
        Check ($xl.Workbooks.Count -eq $cnt10) 'C10 工作簿数不变'
        Check ($null -eq (Find-Wb $xl $cPath)) 'C10 目标确实没被打开'
        Check ((Get-AppState $xl) -eq $st10) 'C10 应用状态未动'
    } finally {
        [void]$xl.Run($q + 'AttachLink_TestSetSnapshotFail', $false)
    }

    '--- C11：注入「快照漏掉用户那一本」→ 计数闸门判为无效快照 → 同样不打开、不接管 ---'
    $b11 = $xl.Workbooks.Open($aPath)
    $b11.Sheets.Item(1).Range('A1').Value2 = '快照漏本未保存'
    $cnt11 = $xl.Workbooks.Count
    $idx11 = 0
    for ($i = 1; $i -le $cnt11; $i++) {
        if ([string]$xl.Workbooks.Item($i).FullName -ieq $aPath) { $idx11 = $i; break }
    }
    Check ($idx11 -gt 0) ('C11 前置：找到用户那本在 Workbooks 里的序号 ' + [string]$idx11)
    [void]$xl.Run($q + 'AttachLink_TestSetSnapshotDrop', $idx11)
    try {
        $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
        Check ($r -match 'opened=0') ('C11 opened=0（' + $r + '）')
        Check ($r -match 'nothing=1') 'C11 没有打开任何文件'
        Check ($r -match '无法确认') ('C11 提示含「无法确认」（' + $r + '）')
        Check ($xl.Workbooks.Count -eq $cnt11) 'C11 工作簿数不变'
        Check ($null -eq (Find-Wb $xl $cPath)) 'C11 目标确实没被打开'
        $b11b = Find-Wb $xl $aPath
        Check ($null -ne $b11b) 'C11 用户那本仍开着'
        if ($null -ne $b11b) {
            Check (-not [bool]$b11b.Saved) 'C11 用户那本仍是未保存状态'
            Check ([string]$b11b.Sheets.Item(1).Range('A1').Value2 -eq '快照漏本未保存') 'C11 未保存的值还在'
        }
        Release-Com $b11b
    } finally {
        [void]$xl.Run($q + 'AttachLink_TestSetSnapshotDrop', 0)
    }
    try { $b11.Close($false) } catch {}
    Release-Com $b11

    '--- C12：钩子复位后的普通路径回归 → 没打开的 C 仍只读打开、结束后关闭 ---'
    $cnt12 = $xl.Workbooks.Count
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $cPath, $true)
    Check ($r -match 'opened=1') ('C12 opened=1（' + $r + '）')
    Check ($r -match ('count_after_close=' + [string]$cnt12)) ('C12 结束后临时副本已关（' + $r + '）')
    Check ($null -eq (Find-Wb $xl $cPath)) 'C12 关闭后目标不在'

    '--- C13：同名的那一本就是当前底稿自己 → 不得让用户去「关闭它」，不 Open、不写入 ---'
    # 二轮 GLM-R1：同名的那本就是底稿自己时，旧文案「请先关闭它再试」等于让用户关掉正在用的底稿。
    New-Item -ItemType Directory -Force -Path (Join-Path $work 'c') | Out-Null
    $hCopy = Join-Path $work 'c\H.xlsx'
    Copy-Item -LiteralPath $hPath -Destination $hCopy -Force
    # 身份比对按「字节数 + 修改时间」判同一份：复制品默认与原文件同大小、同修改时间，
    # 会被判成「应当就是当前底稿自己」（那是 C14 的场景）。这里把修改时间挪开一天，
    # 让它确定是「另一份同名文件」，并断言这个前提成立（不靠运气）。
    try { (Get-Item -LiteralPath $hCopy).LastWriteTime = (Get-Date).AddDays(-1) } catch {}
    $fi13a = $null; $fi13b = $null
    try { $fi13a = Get-Item -LiteralPath $hPath; $fi13b = Get-Item -LiteralPath $hCopy } catch {}
    Check (($null -ne $fi13a) -and ($null -ne $fi13b) -and (($fi13a.Length -ne $fi13b.Length) -or ($fi13a.LastWriteTime -ne $fi13b.LastWriteTime))) _
        ('C13 两份同名夹具的大小或修改时间不同（' + $(if ($null -ne $fi13a) { [string]$fi13a.Length + '/' + [string]$fi13b.Length } else { 'n/a' }) + '）')
    [void]$h.Activate(); [void]$hs.Activate()
    $cnt13 = $xl.Workbooks.Count
    $st13 = Get-AppState $xl
    $r = [string]$xl.Run($q + 'AttachLink_TestOpenTarget', $hCopy, $true)
    Check ($r -match 'state=conflict') ('C13 状态仍判 conflict（' + $r + '）')
    Check ($r -match 'nothing=1') ('C13 不 Open（' + $r + '）')
    Check ($r -match '与当前底稿同名') ('C13 文案点明「与当前底稿同名」（' + $r + '）')
    Check ($r -notmatch '请先关闭它再试') ('C13 不再要求用户关闭当前底稿（' + $r + '）')
    Check ($r -match '换个文件名') ('C13 给出可照做的办法（' + $r + '）')
    Check ($xl.Workbooks.Count -eq $cnt13) 'C13 工作簿数不变'
    Check ($hs.Range('B2').Hyperlinks.Count -eq 1) 'C13 底稿 H 里没有多出链接（B2 仍是 C7 那一条）'
    Check ($null -ne (Find-Wb $xl $hPath)) 'C13 H 仍开着'
    Check ((Get-AppState $xl) -eq $st13) 'C13 应用状态未动'

    '--- C14：选中当前底稿自己的映射盘写法（真实别名，不是注入）→ 直接说「就是当前底稿自己」 ---'
    # 实测（subst Y:）：底稿 H 开着时选 Y:\H.xlsx → 路径比对认不出，别名查找也认不出
    # （ShortPath 带着另一个盘符），落到 conflict；同名的那本经 FindSameNameWorkbook 找到的正是
    # 底稿自己，再用 SameFileIdentity 按「字节数 + 修改时间」确认是同一份文件 → 不能让用户去改名。
    $subDrive = $null
    foreach ($d in @('Y:', 'Z:', 'X:', 'W:')) {
        if (-not (Test-Path ($d + '\'))) { $subDrive = $d; break }
    }
    if ($null -eq $subDrive) {
        Skip '本机没有空闲盘符可 subst，C14 映射盘别名用例未执行' $true
    } else {
        $subOk = $false
        try {
            & subst $subDrive $work
            $subOk = Test-Path -LiteralPath ($subDrive + '\H.xlsx')
        } catch { $subOk = $false }
        if (-not $subOk) {
            Skip ('subst ' + $subDrive + ' 映射失败，C14 未执行') $true
            try { & subst $subDrive /D } catch {}
        } else {
            $script:subDrive = $subDrive
            $aliasH14 = $subDrive + '\H.xlsx'
            Write-Output ('    C14 映射盘写法：' + $aliasH14 + ' → ' + $work)
            [void]$h.Activate(); [void]$hs.Activate()
            $cnt14 = $xl.Workbooks.Count
            $st14 = Get-AppState $xl
            $cells14 = $hs.Range('B6')
            $r = [string]$xl.Run($q + 'AttachLink_TestCrossRefFlow', $aliasH14, 'Sheet1', $cells14)
            '    C14 钩子返回：' + ($r -replace "`r`n", ' / ')
            Check ($r -match 'ok=0') ('C14 选到宿主自己的映射盘写法时返回失败（' + $r + '）')
            Check ($r -match '就是当前底稿自己') ('C14 提示说明「就是当前底稿自己」（' + $r + '）')
            Check ($r -match '大小和修改时间也相同') ('C14 说明依据是「同名 + 大小和修改时间也相同」，不是断言句（' + $r + '）')
            Check ($r -notmatch '改名') 'C14 不再让用户「换个文件名」（同一份文件改名没有意义）'
            Check ($xl.Workbooks.Count -eq $cnt14) ('C14 没有打开任何文件（工作簿数 ' + $xl.Workbooks.Count + '，之前 ' + $cnt14 + '）')
            Check ($cells14.Hyperlinks.Count -eq 0) 'C14 底稿 H 的 B6 没有新增链接'
            Check ($null -ne (Find-Wb $xl $hPath)) 'C14 H 仍开着'
            Check ((Get-AppState $xl) -eq $st14) 'C14 应用状态未动'
            Release-Com $cells14
            try { & subst $subDrive /D } catch {}
            $script:subDrive = $null
        }
    }

    Release-Com $hs
    Release-Com $h
} catch {
    Check $false ('脚本异常：' + $_.Exception.Message.Split("`n")[0])
} finally {
    if ($null -ne $xl) {
        try {
            foreach ($w in @($xl.Workbooks)) {
                if ([string]$w.Name -ne [IO.Path]::GetFileName($xlam)) { try { $w.Close($false) } catch {} }
            }
        } catch {}
        try { $xl.Quit() } catch {}
        Release-Com $xl
        $xl = $null
    }
    if ($null -ne $mk) { try { $mk.Quit() } catch {}; Release-Com $mk }
    if ($null -ne $fso) { Release-Com $fso; $fso = $null }
    Start-Sleep -Milliseconds 500
    # 只结束本脚本拉起的两个实例（本机还有常驻的无窗口 EXCEL.EXE，绝不碰）
    foreach ($p in @(@{ n = 'mk'; id = $mkPid }, @{ n = 'xl'; id = $xlPid })) {
        if ($p.id -le 0) { continue }
        $left = Get-Process -Id $p.id -ErrorAction SilentlyContinue
        if ($null -ne $left) {
            try { Stop-Process -Id $p.id -Force -ErrorAction Stop; Write-Output ('清理：' + $p.n + ' pid=' + $p.id + ' 已强制结束') }
            catch { Write-Output ('清理失败：' + $p.n + ' pid=' + $p.id + ' - ' + $_.Exception.Message) }
        } else {
            Write-Output ('清理：' + $p.n + ' pid=' + $p.id + ' 已自行退出')
        }
    }
    if ($null -ne $script:subDrive) { try { & subst $script:subDrive /D } catch {}; Write-Output ('清理：已解除 subst ' + $script:subDrive); $script:subDrive = $null }
    if (Test-Path -LiteralPath $work) {
        try { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop }
        catch { Write-Output ('清理失败：删不掉夹具目录 ' + $work + ' - ' + $_.Exception.Message) }
    }}

Write-Output ('通过 ' + $script:pass + ' 项，跳过 ' + $script:skip + ' 项（其中关键别名用例 ' + $script:skipCritical + ' 项）')
if (-not $script:ok) { Write-Output 'RESULT: FAIL'; exit 1 }
if ($script:skipCritical -gt 0) { Write-Output ('RESULT: SKIP ' + $script:skipCritical); exit 2 }
Write-Output 'RESULT: PASS'
exit 0
