# =====================================================================
# WPS（ket.Application）兼容性验证：晚绑定改造后的核心链路（v1.9.3）
# 1.9.3 轻量版：清单/体检（BuildIndex）、哈希引擎已移除，本套件只覆盖
# 初始化 / SelfTest / 版本 / 插入文件夹引用（直指原文件夹、不复制）/ 右键菜单已取消 / InsertCore 性能守卫。
# 2.0：单元格右键菜单已取消，WPS 没有功能区——WPS 里只剩快捷键 Ctrl+Shift+K 能插入附件链接（README「当前限制」）。
# 注意：只 Quit 自己拉起的 COM 实例，不动用户已开的 WPS
# =====================================================================
$ErrorActionPreference = 'Continue'
$attach = [string]([char]0x9644 + [char]0x4EF6)
$base = "$env:TEMP\opencode\wpstest"
$wbDir = "$base\proj"
$attDir = "$wbDir\$attach"
$srcDir = "$base\src\证据包"
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path "$srcDir\子目录", $wbDir | Out-Null
Set-Content "$srcDir\合同.pdf" -Value 'wps-contract'
Set-Content "$srcDir\子目录\发票.pdf" -Value 'wps-invoice'

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }

$wps = New-Object -ComObject ket.Application
$wps.Visible = $false
try { $wps.DisplayAlerts = $false } catch {}

$xlamPath = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'

'--- 1) 打开 xlam + SelfTest ---'
try {
    $null = $wps.Workbooks.Open($xlamPath)
    # v1.6.4：加载项不再带 Workbook_Open，打开不隐式初始化；在位标记、快捷键、应用事件都由显式的 AttachLink_Initialize 建立
    $menuOnOpen = @(@($wps.CommandBars.Item('Cell').Controls) | Where-Object { [string]$_.Tag -eq 'AttachLinkCtx' }).Count
    Check ($menuOnOpen -eq 0) "打开 xlam 不隐式初始化（Cell 命令栏上带 AttachLinkCtx 标签的控件数 $menuOnOpen）"
    $null = $wps.Run('AttachLink_Initialize')
    $r = $wps.Run('AttachLink_SelfTest')
    Check ($r -eq $true) 'SelfTest（晚绑定改造后可编译）'
    $v = $wps.Run('AttachLink_GetVersion')
    $basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
    $expectVer = [regex]::Match([IO.File]::ReadAllText($basSrc, [Text.Encoding]::UTF8), 'ATTACHLINK_VERSION\s+As\s+String\s*=\s*"([^"]+)"').Groups[1].Value
    Check ("$v" -eq $expectVer -and $expectVer -eq '2.0.0') "GetVersion=2.0.0（实际 $v，源码 $expectVer）"
} catch { Check $false "打开/SelfTest 失败: $($_.Exception.Message.Split("`n")[0])" }

'--- 2) 插入文件夹核心（直指原文件夹，不复制） ---'
try {
    $wb = $wps.Workbooks.Add()
    $wb.SaveAs("$wbDir\main.xlsx", 51)
    $r3 = $wps.Run('AttachLink_InsertFolderCore', $srcDir)
    "    raw 返回: [$r3]"
    Check ($r3 -and $r3 -notlike '失败：*') 'InsertFolderCore 执行'
    Check (-not (Test-Path $attDir)) '不再创建「附件」文件夹'
    Check (-not (Test-Path "$attDir\证据包\子目录\发票.pdf")) '不复制子目录（引用模型）'
    Check (-not (Test-Path "$attDir\_attachlink_baseline.csv")) '旧基线 CSV 不再生成'
    # 注：1.9.3 的 InsertFolderCoreInner 只校验并返回摘要，不写超链接（写链接在 UI 路径）
    $ws3 = $wb.Worksheets.Item(1)
    Check ([int]$ws3.Hyperlinks.Count -eq 0) ('Core 路径不写超链接（写链接在 UI 路径 AttachLink_InsertFolder）')
    "--- 汇总: $($r3 -replace "`r`n", ' | ')"
} catch { Check $false "文件夹失败: $($_.Exception.Message.Split("`n")[0])" }

'--- 4) 右键菜单已取消（2.0）：WPS 没有功能区，Cell 命令栏上不应再出现 AttachLink 菜单项 ---'
try {
    $ctrls = @($wps.CommandBars.Item('Cell').Controls)
    $names = @($ctrls | ForEach-Object { "$($_.Caption)" })
    $oldItems = @('插入附件链接（可多选）', '插入文件夹引用', '插入底稿引用', '归档（Re-Filing）', '重命名链接显示名')
    $menuLeft = @($names | Where-Object { $oldItems -contains $_ })
    "    顶层前5: $(($names | Select-Object -First 5) -join ' | ')"
    Check ($menuLeft.Count -eq 0) "Cell 命令栏上没有 AttachLink 菜单项（WPS 里只剩快捷键 Ctrl+Shift+K；实际 $($menuLeft.Count) 项）"
    $tagged = @($ctrls | Where-Object { [string]$_.Tag -eq 'AttachLinkCtx' })
    "    带AttachLinkCtx标签的控件（看门狗在位标记，仅观察不作断言）: $($tagged.Count) 个"
} catch { Check $false "CommandBars 不可用: $($_.Exception.Message.Split("`n")[0])" }

'--- 5) 性能守卫（R4 定时看门狗） ---'
# 安全规则：只动自己拉起的 et 实例。先经 Hwnd 取 PID；单次调用挂住超 90s 只结束自己的实例。
$script:R4MyPid = 0
try {
    Add-Type -Namespace WPSR4 -Name U32 -MemberDefinition '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint lpdwProcessId);' -ErrorAction SilentlyContinue
    $hwnd = 0
    try { $hwnd = [int64]$wps.Hwnd } catch { $hwnd = 0 }
    if ($hwnd -ne 0) {
        $pidOut = [uint32]0
        [void][WPSR4.U32]::GetWindowThreadProcessId([IntPtr]$hwnd, [ref]$pidOut)
        if ($pidOut -gt 0) { $script:R4MyPid = [int]$pidOut }
    }
} catch {}
"    本次拉起的 et PID: $script:R4MyPid（只 Quit/结束这一个实例；用户 wps.exe 不动）"

function Invoke-R4Timed($sb, [int]$timeoutMs) {
    $wd = $null
    if ($script:R4MyPid -gt 0) {
        $cmd = "Start-Sleep -Milliseconds $timeoutMs; Stop-Process -Id $($script:R4MyPid) -Force -ErrorAction SilentlyContinue"
        $wd = Start-Process -FilePath 'powershell.exe' -ArgumentList '-NoProfile','-WindowStyle','Hidden','-Command', $cmd -PassThru -WindowStyle Hidden
    }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $r = @{ Ms = -1; Result = $null; Error = ''; Hung = $false }
    try { $r.Result = & $sb } catch { $r.Error = $_.Exception.Message }
    $sw.Stop()
    if ($null -ne $wd) {
        $fired = $wd.HasExited
        try { if (-not $wd.HasExited) { $wd.Kill() } } catch {}
        if ($fired) { $r.Hung = $true }
    }
    $r.Ms = [math]::Round($sw.Elapsed.TotalMilliseconds, 1)
    return $r
}

$engDir = "$base\eng"
New-Item -ItemType Directory -Force -Path $engDir | Out-Null
$rnd = [System.Security.Cryptography.RandomNumberGenerator]::Create()
$b5 = New-Object byte[] 5MB; $rnd.GetBytes($b5); [IO.File]::WriteAllBytes("$engDir\rand5mb.bin", $b5)
$rnd.Dispose()

try {
    # 性能守卫：5MB 新文件插入（直指原文件、不复制）须 < 8s 且非失败（1.5.1 实测 23.3s）
    $perfDir = "$base\perf\proj"
    New-Item -ItemType Directory -Force -Path $perfDir | Out-Null
    $pwb = $wps.Workbooks.Add()
    $pwb.SaveAs("$perfDir\perf.xlsx", 51)   # 勿用 main.xlsx：第 2 节已打开同名工作簿，WPS 会拒存（0x8FE3001F）
    try { $pwb.Activate() } catch {}
    $pcell = $pwb.Worksheets.Item(1).Cells.Item(1, 1)
    $pr = Invoke-R4Timed { $wps.Run('AttachLink_InsertCore', "$engDir\rand5mb.bin", $pcell) } 90000
    "    InsertCore 5MB 耗时 $($pr.Ms) ms（上限 8000 ms）hung=$($pr.Hung) err=$($pr.Error)"
    Check (-not $pr.Hung) 'InsertCore 5MB 未挂起'
    Check ($pr.Ms -ge 0 -and $pr.Ms -lt 8000) "InsertCore 5MB 性能守卫 <8s（实际 $($pr.Ms) ms）"
    $sumLine = "$($pr.Result)".Split("`n")[0]
    Check ($sumLine -notlike '失败：*') "InsertCore 5MB 汇总非失败（实际 [$sumLine]）"
    Check (-not (Test-Path "$perfDir\$attach")) '1.9.3 引用模型：不再复制附件入「附件」夹'
    $paddr = ''
    try { $paddr = [string]$pwb.Worksheets.Item(1).Hyperlinks.Item(1).Address } catch {}
    Check (($paddr -replace '/', '\') -like "$engDir\rand5mb.bin*") ("链接直指原文件（实际：{0}）" -f $paddr)
} catch { Check $false "性能守卫段失败: $($_.Exception.Message.Split("`n")[0])" }

try { foreach ($w in @($wps.Workbooks)) { $w.Saved = $true }; $wps.Quit() } catch {}
Start-Sleep 3
if ($ok) { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue; 'RESULT: PASS（夹具已清理）' } else { 'RESULT: FAIL（夹具保留在 ' + $base + '）' }
