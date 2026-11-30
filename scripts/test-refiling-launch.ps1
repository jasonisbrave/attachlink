# =====================================================================
# AttachLink v1.8.0「归档（Re-Filing）」回归：定位已安装的 Re-Filing、拼命令行、菜单项
# 只读目录、不启动任何程序（真实拉起由维护者在可见实例里验证）。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File test-refiling-launch.ps1
# 期望末行：RESULT: PASS
# 注意：含中文，必须 UTF-8 with BOM。
# =====================================================================
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$base = Join-Path $env:TEMP 'opencode\refilingtest'
$dirA = "$base\A"
$dirB = "$base\B"
$xlam = Join-Path $PSScriptRoot '..\dist\AttachLink.xlam'
$basSrc = Join-Path $PSScriptRoot '..\src\AttachLink.bas'

Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $dirA, $dirB | Out-Null
# 安装目录里的典型内容：几个版本并存（自更新不清理）、无关程序、同名前缀但没有连字符的文件、说明文件
foreach ($n in 'Re-Filing_v0.1.0.exe', 'Re-Filing_v0.1.10.exe', 'Re-Filing_v0.2.0.exe', 're-filing_v0.1.9.exe', 'other.exe', 'ReFiling_v9.9.9.exe', 'Re-Filing_readme.txt') {
    Set-Content (Join-Path $dirA $n) -Value 'x' -NoNewline
}
Set-Content "$dirB\Re-Filing.exe" -Value 'x' -NoNewline

$ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; "FAIL: $label" } else { "pass: $label" } }

$xl = $null
$killer = $null
$sentinel = "$base\done.flag"
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    Add-Type -Namespace WP -Name U32d -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
    $procId = 0
    [void][WP.U32d]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    # 超时兜底：3 分钟后脚本仍未结束（COM 卡死在模态框）→ 按 PID 结束本实例
    $killer = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-Command', `
        "Start-Sleep -Seconds 180; if (-not (Test-Path '$sentinel')) { Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue }"
    $null = $xl.Workbooks.Open($xlam)                  # 第一时间装载 dist 副本（防常驻看门狗抢装）
    $null = $xl.Run('AttachLink_Initialize')           # v1.6.4：显式初始化
    $xl.DisplayAlerts = $false

    '--- 0) 版本 ---'
    $ver = [string]$xl.Run('AttachLink_GetVersion')
    $expectVer = [regex]::Match([IO.File]::ReadAllText($basSrc, [Text.Encoding]::UTF8), 'ATTACHLINK_VERSION As String = "([0-9.]+)"').Groups[1].Value
    Check ($ver -eq '1.8.1' -and $expectVer -eq '1.8.1') "GetVersion=1.8.1（实际 $ver，源码 $expectVer）"

    '--- 1) 定位 Re-Filing：取版本最高的 Re-Filing*.exe ---'
    $r = [string]$xl.Run('AttachLink_ReFilingExe', "$base\no-such-dir")
    Check ($r -eq '') "目录不存在 → 空（实际：$r）"
    $r = [string]$xl.Run('AttachLink_ReFilingExe', $dirA)
    Check ($r -ceq "$dirA\Re-Filing_v0.2.0.exe") "多版本并存取最高（实际：$r）"
    Remove-Item "$dirA\Re-Filing_v0.2.0.exe"
    $r = [string]$xl.Run('AttachLink_ReFilingExe', $dirA)
    Check ($r -ceq "$dirA\Re-Filing_v0.1.10.exe") "0.1.10 高于 0.1.9 与 0.1.0（按数值比，不是按字符串）（实际：$r）"
    Remove-Item "$dirA\Re-Filing_v0.1.10.exe"
    $r = [string]$xl.Run('AttachLink_ReFilingExe', $dirA)
    Check ($r -ceq "$dirA\re-filing_v0.1.9.exe") "前缀不分大小写（Windows 文件名）（实际：$r）"
    Remove-Item "$dirA\re-filing_v0.1.9.exe"
    $r = [string]$xl.Run('AttachLink_ReFilingExe', $dirA)
    Check ($r -ceq "$dirA\Re-Filing_v0.1.0.exe") "忽略没有连字符的同名前缀、无关程序与说明文件（实际：$r）"
    $r = [string]$xl.Run('AttachLink_ReFilingExe', $dirB)
    Check ($r -ceq "$dirB\Re-Filing.exe") "只有不带版本号的文件时也认（实际：$r）"
    Set-Content "$dirB\Re-Filing_v0.0.1.exe" -Value 'x' -NoNewline
    $r = [string]$xl.Run('AttachLink_ReFilingExe', $dirB)
    Check ($r -ceq "$dirB\Re-Filing_v0.0.1.exe") "带版本号的优先于不带的（实际：$r）"

    '--- 2) 命令行：两个参数各自加引号（目录含空格与中文）；没装返回空 ---'
    $cmd = [string]$xl.Run('AttachLink_ReFilingLaunchCmd', 'C:\有 空格\财报底稿', $dirA)
    Check ($cmd -ceq ('"' + $dirA + '\Re-Filing_v0.1.0.exe" "C:\有 空格\财报底稿"')) "命令行 = ""exe"" ""目录""（实际：$cmd）"
    $cmd = [string]$xl.Run('AttachLink_ReFilingLaunchCmd', 'C:\x', "$base\no-such-dir")
    Check ($cmd -eq '') "没装 Re-Filing → 空（实际：$cmd）"

    '--- 3) 右键菜单：「归档（Re-Filing）」在第四项，「归档迁移（批量）」已移除 ---'
    $ctrls = @($xl.CommandBars.Item('Cell').Controls)
    $hit = @($ctrls | Where-Object { [string]$_.Caption -eq '归档（Re-Filing）' })
    $oaNow = if ($hit.Count -gt 0) { [string]$hit[0].OnAction } else { '<无此项>' }
    Check ($hit.Count -eq 1 -and $oaNow -like '*AttachLink_ArchiveWithReFiling') "「归档（Re-Filing）」→ AttachLink_ArchiveWithReFiling（命中 $($hit.Count) 项，OnAction=$oaNow）"
    Check (@($ctrls | Where-Object { [string]$_.Caption -eq '归档迁移（批量）' }).Count -eq 0) '「归档迁移（批量）」不在菜单'
    Check (@($ctrls | Where-Object { [string]$_.Caption -eq '附件管理' }).Count -eq 1) '「附件管理」仍在'

    '--- 4) 本机真实安装目录（信息行，不作断言：取决于是否已部署 1.8.0 安装包） ---'
    "    本机 Re-Filing：$([string]$xl.Run('AttachLink_ReFilingExe'))"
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
