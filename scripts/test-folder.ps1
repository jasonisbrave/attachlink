# =====================================================================
# AttachLink 文件夹引用回归（v1.9.3）
# ---------------------------------------------------------------------
# 1.9.3 轻量版：插入文件夹引用不再复制文件夹、不建「附件」夹、不写台账/审计日志，
# 链接直指原文件夹。清单/体检（BuildIndex）、LedgerRegister 幂等断言随功能移除而删除。
#   1. InsertFolderCore：链接指向原文件夹绝对路径；不复制子目录；不创建「附件」夹
#   2. 路径守卫：根目录拒绝；工作簿文件夹内的自引用拒绝；文件夹名含 # 拒绝
#   3. 单元格右键菜单已取消（2.0）：Cell 命令栏上没有 AttachLink 菜单项，只有看门狗用的不可见在位标记；
#      「插入文件夹引用」的入口只在功能区
#   4. 汇总弹窗只在第一次成功插入时出现（2026-12-10 用户反馈）：之后静默插入；失败与「失败 」提醒照弹
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-folder.ps1
# 期望末行 RESULT: PASS；退出码 0 = 通过，1 = 有失败
# 红线：只结束自己拉起的实例；不触碰已安装加载项；不启动 Re-Filing*.exe。
# 编码：含中文，必须保存为 UTF-8 with BOM（WORKLOG 根因 #11）。
# =====================================================================
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$repo = Split-Path -Parent $PSScriptRoot
$xlam = Join-Path $repo 'dist\AttachLink.xlam'
$base = Join-Path $env:TEMP ('opencode\foldertest_' + [guid]::NewGuid().ToString('N'))

$script:ok = $true
function Check($cond, $label) { if (-not $cond) { $script:ok = $false; Write-Host "FAIL: $label" } else { Write-Host "pass: $label" } }
function Release-Com($obj) {
    if ($null -eq $obj) { return }
    try { while ([System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) -gt 0) { } } catch {}
}
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class FG { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }'
function Start-Guard([uint32]$ProcId, [int]$Seconds) {
    if ($ProcId -eq 0) { return $null }
    $cmd = "Start-Sleep -Seconds $Seconds; if (Get-Process -Id $ProcId -ErrorAction SilentlyContinue) { Stop-Process -Id $ProcId -Force -ErrorAction SilentlyContinue }"
    return Start-Process -FilePath 'powershell.exe' -ArgumentList '-NoProfile', '-WindowStyle', 'Hidden', '-Command', $cmd -PassThru -WindowStyle Hidden
}
function Wait-Exit([uint32]$ProcId, [int]$Seconds) {
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        if (-not (Get-Process -Id $ProcId -ErrorAction SilentlyContinue)) { return $true }
        Start-Sleep -Seconds 1
    }
    return $false
}
function Save-AllWorkbooks($wbs) {
    $n = 0
    try { $n = [int]$wbs.Count } catch { $n = 0 }
    for ($i = 1; $i -le $n; $i++) {
        $w = $null
        try { $w = $wbs.Item($i); $w.Saved = $true } catch {} finally { Release-Com $w }
    }
}

# 夹具：源文件夹（含子目录），工作簿目录
$srcRoot = Join-Path $base 'src\合同扫描件'
$subDir  = Join-Path $srcRoot '2023'
New-Item -ItemType Directory -Force -Path $subDir | Out-Null
Set-Content -LiteralPath (Join-Path $srcRoot '购销合同.pdf') -Value 'pdf'
Set-Content -LiteralPath (Join-Path $subDir '发票.pdf') -Value 'pdf'
$wbDir  = Join-Path $base 'proj'
New-Item -ItemType Directory -Force -Path $wbDir | Out-Null
$attDir = Join-Path $wbDir ([string]([char]0x9644 + [char]0x4EF6))

$xl = $null; $wb = $null; $ws = $null; $guard = $null
$procId = [uint32]0
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    [void][FG]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)
    $guard = Start-Guard $procId 600
    $null = $xl.Workbooks.Open($xlam)
    $null = $xl.Run('AttachLink_Initialize')

    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $wb.SaveAs((Join-Path $wbDir 'main.xlsx'), 51)

    '=== 1. InsertFolderCore：校验通过并返回摘要；1.9.3 引用模型不复制 ==='
    # 注：1.9.3 的 InsertFolderCoreInner 只做校验并返回摘要（不写超链接；写链接在 UI 路径
    # AttachLink_InsertFolder 里）。Core 不写链接是否为预期行为已记入报告，待编排者裁决。
    $summary = [string]$xl.Run('AttachLink_InsertFolderCore', $srcRoot)
    Check ($summary -notlike '失败：*') ("插入文件夹引用成功（实际：{0}）" -f (($summary -split "`r?`n")[0]))
    Check ($summary -like ('*' + $srcRoot + '*')) ('摘要中链接指向原文件夹绝对路径')
    Check (-not (Test-Path $attDir)) '不再创建「附件」文件夹'
    Check (-not (Test-Path (Join-Path $attDir '2023'))) '不复制子目录到工作簿一侧'
    Check (-not (Test-Path (Join-Path $wbDir '合同扫描件'))) '不把源文件夹整体复制进工作簿文件夹'

    '=== 2. 路径守卫 ==='
    $r1 = [string]$xl.Run('AttachLink_InsertFolderCore', 'C:\')
    Check ($r1 -like '失败：*根目录*') ("根目录被拒绝（实际：{0}）" -f $r1)
    New-Item -ItemType Directory -Force -Path $attDir | Out-Null
    $r2 = [string]$xl.Run('AttachLink_InsertFolderCore', $attDir)
    Check ($r2 -like '失败：*已位于*') ("工作簿文件夹内的自引用被拒绝（实际：{0}）" -f $r2)
    $hashDir = Join-Path $base ('src\#夹名')
    New-Item -ItemType Directory -Force -Path $hashDir | Out-Null
    $r3 = [string]$xl.Run('AttachLink_InsertFolderCore', $hashDir)
    Check ($r3 -like '失败：*#*') ("文件夹名含 # 被拒绝（实际：{0}）" -f $r3)

    '=== 3. 右键菜单已取消：Cell 命令栏上没有 AttachLink 菜单项，只有看门狗用的不可见在位标记 ==='
    $caps = @()
    $bar = $null; $ctrls = $null
    try {
        $bar = $xl.CommandBars.Item('Cell')
        $ctrls = $bar.Controls
        for ($i = 1; $i -le [int]$ctrls.Count; $i++) {
            $c = $null
            try { $c = $ctrls.Item($i); if ([string]$c.Tag -eq 'AttachLinkCtx') { $caps += ,@([string]$c.Caption, [string]$c.OnAction, [int]$c.Type, [bool]$c.Visible) } } finally { Release-Com $c }
        }
    } finally { Release-Com $ctrls; Release-Com $bar }
    Check ($caps.Count -eq 1) ("带 AttachLinkCtx 标签的控件恰好 1 个（在位标记；实际 {0} 个）" -f $caps.Count)
    Check ($caps.Count -eq 1 -and -not $caps[0][3] -and $caps[0][1] -eq '' -and $caps[0][0] -eq '') ('在位标记不可见、没有 OnAction、没有标题（实际：Visible={0} OnAction=[{1}] Caption=[{2}]）' -f $caps[0][3], $caps[0][1], $caps[0][0])
    $folderItem = @($caps | Where-Object { [string]$_[1] -like '*AttachLink_InsertFolder*' })
    Check ($folderItem.Count -eq 0) 'Cell 命令栏上不再有「插入文件夹引用」菜单项（入口只在功能区）'

    '=== 4. 汇总弹窗只在第一次成功插入时出现（2026-12-10 用户反馈：第一次弹窗就行了）==='
    $basText = [IO.File]::ReadAllText((Join-Path $repo 'src\AttachLink.bas'), [Text.Encoding]::UTF8)
    Check ($basText -match 'If InStr\(summary, "失败 "\) > 0 Or Not HintSeen\("FolderRefInsert"\)') '汇总弹窗有「第一次」闸门：已看过就静默插入，带「失败 」的照弹'
    Check ($basText -match 'ElseIf Not HintSeen\("InsertLinks"\)') '附件链接的汇总同样只在第一次弹出（2026-12-11：切换工作簿后仍会弹框提示）'
    Check ($basText -match 'MarkHintSeen "InsertLinks"') '附件链接的「已看过」也记在 HKCU 的 AttachLink\Hints 下'
    Check ($basText -match 'SaveSetting "AttachLink", "Hints", hintName, "1"') '「已看过」记在 HKCU 的 AttachLink\Hints 下（跨 Excel 会话有效）'
    Check ($basText -match 'Left\$\(summary, 3\) = "失败："') '真正的失败每次弹（vbCritical），不被闸门吞掉'
    Check ($basText -match 'Private Function HintSeen\(' -and $basText -match 'Private Sub MarkHintSeen\(') '两个标记过程是 Private（不增加公开入口）'

    try { $wb.Saved = $true; $wb.Close($false) } catch {}
    Release-Com $wb; $wb = $null
    Release-Com $ws; $ws = $null
} catch {
    Check $false ("执行异常: " + $_.Exception.Message.Split("`n")[0])
} finally {
    if ($null -ne $guard) { try { if (-not $guard.HasExited) { $guard.Kill() } } catch {} }
    if ($null -ne $xl) { try { Save-AllWorkbooks $xl.Workbooks } catch {}; try { $xl.Quit() } catch {} }
    Release-Com $xl
    if ($procId -gt 0) {
        $exited = Wait-Exit $procId 30
        if (-not $exited) { try { Stop-Process -Id $procId -Force } catch {}; Write-Host "    已清理残留测试实例 pid=$procId" }
    }
    Start-Sleep -Seconds 1
    try { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue } catch {}
}
Write-Host ("RESULT: " + $(if ($script:ok) { 'PASS' } else { 'FAIL' }))
if ($script:ok) { exit 0 } else { exit 1 }
