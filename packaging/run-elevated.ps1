# run-elevated.ps1 —— 提权桥（固定操作 + 结构化请求，不是通用提权器）
# 用法: powershell -File run-elevated.ps1 -Operation InstallMachine|UninstallMachine -RequestPath <request.json> -OperationId <id>
# 只允许 InstallMachine / UninstallMachine 两个操作；请求文件由安装器写在当前用户 %TEMP%\AttachLinkReq-* 下。
# 退出码：0 = 提权进程成功；1223 = 用户取消 UAC；4 = 请求/桥接失败或提权进程无法启动。
param(
    [Parameter(Mandatory = $true)][ValidateSet('InstallMachine', 'UninstallMachine')][string]$Operation,
    [Parameter(Mandatory = $true)][string]$RequestPath,
    [Parameter(Mandatory = $true)][string]$OperationId
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

function Quote-Arg([string]$Value) {
    return '"' + ($Value -replace '"', '\"') + '"'
}

if ($OperationId -notmatch '^[A-Za-z0-9_-]{1,80}$') {
    Write-Output 'run-elevated: OperationId 不合法'
    exit 4
}

$tempRoot = ''
try { $tempRoot = [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') } catch { $tempRoot = '' }
$reqFull = ''
try { $reqFull = [IO.Path]::GetFullPath($RequestPath) } catch { $reqFull = '' }
if (-not $tempRoot -or -not $reqFull -or
    -not $reqFull.StartsWith($tempRoot + '\', [StringComparison]::OrdinalIgnoreCase)) {
    Write-Output 'run-elevated: 请求文件不在当前用户的临时目录内'
    exit 4
}
if (-not (Test-Path -LiteralPath $reqFull -PathType Leaf)) {
    Write-Output "run-elevated: 找不到请求文件 $reqFull"
    exit 4
}
if ((Split-Path -Leaf (Split-Path -Parent $reqFull)) -notlike 'AttachLinkReq-*') {
    Write-Output 'run-elevated: 请求文件不在本次安装器创建的请求目录内'
    exit 4
}
try {
    $req = Get-Content -Raw -Encoding UTF8 -LiteralPath $reqFull | ConvertFrom-Json -ErrorAction Stop
} catch {
    Write-Output "run-elevated: 请求文件无法解析 - $($_.Exception.Message)"
    exit 4
}
if ([string]$req.operation -ne $Operation -or [string]$req.operation_id -ne $OperationId) {
    Write-Output 'run-elevated: 请求文件的操作或操作 ID 与命令行不一致'
    exit 4
}

$capture = Join-Path $PSScriptRoot 'elevated-capture.ps1'
if (-not (Test-Path -LiteralPath $capture)) {
    Write-Output "run-elevated: 找不到 $capture"
    exit 4
}
$psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
if (-not (Test-Path -LiteralPath $psExe)) {
    Write-Output "run-elevated: 找不到系统 Windows PowerShell 5.1：$psExe"
    exit 4
}

$log = Join-Path $tempRoot ("AttachLinkSetup_elevated_" + $OperationId + ".log")
Remove-Item -LiteralPath $log -Force -ErrorAction SilentlyContinue
$argLine = ('-NoProfile -ExecutionPolicy Bypass -File {0} -Operation {1} -RequestPath {2} -Log {3} -OperationId {4}' -f `
        (Quote-Arg $capture), $Operation, (Quote-Arg $reqFull), (Quote-Arg $log), $OperationId)
try {
    $p = Start-Process -FilePath $psExe -Verb RunAs -Wait -PassThru -WindowStyle Hidden -ArgumentList $argLine
} catch {
    $native = 0
    try { $native = [int]$_.Exception.NativeErrorCode } catch {}
    $msg = ''
    try { $msg = [string]$_.Exception.Message } catch {}
    if ($native -eq 1223 -or $msg -match 'canceled by the user|cancelled by the user|被用户取消') {
        Write-Output 'run-elevated: UAC 被用户取消'
        exit 1223
    }
    Write-Output ("run-elevated: 提权进程无法启动 - " + $msg)
    exit 4
}
if (Test-Path -LiteralPath $log) {
    Get-Content -LiteralPath $log -Encoding UTF8 | ForEach-Object { Write-Output $_ }
    Remove-Item -LiteralPath $log -Force -ErrorAction SilentlyContinue
} else {
    Write-Output "run-elevated: 提权进程已运行（退出码 $($p.ExitCode)）但未产生日志"
}
exit $p.ExitCode
