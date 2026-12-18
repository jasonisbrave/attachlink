# elevated-capture.ps1 —— 提权侧执行包装器（固定操作 + 结构化请求）
# 职责：只运行固定的 build\install-elevated.ps1，把全部输出捕获到日志文件，退出码透传；
#       目标脚本抛出终止错误时，把「[异常] 消息 + 出错的文件与行号」追加进日志。
# 不再接受任意目标路径，也不再解析按空白拆分的 TargetArgs。
param(
    [Parameter(Mandatory = $true)][ValidateSet('InstallMachine', 'UninstallMachine')][string]$Operation,
    [Parameter(Mandatory = $true)][string]$RequestPath,
    [Parameter(Mandatory = $true)][string]$Log,
    [Parameter(Mandatory = $true)][string]$OperationId
)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$code = 0
try {
    $target = Join-Path $PSScriptRoot 'build\install-elevated.ps1'
    if (-not (Test-Path -LiteralPath $target -PathType Leaf)) {
        throw "未找到固定的机器级安装脚本：$target"
    }
    & $target -Operation $Operation -RequestPath $RequestPath -OperationId $OperationId *>&1 |
        ForEach-Object { "$_" } | Out-File -FilePath $Log -Encoding UTF8
    $code = $LASTEXITCODE
} catch {
    "[异常] $($_.Exception.Message)" | Out-File -FilePath $Log -Encoding UTF8 -Append
    if ($_.InvocationInfo -and ($_.InvocationInfo.ScriptName -or $_.InvocationInfo.ScriptLineNumber -gt 0)) {
        "[异常] 位置：$($_.InvocationInfo.ScriptName) 行 $($_.InvocationInfo.ScriptLineNumber)" |
            Out-File -FilePath $Log -Encoding UTF8 -Append
    }
    if (-not $code) { $code = 1 }
}
if (-not (Test-Path -LiteralPath $Log)) {
    '' | Out-File -FilePath $Log -Encoding UTF8
}
exit $code
