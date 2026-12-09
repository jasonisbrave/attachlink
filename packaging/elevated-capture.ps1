# elevated-capture.ps1 —— 提权侧执行包装器（由 run-elevated.ps1 经 UAC 以管理员调用）
# 职责：运行目标脚本一次，把全部输出捕获到日志文件，退出码透传；
#       目标脚本抛出终止错误时，把「[异常] 消息 + 出错的文件与行号」追加进日志（否则日志里
#       只有出错前的输出，提权侧失败原因排查不到），退出码保持非 0。
# 注意：参数值里不能有空格和引号——TargetArgs 按空白拆记号；引号只认整个记号被一对引号
#       包住的情况，记号以引号开头却不以引号结尾（值里有空格被切开）会直接报错退出。
param(
    [Parameter(Mandatory = $true)][string]$Target,
    [string]$TargetArgs = '',
    [Parameter(Mandatory = $true)][string]$Log
)
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$code = 0
try {
    if ($TargetArgs) {
        # 2026-12-08 修复：把参数行按空白拆成记号——「- 开头」的记号按参数名（开关 / 参数）绑定，
        # 其余按位置参数传。原先整串作为一个位置参数传递，install-elevated.ps1 的「-Uninstall」
        # 会被按位置绑到 $WatchdogParentFilter 并写进 watchdog.conf 的 ParentAllowlist=
        # （/uninstall-elevated 实机复现：看门狗从此不附着任何 Excel）。带引号的值去掉外层引号。
        $tokens = @($TargetArgs -split '\s+' | Where-Object { $_ })
        # 引号没闭合的记号（以 " 开头却不以 " 结尾）说明值里有空格被按空白切开了；
        # 与其静默错绑，不如直接报错（外层 catch 写 [异常] 行）。放在拆分循环之前，值记号也一并覆盖。
        foreach ($tok in $tokens) {
            if ($tok.StartsWith('"') -and -not $tok.EndsWith('"')) {
                throw ('TargetArgs 里有带空格的引号值，本包装器按空白拆参数、不支持这种写法：' + $tok)
            }
        }
        $named = @{}
        $positional = @()
        for ($i = 0; $i -lt $tokens.Count; $i++) {
            $tok = $tokens[$i]
            if ($tok.StartsWith('-')) {
                $name = $tok.TrimStart('-')
                if ($i + 1 -lt $tokens.Count -and -not ($tokens[$i + 1].StartsWith('-'))) {
                    $val = $tokens[$i + 1]
                    if ($val.Length -ge 2 -and $val.StartsWith('"') -and $val.EndsWith('"')) { $val = $val.Substring(1, $val.Length - 2) }
                    $named[$name] = $val
                    $i++
                } else {
                    $named[$name] = $true
                }
            } else {
                if ($tok.Length -ge 2 -and $tok.StartsWith('"') -and $tok.EndsWith('"')) { $tok = $tok.Substring(1, $tok.Length - 2) }
                $positional += $tok
            }
        }
        & $Target @named @positional *>&1 | ForEach-Object { "$_" } | Out-File -FilePath $Log -Encoding UTF8
    } else {
        & $Target *>&1 | ForEach-Object { "$_" } | Out-File -FilePath $Log -Encoding UTF8
    }
    $code = $LASTEXITCODE
} catch {
    "[异常] $($_.Exception.Message)" | Out-File -FilePath $Log -Encoding UTF8 -Append
    if ($_.InvocationInfo -and ($_.InvocationInfo.ScriptName -or $_.InvocationInfo.ScriptLineNumber -gt 0)) {
        "[异常] 位置：$($_.InvocationInfo.ScriptName) 行 $($_.InvocationInfo.ScriptLineNumber)" |
            Out-File -FilePath $Log -Encoding UTF8 -Append
    }
    if (-not $code) { $code = 1 }
}
exit $code
