# =====================================================================
# AttachLink 更新频道核对（发版后用；2026-12-08 起，1.x 与 2.0 两条产品线的更新清单分开之后）
# 用法: powershell -NoProfile -ExecutionPolicy Bypass -File build\verify-channels.ps1
#       可选: -Expect 1.x=1.7.2,2.0=2.0.0               要求某条线的清单正是这个版本（两条线都要核对就用逗号隔开）
#             注意: -Expect 不能写两遍（PowerShell 直接拒绝绑定）；用 -File 调用时命令行上的逗号不会自动拆成数组，
#                   所以下面统一拆一次。
#             -Json                                     末尾多打印一行 JSON 结果
#             -Python <python.exe>                      缺省 C:\Python314\python.exe，没有就找 PATH 里的 python
# 做什么: 联网取两条线的清单并核对（只读，不改任何东西）。取清单用的是安装器里同一段代码
#         （packaging\setup_update.py：直连 → 加速镜像 → GitHub API 末位候选），
#         所以这里能取到 = 安装器能取到。
#         1.x 线: GitHub「最新版」里要有 latest.json，签名可验，属于 1.x 线；「最新版」不能是 2.0 的版本
#         2.0 线: 固定标签 latest-2.0 的版本里要有 latest.json，签名可验，channel = 2.0，主版本号 = 2
# 退出码: 0 = 两条线都通过
#         1 = 有不对（签名 / channel / 主版本号 /「最新版」被 2.0 占了 / 不是预期版本）
#         2 = 有还没发布的（latest-2.0 还不存在或里面没有清单）——没发版时如实报，不误报通过
#         3 = 有取不到的（网络问题，无法判断）或用法错误
# 实际逻辑在 packaging\verify_channels.py（不进安装包）；本文件只是入口。
# =====================================================================
param(
    [string[]]$Expect = @(),
    [switch]$Json,
    [string]$Python = 'C:\Python314\python.exe'
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# -File 调用时命令行上的逗号不会被 PowerShell 拆成数组（整串当成一个值），这里统一拆开；
# 同名参数写两遍（-Expect a -Expect b）会被 PowerShell 直接拒绝绑定，所以多条线只能用逗号形式。
$Expect = @($Expect | ForEach-Object { $_ -split ',' } | Where-Object { $_ })

$root = Split-Path -Parent $PSScriptRoot
$script = Join-Path $root 'packaging\verify_channels.py'
if (-not (Test-Path $script)) { Write-Host "未找到 $script"; exit 3 }

if (-not (Test-Path $Python)) {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if (-not $cmd) { Write-Host "找不到 Python（$Python 不存在，PATH 里也没有 python）"; exit 3 }
    $Python = $cmd.Source
}

$pyArgs = @('-X', 'utf8', $script)
foreach ($e in $Expect) { $pyArgs += @('--expect', $e) }
if ($Json) { $pyArgs += '--json' }

& $Python @pyArgs
$code = $LASTEXITCODE
if ($null -eq $code) { $code = 3 }
exit $code
