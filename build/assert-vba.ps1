#requires -Version 5.1
<#
.SYNOPSIS
    AttachLink VBA 源码的静态语法闸门：圆括号 / 方括号 / 双引号配对检查。
.DESCRIPTION
    VBA 按需编译：build.ps1 的冒烟自检只调用几个自检函数，别的过程里有语法错误时自检发现不了，
    要到测试或用户点到时才弹「编译错误」框（2026-12-07 第七轮：脚本改写留下 19 处多余的右括号，
    就这样产出了坏构建）。本函数在导入前逐个「逻辑行」核对：去掉注释、拼接续行、剔除字符串内容之后，
    圆括号与方括号的深度不能为负、行尾必须归零；双引号必须成对，字符串不能跨行。
    它挡不住所有语法错误（缺 End If、拼错关键字、标签不存在等），全面覆盖靠 scripts\ 下的测试套件。
.EXAMPLE
    PS> . .\assert-vba.ps1
    PS> Assert-VbaDelimiters .\AttachLink.bas ([IO.File]::ReadAllText((Resolve-Path .\AttachLink.bas).Path, [Text.Encoding]::UTF8))
#>
function Assert-VbaDelimiters {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Text
    )

    $name = [System.IO.Path]::GetFileName($Path)
    $lines = $Text.Replace("`r`n", "`n").Split("`n")
    $buf = New-Object System.Text.StringBuilder
    $bufLine = 0      # 当前逻辑行的起始物理行号
    $checked = 0
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($buf.Length -eq 0) { $bufLine = $i + 1 }
        $c = $lines[$i]
        $inStr = $false
        $k = 0
        while ($k -lt $c.Length) {
            $ch = $c[$k]
            if ($inStr) {
                # 字符串里连续两个双引号是内容里的一个双引号，不是结束
                if ($ch -eq '"') {
                    if ($k + 1 -lt $c.Length -and $c[$k + 1] -eq '"') { $k++ } else { $inStr = $false; [void]$buf.Append('"') }
                }
            } elseif ($ch -eq '"') { $inStr = $true; [void]$buf.Append('"') }
            elseif ($ch -eq "'") { break }                                 # 行注释到此为止
            else { [void]$buf.Append($ch) }
            $k++
        }
        if ($inStr) { throw ("VBA 源码语法问题: {0} 第 {1} 行: 双引号没有配对（字符串不能跨行）: {2}" -f $name, ($i + 1), (Assert-VbaClip $c)) }
        # Rem 注释（旧写法）：从 Rem 到逻辑行末都算注释，后面不能再续行
        $code = [regex]::Replace($buf.ToString(), '(?i)(^|:)\s*Rem\b.*$', '$1')
        if ($code -match '\s_\s*$') {            # 续行（空格 + 下划线结尾）：与下一物理行拼成一条逻辑行
            [void]$buf.Clear()
            [void]$buf.Append($code.Substring(0, $code.Length - 1))
            continue
        }
        Assert-VbaLine $name $bufLine $code
        $checked++
        [void]$buf.Clear()
    }
    if ($buf.Length -gt 0) { Assert-VbaLine $name $bufLine $buf.ToString(); $checked++ }   # 文件在续行中结束
    Write-Verbose ("{0}: {1} 条逻辑行的括号 / 引号配对正常" -f $name, $checked)
}

function Assert-VbaLine([string]$Name, [int]$LineNo, [string]$Code) {
    $paren = 0
    $brack = 0
    foreach ($ch in $Code.ToCharArray()) {
        if ($ch -eq '(') { $paren++ }
        elseif ($ch -eq ')') { $paren-- }
        elseif ($ch -eq '[') { $brack++ }
        elseif ($ch -eq ']') { $brack-- }
        if ($paren -lt 0 -or $brack -lt 0) {
            throw ("VBA 源码语法问题: {0} 第 {1} 行: 右括号提前闭合（多了一个 ')' / ']'，或少了对面的左括号）: {2}" -f $Name, $LineNo, (Assert-VbaClip $Code))
        }
    }
    if ($paren -ne 0 -or $brack -ne 0) {
        throw ("VBA 源码语法问题: {0} 第 {1} 行: 括号没有配对（圆括号差 {2}，方括号差 {3}）: {4}" -f $Name, $LineNo, $paren, $brack, (Assert-VbaClip $Code))
    }
}

function Assert-VbaClip([string]$s) {
    $s = $s.Trim()
    if ($s.Length -gt 100) { $s = $s.Substring(0, 100) + '…' }
    return $s
}
