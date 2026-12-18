# =====================================================================
# AttachLink.xlam 一键构建脚本
# 用法: powershell -ExecutionPolicy Bypass -File build.ps1
# 产物: ..\dist\AttachLink.xlam、..\dist\AttachLink.WatchdogLauncher.exe（看门狗的无窗口启动器，由 make-launcher.ps1 产出）
#       与 ..\dist\AttachLink.Watchdog.exe（.NET 看门狗，由 make-watchdog.ps1 产出）、dist\AttachLinkHelp.html
# 说明:
#   - 临时开启「信任访问 VBA 工程对象模型」(AccessVBOM)：在 try 内进行，
#     任何异常都会走 finally 还原；支持 Office 2010(14.0)~2016+(16.0)
#   - .bas 源码按 UTF-8 读取，自动转为系统 ANSI（GBK）后导入，中文不乱码；
#     ThisWorkbook 代码经 AddFromString 以 COM BSTR(UTF-16) 直传 VBE，无需转码
#   - 2.0 顶部功能区：标准模块 AttachLinkRibbon.bas、AttachLinkCellRef.bas 与主模块一起导入；
#     保存后由 inject-ribbon.ps1 把 src\ribbon\customUI.xml 注入产物（幂等，已注入会先换掉）
#   - 2.0 第八轮（2026-12-08）新增标准模块 AttachLinkUpdate.bas（最右「更新」/「关于」组：检查更新 / 使用帮助），与上面一起导入
#   - 2026-12-15 新增标准模块 AttachLinkHelp.bas 与帮助弹框窗体 frmAttachLinkHelp（build\add-help-form.ps1 创建）
#   - 导入前先过静态语法闸门 build\assert-vba.ps1：逐个逻辑行核对括号 / 方括号 / 双引号是否配对
#   - 构建完成后重新打开产物：核对模块都在，再调用自检函数。注意 VBA 按需编译——自检只覆盖被调用的
#     过程及其调用链，别的过程里有语法错误要靠 scripts\ 下的测试套件（隐藏实例）发现；开可见实例取证前先跑测试
# =====================================================================
param(
    [string]$OutputDir = (Join-Path $PSScriptRoot '..\dist')
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$srcBas = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
$srcTw  = Join-Path $PSScriptRoot '..\src\AttachLink.ThisWorkbook.vba'
$srcRibbonXml = Join-Path $PSScriptRoot '..\src\ribbon\customUI.xml'
$srcHelp = Join-Path $PSScriptRoot '..\help\AttachLinkHelp.html'
if (-not (Test-Path $srcHelp)) { throw "找不到离线帮助手册: $srcHelp" }
$srcHelpFormCode = Join-Path $PSScriptRoot '..\src\AttachLinkHelpForm.vba'
if (-not (Test-Path $srcHelpFormCode)) { throw "找不到帮助窗体代码: $srcHelpFormCode" }
# 2.0 新增的标准模块（功能区回调、引用选定单元格、更新/关于入口、帮助弹框数据）；顺序即导入顺序
$srcRibbonModules = @('AttachLinkRibbon.bas', 'AttachLinkCellRef.bas', 'AttachLinkUpdate.bas', 'AttachLinkHelp.bas') | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" }
# 2.0 第四轮新增的类模块（拾取中的 SelectionChange 监听）。VBE 的 Import 只有在文件带导出头
# （VERSION 1.0 CLASS / BEGIN / MultiUse / END）且换行为 CRLF 时才把它认成类模块，否则会静默导入成标准模块，
# 类里的 WithEvents 随即变成编译错误——下面转换时按此处理并核对
$srcClasses = @('AttachLinkPickListener.cls') | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" }
if (-not (Test-Path $srcBas)) { throw "找不到源码: $srcBas" }
if (-not (Test-Path $srcTw))  { throw "找不到源码: $srcTw" }
if (-not (Test-Path $srcRibbonXml)) { throw "找不到功能区标记: $srcRibbonXml" }
foreach ($m in $srcRibbonModules) { if (-not (Test-Path $m)) { throw "找不到源码: $m" } }
foreach ($c in $srcClasses) { if (-not (Test-Path $c)) { throw "找不到源码: $c" } }

# ---- 静态语法闸门（2026-12-07）：导入前核对每个 VBA 源文件的括号 / 方括号 / 双引号配对 ----
# VBA 按需编译，下面的冒烟自检只调用几个自检函数，别的过程里的语法错误要到测试或用户点到时才暴露；
# 这一步挡不住所有语法错误，但挡得住脚本改写最常见的「括号多打 / 少打」（说明见 assert-vba.ps1）
. (Join-Path $PSScriptRoot 'assert-vba.ps1')
. (Join-Path $PSScriptRoot 'add-help-form.ps1')
$vbaSources = @($srcBas, $srcTw) + @($srcRibbonModules) + @($srcClasses) + @($srcHelpFormCode)
foreach ($vbaSrc in $vbaSources) {
    Assert-VbaDelimiters $vbaSrc ([System.IO.File]::ReadAllText($vbaSrc, [System.Text.Encoding]::UTF8))
}
Write-Host "静态语法闸门通过: $($vbaSources.Count) 个 VBA 源文件的括号 / 引号配对正常。"

$OutputDir = [System.IO.Path]::GetFullPath($OutputDir)
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
$outXlam = Join-Path $OutputDir 'AttachLink.xlam'

# 读取源码（UTF-8）；.bas 需转系统 ANSI——VBA IDE 导入要求 ANSI，中文系统即 GBK
# （历史说明：曾在此编译 COM 引导器 AttachLinkShim.dll，该路线已废弃，源码归档于
#   src\AttachLinkShim.cs，装载职责改由 scripts\watchdog.ps1 外部看门狗承担）
$codeBas = [System.IO.File]::ReadAllText($srcBas, [System.Text.Encoding]::UTF8)
$codeTw  = [System.IO.File]::ReadAllText($srcTw,  [System.Text.Encoding]::UTF8)
$tempBas = Join-Path $env:TEMP 'AttachLink_build.bas'
[System.IO.File]::WriteAllText($tempBas, $codeBas, [System.Text.Encoding]::GetEncoding(0))

# 2.0 的两个标准模块同样 UTF-8 -> 系统 ANSI；转码后逐字回读核对，
# 源码里一旦出现 GBK 之外的字符（导入后会变成问号），在这里直接报错而不是带病产出
$ansi = [System.Text.Encoding]::GetEncoding(0)
$tempModules = @()
foreach ($m in $srcRibbonModules) {
    $text = [System.IO.File]::ReadAllText($m, [System.Text.Encoding]::UTF8)
    $back = $ansi.GetString($ansi.GetBytes($text))
    if ($back -ne $text) { throw "源码含系统 ANSI(GBK) 无法编码的字符，导入后会变成问号，请改写该字符: $m" }
    $tmp = Join-Path $env:TEMP ('AttachLink_build_' + [System.IO.Path]::GetFileName($m))
    [System.IO.File]::WriteAllText($tmp, $text, $ansi)
    $tempModules += $tmp
}

# 类模块同样 UTF-8 -> 系统 ANSI，另加两条：换行统一成 CRLF、核对导出头的前两行
# （见上面 $srcClasses 处的说明）
$tempClasses = @()
foreach ($c in $srcClasses) {
    $text = [System.IO.File]::ReadAllText($c, [System.Text.Encoding]::UTF8)
    $text = $text -replace "`r`n", "`n"
    $text = $text -replace "`n", "`r`n"
    if (-not $text.StartsWith("VERSION 1.0 CLASS`r`nBEGIN`r`n")) { throw "类模块缺少导出头（VERSION 1.0 CLASS / BEGIN）: $c" }
    if (-not $text.EndsWith("End Sub`r`n")) { throw "类模块结尾不是 End Sub + 换行: $c" }
    $back = $ansi.GetString($ansi.GetBytes($text))
    if ($back -ne $text) { throw "源码含系统 ANSI(GBK) 无法编码的字符，导入后会变成问号，请改写该字符: $c" }
    $tmp = Join-Path $env:TEMP ('AttachLink_build_' + [System.IO.Path]::GetFileName($c))
    [System.IO.File]::WriteAllText($tmp, $text, $ansi)
    $tempClasses += $tmp
}

$excel = $null
$touched = @()
try {
    # ---- 临时开启 AccessVBOM（记录原值，finally 中还原）----
    foreach ($ver in @('16.0', '15.0', '14.0')) {
        $key = "HKCU:\Software\Microsoft\Office\$ver\Excel\Security"
        if (Test-Path $key) {
            $saved = $null
            try { $saved = (Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction Stop).AccessVBOM } catch {}
            Set-ItemProperty -Path $key -Name AccessVBOM -Value 1 -Type DWORD
            $touched += ,@($key, $saved)
            Write-Host ("AccessVBOM 原始状态[{0}]: {1}" -f $key, $(if ($null -ne $saved) { $saved } else { '未设置' }))
        }
    }
    if ($touched.Count -eq 0) {
        # HKCU 无记录时按已安装的 Office 探测主版本；确实没有 Excel 则直接报错
        $detected = $null
        foreach ($ver in @('16.0', '15.0', '14.0')) {
            if (Test-Path "HKLM:\Software\Microsoft\Office\$ver\Excel") { $detected = $ver; break }
        }
        if (-not $detected) {
            foreach ($ver in @('16.0', '15.0', '14.0')) {
                if (Test-Path "HKLM:\Software\Wow6432Node\Microsoft\Office\$ver\Excel") { $detected = $ver; break }
            }
        }
        if (-not $detected) { throw '未检测到已安装的桌面版 Excel，无法构建。' }
        $key = "HKCU:\Software\Microsoft\Office\$detected\Excel\Security"
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -Path $key -Name AccessVBOM -Value 1 -Type DWORD
        $touched += ,@($key, $null)
        Write-Host ("AccessVBOM 原始状态[{0}]: 未设置（按已装 Office {1} 新建键）" -f $key, $detected)
    }

    # ---- 组装加载项工程 ----
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Add()
    $vbproj = $wb.VBProject
    [void]$vbproj.VBComponents.Import($tempBas)
    foreach ($tmp in $tempClasses) { [void]$vbproj.VBComponents.Import($tmp) }   # 先类模块，再标准模块
    foreach ($tmp in $tempModules) { [void]$vbproj.VBComponents.Import($tmp) }
    $twComp = $vbproj.VBComponents.Item('ThisWorkbook')
    [void]$twComp.CodeModule.AddFromString($codeTw)
    # 帮助弹框窗体（控件布局 + 事件代码）
    [void](Add-AttachLinkHelpForm -VBProject $vbproj -Root (Split-Path -Parent $PSScriptRoot))

    if (Test-Path $outXlam) { Remove-Item $outXlam -Force }
    $wb.SaveAs($outXlam, 55)   # 55 = xlOpenXMLAddIn（.xlam 格式；18 才是老式 .xla 的 xlAddIn）
    $wb.Close($false)

    # ---- 注入顶部功能区（2.0）：customUI 部件 + 包关系；幂等，做法与实测依据见 inject-ribbon.ps1 ----
    & (Join-Path $PSScriptRoot 'inject-ribbon.ps1') -Xlam $outXlam -XmlPath $srcRibbonXml

    # ---- 冒烟自检：重新打开产物，先核对模块都在（实测过一次 Save 没把导入的模块落盘），再调用自检函数（按需编译只覆盖被调用的过程及其调用链，别的过程的语法错误在这里暴露不了）----
    $wbTest = $excel.Workbooks.Open($outXlam)
    $comps = $wbTest.VBProject.VBComponents
    $names = @()
    for ($i = 1; $i -le $comps.Count; $i++) { $names += $comps.Item($i).Name }
    foreach ($need in @('AttachLink', 'AttachLinkRibbon', 'AttachLinkCellRef', 'AttachLinkPickListener', 'AttachLinkUpdate', 'AttachLinkHelp', 'frmAttachLinkHelp')) {
        if ($names -notcontains $need) { throw "产物缺少模块: $need（实际模块：$($names -join ', ')）" }
    }
    # 类模块必须是「类模块」类型（2）——被导成标准模块时 WithEvents 会编译失败，且原因很不直观
    $clsType = $comps.Item('AttachLinkPickListener').Type
    if ($clsType -ne 2) { throw "AttachLinkPickListener 被导入成了类型 $clsType（应为 2 = 类模块）" }
    $ok = $excel.Run('AttachLink_SelfTest')
    if (-not $ok) { throw '自检失败: AttachLink_SelfTest 返回 False' }
    $ok = $excel.Run('AttachLinkRibbon_SelfTest')
    if (-not $ok) { throw '自检失败: AttachLinkRibbon_SelfTest 返回 False' }
    $ok = $excel.Run('AttachLinkCellRef_SelfTest')
    if (-not $ok) { throw '自检失败: AttachLinkCellRef_SelfTest 返回 False' }
    $ok = $excel.Run('AttachLinkCellRef_ListenerWorks')
    if (-not $ok) { throw '自检失败: AttachLinkCellRef_ListenerWorks 返回 False（拾取监听类无法创建或绑定）' }
    $ok = $excel.Run('AttachLinkUpdate_SelfTest')
    if (-not $ok) { throw '自检失败: AttachLinkUpdate_SelfTest 返回 False' }
    $parse = [string]$excel.Run('AttachLinkHelp_ParseSelfTest', [string]$srcHelp)
    if ($parse -notlike 'OK*') { throw "自检失败: AttachLinkHelp_ParseSelfTest（帮助手册解析）未通过：$parse" }
    $wbTest.Close($false)

    Copy-Item $srcHelp (Join-Path $OutputDir 'AttachLinkHelp.html') -Force

    # ---- 看门狗启动器（v1.6.3）与 .NET 看门狗（2.0 新架构默认）：与 xlam / 帮助手册一起产出 ----
    & (Join-Path $PSScriptRoot 'make-launcher.ps1') -OutputDir $OutputDir
    & (Join-Path $PSScriptRoot 'make-watchdog.ps1') -OutputDir $OutputDir

    Write-Host "构建完成: $outXlam"
    Write-Host "离线帮助手册: $(Join-Path $OutputDir 'AttachLinkHelp.html')"
    Write-Host '自检通过: 七个模块都在、自检函数可调用（AttachLink / AttachLinkRibbon / AttachLinkCellRef / AttachLinkPickListener / AttachLinkUpdate / AttachLinkHelp / frmAttachLinkHelp），功能区标记已注入。'
    Write-Host '下一步安装: powershell -ExecutionPolicy Bypass -File install.ps1'
}
finally {
    if ($null -ne $excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    foreach ($t in $touched) {
        $key = $t[0]; $saved = $t[1]
        try {
            if ($null -eq $saved) {
                Remove-ItemProperty -Path $key -Name AccessVBOM -ErrorAction Stop
                Write-Host "AccessVBOM 已还原为未设置: $key"
            } else {
                Set-ItemProperty -Path $key -Name AccessVBOM -Value $saved -Type DWORD
                Write-Host "AccessVBOM 已还原为 $saved : $key"
            }
        } catch {
            Write-Warning ("AccessVBOM 还原失败 [{0}]: {1}" -f $key, $_.Exception.Message)
        }
    }
    Remove-Item $tempBas -ErrorAction SilentlyContinue
    foreach ($tmp in $tempModules) { Remove-Item $tmp -ErrorAction SilentlyContinue }
    foreach ($tmp in $tempClasses) { Remove-Item $tmp -ErrorAction SilentlyContinue }
}
