# =====================================================================
# AttachLink.xlam 一键构建脚本
# 用法: powershell -ExecutionPolicy Bypass -File build.ps1
# 产物: ..\dist\AttachLink.xlam，以及 ..\dist\AttachLink.WatchdogLauncher.exe（看门狗的无窗口启动器，由 make-launcher.ps1 产出）
# 说明:
#   - 临时开启「信任访问 VBA 工程对象模型」(AccessVBOM)：在 try 内进行，
#     任何异常都会走 finally 还原；支持 Office 2010(14.0)~2016+(16.0)
#   - .bas 源码按 UTF-8 读取，自动转为系统 ANSI（GBK）后导入，中文不乱码；
#     ThisWorkbook 代码经 AddFromString 以 COM BSTR(UTF-16) 直传 VBE，无需转码
#   - 构建前先过两道静态闸门：assert-vba.ps1（括号 / 引号配对）、
#     assert-ribbon.ps1（功能区标记规则 + 与回调模块交叉核对）；源码里出现
#     系统 ANSI(GBK) 编不出的字符直接报错（导入后会变成问号）
#   - 标准模块：AttachLinkRibbon.bas（功能区回调）、AttachLinkCellRef.bas（拾取单元格）、
#     AttachLinkCatalog.bas（附件目录）与主模块一起导入；类模块 AttachLinkPickListener.cls
#     先按 CRLF + 导出头转换再导入（1.7.3）
#   - 功能区：保存 xlam 后由 inject-ribbon.ps1 把 src\ribbon\customUI.xml 注入包内
#     （customUI 部件 + 包级关系，不登记 Override——登记了 Excel 会报「已删除的部件」）
#   - 构建完成后自动打开产物调用自检函数，编译错误会在这一步暴露；
#     自检用的是产物的副本（改成不重名的文件名），本机若装着同名加载项也不会串线
# =====================================================================
param(
    [string]$OutputDir = (Join-Path $PSScriptRoot '..\dist')
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$srcBas = Join-Path $PSScriptRoot '..\src\AttachLink.bas'
$srcTw  = Join-Path $PSScriptRoot '..\src\AttachLink.ThisWorkbook.vba'
$srcRibbonXml = Join-Path $PSScriptRoot '..\src\ribbon\customUI.xml'
# 功能区回调、拾取单元格、附件目录三个标准模块；顺序即导入顺序
$srcRibbonModules = @('AttachLinkRibbon.bas', 'AttachLinkCellRef.bas', 'AttachLinkCatalog.bas')
# 拾取期间临时监听点选的类模块。VBE 的 Import 只有文件带导出头（VERSION 1.0 CLASS /
# BEGIN / MultiUse / END）且换行为 CRLF 时才认成类模块，否则静默导入成标准模块
$srcClassNames = @('AttachLinkPickListener.cls')
$srcImageMsoList = Join-Path $PSScriptRoot 'imageMso-ok.txt'
foreach ($p in @($srcBas, $srcTw, $srcRibbonXml, $srcImageMsoList) + @($srcRibbonModules | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" }) + @($srcClassNames | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" })) {
    if (-not (Test-Path -LiteralPath $p)) { throw "找不到源码: $p" }
}

$OutputDir = [System.IO.Path]::GetFullPath($OutputDir)
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
$outXlam = Join-Path $OutputDir 'AttachLink.xlam'

$utf8 = [System.Text.Encoding]::UTF8
$ansi = [System.Text.Encoding]::GetEncoding(0)

# ---- 闸门 1：静态语法（括号 / 引号配对）----
$vbaSources = @($srcBas) + @($srcRibbonModules | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" }) + @($srcClassNames | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" }) + @($srcTw)
. (Join-Path $PSScriptRoot 'assert-vba.ps1')
foreach ($v in $vbaSources) { Assert-VbaDelimiters $v ([System.IO.File]::ReadAllText($v, $utf8)) }
Write-Host ("静态语法闸门通过: {0} 个 VBA 源文件的括号 / 引号配对正常。" -f $vbaSources.Count)

# ---- 闸门 2：功能区标记规则 + 与回调模块交叉核对 ----
$imageMsoOk = @()
foreach ($line in [System.IO.File]::ReadAllLines($srcImageMsoList, $utf8)) {
    $n = $line.Trim()
    if ($n -ne '' -and -not $n.StartsWith('#')) { $imageMsoOk += $n }
}
. (Join-Path $PSScriptRoot 'assert-ribbon.ps1')
$ribbonCheck = Assert-RibbonMarkup -XmlPath $srcRibbonXml `
    -ModulePath (Join-Path $PSScriptRoot ("..\src\" + $srcRibbonModules[0])) `
    -EntryModulePath $srcBas -TabId 'AttachLink.Tab' -ImageMsoOk $imageMsoOk
if ($ribbonCheck.Warnings.Count -gt 0) { throw ("功能区标记有未验证的图标，请先在真机上看过并登记到 imageMso-ok.txt：`n - " + ($ribbonCheck.Warnings -join "`n - ")) }
Write-Host ("功能区标记闸门通过: 选项卡 {0}，{1} 个组、{2} 个控件、{3} 个回调。" -f $ribbonCheck.TabId, $ribbonCheck.Groups, $ribbonCheck.Controls, $ribbonCheck.Callbacks.Count)

# 读取源码（UTF-8）；.bas 需转系统 ANSI——VBA IDE 导入要求 ANSI，中文系统即 GBK
# （历史说明：曾在此编译 COM 引导器 AttachLinkShim.dll，该路线已废弃，源码归档于
#   src\AttachLinkShim.cs，装载职责改由 scripts\watchdog.ps1 外部看门狗承担）
$codeTw = [System.IO.File]::ReadAllText($srcTw, $utf8)
$tempDir = Join-Path $env:TEMP 'AttachLink17_build'
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null
$moduleSources = @($srcBas) + @($srcRibbonModules | ForEach-Object { Join-Path $PSScriptRoot "..\src\$_" })
$tempModules = @()
foreach ($m in $moduleSources) {
    $text = [System.IO.File]::ReadAllText($m, $utf8)
    $back = $ansi.GetString($ansi.GetBytes($text))
    if ($back -ne $text) { throw "源码含系统 ANSI(GBK) 无法编码的字符，导入后会变成问号，请改写该字符: $m" }
    $tmp = Join-Path $tempDir ([System.IO.Path]::GetFileName($m))
    [System.IO.File]::WriteAllText($tmp, $text, $ansi)
    $tempModules += $tmp
}

# 类模块同样 UTF-8 -> 系统 ANSI，另加两条：换行统一成 CRLF、核对导出头（见 $srcClassNames 处说明）
$tempClasses = @()
foreach ($c in $srcClassNames) {
    $path = Join-Path $PSScriptRoot ("..\src\" + $c)
    $text = [System.IO.File]::ReadAllText($path, $utf8)
    $text = $text -replace "`r`n", "`n"
    $text = $text -replace "`n", "`r`n"
    if (-not $text.StartsWith("VERSION 1.0 CLASS`r`nBEGIN`r`n")) { throw "类模块缺少导出头（VERSION 1.0 CLASS / BEGIN）: $c" }
    if (-not $text.EndsWith("End Sub`r`n")) { throw "类模块结尾不是 End Sub + 换行: $c" }
    $back = $ansi.GetString($ansi.GetBytes($text))
    if ($back -ne $text) { throw "源码含系统 ANSI(GBK) 无法编码的字符，导入后会变成问号，请改写该字符: $c" }
    $tmp = Join-Path $tempDir $c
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
    foreach ($tmp in $tempClasses) { [void]$vbproj.VBComponents.Import($tmp) }   # 先类模块，再标准模块
    foreach ($tmp in $tempModules) { [void]$vbproj.VBComponents.Import($tmp) }
    $twComp = $vbproj.VBComponents.Item('ThisWorkbook')
    [void]$twComp.CodeModule.AddFromString($codeTw)

    if (Test-Path $outXlam) { Remove-Item $outXlam -Force }
    $wb.SaveAs($outXlam, 55)   # 55 = xlOpenXMLAddIn（.xlam 格式；18 才是老式 .xla 的 xlAddIn）
    $wb.Close($false)

    # ---- 注入功能区标记 ----
    . (Join-Path $PSScriptRoot 'inject-ribbon.ps1')
    Add-AttachLinkRibbon -Xlam $outXlam -XmlPath $srcRibbonXml | Out-Null
    $info = Get-AttachLinkRibbonInfo -Xlam $outXlam
    if (-not $info.HasPart -or -not $info.HasRelationship) { throw '产物里没有功能区部件或包级关系。' }
    if ($info.OverridePresent) { throw '产物的 [Content_Types].xml 登记了 customUI 的 Override（Excel 会报「已删除的部件」）。' }
    Write-Host ("功能区标记已注入: 部件 {0}，关系 {1} 条，无 Override。" -f $info.HasPart, $info.RelationshipCount)

    # ---- 冒烟自检：打开产物的副本并调用自检函数（触发模块编译，编译错误在此暴露）----
    # 用副本 + 不重名的文件名：本机若装着同名加载项（AttachLink.xlam），不带限定的 Run 会串到那份上去
    $smokeName = 'AttachLink17smoke.xlam'
    $smokePath = Join-Path $tempDir $smokeName
    Copy-Item -LiteralPath $outXlam -Destination $smokePath -Force
    $wbTest = $excel.Workbooks.Open($smokePath)
    try {
        $names = @()
        foreach ($c in $wbTest.VBProject.VBComponents) { $names += $c.Name }
        foreach ($need in @('ThisWorkbook', 'AttachLink', 'AttachLinkRibbon', 'AttachLinkCellRef', 'AttachLinkCatalog', 'AttachLinkPickListener')) {
            if ($names -notcontains $need) { throw "产物缺少模块: $need（实际模块：$($names -join ', ')）" }
        }
        # 类模块必须是「类模块」类型（2）——被导成标准模块时 WithEvents 会编译失败，且原因很不直观
        $clsType = $wbTest.VBProject.VBComponents.Item('AttachLinkPickListener').Type
        if ($clsType -ne 2) { throw "AttachLinkPickListener 被导入成了类型 $clsType（应为 2 = 类模块）" }
        $ok = $excel.Run("'$smokeName'!AttachLink_SelfTest")
        if (-not $ok) { throw '自检失败: AttachLink_SelfTest 返回 False' }
        $okRib = $excel.Run("'$smokeName'!AttachLinkRibbon_SelfTest")
        if (-not $okRib) { throw '自检失败: AttachLinkRibbon_SelfTest 返回 False' }
        $okPick = $excel.Run("'$smokeName'!AttachLinkCellRef_SelfTest")
        if (-not $okPick) { throw '自检失败: AttachLinkCellRef_SelfTest 返回 False' }
        $okLsn = $excel.Run("'$smokeName'!AttachLinkCellRef_ListenerWorks")
        if (-not $okLsn) { throw '自检失败: AttachLinkCellRef_ListenerWorks 返回 False（拾取监听类无法创建或绑定）' }
        $catMsg = [string]$excel.Run("'$smokeName'!AttachLink_BuildCatalogCore", '')
        if ($catMsg -notlike '附件目录未生成：没有归档目录。*') { throw "附件目录自检失败：空目录应返回「没有归档目录」，实际 $catMsg" }
        $ver = [string]$excel.Run("'$smokeName'!AttachLink_GetVersion")
        Write-Host "产物自报版本: $ver"
    } finally {
        $wbTest.Close($false)
        Remove-Item -LiteralPath $smokePath -Force -ErrorAction SilentlyContinue
    }

    # ---- 看门狗启动器（v1.6.3）：与 xlam 一起产出，install-elevated.ps1 把它部署为计划任务的直接动作 ----
    & (Join-Path $PSScriptRoot 'make-launcher.ps1') -OutputDir $OutputDir
    # ---- .NET 看门狗（预研基础第 5 步）：切片 A 只有只读诊断；常驻模式要到切片 C 才启用 ----
    & (Join-Path $PSScriptRoot 'make-watchdog.ps1') -OutputDir $OutputDir

    Write-Host "构建完成: $outXlam"
    Write-Host '自检通过: 模块编译正常。'
    Write-Host ("功能区已注入: {0} 个组、{1} 个控件（回调 {2} 个）。" -f $ribbonCheck.Groups, $ribbonCheck.Controls, $ribbonCheck.Callbacks.Count)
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
    Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
}
