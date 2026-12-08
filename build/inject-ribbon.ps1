# 给 .xlam 产物注入功能区标记（customUI\customUI.xml），幂等：已有同路径部件则整体替换
# 用法（直接运行）：powershell -File build\inject-ribbon.ps1 -Xlam <产物> -XmlPath <customUI.xml>
# 用法（点载入库）：. .\build\inject-ribbon.ps1 ; Add-AttachLinkRibbon -Xlam .. -XmlPath ..
# 没有可见窗口、不启动 Excel；只动包内三处：customUI 部件本身、[Content_Types].xml、_rels\.rels
#
# 打包约定（2026-12-04 在本机 Excel 16.0.20625.20142 上逐项实测得出，偏离任一条 Excel 都会「静默忽略」
# 功能区部件——不报错、不修复、只是没有选项卡）：
#   1) 标记命名空间必须是 http://schemas.microsoft.com/office/2006/01/customui（2009/07 实测被忽略）；
#   2) [Content_Types].xml 里不能给 customUI 部件写 Override（哪怕是 application/vnd.ms-office.customUI+xml），
#      靠已有的 <Default Extension="xml" ContentType="application/xml"/> 覆盖即可（写 Override 实测被忽略）；
#   3) 包关系的 Target 用包根相对路径 customUI/customUI.xml（绝对路径也行，取规范的相对写法）。
# 与本机正常工作的 ExcelEnhancer.xlam 的打包方式一致。
param(
    [string]$Xlam = '',
    [string]$XmlPath = ''
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# 包内部件路径与关系类型（Office 自定义功能区约定，固定值）
$script:RibbonPartName = 'customUI/customUI.xml'
$script:RibbonRelType = 'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility'
$script:RibbonRelId = 'rIdAttachLinkRibbon'
$script:RibbonCustomUiNs = 'http://schemas.microsoft.com/office/2006/01/customui'

function Test-RibbonXml {
    # 只做结构校验：良构、根节点为 customUI、命名空间正确（命名空间不对时 Excel 会静默忽略整个部件）
    param([string]$Path)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [System.Xml.XmlReader]::Create($Path, $settings)
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.Load($reader)
    } finally { $reader.Close() }
    if ($doc.DocumentElement.LocalName -ne 'customUI') { throw "customUI.xml 根节点应为 <customUI>，实际为 <$($doc.DocumentElement.Name)>" }
    if ($doc.DocumentElement.NamespaceURI -ne $script:RibbonCustomUiNs) { throw "customUI.xml 命名空间应为 $($script:RibbonCustomUiNs)，实际为 $($doc.DocumentElement.NamespaceURI)" }
    return $doc
}

function Get-AttachLinkRibbonInfo {
    # 只读探测：产物里功能区部件、内容类型覆盖、包关系是否齐备（不修改任何文件）
    param([Parameter(Mandatory = $true)][string]$Xlam)
    $info = [pscustomobject]@{
        Path = $Xlam; HasPart = $false; HasRelationship = $false; XmlDefaultPresent = $false; OverridePresent = $false
        RelationshipCount = 0; Namespace = ''; Xml = $null
    }
    if (-not (Test-Path -LiteralPath $Xlam)) { throw "找不到产物：$Xlam" }
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Xlam)
    try {
        $entry = $zip.GetEntry($script:RibbonPartName)
        if ($entry -ne $null) {
            $info.HasPart = $true
            $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
            try { $info.Xml = $reader.ReadToEnd() } finally { $reader.Close() }
            try { $info.Namespace = ([xml]$info.Xml).DocumentElement.NamespaceURI } catch { $info.Namespace = '' }
        }
        $ct = $zip.GetEntry('[Content_Types].xml')
        if ($ct -ne $null) {
            $reader = New-Object System.IO.StreamReader($ct.Open(), [System.Text.Encoding]::UTF8)
            try { $text = $reader.ReadToEnd() } finally { $reader.Close() }
            $doc = New-Object System.Xml.XmlDocument; $doc.XmlResolver = $null; $doc.LoadXml($text)
            foreach ($node in $doc.DocumentElement.ChildNodes) {
                if ($node.LocalName -eq 'Default' -and $node.GetAttribute('Extension') -eq 'xml') { $info.XmlDefaultPresent = $true }
                if ($node.LocalName -eq 'Override' -and $node.GetAttribute('PartName') -eq '/' + $script:RibbonPartName) { $info.OverridePresent = $true }
            }
        }
        $rels = $zip.GetEntry('_rels/.rels')
        if ($rels -ne $null) {
            $reader = New-Object System.IO.StreamReader($rels.Open(), [System.Text.Encoding]::UTF8)
            try { $text = $reader.ReadToEnd() } finally { $reader.Close() }
            $doc = New-Object System.Xml.XmlDocument; $doc.XmlResolver = $null; $doc.LoadXml($text)
            foreach ($node in $doc.DocumentElement.ChildNodes) {
                if ($node.LocalName -eq 'Relationship' -and $node.GetAttribute('Type') -eq $script:RibbonRelType) {
                    $info.RelationshipCount++
                    if ($node.GetAttribute('Target') -eq $script:RibbonPartName) { $info.HasRelationship = $true }
                }
            }
        }
    } finally { $zip.Dispose() }
    return $info
}

function Add-AttachLinkRibbon {
    # 注入：customUI 部件 + [Content_Types].xml（去掉旧 Override、保证有 Default xml）+ _rels\.rels 的包关系
    # 做法：不就地改包，而是按 Office 自己保存时的条目顺序重打一个新包（[Content_Types].xml 第一、_rels\.rels 第二、
    # 其余原样照搬、customUI 部件垫底），其余部件内容逐字节不变；新包回读校验通过才替换原文件。
    # 已有功能区部件时整体替换（不重复叠加），所以重复执行是幂等的。
    param([Parameter(Mandatory = $true)][string]$Xlam, [Parameter(Mandatory = $true)][string]$XmlPath)
    if (-not (Test-Path -LiteralPath $Xlam)) { throw "找不到产物：$Xlam" }
    if (-not (Test-Path -LiteralPath $XmlPath)) { throw "找不到功能区标记：$XmlPath" }
    [void](Test-RibbonXml -Path $XmlPath)
    $xmlBytes = [System.IO.File]::ReadAllBytes($XmlPath)

    $full = (Resolve-Path -LiteralPath $Xlam).Path
    $tmp = Join-Path ([System.IO.Path]::GetDirectoryName($full)) ('.' + [System.IO.Path]::GetFileName($full) + '.ribbontmp')
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
    $skip = @('[Content_Types].xml', '_rels/.rels', $script:RibbonPartName, 'customUI\customUI.xml')
    $ctBytes = $null; $relBytes = $null; $entryCount = 0
    try {
        # ReadWrite 共享读：Excel 正开着这个文件时也能读（只读不写）
        $src = [System.IO.File]::Open($full, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($src, [System.IO.Compression.ZipArchiveMode]::Read)
            try {
                # 1) [Content_Types].xml：不写 Override（实测会让 Excel 忽略部件）；没有 Default xml 时补一条
                $ctNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
                $ctDoc = Read-ZipXml $zip '[Content_Types].xml'
                $hasXmlDefault = $false
                foreach ($node in @($ctDoc.DocumentElement.ChildNodes)) {
                    if ($node.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
                    if ($node.LocalName -eq 'Override' -and $node.GetAttribute('PartName') -eq '/' + $script:RibbonPartName) { [void]$ctDoc.DocumentElement.RemoveChild($node) }
                    elseif ($node.LocalName -eq 'Default' -and $node.GetAttribute('Extension') -eq 'xml') { $hasXmlDefault = $true }
                }
                if (-not $hasXmlDefault) {
                    $default = $ctDoc.CreateElement('Default', $ctNs)
                    $default.SetAttribute('Extension', 'xml')
                    $default.SetAttribute('ContentType', 'application/xml')
                    [void]$ctDoc.DocumentElement.PrependChild($default)
                }
                $ctBytes = Convert-ZipXmlToBytes $ctDoc

                # 2) _rels\.rels：包级关系，Target 为包根相对路径；同类型旧关系先清掉，只留一条
                $relNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
                $relDoc = Read-ZipXml $zip '_rels/.rels'
                foreach ($node in @($relDoc.DocumentElement.ChildNodes)) {
                    if ($node.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
                    if ($node.LocalName -ne 'Relationship') { continue }
                    if ($node.GetAttribute('Type') -eq $script:RibbonRelType -or $node.GetAttribute('Id') -eq $script:RibbonRelId) { [void]$relDoc.DocumentElement.RemoveChild($node) }
                }
                $rel = $relDoc.CreateElement('Relationship', $relNs)
                $rel.SetAttribute('Id', $script:RibbonRelId)
                $rel.SetAttribute('Type', $script:RibbonRelType)
                $rel.SetAttribute('Target', $script:RibbonPartName)
                [void]$relDoc.DocumentElement.AppendChild($rel)
                $relBytes = Convert-ZipXmlToBytes $relDoc

                # 3) 重打新包：[Content_Types].xml 第一、_rels\.rels 第二、其余原样照搬、customUI 部件垫底
                $out = [System.IO.File]::Create($tmp)
                try {
                    $dst = New-Object System.IO.Compression.ZipArchive($out, [System.IO.Compression.ZipArchiveMode]::Create)
                    try {
                        $first = $dst.CreateEntry('[Content_Types].xml', [System.IO.Compression.CompressionLevel]::Optimal)
                        $s = $first.Open(); try { $s.Write($ctBytes, 0, $ctBytes.Length) } finally { $s.Dispose() }
                        $second = $dst.CreateEntry('_rels/.rels', [System.IO.Compression.CompressionLevel]::Optimal)
                        $s = $second.Open(); try { $s.Write($relBytes, 0, $relBytes.Length) } finally { $s.Dispose() }
                        $entryCount = 0
                        foreach ($entry in $zip.Entries) {
                            if ($skip -contains $entry.FullName) { continue }
                            $copy = $dst.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
                            $copy.LastWriteTime = $entry.LastWriteTime
                            $copy.ExternalAttributes = $entry.ExternalAttributes
                            $es = $entry.Open(); $ds = $copy.Open()
                            try { $es.CopyTo($ds) } finally { $ds.Dispose(); $es.Dispose() }
                            $entryCount++
                        }
                        $last = $dst.CreateEntry($script:RibbonPartName, [System.IO.Compression.CompressionLevel]::Optimal)
                        $s = $last.Open(); try { $s.Write($xmlBytes, 0, $xmlBytes.Length) } finally { $s.Dispose() }
                    } finally { $dst.Dispose() }
                } finally { $out.Dispose() }
            } finally { $zip.Dispose() }
        } finally { $src.Dispose() }
        # 4) 回读校验：新包能重新打开、条目数对得上、三处齐备、VBA 工程还在，才替换原文件
        $check = Get-AttachLinkRibbonInfo -Xlam $tmp
        if (-not ($check.HasPart -and $check.HasRelationship -and $check.XmlDefaultPresent -and -not $check.OverridePresent -and $check.RelationshipCount -eq 1)) {
            throw '注入后回读校验失败（部件 / Default xml / 包关系不齐备，或残留 Override）'
        }
        if ($check.Namespace -ne $script:RibbonCustomUiNs) { throw "注入后回读校验失败：命名空间应为 $($script:RibbonCustomUiNs)，实际 $($check.Namespace)" }
        $probe = [System.IO.Compression.ZipFile]::OpenRead($tmp)
        try {
            if ($probe.Entries.Count -ne $entryCount + 3) { throw "注入后回读校验失败：条目数应为 $($entryCount + 3)，实际 $($probe.Entries.Count)" }
            if ($probe.GetEntry('xl/vbaProject.bin') -eq $null) { throw '注入后回读校验失败：vbaProject.bin 丢失' }
            if ($probe.Entries[0].FullName -ne '[Content_Types].xml' -or $probe.Entries[1].FullName -ne '_rels/.rels') { throw '注入后回读校验失败：[Content_Types].xml / _rels\.rels 必须排在包的前两位' }
        } finally { $probe.Dispose() }
        Move-Item -LiteralPath $tmp -Destination $full -Force
    } catch {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
        throw
    }
}
function Convert-ZipXmlToBytes {
    # 部件 XML → 字节：保持原文件是否带 BOM 的习惯（Excel 自己保存的部件带 BOM），不带缩进改动
    param($Doc)
    $memory = New-Object System.IO.MemoryStream
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($true)
    $settings.Indent = $false
    $writer = [System.Xml.XmlWriter]::Create($memory, $settings)
    $Doc.Save($writer)
    $writer.Flush()
    $bytes = $memory.ToArray()
    $writer.Dispose(); $memory.Dispose()
    return $bytes
}
function Read-ZipXml {
    param($Zip, [string]$Name)
    $entry = $Zip.GetEntry($Name)
    if ($entry -eq $null) { throw "产物缺少部件：$Name" }
    $doc = New-Object System.Xml.XmlDocument
    $doc.PreserveWhitespace = $true
    $doc.XmlResolver = $null
    $stream = $entry.Open()
    try { $doc.Load($stream) } finally { $stream.Dispose() }
    return $doc
}

# 直接运行时按参数执行；被点载入（. .\inject-ribbon.ps1）时只导入函数
if ($MyInvocation.InvocationName -ne '.') {
    if ([string]::IsNullOrWhiteSpace($Xlam) -or [string]::IsNullOrWhiteSpace($XmlPath)) {
        throw '用法：-Xlam <产物路径> -XmlPath <customUI.xml>'
    }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    Add-AttachLinkRibbon -Xlam $Xlam -XmlPath $XmlPath
    Write-Host ("功能区标记已注入：{0}（{1:N0} ms）" -f $Xlam, $watch.ElapsedMilliseconds)
}
