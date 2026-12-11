#requires -Version 5.1
<#
.SYNOPSIS
    AttachLink 功能区标记（src\ribbon\customUI.xml）的静态闸门：标记规则 + 与回调模块的交叉核对。
.DESCRIPTION
    Excel 对不合法的功能区标记不报错、不修复，只是静默丢弃整个功能区（没有选项卡，像是没装一样）。
    本函数在构建前逐项核对（规则都是 2026-12 在本机 Excel 16 上实测得出的，见 docs 与 WORKLOG）：
      1) 根节点、命名空间、选项卡个数与 id；只允许出现白名单里的元素和属性（不认识的 = 被静默丢弃）；
      2) label / keytip / screentip / supertip 不得为空（含只有空白），不得带行尾空白；keytip 不超过 3 个字符；
      3) 同一份标记里控件 id 不得重复；同一选项卡内 keytip 不得重复；
      4) 同一种提示不能同时写静态属性和动态回调（label + getLabel 等）；
      5) <tab> 下不能直接放 <separator>（只能放在组内）；不允许 image= 外部图片资源；
      6) 标记里引用的每个回调都必须是回调模块里的 Public 过程，形参符合约定
         （button 的 onAction 一个参数；取值回调两个参数；都不能有 Optional）；
      7) 交叉核对：带 onAction 的控件 id 必须出现在模块的分发表（Case ID_xxx）里，
         分发表里每个 ID_ 常量都必须在标记里有对应控件，每条分发指向的入口过程必须在主模块里存在。
    imageMso 不在已验证名单里只给警告（缺图标不报错、只是没有图），由调用方决定要不要当成失败。
.EXAMPLE
    PS> . .\build\assert-ribbon.ps1
    PS> Assert-RibbonMarkup -XmlPath .\src\ribbon\customUI.xml -ModulePath .\src\AttachLinkRibbon.bas -EntryModulePath .\src\AttachLink.bas
#>
function Assert-RibbonMarkup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$XmlPath,
        [Parameter(Mandatory = $true)][string]$ModulePath,
        [Parameter(Mandatory = $true)][string]$EntryModulePath,
        [string]$TabId = 'AttachLink.Tab',
        [string[]]$ImageMsoOk = @()
    )

    $ns = 'http://schemas.microsoft.com/office/2006/01/customui'
    $errors   = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]

    # ---- 读取标记（禁 DTD）----
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [System.Xml.XmlReader]::Create($XmlPath, $settings)
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.Load($reader)
    } finally { $reader.Close() }
    $root = $doc.DocumentElement
    if ($root.LocalName -ne 'customUI' -or $root.NamespaceURI -ne $ns) {
        throw "功能区标记根节点应为 <customUI> 且命名空间为 $ns，实际为 <$($root.Name)>（$($root.NamespaceURI)）"
    }

    # ---- 元素与属性白名单（取自 RibbonX 2006/01 架构里本加载项用得到的那一部分）----
    $childOk = @{
        customUI = @('ribbon'); ribbon = @('tabs', 'contextualTabs', 'qat'); tabs = @('tab'); tab = @('group')
        group = @('box', 'button', 'buttonGroup', 'checkbox', 'comboBox', 'control', 'dynamicMenu', 'editBox', 'gallery',
                  'groupBox', 'labelControl', 'menu', 'separator', 'splitButton', 'toggleButton')
        box = @('box', 'button', 'buttonGroup', 'checkbox', 'comboBox', 'control', 'dynamicMenu', 'editBox', 'gallery',
                'groupBox', 'labelControl', 'menu', 'separator', 'splitButton', 'toggleButton')
        buttonGroup = @('button', 'checkbox', 'comboBox', 'control', 'dynamicMenu', 'editBox', 'gallery', 'labelControl',
                        'menu', 'splitButton', 'toggleButton')
        menu = @('button', 'checkbox', 'control', 'dynamicMenu', 'gallery', 'menu', 'splitButton', 'toggleButton',
                 'buttonGroup', 'labelControl')
        splitButton = @('button', 'checkbox', 'comboBox', 'control', 'dynamicMenu', 'editBox', 'gallery', 'labelControl',
                        'menu', 'toggleButton')
        separator = @(); button = @(); toggleButton = @(); labelControl = @()
    }
    $common = @('id', 'idQ', 'idMso', 'tag', 'insertAfterMso', 'insertBeforeMso', 'insertAfterQ', 'insertBeforeQ',
                'insertAfter', 'insertBefore', 'visible', 'getVisible')
    $tip = @('label', 'getLabel', 'screentip', 'getScreentip', 'supertip', 'getSupertip', 'description',
             'getDescription', 'altText')
    $attrOk = @{
        customUI   = @('xmlns', 'onLoad', 'loadImage')
        ribbon     = @('startFromScratch')
        tabs       = @()
        tab        = @('id', 'idQ', 'idMso', 'tag', 'insertAfterMso', 'insertBeforeMso', 'insertAfterQ', 'insertBeforeQ',
                       'label', 'keytip', 'getKeytip', 'visible', 'getVisible')
        group      = @('id', 'idQ', 'idMso', 'tag', 'insertAfterMso', 'insertBeforeMso', 'insertAfterQ', 'insertBeforeQ',
                       'insertAfter', 'insertBefore', 'label', 'getLabel', 'getImage', 'visible', 'getVisible')
        box        = @('id', 'idQ', 'boxStyle', 'visible', 'getVisible')
        buttonGroup= @('id', 'idQ')
        separator  = @('id', 'idQ', 'visible', 'getVisible')
        button     = $common + $tip + @('size', 'imageMso', 'getImage', 'keytip', 'getKeytip', 'enabled', 'getEnabled',
                       'showLabel', 'showImage', 'onAction')
        toggleButton = $common + $tip + @('size', 'imageMso', 'getImage', 'keytip', 'getKeytip', 'enabled', 'getEnabled',
                       'getPressed', 'showLabel', 'showImage', 'onAction')
        labelControl = $common + $tip + @('enabled', 'getEnabled')
        menu       = $common + $tip + @('size', 'imageMso', 'getImage', 'itemSize', 'keytip', 'getKeytip', 'enabled',
                       'getEnabled', 'showLabel')
        splitButton= $common + $tip + @('size', 'imageMso', 'getImage', 'keytip', 'getKeytip', 'enabled', 'getEnabled')
    }
    $tipPairs = @(@('label', 'getLabel'), @('screentip', 'getScreentip'), @('supertip', 'getSupertip'),
                  @('keytip', 'getKeytip'), @('imageMso', 'getImage'), @('enabled', 'getEnabled'), @('visible', 'getVisible'))
    $isBlank = { param($s) $s -eq '' -or $s -match '^[\s\u00A0\u2003\u3000]+$' }
    $hasTail = { param($s) $s -match '[\s\u00A0\u2003\u3000]$' }

    # ---- 逐元素检查 ----
    $all = $doc.SelectNodes('//*')
    $ids = @{}; $keytips = @{}; $perTabKeytips = @{}
    $controls = 0
    foreach ($el in $all) {
        $name = $el.LocalName
        $line = ''
        try { $line = '（第 ' + $el.get_LineNumber() + ' 行）' } catch {}
        $where = "<$name id=`"$($el.GetAttribute('id'))`">$line"
        $parent = if ($el.ParentNode -eq $doc) { '' } else { $el.ParentNode.LocalName }
        if (-not $attrOk.ContainsKey($name)) { $errors.Add("不认识的元素 $where"); continue }
        if ($parent -ne '' -and -not $childOk.ContainsKey($parent)) { continue }
        if ($parent -eq 'tab' -and $name -eq 'separator') { $errors.Add("<tab> 下不能直接放 <separator>（只能放在组内）$where") }
        elseif ($parent -ne '' -and $childOk.ContainsKey($parent) -and $childOk[$parent] -notcontains $name) {
            $errors.Add("元素 <$name> 不能放在 <$parent> 里 $where")
        }
        foreach ($a in $el.Attributes) {
            if ($name -eq 'customUI' -and $a.LocalName -eq 'xmlns') { continue }
            if ($attrOk[$name] -notcontains $a.LocalName) {
                $msg = if ($a.LocalName -eq 'image') { '不支持 image= 外部图片资源，图标请用 imageMso' } else { '不认识的属性' }
                $errors.Add("$($a.LocalName)=$($a.Value)（$msg）$where")
            }
        }
        if ($name -eq 'tab' -and $el.GetAttribute('idMso') -eq '' -and $el.GetAttribute('idQ') -eq '') {
            $perTabKeytips[$el.GetAttribute('id')] = @{}
        }
        # 空值 / 行尾空白 / 长度
        foreach ($a in @('label', 'screentip', 'supertip')) {
            if ($el.HasAttribute($a)) {
                $v = $el.GetAttribute($a)
                if (& $isBlank $v) { $errors.Add("$a=`"$v`" 不能为空 $where") }
                elseif (& $hasTail $v) { $errors.Add("$a 末尾不能有空白 $where") }
            }
        }
        if ($el.HasAttribute('keytip')) {
            $v = $el.GetAttribute('keytip')
            if (& $isBlank $v) { $errors.Add("keytip 不能为空 $where") }
            elseif ($v.Length -gt 3) { $errors.Add("keytip=`"$v`" 超过 3 个字符 $where") }
            elseif ($v -match '[\s\u00A0\u2003\u3000]') { $errors.Add("keytip=`"$v`" 不能含空白 $where") }
        }
        if ($el.HasAttribute('size') -and @('large', 'normal') -notcontains $el.GetAttribute('size')) {
            $errors.Add("size=`"$($el.GetAttribute('size'))`" 只能是 large 或 normal $where")
        }
        # 静态属性与动态回调并存
        foreach ($p in $tipPairs) {
            if ($el.HasAttribute($p[0]) -and $el.HasAttribute($p[1])) {
                $errors.Add("$($p[0]) 与 $($p[1]) 不能同时写在同一个控件上 $where")
            }
        }
        # id 与 keytip 唯一
        if ($el.HasAttribute('id')) {
            $idv = $el.GetAttribute('id')
            if ($ids.ContainsKey($idv)) { $errors.Add("控件 id 重复：$idv $where") } else { $ids[$idv] = $el }
        }
        if ($el.HasAttribute('imageMso') -and $ImageMsoOk.Count -gt 0 -and $ImageMsoOk -notcontains $el.GetAttribute('imageMso')) {
            $warnings.Add("imageMso=$($el.GetAttribute('imageMso')) 不在已验证名单里 $where")
        }
        if (@('button', 'toggleButton', 'menu', 'labelControl', 'checkBox', 'dynamicMenu', 'splitButton', 'gallery', 'comboBox', 'editBox') -contains $name) { $controls++ }
    }

    # 选项卡：恰好一个、id 与约定一致、无定位属性、keytip 唯一（组内所有控件的 keytip 互不相同）
    $tabs = $doc.SelectNodes("/*[local-name()='customUI']/*[local-name()='ribbon']/*[local-name()='tabs']/*[local-name()='tab']")
    if ($tabs.Count -ne 1) { $errors.Add("功能区标记应恰好包含一个 <tab>，实际 $($tabs.Count) 个") }
    elseif ($TabId -ne '') {
        $tab = $tabs[0]
        if ($tab.GetAttribute('id') -ne $TabId) { $errors.Add("选项卡 id 应为 $TabId，实际为 $($tab.GetAttribute('id'))") }
        foreach ($a in @('insertAfterMso', 'insertBeforeMso', 'insertAfterQ', 'insertBeforeQ')) {
            if ($tab.HasAttribute($a)) { $errors.Add("选项卡不带定位属性（$a）：鼎信诺的选项卡用普通 id，定位对它无效，用户已接受排在最后") }
        }
    }
    foreach ($tab in $tabs) {
        $seen = @{}
        foreach ($el in $tab.SelectNodes('.//*[@keytip]')) {
            $k = $el.GetAttribute('keytip').ToUpperInvariant()
            if ($seen.ContainsKey($k)) { $errors.Add("选项卡内 keytip 重复：$k（$($seen[$k]) 与 $($el.GetAttribute('id'))）") }
            else { $seen[$k] = $el.GetAttribute('id') }
        }
    }

    # ---- 与回调模块交叉核对 ----
    $mod = [System.IO.File]::ReadAllText($ModulePath, [System.Text.Encoding]::UTF8)
    $entry = [System.IO.File]::ReadAllText($EntryModulePath, [System.Text.Encoding]::UTF8)
    $callbacks = @{}   # 回调名 -> 类别（load / get / action / toggle）
    foreach ($el in $all) {
        foreach ($a in $el.Attributes) {
            if ($a.LocalName -eq 'onAction' -or $a.LocalName -eq 'onLoad' -or $a.LocalName -like 'get*') {
                if ($a.Value -eq '') { $errors.Add("$($a.LocalName) 不能为空（id=$($el.GetAttribute('id'))）") }
                $kindOfAttr = if ($a.LocalName -eq 'onLoad') { 'load' } elseif ($a.LocalName -like 'get*') { 'get' } else { 'action' }
                # toggleButton 的 onAction 是 2 个形参（control, pressed），与普通 button 不同
                if ($el.LocalName -eq 'toggleButton' -and $a.LocalName -eq 'onAction') { $kindOfAttr = 'toggle' }
                if ($callbacks.ContainsKey($a.Value) -and $callbacks[$a.Value] -ne $kindOfAttr) { $errors.Add("回调 $($a.Value) 同时被当作 $($callbacks[$a.Value]) 和 $kindOfAttr 使用") }
                $callbacks[$a.Value] = $kindOfAttr
            }
        }
    }
    foreach ($cb in ($callbacks.Keys | Sort-Object)) {
        $kind = $callbacks[$cb]
        $m = [regex]::Match($mod, '(?im)^[ \t]*Public[ \t]+(Sub|Function)[ \t]+' + [regex]::Escape($cb) + '[ \t]*\((.*?)\)[ \t]*(\r?\n|$)')
        if (-not $m.Success) { $errors.Add("标记引用的回调 $cb 在 $(Split-Path $ModulePath -Leaf) 里不是 Public 过程，或形参表不合法"); continue }
        $params = $m.Groups[2].Value
        if ($params -match '(?i)\bOptional\b') { $errors.Add("回调 $cb 不能有 Optional 形参（Excel 传参固定，带了会崩溃）") }
        $n = 0; if ($params.Trim() -ne '') { $n = ($params -split ',').Count }
        $expect = switch ($kind) { 'load' { 1 } 'get' { 2 } 'toggle' { 2 } default { 1 } }
        if ($n -ne $expect) { $errors.Add("回调 $cb 应有 $expect 个形参（$kind），实际 $n 个：($($params.Trim()))") }
        if ($kind -eq 'action' -and $params -notmatch '(?i)ByVal\s+\w+\s+As\s+Object') { $errors.Add("回调 $cb 的形参应为 ByVal control As Object") }
        if ($kind -eq 'toggle' -and $params -notmatch '(?i)ByVal\s+\w+\s+As\s+Object\s*,\s*ByVal\s+\w+\s+As\s+Variant') { $errors.Add("toggleButton 的回调 $cb 形参应为 (ByVal control As Object, ByVal pressed As Variant)") }
        if ($kind -eq 'get' -and $params -notmatch '(?i)ByVal\s+\w+\s+As\s+Object\s*,\s*ByRef\s+\w+\s+As\s+Variant') { $errors.Add("回调 $cb 的形参应为 (ByVal control As Object, ByRef x As Variant)") }
    }

    # 分发表：Case ID_xxx[: ... Then AttachLink_Yyy]
    $caseRe = [regex]'(?im)^[ \t]*Case[ \t]+((?:ID_\w+[ \t]*,?[ \t]*)+):[ \t]*(.*?)[ \t]*\r?$'
    $dispatch = @{}   # 常量名 -> 入口过程
    foreach ($m in $caseRe.Matches($mod)) {
        $names = [regex]::Matches($m.Groups[1].Value, 'ID_\w+') | ForEach-Object { $_.Value }
        $tm = [regex]::Match($m.Groups[2].Value, '(?i)\bAttachLink[A-Za-z0-9]*_[A-Za-z0-9_]+')
        $target = if ($tm.Success) { $tm.Value } else { '' }
        # 同一个 ID 会在 LabelFor / SupertipFor 等 Select Case 里再次出现（目标是字符串，没有入口过程），
        # 不能让这些行把 OnAction 的分发目标覆盖成空
        if ($target -ne '') { foreach ($nme in $names) { $dispatch[$nme] = $target } }
    }
    $constRe = [regex]'(?im)^[ \t]*Private[ \t]+Const[ \t]+(ID_\w+)[ \t]+As[ \t]+String[ \t]*=[ \t]*"([^"]+)"'
    $constById = @{}
    foreach ($m in $constRe.Matches($mod)) { $constById[$m.Groups[1].Value] = $m.Groups[2].Value }
    if ($constById.Count -eq 0) { $errors.Add("回调模块里没有 ID_* 控件 id 常量") }
    # 入口过程可以在主模块，也可以在同一个 src 目录的其他标准模块（如 AttachLinkCellRef.bas）
    $projText = $entry
    $srcDir = Split-Path $ModulePath -Parent
    foreach ($f in (Get-ChildItem -LiteralPath $srcDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in '.bas', '.cls' })) {
        $projText += "`n" + [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
    }
    $elById = @{}
    foreach ($el in $all) {
        $cid0 = $el.GetAttribute('id')
        if ($cid0 -ne '' -and -not $elById.ContainsKey($cid0)) { $elById[$cid0] = $el }
    }
    foreach ($cname in $constById.Keys) {
        $cid = $constById[$cname]
        if (-not $ids.ContainsKey($cid)) { $errors.Add("回调模块的常量 $cname = `"$cid`" 在标记里没有对应控件"); continue }
        $el = $elById[$cid]
        # labelControl 等没有 onAction 的控件不参与分发表（靠 getLabel / getSupertip 取值）
        if ($null -eq $el -or -not $el.HasAttribute('onAction')) { continue }
        # toggleButton 的 onAction 走 OnToggle（按下 / 抬起两个分支），由功能区测试单独核对
        if ($el.LocalName -eq 'toggleButton') { continue }
        if (-not $dispatch.ContainsKey($cname)) { $errors.Add("常量 $cname（$cid）没有出现在分发表（Select Case）里"); continue }
        $t = $dispatch[$cname]
        if ($t -eq '') { $errors.Add("分发表里 $cname 没有指向任何入口过程") }
        elseif (-not [regex]::IsMatch($projText, '(?im)^[ \t]*Public[ \t]+(Sub|Function)[ \t]+' + [regex]::Escape($t) + '[ \t]*(\(|\r?\n)')) {
            $errors.Add("分发目标 $t 在 src 目录的 VBA 模块里不是 Public Sub / Function")
        }
    }
    foreach ($el in $all) {
        if (-not $el.HasAttribute('onAction')) { continue }
        $cid = $el.GetAttribute('id')
        $hit = $false
        foreach ($cname in $constById.Keys) { if ($constById[$cname] -eq $cid) { $hit = $true } }
        if (-not $hit) { $errors.Add("带 onAction 的控件 $cid 不在回调模块的控件 id 常量里（点了没有反应）") }
    }
    $tm2 = [regex]::Match($mod, '(?im)^[ \t]*Public[ \t]+Const[ \t]+ATTACHLINK_RIBBON_TAB_ID[ \t]+As[ \t]+String[ \t]*=[ \t]*"([^"]+)"')
    if ($tabs.Count -eq 1) {
        if (-not $tm2.Success) { $errors.Add("回调模块缺少 Public Const ATTACHLINK_RIBBON_TAB_ID") }
        elseif ($tm2.Groups[1].Value -ne $tabs[0].GetAttribute('id')) { $errors.Add("ATTACHLINK_RIBBON_TAB_ID（$($tm2.Groups[1].Value)）与标记里的选项卡 id（$($tabs[0].GetAttribute('id'))）不一致") }
    }

    if ($errors.Count -gt 0) {
        throw ("功能区标记检查未通过，共 {0} 处：`n - {1}" -f $errors.Count, ($errors -join "`n - "))
    }
    [pscustomobject]@{
        TabId       = if ($tabs.Count -eq 1) { $tabs[0].GetAttribute('id') } else { '' }
        Groups      = @($all | Where-Object { $_.LocalName -eq 'group' }).Count
        Controls    = $controls
        Callbacks   = @($callbacks.Keys | Sort-Object)
        Dispatch    = $dispatch
        Warnings    = @($warnings)
    }
}
