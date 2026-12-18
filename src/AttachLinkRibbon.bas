Attribute VB_Name = "AttachLinkRibbon"
' AttachLink 顶部功能区（Ribbon）回调模块 —— 2026-12-04 新增（2.0 轻量版）
' 职责：只做「分发」和「轻量判定」，不复制任何业务逻辑。
'   · 四个链接类按钮转调 AttachLink.bas 里的同一批入口过程（2.0 之前挂在单元格右键菜单上的就是它们，行为不变；
'     2.0 起右键菜单已取消，功能区是唯一入口，插入附件链接另有快捷键 Ctrl+Shift+K）；
'   · getEnabled 只做结构判定（有没有可编辑的底稿）。选区是不是单元格、底稿有没有保存、是不是网页路径，
'     一律留给各入口原有的提示去说，功能区层不重复判断；
'   · 「引用单元格」组的拾取开关、两行实时预览文字（内容 / 提示），转调 AttachLinkCellRef 模块；
'   · 「关于」组（检查更新 / 使用帮助，2026-12-08 新增，2026-12-15 改名并去掉归档工具更新）转调 AttachLinkUpdate 模块：异步启动安装器副本或打开发布页，
'     使用帮助在 Excel 内弹框显示离线手册；不占用 Excel，所以这两个按钮不看有没有可编辑的底稿，始终可用。
' 刷新时机：按钮可用状态由 Excel 在每个工作簿窗口建立功能区时重新询问 getEnabled；拾取中的实时预览由
'   AttachLinkCellRef 在状态变化后调用 AttachLinkRibbon_Refresh（实测一次 Invalidate 会刷新所有窗口）。
'   本模块不监听「切换工作簿」这类应用程序级事件——那类事件的处理过程一执行，Excel 就会把宿主的
'   DisplayAlerts / ScreenUpdating 复位（见 test-init-contract 与 docs\AttachLink-Ribbon设计.md 5.2）。
' 纪律（均有实测依据，见 docs\AttachLink-Ribbon设计.md）：
'   1) 全程晚绑定：IRibbonControl / IRibbonUI 一律 As Object（WPS 下不能早绑定 Office 类型）；
'   2) 回调过程的形参个数、类型必须与 Office 约定完全一致——button 的 onAction 是 1 个参数，
'      toggleButton 是 2 个，dropDown 是 3 个。实测形参个数不符会直接让 Excel 在 VBE7.DLL 里崩溃，
'      所以回调一律不用 Optional；
'   3) 每个回调都有 On Error 兜底——回调里未处理的错误会弹模态对话框，无人值守的实例会卡死；
'   4) 绝不读取 control.Context（没有打开工作簿时它是 Nothing）。
' 功能区标记的源文件：src\ribbon\customUI.xml，由 build\build.ps1 经 build\inject-ribbon.ps1 注入产物。
Option Explicit

' 选项卡 id（与 customUI.xml 约定；scripts\test-ribbon.ps1 会核对两边一致）
Public Const ATTACHLINK_RIBBON_TAB_ID As String = "AttachLink.Tab"

Private Const ID_INSERT_FILES As String = "AttachLink.InsertFiles"
Private Const ID_INSERT_FOLDER As String = "AttachLink.InsertFolder"
Private Const ID_INSERT_CROSSREF As String = "AttachLink.InsertCrossRef"
Private Const ID_RENAME_LINK As String = "AttachLink.RenameLink"
Private Const ID_CELLREF_INSERT As String = "AttachLink.CellRef.Insert"
Private Const ID_CELLREF_OPEN As String = "AttachLink.CellRef.OpenSource"
Private Const ID_CELLREF_PICK As String = "AttachLink.CellRef.Pick"
Private Const ID_CELLREF_CONTENT As String = "AttachLink.CellRef.Content"
Private Const ID_CELLREF_TIP As String = "AttachLink.CellRef.Tip"
Private Const ID_UPDATE_CHECK As String = "AttachLink.Update.Check"
Private Const ID_UPDATE_HELP As String = "AttachLink.Update.Help"
Private Const MSG_NO_BOOK As String = "当前没有可编辑的底稿。请先打开或新建一份工作簿。"

' onLoad 传进来的 IRibbonUI（晚绑定）。隐藏实例里功能区不加载，保持 Nothing，Refresh 自动变成空操作。
Private rib As Object

'功能区加载完成：Office 传入 IRibbonUI，存起来供之后 Invalidate。
Public Sub AttachLinkRibbon_OnLoad(ByVal ribbon As Object)
    On Error Resume Next
    Set rib = ribbon
End Sub

'button 的 onAction（1 个参数）。只按控件 id 分发。
Public Sub AttachLinkRibbon_OnAction(ByVal control As Object)
    Dim id As String
    On Error Resume Next
    id = ""
    If Not control Is Nothing Then id = control.Id
    On Error GoTo Fail
    Select Case id
        Case ID_INSERT_FILES
            If GuardEditable() Then AttachLink_Insert
        Case ID_INSERT_FOLDER
            If GuardEditable() Then AttachLink_InsertFolder
        Case ID_INSERT_CROSSREF
            If GuardEditable() Then AttachLink_InsertCrossRef
        Case ID_RENAME_LINK
            If GuardEditable() Then AttachLink_RenameLink
        Case ID_CELLREF_INSERT
            AttachLinkCellRef_Insert
        Case ID_CELLREF_OPEN
            AttachLinkCellRef_OpenSource
        Case ID_UPDATE_CHECK
            AttachLinkUpdate_CheckUpdate
        Case ID_UPDATE_HELP
            AttachLinkUpdate_OpenHelp
        Case Else
            ' 未知 id：忽略
    End Select
    Exit Sub
Fail:
    MsgBox "执行功能区命令时出错：" & Err.Description, vbExclamation, "AttachLink"
End Sub

'toggleButton 的 onAction（2 个参数）。pressed 是切换之后的状态：True = 开始拾取，False = 结束拾取。
Public Sub AttachLinkRibbon_OnToggle(ByVal control As Object, ByVal pressed As Variant)
    On Error GoTo Fail
    If ToBool(pressed) Then
        AttachLinkCellRef_StartPick      ' 前置检查不通过时会提示，拾取不会开始，开关随之弹回
    Else
        AttachLinkCellRef_Cancel
    End If
    AttachLinkRibbon_Refresh
    Exit Sub
Fail:
    MsgBox "执行功能区命令时出错：" & Err.Description, vbExclamation, "AttachLink"
End Sub

'getEnabled（ByRef 回填）。只做结构判定：有可编辑的底稿才可用。
'「打开源工作簿」只在拾取进行中可用（状态变化时 AttachLinkCellRef 会主动 Refresh）。
'「关于」组的两个按钮始终可用（不依赖工作簿：它们只启动安装器或弹出帮助手册）。
Public Sub AttachLinkRibbon_GetEnabled(ByVal control As Object, ByRef enabled As Variant)
    Dim id As String, ok As Boolean
    On Error Resume Next
    enabled = True
    id = ""
    If Not control Is Nothing Then id = control.Id
    Select Case id
        Case ID_UPDATE_CHECK, ID_UPDATE_HELP
            enabled = True
        Case ID_CELLREF_OPEN
            ok = AttachLinkRibbon_IsEditable(ActiveWorkbook)
            enabled = ok And AttachLinkCellRef_IsPicking()
        Case Else
            enabled = AttachLinkRibbon_IsEditable(ActiveWorkbook)
    End Select
End Sub

'getLabel（ByRef 回填）：拾取开关的文字（拾取中变为「结束拾取」）和「实时预览」的两行状态文字（内容 / 提示）。
'取值按控件 id 分发在 LabelFor / ScreentipFor / SupertipFor 三个私有函数里（TestCallback 借它们验证接线），回调只做一层转发。
Public Sub AttachLinkRibbon_GetLabel(ByVal control As Object, ByRef label As Variant)
    On Error Resume Next
    label = ""
    If Not control Is Nothing Then label = LabelFor(CStr(control.Id))
End Sub

Private Function LabelFor(ByVal id As String) As String
    On Error Resume Next
    Select Case id
        Case ID_CELLREF_PICK
            LabelFor = AttachLinkCellRef_PickLabel()
        Case ID_CELLREF_CONTENT
            LabelFor = AttachLinkCellRef_ContentText()
        Case ID_CELLREF_TIP
            LabelFor = AttachLinkCellRef_TipText()
        Case Else
            LabelFor = ""
    End Select
End Function

'getScreentip（ByRef 回填）：拾取开关的提示，以及实时预览两行各自的标题（内容 / 提示）。
Public Sub AttachLinkRibbon_GetScreentip(ByVal control As Object, ByRef screentip As Variant)
    On Error Resume Next
    screentip = ""
    If Not control Is Nothing Then screentip = ScreentipFor(CStr(control.Id))
End Sub

Private Function ScreentipFor(ByVal id As String) As String
    On Error Resume Next
    Select Case id
        Case ID_CELLREF_PICK
            ScreentipFor = AttachLinkCellRef_PickScreentip()
        Case ID_CELLREF_CONTENT
            ScreentipFor = "内容预览（← 取自哪个源格子　→ 写到哪个目标格）"
        Case ID_CELLREF_TIP
            ScreentipFor = "提示（下一步怎么做，或最近一次写入的结果）"
        Case Else
            ScreentipFor = ""
    End Select
End Function

'getSupertip（ByRef 回填）：实时预览两行各自的完整信息——功能区一行显示不下时，鼠标停上去看全文
'（内容行：源格全文 + 来源和去向的完整路径；提示行：底稿和当前目标格）。
Public Sub AttachLinkRibbon_GetSupertip(ByVal control As Object, ByRef supertip As Variant)
    On Error Resume Next
    supertip = ""
    If Not control Is Nothing Then supertip = SupertipFor(CStr(control.Id))
End Sub

Private Function SupertipFor(ByVal id As String) As String
    On Error Resume Next
    Select Case id
        Case ID_CELLREF_PICK
            SupertipFor = AttachLinkCellRef_PickSupertip()
        Case ID_CELLREF_CONTENT
            SupertipFor = AttachLinkCellRef_ContentTip()
        Case ID_CELLREF_TIP
            SupertipFor = AttachLinkCellRef_TipTip()
        Case Else
            SupertipFor = ""
    End Select
End Function

'getPressed（ByRef 回填）：拾取开关是否按下。
Public Sub AttachLinkRibbon_GetPressed(ByVal control As Object, ByRef pressed As Variant)
    On Error Resume Next
    pressed = False
    pressed = AttachLinkCellRef_IsPicking()
End Sub

'让功能区重新取一遍 getEnabled / getLabel / getPressed / getSupertip。只在拾取状态变化之后调用。
Public Sub AttachLinkRibbon_Refresh()
    On Error Resume Next
    If rib Is Nothing Then Exit Sub
    rib.Invalidate
End Sub

'工作簿是否可编辑（不是 Nothing、不是加载项自身、不是别的加载项）。
Public Function AttachLinkRibbon_IsEditable(ByVal wb As Object) As Boolean
    On Error Resume Next
    AttachLinkRibbon_IsEditable = False
    If wb Is Nothing Then Exit Function
    If wb Is ThisWorkbook Then Exit Function
    If wb.IsAddin Then Exit Function
    AttachLinkRibbon_IsEditable = True
End Function

'自检（隐藏实例里也能跑：功能区不加载时 rib 是 Nothing，这里不依赖它）。
Public Function AttachLinkRibbon_SelfTest() As Boolean
    On Error Resume Next
    AttachLinkRibbon_SelfTest = (Len(ATTACHLINK_RIBBON_TAB_ID) > 0) _
        And (Not AttachLinkRibbon_IsEditable(ThisWorkbook)) _
        And (Not AttachLinkRibbon_IsEditable(Nothing))
End Function

'编译探针入口：按名字逐个调用回调，返回 "OK …" 或 "ERR …"（供 scripts\test-compile-probe.ps1 用）。
'用一个没有 Id 属性的普通对象当「假控件」，验证每个回调在各种环境下都不会抛出未处理的错误。
'可选 controlId：给出控件 id（如 AttachLink.CellRef.Tip）时，三个取值回调改为按该 id 返回文字（"OK … => 文字"），
'供 scripts\test-cellref.ps1 验证「标记里的控件 id、本模块的分发、CellRef 的文字函数」三者接在一起
'（Application.Run 不能把 ByRef 参数带回来，所以不走回调本身）。
Public Function AttachLinkRibbon_TestCallback(ByVal procName As String, Optional ByVal controlId As Variant) As String
    Dim fake As Object, v As Variant, cid As String
    On Error GoTo Fail
    Set fake = ThisWorkbook
    v = Empty
    cid = ""
    If Not IsMissing(controlId) Then cid = CStr(controlId)
    Select Case procName
        Case "AttachLinkRibbon_OnLoad"
            AttachLinkRibbon_OnLoad Nothing
        Case "AttachLinkRibbon_OnAction"
            AttachLinkRibbon_OnAction fake
        Case "AttachLinkRibbon_OnToggle"
            AttachLinkRibbon_OnToggle fake, False
        Case "AttachLinkRibbon_GetEnabled"
            AttachLinkRibbon_GetEnabled fake, v
        Case "AttachLinkRibbon_GetLabel"
            If Len(cid) > 0 Then v = LabelFor(cid) Else AttachLinkRibbon_GetLabel fake, v
        Case "AttachLinkRibbon_GetScreentip"
            If Len(cid) > 0 Then v = ScreentipFor(cid) Else AttachLinkRibbon_GetScreentip fake, v
        Case "AttachLinkRibbon_GetSupertip"
            If Len(cid) > 0 Then v = SupertipFor(cid) Else AttachLinkRibbon_GetSupertip fake, v
        Case "AttachLinkRibbon_GetPressed"
            AttachLinkRibbon_GetPressed fake, v
        Case "AttachLinkRibbon_Refresh"
            AttachLinkRibbon_Refresh
        Case "AttachLinkRibbon_IsEditable"
            v = AttachLinkRibbon_IsEditable(fake)
        Case "AttachLinkRibbon_SelfTest"
            v = AttachLinkRibbon_SelfTest()
        Case Else
            Err.Raise 5, , "未知回调：" & procName
    End Select
    AttachLinkRibbon_TestCallback = "OK " & procName & " => " & CStr(v)
    Exit Function
Fail:
    AttachLinkRibbon_TestCallback = "ERR " & procName & " " & Err.Number & " " & Err.Description
End Function

'没有可编辑的底稿时给一句提示并返回 False（各入口在「没有工作簿」时本来就是静默退出，功能区上需要说明原因）。
Private Function GuardEditable() As Boolean
    On Error Resume Next
    GuardEditable = AttachLinkRibbon_IsEditable(ActiveWorkbook)
    If Not GuardEditable Then
        MsgBox MSG_NO_BOOK, vbInformation, "AttachLink"
    End If
End Function

'把 Variant 转成布尔（Office 传进来的 pressed 是 Boolean，这里兼容字符串形式）。
Private Function ToBool(ByVal v As Variant) As Boolean
    On Error Resume Next
    ToBool = False
    If VarType(v) = vbBoolean Then
        ToBool = CBool(v)
    ElseIf VarType(v) = vbString Then
        ToBool = (StrComp(CStr(v), "True", vbTextCompare) = 0)
    End If
End Function
