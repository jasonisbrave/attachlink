Attribute VB_Name = "AttachLinkRibbon"
'=====================================================================
' AttachLinkRibbon —— 顶部功能区「AttachLink」选项卡的回调模块（1.7.1 新增）
' 1.7.3 加「引用」组：底稿引用 + 拾取单元格开关（onAction 走本模块的 OnToggle）+ 打开源工作簿 /
' 插入引用 + 两行实时预览（labelControl），标签与提示按控件 id 动态取，正文在 AttachLinkCellRef.bas
'---------------------------------------------------------------------
' 标记：src\ribbon\customUI.xml（build\inject-ribbon.ps1 原样注入 xlam）
' 回调约定——违反任何一条都可能让 Excel 崩溃，或者静默丢弃整个功能区：
'   - 全部晚绑定：形参一律 As Object / Variant，不引用 Office 类型库（与 AttachLink.bas 的 WPS 约定一致）
'   - button 的 onAction 是 1 个参数，toggleButton 是 2 个，dropDown 是 3 个；取值回调形如
'     (ByVal control As Object, ByRef x As Variant)。形参个数或类型不符 = Excel 在 VBE7.DLL 里崩溃
'   - 不能有 Optional 形参；每个回调都要有 On Error 兜底（未处理的错误会变成模态对话框）
'   - 不读 control.Context（没有活动工作簿时它是 Nothing）
'   - 隐藏的自动化实例根本不加载功能区，onLoad 不会被调用。所以看门狗用的在位标记在
'     AttachLink.bas 的 RegisterBeacon 里同步注册，不依赖本模块
' 可测性：Application.Run 拿不到 ByRef 返回值，取值逻辑放在私有的 *For 过程里，
'   经 AttachLinkRibbon_TestCallback(过程名, 控件 id) 以字符串取回
'=====================================================================
Option Explicit

' 选项卡 id（test-ribbon / 排障用）。选项卡没有定位属性，Excel 把它排在标签行最后
Public Const ATTACHLINK_RIBBON_TAB_ID As String = "AttachLink.Tab"

' 控件 id（与 customUI.xml 一一对应；build\assert-ribbon.ps1 交叉核对）
Private Const ID_INSERT_FILES As String = "AttachLink.InsertFiles"            ' 链接 / 附件链接（大）
Private Const ID_INSERT_FOLDER As String = "AttachLink.InsertFolder"          ' 链接 / 文件夹引用
Private Const ID_INSERT_CROSSREF As String = "AttachLink.InsertCrossRef"      ' 链接 / 底稿引用
Private Const ID_RENAME_LINK As String = "AttachLink.RenameLink"              ' 链接 / 重命名
Private Const ID_BUILD_INDEX As String = "AttachLink.BuildIndex"              ' 附件管理 / 清单体检（大）
Private Const ID_REPAIR As String = "AttachLink.Repair"                       ' 附件管理 / 断链修复
Private Const ID_UPDATE_VERSION As String = "AttachLink.UpdateVersion"        ' 附件管理 / 版本更新
Private Const ID_ARCHIVE_MIGRATE As String = "AttachLink.ArchiveMigrate"      ' 归档清理 / 归档迁移（大）
Private Const ID_DELETE_ATTACHMENT As String = "AttachLink.DeleteAttachment"  ' 归档清理 / 附件删除
Private Const ID_CLEAR_SELECTION As String = "AttachLink.ClearSelection"      ' 归档清理 / 清除链接
Private Const ID_CHECK_UPDATE As String = "AttachLink.CheckUpdate"            ' 更新 / 检查更新
Private Const ID_CELLREF_PICK As String = "AttachLink.CellRef.Pick"           ' 引用 / 拾取单元格（开关，大）
Private Const ID_CELLREF_OPEN As String = "AttachLink.CellRef.Open"           ' 引用 / 打开源工作簿
Private Const ID_CELLREF_INSERT As String = "AttachLink.CellRef.Insert"       ' 引用 / 插入引用（大）
Private Const ID_CELLREF_COPY_LABEL As String = "AttachLink.CellRef.CopyLabel"   ' 引用 / 预览：源格内容
Private Const ID_CELLREF_PASTE_LABEL As String = "AttachLink.CellRef.PasteLabel" ' 引用 / 预览：下一步怎么做

Private Const MSG_NO_BOOK As String = "当前没有可编辑的底稿。请先打开或新建一份工作簿。"

' 功能区对象（晚绑定）。只有可见实例里功能区加载后才有值，隐藏实例里一直是 Nothing
Private rib As Object

Public Sub AttachLinkRibbon_OnLoad(ByVal ribbon As Object)
    On Error Resume Next
    Set rib = ribbon
End Sub

' 所有 button 的 onAction：按控件 id 分发到 AttachLink.bas 里原来的入口过程（与 1.7.0 右键菜单
' 是同一批过程，各自的前置检查和提示都在过程里，这里不重复）。拾取相关的两个入口在
' AttachLinkCellRef.bas。toggleButton 的 onAction 是 2 个参数，走下面的 OnToggle
Public Sub AttachLinkRibbon_OnAction(ByVal control As Object)
    Dim id As String
    On Error Resume Next
    id = ""
    id = control.Id
    On Error GoTo Fail
    Select Case id
        Case ID_INSERT_FILES:      If GuardEditable() Then AttachLink_Insert
        Case ID_INSERT_FOLDER:     If GuardEditable() Then AttachLink_InsertFolder
        Case ID_INSERT_CROSSREF:   If GuardEditable() Then AttachLink_InsertCrossRef
        Case ID_RENAME_LINK:       If GuardEditable() Then AttachLink_RenameLink
        Case ID_BUILD_INDEX:       If GuardEditable() Then AttachLink_BuildIndex
        Case ID_REPAIR:            If GuardEditable() Then AttachLink_Repair
        Case ID_UPDATE_VERSION:    If GuardEditable() Then AttachLink_UpdateVersion
        Case ID_ARCHIVE_MIGRATE:   If GuardEditable() Then AttachLink_ArchiveMigrate
        Case ID_DELETE_ATTACHMENT: If GuardEditable() Then AttachLink_DeleteAttachment
        Case ID_CLEAR_SELECTION:   If GuardEditable() Then AttachLink_ClearSelection
        Case ID_CHECK_UPDATE:      AttachLink_CheckUpdate    ' 与工作簿无关，不要求有可编辑的底稿
        Case ID_CELLREF_OPEN:      If GuardEditable() Then AttachLinkCellRef_OpenSource
        Case ID_CELLREF_INSERT:    If GuardEditable() Then AttachLinkCellRef_Insert
        Case Else
            ' 不认识的控件 id：什么都不做
    End Select
    Exit Sub
Fail:
    MsgBox "执行功能区命令时出错：" & Err.Description, vbExclamation, "AttachLink"
End Sub

' toggleButton 的 onAction：2 个参数（control, pressed）。只有「拾取单元格」一个开关：
' 按下 = 开始拾取，再按 = 结束拾取；拾取没起来（选区不对等）就重绘一次，让开关回到实际状态。
' 结束 / 开始的状态与提示都由 AttachLinkCellRef 维护，这里只转发外加刷新
Public Sub AttachLinkRibbon_OnToggle(ByVal control As Object, ByVal pressed As Variant)
    On Error Resume Next
    If ToBool(pressed) Then
        AttachLinkCellRef_StartPick
    Else
        AttachLinkCellRef_Cancel
    End If
    AttachLinkRibbon_Refresh
End Sub

' labelControl 与动态标签按钮共用：按控件 id 取文字。任何情况下都不能返回空串
' （空的 label / screentip 会让 Excel 静默丢弃整个功能区）
Public Sub AttachLinkRibbon_GetLabel(ByVal control As Object, ByRef label As Variant)
    On Error Resume Next
    label = LabelFor(CStr(control.Id))
End Sub

Public Sub AttachLinkRibbon_GetScreentip(ByVal control As Object, ByRef screentip As Variant)
    On Error Resume Next
    screentip = ScreentipFor(CStr(control.Id))
End Sub

Public Sub AttachLinkRibbon_GetSupertip(ByVal control As Object, ByRef supertip As Variant)
    On Error Resume Next
    supertip = SupertipFor(CStr(control.Id))
End Sub

' toggleButton 的按下状态：拾取中 = 按下
Public Sub AttachLinkRibbon_GetPressed(ByVal control As Object, ByRef pressed As Variant)
    On Error Resume Next
    pressed = AttachLinkCellRef_IsPicking()
End Sub

Private Function LabelFor(ByVal controlId As String) As String
    Select Case controlId
        Case ID_CELLREF_PICK:        LabelFor = AttachLinkCellRef_PickLabel()
        Case ID_CELLREF_COPY_LABEL:  LabelFor = AttachLinkCellRef_ContentText()
        Case ID_CELLREF_PASTE_LABEL: LabelFor = AttachLinkCellRef_TipText()
        Case ID_CELLREF_OPEN:        LabelFor = "打开源工作簿"
        Case ID_CELLREF_INSERT:      LabelFor = "插入引用"
    End Select
    ' 已知控件不回空串（空标签会丢整个功能区）；不认识的 id 返回空串（测试用）
    Select Case controlId
        Case ID_CELLREF_PICK, ID_CELLREF_COPY_LABEL, ID_CELLREF_PASTE_LABEL, ID_CELLREF_OPEN, ID_CELLREF_INSERT
            If Len(LabelFor) = 0 Then LabelFor = "—"
    End Select
End Function

Private Function ScreentipFor(ByVal controlId As String) As String
    Select Case controlId
        Case ID_CELLREF_PICK:        ScreentipFor = AttachLinkCellRef_PickScreentip()
        Case ID_CELLREF_COPY_LABEL:  ScreentipFor = "内容预览（← 取自哪个源格子　→ 写到哪个目标格）"
        Case ID_CELLREF_PASTE_LABEL: ScreentipFor = "提示（下一步怎么做，或最近一次写入的结果）"
        Case ID_CELLREF_OPEN:        ScreentipFor = "打开源工作簿"
        Case ID_CELLREF_INSERT:      ScreentipFor = "引用选定单元格"
    End Select
    Select Case controlId
        Case ID_CELLREF_PICK, ID_CELLREF_COPY_LABEL, ID_CELLREF_PASTE_LABEL, ID_CELLREF_OPEN, ID_CELLREF_INSERT
            If Len(ScreentipFor) = 0 Then ScreentipFor = "—"
    End Select
End Function

Private Function SupertipFor(ByVal controlId As String) As String
    Select Case controlId
        Case ID_CELLREF_PICK:        SupertipFor = AttachLinkCellRef_PickSupertip()
        Case ID_CELLREF_COPY_LABEL:  SupertipFor = AttachLinkCellRef_ContentTip()
        Case ID_CELLREF_PASTE_LABEL: SupertipFor = AttachLinkCellRef_TipTip()
        Case ID_CELLREF_OPEN:        SupertipFor = "以只读方式打开；没改过的副本在结束拾取时自动关闭、不保存，改过的保留。也可直接切到已打开的源工作簿。"
        Case ID_CELLREF_INSERT:      SupertipFor = "把预览里的源格写进目标格；没拾取时先开始拾取，每点一次写下一格，写完自动结束。写入的是内容快照，点单元格可跳回源格。"
    End Select
    Select Case controlId
        Case ID_CELLREF_PICK, ID_CELLREF_COPY_LABEL, ID_CELLREF_PASTE_LABEL, ID_CELLREF_OPEN, ID_CELLREF_INSERT
            If Len(SupertipFor) = 0 Then SupertipFor = "—"
    End Select
End Function

' 所有 button 的 getEnabled：没有可编辑的工作簿时（没打开工作簿、活动的是本加载项或是别的加载项）
' 「检查更新」与工作簿无关，什么时候都能点
Public Sub AttachLinkRibbon_GetEnabled(ByVal control As Object, ByRef enabled As Variant)
    On Error Resume Next
    enabled = EnabledFor(CStr(control.Id))
End Sub

Private Function EnabledFor(ByVal controlId As String) As Boolean
    EnabledFor = True
    On Error Resume Next
    If controlId <> ID_CHECK_UPDATE Then EnabledFor = AttachLinkRibbon_IsEditable(ActiveWorkbook)
    ' 「打开源工作簿」只在拾取期间有意义：还没拾取时置灰
    If controlId = ID_CELLREF_OPEN Then
        If Not AttachLinkCellRef_IsPicking() Then EnabledFor = False
    End If
End Function

' 这份工作簿能不能放附件链接：Nothing（没打开工作簿）、本加载项自己、别的加载项都不行
Public Function AttachLinkRibbon_IsEditable(ByVal wb As Object) As Boolean
    On Error Resume Next
    If wb Is Nothing Then Exit Function
    If wb Is ThisWorkbook Then Exit Function
    If wb.IsAddin Then Exit Function
    AttachLinkRibbon_IsEditable = True
End Function

' 控件 id 是否在本模块的分发表里（测试与排障用）
Public Function AttachLinkRibbon_HasControl(ByVal controlId As String) As Boolean
    Select Case controlId
        Case ID_INSERT_FILES, ID_INSERT_FOLDER, ID_INSERT_CROSSREF, ID_RENAME_LINK, _
             ID_BUILD_INDEX, ID_REPAIR, ID_UPDATE_VERSION, _
             ID_ARCHIVE_MIGRATE, ID_DELETE_ATTACHMENT, ID_CLEAR_SELECTION, ID_CHECK_UPDATE, _
             ID_CELLREF_PICK, ID_CELLREF_OPEN, ID_CELLREF_INSERT, _
             ID_CELLREF_COPY_LABEL, ID_CELLREF_PASTE_LABEL
            AttachLinkRibbon_HasControl = True
    End Select
End Function

' 重绘功能区（重新取一遍 getEnabled 等动态值）。功能区没加载过时什么都不做
Public Sub AttachLinkRibbon_Refresh()
    On Error Resume Next
    If rib Is Nothing Then Exit Sub
    rib.Invalidate
End Sub

' 构建脚本用：确认模块可以编译、分发表与标记对得上
Public Function AttachLinkRibbon_SelfTest() As Boolean
    On Error Resume Next
    AttachLinkRibbon_SelfTest = (Len(ATTACHLINK_RIBBON_TAB_ID) > 0) _
        And AttachLinkRibbon_HasControl("AttachLink.InsertFiles") _
        And AttachLinkRibbon_HasControl("AttachLink.CheckUpdate") _
        And AttachLinkRibbon_HasControl("AttachLink.CellRef.Pick") _
        And AttachLinkRibbon_HasControl("AttachLink.CellRef.Open") _
        And AttachLinkRibbon_HasControl("AttachLink.CellRef.Insert") _
        And AttachLinkRibbon_HasControl("AttachLink.CellRef.CopyLabel") _
        And AttachLinkRibbon_HasControl("AttachLink.CellRef.PasteLabel") _
        And (Not AttachLinkCellRef_IsPicking()) _
        And (Not AttachLinkRibbon_IsEditable(ThisWorkbook)) _
        And (Not AttachLinkRibbon_IsEditable(Nothing))
End Function

' 测试钩子：Application.Run 拿不到 ByRef 实参，这里把各个回调的结果以字符串返回。
' controlId 可选：取值类回调按它取值。processName 认这些：
'   AttachLinkRibbon_Loaded       功能区是否已加载（可见实例里 onLoad 跑过）
'   AttachLinkRibbon_GetEnabled   指定控件 id 当前是否可用
'   AttachLinkRibbon_IsEditable   当前活动工作簿是否可编辑
'   AttachLinkRibbon_HasControl   控件 id 是否在分发表里
'   AttachLinkRibbon_GetLabel     指定控件 id 当前的标签文字（动态标签按钮与预览行）
'   AttachLinkRibbon_GetScreentip 指定控件 id 当前的屏幕提示
'   AttachLinkRibbon_GetSupertip  指定控件 id 当前的详细说明
'   AttachLinkRibbon_GetPressed   拾取开关当前是否按下
'   AttachLinkRibbon_OnAction     用假控件走一遍分发（没有 id，落在「不认识」分支，不会触发任何功能）
'   AttachLinkRibbon_SelfTest
Public Function AttachLinkRibbon_TestCallback(ByVal procName As String, Optional ByVal controlId As Variant) As String
    Dim v As Variant
    On Error GoTo Fail
    Select Case procName
        Case "AttachLinkRibbon_Loaded":      v = Not (rib Is Nothing)
        Case "AttachLinkRibbon_GetEnabled":  v = EnabledFor(CStr(controlId))
        Case "AttachLinkRibbon_IsEditable":  v = AttachLinkRibbon_IsEditable(ActiveWorkbook)
        Case "AttachLinkRibbon_HasControl":  v = AttachLinkRibbon_HasControl(CStr(controlId))
        Case "AttachLinkRibbon_GetLabel":    v = LabelFor(CStr(controlId))
        Case "AttachLinkRibbon_GetScreentip": v = ScreentipFor(CStr(controlId))
        Case "AttachLinkRibbon_GetSupertip": v = SupertipFor(CStr(controlId))
        Case "AttachLinkRibbon_GetPressed":  v = AttachLinkCellRef_IsPicking()
        Case "AttachLinkRibbon_OnAction":    AttachLinkRibbon_OnAction ThisWorkbook: v = "已分发"
        Case "AttachLinkRibbon_SelfTest":    v = AttachLinkRibbon_SelfTest()
        Case Else: Err.Raise 5, , "未知回调：" & procName
    End Select
    AttachLinkRibbon_TestCallback = "OK " & procName & " => " & CStr(v)
    Exit Function
Fail:
    AttachLinkRibbon_TestCallback = "ERR " & procName & " " & Err.Number & " " & Err.Description
End Function

Private Function GuardEditable() As Boolean
    On Error Resume Next
    GuardEditable = AttachLinkRibbon_IsEditable(ActiveWorkbook)
    If Not GuardEditable Then MsgBox MSG_NO_BOOK, vbInformation, "AttachLink"
End Function

' onAction 第二个参数（pressed）一律按布尔看待；取不出时当作「没按下」
Private Function ToBool(ByVal v As Variant) As Boolean
    On Error Resume Next
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    ToBool = CBool(v)
End Function
