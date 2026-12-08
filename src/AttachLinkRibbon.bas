Attribute VB_Name = "AttachLinkRibbon"
'=====================================================================
' AttachLinkRibbon —— 顶部功能区「AttachLink」选项卡的回调模块（1.7.1 新增）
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

Private Const MSG_NO_BOOK As String = "当前没有可编辑的底稿。请先打开或新建一份工作簿。"

' 功能区对象（晚绑定）。只有可见实例里功能区加载后才有值，隐藏实例里一直是 Nothing
Private rib As Object

Public Sub AttachLinkRibbon_OnLoad(ByVal ribbon As Object)
    On Error Resume Next
    Set rib = ribbon
End Sub

' 所有 button 的 onAction：按控件 id 分发到 AttachLink.bas 里原来的入口过程（与 1.7.0 右键菜单
' 是同一批过程，各自的前置检查和提示都在过程里，这里不重复）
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
        Case Else
            ' 不认识的控件 id：什么都不做
    End Select
    Exit Sub
Fail:
    MsgBox "执行功能区命令时出错：" & Err.Description, vbExclamation, "AttachLink"
End Sub

' 所有 button 的 getEnabled：没有可编辑的工作簿时（没打开工作簿、活动的是本加载项或是别的加载项）
' 十个业务按钮全部置灰；各功能自己的前置条件（未保存、选区不对、没有链接等）仍由入口过程提示。
' 「检查更新」与工作簿无关，什么时候都能点
Public Sub AttachLinkRibbon_GetEnabled(ByVal control As Object, ByRef enabled As Variant)
    On Error Resume Next
    enabled = EnabledFor(CStr(control.Id))
End Sub

Private Function EnabledFor(ByVal controlId As String) As Boolean
    EnabledFor = True
    On Error Resume Next
    If controlId <> ID_CHECK_UPDATE Then EnabledFor = AttachLinkRibbon_IsEditable(ActiveWorkbook)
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
             ID_ARCHIVE_MIGRATE, ID_DELETE_ATTACHMENT, ID_CLEAR_SELECTION, ID_CHECK_UPDATE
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
        And (Not AttachLinkRibbon_IsEditable(ThisWorkbook)) _
        And (Not AttachLinkRibbon_IsEditable(Nothing))
End Function

' 测试钩子：Application.Run 拿不到 ByRef 实参，这里把各个回调的结果以字符串返回。
' controlId 可选：取值类回调按它取值。processName 认这些：
'   AttachLinkRibbon_Loaded       功能区是否已加载（可见实例里 onLoad 跑过）
'   AttachLinkRibbon_GetEnabled   指定控件 id 当前是否可用
'   AttachLinkRibbon_IsEditable   当前活动工作簿是否可编辑
'   AttachLinkRibbon_HasControl   控件 id 是否在分发表里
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
