Attribute VB_Name = "AttachLinkCellRef"
' 「引用单元格」（2.0 移植，1.7.3，2026-12-11）：把另一份工作簿里某个单元格的内容，直接显示到底稿选中的单元格里。
' 操作流（功能区「AttachLink」选项卡）：
'   1. 在底稿里选中目标格子（可以是一列里的多个），点「拾取单元格」——按钮变为「结束拾取」，进入拾取；
'   2. 点「打开源工作簿」（只读打开，不复制），或直接切换到已经打开的源工作簿；
'   3. 在源工作簿里点选要引用的格子（可以换工作表）——功能区「引用单元格」里隔出来的「实时预览」立刻更新：
'      「内容」行显示源格内容并用箭头带出取自哪里、写到哪格，「提示」行说下一步怎么做，点别的格子就换。
'      打开源工作簿那一刻的活动单元格不算拾取结果，
'      用户点选之前显示的是下一步指引；
'   4. 点「插入引用」——把功能区当前显示的格子写进当前目标格；一批有多个目标格时自动轮到下一格，
'      写完最后一块提示「这一批已写完」。当前位置和显示的不是同一个格子时（例如点的就是打开时的
'      活动单元格、或者别处把事件关了）只把当前格子显示出来，不直接写，再点一次才写；
'   5. 再点一次「结束拾取」随时取消；由本功能打开的源工作簿在拾取结束时一并关闭（不保存）。
' 实时预览靠类模块 AttachLinkPickListener——一个只在拾取中存在的应用程序级 SelectionChange / SheetActivate 监听
' （点格子走前者，换工作表走后者；不往 ThisWorkbook 里加常驻事件过程，原因见那个类模块的头注）。
' 写入形式由 ATTACHLINK_CELLREF_FORM 决定；真正写格子的只有 AttachLinkCellRef_WriteCellRef。
' 纪律：宿主对象一律 As Object（WPS 晚绑定）；对用户的反馈优先写在功能区「提示」行里，只有出错、
'       拾取被动结束时才弹框；不用 StatusBar；事件过程里不关闭工作簿。
Option Explicit

'写入形式："link" = 普通超链接 + 内容快照（默认，与附件链接同一约定）；"formula" = 外部引用公式（内容随源更新）
Public Const ATTACHLINK_CELLREF_FORM As String = "link"
'实时预览开关（逃生口）：False = 不创建监听；点「插入引用」时按「当前格子」两步确认，功能仍可用。
Public Const ATTACHLINK_CELLREF_LIVE As Boolean = True

Private Const CELLREF_TEXT_MAX As Long = 200       '快照最长字符数
Private Const CELLREF_LINE_WIDTH As Double = 56    '实时预览每一行最宽多少个全角字（实测 1 个全角字约 12 逻辑像素，一行约 670 像素）
Private Const CELLREF_NAME_MAX As Double = 16      '行内显示的工作簿名最宽多少个全角字
Private Const CELLREF_SHEET_MAX As Double = 12     '行内显示的工作表名最宽多少个全角字
Private Const CELLREF_TARGET_MAX As Long = 200     '一批最多拾取多少个目标格
Private Const CELLREF_CONTENT_MIN As Double = 12    '内容行里给内容本身至少留多少个全角字（其余让给「← 取自 → 写到」）
Private Const CELLREF_PATH_MAX As Long = 400        '屏幕提示里完整路径最长字符数
Private Const CELLREF_TIP_MAX As Long = 1000        '屏幕提示全文上限（Office 的提示框最多约 1024 个字符）
Private Const XL_WORKSHEET As Long = -4167         'xlWorksheet
Private Const WRITE_GUARD_SEC As Single = 0.6      '写入后这段时间里的再次点击按误双击忽略

Private picking As Boolean          '拾取进行中
Private tgtWb As Object             '底稿
Private tgtCells As Collection      '目标格（按拾取顺序）
Private tgtIndex As Long            '下一个要写入的目标格序号
Private srcWb As Object             '源工作簿（已打开或已点选过）
Private srcWbName As String           '源工作簿名的留底（源工作簿被用户关掉后对象读不到名字，内容行仍要带出「取自」哪里）
Private srcWbPath As String           '源工作簿完整路径的留底（同上，屏幕提示里用）
Private srcSheet As String          '已点选的源工作表名
Private srcAddr As String           '已点选的源格（绝对地址）；空串 = 用户还没点选
Private openedByUs As Object        '由「打开源工作簿」打开的只读副本（拾取结束时关闭）
Private previewText As String        '当前源格的内容快照
'提示行里的这句话是不是「仍有源副本开着」的说明：是的话显示时按副本当前状态重新生成，
'免得用户把副本保存 / 另存之后还在讲「还没保存」、还点名旧文件名（oracle D5-D4-02）。
Private lastMsgIsKept As Boolean
Private lastMsg As String           '最近一次结果或提醒（√ / ！ 开头；空 = 没有提示）
Private batchDone As Boolean        '上一批已全部写完（未拾取时提示「再点拾取」）
Private doneWb As String            '上一批写进了哪份底稿（文件名）
Private doneRange As String         '上一批写完了哪些格子（如 Sheet1!B2:B4）
'会话锚点（2026-12-11 用户反馈「切换工作簿后引用区跟着变」）：结束拾取后不丢上一批的底稿与目标格——
'空闲时在别的工作簿里点「插入引用」据此提示先切回去，结束拾取时据此把用户送回那片区域。
Private hostWb As Object            '上一次拾取的底稿（卸载时清）
Private hostSheet As String         '目标工作表名
Private hostAddrs As Collection     '目标格地址（字符串，按拾取顺序）
Private listener As Object          'AttachLinkPickListener 实例，仅拾取中存在
Private inOpen As Boolean           'OpenSource / UseSource 执行中：打开 / 激活带出的选中不算用户点选
Private lastOpenNote As String      '最近一次「打开源工作簿」给用户的说明（成功时为空；测试钩子带进返回值）
Private lastOpenReturnedNothing As Boolean   '最近一次打开源工作簿时 Open 没报错却没交回工作簿（每次调用重置；测试钩子带进返回值）
Private testNoMsg As Boolean        '测试钩子专用：为 True 时不弹 MsgBox（隐藏实例里弹框会卡住脚本、落到桌面）
Private lastWriteTick As Single     '上一次写入完成的时刻（Timer），防双击连写两格
Private openedSaved As Boolean      '打开源副本那一刻的 .Saved（True = 打开时是干净的；False = 一打开就带未保存状态）
Private keptSourceNote As String    '上一次没收掉的源副本留给用户的话（改过的副本不自动关；下一次拾取时带出来，别被引导语盖掉）
Private keptSourceIsStale As Boolean 'keptSourceNote 说的是「仍开着、归加载项所有」的副本（与 staleOwns 关联），供 RememberKept 记下来源
Private staleOwns As Collection     '仍打开、归加载项所有的源副本：关不掉的干净副本 + 改过而保留的副本，可有多本（2026-12-09 oracle D2-01 / D4-N1）
Private staleNoteTexts As Collection '与 staleOwns 一一对应的说明文字（「源工作簿「X」没能自动关闭」/「改过、没有自动关闭」）
Private staleDirty As Collection    '与 staleOwns 一一对应的类别：0 = 关不掉的干净副本（下次拾取 / 退出时再试）；1 = 用户改过 / 另存过（不再自动关）
Private savedKeptIsStale As Boolean 'savedKeptNote 说的是 staleOwns 里的副本：它被用户手动关掉后这条说明就不再带出来（D2-02）
Private testCloseFailCount As Long  '测试钩子专用：接下来 n 次 Close 一律失败（生产恒为 0）
Private testHalfOpenNote As Boolean '测试钩子专用：让 Open「交回对象但报错」，验证半开错误分支（2026-12-09 oracle D3-01；生产恒为 False）
Private lastOpenConflict As Boolean '最近一次打开源工作簿时因「同名工作簿已打开」被拒（测试钩子带进返回值）
Private savedKeptNote As String     '上一轮改过、没自动关的源副本说明（下一次拾取的引导语之后仍带出来）

Public Function AttachLinkCellRef_IsPicking() As Boolean
    On Error Resume Next
    If picking Then
        If Not WorkbookIsOpen(tgtWb) Then
            '底稿在拾取途中被用户关了、还没等到下一次点选事件：功能区一刷新就在这里结束拾取（不关闭工作簿——
            '这里是功能区的取值回调；只读副本留给下次拾取或卸载时关）
            ResetSession
            Note TargetGoneNote()
        End If
    End If
    AttachLinkCellRef_IsPicking = picking
End Function

'已经点选了具体的源格（可以写入）。
Public Function AttachLinkCellRef_HasSource() As Boolean
    On Error Resume Next
    AttachLinkCellRef_HasSource = False
    If Not picking Then Exit Function
    If srcWb Is Nothing Then Exit Function
    AttachLinkCellRef_HasSource = (Len(srcAddr) > 0)
End Function

'实时预览的监听是否已绑定（测试用；拾取中且 ATTACHLINK_CELLREF_LIVE 为 True 时应为 True）。
Public Function AttachLinkCellRef_ListenerBound() As Boolean
    On Error Resume Next
    AttachLinkCellRef_ListenerBound = (Not listener Is Nothing)
End Function

'自检用：拾取监听类能创建、能绑定到 Application（不开始拾取，立即释放）。
Public Function AttachLinkCellRef_ListenerWorks() As Boolean
    Dim probe As Object
    On Error Resume Next
    Set probe = New AttachLinkPickListener
    If probe Is Nothing Then Exit Function
    Set probe.app = Application
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    Set probe = Nothing
    AttachLinkCellRef_ListenerWorks = True
End Function

'开始拾取：把底稿当前选区（第一个区域的第一列）记为目标格。
Public Function AttachLinkCellRef_StartPick() As Boolean
    Dim wb As Object, sel As Object, cell As Object, tgt As Object, prev As Object, n As Long
    Dim keptMsg As String
    On Error GoTo Fail
    AttachLinkCellRef_StartPick = False
    If picking Then
        AttachLinkCellRef_StartPick = True
        Exit Function
    End If
    ' 新一轮拾取：上一轮留在提示行里的话不再继续显示，否则它会盖掉新会话的引导语
    ' （2026-12-09 oracle D2-02：改过的副本 Cancel 后 lastMsg 与 savedKeptNote 同时有内容，只清后者不够）
    lastMsg = ""
    Set wb = ActiveWorkbook
    If Not AttachLinkRibbon_IsEditable(wb) Then
        MsgBox "当前没有可编辑的底稿。请先打开或新建一份工作簿。", vbInformation, "AttachLink"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法引用单元格。" & vbCrLf & "请先保存底稿（Ctrl+S）后再引用。", vbExclamation, "AttachLink"
        Exit Function
    End If
    If IsWebPath(wb.Path) Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），无法引用单元格。" & vbCrLf & _
            "请先把底稿另存到本地磁盘或局域网共享盘后再执行。", vbExclamation, "AttachLink"
        Exit Function
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要放置引用的单元格。", vbInformation, "AttachLink"
        Exit Function
    End If
    Set sel = Selection.Areas(1)
    If sel.Columns.CountLarge > 1 Then Set sel = sel.Columns(1)
    If sel.Cells.CountLarge > CELLREF_TARGET_MAX Then
        MsgBox "一次最多拾取 " & CELLREF_TARGET_MAX & " 个单元格，请缩小选区后再试。", vbInformation, "AttachLink"
        Exit Function
    End If
    Set tgtCells = New Collection
    For Each cell In sel.Cells
        Set tgt = cell
        If tgt.MergeCells Then Set tgt = tgt.MergeArea.Cells(1, 1)
        On Error Resume Next              '合并区域里的多个格子会落到同一个左上角，按地址去重
        Set prev = Nothing
        Set prev = tgtCells.Item(tgt.Address)
        On Error GoTo Fail
        If prev Is Nothing Then
            tgtCells.Add tgt, tgt.Address
            n = n + 1
        End If
    Next cell
    If tgtCells.Count = 0 Then
        MsgBox "请先选中要放置引用的单元格。", vbInformation, "AttachLink"
        Exit Function
    End If
    Set tgtWb = wb
    tgtIndex = 1
    RememberHost wb, tgtCells
    '上一轮没来得及收的源副本在这里收（当前在功能区回调里，关闭是安全的）：
    '没动过的不保存关闭；改过的不关，去向写进下面的提示行
    If ClearSource(True) Then
        keptMsg = TakeKeptNote()
        Note keptMsg
        lastMsgIsKept = True
    End If
    picking = True
    batchDone = False
    If Len(lastMsg) = 0 Then Note ""
    If Len(keptMsg) > 0 Then RememberKept(keptMsg)   '新会话的引导语别把它盖掉
    lastWriteTick = 0
    BindListener
    AttachLinkCellRef_StartPick = True
    AttachLinkRibbon_Refresh
    Exit Function
Fail:
    AttachLinkCellRef_Cancel False      '当前在功能区回调里，关闭本功能打开的源工作簿是安全的
    MsgBox "开始拾取单元格时出错：" & Err.Description, vbExclamation, "AttachLink"
End Function

'结束拾取。keepMessage = True 时保留最后一行提示（一批写完后显示「这一批已写完」）。
Public Sub AttachLinkCellRef_Cancel(Optional ByVal keepMessage As Boolean = False)
    Dim kept As Boolean, wasPicking As Boolean
    On Error Resume Next
    wasPicking = picking
    ReleaseListener
    kept = ClearSource(True)
    picking = False
    Set tgtWb = Nothing
    Set tgtCells = Nothing
    tgtIndex = 0
    lastWriteTick = 0
    If kept Then
        '改过的副本不自动关：把「它还开着、改的内容没丢」说出来，别让用户以为被关掉了
        Note TakeKeptNote()
        lastMsgIsKept = True
        RememberKept lastMsg
    ElseIf Not keepMessage Then
        Note ""
        batchDone = False
    End If
    If wasPicking Then ReturnToHostView
    AttachLinkRibbon_Refresh
End Sub

'记下这一批的底稿与目标格（字符串地址：工作簿被关掉再打开、窗口换了都能重新定位）。
Private Sub RememberHost(ByVal wb As Object, ByVal cells As Collection)
    Dim i As Long, c As Object
    On Error Resume Next
    Set hostWb = wb
    hostSheet = ""
    Set hostAddrs = New Collection
    If wb Is Nothing Then Exit Sub
    If cells Is Nothing Then Exit Sub
    For i = 1 To cells.Count
        Set c = cells(i)
        If Not c Is Nothing Then
            If Len(hostSheet) = 0 Then hostSheet = c.Worksheet.Name
            hostAddrs.Add c.Address(True, True)
        End If
    Next i
End Sub

'结束拾取 / 写完一批后把用户送回那片底稿区域：激活原底稿、选中这一批目标格。
' 只「切到」别的工作簿不该让引用区换家（2026-12-11）；目标格可见比原滚动位置重要，
' 所以选中目标格、由 Excel 把它带进视野，不强行恢复切走前的滚动位置。
' 底稿已关 / 改名 / 受保护选不了：一律安静跳过（这是收尾动作，不打断）。
Private Sub ReturnToHostView()
    Dim sh As Object, firstAddr As String, lastAddr As String, n As Long
    On Error Resume Next
    If hostWb Is Nothing Then Exit Sub
    If Not WorkbookIsOpen(hostWb) Then Exit Sub
    If Len(hostSheet) = 0 Then Exit Sub
    Set sh = Nothing
    Set sh = hostWb.Worksheets.Item(hostSheet)
    If sh Is Nothing Then Exit Sub
    n = 0
    If Not hostAddrs Is Nothing Then n = hostAddrs.Count
    If n = 0 Then Exit Sub
    firstAddr = CStr(hostAddrs(1))
    lastAddr = CStr(hostAddrs(n))
    If Len(firstAddr) = 0 Then Exit Sub
    hostWb.Activate
    sh.Activate
    If n = 1 Then
        sh.Range(firstAddr).Select
    Else
        sh.Range(firstAddr & ":" & lastAddr).Select
    End If
End Sub

'当前活动工作簿是不是上一次的底稿；没有可回跳的底稿（没拾取过 / 底稿已关）时算「是」，
'不拦正常流程。供空闲时点「插入引用」判断要不要先把用户送回去。
Private Function HostIsActive() As Boolean
    Dim cur As Object
    On Error Resume Next
    HostIsActive = True
    If hostWb Is Nothing Then Exit Function
    If Not WorkbookIsOpen(hostWb) Then Exit Function
    Set cur = ActiveWorkbook
    If cur Is Nothing Then Exit Function
    HostIsActive = SameWorkbook(cur, hostWb)
End Function

'提示行里用的底稿名（限宽，避免把下一步指引挤掉）。
Private Function HostNameForUser() As String
    On Error Resume Next
    HostNameForUser = ""
    If Not hostWb Is Nothing Then HostNameForUser = ClipW(hostWb.Name, CELLREF_NAME_MAX)
End Function

'卸载时收尾（Auto_Close 调用）：释放监听、清空会话状态。
'本功能打开的源副本：没动过的在这里不保存关闭；改过的一律不关——留给 Excel 在退出时
'按它自己的规则提示用户保存（对照组实测：不带加载项的实例退出时会弹保存提示）。
'不刷新功能区——卸载过程中功能区回调可能已经不可用。
Public Sub AttachLinkCellRef_Shutdown()
    On Error Resume Next
    ReleaseListener
    ClearSource True
    picking = False
    batchDone = False
    Set tgtWb = Nothing
    Set tgtCells = Nothing
    tgtIndex = 0
    lastWriteTick = 0
    savedKeptNote = ""
    savedKeptIsStale = False
    keptSourceIsStale = False
    Set staleOwns = Nothing
    Set staleNoteTexts = Nothing
    Set staleDirty = Nothing
    Set hostWb = Nothing
    Set hostAddrs = Nothing
    hostSheet = ""
    testCloseFailCount = 0
    Note ""
End Sub

'「插入引用」按钮（功能名：引用选定单元格）。没在拾取时把当前选区当目标开始拾取；拾取中把功能区当前显示的源格写进当前目标格。
Public Sub AttachLinkCellRef_Insert()
    Dim wb As Object, sh As Object, c As Object
    On Error GoTo Fail
    If Not picking Then
        '空闲时人在别的工作簿里点「插入引用」：不把引用区换成当时活动的那本，先把用户送回上次的底稿
        '（2026-12-11 用户反馈：切换工作簿后引用区跟着变）。显式点「拾取单元格」仍可在任意工作簿开新会话。
        If Not HostIsActive() Then
            batchDone = False
            Note "！ 上次的底稿是「" & HostNameForUser() & "」；当前不在底稿里"
            AttachLinkRibbon_Refresh
            Exit Sub
        End If
        If AttachLinkCellRef_StartPick() Then
            Note ""
            AttachLinkRibbon_Refresh
        End If
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If SameWorkbook(wb, tgtWb) Then
        '用户在底稿里点的：目标格就在眼前，允许覆盖已有内容
        WriteNext True
    ElseIf AttachLinkCellRef_HasSource() And AtShownPick(wb) Then
        '用户在源工作簿里点的，且当前位置就是功能区显示的那个格子：直接写
        WriteNext False
    Else
        '还没显示过源格，或当前位置和显示的不是同一个格子：只显示，不写，再点一次才写
        If CurrentCell(wb, sh, c) Then
            If CaptureCell(wb, sh, c) Then
                Note "已选中此格，再点「插入引用」"
            End If
        Else
            Note "！ 读不到当前格，请先点一下源格"
        End If
        AttachLinkRibbon_Refresh
    End If
    Exit Sub
Fail:
    MsgBox "写入单元格引用时出错：" & Err.Description, vbExclamation, "AttachLink"
End Sub

'把当前源格写进第 tgtIndex 个目标格。allowOverwrite = False 时目标格已有内容就只提示不写。
Private Sub WriteNext(ByVal allowOverwrite As Boolean)
    Dim cell As Object, res As String, done As Long, n As Long, elapsed As Single
    On Error GoTo Fail
    If Not picking Then Exit Sub
    If Not AttachLinkCellRef_HasSource() Then
        Note ""
        AttachLinkRibbon_Refresh       '「提示」行本身就是「在源工作簿里点一下要引用的格子」的指引
        Exit Sub
    End If
    If lastWriteTick > 0 Then
        elapsed = Timer - lastWriteTick
        If elapsed < 0 Then elapsed = elapsed + 86400      'Timer 跨过午夜会归零：差值为负时按一天补回
        If elapsed < WRITE_GUARD_SEC Then                '误双击：不连写两格，但要说明这一下没写
            Note "！ 刚写过一格，稍等再点"
            AttachLinkRibbon_Refresh
            Exit Sub
        End If
    End If
    If Not WorkbookIsOpen(tgtWb) Then
        AttachLinkCellRef_Cancel False
        Note TargetGoneNote()
        AttachLinkRibbon_Refresh
        Exit Sub
    End If
    If Not WorkbookIsOpen(srcWb) Then
        Note "！ 源工作簿已关闭，请重新打开后再点「插入引用」"
        AttachLinkRibbon_Refresh
        Exit Sub
    End If
    If tgtIndex < 1 Or tgtIndex > tgtCells.Count Then
        EndBatch
        Exit Sub
    End If
    Set cell = tgtCells(tgtIndex)
    If cell Is Nothing Then
        Note "！ 找不到目标单元格，拾取已取消"
        AttachLinkCellRef_Cancel False
        Note "！ 找不到目标单元格，拾取已取消"
        AttachLinkRibbon_Refresh
        Exit Sub
    End If
    If Not allowOverwrite Then
        If Len(CStr(cell.Text)) > 0 Then
            Note "！ 目标 " & TargetDesc(tgtIndex) & " 已有内容，回底稿再点一次可覆盖"
            AttachLinkRibbon_Refresh
            Exit Sub
        End If
    End If
    If Len(previewText) = 0 Then
        '空格子是最常见的情况：不弹框，功能区「内容」行自己就写着「空格子，不能引用」
        Note ""
        AttachLinkRibbon_Refresh
        Exit Sub
    End If
    res = AttachLinkCellRef_WriteCellRef(cell, srcWb, srcSheet, srcAddr)
    If Left$(res, 3) = "失败：" Then
        If IsSoftFailure(res) Then
            '属于「换个格子 / 回底稿处理一下就行」的拒绝：同样只写在功能区「提示」行
            Note "！ " & Mid$(res, 4)
            AttachLinkRibbon_Refresh
        Else
            MsgBox "插入引用失败" & Mid$(res, 3) & vbCrLf & "（目标单元格未被改动）", vbCritical, "AttachLink"
        End If
        Exit Sub
    End If
    lastWriteTick = Timer
    done = tgtIndex
    tgtIndex = tgtIndex + 1
    n = tgtCells.Count
    If tgtIndex > n Then
        EndBatch
    Else
        Note "√ " & TargetDesc(done) & " 已写入"
        AttachLinkRibbon_Refresh
    End If
    Exit Sub
Fail:
    MsgBox "写入单元格引用时出错：" & Err.Description, vbExclamation, "AttachLink"
End Sub

'WriteCellRef 的拒绝理由里，哪些不需要弹框（用户看功能区「提示」行就知道下一步怎么做）。
Private Function IsSoftFailure(ByVal res As String) As Boolean
    On Error Resume Next
    IsSoftFailure = False
    If res = "失败：源单元格为空，未写入。" Then IsSoftFailure = True : Exit Function
    If res = "失败：目标单元格含有公式，未覆盖。" Then IsSoftFailure = True : Exit Function
    If res = "失败：目标单元格已被锁定（工作表受保护），未写入。" Then IsSoftFailure = True : Exit Function
End Function

'一批目标格全部写完：结束拾取（关闭本功能打开的源工作簿），功能区提示怎么继续。
Private Sub EndBatch()
    Dim n As Long, c1 As Object, cN As Object
    On Error Resume Next
    n = 0
    If Not tgtCells Is Nothing Then n = tgtCells.Count
    doneWb = ""
    doneRange = ""
    If n >= 1 Then
        If Not tgtWb Is Nothing Then doneWb = tgtWb.Name
        Set c1 = tgtCells(1)
        Set cN = tgtCells(n)
        If Not c1 Is Nothing Then
            If Not cN Is Nothing Then
                If n = 1 Then
                    doneRange = TargetDesc(1)
                ElseIf StrComp(c1.Worksheet.Name, cN.Worksheet.Name, vbTextCompare) = 0 Then
                    doneRange = c1.Worksheet.Name & "!" & RangeLabel(c1.Address(True, True)) & ":" & RangeLabel(cN.Address(True, True))
                Else
                    doneRange = TargetDesc(1) & " … " & TargetDesc(n)
                End If
            End If
        End If
    End If
    batchDone = True
    AttachLinkCellRef_Cancel True
    Note "√ 已全部写完"
    ' 不再主动清掉「还有源副本开着」的说明：交给 KeptNoteLive 在副本真的被关掉后再清，
    ' 提示行会把结果和这条说明一起显示（2026-12-09 oracle D4-N2）
    AttachLinkRibbon_Refresh
End Sub

'「打开源工作簿」：文件对话框选一份工作簿；已打开的直接用，否则只读打开（不复制）。
'打开后不把当时的活动单元格当作拾取结果——等用户在源工作簿里点选。
Public Function AttachLinkCellRef_OpenSource() As Boolean
    Dim fd As Object, path As String
    On Error GoTo Fail
    AttachLinkCellRef_OpenSource = False
    If Not picking Then
        SayUser "请先在底稿里选中目标单元格并点「拾取单元格」，再打开源工作簿。", vbInformation, "AttachLink"
        Exit Function
    End If
    Set fd = Application.FileDialog(3)
    fd.Title = "选择要引用的工作簿（以只读方式打开；链接直指原文件，不复制）"
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add "Excel 工作簿", "*.xlsx;*.xls;*.xlsm;*.xlsb"
    '浏览窗默认落在当前底稿（xlsx）所在目录——2026-12-10 用户要求：与「附件链接」「底稿引用」一致。
    '这里取开始拾取时记下的底稿 tgtWb，而不是当前活动工作簿：拾取中用户很可能已经切到源表，
    '按活动工作簿取会落到源表目录。底稿没保存过（Path 为空）时不设初始目录，交给 Excel 的上次位置。
    fd.InitialFileName = tgtWb.Path & "\"
    If fd.Show <> -1 Then Exit Function
    path = CStr(fd.SelectedItems(1))
    AttachLinkCellRef_OpenSource = AttachLinkCellRef_OpenSourceByPath(path)
    Exit Function
Fail:
    AttachLinkCellRef_OpenSource = False
End Function

' 路径已定之后的全部动作（界面「打开源工作簿」与测试钩子共用这一段）。
' 所有权判定：打开前后按对象身份比对（AttachLink_WasOpenBefore），不再靠完整路径比对 +
' 「Workbooks.Count 有没有 +1」——别名写法（映射盘 / 8.3 / UNC / 符号链接）下 Excel 的
' Open 会把用户已经开着的那一本直接交回来，路径比对认不出、Count 也不变，误判成自己开的
' 就会在结束拾取时把用户那本不保存直接关掉。
Public Function AttachLinkCellRef_OpenSourceByPath(ByVal path As String) As Boolean
    Dim wb As Object, opened As Boolean, stateChanged As Boolean
    Dim prevEvents As Boolean, prevAlerts As Boolean, prevScreen As Boolean
    Dim prevAutoSec As Long, haveAutoSec As Boolean
    Dim before As Collection
    Dim failDesc As String
    Dim aliasUnknown As Boolean
    Dim prevSaved As Boolean
    Dim prevKept As Boolean
    Dim leftOpenNote As String
    On Error GoTo Fail
    stateChanged = False
    opened = False
    aliasUnknown = False
    prevSaved = openedSaved                 '上一轮临时源「打开时是否干净」，关它时按它选说法
    lastOpenNote = ""
    lastOpenReturnedNothing = False
    lastOpenConflict = False
    AttachLinkCellRef_OpenSourceByPath = False
    If Not picking Then
        SayUser "请先在底稿里选中目标单元格并点「拾取单元格」，再打开源工作簿。", vbInformation, "AttachLink"
        Exit Function
    End If
    If Len(path) = 0 Then Exit Function
    ' 云占位符（按需文件未下载 / 离线）：不 Open——Workbooks.Open 会触发透明下载。
    ' 2026-12-11 用户要求：引用入口只做提示，下载由用户自己在资源管理器里决定。
    lastOpenNote = AttachLink_CloudRefusalNote(path)
    If Len(lastOpenNote) > 0 Then
        SayUser lastOpenNote, vbInformation, "AttachLink"
        Exit Function
    End If
    Set wb = FindOpenWorkbook(path)
    ' 完整路径认不出时按别名同一性（8.3 短文件名 / 映射盘 / UNC）再找一次：找到了就直接用，
    ' 不 Open——别名写法下 Open 未必交回别名所指的那一本（实测：B、A 都开着而 A 活动时，
    ' Open(B 的短路径) 交回的是 A），一 Open 就会把别的工作簿当成源
    If wb Is Nothing Then Set wb = AttachLink_WorkbookByAliasPath(path)
    If wb Is Nothing Then
        ' 同名冲突必须在 Open 之前拦下：Excel 不允许同一个实例打开两份同名工作簿（实测：直接 Open
        ' 另一目录的同名文件，DisplayAlerts 开 / 关都开不出第二本，只会交回 Nothing 或已开着的那一本），
        ' 以前落到「没有交回工作簿…受保护视图」的提示上，既不准也挡不住那次 Open。
        Dim conflictWb As Object
        Set conflictWb = AttachLink_SameNameWorkbook(path)
        If Not conflictWb Is Nothing Then
            lastOpenConflict = True
            lastOpenNote = AttachLink_ConflictNote(path, tgtWb)
            SayUser lastOpenNote, vbExclamation, "AttachLink"
            Exit Function
        End If
        ' 打开前拍对象快照：打开之后用对象身份判断这本是不是本来就开着（见函数注释）
        Set before = AttachLink_SnapshotWorkbooks()
        If before Is Nothing Then
            ' 取不到完整快照 → 无法确认哪一本是用户已打开的：不打开任何文件、不动上一轮的临时源
            lastOpenNote = "无法确认当前已打开的工作簿，为避免误关您的工作簿，这次没有打开源工作簿。请稍后重试。"
            SayUser lastOpenNote, vbExclamation, "AttachLink"
            Exit Function
        End If
        prevEvents = Application.EnableEvents
        prevAlerts = Application.DisplayAlerts
        prevScreen = Application.ScreenUpdating
        prevAutoSec = 0
        haveAutoSec = False
        On Error Resume Next
        prevAutoSec = Application.AutomationSecurity
        haveAutoSec = (Err.Number = 0)
        Err.Clear
        stateChanged = True          '从此处起宿主设置被改动，出错时必须恢复
        Application.AutomationSecurity = 3
        On Error Resume Next
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.ScreenUpdating = False
        Err.Clear
        Set wb = Application.Workbooks.Open(FileName:=path, UpdateLinks:=0, ReadOnly:=True)
        ' 先记下 Open 自己的错误（后面判定归属时可能改写 Err）
        failDesc = ""
        If Err.Number <> 0 Then failDesc = Err.Description
        If Len(failDesc) = 0 And testHalfOpenNote Then failDesc = "测试注入：Open 已交回工作簿，但报了错"
        Err.Clear
        ' 归属立刻判定（在任何后续步骤之前）：出错时才知道该不该关
        opened = Not AttachLink_WasOpenBefore(wb, before)
        ' 记下打开那一刻的 .Saved：用来区分「打开时干净、后来被改」与「一打开就带未保存状态」两种说法
        If opened Then
            If Not wb Is Nothing Then
                openedSaved = wb.Saved
            End If
        End If
        ' 半开状态兜底：Open 报了错但交回了对象时，只关本次新打开的那一本；
        ' 用户本来就开着的那一本（别名写法下 Open 会交回它）绝不能关。
        If Len(failDesc) > 0 Then
            If Not wb Is Nothing Then
                If opened Then
                    ' 半开也得走统一关闭入口：Close 失败时进「关不掉」集合继续跟踪，
                    ' 不能直接 Close 一次就算完（2026-12-09 oracle D3-01）
                    Err.Clear
                    TryCloseClean wb
                    If Err.Number <> 0 Then
                        Err.Clear
                        AddStaleOwn wb, CloseFailedText(wb)
                        leftOpenNote = "。这本副本仍开着，下次拾取或退出 Excel 时会再关一次"
                        ' 副本进了跟踪，就要有看得见的说明，不能被后面的错误文案盖掉（oracle D4-N3）
                        keptSourceNote = StaleSummaryText()
                        keptSourceIsStale = True
                        RememberKept keptSourceNote
                    End If
                End If
            End If
            Set wb = Nothing
            RestoreAppState prevEvents, prevAlerts, prevScreen, prevAutoSec, haveAutoSec
            stateChanged = False
            lastOpenNote = "打开源工作簿时出错：" & failDesc & leftOpenNote & CloudSuffix(path)
            SayUser lastOpenNote, vbExclamation, "AttachLink"
            Exit Function
        End If
        On Error GoTo Fail
        If wb Is Nothing Then
            ' Open 没报错、却什么也没交回（实测：已打开工作簿「目录与文件名全是 8.3 短名」的路径）。
            ' 这不等于「已经开着、路径对不上」——文件也可能根本没进 Workbooks（如以受保护视图打开），
            ' 不能按别名去提示；这里只记下，下面按「Excel 没有交回工作簿」如实说明。
            lastOpenReturnedNothing = True
        ' Open 交回的对象必须是请求的那一份（实测：别名写法下 Open 可能交回另一本已打开的工作簿）。
        ' 对不上：本次新开的那本关掉，如实按「取不到」处理；用户本来就开着的一律不关。
        ElseIf Not AttachLink_PathMatchesWorkbook(path, wb) Then
            If opened Then
                Err.Clear
                TryCloseClean wb
                If Err.Number <> 0 Then
                    ' 本次新开的那本关不掉：别把跟踪丢了，进集合下次再试（2026-12-09 oracle D2-01）
                    Err.Clear
                    AddStaleOwn wb, CloseFailedText(wb)
                    leftOpenNote = "。这本副本仍开着，下次拾取或退出 Excel 时会再关一次"
                    keptSourceNote = StaleSummaryText()       ' 同一件事要有看得见的说明（oracle D4-N3）
                    keptSourceIsStale = True
                    RememberKept keptSourceNote
                End If
            Else
                ' 交回的是用户已打开的那一本、只是路径写法不同（映射盘 / UNC / 8.3 等）：
                ' 无法确认是同一本 → 不接管、不关，给出能照着做的提示（别让用户去「启用编辑」白折腾）
                aliasUnknown = True
            End If
            Set wb = Nothing
            opened = False
        End If
        RestoreAppState prevEvents, prevAlerts, prevScreen, prevAutoSec, haveAutoSec
        stateChanged = False
    End If
    If wb Is Nothing Then
        If aliasUnknown Then
            lastOpenNote = "所选文件在 Excel 里已经开着（路径写法不同，可能是映射盘 / UNC 等别名），" & _
                           "无法确认是同一本。请改用该工作簿打开时显示的路径，或直接在那本工作簿里选取单元格。"
        ElseIf lastOpenReturnedNothing Then
            lastOpenNote = "Excel 打开该文件后没有交回工作簿：它可能以受保护视图方式打开了（请在源工作簿里点「启用编辑」，" & _
                           "再重新拾取），也可能已经开着、只是路径写法不同（请直接在那本工作簿里选取单元格）。" & CloudSuffix(path)
        Else
            lastOpenNote = "无法读取源工作簿（文件可能在受保护视图中打开，或被锁定、格式不支持）。" & vbCrLf & _
                           "请先在源工作簿里点「启用编辑」，再重新拾取。" & leftOpenNote & CloudSuffix(path)
        End If
        SayUser lastOpenNote, vbExclamation, "AttachLink"
        Exit Function
    End If
    If wb Is ThisWorkbook Or wb.IsAddin Then
        CloseOwnSource wb, opened        '本次打开的隐藏只读副本不能留
        SayUser "所选文件不是可引用的工作簿。", vbExclamation, "AttachLink"
        Exit Function
    End If
    If SameWorkbook(wb, tgtWb) Then
        CloseOwnSource wb, opened
        SayUser "不能引用当前底稿自身，请换一份工作簿。", vbExclamation, "AttachLink"
        Exit Function
    End If
    If opened Then
        ' 打开时关掉了 ScreenUpdating，易失函数（NOW / RAND 等）的重算会推迟到后面激活工作簿时才落地，
        ' .Saved 于是在「打开成功」之后才从 True 翻成 False。真正的稳定值在 UseSource 激活之后取（见下）。
        On Error Resume Next
        If Not wb Is Nothing Then openedSaved = wb.Saved
        Err.Clear
        On Error GoTo Fail
    End If
    inOpen = True
    On Error Resume Next
    ' 之前没能关掉的源副本先再试一次（可能有多本；2026-12-09 oracle D2-01）
    RetryStaleOwns
    ' 关掉上一轮自己打开的临时源（只关本功能打开的；新源就是它时不动、归属保留）
    ' 与结束拾取用同一个判定：没动过的关闭；改过 / 另存过的留着并说明（别把用户的修改一起收掉）
    If Not openedByUs Is Nothing Then
        If Not SameWorkbook(openedByUs, wb) Then
            prevKept = CloseIfUntouched(openedByUs, prevSaved)
            Set openedByUs = Nothing
            If prevKept Then
                Note TakeKeptNote()
                RememberKept lastMsg
            End If
        End If
    End If
    If opened Then
        Set openedByUs = wb          '只有本次真正由本功能打开的才记下来；用户自己开着的工作簿结束时不动
    End If
    inOpen = False
    Err.Clear
    On Error GoTo Fail
    If Not AttachLinkCellRef_UseSource(wb) Then Exit Function
    ' UseSource 会激活源工作簿。易失函数（NOW / RAND 等）的重算要等这次激活之后才落地，.Saved 要到
    ' 那时才从 True 翻成 False；只读一次 .Saved 会把「一打开就带着未保存状态」误说成「你改过」。
    ' 这里把这一本逐表算一遍，让状态立即稳定（只算这一本，不动别的工作簿），再取「打开那一刻」的值。
    If opened Then
        If Not wb Is Nothing Then
            On Error Resume Next
            Dim wsCalc As Object, iCalc As Long
            For iCalc = 1 To wb.Worksheets.Count
                Set wsCalc = wb.Worksheets.Item(iCalc)
                wsCalc.Calculate
            Next iCalc
            Err.Clear
            openedSaved = wb.Saved
            Err.Clear
        End If
    End If
    AttachLinkCellRef_OpenSourceByPath = True
    Exit Function
Fail:
    inOpen = False
    failDesc = Err.Description                   '清理动作可能改写 Err，先存
    If opened Then
        CloseOwnSource wb, True
        On Error Resume Next
        If Not openedByUs Is Nothing Then
            If openedByUs Is wb Then Set openedByUs = Nothing
        End If
    End If
    If stateChanged Then
        RestoreAppState prevEvents, prevAlerts, prevScreen, prevAutoSec, haveAutoSec
        stateChanged = False
    End If
    SayUser "打开源工作簿时出错：" & failDesc & CloudSuffix(path), vbExclamation, "AttachLink"
End Function

' 测试钩子（隐藏实例经 Application.Run 调用；生产不调用）：跳过文件对话框，
' 直接走界面用的同一段 AttachLinkCellRef_OpenSourceByPath，返回一行可断言的文本。
' opened=1 表示本功能认为这本是它自己打开的（结束时会被关掉）；opened=0 = 用户本来就开着，不动。
Public Function AttachLinkCellRef_TestOpenSource(ByVal path As String) As String
    Dim ok As Boolean, isOwn As Boolean
    On Error Resume Next
    isOwn = False
    ' 隐藏实例里弹框会卡住脚本、并落到用户桌面：钩子期间一律不弹（生产路径 testNoMsg 恒 False）
    testNoMsg = True
    ok = AttachLinkCellRef_OpenSourceByPath(path)
    testNoMsg = False
    Err.Clear
    If Not openedByUs Is Nothing Then isOwn = True
    AttachLinkCellRef_TestOpenSource = "ok=" & Abs(CInt(ok)) & "; opened=" & Abs(CInt(isOwn)) & _
        "; nothing=" & Abs(CInt(lastOpenReturnedNothing)) & "; conflict=" & Abs(CInt(lastOpenConflict)) & _
        "; src=" & srcWbName & "; note=" & lastOpenNote
End Function

' 测试钩子（隐藏实例经 Application.Run 调用；生产不调用）：注入接下来 n 次「Close 失败」。
' 隐藏实例里没法真让文件被占用，用这个验证「关不掉的副本进集合后不会被下一本顶掉」与
' 「用户手动关掉后说明不再挂」（2026-12-09 oracle D2-01 / D2-02）。
Public Sub AttachLinkCellRef_TestSetCloseFail(ByVal n As Long)
    On Error Resume Next
    If n < 0 Then n = 0
    testCloseFailCount = n
End Sub

' 测试钩子：让下一次 Open「交回对象但带 Err」，验证半开错误分支也走统一关闭入口（2026-12-09 oracle D3-01）。
Public Sub AttachLinkCellRef_TestSetHalfOpen(ByVal enable As Boolean)
    On Error Resume Next
    testHalfOpenNote = enable
End Sub

' 测试钩子：上一轮留下的「没收掉」说明现在还说得出吗——判定就是 TipText 用的 KeptNoteLive。
' live=1 表示还会带出来；stale= 是「关不掉」集合里的名字（| 分隔）；note= 是清理之后的那条说明。
Public Function AttachLinkCellRef_TestKeptNote() As String
    Dim live As Boolean, txt As String
    On Error Resume Next
    live = KeptNoteLive()
    txt = savedKeptNote
    AttachLinkCellRef_TestKeptNote = "live=" & Abs(CInt(live)) & ";stale=" & StaleNames() & _
        ";note=" & txt
End Function

' 关掉「本次调用才打开的」源工作簿（opened = False 时一律不动：那是用户自己的）。
' 与 ClearSource 用同一个判定：仍只读且没有未保存修改才关；被改过 / 另存过的留着，
' 免得把用户刚改的内容连同窗口一起收掉（那正是二轮 GLM-R2 报的丢修改）。
Private Sub CloseOwnSource(ByVal wb As Object, ByVal opened As Boolean)
    Dim kept As Boolean
    On Error Resume Next
    If Not opened Then Exit Sub
    If wb Is Nothing Then Exit Sub
    kept = CloseIfUntouched(wb, openedSaved)
    If kept Then RememberKept keptSourceNote    '关不掉 / 留着的说明记下来，结束拾取或下次调出时如实带出来（不静默丢跟踪）
End Sub

' 给用户看的提示：测试钩子期间（testNoMsg=True）一律不弹，免得隐藏实例把对话框留在桌面上。
Private Sub SayUser(ByVal msg As String, ByVal style As Long, ByVal title As String)
    If testNoMsg Then Exit Sub
    MsgBox msg, style, title
End Sub

' 失败文案后面补一句云文件说明（不是 OneDrive / SharePoint 的按需文件或离线文件时返回空串）。
Private Function CloudSuffix(ByVal path As String) As String
    Dim h As String
    On Error Resume Next
    CloudSuffix = ""
    h = AttachLink_CloudHintForPath(path)
    If Len(h) > 0 Then CloudSuffix = vbCrLf & h
End Function

'把一份已经打开的工作簿定为源（「打开源工作簿」打开后走这里）。
'只记下工作簿，不把当时的活动单元格当作拾取结果：功能区显示的是「请在里面点选要引用的格子」，
'等用户真的点了格子（SelectionChange / SheetActivate）才显示源格和内容。
Public Function AttachLinkCellRef_UseSource(ByVal wb As Object) As Boolean
    On Error GoTo Fail
    AttachLinkCellRef_UseSource = False
    If Not picking Then Exit Function
    If wb Is Nothing Then Exit Function
    If wb Is ThisWorkbook Or wb.IsAddin Then
        Note "！ 所选文件不是可引用的工作簿"
        AttachLinkRibbon_Refresh
        Exit Function
    End If
    If SameWorkbook(wb, tgtWb) Then
        Note "！ 不能引用当前底稿自身，请换一份工作簿"
        AttachLinkRibbon_Refresh
        Exit Function
    End If
    inOpen = True                 '激活它带出的工作表激活不算用户点选
    On Error Resume Next
    wb.Activate
    Err.Clear
    inOpen = False
    SetSource wb
    srcSheet = ""
    srcAddr = ""
    previewText = ""
    Note ""
    AttachLinkCellRef_UseSource = True
    AttachLinkRibbon_Refresh
    Exit Function
Fail:
    inOpen = False
End Function

'拾取中的选区变化（由 AttachLinkPickListener 转来）。用户在源工作簿里点了格子：立刻记为拾取结果并刷新功能区。
'底稿自己的选区、打开 / 激活工作簿带出的选中（inOpen）、加载项、非普通工作表都不算。
Public Sub AttachLinkCellRef_OnSheetSelection(ByVal Sh As Object, ByVal Target As Object)
    Dim wb As Object
    On Error Resume Next
    If Not picking Then Exit Sub
    If inOpen Then Exit Sub
    If Not WorkbookIsOpen(tgtWb) Then
        '底稿在拾取途中被用户关了：这里在事件过程里，不关闭工作簿，只结束拾取；只读副本留给下次拾取或卸载时关
        ResetSession
        Note TargetGoneNote()
        AttachLinkRibbon_Refresh
        Exit Sub
    End If
    If Sh Is Nothing Then Exit Sub
    If Target Is Nothing Then Exit Sub
    Set wb = Sh.Parent
    If wb Is Nothing Then Exit Sub
    If wb Is ThisWorkbook Then Exit Sub
    If wb.IsAddin Then Exit Sub
    If SameWorkbook(wb, tgtWb) Then Exit Sub
    CaptureCell wb, Sh, Target.Cells(1, 1)
End Sub

'拾取中的工作表激活（由 AttachLinkPickListener 转来）：用户换到了源工作簿的另一张表。
' 只换表时 SelectionChange 不一定触发，所以换表也认一次——把新表的活动单元格显示为拾取结果。
' 已经显示的就是这张表时不重复刷新；打开源工作簿那一刻带出的激活（inOpen）不算。
Public Sub AttachLinkCellRef_OnSheetActivate(ByVal Sh As Object)
    Dim wb As Object, sh2 As Object, c As Object
    On Error Resume Next
    If Not picking Then Exit Sub
    If inOpen Then Exit Sub
    If Sh Is Nothing Then Exit Sub
    Set wb = Sh.Parent
    If wb Is Nothing Then Exit Sub
    If wb Is ThisWorkbook Then Exit Sub
    If wb.IsAddin Then Exit Sub
    If SameWorkbook(wb, tgtWb) Then Exit Sub
    If Not WorkbookIsOpen(tgtWb) Then
        ResetSession
        Note TargetGoneNote()
        AttachLinkRibbon_Refresh
        Exit Sub
    End If
    '只「切到」另一个工作簿（工作表激活多半由工作簿切换带出来）不改源：换源要用户真的在那个工作簿里
    '点一下格子（SelectionChange）。否则在几本工作簿之间来回看时，引用区会跟着活动工作簿跑（2026-12-11 用户反馈）。
    If Not srcWb Is Nothing Then
        If Not SameWorkbook(wb, srcWb) Then
            Note "！ 已切到「" & ClipW(wb.Name, CELLREF_NAME_MAX) & "」；点它的格子才会换成新源"
            AttachLinkRibbon_Refresh
            Exit Sub
        End If
    End If
    If Len(srcAddr) > 0 Then
        If SameWorkbook(wb, srcWb) Then
            If StrComp(Sh.Name, srcSheet, vbTextCompare) = 0 Then Exit Sub
        End If
    End If
    If Not CurrentCell(wb, sh2, c) Then Exit Sub
    CaptureCell wb, Sh, c
End Sub

'功能区「实时预览」第一行——内容：源格子里现在显示的内容（保留单元格自己的显示格式），后面用箭头带出取自哪里、写到哪格。
'一行放不下时先保住「← 取自 → 写到」，把内容截短；全文在该行的屏幕提示里。
Public Function AttachLinkCellRef_ContentText() As String
    Dim s As String, route As String, room As Double
    On Error Resume Next
    s = "—"
    If picking Then
        If Len(srcAddr) > 0 Then
            route = FW(1) & ChrW(&H2190) & " " & SourceDesc() & FW(1) & ChrW(&H2192) & " " & TargetShort()
            room = CELLREF_LINE_WIDTH - 3 - DispW(route)      '「内容」+ 全角空格 = 3
            If room < CELLREF_CONTENT_MIN Then room = CELLREF_CONTENT_MIN
            If Len(previewText) = 0 Then
                s = "（空格子，不能引用）"       '空格子也带出是哪个源格，用户才知道换哪一格
            Else
                s = previewText
            End If
            s = ClipW(s, room) & route
        End If
    ElseIf batchDone Then
        s = "—（这一批已写完）"
    Else
        s = "—（还没开始拾取）"
    End If
    AttachLinkCellRef_ContentText = ClipW("内容" & FW(1) & s, CELLREF_LINE_WIDTH)
End Function

'第二行——提示：下一步怎么做；有结果或提醒（√ / ！ 开头）时换成那一条。拾取中，目标格（第几个）跟在后面。
'所有给用户看的结果和提醒（Note）都落在这一行——内容行不会被挤掉。
Public Function AttachLinkCellRef_TipText() As String
    Dim s As String, extra As String
    On Error Resume Next
    RefreshKeptMsg
    If Not picking Then
        If Len(lastMsg) > 0 Then
            s = lastMsg
            If batchDone Then
                If Len(doneRange) > 0 Then s = s & "：" & ClipW(doneWb, CELLREF_NAME_MAX) & Sep() & doneRange
            End If
            extra = KeptShortNote()
            If Len(extra) > 0 Then
                '先给短说明留足宽度，再截结果消息 / 目标详情：短说明和行首的 √ / ！ 都完整（oracle D5-D4-01）
                AttachLinkCellRef_TipText = TipWithKept(s, extra)
                Exit Function
            End If
            s = s & "。再点「拾取单元格」继续"
        ElseIf KeptNoteLive() Then
            s = savedKeptNote
        Else
            s = "选中要写入的格子，点「拾取单元格」"
        End If
    ElseIf Len(lastMsg) > 0 Then
        s = lastMsg
        extra = KeptShortNote()
        If Len(extra) > 0 Then
            AttachLinkCellRef_TipText = TipWithKept(s, extra)
            Exit Function
        End If
    ElseIf KeptNoteLive() Then
        '上一轮的源副本是改过、没有自动关的：新会话里也要说出来，别被引导语盖掉
        s = savedKeptNote
    ElseIf srcWb Is Nothing Then
        s = "打开或切到源工作簿；写入 " & TargetShort()
    ElseIf Len(srcAddr) = 0 Then
        s = "在源工作簿里点选要引用的格子；写入 " & TargetShort()
    ElseIf Len(previewText) = 0 Then
        s = "空格子不能引用；写入 " & TargetShort()
    Else
        s = "点「插入引用」写入 " & TargetShort()
    End If
    AttachLinkCellRef_TipText = ClipW("提示" & FW(1) & s, CELLREF_LINE_WIDTH)
End Function

' 提示行里「结果消息 + 仍有源副本开着」的拼法：先给短说明留足宽度，再用剩下的宽度截结果消息。
' 行宽不够时被截掉的是消息尾巴 / 目标详情 / 引导语，短说明与行首的结果标记（√ / ！）都完整；
' 被截掉的全文仍在屏幕提示里（TipTip 用的是未截断的 lastMsg / doneRange，见 AttachLinkCellRef_TipTip）。
' 没有短说明时由调用方直接 ClipW，行为与改动前一致（oracle D5-D4-01）。
Private Function TipWithKept(ByVal base As String, ByVal short As String) As String
    Dim room As Double, head As String
    On Error Resume Next
    TipWithKept = ClipW("提示" & FW(1) & base, CELLREF_LINE_WIDTH)
    If Len(short) = 0 Then Exit Function
    room = CELLREF_LINE_WIDTH - 3 - DispW(short) - 1      '「提示」+ 全角空格 = 3，中间再留一个全角空
    If room < DispW("提示" & FW(1) & "√") Then room = DispW("提示" & FW(1) & "√")   '极端情况也别把结果标记截没
    head = ClipW("提示" & FW(1) & base, room)
    TipWithKept = head & FW(1) & short
End Function

' 「还有源副本开着」的短说法（只用于提示行；屏幕提示里给完整说法）。多本时不点名，免得点名已关掉的那本。
Private Function KeptShortNote() As String
    Dim n As Long, nm As String, wb As Object
    On Error Resume Next
    KeptShortNote = ""
    If Not KeptNoteLive() Then Exit Function
    n = StaleCount()
    If n <= 0 Then Exit Function
    If n = 1 Then
        Set wb = Nothing
        nm = ""
        If Not staleOwns Is Nothing Then
            If staleOwns.Count >= 1 Then
                Set wb = staleOwns(1)
                nm = wb.Name
            End If
        End If
        If Len(nm) = 0 Then nm = "源工作簿"
        nm = ClipW(nm, CELLREF_NAME_MAX)      '名字限长，短说明的宽度才有上界（oracle D5-D4-01）
        If StaleKindCount(1) > 0 Then
            If StaleSavedNow(wb) Then
                '改过的副本后来被用户保存 / 另存了：别再讲「改过」（oracle D5-D4-02）
                KeptShortNote = "（「" & nm & "」仍开着）"
            Else
                KeptShortNote = "（「" & nm & "」改过、仍开着）"
            End If
        Else
            KeptShortNote = "（「" & nm & "」仍开着，稍后再关）"
        End If
    Else
        KeptShortNote = "（另有 " & n & " 份源工作簿仍开着）"
    End If
End Function

'内容行的屏幕提示正文：源格子的完整内容（功能区一行显示不下时在这里看全文），以及取自哪里、写到哪格的完整路径。
Public Function AttachLinkCellRef_ContentTip() As String
    Dim s As String
    On Error Resume Next
    s = ""
    If Not picking Then
        s = "写入的是内容快照（普通超链接，显示插入时的内容，点击可跳回源单元格）。"
    ElseIf Len(srcAddr) = 0 Then
        s = "点选源格子后，这里显示源格子里现在显示的内容，并用箭头带出取自哪里、写到哪格。"
    Else
        s = "内容（源格子里显示的内容）：" & vbCrLf & "  " & previewText
        If Len(previewText) = 0 Then s = s & "（空格子）"
        s = s & vbCrLf & "取自：" & vbCrLf & "  " & ClipW(SrcPath(), CELLREF_PATH_MAX) & vbCrLf & _
            "  " & srcSheet & "!" & RangeLabel(srcAddr)
    End If
    If picking Then
        s = s & IIf(Len(s) > 0, vbCrLf, "") & "写到：" & vbCrLf & "  " & ClipW(tgtWb.FullName, CELLREF_PATH_MAX) & vbCrLf & _
            "  " & TargetDesc(tgtIndex) & TargetProgress()
    End If
    AttachLinkCellRef_ContentTip = ClipTip(s)
End Function

'提示行的屏幕提示正文：提示的完整文字，以及底稿、当前目标格（和已点选的源格子）的完整路径。
Public Function AttachLinkCellRef_TipTip() As String
    Dim s As String
    On Error Resume Next
    RefreshKeptMsg
    If Not picking Then
        s = ""
        If batchDone Then
            If Len(doneRange) > 0 Then s = "这一批写入的格子：" & doneWb & Sep() & doneRange
        End If
        If Len(lastMsg) > 0 Then
            s = s & IIf(Len(s) > 0, vbCrLf, "") & lastMsg
        End If
        If KeptNoteLive() Then s = s & IIf(Len(s) > 0, vbCrLf, "") & savedKeptNote
        If Len(s) > 0 Then
            s = s & vbCrLf & "再点「拾取单元格」继续。"
        Else
            s = "还没开始拾取。"
        End If
    Else
        s = "底稿：" & vbCrLf & "  " & ClipW(tgtWb.FullName, CELLREF_PATH_MAX) & vbCrLf & _
            "当前目标：" & TargetDesc(tgtIndex) & TargetProgress()
        If Len(lastMsg) > 0 Then
            s = lastMsg & vbCrLf & vbCrLf & s
        End If
        If KeptNoteLive() Then s = savedKeptNote & vbCrLf & vbCrLf & s
        If Len(srcAddr) > 0 Then
            s = s & vbCrLf & "源格子：" & vbCrLf & "  " & ClipW(SrcPath(), CELLREF_PATH_MAX) & vbCrLf & _
                "  " & srcSheet & "!" & RangeLabel(srcAddr)
        End If
    End If
    AttachLinkCellRef_TipTip = ClipTip(s)
End Function

'拾取开关的文字：未拾取「拾取单元格」，拾取中「结束拾取」（按钮自己说明怎么结束）。
Public Function AttachLinkCellRef_PickLabel() As String
    On Error Resume Next
    If picking Then
        AttachLinkCellRef_PickLabel = "结束拾取"
    Else
        AttachLinkCellRef_PickLabel = "拾取单元格"
    End If
End Function

'拾取开关的屏幕提示（Excel 里显示为加粗首行）。2026-12-10 用户反馈「结束拾取」的提示太长：
'加粗首行只留按钮名，操作细节移到下面一句的详细说明（AttachLinkCellRef_PickSupertip）。
Public Function AttachLinkCellRef_PickScreentip() As String
    On Error Resume Next
    If picking Then
        AttachLinkCellRef_PickScreentip = "结束拾取"
    Else
        AttachLinkCellRef_PickScreentip = "拾取单元格"
    End If
End Function

'拾取开关的详细说明（悬停提示的正文），一句话讲完最要紧的一条。
Public Function AttachLinkCellRef_PickSupertip() As String
    On Error Resume Next
    If picking Then
        AttachLinkCellRef_PickSupertip = "在源工作簿点格子预览，点「插入引用」写入；再点本按钮结束拾取。"
    Else
        AttachLinkCellRef_PickSupertip = "选中要写入的格子作目标（可纵向多选，多列只算第一列，最多 200 格），再点本按钮开始。"
    End If
End Function

'会话状态的文本快照（测试用）。
Public Function AttachLinkCellRef_State() As String
    Dim n As Long, tgt As String, src As String, op As String, st As String
    On Error Resume Next
    RefreshKeptMsg
    KeptNoteLive
    n = 0
    tgt = ""
    src = ""
    op = ""
    st = ""
    If Not tgtCells Is Nothing Then n = tgtCells.Count
    If Not tgtWb Is Nothing Then tgt = tgtWb.Name
    src = SrcName()
    If Len(srcAddr) > 0 Then src = src & "!" & srcSheet & RangeLabel(srcAddr)
    If Not openedByUs Is Nothing Then op = openedByUs.Name
    st = StaleNames()
    AttachLinkCellRef_State = "picking=" & B(picking) & ";target=" & tgt & ";cells=" & n & ";index=" & tgtIndex & _
        ";src=" & src & ";preview=" & previewText & ";msg=" & lastMsg & _
        ";listener=" & B(AttachLinkCellRef_ListenerBound()) & ";opened=" & op & ";done=" & B(batchDone) & _
        ";kept=" & savedKeptNote & ";dsaved=" & B(openedSaved) & ";stale=" & st & ";dirty=" & StaleKindCount(1)
End Function

'真正写单元格的唯一入口。成功返回「已写入：…」，失败返回「失败：…」（此时目标单元格未被改动）。
'参数名用 from* / form，避免与模块级的会话变量（srcWb 等）同名——本函数不读写任何会话状态，可以单独调用。
Public Function AttachLinkCellRef_WriteCellRef(ByVal targetCell As Object, ByVal fromWb As Object, ByVal fromSheet As String, ByVal fromAddr As String, Optional ByVal form As Variant) As String
    Dim wb As Object, srcCell As Object, f As String, disp As String, subAddr As String, note As String
    On Error GoTo Fail
    f = ATTACHLINK_CELLREF_FORM
    If Not IsMissing(form) Then
        If Len(CStr(form)) > 0 Then f = CStr(form)
    End If
    If targetCell Is Nothing Then
        AttachLinkCellRef_WriteCellRef = "失败：未提供目标单元格。"
        Exit Function
    End If
    Set wb = targetCell.Worksheet.Parent
    If wb Is ThisWorkbook Or wb.IsAddin Then
        AttachLinkCellRef_WriteCellRef = "失败：目标单元格不在可编辑的底稿里。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        AttachLinkCellRef_WriteCellRef = "失败：当前底稿尚未保存，无法引用单元格。请先保存底稿（Ctrl+S）。"
        Exit Function
    End If
    If IsWebPath(wb.Path) Then
        AttachLinkCellRef_WriteCellRef = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法引用单元格。请先把底稿另存到本地磁盘或局域网共享盘。"
        Exit Function
    End If
    If fromWb Is Nothing Then
        AttachLinkCellRef_WriteCellRef = "失败：未提供源工作簿。"
        Exit Function
    End If
    If fromWb Is ThisWorkbook Or fromWb.IsAddin Then
        AttachLinkCellRef_WriteCellRef = "失败：源工作簿不可引用。"
        Exit Function
    End If
    If SameWorkbook(fromWb, wb) Then
        AttachLinkCellRef_WriteCellRef = "失败：不能引用当前底稿自身的单元格。"
        Exit Function
    End If
    If Len(fromWb.Path) = 0 Then
        AttachLinkCellRef_WriteCellRef = "失败：源工作簿尚未保存，请先保存源工作簿。"
        Exit Function
    End If
    If IsWebPath(fromWb.Path) Then
        AttachLinkCellRef_WriteCellRef = "失败：源工作簿保存在网页路径（SharePoint/OneDrive 网页版），无法引用。"
        Exit Function
    End If
    If InStr(1, fromWb.Name, "#") > 0 Then
        AttachLinkCellRef_WriteCellRef = "失败：源文件名含有 #，Excel 无法正确保存指向它的链接，请重命名后再引用。"
        Exit Function
    End If
    On Error Resume Next
    Set srcCell = Nothing
    Set srcCell = fromWb.Worksheets(fromSheet).Range(fromAddr)
    On Error GoTo Fail
    If srcCell Is Nothing Then
        AttachLinkCellRef_WriteCellRef = "失败：找不到源单元格（工作表或单元格地址无效）。"
        Exit Function
    End If
    disp = AttachLinkCellRef_SnapshotText(srcCell)
    If Len(disp) = 0 Then
        AttachLinkCellRef_WriteCellRef = "失败：源单元格为空，未写入。"
        Exit Function
    End If
    If targetCell.HasFormula Then
        AttachLinkCellRef_WriteCellRef = "失败：目标单元格含有公式，未覆盖。"
        Exit Function
    End If
    If IsLockedTarget(targetCell) Then
        AttachLinkCellRef_WriteCellRef = "失败：目标单元格已被锁定（工作表受保护），未写入。"
        Exit Function
    End If
    subAddr = "'" & Replace(fromSheet, "'", "''") & "'!" & fromAddr
    Select Case LCase$(f)
        Case "formula"
            targetCell.Formula = "=" & FormulaText(fromWb, wb, fromSheet, fromAddr)
            note = "已写入外部引用公式，内容会随源工作簿更新。"
        Case Else
            If targetCell.Hyperlinks.Count > 0 Then targetCell.Hyperlinks(1).Delete
            targetCell.Hyperlinks.Add Anchor:=targetCell, Address:=fromWb.FullName, SubAddress:=subAddr, TextToDisplay:=disp
            CopyLook srcCell, targetCell, disp
            note = "显示内容是插入时的快照，不随源变化；点击链接可跳到源单元格。"
    End Select
    AttachLinkCellRef_WriteCellRef = "已写入：" & wb.Name & " / " & targetCell.Worksheet.Name & "!" & targetCell.Address(0, 0) & vbCrLf & _
        "  显示：" & ClipW(disp, 60) & vbCrLf & _
        "  指向：" & fromWb.Name & " / " & fromSheet & "!" & RangeLabel(fromAddr) & vbCrLf & note
    Exit Function
Fail:
    AttachLinkCellRef_WriteCellRef = "失败：AttachLinkCellRef_WriteCellRef - " & Err.Description
End Function

'让目标单元格「显示得和源单元格一样」。Hyperlinks.Add 的 TextToDisplay 会被 Excel 当成手工输入去解析：
'「12.50」变成 12.5、「0101」变成 101。所以数值和日期照搬源单元格的「值 + 数字格式」，文本一律按文本写入。
'（只对普通超链接形式有效；失败时保留超链接写入的显示文字，不报错。）
Private Sub CopyLook(ByVal srcCell As Object, ByVal targetCell As Object, ByVal disp As String)
    Dim vt As Long
    On Error Resume Next
    vt = VarType(srcCell.Value2)
    Select Case vt
        Case vbDouble, vbDate, vbCurrency, vbLong, vbInteger, vbSingle, vbByte
            targetCell.NumberFormat = srcCell.NumberFormat
            targetCell.Value2 = srcCell.Value2
        Case vbString, vbBoolean
            targetCell.NumberFormat = "@"
            targetCell.Value = disp
        Case Else
            ' 错误值（#N/A 等）：保留超链接写入的显示文字
    End Select
End Sub

'取单元格「显示出来的内容」：优先用 .Text（所见即所得）；列宽不够显示成 ### 时按单元格格式重算；
'错误值原样（#N/A 等）；合并格取左上角；换行压成空格；首尾的填充空白去掉（会计格式的 * 填充会带出一串
'空格，2026-12-08 用户实测后定；中间的空格保留，只有空白的格子按空格子处理）；超长截断。
Public Function AttachLinkCellRef_SnapshotText(ByVal cell As Object) As String
    Dim v As Variant, s As String, t As String
    On Error Resume Next
    s = ""
    If Not cell Is Nothing Then
        If cell.MergeCells Then Set cell = cell.MergeArea.Cells(1, 1)
        v = cell.Value2
        t = ""
        t = CStr(cell.Text)
        If IsError(v) Then
            s = t
        ElseIf IsEmpty(v) Then
            s = ""
        ElseIf Len(t) = 0 Or InStr(1, t, "###") > 0 Then
            s = ""
            Err.Clear
            s = CStr(Application.WorksheetFunction.Text(v, cell.NumberFormat))
            If Err.Number <> 0 Then
                Err.Clear
                s = ""
            End If
            If Len(s) = 0 Then s = CStr(v)
        Else
            s = t
        End If
    End If
    s = Replace(Replace(Replace(s, vbCrLf, " "), vbCr, " "), vbLf, " ")
    s = TrimPad(s)
    If Len(s) > CELLREF_TEXT_MAX Then s = Left$(s, CELLREF_TEXT_MAX - 1) & "…"
    AttachLinkCellRef_SnapshotText = s
End Function

'去掉字符串首尾的填充空白：制表符、半角空格、全角空格、不间断空格与各种窄空格（见 IsPadCh）；中间的原样保留。
Private Function TrimPad(ByVal s As String) As String
    Dim i As Long, j As Long
    i = 1
    j = Len(s)
    Do While i <= j
        If Not IsPadCh(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    Do While j >= i
        If Not IsPadCh(Mid$(s, j, 1)) Then Exit Do
        j = j - 1
    Loop
    If j < i Then
        TrimPad = ""
    Else
        TrimPad = Mid$(s, i, j - i + 1)
    End If
End Function

'是否「只占位置、看不见内容」的空白字符。不把零宽连接符（U+200D / U+2060）算进来——它们可能是有意义的符号的一部分。
Private Function IsPadCh(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 9, 32, &HA0, &H2002 To &H200A, &H202F, &H205F, &H3000, &HFEFF
            IsPadCh = True
        Case Else
            IsPadCh = False
    End Select
End Function

'自检：写入形式常量合法、初始不在拾取中、没有残留的监听、空单元格的快照为空串。
Public Function AttachLinkCellRef_SelfTest() As Boolean
    Dim ok As Boolean, s As String
    On Error Resume Next
    ok = (ATTACHLINK_CELLREF_FORM = "link" Or ATTACHLINK_CELLREF_FORM = "formula")
    ok = ok And (Not picking)
    ok = ok And (listener Is Nothing)
    s = AttachLinkCellRef_SnapshotText(ThisWorkbook.Worksheets(1).Range("A1"))
    ok = ok And (Len(s) = 0)
    AttachLinkCellRef_SelfTest = ok
End Function

'把用户点选的格子记为拾取结果，并刷新功能区。只负责记录；能不能引用由写入时的检查决定，
'这里只把「明显不能引用」的情况写进功能区「提示」行（不弹框，不打断点选）。
Private Function CaptureCell(ByVal wb As Object, ByVal sh As Object, ByVal c As Object) As Boolean
    On Error GoTo Fail
    CaptureCell = False
    If Not picking Then Exit Function
    If wb Is Nothing Or sh Is Nothing Or c Is Nothing Then Exit Function
    If wb Is ThisWorkbook Then Exit Function
    If wb.IsAddin Then Exit Function
    If SameWorkbook(wb, tgtWb) Then Exit Function         ' 底稿自己不算源
    If sh.Type <> XL_WORKSHEET Then
        SetSource wb
        srcSheet = ""
        srcAddr = ""
        previewText = ""
        Note "！ 只能引用普通工作表里的单元格"
        AttachLinkRibbon_Refresh
        Exit Function
    End If
    If c.MergeCells Then Set c = c.MergeArea.Cells(1, 1)
    SetSource wb
    srcSheet = sh.Name
    srcAddr = c.Address(True, True)
    previewText = AttachLinkCellRef_SnapshotText(c)
    If Len(wb.Path) = 0 Then
        Note "！ 源工作簿尚未保存，不能引用"
    ElseIf IsWebPath(wb.Path) Then
        Note "！ 源工作簿在网页路径，不能引用"
    Else
        Note ""
    End If
    CaptureCell = True
    AttachLinkRibbon_Refresh
    Exit Function
Fail:
    CaptureCell = False
End Function

'当前位置（活动工作表的活动单元格）是否就是功能区显示的那个源格。
Private Function AtShownPick(ByVal wb As Object) As Boolean
    Dim sh As Object, c As Object
    On Error Resume Next
    AtShownPick = False
    If Not AttachLinkCellRef_HasSource() Then Exit Function
    If Not SameWorkbook(wb, srcWb) Then Exit Function
    If Not CurrentCell(wb, sh, c) Then Exit Function
    If StrComp(sh.Name, srcSheet, vbTextCompare) <> 0 Then Exit Function
    AtShownPick = (StrComp(c.Address(True, True), srcAddr, vbTextCompare) = 0)
End Function

'取工作簿当前窗口的活动工作表和活动单元格（合并格取左上角）。
Private Function CurrentCell(ByVal wb As Object, ByRef sh As Object, ByRef c As Object) As Boolean
    Dim win As Object
    On Error Resume Next
    Set sh = Nothing
    Set c = Nothing
    Set win = WorkbookWindow(wb)
    If win Is Nothing Then Exit Function
    Set sh = win.ActiveSheet
    If sh Is Nothing Then Exit Function
    If sh.Type <> XL_WORKSHEET Then
        Set sh = Nothing
        Exit Function
    End If
    Set c = win.ActiveCell
    If c Is Nothing Then Exit Function
    If c.MergeCells Then Set c = c.MergeArea.Cells(1, 1)
    CurrentCell = True
End Function

'取工作簿的窗口对象。实测：工作簿是活动工作簿、但窗口不在最前（切换动作由程序触发、
'或桌面未激活）时，Workbook.ActiveWindow 可能是 Nothing；此时退回到它的 Windows 集合
'（窗口各自保留自己的活动工作表和活动单元格）。
Private Function WorkbookWindow(ByVal wb As Object) As Object
    Dim win As Object, w As Object, i As Long
    On Error Resume Next
    Set win = wb.ActiveWindow
    If Not win Is Nothing Then
        If Not win.ActiveSheet Is Nothing Then
            Set WorkbookWindow = win
            Exit Function
        End If
    End If
    Set win = Nothing
    For i = 1 To wb.Windows.Count
        Set w = wb.Windows(i)
        If Not w Is Nothing Then
            If w.Visible Then
                If Not w.ActiveSheet Is Nothing Then
                    Set WorkbookWindow = w
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

'清空源信息；closeOpened = True 时收掉本模块打开的源副本。
' 收尾不再「一律不保存关闭」：只读副本被用户改过、或 SaveAs 另存过（变成读写 / 有未保存修改）时
' 一律不关——静默关掉会把用户刚改的内容连提示一起丢掉（评审会二轮 GLM-R2，两个子场景都实测丢修改）。
' 返回值 = 这一次留下了改过的副本（调用方据此把去向写进提示行）。
' 关不掉（Close 报错）的副本不在这里丢掉归属：ReleaseOwnSource 会把它交给 staleOwns 集合，下次再试。
Private Function ClearSource(ByVal closeOpened As Boolean) As Boolean
    On Error Resume Next
    ClearSource = False
    If closeOpened Then
        RetryStaleOwns                                     ' 之前没能关掉的先再试一次（可能有多本）
        If Not openedByUs Is Nothing Then
            ClearSource = ReleaseOwnSource()
        End If
        ' 重试 / 收主副本时可能留下「改过的副本」或「仍关不掉的副本」：
        ' 都算「有保留」，让提示行如实带出去（2026-12-09 oracle D3-02 / D4-N1）
        If StaleCount() > 0 Then
            keptSourceNote = StaleSummaryText()
            keptSourceIsStale = True
            ClearSource = True
        End If
    Else
        Set openedByUs = Nothing
    End If
    Set srcWb = Nothing
    srcWbName = ""
    srcWbPath = ""
    srcSheet = ""
    srcAddr = ""
    previewText = ""
End Function

' 收掉本模块打开的源副本（openedByUs）：
'   没动过（仍只读、没有未保存修改）→ 不保存关闭，与改版前一致；
'   动过（被改 / 另存过 / 一打开就带未保存状态）→ 不关，归属转进 staleOwns（类别 1），说明留给提示行；
'   关的时候报错（2026-12-09 oracle C-05）→ 同样转进 staleOwns（类别 0）继续跟踪，下次拾取 / 退出时再试，
'     并把「没能自动关闭」写进提示。
' 两种留下副本的情形都不再靠单份引用跟踪，所以本函数结束时一律解除 openedByUs（oracle D4-N1）。
' 返回 True 表示留下了副本。默认按「动过」处理：读不出状态时宁可留着窗口，也不静默关闭。
Private Function ReleaseOwnSource() As Boolean
    Dim wb As Object
    On Error Resume Next
    ReleaseOwnSource = False
    RetryStaleOwns                                         ' 上次没关掉的先再试一次
    If openedByUs Is Nothing Then Exit Function
    Set wb = openedByUs
    ReleaseOwnSource = CloseIfUntouched(wb, openedSaved)
    ' 关掉了，或归属已转进 staleOwns（集合按对象身份跟踪）：两种都不再留单份引用（oracle D4-N1）
    Set openedByUs = Nothing
End Function

' 关掉一份本模块打开的副本；动过的不关，把说明写进 keptSourceNote（只有真的留下了才写，
' 免得同一段说明被下一次关闭动作重复带出来）。返回 True 表示留下了它（动过，或者没关掉）。
Private Function CloseIfUntouched(ByVal wb As Object, ByVal savedAtOpen As Boolean) As Boolean
    Dim note As String
    On Error Resume Next
    CloseIfUntouched = False
    If wb Is Nothing Then Exit Function
    ' 用户已经手动关掉了这本副本：不用关，也没有留下东西（2026-12-09 编排者探针：对已关闭的工作簿
    ' 读不出状态，曾被当成「改过」而留下一条不实的「没有自动关闭」提醒，并带进下一次拾取）
    If Not WorkbookIsOpen(wb) Then Exit Function
    If SourceCopyUntouched(wb) Then
        Err.Clear
        TryCloseClean wb
        If Err.Number <> 0 Then
            ' 关不掉（例如正被别处占用）：别静默丢掉跟踪，进集合下次再试（2026-12-09 oracle C-05 / D2-01）
            Err.Clear
            TrackOwn wb, CloseFailedText(wb), 0
            keptSourceNote = StaleSummaryText()
            keptSourceIsStale = True
            CloseIfUntouched = True
        End If
    Else
        ' 改过 / 另存过：不关，归属转进同一个集合（类别 1），不再用单份 keptWb 跟踪（oracle D4-N1）
        TrackOwn wb, KeptSourceNoteText(wb, savedAtOpen), 1
        keptSourceNote = StaleSummaryText()
        keptSourceIsStale = True
        CloseIfUntouched = True
    End If
End Function

' —— 没能自动关闭的源副本（可能有多本，2026-12-09 oracle D2-01）——
' 原先只有一个槽位（staleOwn），连续两次关不掉时后一本会顶掉前一本的跟踪，前一本从此没人再关。
' 现在用三个一一对应的集合（工作簿 + 说明文字 + 类别），一律按对象身份判断，不按名字 / 路径。
' 类别：0 = 关不掉的干净副本（下次再试关闭）；1 = 改过 / 另存过而留下的副本（不再自动关闭）。

' 集合的惰性初始化（模块级集合声明后是 Nothing，不能直接用）
Private Sub EnsureStaleSlots()
    On Error Resume Next
    If staleOwns Is Nothing Then Set staleOwns = New Collection
    If staleNoteTexts Is Nothing Then Set staleNoteTexts = New Collection
    If staleDirty Is Nothing Then Set staleDirty = New Collection
End Sub

' 跟踪中的副本数量
Private Function StaleCount() As Long
    On Error Resume Next
    StaleCount = 0
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Function
    StaleCount = staleOwns.Count
End Function

' wb 是否在「关不掉」的集合里（按对象身份，不按名字 / 路径）
Private Function StaleOwned(ByVal wb As Object) As Boolean
    Dim i As Long
    On Error Resume Next
    StaleOwned = False
    If wb Is Nothing Then Exit Function
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Function
    For i = 1 To staleOwns.Count
        If staleOwns(i) Is wb Then
            StaleOwned = True
            Exit Function
        End If
    Next i
End Function

' 把 wb 加进集合（已经在了就不重复加；说明与类别按最新状态覆盖）
Private Sub AddStaleOwn(ByVal wb As Object, ByVal note As String)
    TrackOwn wb, note, 0
End Sub

' 记 / 改一本仍开着的源副本（三个集合一一对应）。已经在了就更新说明与类别。
' 类别：0 = 关不掉的干净副本（下次再试）；1 = 改过 / 另存过（不再自动关）。
Private Sub TrackOwn(ByVal wb As Object, ByVal note As String, ByVal kind As Long)
    Dim i As Long
    On Error Resume Next
    If wb Is Nothing Then Exit Sub
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Sub
    For i = 1 To staleOwns.Count
        If staleOwns(i) Is wb Then
            If Not staleNoteTexts Is Nothing Then
                If i <= staleNoteTexts.Count Then
                    staleNoteTexts.Add note, , i
                    staleNoteTexts.Remove i + 1
                Else
                    staleNoteTexts.Add note
                End If
            End If
            If Not staleDirty Is Nothing Then
                If i <= staleDirty.Count Then
                    staleDirty.Add kind, , i
                    staleDirty.Remove i + 1
                Else
                    staleDirty.Add kind
                End If
            End If
            Exit Sub
        End If
    Next i
    staleOwns.Add wb
    If Not staleNoteTexts Is Nothing Then staleNoteTexts.Add note
    If Not staleDirty Is Nothing Then staleDirty.Add kind
End Sub

' wb 在集合里的类别：-1 = 不在；0 = 关不掉的干净副本；1 = 改过 / 另存过
Private Function StaleKindOf(ByVal wb As Object) As Long
    Dim i As Long
    On Error Resume Next
    StaleKindOf = -1
    If wb Is Nothing Then Exit Function
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Function
    For i = 1 To staleOwns.Count
        If staleOwns(i) Is wb Then
            StaleKindOf = 0
            If Not staleDirty Is Nothing Then
                If i <= staleDirty.Count Then StaleKindOf = staleDirty(i)
            End If
            Exit Function
        End If
    Next i
End Function

' 集合里某一类别的数量
Private Function StaleKindCount(ByVal kind As Long) As Long
    Dim i As Long
    On Error Resume Next
    StaleKindCount = 0
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Function
    If staleDirty Is Nothing Then Exit Function
    For i = 1 To staleOwns.Count
        If i <= staleDirty.Count Then
            If staleDirty(i) = kind Then StaleKindCount = StaleKindCount + 1
        End If
    Next i
End Function

' 这本副本现在是不是「已保存」（用户后来保存 / 另存了）：只用于生成显示文本，不改类别。
' 读不出状态（已关闭、对象失效）时按「没保存」处理，保持原来的说法（oracle D5-D4-02）。
Private Function StaleSavedNow(ByVal wb As Object) As Boolean
    Dim w As Object, v As Boolean, fn As String
    On Error Resume Next
    StaleSavedNow = False
    If wb Is Nothing Then Exit Function
    ' 按完整路径在 Workbooks 里找同一本：这里只用来决定「显示成哪种说法」，
    ' 不参与归属判断，所以路径比对足够（副本被另存后名字会变，正好按新名字找）
    fn = ""
    fn = wb.FullName
    If Err.Number <> 0 Then Exit Function
    If Len(fn) = 0 Then Exit Function
    For Each w In Application.Workbooks
        If StrComp(w.FullName, fn, vbTextCompare) = 0 Then
            v = False
            v = w.Saved
            If Err.Number = 0 Then StaleSavedNow = v
            Exit Function
        End If
    Next w
End Function

' 按对象身份把 wb 从集合里去掉（三个集合同步删，保持下标对应）
Private Sub DropStaleOwn(ByVal wb As Object)
    Dim i As Long
    On Error Resume Next
    If wb Is Nothing Then Exit Sub
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Sub
    For i = staleOwns.Count To 1 Step -1
        If staleOwns(i) Is wb Then DropStaleAt i
    Next i
End Sub

' 按下标从三个集合里同步删一项（越界不算错）
Private Sub DropStaleAt(ByVal i As Long)
    On Error Resume Next
    If staleOwns Is Nothing Then Exit Sub
    If i < 1 Or i > staleOwns.Count Then Exit Sub
    staleOwns.Remove i
    On Error Resume Next
    If Not staleNoteTexts Is Nothing Then
        If i <= staleNoteTexts.Count Then staleNoteTexts.Remove i
    End If
    If Not staleDirty Is Nothing Then
        If i <= staleDirty.Count Then staleDirty.Remove i
    End If
End Sub

' 跟踪中的副本名字，用 | 连起来（状态 / 测试钩子里能看出「有几本、分别是谁」）
Private Function StaleNames() As String
    Dim i As Long
    Dim n As String
    On Error Resume Next
    StaleNames = ""
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Function
    For i = 1 To staleOwns.Count
        n = ""
        n = staleOwns(i).Name
        If Len(n) = 0 Then n = "?"
        If Len(StaleNames) > 0 Then StaleNames = StaleNames & "|"
        StaleNames = StaleNames & n
    Next i
End Function

' 用户已经自己关掉的副本从跟踪里去掉（留着只会让「没能自动关闭」的说明一直挂着）
Private Sub PruneStaleClosed()
    Dim i As Long
    Dim wb As Object
    On Error Resume Next
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Sub
    For i = staleOwns.Count To 1 Step -1
        Set wb = Nothing
        Set wb = staleOwns(i)
        If wb Is Nothing Then
            DropStaleAt i
        ElseIf Not WorkbookIsOpen(wb) Then
            DropStaleAt i
        End If
    Next i
End Sub

' 关闭动作统一走这里：测试钩子可以注入「Close 失败」（隐藏实例里没法真让文件被占用；生产恒不注入）
Private Sub TryCloseClean(ByVal wb As Object)
    On Error Resume Next
    If wb Is Nothing Then Exit Sub
    If testCloseFailCount > 0 Then
        testCloseFailCount = testCloseFailCount - 1
        Err.Raise 1001, , "测试注入：Close 失败"
        Exit Sub
    End If
    wb.Close SaveChanges:=False
End Sub

' 再试一次没能关掉的源副本（全部）：仍「只读且已保存」才关，关不掉就继续留着。
' 用户在里面改过 / 另存过的：改成「改过、保留打开」类别，继续留在集合里但以后不再尝试关闭
' （既别把人改的内容收掉，也别让多本之间互相顶掉跟踪——2026-12-09 oracle D4-N1）。
Private Sub RetryStaleOwns()
    Dim i As Long
    Dim wb As Object
    On Error Resume Next
    EnsureStaleSlots
    If staleOwns Is Nothing Then Exit Sub
    For i = staleOwns.Count To 1 Step -1
        Set wb = Nothing
        Set wb = staleOwns(i)
        If wb Is Nothing Then
            DropStaleAt i                                     ' 对象已经没了
        ElseIf Not WorkbookIsOpen(wb) Then
            DropStaleAt i                                     ' 已经被手动关掉了：移出跟踪即可
        ElseIf StaleKindOf(wb) = 1 Then
            ' 已经记为「改过、保留打开」：不关，继续跟踪（用户自己关掉后由 PruneStaleClosed 移出）
        ElseIf Not SourceCopyUntouched(wb) Then
            ' 用户在这个副本里改过 / 另存过：不关、不丢跟踪，改类别并更新说明（oracle D3-02 / D4-N1）
            TrackOwn wb, KeptSourceNoteText(wb, True), 1
        Else
            Err.Clear
            TryCloseClean wb
            If Err.Number <> 0 Then
                Err.Clear                                     ' 还是关不掉：留着，下次再试
            Else
                DropStaleAt i
            End If
        End If
    Next i
End Sub

' 一份「没改过」的源副本没能关掉（Close 报错，例如被别处占用）：如实说明，并说明会再试。
Private Function CloseFailedText(ByVal wb As Object) As String
    Dim n As String
    On Error Resume Next
    n = ""
    If Not wb Is Nothing Then n = wb.Name
    If Len(n) = 0 Then n = srcWbName
    If Len(n) = 0 Then n = "源工作簿"
    CloseFailedText = "！ 有一个加载项打开的源工作簿「" & n & "」没能自动关闭（可能正被占用），仍开着，下次拾取或退出 Excel 时会再关一次"
End Function

' 当前「关不掉」集合的汇总说法：只有一本时点名；多本时不点名——
' 用户可能一本一本关，若把名字写死，关掉其中一本后说明还会提已关的那本（2026-12-09 oracle D3-03）。
Private Function StaleSummaryText() As String
    Dim n As Long, d As Long
    Dim s As String, nm As String, wb As Object
    On Error Resume Next
    StaleSummaryText = ""
    PruneStaleClosed
    n = StaleCount()
    If n <= 0 Then Exit Function
    If n = 1 Then
        s = ""
        If Not staleNoteTexts Is Nothing Then
            If staleNoteTexts.Count >= 1 Then s = staleNoteTexts(1)
        End If
        If Len(s) = 0 Then s = "！ 有一个加载项打开的源工作簿仍开着"
        '改过的副本后来被用户保存 / 另存了：说明改成中性说法，不再讲「还没保存」、用当前文件名。
        '只影响显示文本，不改类别、也不恢复自动关闭——用户已经接手这本副本（oracle D5-D4-02）。
        If StaleKindCount(1) > 0 Then
            Set wb = Nothing
            If Not staleOwns Is Nothing Then
                If staleOwns.Count >= 1 Then Set wb = staleOwns(1)
            End If
            If StaleSavedNow(wb) Then
                nm = ""
                If Not wb Is Nothing Then nm = wb.Name
                If Len(nm) = 0 Then nm = "源工作簿"
                s = "！ 源工作簿「" & ClipW(nm, CELLREF_NAME_MAX) & "」仍开着，不会自动关闭；不需要请手动关闭"
            End If
        End If
        StaleSummaryText = s
        Exit Function
    End If
    d = StaleKindCount(1)
    If d = 0 Then
        StaleSummaryText = "！ 有 " & n & " 份加载项打开的源工作簿没能自动关闭（可能正被占用），下次拾取或退出 Excel 时会再关一次"
    ElseIf d >= n Then
        StaleSummaryText = "！ 有 " & n & " 份加载项打开的源工作簿被改过、没有自动关闭，请自行保存或关闭"
    Else
        ' 混合状态：不声称「多本都会再次自动关闭」，也不声称都已改过（oracle D4-N1）
        StaleSummaryText = "！ 有 " & n & " 份加载项打开的源工作簿仍开着；已改过的请自行保存或关闭，没改过的会在下次拾取或退出时再试"
    End If
End Function

' 源副本是不是「没动过」：仍是只读、且没有未保存修改。读不出状态一律按「动过」返回 False。
Private Function SourceCopyUntouched(ByVal wb As Object) As Boolean
    On Error Resume Next
    SourceCopyUntouched = False
    If wb Is Nothing Then Exit Function
    If Not wb.ReadOnly Then Exit Function
    If Not wb.Saved Then Exit Function
    SourceCopyUntouched = True
End Function

' 改过 / 另存过的源副本留给用户的话：按「打开那一刻的 .Saved」分两种说法。
' 有的文件 Excel 一打开 .Saved 就是 False（公式重算），不能因此退回静默关闭——那种也留着并说明。
Private Function KeptSourceNoteText(ByVal wb As Object, ByVal savedAtOpen As Boolean) As String
    Dim n As String
    On Error Resume Next
    n = ""
    If Not wb Is Nothing Then n = wb.Name
    If Len(n) = 0 Then n = srcWbName
    If Len(n) = 0 Then n = "源工作簿"
    If savedAtOpen Then
        KeptSourceNoteText = "！ 源工作簿「" & n & "」里有你改过、还没保存的内容，没有自动关闭。要留请自己保存，不要了就手动关掉它"
    Else
        KeptSourceNoteText = "！ 源工作簿「" & n & "」打开后就带着未保存状态（通常是公式重算），保险起见没有自动关闭；不需要就手动关掉它"
    End If
End Function

' 取出「上一本改过、没有自动关闭」的说明（有就返回并清空），供下一次提示带出去。
Private Function TakeKeptNote() As String
    TakeKeptNote = keptSourceNote
    keptSourceNote = ""
End Function

' 底稿在拾取途中被关掉时的提示：拾取取消，顺带说清源副本的去向（这里不关闭任何工作簿）。
Private Function TargetGoneNote() As String
    Dim s As String
    s = "！ 目标底稿已关闭，拾取已取消"
    If Not openedByUs Is Nothing Then
        s = s & "。源工作簿仍开着：没改过的会在下次拾取或退出 Excel 时关闭，改过的不会自动关闭"
    End If
    If StaleCount() > 0 Then
        ' 底稿关掉时也要把「还有源副本开着」说出来，别被「底稿已关闭」盖掉（oracle D4-N2）
        s = s & "。另有 " & StaleCount() & " 份加载项打开的源工作簿仍开着（改过的请自行保存或关闭）"
    End If
    TargetGoneNote = s
End Function

'释放监听并清空全部会话状态，不关闭任何工作簿（给事件过程里用的版本）。
Private Sub ResetSession()
    On Error Resume Next
    ReleaseListener
    Set srcWb = Nothing
    srcWbName = ""
    srcWbPath = ""
    srcSheet = ""
    srcAddr = ""
    previewText = ""
    picking = False
    Set tgtWb = Nothing
    Set tgtCells = Nothing
    tgtIndex = 0
    lastWriteTick = 0
End Sub

'创建拾取监听并绑定到 Application。绑定不上时保持 Nothing：实时预览失效，但「插入引用」的两步确认仍可用。
Private Sub BindListener()
    On Error Resume Next
    Set listener = Nothing
    If Not ATTACHLINK_CELLREF_LIVE Then Exit Sub
    Set listener = New AttachLinkPickListener
    If listener Is Nothing Then Exit Sub
    Set listener.app = Application
    If Err.Number <> 0 Then
        Err.Clear
        Set listener = Nothing
    End If
End Sub

Private Sub ReleaseListener()
    On Error Resume Next
    Set listener = Nothing
End Sub

'恢复打开源工作簿前保存的宿主设置。
Private Sub RestoreAppState(ByVal prevEvents As Boolean, ByVal prevAlerts As Boolean, ByVal prevScreen As Boolean, ByVal prevAutoSec As Long, ByVal haveAutoSec As Boolean)
    On Error Resume Next
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If haveAutoSec Then Application.AutomationSecurity = prevAutoSec
End Sub

'按完整路径在已打开的工作簿里找（加载项不在 Application.Workbooks 里，天然被排除）。
Private Function FindOpenWorkbook(ByVal fullName As String) As Object
    Dim w As Object
    On Error Resume Next
    For Each w In Application.Workbooks
        If StrComp(w.FullName, fullName, vbTextCompare) = 0 Then
            Set FindOpenWorkbook = w
            Exit Function
        End If
    Next w
End Function

' 这本工作簿是否还开着（2026-12-09 oracle D2-03）：按对象身份遍历 Workbooks，不按名字 / 完整路径。
' 别的加载项同时开关工作簿、或同一路径换开了一本新的时，按名字 / 路径比会误判；
' 本功能跟踪的始终是同一份 COM 引用，Is 才是严格证明。身份不可知时一律当「没开」（宁可不去关）。
Private Function WorkbookIsOpen(ByVal wb As Object) As Boolean
    Dim w As Object
    On Error Resume Next
    WorkbookIsOpen = False
    If wb Is Nothing Then Exit Function
    For Each w In Application.Workbooks
        If w Is wb Then
            WorkbookIsOpen = True
            Exit Function
        End If
    Next w
End Function

'两个工作簿是否同一本：先按对象身份（别名路径下 Open 会交回同一份引用），再按完整路径比较（忽略大小写）。
Private Function SameWorkbook(ByVal a As Object, ByVal b As Object) As Boolean
    On Error Resume Next
    SameWorkbook = False
    If a Is Nothing Then Exit Function
    If b Is Nothing Then Exit Function
    If a Is b Then
        SameWorkbook = True
        Exit Function
    End If
    SameWorkbook = (StrComp(a.FullName, b.FullName, vbTextCompare) = 0)
End Function

Private Function IsWebPath(ByVal p As String) As Boolean
    IsWebPath = (InStr(1, p, "://", vbTextCompare) > 0)
End Function

Private Function IsLockedTarget(ByVal cell As Object) As Boolean
    On Error Resume Next
    IsLockedTarget = False
    IsLockedTarget = (cell.Locked And cell.Worksheet.ProtectContents)
End Function

'外部引用公式用的引用文本（整段引用只能有一对单引号，统一加引号最稳：文件名带空格时也合法）：
'   同目录： '[文件名]工作表'!$C$5
'   不同目录：'目录[文件名]工作表'!$C$5        ← 引号包住「目录[文件名]工作表」整体，内部单引号双写
Private Function FormulaText(ByVal fromWb As Object, ByVal wb As Object, ByVal fromSheet As String, ByVal fromAddr As String) As String
    Dim dirSrc As String, dirTgt As String, sh As String
    On Error GoTo Fail
    sh = Replace(fromSheet, "'", "''")
    dirSrc = Left$(fromWb.FullName, Len(fromWb.FullName) - Len(fromWb.Name))
    dirTgt = Left$(wb.FullName, Len(wb.FullName) - Len(wb.Name))
    If StrComp(dirSrc, dirTgt, vbTextCompare) = 0 Then
        FormulaText = "'[" & fromWb.Name & "]" & sh & "'!" & fromAddr
    Else
        FormulaText = "'" & Replace(dirSrc, "'", "''") & "[" & fromWb.Name & "]" & sh & "'!" & fromAddr
    End If
    Exit Function
Fail:
    FormulaText = "'[" & fromWb.Name & "]" & sh & "'!" & fromAddr
End Function

'$C$5 → C5
Private Function RangeLabel(ByVal addr As String) As String
    RangeLabel = Replace(addr, "$", "")
End Function

Private Function TargetDesc(ByVal idx As Long) As String
    Dim c As Object
    On Error Resume Next
    TargetDesc = "?"
    If tgtCells Is Nothing Then Exit Function
    If idx >= 1 And idx <= tgtCells.Count Then
        Set c = tgtCells(idx)
        TargetDesc = c.Worksheet.Name & "!" & c.Address(0, 0)
    End If
End Function

'（第 i / n 格）：一批只有一个目标格时为空串。
Private Function TargetProgress() As String
    Dim n As Long
    On Error Resume Next
    TargetProgress = ""
    n = 0
    If Not tgtCells Is Nothing Then n = tgtCells.Count
    If n > 1 Then TargetProgress = "（" & tgtIndex & "/" & n & "）"
End Function

'按显示宽度截断：全角算 1，半角字母数字算 0.6，半角空格和标点算 0.4（实测：功能区 1 个全角字约 12 逻辑像素，
'数字约 7）；超出部分以 … 结尾，不切断代理对。
Private Function ClipW(ByVal s As String, ByVal maxUnits As Double) As String
    Dim i As Long, w As Double, a As Long
    On Error Resume Next
    ClipW = ""
    If maxUnits <= 0 Then Exit Function
    If DispW(s) <= maxUnits Then
        ClipW = s
        Exit Function
    End If
    w = 0
    For i = 1 To Len(s)
        w = w + CharW(AscW(Mid$(s, i, 1)))
        If w > maxUnits - 1 Then
            ClipW = Left$(s, i - 1)
            If Len(ClipW) > 0 Then
                a = AscW(Right$(ClipW, 1))
                If a < 0 Then a = a + 65536
                If a >= &HD800 And a <= &HDBFF Then ClipW = Left$(ClipW, Len(ClipW) - 1)
            End If
            ClipW = ClipW & "…"
            Exit Function
        End If
    Next i
    ClipW = s
End Function

'一个字符的显示宽度。
Private Function CharW(ByVal a As Long) As Double
    If a < 0 Then a = a + 65536
    If a > 255 Then
        CharW = 1
    ElseIf (a >= 48 And a <= 57) Or (a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Then
        CharW = 0.6
    Else
        CharW = 0.4
    End If
End Function

'显示宽度（全角字数）。
Private Function DispW(ByVal s As String) As Double
    Dim i As Long, w As Double
    On Error Resume Next
    w = 0
    For i = 1 To Len(s)
        w = w + CharW(AscW(Mid$(s, i, 1)))
    Next i
    DispW = w
End Function

'n 个全角空格：功能区标签会去掉行尾的半角空格，行内对齐只能用它（U+3000，源码里不直接写不可见字符）。
Private Function FW(ByVal n As Long) As String
    On Error Resume Next
    FW = String$(n, ChrW(&H3000))
End Function

'「工作簿 单右尖括号 工作表」之间的分隔符（U+203A 不在 GBK 里，只能运行时拼）。
Private Function Sep() As String
    On Error Resume Next
    Sep = " " & ChrW(&H203A) & " "
End Function

'定下源工作簿，并当场把名字和完整路径留底（之后源工作簿被用户关掉，对象就读不到名字了）。
Private Sub SetSource(ByVal wb As Object)
    On Error Resume Next
    Set srcWb = wb
    srcWbName = ""
    srcWbPath = ""
    If wb Is Nothing Then Exit Sub
    srcWbName = wb.Name
    srcWbPath = wb.FullName
End Sub

'源工作簿名：对象还读得到名字时记下留底并返回；读不到（源工作簿已被用户关闭）时返回留底，空串 = 还没有源。
Private Function SrcName() As String
    Dim s As String
    On Error Resume Next
    s = ""
    If Not srcWb Is Nothing Then s = srcWb.Name
    If Len(s) > 0 Then srcWbName = s
    SrcName = srcWbName
End Function

'源工作簿完整路径，留底规则同 SrcName()。
Private Function SrcPath() As String
    Dim s As String
    On Error Resume Next
    s = ""
    If Not srcWb Is Nothing Then s = srcWb.FullName
    If Len(s) > 0 Then srcWbPath = s
    SrcPath = srcWbPath
End Function

'取自哪里：源工作簿名 + Sep() + 工作表!单元格（行内宽度上限见 CELLREF_NAME_MAX / CELLREF_SHEET_MAX）。
Private Function SourceDesc() As String
    On Error Resume Next
    SourceDesc = ""
    If Len(SrcName()) = 0 Then Exit Function
    SourceDesc = ClipW(SrcName(), CELLREF_NAME_MAX) & Sep() & ClipW(srcSheet, CELLREF_SHEET_MAX) & "!" & RangeLabel(srcAddr)
End Function

'写到哪格：工作表!单元格（第 i/n 个）。
Private Function TargetShort() As String
    On Error Resume Next
    TargetShort = ClipW(TargetDesc(tgtIndex), 24) & TargetProgress()
End Function

'屏幕提示全文截断。
Private Function ClipTip(ByVal s As String) As String
    On Error Resume Next
    ClipTip = s
    If Len(s) > CELLREF_TIP_MAX Then ClipTip = Left$(s, CELLREF_TIP_MAX - 1) & "…"
End Function

'记下最近一次结果或提醒（√ / ！ 开头），显示在功能区「提示」行；空串 = 没有提示，提示行改说下一步怎么做。
Private Sub Note(ByVal msg As String)
    lastMsg = msg
    lastMsgIsKept = False
End Sub

' 提示行里的说明若是「保留副本」那一句，按副本当前状态重算一次（副本被保存 / 另存 / 关掉都会变）。
Private Sub RefreshKeptMsg()
    On Error Resume Next
    If Not lastMsgIsKept Then Exit Sub
    lastMsg = StaleSummaryText()
End Sub

'把「上一轮没收掉的源副本」的说法记下来：新会话的引导语之后（Note ""）仍要能带出来，
'别让用户以为副本已经被关掉了。一直带到集合里没有副本为止（KeptNoteLive 重建 / 清空）或卸载时。
Private Sub RememberKept(ByVal msg As String)
    On Error Resume Next
    savedKeptNote = msg
    ' 记住这条说明说的是哪一类：staleOwns 里「没能自动关闭」的副本，还是改过留下的副本。
    ' 存活一律看 staleOwns（可能有好几本），没有单份引用可看（2026-12-09 oracle D2-02 / D4-N1）
    savedKeptIsStale = keptSourceIsStale
End Sub

' 上一轮留下的说明现在还该不该说：集合里还有仍开着的副本才说；都被用户关掉了就清掉，
' 别在之后的每一次拾取里反复提示（2026-12-09 编排者探针 / oracle D3-03 / D4-N1）。
' 说法一律按集合里「仍在跟踪的副本」重建：关掉其中一本后不会再点名已关的那本。
Private Function KeptNoteLive() As Boolean
    On Error Resume Next
    KeptNoteLive = False
    If Len(savedKeptNote) = 0 Then Exit Function
    PruneStaleClosed
    If StaleCount() > 0 Then
        savedKeptNote = StaleSummaryText()
        savedKeptIsStale = True
        KeptNoteLive = True
    Else
        savedKeptNote = ""
        savedKeptIsStale = False
    End If
End Function

Private Function B(ByVal v As Boolean) As String
    B = IIf(v, "1", "0")
End Function
