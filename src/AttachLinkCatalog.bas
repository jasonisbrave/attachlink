Attribute VB_Name = "AttachLinkCatalog"
Option Explicit

'==============================================================================
' 附件目录（归档件导航台账）
'------------------------------------------------------------------------------
' 场景：归档迁移把附件夹移到归档目录后，复核人需要在几十份底稿之间来回跳。
' 做法：迁移结束时在归档目录（与底稿同级）生成「！附件目录.xlsx」，每条附件
'       超链接一行，五列：
'         超链接位置（底稿 · 工作表!单元格，点开跳到那一格）
'         显示名称（被引用单元格上显示的原文）
'         对应附件（解析后的附件文件，点开直接打开文件）
'         操作人（本加载项不记操作日志，留空；Re-Filing 生成的同名列有值）
'         修改时间（附件文件在磁盘上的最后修改时间）
'       地址一律相对（工作簿文件名 / 附件\子路径），整夹搬移后仍可用。
' 版式沿用 Re-Filing 0.8.6 生成的同名台账（标题条 / 副标题 / 表头配色、
' 行高 24、自动筛选、表头批注、打印区域、左侧与底部分隔线、A/C 列超链接
' 样式），便于两条产品线的归档件看起来是同一套东西。
' 归属标记：末三行 Tool / Version / Exported（B 列为值）。已存在同名文件但
' 没有本加载项的标记时拒绝覆盖——那可能是 Re-Filing 或手工台账。
' 重建口径：整表重建 A:E，F 列及以后（人工补充的列）原样保留；行序固定为
' 工作簿名 → 工作表顺序 → 单元格行列，重跑时人工列仍对得上同一批链接。
' 范围：归档目录第一层的 Excel 底稿（与归档迁移一致），跳过 ~$ 临时文件、
'       本目录文件、「附件清单」表。
'==============================================================================

Public Const CATALOG_FILE_NAME As String = "！附件目录.xlsx"
Public Const CATALOG_SHEET_NAME As String = "附件目录"

Private Const CATALOG_TOOL_VALUE As String = "AttachLink"
Private Const CATALOG_EXT_LIST As String = "|xls|xlsx|xlsm|xlsb|"
Private Const CATALOG_TEXT_MAX As Long = 260          '文本扫描：单元格文字最长字符数
Private Const CATALOG_SCAN_MAX As Long = 200000       '文本扫描：单表 UsedRange 超过这么多格就跳过
Private Const CATALOG_COL_MAX As Long = 5             '重建 A:E；F 列及以后是人工列，保持不动
Private catalogSep As String             '记录字段分隔符（Chr$(1)）；Const 不允许函数调用，运行时初始化

' 版式常量（与 Re-Filing 0.8.6 的「！附件目录」一致）
Private Const CATALOG_FONT As String = "微软雅黑"
Private Const CATALOG_TITLE_FILL As Long = 6567967      'RGB(31,56,100)
Private Const CATALOG_SUB_FILL As Long = 16248552       'RGB(232,238,247)
Private Const CATALOG_HEAD_FILL As Long = 9917743       'RGB(47,85,151)
Private Const CATALOG_SUB_FONT_COLOR As Long = 6968388  'RGB(68,84,106)
Private Const CATALOG_LINE_COLOR As Long = 15064278     'RGB(214,220,229)
Private Const CATALOG_HEAD_LINE_COLOR As Long = 14005149
Private Const CATALOG_LINK_COLOR As Long = 12673797     'RGB(5,99,193)
Private Const CATALOG_TEXT_COLOR As Long = 2236962      'RGB(34,34,34)
Private Const CATALOG_FOOT_COLOR As Long = 2315831
Private Const CATALOG_ROW_HEIGHT As Double = 24

' 生成目录（对外入口）。返回汇总文本；失败信息也包含在返回文本里。
' 由「归档迁移」在改写完成后自动调用，也可单独调用以便重跑。
Public Function AttachLink_BuildCatalogCore(ByVal rootDir As String) As String
    Dim fso As Object
    Dim attachDir As String, catPath As String
    Dim byRel As Object, byName As Object
    On Error GoTo Fail
    AttachLink_BuildCatalogCore = "附件目录未生成。"
    If Len(rootDir) = 0 Then
        AttachLink_BuildCatalogCore = "附件目录未生成：没有归档目录。"
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(rootDir) Then
        AttachLink_BuildCatalogCore = "附件目录未生成：归档目录不存在 - " & rootDir
        Exit Function
    End If
    rootDir = fso.GetAbsolutePathName(rootDir)
    attachDir = fso.GetAbsolutePathName(rootDir & "\" & ATTACH_FOLDER_NAME)
    catPath = rootDir & "\" & CATALOG_FILE_NAME

    ' 附件夹索引：相对子路径 -> 文件；文件名（小写）-> 完整路径（文本兜底用）
    Set byRel = CreateObject("Scripting.Dictionary")
    Set byName = CreateObject("Scripting.Dictionary")
    byRel.CompareMode = 1
    byName.CompareMode = 1
    If fso.FolderExists(attachDir) Then CatIndexFolder fso, attachDir, "", byRel, byName

    Dim catWb As Object, openedByUs As Boolean, existed As Boolean
    Dim wsCat As Object
    existed = fso.FileExists(catPath)
    Set catWb = CatWorkbookByPath(catPath)
    If catWb Is Nothing And existed Then
        Set catWb = Application.Workbooks.Open(catPath)
        openedByUs = True
    End If
    If catWb Is Nothing Then
        Set catWb = Application.Workbooks.Add
        openedByUs = True
        existed = False
    End If
    If existed Then
        ' 先只找现成的「附件目录」表并核对归属，确认是本加载项生成的才动它——
        ' 外来文件 / 已打开的文件不能因为加表、改名而被改动
        Set wsCat = CatFindSheet(catWb)
        If wsCat Is Nothing Then
            If openedByUs Then catWb.Close SaveChanges:=False
            AttachLink_BuildCatalogCore = "已存在同名「" & CATALOG_FILE_NAME & "」，但没有「" & CATALOG_SHEET_NAME & "」工作表。" & _
                "为避免覆盖别的工具或手工维护的文件，本次未改写。请先改名或移走该文件，再重跑。"
            Exit Function
        End If
        If Not CatLooksOwned(wsCat) Then
            If openedByUs Then catWb.Close SaveChanges:=False
            AttachLink_BuildCatalogCore = "已存在同名「" & CATALOG_FILE_NAME & "」，但它不是本加载项生成的（缺少归属标记）。" & _
                "为避免覆盖别的工具或手工维护的目录，本次未改写。请先改名或移走该文件，再重跑。"
            Exit Function
        End If
    Else
        Set wsCat = CatEnsureSheet(catWb)
        If wsCat Is Nothing Then
            If openedByUs Then catWb.Close SaveChanges:=False
            AttachLink_BuildCatalogCore = "附件目录未生成：无法在目录工作簿里建立「" & CATALOG_SHEET_NAME & "」表。"
            Exit Function
        End If
    End If

    ' 收集：键 = 工作簿名 | 表序 | 行 | 列，值 = 记录串
    Dim recs As Object, keys As Variant
    Set recs = CreateObject("Scripting.Dictionary")
    recs.CompareMode = 1
    Dim bookCnt As Long
    bookCnt = CatCollectWorkbooks(fso, rootDir, catPath, attachDir, byRel, byName, recs)

    keys = CatSortedKeys(recs)
    Dim n As Long, catWarn As String
    n = CatWriteCatalog(fso, catWb, wsCat, keys, recs, catWarn)

    ' 保存：新建的另存为 xlsx（51 = xlOpenXMLWorkbook），已有的直接保存
    If existed Then
        catWb.Save
    Else
        catWb.SaveAs catPath, 51
    End If
    If openedByUs Then catWb.Close SaveChanges:=False

    AttachLink_BuildCatalogCore = "已生成附件目录：" & catPath & _
        "（" & n & " 条链接，覆盖 " & bookCnt & " 个底稿）。点「超链接位置」跳到该格，点「对应附件」打开文件。"
    If Len(catWarn) > 0 Then AttachLink_BuildCatalogCore = AttachLink_BuildCatalogCore & "（注意：" & catWarn & "）"
    Exit Function
Fail:
    Dim errDesc As String
    errDesc = Err.Description
    ' 兜底出口也要收掉本次打开 / 新建的目录工作簿，别把未保存的簿子留在 Excel 里
    On Error Resume Next
    If openedByUs Then
        If Not catWb Is Nothing Then catWb.Close SaveChanges:=False
    End If
    On Error GoTo 0
    AttachLink_BuildCatalogCore = "附件目录未生成：" & errDesc
End Function

'------------------------------------------------------------------------------
' 收集
'------------------------------------------------------------------------------
Private Function CatCollectWorkbooks(ByVal fso As Object, ByVal rootDir As String, ByVal catPath As String, _
                                     ByVal attachDir As String, ByVal byRel As Object, ByVal byName As Object, _
                                     ByVal recs As Object) As Long
    Dim names As Object, f As Object, ext As String
    Dim wb As Object, openedByUs As Boolean
    Dim bookCnt As Long
    Set names = CreateObject("Scripting.Dictionary")
    names.CompareMode = 1
    For Each f In fso.GetFolder(rootDir).Files
        ext = LCase$(fso.GetExtensionName(f.Name))
        If InStr(CATALOG_EXT_LIST, "|" & ext & "|") = 0 Then GoTo NextFile
        If Left$(f.Name, 2) = "~$" Then GoTo NextFile
        If StrComp(f.Name, fso.GetFileName(catPath), vbTextCompare) = 0 Then GoTo NextFile
        names.Add f.Name, f.Path
NextFile:
    Next f

    Dim key As Variant
    Dim beforeOpen As Collection
    For Each key In CatSortedStrings(names.Keys)
        Set wb = CatWorkbookByPath(CStr(names(key)))
        ' 8.3 短名 / 正反斜杠等别名写法：直接 Open 可能交回 Nothing（Excel 里已开着），
        ' 先用与归档迁移同一套别名识别找已打开的那一本
        If wb Is Nothing Then Set wb = AttachLink_WorkbookByAliasPath(CStr(names(key)))
        openedByUs = False
        If wb Is Nothing Then
            ' 再按对象身份确认归属：认不出的别名写法下 Excel 可能交回用户开着的那一本，
            ' 快照取不到就跳过，绝不把用户的工作簿当成本次打开的副本关掉
            Set beforeOpen = AttachLink_SnapshotWorkbooks()
            If beforeOpen Is Nothing Then GoTo NextBook
            On Error Resume Next
            Set wb = Application.Workbooks.Open(CStr(names(key)), 0, True)
            If Not (wb Is Nothing) Then openedByUs = Not AttachLink_WasOpenBefore(wb, beforeOpen)
            On Error GoTo 0
            If wb Is Nothing Then GoTo NextBook
        End If
        If wb Is Nothing Then GoTo NextBook
        On Error Resume Next
        CatScanWorkbook wb, attachDir, byRel, byName, recs
        If Err.Number <> 0 Then Err.Clear
        On Error GoTo 0
        bookCnt = bookCnt + 1
        If openedByUs Then wb.Close SaveChanges:=False
NextBook:
    Next key
    CatCollectWorkbooks = bookCnt
End Function

Private Sub CatScanWorkbook(ByVal wb As Object, ByVal attachDir As String, _
                            ByVal byRel As Object, ByVal byName As Object, ByVal recs As Object)
    Dim ws As Object, idx As Long
    Dim wbDir As String
    wbDir = CatParentPath(wb.FullName)
    For idx = 1 To wb.Worksheets.Count
        Set ws = wb.Worksheets(idx)
        If ws.Visible = -1 Then
            If StrComp(ws.Name, INDEX_SHEET_NAME, vbTextCompare) <> 0 Then
                If StrComp(ws.Name, CATALOG_SHEET_NAME, vbTextCompare) <> 0 Then
                    CatScanSheet ws, idx, wb.Name, wbDir, attachDir, byRel, byName, recs
                End If
            End If
        End If
    Next idx
End Sub

Private Sub CatScanSheet(ByVal ws As Object, ByVal sheetIdx As Long, ByVal bookName As String, _
                         ByVal wbDir As String, ByVal attachDir As String, _
                         ByVal byRel As Object, ByVal byName As Object, ByVal recs As Object)
    Dim hl As Object, cell As Object, addr As String, full As String, rel As String
    Dim txt As String, key As String
    On Error Resume Next

    ' 1) 真超链接：地址解析到附件夹内才登记
    For Each hl In ws.Hyperlinks
        addr = CatNormSlash(CStr(hl.Address))
        If Len(addr) > 0 Then
            If InStr(addr, "://") = 0 Then
                full = CatFullPath(addr, wbDir)
                If Len(full) > 0 Then
                    If CatIsSubPathOf(full, attachDir) Then
                        rel = CatRelSub(full, attachDir)
                        Set cell = hl.Range.Cells(1, 1)
                        txt = CStr(cell.Text)
                        If Len(txt) = 0 Then txt = CStr(hl.TextToDisplay)
                        If Len(txt) = 0 Then txt = addr
                        key = CatKey(bookName, sheetIdx, cell.Row, cell.Column)
                        If Not recs.Exists(key) Then
                            recs.Add key, bookName & CatSep() & ws.Name & CatSep() & _
                                cell.Address(False, False) & CatSep() & txt & CatSep() & rel & _
                                CatSep() & full
                        End If
                    End If
                End If
            End If
        End If
        Err.Clear
    Next hl

    ' 2) 纯文本单元格：归档件里常见「路径文本 + 链接在别处」的写法，按文件名兜底解析
    CatScanText ws, sheetIdx, bookName, attachDir, byName, recs
    Err.Clear
End Sub

Private Sub CatScanText(ByVal ws As Object, ByVal sheetIdx As Long, ByVal bookName As String, _
                        ByVal attachDir As String, ByVal byName As Object, ByVal recs As Object)
    Dim rng As Object, vals As Variant
    Dim r As Long, c As Long, base As String, rel As String, key As String
    Dim full As String
    Dim text As String
    On Error GoTo Done
    If byName.Count = 0 Then Exit Sub
    Set rng = ws.UsedRange
    If rng.Cells.Count > CATALOG_SCAN_MAX Then Exit Sub
    vals = rng.Value2
    If Not IsArray(vals) Then Exit Sub
    For r = 1 To UBound(vals, 1)
        For c = 1 To UBound(vals, 2)
            If VarType(vals(r, c)) = vbString Then
                text = Trim$(CStr(vals(r, c)))
                If Len(text) > 2 And Len(text) <= CATALOG_TEXT_MAX Then
                    If InStr(text, vbLf) = 0 And InStr(text, "://") = 0 Then
                        base = CatBaseName(text)
                        If Len(base) > 0 Then
                            If byName.Exists(base) Then
                                full = CStr(byName(base))
                                rel = CatRelSub(full, attachDir)
                                key = CatKey(bookName, sheetIdx, rng.Row + r - 1, rng.Column + c - 1)
                                If Not recs.Exists(key) Then
                                    recs.Add key, bookName & CatSep() & ws.Name & CatSep() & _
                                        ws.Cells(rng.Row + r - 1, rng.Column + c - 1).Address(False, False) & _
                                        CatSep() & text & CatSep() & rel & CatSep() & full
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next c
    Next r
Done:
End Sub

' 递归登记附件夹（跳过 ~$ 临时文件）
Private Sub CatIndexFolder(ByVal fso As Object, ByVal dir As String, ByVal relPrefix As String, _
                           ByVal byRel As Object, ByVal byName As Object)
    Dim f As Object, sub_ As Object, rel As String
    On Error Resume Next
    For Each f In fso.GetFolder(dir).Files
        If Left$(f.Name, 2) <> "~$" Then
            rel = relPrefix & f.Name
            If Not byRel.Exists(rel) Then byRel.Add rel, f.Path
            If Not byName.Exists(f.Name) Then byName.Add f.Name, f.Path
        End If
    Next f
    For Each sub_ In fso.GetFolder(dir).SubFolders
        CatIndexFolder fso, sub_.Path, relPrefix & sub_.Name & "\", byRel, byName
    Next sub_
End Sub

'------------------------------------------------------------------------------
' 写入与版式
'------------------------------------------------------------------------------
Private Function CatWriteCatalog(ByVal fso As Object, ByVal catWb As Object, ByVal wsCat As Object, _
                                 ByVal keys As Variant, ByVal recs As Object, ByRef warn As String) As Long
    Dim i As Long, n As Long, lastRow As Long
    Dim parts() As String
    Dim maxRow As Long
    On Error GoTo Fail

    ' 整表重建 A:E（F 列及以后是人工列，保持不动）
    maxRow = wsCat.UsedRange.Rows.Count
    If maxRow < 1 Then maxRow = 1
    wsCat.Range(wsCat.Cells(1, 1), wsCat.Cells(maxRow, CATALOG_COL_MAX)).Clear
    wsCat.Range(wsCat.Cells(1, 1), wsCat.Cells(maxRow, CATALOG_COL_MAX)).ClearComments

    With wsCat.Range(wsCat.Cells(1, 1), wsCat.Cells(1, CATALOG_COL_MAX))
        .Merge
        .Cells(1, 1).Value = "附件目录"
        .Cells(1, 1).Font.Name = CATALOG_FONT
        .Cells(1, 1).Font.Size = 18
        .Cells(1, 1).Font.Bold = True
        .Cells(1, 1).Font.Color = RGB(255, 255, 255)
        .Interior.Color = CATALOG_TITLE_FILL
        .Cells(1, 1).HorizontalAlignment = -4131      ' xlLeft
        .Cells(1, 1).IndentLevel = 1
        .VerticalAlignment = -4108                     ' xlCenter
    End With
    wsCat.Rows(1).RowHeight = 44

    n = UBound(keys) + 1
    If n < 0 Then n = 0
    wsCat.Range(wsCat.Cells(2, 1), wsCat.Cells(2, CATALOG_COL_MAX)).Merge
    With wsCat.Range("A2")
        .Value = "共 " & n & " 条超链接   ·   相对路径，整夹移动后仍可用"
        .Font.Name = CATALOG_FONT
        .Font.Size = 10
        .Font.Color = CATALOG_SUB_FONT_COLOR
        .Interior.Color = CATALOG_SUB_FILL
        .HorizontalAlignment = -4131
        .IndentLevel = 1
        .VerticalAlignment = -4108
    End With
    wsCat.Rows(2).RowHeight = 26

    wsCat.Range(wsCat.Cells(3, 1), wsCat.Cells(3, CATALOG_COL_MAX)).Value = _
        Array("超链接位置", "显示名称", "对应附件", "操作人", "修改时间")
    With wsCat.Range(wsCat.Cells(3, 1), wsCat.Cells(3, CATALOG_COL_MAX))
        .Font.Name = CATALOG_FONT
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = CATALOG_HEAD_FILL
        .HorizontalAlignment = -4131
        .IndentLevel = 1
        .VerticalAlignment = -4108
    End With
    wsCat.Rows(3).RowHeight = 30

    For i = 0 To n - 1
        lastRow = 4 + i
        parts = Split(CStr(recs(CStr(keys(i)))), CatSep())
        CatWriteRow fso, wsCat, lastRow, parts(0), parts(1), parts(2), parts(3), parts(4), parts(5)
    Next i

    ' 数据区分隔线（左侧 + 底部，与参考文件一致）
    If n > 0 Then
        With wsCat.Range(wsCat.Cells(4, 1), wsCat.Cells(3 + n, CATALOG_COL_MAX))
            .Font.Name = CATALOG_FONT
            .Font.Size = 10
            .VerticalAlignment = -4108
            .Borders.Item(7).LineStyle = 1            ' xlEdgeLeft
            .Borders.Item(9).LineStyle = 1            ' xlEdgeBottom
            .Borders.Item(7).Color = CATALOG_LINE_COLOR
            .Borders.Item(9).Color = CATALOG_LINE_COLOR
            .Borders.Item(12).LineStyle = 1           ' xlInsideVertical
            .Borders.Item(12).Color = CATALOG_LINE_COLOR
        End With
    End If

    ' 归属标记：Tool / Version / Exported
    lastRow = 4 + n + 1
    wsCat.Cells(lastRow, 1).Value = "Tool"
    wsCat.Cells(lastRow, 2).Value = CATALOG_TOOL_VALUE
    wsCat.Cells(lastRow + 1, 1).Value = "Version"
    wsCat.Cells(lastRow + 1, 2).Value = AttachLink_GetVersion()
    wsCat.Cells(lastRow + 2, 1).Value = "Exported"
    wsCat.Cells(lastRow + 2, 2).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    With wsCat.Range(wsCat.Cells(lastRow, 1), wsCat.Cells(lastRow + 2, 2))
        .Font.Name = CATALOG_FONT
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = CATALOG_FOOT_COLOR
    End With

    ' 表头带底边线
    With wsCat.Range(wsCat.Cells(3, 1), wsCat.Cells(3, CATALOG_COL_MAX))
        .Borders.Item(9).LineStyle = 1
        .Borders.Item(9).Color = CATALOG_HEAD_LINE_COLOR
    End With
    With wsCat.Range(wsCat.Cells(2, 1), wsCat.Cells(2, CATALOG_COL_MAX))
        .Borders.Item(9).LineStyle = 1
        .Borders.Item(9).Color = CATALOG_LINE_COLOR
    End With

    wsCat.Columns(1).ColumnWidth = 48
    wsCat.Columns(2).ColumnWidth = 54
    wsCat.Columns(3).ColumnWidth = 36
    wsCat.Columns(4).ColumnWidth = 16
    wsCat.Columns(5).ColumnWidth = 20
    wsCat.Tab.Color = CATALOG_HEAD_FILL

    ' 自动筛选与表头批注（与参考文件一致；重跑先清旧批注，AddComment 不会报重复）
    On Error Resume Next
    wsCat.AutoFilterMode = False
    wsCat.Range(wsCat.Cells(3, 1), wsCat.Cells(3 + n, CATALOG_COL_MAX)).AutoFilter
    CatAddComment wsCat.Cells(3, 1), "单击打开对应底稿，并定位到该单元格。相对路径，整夹移动后仍可用。"
    CatAddComment wsCat.Cells(3, 2), "底稿里超链接当时显示的文字，按台账原样记录。"
    CatAddComment wsCat.Cells(3, 3), "单击打开附件夹里的对应文件。台账无附件时留空。"
    CatAddComment wsCat.Cells(3, 4), "最后归集或改选该链接附件的操作人。本加载项不记操作日志，留空；Re-Filing 生成的台账有值。"
    CatAddComment wsCat.Cells(3, 5), "附件的最后修改时间；改名、移动不算变更。"

    ' 打印区域 / 横向一页宽（参考文件 A1:E33）
    On Error Resume Next
    wsCat.PageSetup.PrintArea = "$A$1:$E$" & (lastRow + 2)
    wsCat.PageSetup.Orientation = 2                     ' xlLandscape
    wsCat.PageSetup.FitToPagesWide = 1
    wsCat.PageSetup.FitToPagesTall = False

    ' 缩放 95%、冻结表头、关网格线（窗口对象不可用时跳过，不影响内容）
    On Error Resume Next
    wsCat.Activate
    catWb.Windows(1).Zoom = 95
    catWb.Windows(1).DisplayGridlines = False
    catWb.Windows(1).DisplayHeadings = False
    catWb.Windows(1).FreezePanes = False
    wsCat.Range("A4").Select
    catWb.Windows(1).FreezePanes = True

    ' 上面几段都用 Resume Next 兜底，异常不会走 Fail：这里廉价回读一遍，
    ' 写不进去的部分如实带回汇总，不把「部分失败」报成完全成功
    If Not wsCat.AutoFilterMode Then CatWarnAdd warn, "自动筛选未写入"
    If wsCat.Cells(3, 1).Comment Is Nothing Then CatWarnAdd warn, "表头批注未写入"
    If InStr(1, CStr(wsCat.PageSetup.PrintArea), "A$1", vbTextCompare) = 0 Then CatWarnAdd warn, "打印区域未写入"
    Dim linkCnt As Long
    linkCnt = 0
    If n > 0 Then linkCnt = wsCat.Range(wsCat.Cells(4, 1), wsCat.Cells(3 + n, 1)).Hyperlinks.Count
    If linkCnt <> n Then CatWarnAdd warn, "有 " & (n - linkCnt) & " 行的导航链接未写入"
    On Error GoTo Fail

    CatWriteCatalog = n
    Exit Function
Fail:
    ' 格式 / 筛选 / 打印区域没写全时如实带回，不要只报「已生成」
    CatWarnAdd warn, "版式未完全写入 - " & Err.Description
    CatWriteCatalog = n
End Function

Private Sub CatWarnAdd(ByRef warn As String, ByVal text As String)
    If Len(warn) > 0 Then warn = warn & "；"
    warn = warn & text
End Sub

Private Sub CatAddComment(ByVal c As Object, ByVal note As String)
    On Error Resume Next
    c.ClearComments
    c.AddComment note
End Sub

Private Sub CatWriteRow(ByVal fso As Object, ByVal wsCat As Object, ByVal r As Long, _
                        ByVal bookName As String, ByVal sheetName As String, ByVal cellAddr As String, _
                        ByVal txt As String, ByVal rel As String, ByVal fullPath As String)
    Dim c As Object
    On Error Resume Next
    Set c = wsCat.Cells(r, 1)
    wsCat.Hyperlinks.Add Anchor:=c, Address:=bookName, _
        SubAddress:="'" & Replace(sheetName, "'", "''") & "'!" & cellAddr, _
        TextToDisplay:=bookName & " · " & sheetName & "!" & cellAddr
    c.HorizontalAlignment = -4131
    c.IndentLevel = 1
    c.Font.Color = CATALOG_LINK_COLOR
    c.Font.Underline = 2

    Set c = wsCat.Cells(r, 2)
    If Len(txt) > CATALOG_TEXT_MAX Then txt = Left$(txt, CATALOG_TEXT_MAX) & "…"
    c.Value = txt
    c.HorizontalAlignment = -4131
    c.IndentLevel = 1
    c.Font.Color = CATALOG_TEXT_COLOR

    Set c = wsCat.Cells(r, 3)
    If Len(rel) > 0 Then
        Dim fname As String
        fname = rel
        If InStrRev(fname, "\") > 0 Then fname = Mid$(fname, InStrRev(fname, "\") + 1)
        wsCat.Hyperlinks.Add Anchor:=c, Address:=ATTACH_FOLDER_NAME & "\" & rel, _
            TextToDisplay:=fname, ScreenTip:=ATTACH_FOLDER_NAME & "\" & rel
        c.Font.Color = CATALOG_LINK_COLOR
        c.Font.Underline = 2
    Else
        c.Value = "（未找到对应附件）"
        c.Font.Color = CATALOG_TEXT_COLOR
    End If
    c.HorizontalAlignment = -4131
    c.IndentLevel = 1

    ' 操作人：本加载项不记操作日志，留空（列位与 Re-Filing 台账一致）
    Set c = wsCat.Cells(r, 4)
    c.Value = ""
    c.HorizontalAlignment = -4131
    c.IndentLevel = 1
    c.Font.Color = CATALOG_TEXT_COLOR

    ' 修改时间：附件文件在磁盘上的最后修改时间（先设文本格式，避免 Excel 把日期串转成序列号）
    Set c = wsCat.Cells(r, 5)
    c.NumberFormat = "@"
    c.Value = CatMTimeText(fso, fullPath)
    c.HorizontalAlignment = -4131
    c.IndentLevel = 1
    c.Font.Color = CATALOG_TEXT_COLOR

    wsCat.Rows(r).RowHeight = CATALOG_ROW_HEIGHT
End Sub

Private Function CatMTimeText(ByVal fso As Object, ByVal path As String) As String
    Dim f As Object
    On Error Resume Next
    CatMTimeText = ""
    If Len(path) = 0 Then Exit Function
    Set f = fso.GetFile(path)
    If f Is Nothing Then Exit Function
    CatMTimeText = Format$(f.DateLastModified, "yyyy-mm-dd hh:nn")
End Function

'------------------------------------------------------------------------------
' 小工具
'------------------------------------------------------------------------------
Private Function CatSep() As String
    If Len(catalogSep) = 0 Then catalogSep = Chr$(1)
    CatSep = catalogSep
End Function

Private Function CatKey(ByVal bookName As String, ByVal sheetIdx As Long, _
                        ByVal rw As Long, ByVal col As Long) As String
    CatKey = LCase$(bookName) & "|" & Format$(sheetIdx, "0000") & "|" & _
        Format$(rw, "0000000") & "|" & Format$(col, "00000")
End Function

' 键排序：工作簿名 → 表序 → 行 → 列（插入排序；条目数在千级以内）
Private Function CatSortedKeys(ByVal recs As Object) As Variant
    Dim arr As Variant, i As Long, j As Long, tmp As String
    arr = recs.Keys
    If Not IsArray(arr) Then
        CatSortedKeys = Array()
        Exit Function
    End If
    If UBound(arr) < LBound(arr) Then
        CatSortedKeys = Array()
        Exit Function
    End If
    For i = LBound(arr) + 1 To UBound(arr)
        tmp = CStr(arr(i))
        j = i - 1
        Do While j >= LBound(arr)
            If StrComp(CStr(arr(j)), tmp, vbTextCompare) <= 0 Then Exit Do
            arr(j + 1) = arr(j)
            j = j - 1
        Loop
        arr(j + 1) = tmp
    Next i
    CatSortedKeys = arr
End Function

Private Function CatSortedStrings(ByVal src As Variant) As Variant
    Dim arr As Variant, i As Long, j As Long, tmp As String
    arr = src
    If Not IsArray(arr) Then
        CatSortedStrings = Array()
        Exit Function
    End If
    For i = LBound(arr) + 1 To UBound(arr)
        tmp = CStr(arr(i))
        j = i - 1
        Do While j >= LBound(arr)
            If StrComp(CStr(arr(j)), tmp, vbTextCompare) <= 0 Then Exit Do
            arr(j + 1) = arr(j)
            j = j - 1
        Loop
        arr(j + 1) = tmp
    Next i
    CatSortedStrings = arr
End Function

Private Function CatWorkbookByPath(ByVal p As String) As Object
    Dim w As Object
    On Error Resume Next
    Set CatWorkbookByPath = Nothing
    For Each w In Application.Workbooks
        If StrComp(CStr(w.FullName), p, vbTextCompare) = 0 Then
            Set CatWorkbookByPath = w
            Exit Function
        End If
    Next w
End Function

Private Function CatFindSheet(ByVal wb As Object) As Object
    Dim ws As Object
    On Error Resume Next
    Set CatFindSheet = Nothing
    Set ws = wb.Worksheets(CATALOG_SHEET_NAME)
    If Not ws Is Nothing Then Set CatFindSheet = ws
End Function

Private Function CatEnsureSheet(ByVal wb As Object) As Object
    Dim ws As Object
    On Error Resume Next
    Set CatEnsureSheet = Nothing
    Set ws = wb.Worksheets(CATALOG_SHEET_NAME)
    If Not ws Is Nothing Then
        Set CatEnsureSheet = ws
        Exit Function
    End If
    If wb.Worksheets.Count = 1 Then
        Set ws = wb.Worksheets(1)
        If ws.UsedRange.Cells.Count <= 1 Then
            ws.Name = CATALOG_SHEET_NAME
            Set CatEnsureSheet = ws
            Exit Function
        End If
    End If
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = CATALOG_SHEET_NAME
    Set CatEnsureSheet = ws
End Function

Private Function CatLooksOwned(ByVal ws As Object) As Boolean
    Dim r As Long
    On Error Resume Next
    CatLooksOwned = False
    If StrComp(CStr(ws.Cells(1, 1).Value), "附件目录", vbTextCompare) <> 0 Then Exit Function
    For r = 1 To ws.UsedRange.Rows.Count
        If StrComp(CStr(ws.Cells(r, 1).Value), "Tool", vbTextCompare) = 0 Then
            If InStr(1, CStr(ws.Cells(r, 2).Value), CATALOG_TOOL_VALUE, vbTextCompare) = 1 Then CatLooksOwned = True
            Exit Function
        End If
    Next r
End Function

Private Function CatNormSlash(ByVal s As String) As String
    CatNormSlash = Replace(s, "/", "\")
End Function

Private Function CatParentPath(ByVal p As String) As String
    Dim k As Long
    k = InStrRev(p, "\")
    If k > 1 Then CatParentPath = Left$(p, k - 1) Else CatParentPath = p
End Function

Private Function CatFullPath(ByVal addr As String, ByVal wbDir As String) As String
    CatFullPath = ""
    If Len(addr) = 0 Then Exit Function
    If InStr(addr, ":") > 0 Or Left$(addr, 2) = "\\" Then
        CatFullPath = addr
    Else
        If Len(wbDir) = 0 Then Exit Function
        CatFullPath = wbDir & "\" & addr
    End If
End Function

' full 是否在 parent 之内（带目录边界；统一大小写与分隔符后比较）
Private Function CatIsSubPathOf(ByVal full As String, ByVal parent As String) As Boolean
    Dim a As String, b As String
    CatIsSubPathOf = False
    If Len(full) = 0 Or Len(parent) = 0 Then Exit Function
    a = CatNormSlash(full)
    b = CatNormSlash(parent)
    If Right$(b, 1) <> "\" Then b = b & "\"
    If StrComp(Left$(a, Len(b)), b, vbTextCompare) = 0 Then CatIsSubPathOf = True
End Function

Private Function CatRelSub(ByVal full As String, ByVal attachDir As String) As String
    Dim a As String, b As String
    a = CatNormSlash(full)
    b = CatNormSlash(attachDir)
    If Right$(b, 1) <> "\" Then b = b & "\"
    If StrComp(Left$(a, Len(b)), b, vbTextCompare) = 0 Then CatRelSub = Mid$(a, Len(b) + 1)
End Function

' 单元格文字 → 文件名（去掉路径前缀；带扩展名才算文件名）
Private Function CatBaseName(ByVal s As String) As String
    Dim k As Long
    CatBaseName = ""
    s = Trim$(s)
    k = InStrRev(s, "\")
    If InStrRev(s, "/") > k Then k = InStrRev(s, "/")
    If k > 0 Then s = Mid$(s, k + 1)
    If InStr(s, ".") = 0 Then Exit Function
    CatBaseName = s
End Function
