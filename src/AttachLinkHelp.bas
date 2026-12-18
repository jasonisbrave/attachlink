Attribute VB_Name = "AttachLinkHelp"
' AttachLink 离线帮助手册 —— 弹框显示（2.0，2026-12-15）
' 直接读取随安装部署的 AttachLinkHelp.html，解析出各主题的标题与正文，在 Excel 内的
' UserForm（frmAttachLinkHelp）里以纯文本显示。不启动浏览器、不联网：管理员身份运行的
' Excel（如鼎信诺拉起的 Excel）也能正常打开，不再依赖以管理员权限启动浏览器。
' 依赖：AttachLinkUpdate_HelpPath（定位帮助文件）、ADODB.Stream（读取 UTF-8）。
Option Explicit

Private mTitles() As String
Private mBodies() As String
Private mCount As Long

' 已加载的主题数量
Public Function AttachLinkHelp_Count() As Long
    AttachLinkHelp_Count = mCount
End Function

' 第 index 个主题的标题（0 起）
Public Function AttachLinkHelp_Title(ByVal index As Long) As String
    On Error Resume Next
    If index >= 0 And index < mCount Then AttachLinkHelp_Title = mTitles(index)
End Function

' 第 index 个主题的纯文本正文（0 起）
Public Function AttachLinkHelp_Text(ByVal index As Long) As String
    On Error Resume Next
    If index >= 0 And index < mCount Then AttachLinkHelp_Text = mBodies(index)
End Function

' 读取 HTML 帮助文件并拆出全部 <section class="topic"> 主题；返回主题数（失败返回 0）
Public Function AttachLinkHelp_Load(ByVal helpPath As String) As Long
    Dim html As String, pos As Long, sStart As Long, tagEnd As Long, sEnd As Long
    Dim block As String, title As String, body As String
    On Error GoTo Fail
    mCount = 0
    ReDim mTitles(0 To 0)
    ReDim mBodies(0 To 0)
    html = ReadUtf8File(helpPath)
    If Len(html) = 0 Then Exit Function
    pos = 1
    Do
        sStart = InStr(pos, html, "<section class=""topic""", vbTextCompare)
        If sStart = 0 Then Exit Do
        tagEnd = InStr(sStart, html, ">")
        If tagEnd = 0 Then Exit Do
        sEnd = InStr(tagEnd, html, "</section>", vbTextCompare)
        If sEnd = 0 Then Exit Do
        block = Mid$(html, tagEnd + 1, sEnd - tagEnd - 1)
        title = ExtractTitle(block)
        body = PlainText(block)
        If Len(title) > 0 And Len(body) > 0 Then
            ReDim Preserve mTitles(0 To mCount)
            ReDim Preserve mBodies(0 To mCount)
            mTitles(mCount) = title
            mBodies(mCount) = body
            mCount = mCount + 1
        End If
        pos = sEnd + Len("</section>")
    Loop
    AttachLinkHelp_Load = mCount
    Exit Function
Fail:
    AttachLinkHelp_Load = 0
End Function

' 构建 / 回归自检：解析给定帮助文件，返回 "OK 主题数" 或 "ERR 原因"（不显示窗体）
Public Function AttachLinkHelp_ParseSelfTest(ByVal helpPath As String) As String
    Dim n As Long, t As String
    On Error GoTo Fail
    n = AttachLinkHelp_Load(helpPath)
    If n <= 0 Then
        AttachLinkHelp_ParseSelfTest = "ERR 0"
        Exit Function
    End If
    t = AttachLinkHelp_Title(0)
    If Len(t) = 0 Then
        AttachLinkHelp_ParseSelfTest = "ERR no-title"
        Exit Function
    End If
    AttachLinkHelp_ParseSelfTest = "OK " & CStr(n)
    Exit Function
Fail:
    AttachLinkHelp_ParseSelfTest = "ERR " & Err.Description
End Function

' 「使用帮助」入口：读取随安装部署的离线帮助手册，在弹框（UserForm）里显示
Public Sub AttachLinkHelp_Show()
    Dim path As String, n As Long
    On Error GoTo Fail
    path = AttachLinkUpdate_HelpPath()
    If Len(path) = 0 Then
        MsgBox "本机没有找到离线帮助手册（" & ATTACHLINK_HELP_FILE_NAME & "）。" & vbCrLf & vbCrLf & _
               "请重新运行安装器的「一键安装」补齐文件。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    n = AttachLinkHelp_Load(path)
    If n = 0 Then
        MsgBox "帮助手册内容读取失败：" & vbCrLf & path & vbCrLf & vbCrLf & _
               "请确认文件完整，或重新运行安装器的「一键安装」。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    frmAttachLinkHelp.Show
    Exit Sub
Fail:
    MsgBox "打开帮助手册时出错：" & Err.Description & vbCrLf & vbCrLf & _
           "请重新运行安装器的「一键安装」。", vbExclamation, "AttachLink"
End Sub

Private Function ReadUtf8File(ByVal path As String) As String
    Dim st As Object
    On Error GoTo Fail
    ReadUtf8File = ""
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2            ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    ReadUtf8File = st.ReadText
    st.Close
    Exit Function
Fail:
    ReadUtf8File = ""
End Function

Private Function ExtractTitle(ByVal block As String) As String
    Dim s As Long, e As Long
    On Error Resume Next
    ExtractTitle = ""
    s = InStr(1, block, "<h1", vbTextCompare)
    If s = 0 Then Exit Function
    s = InStr(s, block, ">")
    If s = 0 Then Exit Function
    e = InStr(s, block, "</h1>", vbTextCompare)
    If e = 0 Then Exit Function
    ExtractTitle = Trim$(PlainText(Mid$(block, s + 1, e - s - 1)))
End Function

' HTML 片段 → 适合 TextBox 阅读的纯文本：保留段落 / 列表 / 表格分隔，去掉全部标签
Private Function PlainText(ByVal h As String) As String
    Dim i As Long, n As Long, ch As String, out As String
    Dim j As Long, tag As String, tname As String, sp As Long, closeTag As Boolean
    Dim prev As String
    On Error GoTo Fail
    n = Len(h)
    i = 1
    Do While i <= n
        ch = Mid$(h, i, 1)
        If ch = "<" Then
            j = InStr(i + 1, h, ">")
            If j = 0 Then Exit Do
            tag = Trim$(Mid$(h, i + 1, j - i - 1))
            closeTag = False
            If Left$(tag, 1) = "/" Then
                closeTag = True
                tag = Mid$(tag, 2)
            End If
            sp = InStr(tag, " ")
            If sp > 0 Then tag = Left$(tag, sp - 1)
            sp = InStr(tag, "/")
            If sp > 0 Then tag = Left$(tag, sp - 1)
            tname = LCase$(tag)
            If tname = "br" Then
                out = out & vbCrLf
            ElseIf closeTag Then
                If tname = "td" Or tname = "th" Then
                    out = out & "  |  "
                ElseIf tname = "p" Or tname = "li" Or tname = "tr" Or tname = "h1" Or tname = "h2" Or tname = "h3" _
                    Or tname = "pre" Or tname = "table" Or tname = "ul" Or tname = "ol" Or tname = "div" Then
                    out = out & vbCrLf
                End If
            Else
                If tname = "li" Then out = out & "· "
            End If
            i = j + 1
        Else
            out = out & ch
            i = i + 1
        End If
    Loop
    out = Replace(out, "&nbsp;", " ")
    out = Replace(out, "&lt;", "<")
    out = Replace(out, "&gt;", ">")
    out = Replace(out, "&quot;", """")
    out = Replace(out, "&#39;", "'")
    out = Replace(out, "&amp;", "&")
    ' 换行统一成 CRLF；压缩连续空行
    out = Replace(out, vbCrLf, vbLf)
    out = Replace(out, vbCr, vbLf)
    out = Replace(out, vbLf, vbCrLf)
    ' 逐行去掉 HTML 缩进产生的首尾空白，并压缩连续空行
    Dim rawLines() As String, k As Long, tline As String, clean As String
    rawLines = Split(out, vbCrLf)
    For k = LBound(rawLines) To UBound(rawLines)
        tline = Trim$(rawLines(k))
        If Len(tline) > 0 Then
            clean = clean & tline & vbCrLf
        ElseIf Len(clean) > 0 And Right$(clean, 2) <> vbCrLf & vbCrLf Then
            clean = clean & vbCrLf
        End If
    Next k
    Do While Right$(clean, 2) = vbCrLf
        clean = Left$(clean, Len(clean) - 2)
    Loop
    PlainText = clean
    Exit Function
Fail:
    PlainText = ""
End Function
