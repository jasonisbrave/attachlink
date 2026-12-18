Option Explicit

Private Sub UserForm_Initialize()
    Dim i As Long, n As Long
    Dim lst As Object, txt As Object, lbl As Object
    Me.Width = 900
    Me.Height = 580
    Set lst = Me.Controls("lstTopics")
    ' 主题列表字号比正文略大，行距不至于过密（构建时的设计器属性在部分 Office 版本上不生效，这里再设一次）
    On Error Resume Next
    lst.Font.Name = "Microsoft YaHei"
    lst.Font.Size = 11
    On Error GoTo 0
    Set txt = Me.Controls("txtBody")
    Set lbl = Me.Controls("lblStatus")
    lst.Clear
    n = AttachLinkHelp_Count()
    For i = 0 To n - 1
        lst.AddItem AttachLinkHelp_Title(i)
    Next i
    If n > 0 Then
        lst.ListIndex = 0
    Else
        txt.Text = "没有找到帮助内容。"
        lbl.Caption = ""
    End If
End Sub

Private Sub lstTopics_Change()
    Dim idx As Long, n As Long
    Dim txt As Object, lbl As Object, prevBtn As Object, nextBtn As Object
    idx = Me.Controls("lstTopics").ListIndex
    If idx < 0 Then Exit Sub
    n = AttachLinkHelp_Count()
    Set txt = Me.Controls("txtBody")
    Set lbl = Me.Controls("lblStatus")
    Set prevBtn = Me.Controls("btnPrev")
    Set nextBtn = Me.Controls("btnNext")
    txt.Text = AttachLinkHelp_Text(idx)
    txt.SelStart = 0
    lbl.Caption = "第 " & CStr(idx + 1) & " / " & CStr(n) & " 个主题"
    prevBtn.Enabled = (idx > 0)
    nextBtn.Enabled = (idx < n - 1)
End Sub

Private Sub btnPrev_Click()
    Dim lst As Object
    Set lst = Me.Controls("lstTopics")
    If lst.ListIndex > 0 Then lst.ListIndex = lst.ListIndex - 1
End Sub

Private Sub btnNext_Click()
    Dim lst As Object
    Set lst = Me.Controls("lstTopics")
    If lst.ListIndex < lst.ListCount - 1 Then lst.ListIndex = lst.ListIndex + 1
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
