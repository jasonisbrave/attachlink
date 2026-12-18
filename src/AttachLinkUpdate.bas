Attribute VB_Name = "AttachLinkUpdate"
' AttachLink「关于」组（功能区最右一块）—— 2026-12-08 新增（2.0，第八轮）；2026-12-15 改名「关于」并调整入口
' 两个按钮都不占用 Excel：
'   · 检查更新：本机有安装器副本（%LOCALAPPDATA%\Programs\AttachLink\AttachLinkSetup.exe）时，异步启动它并带上
'     /ribbon-check-update 参数——安装器窗口打开后自己联网检查并显示结果（清单与安装包优先直连 GitCode，
'     失败后兜底 GitHub）；没有副本时改为打开发布页（GitHub）。
'   · 使用帮助：弹出随安装部署的离线帮助手册（在 Excel 内用 UserForm 显示，不启动浏览器、不联网；
'     管理员身份运行的 Excel 也能用）。
'   · Excel 以管理员（提权）身份运行时（鼎信诺拉起的 Excel 就是）：检查更新不直接开浏览器（它也会以管理员权限打开、
'     没有任何提示），改为对话框给出发布页地址；要不要把地址放进剪贴板（会替换原来的内容）先问用户，
'     点「否」不碰剪贴板（2026-12-09 oracle O-01 / G2-R3，与 1.7 同一取舍；IsUserAnAdmin 查不出来时
'     按「非提权」处理，不拦住正常路径）。
' 纪律（同 AttachLinkRibbon）：
'   1) 绝不同步联网、不等待安装器：VBA 里没有不卡界面的同步 HTTP，取清单最坏要 30 秒（内置地址都失败、
'      再试一次 GitHub API 兜底时约 50 秒）；
'   2) 打开网页不走 Excel 的超链接机制（FollowHyperlink 会触发工作簿事件、改动 Excel 自己的状态），交给系统的默认浏览器；
'   3) 全程晚绑定 + On Error 兜底；不读任何工作簿（没有工作簿时这两个按钮也可用）。
' 状态栏提示：为了不在 Excel 状态栏留下常驻文字，提示显示 STATUS_SECONDS 秒后由 OnTime 定时清除。清除过程只做一件事——
'   状态栏还是本模块写的那一句时，才把它交还 Excel。定时只存活几秒；AttachLinkUpdate_Shutdown 随时可取消（回归脚本收尾时调用）。
Option Explicit

' 发布页（GitHub；清单与安装包优先直连 GitCode、失败后兜底 GitHub，验签、比版本都在安装器里做，功能区这一侧只负责把安装器或发布页打开）
Public Const ATTACHLINK_UPDATE_RELEASES_URL As String = "https://github.com/jasonisbrave/attachlink/releases"
' 随安装部署的离线帮助手册文件名（与 xlam 同目录；用户级在 %APPDATA%\Microsoft\AddIns，机器级在
' C:\Program Files\AttachLink）。内容含 AttachLink 与 Re-Filing 全部功能说明，不联网也能打开。
Public Const ATTACHLINK_HELP_FILE_NAME As String = "AttachLinkHelp.html"
Private Const PROGRAM_FILES_DIR As String = "\AttachLink"

' 与 packaging\setup_actions.py 的约定：安装成功后安装器把自己复制到这里；卸载时删除
Private Const INSTALLER_DIR As String = "\Programs\AttachLink"
Private Const INSTALLER_NAME As String = "AttachLinkSetup.exe"
Private Const CHECK_ARG As String = "/ribbon-check-update"
' 状态栏提示显示多少秒（0 = 不显示状态栏提示，也就不用 OnTime）
Private Const STATUS_SECONDS As Long = 8
Private Const TITLE As String = "AttachLink"
' AttachLinkUpdate_DecidePlan 的三种结果
Public Const ATTACHLINK_UPDATE_PLAN_INSTALLER As String = "installer"
Public Const ATTACHLINK_UPDATE_PLAN_WEB As String = "web"
Public Const ATTACHLINK_UPDATE_PLAN_NOTICE As String = "notice"

' ---- 提权判断与剪贴板（2026-12-09 oracle O-01）：Excel 以管理员身份运行时不直接开浏览器 ----
' 与 1.7.1 同一做法：IsUserAnAdmin 在 shell32（Vista 起公开导出）；剪贴板用 OpenClipboard / SetClipboardData 一小段。
' 注意：VBA 里的函数名（AttachLinkUpdate_IsUserAnAdmin）与导出名不同，必须写 Alias——不写时 VBA 按函数名去找导出、
' 找不到（错误 453），而调用处有 On Error Resume Next，会把错误吞成「没提权」（1.7.1 真机回归发现）。
#If Win64 Then
Private Declare PtrSafe Function AttachLinkUpdate_IsUserAnAdmin Lib "shell32" Alias "IsUserAnAdmin" () As Long
Private Declare PtrSafe Function AttachLinkUpdate_ClipOpen Lib "user32" Alias "OpenClipboard" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function AttachLinkUpdate_ClipEmpty Lib "user32" Alias "EmptyClipboard" () As Long
Private Declare PtrSafe Function AttachLinkUpdate_ClipSet Lib "user32" Alias "SetClipboardData" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function AttachLinkUpdate_ClipClose Lib "user32" Alias "CloseClipboard" () As Long
Private Declare PtrSafe Function AttachLinkUpdate_GAlloc Lib "kernel32" Alias "GlobalAlloc" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function AttachLinkUpdate_GLock Lib "kernel32" Alias "GlobalLock" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function AttachLinkUpdate_GUnlock Lib "kernel32" Alias "GlobalUnlock" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function AttachLinkUpdate_GFree Lib "kernel32" Alias "GlobalFree" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function AttachLinkUpdate_LCopyW Lib "kernel32" Alias "lstrcpyW" (ByVal dest As LongPtr, ByVal src As LongPtr) As LongPtr
#Else
Private Declare Function AttachLinkUpdate_IsUserAnAdmin Lib "shell32" Alias "IsUserAnAdmin" () As Long
Private Declare Function AttachLinkUpdate_ClipOpen Lib "user32" Alias "OpenClipboard" (ByVal hWnd As Long) As Long
Private Declare Function AttachLinkUpdate_ClipEmpty Lib "user32" Alias "EmptyClipboard" () As Long
Private Declare Function AttachLinkUpdate_ClipSet Lib "user32" Alias "SetClipboardData" (ByVal uFormat As Long, ByVal hMem As Long) As Long
Private Declare Function AttachLinkUpdate_ClipClose Lib "user32" Alias "CloseClipboard" () As Long
Private Declare Function AttachLinkUpdate_GAlloc Lib "kernel32" Alias "GlobalAlloc" (ByVal uFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function AttachLinkUpdate_GLock Lib "kernel32" Alias "GlobalLock" (ByVal hMem As Long) As Long
Private Declare Function AttachLinkUpdate_GUnlock Lib "kernel32" Alias "GlobalUnlock" (ByVal hMem As Long) As Long
Private Declare Function AttachLinkUpdate_GFree Lib "kernel32" Alias "GlobalFree" (ByVal hMem As Long) As Long
Private Declare Function AttachLinkUpdate_LCopyW Lib "kernel32" Alias "lstrcpyW" (ByVal dest As Long, ByVal src As Long) As Long
#End If

Private statusText As String      ' 当前写在状态栏上的那一句（空 = 没有）
Private statusAt As Date          ' 清除它的时间（0 = 没有定时）

' 测试钩子（提权提示「先问再写剪贴板」，2026-12-09 oracle G2-R3）：代答 + 计数。
' 非 0 的代答值同时关掉提问框与结果框、也不真的写剪贴板——隐藏实例里既不能落对话框到桌面，
' 也不能动用户正在用的剪贴板
Private testWebNoticeAnswer As Long      ' 非 0 = 代答（直接当用户答案）；0 = 正常弹提问框
Private testWebNoticeClipWrites As Long  ' 打算写剪贴板的次数（代答模式下只记数，不真写）

'安装器副本所在目录（不保证存在）
Public Function AttachLinkUpdate_BaseDir() As String
    On Error Resume Next
    AttachLinkUpdate_BaseDir = Environ$("LOCALAPPDATA") & INSTALLER_DIR
End Function

'安装器副本的完整路径（不保证存在）
Public Function AttachLinkUpdate_InstallerPath() As String
    On Error Resume Next
    AttachLinkUpdate_InstallerPath = AttachLinkUpdate_BaseDir() & "\" & INSTALLER_NAME
End Function

'本机有没有安装器副本
Public Function AttachLinkUpdate_HasInstaller() As Boolean
    On Error Resume Next
    AttachLinkUpdate_HasInstaller = FileExists(AttachLinkUpdate_InstallerPath())
End Function

' 判定「副本在不在 × 是否提权」→ 走哪条路（纯函数，不产生任何副作用；测试在隐藏实例里直接调它覆盖四格）
'   installer = 启动安装器副本；notice = 提权且没有副本，弹对话框给地址（不开浏览器）；web = 打开发布页
Public Function AttachLinkUpdate_DecidePlan(ByVal hasInstaller As Boolean, ByVal elevated As Boolean) As String
    If hasInstaller Then
        AttachLinkUpdate_DecidePlan = ATTACHLINK_UPDATE_PLAN_INSTALLER
    ElseIf elevated Then
        AttachLinkUpdate_DecidePlan = ATTACHLINK_UPDATE_PLAN_NOTICE
    Else
        AttachLinkUpdate_DecidePlan = ATTACHLINK_UPDATE_PLAN_WEB
    End If
End Function

'「检查更新」按钮会走哪条路（按本机实际情况）
Public Function AttachLinkUpdate_Plan() As String
    On Error Resume Next
    AttachLinkUpdate_Plan = ATTACHLINK_UPDATE_PLAN_WEB
    AttachLinkUpdate_Plan = AttachLinkUpdate_DecidePlan(AttachLinkUpdate_HasInstaller(), AttachLinkUpdate_IsExcelElevated())
End Function

'「检查更新」：不等任何结果，点完立刻返回，Excel 可以继续用
Public Sub AttachLinkUpdate_CheckUpdate()
    Dim exe As String, plan As String
    On Error GoTo Fail
    plan = AttachLinkUpdate_Plan()
    Select Case plan
    Case ATTACHLINK_UPDATE_PLAN_INSTALLER
        exe = AttachLinkUpdate_InstallerPath()
        If RunDetached(Quote(exe) & " " & CHECK_ARG, 1) Then
            AttachLinkUpdate_Note "正在检查更新：结果稍后在安装器窗口里显示，期间可以继续使用 Excel"
        Else
            MsgBox "安装器副本没能启动，无法在这里检查更新。" & vbCrLf & vbCrLf & _
                   "可以到发布页查看新版本：" & vbCrLf & ATTACHLINK_UPDATE_RELEASES_URL, vbExclamation, TITLE
        End If
    Case ATTACHLINK_UPDATE_PLAN_NOTICE
        ' 2026-12-09 oracle O-01：Excel 以管理员（提权）身份运行且没有安装器副本时，不直接开浏览器——
        ' 浏览器也会以管理员权限打开、没有任何提示。改为对话框给出发布页地址（问过用户才把地址放进剪贴板）
        AttachLinkUpdate_ElevatedWebNotice ATTACHLINK_UPDATE_RELEASES_URL
        AttachLinkUpdate_Note "Excel 正以管理员身份运行，没有直接打开发布页；发布页地址见弹出的提示"
    Case Else
        If AttachLinkUpdate_OpenUrl(ATTACHLINK_UPDATE_RELEASES_URL) Then
            AttachLinkUpdate_Note "本机没有安装器副本，已打开发布页，请在那里查看新版本"
        Else
            MsgBox "本机没有安装器副本，发布页也没能打开。请手动访问：" & vbCrLf & ATTACHLINK_UPDATE_RELEASES_URL, vbExclamation, TITLE
        End If
    End Select
    Exit Sub
Fail:
    MsgBox "检查更新时出错：" & Err.Description & vbCrLf & vbCrLf & _
           "可以到发布页查看新版本：" & vbCrLf & ATTACHLINK_UPDATE_RELEASES_URL, vbExclamation, TITLE
End Sub

' 离线帮助手册的完整路径（找不到返回空串）：优先找加载项同目录，其次用户级库目录、机器级部署目录。
' 用 FileExists 实测文件存在，避免把不存在的候选交给启动器。
Public Function AttachLinkUpdate_HelpPath() As String
    Dim wbDir As String, p As String, i As Long
    Dim cands(0 To 4) As String
    On Error Resume Next
    AttachLinkUpdate_HelpPath = ""
    wbDir = ""
    wbDir = ThisWorkbook.Path
    If Len(wbDir) > 0 Then cands(0) = wbDir & "\" & ATTACHLINK_HELP_FILE_NAME
    cands(1) = Environ$("APPDATA") & "\Microsoft\AddIns\" & ATTACHLINK_HELP_FILE_NAME
    cands(2) = Environ$("ProgramW6432") & PROGRAM_FILES_DIR & "\" & ATTACHLINK_HELP_FILE_NAME
    cands(3) = Environ$("ProgramFiles") & PROGRAM_FILES_DIR & "\" & ATTACHLINK_HELP_FILE_NAME
    cands(4) = "C:\Program Files" & PROGRAM_FILES_DIR & "\" & ATTACHLINK_HELP_FILE_NAME
    For i = 0 To 4
        p = cands(i)
        If Len(p) > 1 And Left$(p, 1) <> "\" Then
            If FileExists(p) Then
                AttachLinkUpdate_HelpPath = p
                Exit Function
            End If
        End If
    Next i
End Function

'「使用帮助」：弹出随安装部署的离线帮助手册（在 Excel 内用 UserForm 显示，不启动浏览器、不联网；
' 管理员身份运行的 Excel 也能正常打开）。
Public Sub AttachLinkUpdate_OpenHelp()
    On Error GoTo Fail
    AttachLinkHelp_Show
    Exit Sub
Fail:
    MsgBox "打开帮助手册时出错：" & Err.Description & vbCrLf & vbCrLf & _
           "请重新运行安装器的「一键安装」。", vbExclamation, TITLE
End Sub

'用系统默认浏览器打开网址（异步，立即返回；成功启动返回 True）
'窗口样式：rundll32 这一步用 1（正常显示）。rundll32 自己没有窗口，不会闪；但它转手启动的浏览器可能沿用
'这一步的显示方式——浏览器还没开着的时候若用 0（隐藏）启动，窗口可能不显示，而 rundll32 照样返回 0，
'退路永远不触发。cmd start 退路自己会闪黑框，保持 0（它只在 rundll32 没能启动时才走）。
Public Function AttachLinkUpdate_OpenUrl(ByVal url As String) As Boolean
    On Error Resume Next
    AttachLinkUpdate_OpenUrl = False
    AttachLinkUpdate_OpenUrl = RunDetached("rundll32.exe url.dll,FileProtocolHandler " & Quote(url), 1)
    If Not AttachLinkUpdate_OpenUrl Then
        AttachLinkUpdate_OpenUrl = RunDetached("cmd.exe /c start """" " & Quote(url), 0)
    End If
End Function

' Excel 提权运行且没有安装器副本：不开浏览器（也会以管理员权限打开）。先把地址显示出来，
' 问是否把它放进剪贴板——用户剪贴板里可能刚复制了东西，替换必须先经同意（2026-12-09 oracle G2-R3，
' 与 1.7 同一做法）。点「否」到此为止、不碰剪贴板；点「是」才写，并只报写入结果。
' 提问与真实写入在同一个过程里，测试接缝只短路「弹框 / 真实写剪贴板」这两处 I/O。
' 两个动作都各自容错：弹窗失败也不抛，剪贴板写不进去就如实说。
Private Sub AttachLinkUpdate_ElevatedWebNotice(ByVal url As String)
    Dim ans As Long
    On Error Resume Next
    If testWebNoticeAnswer = 0 Then
        ans = MsgBox("当前 Excel 以管理员身份运行，浏览器也会以管理员权限打开，这里没有直接打开发布页。" & vbCrLf & vbCrLf & _
                     "发布页地址：" & vbCrLf & url & vbCrLf & vbCrLf & _
                     "要把这个地址放进剪贴板吗？继续后会用上面的地址替换剪贴板里原来的内容。", _
                     vbYesNo + vbQuestion, TITLE)
    Else
        ans = testWebNoticeAnswer
    End If
    If ans <> vbYes Then Exit Sub
    If testWebNoticeAnswer = 0 Then
        ' 剪贴板可能被别的程序占着（用户刚在单元格里复制过）：写不进去时如实说，别一律写「已放进剪贴板」
        If AttachLinkUpdate_CopyToClipboard(url) Then
            testWebNoticeClipWrites = testWebNoticeClipWrites + 1
            MsgBox "发布页地址已放进剪贴板。" & vbCrLf & vbCrLf & _
                   "建议在普通桌面打开浏览器，粘贴地址访问发布页，查看和下载新版本。", vbInformation, TITLE
        Else
            MsgBox "剪贴板正被别的程序占用，没能放进去，请手动复制上面的地址。" & vbCrLf & vbCrLf & _
                   "建议在普通桌面打开浏览器，粘贴地址访问发布页，查看和下载新版本。", vbInformation, TITLE
        End If
    Else
        ' 代答模式：只记一笔「本来要写」，不真写剪贴板、不弹结果框
        testWebNoticeClipWrites = testWebNoticeClipWrites + 1
    End If
End Sub

' 当前 Excel 是否以管理员（提权）身份运行（True = 提权）。IsUserAnAdmin 查不出来（罕见）按
' 「非提权」处理——宁可照旧开浏览器，也不要在没把握时拦住正常路径
Public Function AttachLinkUpdate_IsExcelElevated() As Boolean
    On Error Resume Next
    AttachLinkUpdate_IsExcelElevated = False
    AttachLinkUpdate_IsExcelElevated = (AttachLinkUpdate_IsUserAnAdmin() <> 0)
End Function

' 把一段文本放进剪贴板（CF_UNICODETEXT）。成功返回 True；打不开剪贴板 / 分配内存失败返回 False
Public Function AttachLinkUpdate_CopyToClipboard(ByVal s As String) As Boolean
    On Error Resume Next
    AttachLinkUpdate_CopyToClipboard = False
    If AttachLinkUpdate_ClipOpen(0&) = 0 Then Exit Function
    AttachLinkUpdate_ClipEmpty
#If Win64 Then
    Dim hMem As LongPtr, pMem As LongPtr
#Else
    Dim hMem As Long, pMem As Long
#End If
    hMem = AttachLinkUpdate_GAlloc(2, LenB(s) + 2)   ' GMEM_MOVEABLE；文本 + 结束符，长度按字节
    If hMem = 0 Then AttachLinkUpdate_ClipClose: Exit Function
    pMem = AttachLinkUpdate_GLock(hMem)
    If pMem <> 0 Then
        AttachLinkUpdate_LCopyW pMem, StrPtr(s)
        AttachLinkUpdate_GUnlock hMem
        If AttachLinkUpdate_ClipSet(13, hMem) <> 0 Then
            ' 成功：内存所有权已移交剪贴板，不能再 GlobalFree
            AttachLinkUpdate_CopyToClipboard = True
        Else
            AttachLinkUpdate_GFree hMem
        End If
    Else
        AttachLinkUpdate_GFree hMem
    End If
    AttachLinkUpdate_ClipClose
End Function

'在 Excel 状态栏给一句提示，STATUS_SECONDS 秒后自动交还 Excel
Public Sub AttachLinkUpdate_Note(ByVal msg As String)
    On Error Resume Next
    AttachLinkUpdate_Shutdown              ' 上一次的提示还没到时间：先撤掉，不叠两句
    If STATUS_SECONDS <= 0 Then Exit Sub
    Application.StatusBar = msg
    If Err.Number <> 0 Then Exit Sub
    statusText = msg
    statusAt = Now + TimeSerial(0, 0, STATUS_SECONDS)
    Err.Clear
    Application.OnTime statusAt, "AttachLinkUpdate_ClearStatus"
    If Err.Number <> 0 Then
        statusAt = 0              ' 没定上就不要记着（否则收尾时会去撤一个不存在的定时）
        AttachLinkUpdate_Shutdown
    End If
End Sub

'OnTime 到点调用：只清除本模块写的那一句
Public Sub AttachLinkUpdate_ClearStatus()
    On Error Resume Next
    statusAt = 0
    ReleaseStatus
End Sub

'收尾：取消还没到点的清除定时，并交还状态栏
'取消失败时保留 statusAt（下次 Shutdown / Note 再试一次），不把「没撤掉」当成「已撤掉」
Public Sub AttachLinkUpdate_Shutdown()
    Dim at As Date
    On Error Resume Next
    If statusAt > 0 Then
        at = statusAt
        Err.Clear
        Application.OnTime at, "AttachLinkUpdate_ClearStatus", , False
        If Err.Number = 0 Then statusAt = 0
    End If
    ReleaseStatus
End Sub

'还有没有没到点的清除定时（测试用：加载项卸载前必须为 False）
Public Function AttachLinkUpdate_HasPendingTimer() As Boolean
    AttachLinkUpdate_HasPendingTimer = (statusAt > 0)
End Function

'自检（隐藏实例里也能跑；不启动任何进程）
Public Function AttachLinkUpdate_SelfTest() As Boolean
    Dim plan As String
    On Error Resume Next
    AttachLinkUpdate_SelfTest = False
    plan = AttachLinkUpdate_Plan()
    AttachLinkUpdate_SelfTest = (Len(ATTACHLINK_UPDATE_RELEASES_URL) > 0) _
        And (Len(ATTACHLINK_HELP_FILE_NAME) > 0) _
        And (InStr(1, AttachLinkUpdate_InstallerPath(), "\" & INSTALLER_NAME, vbTextCompare) > 0) _
        And ((plan = ATTACHLINK_UPDATE_PLAN_INSTALLER) Or (plan = ATTACHLINK_UPDATE_PLAN_WEB) Or (plan = ATTACHLINK_UPDATE_PLAN_NOTICE)) _
        And ((plan = ATTACHLINK_UPDATE_PLAN_INSTALLER) = AttachLinkUpdate_HasInstaller()) _
        And (AttachLinkUpdate_DecidePlan(True, True) = ATTACHLINK_UPDATE_PLAN_INSTALLER) _
        And (AttachLinkUpdate_DecidePlan(True, False) = ATTACHLINK_UPDATE_PLAN_INSTALLER) _
        And (AttachLinkUpdate_DecidePlan(False, True) = ATTACHLINK_UPDATE_PLAN_NOTICE) _
        And (AttachLinkUpdate_DecidePlan(False, False) = ATTACHLINK_UPDATE_PLAN_WEB) _
        And (plan = AttachLinkUpdate_DecidePlan(AttachLinkUpdate_HasInstaller(), AttachLinkUpdate_IsExcelElevated()))
End Function

' ---- 测试钩子（提权提示「先问再写剪贴板」，2026-12-09 oracle G2-R3）----
' 按给定答案走一遍 AttachLinkUpdate_ElevatedWebNotice，返回这一次「打算写剪贴板」的次数（0 / 1）。
' 只短路提问框与真实写剪贴板两处 I/O：不动用户剪贴板，也不落对话框到桌面。
' 生产路径永远走 testWebNoticeAnswer = 0，即真弹框、真写。
Public Function AttachLinkUpdate_TestWebNotice(ByVal ans As Long, ByVal url As String) As Long
    Dim before As Long
    On Error Resume Next
    AttachLinkUpdate_TestWebNotice = 0
    If ans = 0 Then Exit Function    ' 0 是「恢复真弹框」的哨兵值，不能拿来当答案
    before = testWebNoticeClipWrites
    testWebNoticeAnswer = ans
    AttachLinkUpdate_ElevatedWebNotice url
    testWebNoticeAnswer = 0
    AttachLinkUpdate_TestWebNotice = testWebNoticeClipWrites - before
End Function

' 读累计的「打算写剪贴板」次数（含生产路径真写成功的次数）
Public Function AttachLinkUpdate_TestWebNoticeClipWrites() As Long
    AttachLinkUpdate_TestWebNoticeClipWrites = testWebNoticeClipWrites
End Function

' 清零计数器（用例开始前调）
Public Sub AttachLinkUpdate_TestResetWebNoticeClipWrites()
    testWebNoticeClipWrites = 0
End Sub

'启动一个进程后立即返回（不等待）。style = 窗口样式（0 隐藏，1 正常）。启动成功返回 True。
Private Function RunDetached(ByVal cmd As String, ByVal style As Long) As Boolean
    Dim sh As Object, rc As Long
    On Error Resume Next
    RunDetached = False
    rc = -1
    Set sh = CreateObject("WScript.Shell")
    rc = sh.Run(cmd, style, False)
    RunDetached = (Err.Number = 0) And (rc = 0)
End Function

Private Sub ReleaseStatus()
    On Error Resume Next
    If Len(statusText) > 0 Then
        If Application.StatusBar = statusText Then Application.StatusBar = False
    End If
    statusText = ""
End Sub

Private Function FileExists(ByVal path As String) As Boolean
    Dim fso As Object
    On Error Resume Next
    FileExists = False
    If Len(path) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(path)
End Function

Private Function Quote(ByVal s As String) As String
    Quote = """" & s & """"
End Function
