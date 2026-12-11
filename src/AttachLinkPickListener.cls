VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AttachLinkPickListener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' AttachLink「拾取单元格」监听器 —— 2.0 第四轮（2026-12-04）新增的类模块
' 用途：拾取进行中，用户在源工作簿里点任何格子（含换工作表），立刻把该格子记为拾取结果并刷新功能区。
' 为什么单独做成类模块、而不是写进 ThisWorkbook：
'   实测（见 docs\AttachLink-Ribbon设计.md 5.2）：只要有「应用程序级事件处理过程」被执行，
'   Excel 就会在它返回后把宿主的 DisplayAlerts / ScreenUpdating 复位成 True，和处理过程里写什么无关。
'   常驻的监听会让自动化宿主（隐藏实例、看门狗）在每个选中变化后丢掉自己设置的这两项。
'   所以监听只在「拾取进行中」存在：AttachLinkCellRef_StartPick 里 New 出本类的实例并绑定
'   Application，AttachLinkCellRef_Cancel 里释放。不拾取时不绑定，事件分发根本不发生。
' 纪律：事件过程的形参类型必须与事件定义完全一致（Sh As Object、Target As Range），否则编译不过
'       （「过程声明与事件描述不匹配」）；过程体只有一句转调并带 On Error 兜底，绝不在这里做业务判断。
Option Explicit

Public WithEvents app As Application

'用户在任意工作簿里改了选区。只在拾取进行中由 AttachLinkCellRef_OnSheetSelection 处理；
'底稿自己的选区、打开/激活工作簿带出的选中、非普通工作表，都在那边判掉。
Private Sub app_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    AttachLinkCellRef_OnSheetSelection Sh, Target
End Sub

'用户换到了另一张工作表（点标签）。只换表、选区没变时 SelectionChange 不一定触发，所以换表也认一次：
'把新表的活动单元格显示为拾取结果。打开 / 激活工作簿带出的工作表激活，在 AttachLinkCellRef_OnSheetActivate 里判掉。
Private Sub app_SheetActivate(ByVal Sh As Object)
    On Error Resume Next
    AttachLinkCellRef_OnSheetActivate Sh
End Sub
