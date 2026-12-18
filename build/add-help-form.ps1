# 在构建 xlam 时创建帮助弹框窗体 frmAttachLinkHelp（VBE 设计器自动化）
# 布局与控件属性在脚本里定义，事件代码来自 src\AttachLinkHelpForm.vba。
function Add-AttachLinkHelpForm {
    param(
        [Parameter(Mandatory = $true)]$VBProject,
        [Parameter(Mandatory = $true)][string]$Root
    )
    $codePath = Join-Path $Root 'src\AttachLinkHelpForm.vba'
    if (-not (Test-Path -LiteralPath $codePath)) { throw "找不到帮助窗体代码：$codePath" }
    $comp = $VBProject.VBComponents.Add(3)   # vbext_ct_MSForm
    $comp.Name = 'frmAttachLinkHelp'
    $comp.Properties.Item('Caption').Value = 'AttachLink 2.0 帮助手册'
    $comp.Properties.Item('Width').Value = 900
    $comp.Properties.Item('Height').Value = 580
    try { $comp.Properties.Item('StartUpPosition').Value = 2 } catch { }
    if ([double]$comp.Properties.Item('Width').Value -lt 800 -or [double]$comp.Properties.Item('Height').Value -lt 500) {
        throw "帮助窗体尺寸未生效：$($comp.Properties.Item('Width').Value)x$($comp.Properties.Item('Height').Value)"
    }
    $designer = $comp.Designer
    $controls = $designer.Controls
    $fontName = 'Microsoft YaHei'
    $uiFont = 10
    $listFont = 11      # 主题列表字号略大，行距不至于过密（标题一多也不挤在一起）

    $lblHead = $controls.Add('Forms.Label.1', 'lblHead', $true)
    $lblHead.Caption = '主题'
    $lblHead.Left = 12; $lblHead.Top = 12; $lblHead.Width = 240; $lblHead.Height = 18
    try { $lblHead.Font.Name = $fontName; $lblHead.Font.Size = $uiFont } catch { }

    $lst = $controls.Add('Forms.ListBox.1', 'lstTopics', $true)
    $lst.Left = 12; $lst.Top = 36; $lst.Width = 240; $lst.Height = 458
    try { $lst.Font.Name = $fontName; $lst.Font.Size = $listFont } catch { }
    try { $lst.IntegralHeight = $false } catch { }

    $txt = $controls.Add('Forms.TextBox.1', 'txtBody', $true)
    $txt.Left = 264; $txt.Top = 36; $txt.Width = 612; $txt.Height = 458
    $txt.MultiLine = $true
    $txt.ScrollBars = 2
    $txt.WordWrap = $true
    $txt.Locked = $true
    try { $txt.Font.Name = $fontName; $txt.Font.Size = $uiFont } catch { }

    $btnPrev = $controls.Add('Forms.CommandButton.1', 'btnPrev', $true)
    $btnPrev.Caption = '上一主题'
    $btnPrev.Left = 264; $btnPrev.Top = 502; $btnPrev.Width = 78; $btnPrev.Height = 26
    try { $btnPrev.Font.Name = $fontName; $btnPrev.Font.Size = 9 } catch { }

    $btnNext = $controls.Add('Forms.CommandButton.1', 'btnNext', $true)
    $btnNext.Caption = '下一主题'
    $btnNext.Left = 350; $btnNext.Top = 502; $btnNext.Width = 78; $btnNext.Height = 26
    try { $btnNext.Font.Name = $fontName; $btnNext.Font.Size = 9 } catch { }

    $lblStatus = $controls.Add('Forms.Label.1', 'lblStatus', $true)
    $lblStatus.Caption = ''
    $lblStatus.Left = 440; $lblStatus.Top = 508; $lblStatus.Width = 340; $lblStatus.Height = 18
    try { $lblStatus.Font.Name = $fontName; $lblStatus.Font.Size = 9 } catch { }

    $btnClose = $controls.Add('Forms.CommandButton.1', 'btnClose', $true)
    $btnClose.Caption = '关闭'
    $btnClose.Left = 796; $btnClose.Top = 502; $btnClose.Width = 78; $btnClose.Height = 26
    try { $btnClose.Font.Name = $fontName; $btnClose.Font.Size = 9 } catch { }
    try { $btnClose.Cancel = $true } catch { }

    $code = [IO.File]::ReadAllText($codePath, [Text.Encoding]::UTF8)
    $comp.CodeModule.AddFromString($code)
    return $comp
}
