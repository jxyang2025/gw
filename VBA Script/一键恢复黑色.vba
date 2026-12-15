'======================================================================
' 公文排版 - 字体颜色救急脚本
' 用途：排版脚本中途出错导致全文变蓝时，运行本脚本立即恢复为黑色。
' 说明：只做"恢复颜色"一件事，不改动字体、字号、行距、页边距等任何格式。
' 编码：请用 ANSI/GB2312 保存（本文件已按 GB18030 编码）。
'======================================================================
Option Explicit

'制作 VBA 文件时，请只保留一个 Sub 用于执行，其他过程请用 Function 关键字。
'Sub 过程名推荐用 用户ID_中文名称 的方式命名，避免代码冲突。

Sub 一键恢复黑色()
    On Error Resume Next          ' 忽略任何错误，保证脚本走完
    Application.ScreenUpdating = False

    ' 1) 恢复正文全部文字颜色为自动（黑色）
    ActiveDocument.Content.Font.Color = wdColorAutomatic

    ' 2) 恢复页眉页脚颜色（逐节、逐页眉页脚域处理）
    Dim sec As Section
    Dim hf As HeaderFooter
    For Each sec In ActiveDocument.Sections
        For Each hf In sec.Headers
            hf.Range.Font.Color = wdColorAutomatic
        Next hf
        For Each hf In sec.Footers
            hf.Range.Font.Color = wdColorAutomatic
        Next hf
    Next sec

    Application.ScreenUpdating = True
    MsgBox "已将全文（含页眉页脚）字体颜色恢复为黑色。", vbInformation, "颜色救急"
End Sub
