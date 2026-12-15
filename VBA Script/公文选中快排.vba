'====================================================================
'                            使用说明:
'制作 VBA 文件时, 请只保留一个Sub 用于执行,  其他过程请用 Function 关键字。
'VBA 文件请使用ANSI(简体中文GB2312)编码保存, 微软的VBA解释器不支持UTF-8这类编码。
'分享 VBA 文件时，请尊重作者版权，注明来源以示感谢。
'====================================================================
'
' 【选中快排】—— P2 增强脚本
' 用途：先选中若干段落，再运行本脚本，只对选中段落套用国标格式
' 依据：GB/T 9704-2012《党政机关公文格式》
' 识别规则：按段落开头的编号模式判定角色（不依赖字体颜色标记）
' 用法：未选中内容时给出提示并退出，不会误改全文
' 改造：jxyang2025/gw（fork 自 xkonglong/gw，遵循 MIT 协议）
' 注意：本脚本与"公文自动排版2026_国标配置版.vba"的配置区参数保持一致
'====================================================================
Option Explicit

' ---- 国标配置区（与国标配置版保持一致，改动时请两处同步）----
Private Const Q_TITLE_FONT As String = "方正小标宋简体"
Private Const Q_H1_FONT    As String = "黑体"
Private Const Q_H2_FONT    As String = "楷体_GB2312"
Private Const Q_BODY_FONT  As String = "仿宋_GB2312"
Private Const Q_SIZE_TITLE As Double = 22
Private Const Q_SIZE_BODY  As Double = 16
Private Const Q_LINE_BODY  As Double = 28

' 判断字符串 s 的每个字符是否都属于 pool（用于识别中文数字序号）
Function Q_AllIn(ByVal s As String, ByVal pool As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then
        Q_AllIn = False
        Exit Function
    End If
    For i = 1 To Len(s)
        If InStr(pool, Mid(s, i, 1)) = 0 Then
            Q_AllIn = False
            Exit Function
        End If
    Next i
    Q_AllIn = True
End Function

' 判定段落角色：title/h1/h2/h3/h4/attach/sign/body/empty
' 判断带序号的段落是否为“真标题”：短（<=30字）且序号后无句号/分号
' 实测依据：真标题如“一、主要工作”“（一）加强组织领导”均短且无句号；
' 而“一、按照《…》要求，持续开展…”“（二）群防群治格局尚未形成。辖区…”等
' 是带序号的正文条目（长 或 含句号），不能当标题套格式。
Function Q_IsHeadingText(ByVal s As String) As Boolean
    Q_IsHeadingText = False
    If Len(s) > 30 Then Exit Function
    If InStr(s, "。") > 0 Or InStr(s, "；") > 0 Or InStr(s, ";") > 0 Then Exit Function
    Q_IsHeadingText = True
End Function

Function Q_GetRole(ByVal p As Paragraph) As String
    Dim s As String, c As String
    Dim i As Long
    Dim cn As String
    cn = "一二三四五六七八九十百"
    s = Trim(Replace(p.Range.Text, vbCr, ""))

    If Len(s) = 0 Then
        Q_GetRole = "empty"
        Exit Function
    End If

    ' 一级标题：一、二、…… 十、（须短且无句号，否则按正文）
    i = InStr(s, "、")
    If i > 1 Then
        c = Left(s, i - 1)
        If Q_AllIn(c, cn) And Q_IsHeadingText(s) Then
            Q_GetRole = "h1"
            Exit Function
        End If
    End If

    ' 二级/四级标题：（一） / （1）（须短且无句号）
    If Left(s, 1) = "（" Or Left(s, 1) = "(" Then
        i = InStr(s, "）")
        If i = 0 Then i = InStr(s, ")")
        If i > 2 Then
            c = Mid(s, 2, i - 2)
            If Q_AllIn(c, cn) And Q_IsHeadingText(s) Then
                Q_GetRole = "h2"
                Exit Function
            ElseIf IsNumeric(c) And Q_IsHeadingText(s) Then
                Q_GetRole = "h4"
                Exit Function
            End If
        End If
    End If

    ' 三级标题：1. / 1． / 1、（须短且无句号）
    If IsNumeric(Left(s, 1)) Then
        c = Mid(s, 2, 1)
        If (c = "." Or c = "．" Or c = "、") And Q_IsHeadingText(s) Then
            Q_GetRole = "h3"
            Exit Function
        End If
    End If

    ' 附件说明
    If Left(s, 2) = "附件" Then
        Q_GetRole = "attach"
        Exit Function
    End If

    ' 落款日期
    If s Like "*年*月*日" And Len(s) <= 30 Then
        Q_GetRole = "sign"
        Exit Function
    End If

    ' 主标题：居中且较短、无编号
    If p.Alignment = wdAlignParagraphCenter And Len(s) <= 30 Then
        Q_GetRole = "title"
        Exit Function
    End If

    Q_GetRole = "body"
End Function

' 对单个段落套用格式
Function Q_Apply(ByVal p As Paragraph, ByVal fontName As String, ByVal sz As Double, ByVal bd As Boolean, ByVal align As Long, ByVal indent As Integer)
    With p.Range.Font
        .NameFarEast = fontName
        .Name = fontName
        .Size = sz
        .Bold = bd
        .Color = wdColorAutomatic
        .Kerning = 0
        .DisableCharacterSpaceGrid = True
    End With
    With p.Format
        .Alignment = align
        .CharacterUnitFirstLineIndent = indent
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = Q_LINE_BODY
        .SpaceBefore = 0
        .SpaceAfter = 0
        .AutoAdjustRightIndent = False
        .DisableLineHeightGrid = True
    End With
End Function

' 主过程：选中快排（唯一 Sub 入口）
Sub 公文选中快排()
    Dim p As Paragraph
    Dim role As String
    Dim cnt As Long
    Dim selStart As Long, selEnd As Long

    If Selection.Type = wdSelectionIP Then
        MsgBox "请先在文档中选中需要快排的段落，再运行本脚本。", vbInformation, "选中快排"
        Exit Sub
    End If

    selStart = Selection.Start
    selEnd = Selection.End
    Application.ScreenUpdating = False

    For Each p In Selection.Paragraphs
        role = Q_GetRole(p)
        Select Case role
            Case "title"
                Q_Apply p, Q_TITLE_FONT, Q_SIZE_TITLE, False, wdAlignParagraphCenter, 0
            Case "h1"
                Q_Apply p, Q_H1_FONT, Q_SIZE_BODY, False, wdAlignParagraphLeft, 0
            Case "h2"
                Q_Apply p, Q_H2_FONT, Q_SIZE_BODY, False, wdAlignParagraphLeft, 0
            Case "h3"
                Q_Apply p, Q_BODY_FONT, Q_SIZE_BODY, True, wdAlignParagraphLeft, 0
            Case "h4"
                Q_Apply p, Q_BODY_FONT, Q_SIZE_BODY, False, wdAlignParagraphLeft, 0
            Case "attach"
                Q_Apply p, Q_BODY_FONT, Q_SIZE_BODY, False, wdAlignParagraphLeft, 0
            Case "sign"
                Q_Apply p, Q_BODY_FONT, Q_SIZE_BODY, False, wdAlignParagraphRight, 0
            Case "body"
                Q_Apply p, Q_BODY_FONT, Q_SIZE_BODY, False, wdAlignParagraphJustify, 2
            Case "empty"
                ' 空段落不处理，保留
        End Select
        cnt = cnt + 1
    Next p

    If selEnd > selStart Then ActiveDocument.Range(selStart, selEnd).Font.Color = wdColorAutomatic
    Application.ScreenUpdating = True
    MsgBox "选中快排完成，共处理 " & cnt & " 个段落。", vbInformation, "选中快排"
End Sub
