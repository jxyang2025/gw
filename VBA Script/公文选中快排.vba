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
' 调参入口：顶部「识别规则表」的 R_* 常量（与格式校验器同步修改）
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

' ===== 识别规则表（改这里即可调整判定，无需动下方代码）=====
' 说明：带序号段落要判为标题，必须同时满足「字数够短」且「不含排除标点」
Private Const R_HEAD_MAX_LEN  As Integer = 30      ' 带序号标题最大字数，超过按正文（真标题多为6-22字）
Private Const R_TITLE_MAX_LEN As Integer = 30      ' 居中主标题/落款日期的最大字数
Private Const R_END_MARKS     As String = "。；;"  ' 排除标点：标题序号后含这些标点即按正文
Private Const R_CN_POOL       As String = "一二三四五六七八九十百"  ' 中文数字序号字符池
Private Const R_H1_SEP        As String = "、"     ' 一级标题分隔符（一、/ 二、）
Private Const R_PAREN_L       As String = "（("    ' 二四级标题左括号（全角+半角）
Private Const R_PAREN_R_FULL  As String = "）"     ' 二四级标题右括号-全角
Private Const R_PAREN_R_HALF  As String = ")"      ' 二四级标题右括号-半角
Private Const R_H3_SEPS       As String = ".．、"  ' 三级标题分隔符（1./ 1．/ 1、）
Private Const R_ATTACH_KEY    As String = "附件"   ' 附件说明关键词（段落以此开头）
Private Const R_DATE_PATTERN  As String = "*年*月*日"  ' 落款日期模式，* 表示任意字符
' ===== 识别规则表结束 =====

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

' 判定段落文本是否含排除标点（判据取自识别规则表 R_END_MARKS）
Function Q_HasEndMark(ByVal s As String) As Boolean
    Dim k As Long
    Q_HasEndMark = False
    For k = 1 To Len(R_END_MARKS)
        If InStr(s, Mid(R_END_MARKS, k, 1)) > 0 Then
            Q_HasEndMark = True
            Exit Function
        End If
    Next k
End Function

' 判断带序号的段落是否为“真标题”——判据全部取自上方识别规则表
' 实测依据：真标题如“一、主要工作”“（一）加强组织领导”均短且无句号；
' 而“一、按照《…》要求，持续开展…”“（二）群防群治格局尚未形成。辖区…”等
' 是带序号的正文条目（长 或 含句号），不能当标题套格式。
Function Q_IsHeadingText(ByVal s As String) As Boolean
    Q_IsHeadingText = False
    If Len(s) > R_HEAD_MAX_LEN Then Exit Function
    If Q_HasEndMark(s) Then Exit Function
    Q_IsHeadingText = True
End Function

' 判定段落角色：title/h1/h2/h3/h4/attach/sign/body/empty
' 所有判据均取自上方识别规则表，改规则表即可调整识别行为
Function Q_GetRole(ByVal p As Paragraph) As String
    Dim s As String, c As String
    Dim i As Long
    s = Trim(Replace(p.Range.Text, vbCr, ""))

    If Len(s) = 0 Then
        Q_GetRole = "empty"
        Exit Function
    End If

    ' 一级标题：一、二、……（分隔符/数字池取自规则表）
    i = InStr(s, R_H1_SEP)
    If i > 1 Then
        c = Left(s, i - 1)
        If Q_AllIn(c, R_CN_POOL) And Q_IsHeadingText(s) Then
            Q_GetRole = "h1"
            Exit Function
        End If
    End If

    ' 二级/四级标题：（一） / （1）
    If InStr(R_PAREN_L, Left(s, 1)) > 0 Then
        i = InStr(s, R_PAREN_R_FULL)
        If i = 0 Then i = InStr(s, R_PAREN_R_HALF)
        If i > 2 Then
            c = Mid(s, 2, i - 2)
            If Q_AllIn(c, R_CN_POOL) And Q_IsHeadingText(s) Then
                Q_GetRole = "h2"
                Exit Function
            ElseIf IsNumeric(c) And Q_IsHeadingText(s) Then
                Q_GetRole = "h4"
                Exit Function
            End If
        End If
    End If

    ' 三级标题：1. / 1． / 1、
    If IsNumeric(Left(s, 1)) Then
        c = Mid(s, 2, 1)
        If Len(c) > 0 And InStr(R_H3_SEPS, c) > 0 And Q_IsHeadingText(s) Then
            Q_GetRole = "h3"
            Exit Function
        End If
    End If

    ' 附件说明
    If Left(s, Len(R_ATTACH_KEY)) = R_ATTACH_KEY Then
        Q_GetRole = "attach"
        Exit Function
    End If

    ' 落款日期
    If s Like R_DATE_PATTERN And Len(s) <= R_TITLE_MAX_LEN Then
        Q_GetRole = "sign"
        Exit Function
    End If

    ' 主标题：居中且较短、无编号
    If p.Alignment = wdAlignParagraphCenter And Len(s) <= R_TITLE_MAX_LEN Then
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
    On Error GoTo EH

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
    Exit Sub
EH:
    On Error Resume Next
    If selEnd > selStart Then ActiveDocument.Range(selStart, selEnd).Font.Color = wdColorAutomatic
    Application.ScreenUpdating = True
    MsgBox "选中快排在第 " & cnt + 1 & " 个段落中断。" & vbCrLf & _
           "错误 " & Err.Number & "：" & Err.Description & vbCrLf & vbCrLf & _
           "选中范围颜色已恢复，请把本提示截图反馈。", vbExclamation, "选中快排出错"
End Sub
