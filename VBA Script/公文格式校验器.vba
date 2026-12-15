'====================================================================
'                            使用说明:
'制作 VBA 文件时, 请只保留一个Sub 用于执行,  其他过程请用 Function 关键字。
'VBA 文件请使用ANSI(简体中文GB2312)编码保存, 微软的VBA解释器不支持UTF-8这类编码。
'分享 VBA 文件时，请尊重作者版权，注明来源以示感谢。
'====================================================================
'
' 【公文格式智能校验器】—— P2 增强脚本
' 用途：只读扫描当前文档，检查常见格式问题，汇总成一份新文档报告
' 检查项：页边距 / 页码 / 连续空行 / 正文首行缩进 / 正文字体字号 / 正文行距 / 落款日期
' 重要：本脚本【不修改】原文档任何内容，仅生成报告
' 依据：GB/T 9704-2012《党政机关公文格式》
' 改造：jxyang2025/gw（fork 自 xkonglong/gw，遵循 MIT 协议）
' 说明：校验基准为顶部 C_* 国标常量；识别规则表 R_* 需与选中快排同步修改
'====================================================================
Option Explicit

' 国标基准（固定值）
Private Const C_TOP As Double = 3.7
Private Const C_BOTTOM As Double = 3.5
Private Const C_LEFT As Double = 2.8
Private Const C_RIGHT As Double = 2.6
Private Const C_BODY_SIZE As Double = 16
Private Const C_BODY_LINE As Double = 28
Private Const C_BODY_FONT As String = "仿宋_GB2312"
Private Const C_MAX_PER_TYPE As Integer = 5

' ===== 识别规则表（改这里即可调整判定，无需动下方代码）=====
' 说明：与"公文选中快排.vba"的规则表保持一致，改动时请两个脚本同步修改
Private Const R_HEAD_MAX_LEN As Integer = 30        ' 带序号标题最大字数，超过按正文
Private Const R_END_MARKS    As String = "。；;"    ' 排除标点：标题序号后含这些标点即按正文
Private Const R_CN_POOL      As String = "一二三四五六七八九十百"  ' 中文数字序号字符池
Private Const R_H1_SEP       As String = "、"       ' 一级标题分隔符
Private Const R_PAREN_L      As String = "（("      ' 二四级标题左括号（全角+半角）
Private Const R_H3_SEPS      As String = ".．、"    ' 三级标题分隔符
Private Const R_ATTACH_KEY   As String = "附件"     ' 附件说明关键词
Private Const R_DATE_PATTERN As String = "*####年*月*日"  ' 落款日期（校验器要求4位年份）
Private Const R_BODY_MIN_LEN As Integer = 20        ' 疑似正文最小字数，短于此不检查正文格式
' ===== 识别规则表结束 =====

' 判断段落文本是否含排除标点（判据取自识别规则表 R_END_MARKS）
Function V_HasEndMark(ByVal s As String) As Boolean
    Dim k As Long
    V_HasEndMark = False
    For k = 1 To Len(R_END_MARKS)
        If InStr(s, Mid(R_END_MARKS, k, 1)) > 0 Then
            V_HasEndMark = True
            Exit Function
        End If
    Next k
End Function

' 判断一段编号文本是否“真标题”——判据全部取自上方识别规则表
Function V_IsHeadingText(ByVal s As String) As Boolean
    V_IsHeadingText = False
    If Len(s) > R_HEAD_MAX_LEN Then Exit Function
    If V_HasEndMark(s) Then Exit Function
    V_IsHeadingText = True
End Function

' 判断段落文本是否为标题/附件/落款等非正文（这些段落不检查正文缩进）
' 注意：带序号但过长/含句号的段落是“带序号的正文”，应视为正文纳入检查
Function V_IsNonBody(ByVal t As String) As Boolean
    Dim c As String
    Dim i As Long
    V_IsNonBody = False
    t = Trim(t)
    If Len(t) = 0 Then
        V_IsNonBody = True
        Exit Function
    End If
    i = InStr(t, R_H1_SEP)
    If i > 1 And i <= 4 Then
        c = Left(t, i - 1)
        If InStr(R_CN_POOL, Left(c, 1)) > 0 And V_IsHeadingText(t) Then
            V_IsNonBody = True
            Exit Function
        End If
    End If
    If InStr(R_PAREN_L, Left(t, 1)) > 0 Then
        If V_IsHeadingText(t) Then
            V_IsNonBody = True
            Exit Function
        End If
    End If
    If IsNumeric(Left(t, 1)) Then
        c = Mid(t, 2, 1)
        If Len(c) > 0 And InStr(R_H3_SEPS, c) > 0 And V_IsHeadingText(t) Then
            V_IsNonBody = True
            Exit Function
        End If
    End If
    If Left(t, Len(R_ATTACH_KEY)) = R_ATTACH_KEY Then V_IsNonBody = True
End Function

' 主过程：公文格式校验（唯一 Sub 入口）
Sub 公文格式校验()
    Dim doc As Document
    Dim issues() As String
    Dim n As Long
    Dim p As Paragraph
    Dim i As Long
    Dim t As String
    Dim s As Section
    Dim fld As Field
    Dim rpt As Document
    Dim hasPage As Boolean
    Dim hasDate As Boolean
    Dim blankRun As Long, firstBlank As Long
    Dim indentBad As Long, fontBad As Long, sizeBad As Long, lineBad As Long

    Set doc = ActiveDocument
    ReDim issues(1 To 500)
    n = 0
    indentBad = 0
    fontBad = 0
    sizeBad = 0
    lineBad = 0

    ' ===== 1. 页面设置与页码 =====
    For Each s In doc.Sections
        If s.PageSetup.Orientation = wdOrientPortrait Then
            If Abs(s.PageSetup.TopMargin - CentimetersToPoints(C_TOP)) > 2 Then
                n = n + 1
                issues(n) = "【页边距】上边距不符合国标（应为 " & CStr(C_TOP) & " 厘米）"
            End If
            If Abs(s.PageSetup.BottomMargin - CentimetersToPoints(C_BOTTOM)) > 2 Then
                n = n + 1
                issues(n) = "【页边距】下边距不符合国标（应为 " & CStr(C_BOTTOM) & " 厘米）"
            End If
            If Abs(s.PageSetup.LeftMargin - CentimetersToPoints(C_LEFT)) > 2 Then
                n = n + 1
                issues(n) = "【页边距】左边距不符合国标（应为 " & CStr(C_LEFT) & " 厘米）"
            End If
            If Abs(s.PageSetup.RightMargin - CentimetersToPoints(C_RIGHT)) > 2 Then
                n = n + 1
                issues(n) = "【页边距】右边距不符合国标（应为 " & CStr(C_RIGHT) & " 厘米）"
            End If
        End If

        ' 页码：页脚含 PAGE 域，或有手打文本即视为有页码
        hasPage = False
        For Each fld In s.Footers(wdHeaderFooterPrimary).Range.Fields
            If fld.Type = wdFieldPage Then hasPage = True
        Next fld
        If Not hasPage Then
            If Len(Trim(Replace(s.Footers(wdHeaderFooterPrimary).Range.Text, vbCr, ""))) = 0 Then
                n = n + 1
                issues(n) = "【页码】页脚为空，疑似缺少页码"
            End If
        End If
    Next s

    ' ===== 2. 逐段扫描 =====
    blankRun = 0
    firstBlank = 0
    hasDate = False
    For i = 1 To doc.Paragraphs.Count
        Set p = doc.Paragraphs(i)
        t = Trim(Replace(p.Range.Text, vbCr, ""))

        If Len(t) = 0 Then
            If blankRun = 0 Then firstBlank = i
            blankRun = blankRun + 1
            If blankRun = 2 Then
                n = n + 1
                issues(n) = "【空行】第 " & firstBlank & " 段起出现连续空行"
            End If
        Else
            blankRun = 0

            ' 落款日期
            If t Like R_DATE_PATTERN Then hasDate = True

            ' 只对疑似正文（较长、非标题）检查正文格式
            If Len(t) > R_BODY_MIN_LEN And Not V_IsNonBody(t) Then
                If p.Format.CharacterUnitFirstLineIndent <> 2 And p.Format.FirstLineIndent < 20 Then
                    indentBad = indentBad + 1
                    If indentBad <= C_MAX_PER_TYPE Then
                        n = n + 1
                        issues(n) = "【缩进】第 " & i & " 段正文首行缩进异常（应缩进2字符）"
                    End If
                End If
                If p.Range.Font.NameFarEast <> C_BODY_FONT Then
                    fontBad = fontBad + 1
                    If fontBad <= C_MAX_PER_TYPE Then
                        n = n + 1
                        issues(n) = "【字体】第 " & i & " 段正文非国标字体（应 " & C_BODY_FONT & "）"
                    End If
                End If
                If Abs(p.Range.Font.Size - C_BODY_SIZE) > 0.6 Then
                    sizeBad = sizeBad + 1
                    If sizeBad <= C_MAX_PER_TYPE Then
                        n = n + 1
                        issues(n) = "【字号】第 " & i & " 段正文字号异常（应三号" & CStr(C_BODY_SIZE) & "磅）"
                    End If
                End If
                If p.Format.LineSpacingRule <> wdLineSpaceExactly Or Abs(p.Format.LineSpacing - C_BODY_LINE) > 1 Then
                    lineBad = lineBad + 1
                    If lineBad <= C_MAX_PER_TYPE Then
                        n = n + 1
                        issues(n) = "【行距】第 " & i & " 段正文行距异常（应固定" & CStr(C_BODY_LINE) & "磅）"
                    End If
                End If
            End If
        End If
    Next i

    If Not hasDate Then
        n = n + 1
        issues(n) = "【落款】全文未找到日期（XXXX年X月X日），请核对落款是否完整"
    End If

    ' 超出展示上限的，汇总一条
    If indentBad > C_MAX_PER_TYPE Then
        n = n + 1
        issues(n) = "【缩进】另有 " & (indentBad - C_MAX_PER_TYPE) & " 处正文缩进异常（未逐一列出）"
    End If
    If fontBad > C_MAX_PER_TYPE Then
        n = n + 1
        issues(n) = "【字体】另有 " & (fontBad - C_MAX_PER_TYPE) & " 处正文字体异常（未逐一列出）"
    End If
    If sizeBad > C_MAX_PER_TYPE Then
        n = n + 1
        issues(n) = "【字号】另有 " & (sizeBad - C_MAX_PER_TYPE) & " 处正文字号异常（未逐一列出）"
    End If
    If lineBad > C_MAX_PER_TYPE Then
        n = n + 1
        issues(n) = "【行距】另有 " & (lineBad - C_MAX_PER_TYPE) & " 处正文行距异常（未逐一列出）"
    End If

    ' ===== 3. 输出报告 =====
    If n = 0 Then
        MsgBox "校验完成：未发现明显格式问题。" & vbCrLf & "（静态检查仅供参考，仍需人工复核）", vbInformation, "公文格式校验"
    Else
        Set rpt = Documents.Add
        With rpt.Content
            .Text = "公文格式校验报告" & vbCrLf & vbCrLf & _
                    "文档名称：" & doc.Name & vbCrLf & _
                    "校验时间：" & Format(Now, "yyyy-mm-dd hh:nn") & vbCrLf & _
                    "发现问题：" & n & " 处" & vbCrLf & vbCrLf
            For i = 1 To n
                .InsertAfter CStr(i) & ". " & issues(i) & vbCrLf
            Next i
            .InsertAfter vbCrLf & "（本报告由格式校验器生成，依据 GB/T 9704-2012，仅供参考，请以人工复核为准）"
        End With
        MsgBox "校验完成：发现 " & n & " 处问题，已生成校验报告文档。", vbExclamation, "公文格式校验"
    End If
End Sub
