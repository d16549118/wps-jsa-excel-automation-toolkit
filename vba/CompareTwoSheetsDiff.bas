Attribute VB_Name = "CompareTwoSheetsDiff"
Option Explicit

' ==============================================================================
' Module: CompareTwoSheetsDiff
' Tool:   两表一键核对找差异小工具（自动高亮新增 / 删除 / 数值变动 + 生成《核对差异清单》）
' Author: 智表工坊 (SmartGrid Studio)
' License: MIT（开源免费使用，支持 Windows 与 macOS Microsoft Excel）
'
' 使用说明（3 步上手）：
' 1. 将待核对的两张同结构表格分别命名为「旧表」和「新表」（第 1 行为表头，A 列为唯一编号/主键，如订单号、工号、SKU）；
' 2. 按 Alt + F11 打开 VBA 编辑器 → 文件 → 导入本 .bas 文件（或新建模块粘贴全部代码）；
' 3. 回到 Excel 按 Alt + F8 运行 CompareOldAndNewSheets（或插入形状按钮右键「指定宏」即可一键点击运行）。
'
' 输出效果：
' - 自动在「新表」上高亮：绿色底色 = 新增记录；浅红底色 = 字段发生变动的单元格；
' - 自动生成独立工作表《核对差异清单》，逐条列出：差异类型（新增/删除/变动）、唯一编号、变动列名、旧值、新值、差额（数值列自动算差值）。
' ==============================================================================

Public Sub CompareOldAndNewSheets()
    Dim wsOld As Worksheet, wsNew As Worksheet, wsDiff As Worksheet
    Dim oldArr As Variant, newArr As Variant
    Dim oldMap As Collection, newMap As Collection
    Dim lastRowOld As Long, lastColOld As Long
    Dim lastRowNew As Long, lastColNew As Long, maxCol As Long
    Dim r As Long, c As Long, oldRowIdx As Long
    Dim keyStr As String, oldVal As String, newVal As String
    Dim diffRows As Collection, rec As Variant
    Dim cntAdded As Long, cntDeleted As Long, cntChanged As Long
    Dim t0 As Double

    On Error Resume Next
    Set wsOld = ThisWorkbook.Worksheets("旧表")
    Set wsNew = ThisWorkbook.Worksheets("新表")
    On Error GoTo 0

    If wsOld Is Nothing Or wsNew Is Nothing Then
        MsgBox "请先确保当前工作簿中包含名为【旧表】和【新表】的两张工作表（第 1 行为表头，A 列为唯一编号/主键）。", vbExclamation, "两表核对小工具"
        Exit Sub
    End If

    lastRowOld = wsOld.Cells(wsOld.Rows.Count, 1).End(xlUp).Row
    lastColOld = wsOld.Cells(1, wsOld.Columns.Count).End(xlToLeft).Column
    lastRowNew = wsNew.Cells(wsNew.Rows.Count, 1).End(xlUp).Row
    lastColNew = wsNew.Cells(1, wsNew.Columns.Count).End(xlToLeft).Column
    maxCol = IIf(lastColOld >= lastColNew, lastColOld, lastColNew)

    If lastRowOld < 2 Or lastRowNew < 2 Then
        MsgBox "【旧表】或【新表】缺少明细行（至少需要第 1 行表头 + 第 2 行数据）。", vbExclamation, "两表核对小工具"
        Exit Sub
    End If

    t0 = Timer
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanExit

    ' 清除新表上次核对的底色
    wsNew.Range(wsNew.Cells(2, 1), wsNew.Cells(lastRowNew, maxCol)).Interior.ColorIndex = xlNone

    oldArr = wsOld.Range(wsOld.Cells(1, 1), wsOld.Cells(lastRowOld, maxCol)).Value
    newArr = wsNew.Range(wsNew.Cells(1, 1), wsNew.Cells(lastRowNew, maxCol)).Value

    ' 使用 VBA 原生 Collection 建立【唯一编号 -> 行号】索引（100% 兼容 Windows & macOS）
    Set oldMap = New Collection
    Set newMap = New Collection
    Set diffRows = New Collection

    For r = 2 To lastRowOld
        keyStr = NormalizeKey(oldArr(r, 1))
        If Len(keyStr) > 0 Then
            On Error Resume Next
            oldMap.Add r, "K_" & keyStr
            On Error GoTo CleanExit
        End If
    Next r

    For r = 2 To lastRowNew
        keyStr = NormalizeKey(newArr(r, 1))
        If Len(keyStr) > 0 Then
            On Error Resume Next
            newMap.Add r, "K_" & keyStr
            On Error GoTo CleanExit
        End If
    Next r

    ' 1. 扫描「新表」：识别【新增记录】与【字段变动】
    For r = 2 To lastRowNew
        keyStr = NormalizeKey(newArr(r, 1))
        If Len(keyStr) = 0 Then GoTo NextNewRow

        oldRowIdx = GetRowIndex(oldMap, "K_" & keyStr)
        If oldRowIdx = 0 Then
            ' 新增行：新表整行标浅绿
            wsNew.Range(wsNew.Cells(r, 1), wsNew.Cells(r, maxCol)).Interior.Color = RGB(226, 245, 233)
            diffRows.Add Array("新增记录", keyStr, "整行新增", "-", FormatCell(newArr(r, 2)), "-")
            cntAdded = cntAdded + 1
        Else
            ' 逐列核对数值与文本差异
            For c = 2 To maxCol
                oldVal = NormalizeCell(oldArr(oldRowIdx, c))
                newVal = NormalizeCell(newArr(r, c))
                If oldVal <> newVal Then
                    wsNew.Cells(r, c).Interior.Color = RGB(254, 226, 226) ' 差异单元格标浅红
                    diffRows.Add Array("字段变动", keyStr, FormatCell(newArr(1, c)), oldVal, newVal, CalcDelta(oldArr(oldRowIdx, c), newArr(r, c)))
                    cntChanged = cntChanged + 1
                End If
            Next c
        End If
NextNewRow:
    Next r

    ' 2. 反向扫描「旧表」：识别【已删除/漏掉记录】
    For r = 2 To lastRowOld
        keyStr = NormalizeKey(oldArr(r, 1))
        If Len(keyStr) > 0 Then
            If GetRowIndex(newMap, "K_" & keyStr) = 0 Then
                diffRows.Add Array("缺失/已删", keyStr, "新表未找到", FormatCell(oldArr(r, 2)), "-", "-")
                cntDeleted = cntDeleted + 1
            End If
        End If
    Next r

    ' 3. 输出独立汇总工作表《核对差异清单》
    On Error Resume Next
    Set wsDiff = ThisWorkbook.Worksheets("核对差异清单")
    On Error GoTo CleanExit
    If wsDiff Is Nothing Then
        Set wsDiff = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsDiff.Name = "核对差异清单"
    Else
        wsDiff.Cells.Clear
    End If

    wsDiff.Range("A1:F1").Value = Array("差异类型", "唯一编号(主键)", "差异字段", "旧表值", "新表值", "数值差额(新-旧)")
    With wsDiff.Range("A1:F1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(24, 92, 55)
    End With

    If diffRows.Count > 0 Then
        Dim outArr() As Variant, idx As Long
        ReDim outArr(1 To diffRows.Count, 1 To 6)
        idx = 1
        For Each rec In diffRows
            For c = 0 To 5
                outArr(idx, c + 1) = rec(c)
            Next c
            idx = idx + 1
        Next rec
        wsDiff.Columns("B").NumberFormat = "@" ' 保护超 15 位长编号不被抹零
        wsDiff.Range("A2").Resize(diffRows.Count, 6).Value = outArr
    Else
        wsDiff.Range("A2").Value = "两张表核对完全一致，未发现任何差异！"
    End If

    wsDiff.Columns("A:F").AutoFit
    wsDiff.Activate

    MsgBox "两表核对完成（耗时 " & Format(Timer - t0, "0.00") & " 秒）！" & vbCrLf & _
           "• 新增记录：" & cntAdded & " 条（新表已标绿）" & vbCrLf & _
           "• 缺失/已删：" & cntDeleted & " 条" & vbCrLf & _
           "• 字段变动：" & cntChanged & " 处（新表已标红）", vbInformation, "两表核对小工具"

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "核对过程出现异常（错误 " & Err.Number & "）：" & Err.Description, vbCritical
    End If
End Sub

Private Function GetRowIndex(ByRef col As Collection, ByVal lookupKey As String) As Long
    On Error Resume Next
    GetRowIndex = col(lookupKey)
    If Err.Number <> 0 Then
        GetRowIndex = 0
        Err.Clear
    End If
    On Error GoTo 0
End Function

Private Function NormalizeKey(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        NormalizeKey = ""
    Else
        NormalizeKey = Trim(Replace(CStr(v), ChrW(160), ""))
    End If
End Function

Private Function NormalizeCell(ByVal v As Variant) As String
    If IsError(v) Then
        NormalizeCell = "#ERR"
    ElseIf IsEmpty(v) Then
        NormalizeCell = ""
    Else
        NormalizeCell = Trim(CStr(v))
    End If
End Function

Private Function FormatCell(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then FormatCell = "" Else FormatCell = CStr(v)
End Function

Private Function CalcDelta(ByVal vOld As Variant, ByVal vNew As Variant) As Variant
    If IsNumeric(vOld) And IsNumeric(vNew) And Not IsEmpty(vOld) And Not IsEmpty(vNew) Then
        CalcDelta = Round(CDbl(vNew) - CDbl(vOld), 4)
    Else
        CalcDelta = "-"
    End If
End Function
