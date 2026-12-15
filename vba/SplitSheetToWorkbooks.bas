Attribute VB_Name = "SplitSheetToWorkbooks"
Option Explicit

' =============================================================================
' SmartGrid Studio (https://sheetvba.com/) - MIT License
' Split active worksheet into separate .xlsx workbooks by column value.
' Win & Mac compatible (uses native Collection instead of Scripting.Dictionary).
' =============================================================================
Public Sub SplitSheetToWorkbooksVBA()
    Const SPLIT_COL As Long = 1       ' 1 = Column A, 2 = Column B, adjust as needed
    Const HEADER_ROW As Long = 1      ' Header row index

    Dim wsSrc As Worksheet
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim lastRow As Long, lastCol As Long, r As Long
    Dim keys As Collection, keyItem As Variant
    Dim rawVal As String, cleanVal As String, safeName As String
    Dim outFolder As String, sep As String, savedCount As Long
    Dim prevCalc As XlCalculation

    Set wsSrc = ActiveSheet
    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "请先将当前总表保存到本地文件夹，再运行拆表宏。", vbExclamation
        Exit Sub
    End If

    lastRow = wsSrc.Cells(wsSrc.Rows.Count, SPLIT_COL).End(xlUp).Row
    lastCol = wsSrc.Cells(HEADER_ROW, wsSrc.Columns.Count).End(xlToLeft).Column
    If lastRow <= HEADER_ROW Then
        MsgBox "未检测到可拆分的数据行。", vbExclamation
        Exit Sub
    End If

    sep = Application.PathSeparator
    outFolder = ThisWorkbook.Path & sep & "拆表结果_" & Format(Now, "yyyymmdd_hhmmss") & sep
    MkDir outFolder

    ' Deduplicate keys using native Collection (compatible with macOS Excel)
    Set keys = New Collection
    On Error Resume Next
    For r = HEADER_ROW + 1 To lastRow
        rawVal = CStr(wsSrc.Cells(r, SPLIT_COL).Value)
        cleanVal = Trim(rawVal)
        If Len(cleanVal) > 0 Then
            If rawVal <> cleanVal Then wsSrc.Cells(r, SPLIT_COL).Value = cleanVal
            keys.Add cleanVal, cleanVal
        End If
    Next r
    On Error GoTo 0

    If keys.Count = 0 Then
        MsgBox "拆分列中无有效非空值。", vbExclamation
        Exit Sub
    End If

    prevCalc = Application.Calculation
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    If wsSrc.AutoFilterMode Then wsSrc.AutoFilterMode = False

    Dim dataRange As Range
    Set dataRange = wsSrc.Range(wsSrc.Cells(HEADER_ROW, 1), wsSrc.Cells(lastRow, lastCol))

    savedCount = 0
    For Each keyItem In keys
        dataRange.AutoFilter Field:=SPLIT_COL, Criteria1:=CStr(keyItem)

        Set wbNew = Workbooks.Add(xlWBATWorksheet)
        Set wsNew = wbNew.Worksheets(1)

        dataRange.SpecialCells(xlCellTypeVisible).Copy
        wsNew.Range("A1").PasteSpecial Paste:=xlPasteColumnWidths
        wsNew.Range("A1").PasteSpecial Paste:=xlPasteAll
        Application.CutCopyMode = False
        wsNew.Range("A1").Select

        safeName = SanitizeFileName(CStr(keyItem))
        wbNew.SaveAs Filename:=outFolder & safeName & ".xlsx", FileFormat:=xlOpenXMLWorkbook
        wbNew.Close SaveChanges:=False
        savedCount = savedCount + 1
    Next keyItem

    wsSrc.AutoFilterMode = False
    MsgBox "拆表完成！共生成 " & savedCount & " 个独立工作簿，已保存至：" & vbCrLf & outFolder, vbInformation

Cleanup:
    If wsSrc.AutoFilterMode Then wsSrc.AutoFilterMode = False
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "执行中断：" & Err.Description, vbExclamation
    End If
End Sub

Private Function SanitizeFileName(ByVal s As String) As String
    Dim badChars As Variant, ch As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf)
    For Each ch In badChars
        s = Replace(s, ch, "_")
    Next ch
    s = Trim(s)
    If Len(s) = 0 Then s = "未命名"
    If Len(s) > 80 Then s = Left(s, 80)
    SanitizeFileName = s
End Function
