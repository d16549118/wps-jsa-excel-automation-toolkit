Attribute VB_Name = "MergeWorkbooksByHeaderName"
Option Explicit

' ==============================================================================
' Module: MergeWorkbooksByHeaderName
' Author: SmartGrid Studio (https://sheetvba.com/)
' License: MIT
' Description:
'   Merges all Excel workbooks (.xlsx/.xls) in a user-selected folder into a
'   single "汇总结果" sheet by aligning columns via normalized header names
'   (handles shuffled column order, newly added columns, hidden spaces, and
'   full-width/half-width parentheses). Uses memory arrays for high speed.
' ==============================================================================

Public Sub MergeWorkbooksByHeaderName()
    Dim fd As FileDialog
    Dim folderPath As String, fileName As String
    Dim wbSrc As Workbook, wsSrc As Worksheet, wsOut As Worksheet
    Dim srcArr As Variant, outArr() As Variant
    Dim colMap As Object, fileHeaders As Object
    Dim t0 As Double, fileCount As Long, totalRows As Long
    Dim r As Long, c As Long, lastRow As Long, lastCol As Long
    Dim hName As String, outColIdx As Long, writeRow As Long
    Dim allData As Collection, item As Variant, rowBuf() As Variant

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "请选择存放待合并 Excel 的文件夹"
    If fd.Show <> -1 Then Exit Sub
    folderPath = fd.SelectedItems(1)
    If Right(folderPath, 1) <> Application.PathSeparator Then
        folderPath = folderPath & Application.PathSeparator
    End If

    t0 = Timer
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanExit

    Set colMap = CreateObject("Scripting.Dictionary")
    colMap.Add "来源文件", 1
    Set allData = New Collection

    fileName = Dir(folderPath & "*.xls*")
    Do While fileName <> ""
        If Left(fileName, 2) <> "~$" And fileName <> ThisWorkbook.Name Then
            Set wbSrc = Workbooks.Open(folderPath & fileName, ReadOnly:=True, UpdateLinks:=0)
            Set wsSrc = wbSrc.Worksheets(1)

            lastRow = wsSrc.Cells(wsSrc.Rows.Count, 1).End(xlUp).Row
            lastCol = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column

            If lastRow >= 2 And lastCol >= 1 Then
                srcArr = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, lastCol)).Value
                Set fileHeaders = CreateObject("Scripting.Dictionary")

                For c = 1 To lastCol
                    hName = NormalizeHeader(CStr(srcArr(1, c)))
                    If Len(hName) > 0 Then
                        If Not colMap.Exists(hName) Then
                            colMap.Add hName, colMap.Count + 1
                        End If
                        fileHeaders(c) = colMap(hName)
                    End If
                Next c

                For r = 2 To lastRow
                    If Not IsEmptyRow(srcArr, r, lastCol) Then
                        ReDim rowBuf(1 To colMap.Count)
                        rowBuf(1) = fileName
                        For c = 1 To lastCol
                            If fileHeaders.Exists(c) Then
                                outColIdx = fileHeaders(c)
                                rowBuf(outColIdx) = srcArr(r, c)
                            End If
                        Next c
                        allData.Add rowBuf
                    End If
                Next r
                fileCount = fileCount + 1
            End If

            wbSrc.Close SaveChanges:=False
        End If
        fileName = Dir()
    Loop

    If allData.Count = 0 Then
        MsgBox "未在目标文件夹中检测到有效明细行。", vbExclamation
        GoTo CleanExit
    End If

    On Error Resume Next
    Set wsOut = ThisWorkbook.Worksheets("汇总结果")
    On Error GoTo CleanExit
    If wsOut Is Nothing Then
        Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsOut.Name = "汇总结果"
    Else
        wsOut.Cells.Clear
    End If

    totalRows = allData.Count
    ReDim outArr(1 To totalRows + 1, 1 To colMap.Count)

    Dim keys As Variant
    keys = colMap.Keys
    For c = 0 To UBound(keys)
        outArr(1, c + 1) = keys(c)
    Next c

    writeRow = 2
    For Each item In allData
        For c = 1 To UBound(item)
            outArr(writeRow, c) = item(c)
        Next c
        writeRow = writeRow + 1
    Next item

    wsOut.Range("A1").Resize(totalRows + 1, colMap.Count).Value = outArr
    wsOut.Rows(1).Font.Bold = True
    wsOut.Columns.AutoFit

    MsgBox "按表头智能合并完成！" & vbCrLf & _
           "处理文件：" & fileCount & " 个" & vbCrLf & _
           "合并行数：" & totalRows & " 行，总列数：" & colMap.Count & " 列" & vbCrLf & _
           "耗时：" & Format(Timer - t0, "0.00") & " 秒", vbInformation

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "执行异常（错误 " & Err.Number & "）：" & Err.Description, vbCritical
    End If
End Sub

Private Function NormalizeHeader(ByVal rawText As String) As String
    Dim s As String
    s = Replace(rawText, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, ChrW(160), "")
    s = Replace(s, " ", "")
    s = Replace(s, "（", "(")
    s = Replace(s, "）", ")")
    NormalizeHeader = Trim(s)
End Function

Private Function IsEmptyRow(ByRef arr As Variant, ByVal r As Long, ByVal maxCol As Long) As Boolean
    Dim c As Long
    For c = 1 To maxCol
        If Len(Trim(CStr(arr(r, c)))) > 0 Then
            IsEmptyRow = False
            Exit Function
        End If
    Next c
    IsEmptyRow = True
End Function
