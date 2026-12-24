Attribute VB_Name = "BatchExportPDFNoDistortion"
Option Explicit

' ==============================================================================
' Module: BatchExportPDFNoDistortion
' Author: SmartGrid Studio (https://sheetvba.com/excel-to-pdf-vba-jsa)
' License: MIT
' Description:
'   1. BatchExportAllSheetsToPDF: Exports every visible non-empty worksheet in
'      the current workbook to clean, non-distorted PDFs (Landscape, Fit 1 page
'      wide x Auto tall, repeat top header row, PrintCommunication acceleration).
'   2. BatchFillTemplateAndExportPDF: Loops through a "数据源" sheet, injects
'      each key into "打印模板"!B2, recalculates, exports individual PDFs, and
'      writes back the generated PDF file paths for downstream email automation.
' ==============================================================================

Public Sub BatchExportAllSheetsToPDF()
    Dim ws As Worksheet
    Dim outDir As String, safeName As String, pdfPath As String
    Dim okCount As Long, skipCount As Long
    Dim oldCalc As XlCalculation

    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "请先将当前工作簿保存到本地磁盘后再运行。", vbExclamation
        Exit Sub
    End If

    outDir = ThisWorkbook.Path & Application.PathSeparator & "PDF导出" & Application.PathSeparator
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.PrintCommunication = False

    On Error GoTo CleanExit
    okCount = 0
    skipCount = 0

    For Each ws In ThisWorkbook.Worksheets
        If ws.Visible <> xlSheetVisible Or Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
            skipCount = skipCount + 1
            GoTo NextSheet
        End If

        With ws.PageSetup
            .Orientation = xlLandscape
            .PaperSize = xlPaperA4
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
            .CenterHorizontally = True
            .PrintTitleRows = "$1:$1"
            .LeftMargin = Application.CentimetersToPoints(0.8)
            .RightMargin = Application.CentimetersToPoints(0.8)
            .TopMargin = Application.CentimetersToPoints(1.2)
            .BottomMargin = Application.CentimetersToPoints(1.2)
        End With

        Application.PrintCommunication = True

        safeName = SanitizeFileName(ws.Name)
        pdfPath = outDir & safeName & ".pdf"

        ws.ExportAsFixedFormat _
            Type:=xlTypePDF, _
            Filename:=pdfPath, _
            Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, _
            OpenAfterPublish:=False

        Application.PrintCommunication = False
        okCount = okCount + 1

NextSheet:
    Next ws

CleanExit:
    Application.PrintCommunication = True
    Application.Calculation = oldCalc
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    If Err.Number <> 0 Then
        MsgBox "导出中断（错误 " & Err.Number & "）：" & Err.Description, vbCritical
    Else
        MsgBox "批量导出完成！成功生成 " & okCount & " 份 PDF（跳过隐藏/空表 " & skipCount & " 张）。" & vbCrLf & _
               "输出路径：" & outDir, vbInformation
    End If
End Sub

Public Sub BatchFillTemplateAndExportPDF()
    Dim wsData As Worksheet, wsTpl As Worksheet
    Dim outDir As String, keyVal As String, fileTitle As String, pdfPath As String
    Dim lastRow As Long, r As Long, okCount As Long

    Set wsData = ThisWorkbook.Worksheets("数据源")
    Set wsTpl = ThisWorkbook.Worksheets("打印模板")

    outDir = ThisWorkbook.Path & Application.PathSeparator & "套版PDF导出" & Application.PathSeparator
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "数据源第 1 列未找到明细行。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo CleanExit

    okCount = 0
    For r = 2 To lastRow
        keyVal = Trim(CStr(wsData.Cells(r, 1).Value))
        fileTitle = Trim(CStr(wsData.Cells(r, 2).Value))
        If Len(keyVal) = 0 Then GoTo NextRow

        wsTpl.Range("B2").Value = keyVal
        wsTpl.Calculate

        pdfPath = outDir & SanitizeFileName(keyVal & "_" & fileTitle) & ".pdf"
        wsTpl.ExportAsFixedFormat _
            Type:=xlTypePDF, _
            Filename:=pdfPath, _
            Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, _
            OpenAfterPublish:=False

        wsData.Cells(r, 5).Value = pdfPath
        wsData.Cells(r, 6).Value = "已导出 " & Format(Now, "hh:mm:ss")
        okCount = okCount + 1

NextRow:
    Next r

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    If Err.Number <> 0 Then
        MsgBox "套版导出中止（第 " & r & " 行，错误 " & Err.Number & "）：" & Err.Description, vbCritical
    Else
        MsgBox "套模板批量导出完成！共生成 " & okCount & " 份独立 PDF。" & vbCrLf & _
               "输出目录：" & outDir, vbInformation
    End If
End Sub

Private Function SanitizeFileName(ByVal rawName As String) As String
    Dim badChars As Variant, ch As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    SanitizeFileName = Trim(rawName)
    For Each ch In badChars
        SanitizeFileName = Replace(SanitizeFileName, ch, "_")
    Next ch
    If Len(SanitizeFileName) = 0 Then SanitizeFileName = "未命名工作表"
End Function
