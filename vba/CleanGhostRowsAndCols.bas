Attribute VB_Name = "CleanGhostRowsAndCols"
Option Explicit

' =============================================================================
' SmartGrid Studio (https://sheetvba.com/) - MIT License
' Module: CleanGhostRowsAndCols
' Purpose: Safely locate the true used boundary of every unprotected worksheet
'          and delete trailing ghost blank rows/columns that bloat file size
'          and freeze Excel when opening or saving.
' Compatibility: Windows Excel & Mac Excel (no Windows-only ActiveX/COM libs)
' =============================================================================
Public Sub CleanGhostRowsAndCols()
    Dim ws As Worksheet
    Dim lastCellRow As Range
    Dim lastCellCol As Range
    Dim lastRow As Long
    Dim lastCol As Long
    Dim cleanedSheets As Long
    Dim prevCalc As XlCalculation

    prevCalc = Application.Calculation
    On Error GoTo Cleanup

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    For Each ws In ActiveWorkbook.Worksheets
        If Not ws.ProtectContents Then
            Set lastCellRow = ws.Cells.Find( _
                What:="*", After:=ws.Cells(1, 1), _
                LookIn:=xlFormulas, LookAt:=xlPart, _
                SearchOrder:=xlByRows, SearchDirection:=xlPrevious)

            Set lastCellCol = ws.Cells.Find( _
                What:="*", After:=ws.Cells(1, 1), _
                LookIn:=xlFormulas, LookAt:=xlPart, _
                SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)

            If Not lastCellRow Is Nothing And Not lastCellCol Is Nothing Then
                lastRow = lastCellRow.Row
                lastCol = lastCellCol.Column

                If lastRow < ws.Rows.Count Then
                    ws.Rows((lastRow + 1) & ":" & ws.Rows.Count).Delete
                End If

                If lastCol < ws.Columns.Count Then
                    ws.Range(ws.Cells(1, lastCol + 1), ws.Cells(1, ws.Columns.Count)).EntireColumn.Delete
                End If

                ' Force Excel to recalculate UsedRange metadata
                Dim dummyCount As Long
                dummyCount = ws.UsedRange.Rows.Count
                cleanedSheets = cleanedSheets + 1
            End If
        End If
    Next ws

    MsgBox "Done! Cleaned " & cleanedSheets & " worksheet(s)." & vbCrLf & _
           "Please save (Ctrl+S) and reopen the workbook to apply file size reduction.", _
           vbInformation, "SmartGrid Studio - Ghost Row Cleaner"

Cleanup:
    Application.EnableEvents = True
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "CleanGhostRowsAndCols"
    End If
End Sub
