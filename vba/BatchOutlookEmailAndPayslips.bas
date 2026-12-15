Attribute VB_Name = "BatchOutlookEmailAndPayslips"
Option Explicit

' =============================================================================
' SmartGrid Studio (https://sheetvba.com/) - MIT License
' 1. BatchCreateOutlookEmailsWithAttachments: Create Outlook drafts with per-row attachments
' 2. GenerateHtmlPayslipDrafts: Create formatted HTML table payslip drafts using .Text
' Safe by default: saves to Outlook Drafts (.Save) + writes back status column.
' Requires Classic Desktop Outlook on Windows.
' =============================================================================
Public Sub BatchCreateOutlookEmailsWithAttachments()
    Dim ws As Worksheet
    Dim olApp As Object, olMail As Object
    Dim lastRow As Long, r As Long, okCount As Long, skipCount As Long
    Dim toAddr As String, ccAddr As String, subj As String
    Dim bodyText As String, attList As String, statusVal As String
    Dim attPaths As Variant, p As Variant, singlePath As String

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "第 1 列未检测到待发送记录。", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0

    If olApp Is Nothing Then
        MsgBox "未能连接 Outlook。请确认已安装并登录【桌面版经典 Outlook】。", vbExclamation
        Exit Sub
    End If

    okCount = 0
    skipCount = 0

    For r = 2 To lastRow
        statusVal = Trim(CStr(ws.Cells(r, 6).Value))
        If Left(statusVal, 3) = "已生成" Or Left(statusVal, 3) = "已发送" Then
            skipCount = skipCount + 1
            GoTo NextRow
        End If

        toAddr = Trim(CStr(ws.Cells(r, 1).Value))
        ccAddr = Trim(CStr(ws.Cells(r, 2).Value))
        subj = Trim(CStr(ws.Cells(r, 3).Value))
        bodyText = CStr(ws.Cells(r, 4).Value)
        attList = Trim(CStr(ws.Cells(r, 5).Value))

        If Len(toAddr) = 0 Or InStr(toAddr, "@") = 0 Then
            ws.Cells(r, 6).Value = "跳过：收件人邮箱格式异常"
            skipCount = skipCount + 1
            GoTo NextRow
        End If

        Set olMail = olApp.CreateItem(0) ' 0 = olMailItem
        With olMail
            .To = toAddr
            If Len(ccAddr) > 0 Then .CC = ccAddr
            .Subject = subj
            .Body = bodyText

            If Len(attList) > 0 Then
                attPaths = Split(attList, ";")
                For Each p In attPaths
                    singlePath = Trim(CStr(p))
                    If Len(singlePath) > 0 Then
                        If Dir(singlePath) <> "" Then
                            .Attachments.Add singlePath
                        Else
                            ws.Cells(r, 6).Value = "中止：附件不存在 -> " & singlePath
                            skipCount = skipCount + 1
                            GoTo NextRow
                        End If
                    End If
                Next p
            End If

            .Save ' Change to .Send after reviewing drafts
        End With

        ws.Cells(r, 6).Value = "已生成草稿 " & Format(Now, "yyyy-mm-dd hh:mm:ss")
        okCount = okCount + 1

NextRow:
    Next r

    MsgBox "批量处理完成！新生成草稿：" & okCount & " 封，跳过：" & skipCount & " 行。", vbInformation
End Sub

Public Sub GenerateHtmlPayslipDrafts()
    Dim ws As Worksheet
    Dim olApp As Object, olMail As Object
    Dim lastRow As Long, lastCol As Long, r As Long, c As Long
    Dim empName As String, empMail As String, htmlBody As String
    Dim okCount As Long

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Or lastCol < 4 Then
        MsgBox "请检查工资表结构（至少包含姓名、邮箱、薪资项及末列状态）。", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If olApp Is Nothing Then
        MsgBox "请先打开并登录桌面版经典 Outlook。", vbExclamation
        Exit Sub
    End If

    okCount = 0
    For r = 2 To lastRow
        If Left(Trim(CStr(ws.Cells(r, lastCol).Value)), 3) = "已生成" Then GoTo NextEmp

        empName = Trim(CStr(ws.Cells(r, 1).Text))
        empMail = Trim(CStr(ws.Cells(r, 2).Text))

        If Len(empMail) > 0 And InStr(empMail, "@") > 0 Then
            htmlBody = "<div style='font-family:Microsoft YaHei,Arial,sans-serif;font-size:14px;color:#222;'>" & _
                       "<p>" & HtmlEncode(empName) & " 您好，以下是您 " & Format(Date, "yyyy年mm月") & " 个人工资明细（请注意保密）：</p>" & _
                       "<table border='1' cellspacing='0' cellpadding='8' style='border-collapse:collapse;border:1px solid #cbd5e1;font-size:13px;'>" & _
                       "<tr style='background:#edf5f0;color:#185C37;font-weight:bold;'>"

            For c = 1 To lastCol - 1
                If c <> 2 Then
                    htmlBody = htmlBody & "<th style='border:1px solid #cbd5e1;white-space:nowrap;'>" & HtmlEncode(ws.Cells(1, c).Text) & "</th>"
                End If
            Next c
            htmlBody = htmlBody & "</tr><tr>"

            For c = 1 To lastCol - 1
                If c <> 2 Then
                    htmlBody = htmlBody & "<td style='border:1px solid #cbd5e1;text-align:right;white-space:nowrap;'>" & HtmlEncode(ws.Cells(r, c).Text) & "</td>"
                End If
            Next c
            htmlBody = htmlBody & "</tr></table>" & _
                       "<p style='color:#64748b;font-size:12px;margin-top:12px;'>如对薪资明细有疑问，请在 3 个工作日内联系财务或 HR 核对。</p></div>"

            Set olMail = olApp.CreateItem(0)
            With olMail
                .To = empMail
                .Subject = Format(Date, "yyyy年mm月") & " 个人工资条 - " & empName
                .HTMLBody = htmlBody
                .Save ' Change to .Send after reviewing drafts
            End With

            ws.Cells(r, lastCol).Value = "已生成草稿 " & Format(Now, "hh:mm:ss")
            okCount = okCount + 1
        Else
            ws.Cells(r, lastCol).Value = "跳过：邮箱无效"
        End If
NextEmp:
    Next r

    MsgBox "已生成 " & okCount & " 封 HTML 工资条草稿，请前往 Outlook 草稿箱抽查核对。", vbInformation
End Sub

Private Function HtmlEncode(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    HtmlEncode = s
End Function
