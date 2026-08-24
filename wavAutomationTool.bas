Option Explicit

Private Const REVIEW_SHEET As String = "WAV_Review"
Private Const DASHBOARD_SHEET As String = "Dashboard"
Private Const LOG_SHEET As String = "Evidence_Log"
Private Const CONFIG_SHEET As String = "Configuration"

Sub PlayAudio()

    Dim audioPath As String

    audioPath = ActiveSheet.Cells(ActiveCell.Row, "C").Value

    If Trim(audioPath) = "" Then
        MsgBox "No audio path found."
        Exit Sub
    End If

    ThisWorkbook.FollowHyperlink audioPath

End Sub

Sub NextRecord()

    Sheets(REVIEW_SHEET).Activate

    ActiveCell.Offset(1, 0).Select

End Sub

Sub PreviousRecord()

    Sheets(REVIEW_SHEET).Activate

    If ActiveCell.Row > 2 Then
        ActiveCell.Offset(-1, 0).Select
    End If

End Sub

Sub MarkPass()

    SaveStatus "Pass"

End Sub

Sub MarkFail()

    SaveStatus "Fail"

End Sub

Sub MarkBlocked()

    SaveStatus "Blocked"

End Sub

Private Sub SaveStatus(StatusValue As String)

    Dim ws As Worksheet
    Dim currentRow As Long

    Set ws = Sheets(REVIEW_SHEET)

    currentRow = ActiveCell.Row

    ws.Cells(currentRow, "D").Value = StatusValue
    ws.Cells(currentRow, "F").Value = Environ$("Username")
    ws.Cells(currentRow, "G").Value = Now()

    WriteEvidence currentRow, StatusValue

    RefreshDashboard

End Sub

Sub WriteEvidence(ByVal dataRow As Long, _
                  ByVal StatusValue As String)

    Dim wsReview As Worksheet
    Dim wsLog As Worksheet

    Dim nextRow As Long

    Set wsReview = Sheets(REVIEW_SHEET)
    Set wsLog = Sheets(LOG_SHEET)

    nextRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row + 1

    wsLog.Cells(nextRow, 1).Value = Now()
    wsLog.Cells(nextRow, 2).Value = Environ$("Username")
    wsLog.Cells(nextRow, 3).Value = wsReview.Cells(dataRow, 1).Value
    wsLog.Cells(nextRow, 4).Value = StatusValue
    wsLog.Cells(nextRow, 5).Value = wsReview.Cells(dataRow, 5).Value

End Sub

Sub RefreshDashboard()

    Dim ws As Worksheet

    Set ws = Sheets(DASHBOARD_SHEET)

    ws.Range("B2").Value = _
        WorksheetFunction.CountIf( _
        Sheets(REVIEW_SHEET).Range("D:D"), "Pass")

    ws.Range("B3").Value = _
        WorksheetFunction.CountIf( _
        Sheets(REVIEW_SHEET).Range("D:D"), "Fail")

    ws.Range("B4").Value = _
        WorksheetFunction.CountIf( _
        Sheets(REVIEW_SHEET).Range("D:D"), "Blocked")

    ws.Range("B5").Value = _
        WorksheetFunction.CountA( _
        Sheets(REVIEW_SHEET).Range("A:A")) - 1

    ws.Range("B6").Formula = _
        "=SUM(B2:B4)/B5"

End Sub

Sub InitializeDashboard()

    Dim ws As Worksheet

    Set ws = Sheets(DASHBOARD_SHEET)

    ws.Range("A1").Value = "WAV Automation Dashboard"

    ws.Range("A2").Value = "Pass"
    ws.Range("A3").Value = "Fail"
    ws.Range("A4").Value = "Blocked"
    ws.Range("A5").Value = "Total WAV Files"
    ws.Range("A6").Value = "% Complete"

    RefreshDashboard

End Sub
Review"
End Sub