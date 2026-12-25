Attribute VB_Name = "Reporting"
Option Explicit

Public Sub RunClose()
    Dim src As Workbook, ctl As Worksheet, m As Worksheet, pt As PivotTable
    Dim r As Long, c As Long, issues As Long, logRow As Long, total As Long
    Dim v As Variant, expected As Variant, tolerance As Double, mismatch As Boolean
    Dim result As String, detail As String
    Set ctl = ThisWorkbook.Worksheets(1)
    On Error GoTo Failed
    Set src = Workbooks("Northline.xlsx")
    If src.Path <> ThisWorkbook.Path Then Err.Raise 5, , "Open the workbook in the same folder."
    Set m = src.Worksheets("Monthly")
    m.Calculate
    For Each pt In src.Worksheets("Pivot").PivotTables
        If Not pt.RefreshTable Then Err.Raise 5, , "Pivot refresh failed."
    Next pt
    For r = 2 To 25
        If m.Cells(r, 1).Value2 <> ctl.Cells(r + 6, 1).Value2 Then Err.Raise 5, , "Month mismatch."
        For c = 2 To 9
            v = m.Cells(r, c).Value2
            expected = ctl.Cells(r + 6, c).Value2
            tolerance = 0
            If c >= 7 Then tolerance = 0.000000001
            If IsError(v) Then
                mismatch = True
            ElseIf IsEmpty(expected) Then
                mismatch = (Len(CStr(v)) <> 0)
            ElseIf IsEmpty(v) Or Not IsNumeric(v) Then
                mismatch = True
            Else
                mismatch = Abs(CDbl(v) - CDbl(expected)) > tolerance
            End If
            total = total + 1
            If mismatch Then
                issues = issues + 1
                If issues = 1 Then detail = m.Cells(r, 1).Value2 & " / " & m.Cells(1, c).Value2
            End If
        Next c
    Next r
    result = IIf(issues = 0, "PASS", "HOLD")
    GoTo Record
Failed:
    result = "ERROR"
    detail = Err.Description
Record:
    On Error GoTo 0
    logRow = ctl.Cells(ctl.Rows.Count, 1).End(xlUp).Row + 1
    ctl.Cells(logRow, 1) = Now
    ctl.Cells(logRow, 1).NumberFormat = "yyyy-mm-dd hh:mm"
    ctl.Cells(logRow, 2) = result
    ctl.Cells(logRow, 3) = total
    ctl.Cells(logRow, 4) = issues
    ctl.Cells(logRow, 5) = detail
    ctl.Range("B4") = result
    ctl.Range("D4") = total
    ctl.Range("F4") = issues
    ctl.Range("G4") = detail
End Sub
