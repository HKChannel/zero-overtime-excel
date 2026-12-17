Attribute VB_Name = "mod01_Basics"
Option Explicit

Public Sub MsgBoxTest(Optional ByVal Silent As Boolean = False)
    Dim ws As Worksheet
    Dim nextCnt As Long

    Set ws = ThisWorkbook.Worksheets("Form_Controls")
    nextCnt = CLng(Val(ws.Range("F18").Value)) + 1
    ws.Range("F18").Value = nextCnt

    If Not Silent Then
        MsgBox "Order Estimator click #" & nextCnt, _
            vbInformation, "Northstar Automation"
    End If
End Sub

Public Sub AutoFitWithMargins()
    Dim ws As Worksheet
    Dim col As Range

    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    For Each col In ws.UsedRange.Columns
        col.AutoFit
        If col.ColumnWidth < 252 Then
            col.ColumnWidth = col.ColumnWidth + 3
        End If
    Next col

Cleanup:
    Application.ScreenUpdating = True
End Sub
