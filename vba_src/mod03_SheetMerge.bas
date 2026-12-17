Attribute VB_Name = "mod03_SheetMerge"
Option Explicit

Public Sub ShowSheetMergeForm()
    frmShtSelect.Show
End Sub

Public Function MergeSheetsByNames( _
    ByVal targetWB As Workbook, _
    ByVal sheetNames As Variant _
) As Long
    Dim masterWS As Worksheet
    Dim srcWS As Worksheet
    Dim idx As Long
    Dim sName As String
    Dim lastRow As Long
    Dim lastCol As Long
    Dim nextRow As Long
    Dim needHeader As Boolean
    Dim dataRows As Long

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    targetWB.Worksheets("Consolidated").Delete
    On Error GoTo Cleanup
    Application.DisplayAlerts = True

    Set masterWS = targetWB.Worksheets.Add( _
        Before:=targetWB.Worksheets(1))
    masterWS.Name = "Consolidated"
    needHeader = True
    nextRow = 1
    dataRows = 0

    For idx = LBound(sheetNames) To UBound(sheetNames)
        sName = CStr(sheetNames(idx))
        If sName <> "Consolidated" Then
            Set srcWS = targetWB.Worksheets(sName)
            lastRow = srcWS.Cells( _
                srcWS.Rows.Count, 1).End(xlUp).Row
            lastCol = srcWS.Cells( _
                1, srcWS.Columns.Count).End(xlToLeft).Column

            If lastRow >= 2 And lastCol >= 1 Then
                If needHeader Then
                    srcWS.Range(srcWS.Cells(1, 1), _
                        srcWS.Cells(1, lastCol)).Copy _
                        Destination:=masterWS.Cells(1, 1)
                    needHeader = False
                    nextRow = 2
                End If

                srcWS.Range(srcWS.Cells(2, 1), _
                    srcWS.Cells(lastRow, lastCol)).Copy _
                    Destination:=masterWS.Cells(nextRow, 1)
                dataRows = dataRows + (lastRow - 1)
                nextRow = nextRow + (lastRow - 1)
            End If
        End If
    Next idx

    masterWS.UsedRange.Columns.AutoFit
    MergeSheetsByNames = dataRows

Cleanup:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Function

Public Function TestSheetMerge_Headless( _
    ByVal wbPath As String _
) As Long
    Dim wb As Workbook
    Dim names() As String
    Dim ws As Worksheet
    Dim n As Long
    Dim merged As Long

    Set wb = Workbooks.Open(Filename:=wbPath)
    n = 0
    For Each ws In wb.Worksheets
        If ws.Name <> "Consolidated" Then
            n = n + 1
            ReDim Preserve names(1 To n)
            names(n) = ws.Name
        End If
    Next ws

    merged = MergeSheetsByNames(wb, names)
    wb.Save
    wb.Close SaveChanges:=False
    TestSheetMerge_Headless = merged
End Function
