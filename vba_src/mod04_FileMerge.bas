Attribute VB_Name = "mod04_FileMerge"
Option Explicit

Public Sub ShowFileMergeForm()
    frmWBSelect.Show
End Sub

Private Function SheetMatchesFilter( _
    ByVal sheetName As String, _
    ByVal rawFilter As String _
) As Boolean
    Dim flt As String

    flt = Trim$(rawFilter)
    If Len(flt) = 0 Or flt = "*" Then
        SheetMatchesFilter = True
        Exit Function
    End If

    If InStr(1, flt, "*") = 0 And InStr(1, flt, "?") = 0 Then
        flt = "*" & flt & "*"
    End If
    SheetMatchesFilter = (UCase$(sheetName) Like UCase$(flt))
End Function

Public Function MergeWorkbooksWithFilter( _
    ByVal filePaths As Variant, _
    ByVal nameFilter As String, _
    ByVal destWB As Workbook _
) As Long
    Dim masterWS As Worksheet
    Dim srcWB As Workbook
    Dim ws As Worksheet
    Dim idx As Long
    Dim fPath As String
    Dim lastRow As Long
    Dim lastCol As Long
    Dim nextRow As Long
    Dim needHeader As Boolean
    Dim totalRows As Long
    Dim rowCount As Long

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    destWB.Worksheets("Master_Consolidated").Delete
    On Error GoTo Cleanup
    Application.DisplayAlerts = True

    Set masterWS = destWB.Worksheets.Add( _
        Before:=destWB.Worksheets(1))
    masterWS.Name = "Master_Consolidated"
    needHeader = True
    nextRow = 1
    totalRows = 0

    For idx = LBound(filePaths) To UBound(filePaths)
        fPath = CStr(filePaths(idx))
        Set srcWB = Workbooks.Open( _
            Filename:=fPath, ReadOnly:=True, UpdateLinks:=0)

        For Each ws In srcWB.Worksheets
            If SheetMatchesFilter(ws.Name, nameFilter) Then
                lastRow = ws.Cells( _
                    ws.Rows.Count, 1).End(xlUp).Row
                lastCol = ws.Cells( _
                    1, ws.Columns.Count).End(xlToLeft).Column
                If lastRow >= 2 And lastCol >= 1 Then
                    If needHeader Then
                        ws.Range(ws.Cells(1, 1), _
                            ws.Cells(1, lastCol)).Copy _
                            Destination:=masterWS.Cells(1, 1)
                        masterWS.Cells(1, lastCol + 1).Value = _
                            "SourceFile"
                        masterWS.Cells(1, lastCol + 2).Value = _
                            "SourceSheet"
                        needHeader = False
                        nextRow = 2
                    End If

                    rowCount = lastRow - 1
                    ws.Range(ws.Cells(2, 1), _
                        ws.Cells(lastRow, lastCol)).Copy _
                        Destination:=masterWS.Cells(nextRow, 1)
                    masterWS.Range( _
                        masterWS.Cells(nextRow, lastCol + 1), _
                        masterWS.Cells(nextRow + rowCount - 1, _
                        lastCol + 1)).Value = srcWB.Name
                    masterWS.Range( _
                        masterWS.Cells(nextRow, lastCol + 2), _
                        masterWS.Cells(nextRow + rowCount - 1, _
                        lastCol + 2)).Value = ws.Name
                    totalRows = totalRows + rowCount
                    nextRow = nextRow + rowCount
                End If
            End If
        Next ws

        srcWB.Close SaveChanges:=False
        Set srcWB = Nothing
    Next idx

    masterWS.UsedRange.Columns.AutoFit
    MergeWorkbooksWithFilter = totalRows

Cleanup:
    If Not srcWB Is Nothing Then srcWB.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Function

Public Function TestFileMerge_Headless( _
    ByVal folderPath As String, _
    ByVal nameFilter As String _
) As Long
    Dim fn As String
    Dim files() As String
    Dim cnt As Long
    Dim baseWBs As Long
    Dim merged As Long
    Dim sepPath As String

    sepPath = folderPath
    If Right$(sepPath, 1) <> "\" Then sepPath = sepPath & "\"

    cnt = 0
    fn = Dir$(sepPath & "*.xlsx")
    Do While Len(fn) > 0
        cnt = cnt + 1
        ReDim Preserve files(1 To cnt)
        files(cnt) = sepPath & fn
        fn = Dir$()
    Loop

    If cnt = 0 Then
        TestFileMerge_Headless = 0
        Exit Function
    End If

    baseWBs = Application.Workbooks.Count
    merged = MergeWorkbooksWithFilter( _
        files, nameFilter, ThisWorkbook)
    If Application.Workbooks.Count <> baseWBs Then
        Err.Raise vbObjectError + 601, _
            "TestFileMerge_Headless", "Source workbook leaked"
    End If
    TestFileMerge_Headless = merged
End Function
