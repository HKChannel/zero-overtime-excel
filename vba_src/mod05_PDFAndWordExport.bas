Attribute VB_Name = "mod05_PDFAndWordExport"
Option Explicit

Public Function ExportSelectionToPDF( _
    Optional ByVal outPdfPath As String = "" _
) As String
    Dim ws As Worksheet
    Dim destPath As String

    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Function

    destPath = Trim$(outPdfPath)
    If Len(destPath) = 0 Then
        destPath = ThisWorkbook.Path & "\Selection_Export.pdf"
    End If

    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With

    ws.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=destPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=False
    ExportSelectionToPDF = destPath
End Function

Private Sub ReplaceWordText( _
    ByVal wdDoc As Object, _
    ByVal token As String, _
    ByVal newVal As String _
)
    Dim story As Object

    For Each story In wdDoc.StoryRanges
        With story.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = token
            .Replacement.Text = newVal
            .Forward = True
            .Wrap = 1
            .Execute Replace:=2
        End With
    Next story
End Sub

Public Function GenerateWordAndPDFReport( _
    ByVal tplPath As String, _
    ByVal outDocx As String, _
    ByVal outPdf As String, _
    Optional ByVal Silent As Boolean = False _
) As String
    Dim mapWS As Worksheet
    Dim srcWS As Worksheet
    Dim wdApp As Object
    Dim wdDoc As Object
    Dim findRng As Object
    Dim lastRow As Long
    Dim r As Long
    Dim ph As String
    Dim shtName As String
    Dim refAddr As String
    Dim itemType As String
    Dim txtVal As String

    Set mapWS = ThisWorkbook.Worksheets("Word_Mapping")
    lastRow = mapWS.Cells(mapWS.Rows.Count, 1).End(xlUp).Row

    On Error GoTo Cleanup
    Set wdApp = CreateObject("Word.Application")
    wdApp.Visible = False
    wdApp.DisplayAlerts = 0

    Set wdDoc = wdApp.Documents.Open( _
        FileName:=tplPath, ReadOnly:=True)

    For r = 2 To lastRow
        ph = Trim$(CStr(mapWS.Cells(r, 1).Value))
        shtName = Trim$(CStr(mapWS.Cells(r, 2).Value))
        refAddr = Trim$(CStr(mapWS.Cells(r, 3).Value))
        itemType = UCase$(Trim$(CStr(mapWS.Cells(r, 4).Value)))
        Set srcWS = ThisWorkbook.Worksheets(shtName)

        If itemType = "TEXT" Then
            txtVal = CStr(srcWS.Range(refAddr).Text)
            ReplaceWordText wdDoc, ph, txtVal
        ElseIf itemType = "TABLE" Then
            Set findRng = wdDoc.Content
            With findRng.Find
                .ClearFormatting
                .Text = ph
                .Forward = True
                .Wrap = 1
                If .Execute Then
                    findRng.Text = ""
                    srcWS.Range(refAddr).Copy
                    findRng.PasteExcelTable False, False, False
                    Application.CutCopyMode = False
                End If
            End With
        ElseIf itemType = "CHART" Then
            Set findRng = wdDoc.Content
            With findRng.Find
                .ClearFormatting
                .Text = ph
                .Forward = True
                .Wrap = 1
                If .Execute Then
                    findRng.Text = ""
                    srcWS.ChartObjects(1).Chart.CopyPicture _
                        Appearance:=xlScreen, Format:=xlBitmap
                    findRng.Paste
                    Application.CutCopyMode = False
                End If
            End With
        End If
    Next r

    wdDoc.SaveAs2 Filename:=outDocx, FileFormat:=16
    wdDoc.SaveAs2 Filename:=outPdf, FileFormat:=17
    GenerateWordAndPDFReport = "OK"

    If Not Silent Then
        MsgBox "Exported DOCX and PDF packets cleanly.", _
            vbInformation, "Northstar Report"
    End If

Cleanup:
    Application.CutCopyMode = False
    If Not wdDoc Is Nothing Then wdDoc.Close SaveChanges:=False
    If Not wdApp Is Nothing Then wdApp.Quit SaveChanges:=0
    Set wdDoc = Nothing
    Set wdApp = Nothing
    If Err.Number <> 0 Then
        GenerateWordAndPDFReport = "ERR: " & Err.Description
    End If
End Function

Public Function TestWordExport_Headless( _
    ByVal outDocx As String, _
    ByVal outPdf As String _
) As String
    Dim tplPath As String

    tplPath = ThisWorkbook.Path & _
        "\Northstar_Monthly_Report_Template.docx"
    TestWordExport_Headless = GenerateWordAndPDFReport( _
        tplPath, outDocx, outPdf, True)
End Function
