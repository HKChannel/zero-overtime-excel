Attribute VB_Name = "mod02_VariablesAndLoops"
Option Explicit

Public Function TestDataTypes(ByVal rawVal As Double) As String
    Dim iVal As Integer
    Dim dVal As Double

    iVal = CInt(rawVal)
    dVal = rawVal
    TestDataTypes = "Int=" & CStr(iVal) & _
        "|Dbl=" & Format$(dVal, "0.0")
End Function

Public Sub RunDataTypesDemo()
    Dim ws As Worksheet
    Dim nCount As Long
    Dim dRate As Double
    Dim sRegion As String
    Dim bReady As Boolean
    Dim dtRun As Date
    Dim vFlex As Variant
    Dim rTarget As Range

    Set ws = ThisWorkbook.Worksheets("Data_Types_Lab")
    nCount = 2400
    dRate = 0.359
    sRegion = "Northeast"
    bReady = True
    dtRun = DateSerial(2026, 12, 31)
    vFlex = TestDataTypes(1.5)
    Set rTarget = ws.Range("C3:C9")

    With ws
        .Range("C3").Value = nCount
        .Range("C4").Value = dRate
        .Range("C5").Value = sRegion
        .Range("C6").Value = bReady
        .Range("C7").Value = dtRun
        .Range("C8").Value = vFlex
        .Range("C9").Value = rTarget.Address(False, False)
    End With
End Sub

Public Function HighlightOverdueOrders() As Long
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim dataArr As Variant
    Dim hitRng As Range
    Dim r As Long
    Dim hitCount As Long

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Cleanup

    Set ws = ThisWorkbook.Worksheets("Object_Drill")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then GoTo Cleanup

    dataArr = ws.Range("A2:I" & lastRow).Value
    hitCount = 0

    For r = 1 To UBound(dataArr, 1)
        If Trim$(CStr(dataArr(r, 8))) = "Overdue" And _
           Val(dataArr(r, 9)) > 30 Then
            hitCount = hitCount + 1
            If hitRng Is Nothing Then
                Set hitRng = ws.Range( _
                    "A" & (r + 1) & ":I" & (r + 1))
            Else
                Set hitRng = Union(hitRng, _
                    ws.Range("A" & (r + 1) & ":I" & (r + 1)))
            End If
        End If
    Next r

    If Not hitRng Is Nothing Then
        With hitRng
            .Interior.Color = RGB(252, 228, 214)
            .Font.Color = RGB(156, 0, 6)
            .Font.Bold = True
        End With
    End If

    ws.Range("L2").Value = hitCount
    HighlightOverdueOrders = hitCount

Cleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Function

Public Function BatchCleanupOptimized( _
    Optional ByVal UseOpt As Boolean = True _
) As Double
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim t0 As Double
    Dim r As Long
    Dim inArr As Variant
    Dim outArr() As String
    Dim daysDue As Long
    Dim tierText As String

    t0 = Timer
    Set ws = ThisWorkbook.Worksheets("Object_Drill")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        BatchCleanupOptimized = 0#
        Exit Function
    End If

    On Error GoTo Cleanup
    If UseOpt Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual

        inArr = ws.Range("H2:I" & lastRow).Value
        ReDim outArr(1 To UBound(inArr, 1), 1 To 1)
        For r = 1 To UBound(inArr, 1)
            daysDue = CLng(Val(inArr(r, 2)))
            Select Case daysDue
                Case Is > 30
                    tierText = "Priority"
                Case 15 To 30
                    tierText = "Standard"
                Case Else
                    tierText = "Watch"
            End Select
            outArr(r, 1) = tierText
        Next r
        ws.Range("J2:J" & lastRow).Value = outArr
    Else
        For r = 2 To lastRow
            daysDue = CLng(Val(ws.Cells(r, 9).Value))
            Select Case daysDue
                Case Is > 30
                    tierText = "Priority"
                Case 15 To 30
                    tierText = "Standard"
                Case Else
                    tierText = "Watch"
            End Select
            ws.Cells(r, 10).Value = tierText
        Next r
    End If

    BatchCleanupOptimized = Round(Timer - t0, 4)

Cleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Function
