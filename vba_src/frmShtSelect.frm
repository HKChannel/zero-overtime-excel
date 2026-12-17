VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmShtSelect 
   Caption         =   "Merge Selected Sheets"
   ClientHeight    =   3940
   ClientLeft      =   70
   ClientTop       =   220
   ClientWidth     =   2160
   OleObjectBlob   =   "frmShtSelect.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmShtSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    Dim ws As Worksheet
    Me.lstSheets.Clear
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Name <> "Consolidated" Then
            Me.lstSheets.AddItem ws.Name
        End If
    Next ws
    Me.chkSelectAll.Value = True
End Sub

Private Sub chkSelectAll_Click()
    Dim i As Long
    For i = 0 To Me.lstSheets.ListCount - 1
        Me.lstSheets.Selected(i) = Me.chkSelectAll.Value
    Next i
End Sub

Private Sub cmdMerge_Click()
    Dim sel() As String
    Dim n As Long
    Dim i As Long
    Dim rowsAdded As Long
    n = 0
    For i = 0 To Me.lstSheets.ListCount - 1
        If Me.lstSheets.Selected(i) Then
            n = n + 1
            ReDim Preserve sel(1 To n)
            sel(n) = Me.lstSheets.List(i)
        End If
    Next i
    If n = 0 Then
        MsgBox "Select at least one sheet.", vbExclamation
        Exit Sub
    End If
    rowsAdded = MergeSheetsByNames(ActiveWorkbook, sel)
    MsgBox "Merged " & rowsAdded & " rows into Consolidated.", _
        vbInformation, "Sheet Merge"
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub


