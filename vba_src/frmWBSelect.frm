VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWBSelect 
   Caption         =   "Merge Branch Workbooks"
   ClientHeight    =   4440
   ClientLeft      =   60
   ClientTop       =   230
   ClientWidth     =   2520
   OleObjectBlob   =   "frmWBSelect.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWBSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    Me.txtFilter.Value = "NE*"
    Me.lstFiles.Clear
End Sub

Private Sub cmdAddFiles_Click()
    Dim fd As FileDialog
    Dim item As Variant
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Monthly Branch Workbooks"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Excel Workbooks", "*.xlsx"
        If .Show = -1 Then
            Me.lstFiles.Clear
            For Each item In .SelectedItems
                Me.lstFiles.AddItem CStr(item)
            Next item
        End If
    End With
End Sub

Private Sub cmdMerge_Click()
    Dim files() As String
    Dim n As Long
    Dim i As Long
    Dim rowsMerged As Long
    n = Me.lstFiles.ListCount
    If n = 0 Then
        MsgBox "Add one or more workbooks first.", vbExclamation
        Exit Sub
    End If
    ReDim files(1 To n)
    For i = 0 To n - 1
        files(i + 1) = Me.lstFiles.List(i)
    Next i
    rowsMerged = MergeWorkbooksWithFilter( _
        files, Me.txtFilter.Value, ThisWorkbook)
    MsgBox "Merged " & rowsMerged & " rows from " & n & _
        " file(s).", vbInformation, "Multi-File Merge"
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub


