Attribute VB_Name = "mod06_CustomUDFs"
Option Explicit

Private Const API_KEY_PLACEHOLDER As String = "YOUR_API_KEY_HERE"

Private Function ResolveImageFolder( _
    Optional ByVal imgDir As String = "" _
) As String
    Dim candidate As String

    If Len(Trim$(imgDir)) > 0 Then
        ResolveImageFolder = Trim$(imgDir)
        Exit Function
    End If

    candidate = ThisWorkbook.Path & "\product_images"
    If Len(Dir$(candidate & "\*.png")) > 0 Then
        ResolveImageFolder = candidate
    Else
        ResolveImageFolder = ThisWorkbook.Path & _
            "\..\starter\product_images"
    End If
End Function

Public Function IMAGELOOKUP( _
    ByVal skuCode As String, _
    Optional ByVal imgDir As String = "" _
) As String
    Dim folder As String
    Dim fp As String
    Dim cleanSku As String

    cleanSku = Trim$(skuCode)
    If Len(cleanSku) = 0 Then
        IMAGELOOKUP = "IMG_MISSING"
        Exit Function
    End If

    folder = ResolveImageFolder(imgDir)
    fp = folder & "\" & cleanSku & ".png"
    If Len(Dir$(fp)) > 0 Then
        IMAGELOOKUP = "IMG_OK: " & cleanSku & ".png"
    Else
        IMAGELOOKUP = "IMG_MISSING"
    End If
End Function

Public Function RefreshCatalogImages() As Long
    Dim ws As Worksheet
    Dim shp As Shape
    Dim lastRow As Long
    Dim r As Long
    Dim sku As String
    Dim folder As String
    Dim imgPath As String
    Dim targetCell As Range
    Dim i As Long
    Dim cnt As Long

    Set ws = ThisWorkbook.Worksheets("Product_Catalog")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    folder = ResolveImageFolder()

    For i = ws.Shapes.Count To 1 Step -1
        Set shp = ws.Shapes(i)
        If Left$(shp.Name, 4) = "SKU_" Then shp.Delete
    Next i

    cnt = 0
    For r = 2 To lastRow
        sku = Trim$(CStr(ws.Cells(r, 1).Value))
        imgPath = folder & "\" & sku & ".png"
        If Len(Dir$(imgPath)) > 0 Then
            Set targetCell = ws.Cells(r, 6)
            ws.Rows(r).RowHeight = 40
            Set shp = ws.Shapes.AddPicture( _
                Filename:=imgPath, _
                LinkToFile:=False, _
                SaveWithDocument:=True, _
                Left:=targetCell.Left + 4, _
                Top:=targetCell.Top + 2, _
                Width:=36, _
                Height:=36)
            shp.Name = "SKU_" & sku
            cnt = cnt + 1
        End If
    Next r

    RefreshCatalogImages = cnt
End Function

Public Function ExtractJsonField( _
    ByVal jsonText As String, _
    ByVal keyName As String _
) As String
    Dim pat As String
    Dim kPos As Long
    Dim cPos As Long
    Dim q1 As Long
    Dim q2 As Long

    pat = """" & keyName & """"
    kPos = InStr(1, jsonText, pat, vbTextCompare)
    If kPos = 0 Then Exit Function

    cPos = InStr(kPos + Len(pat), jsonText, ":")
    If cPos = 0 Then Exit Function

    q1 = InStr(cPos + 1, jsonText, """")
    If q1 = 0 Then Exit Function

    q2 = InStr(q1 + 1, jsonText, """")
    If q2 = 0 Then Exit Function

    ExtractJsonField = Mid$(jsonText, q1 + 1, q2 - q1 - 1)
End Function

Public Function AskAI_Extract( _
    ByVal sourceText As String, _
    ByVal instruction As String, _
    Optional ByVal useMock As Boolean = False _
) As String
    Dim http As Object
    Dim apiKey As String
    Dim bodyJson As String
    Dim mockJson As String
    Dim respText As String

    If useMock Then
        mockJson = "{""result"":""Keywords: freight delay, " & _
            "Boston branch, expedited reorder""}"
        AskAI_Extract = ExtractJsonField(mockJson, "result")
        Exit Function
    End If

    apiKey = Trim$(CStr(ThisWorkbook.Worksheets( _
        "AI_Prompt_Sheet").Range("B2").Value))
    If Len(apiKey) = 0 Or apiKey = API_KEY_PLACEHOLDER Then
        AskAI_Extract = "ERR_SET_API_KEY"
        Exit Function
    End If

    On Error GoTo ErrHandler
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "POST", "https://api.example.com/v1/extract", False
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "Authorization", "Bearer " & apiKey
    bodyJson = "{""instruction"":""" & instruction & _
        """,""input"":""" & sourceText & """}"
    http.send bodyJson
    respText = CStr(http.responseText)
    AskAI_Extract = ExtractJsonField(respText, "result")
    Exit Function

ErrHandler:
    AskAI_Extract = "ERR_HTTP_" & Err.Number
End Function

Public Function TestUDFs_Headless() As String
    Dim lu As String
    Dim picCnt As Long
    Dim aiOut As String

    lu = IMAGELOOKUP("ITM-101")
    picCnt = RefreshCatalogImages()
    aiOut = AskAI_Extract( _
        "Delayed freight shipment from Boston", "Keywords", True)
    TestUDFs_Headless = "OK|lookup=" & lu & _
        "|imgs=" & picCnt & "|ai=" & aiOut
End Function
