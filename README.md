Sub CATMain()
    On Error Resume Next
    If CATIA.Documents.Count = 0 Then
        MsgBox "No open document found in CATIA.", vbExclamation, "Sheet Update"
        Exit Sub
    End If
    Dim doc As Object
    Set doc = CATIA.ActiveDocument
    ' If the active document is not a drawing, find the first open DrawingDocument
    If TypeName(doc) <> "DrawingDocument" Then
        Set doc = Nothing
        Dim i As Integer
        For i = 1 To CATIA.Documents.Count
            If TypeName(CATIA.Documents.Item(i)) = "DrawingDocument" Then
                Set doc = CATIA.Documents.Item(i)
                Exit For
            End If
        Next
    End If
    If doc Is Nothing Then
        MsgBox "Please open the CATDrawing file first.", vbExclamation, "Sheet Update"
        Exit Sub
    End If
    doc.Update
    MsgBox "Update completed (" & doc.Sheets.Count & " sheets).", vbInformation, "Sheet Update"
End Sub
