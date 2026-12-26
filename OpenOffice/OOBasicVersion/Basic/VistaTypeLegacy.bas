Option Explicit

' Behavioral adapters for selected legacy VBA routines in legacy_ports.py.

Public Function VT_RefreshDocument(ByVal doc As Object) As Long
    Dim fields As Object, indexes As Object, i As Long, count As Long
    On Error Resume Next
    fields = doc.getTextFields()
    fields.refresh()
    indexes = doc.getDocumentIndexes()
    For i = 0 To indexes.getCount() - 1
        indexes.getByIndex(i).update()
        count = count + 1
    Next i
    On Error GoTo 0
    VT_RefreshDocument = count
End Function

Public Function VT_ToggleKeepLinesTogether(ByVal paragraph As Object) As Boolean
    Dim keep As Boolean
    keep = CBool(paragraph.getPropertyValue("ParaSplit"))
    paragraph.setPropertyValue("ParaSplit", Not keep)
    VT_ToggleKeepLinesTogether = keep
End Function

Public Function VT_TitleCaseText(ByVal value As String) As String
    Dim words As Variant, small As Variant, i As Long, word As String
    words = Split(LCase(value), " ")
    small = Array("a", "above", "after", "an", "and", "as", "at", "below", "but", "by", "down", "for", "from", "in", "into", "of", "off", "on", "onto", "or", "yet", "out", "over", "the", "to", "nor", "under", "up", "with", "is")
    For i = LBound(words) To UBound(words)
        word = CStr(words(i))
        If i = LBound(words) Or i = UBound(words) Or Not VT_IsSmallWord(word, small) Then
            If Len(word) > 0 Then words(i) = UCase(Left(word, 1)) & Mid(word, 2)
        End If
    Next i
    VT_TitleCaseText = Join(words, " ")
End Function

Private Function VT_IsSmallWord(ByVal word As String, ByVal small As Variant) As Boolean
    Dim i As Long
    For i = LBound(small) To UBound(small)
        If word = CStr(small(i)) Then VT_IsSmallWord = True: Exit Function
    Next i
    VT_IsSmallWord = False
End Function

Public Function VT_ApplyTitleCaseToCurrentParagraph(ByVal doc As Object) As Boolean
    Dim view As Object, cursor As Object, value As String, updated As String
    view = doc.getCurrentController().getViewCursor()
    cursor = view.getText().createTextCursorByRange(view)
    cursor.gotoStartOfParagraph(False)
    cursor.gotoEndOfParagraph(True)
    value = cursor.getString()
    updated = VT_TitleCaseText(value)
    If value <> updated Then cursor.setString(updated)
    VT_ApplyTitleCaseToCurrentParagraph = (value <> updated)
End Function

Public Function VT_SetImagesInline(ByVal doc As Object) As Long
    Dim graphics As Object, names As Variant, i As Long, graphic As Object, count As Long
    graphics = doc.getGraphicObjects()
    names = graphics.getElementNames()
    For i = LBound(names) To UBound(names)
        On Error Resume Next
        graphic = graphics.getByName(CStr(names(i)))
        graphic.setPropertyValue("AnchorType", com.sun.star.text.TextContentAnchorType.AS_CHARACTER)
        If VistaTypeCore.Module1.VT_HasProperty(graphic, "KeepRatio") Then graphic.setPropertyValue("KeepRatio", True)
        If Err = 0 Then count = count + 1
        Err.Clear
        On Error GoTo 0
    Next i
    VT_SetImagesInline = count
End Function

Public Function VT_ResizeImagesToPage(ByVal doc As Object, Optional ByVal maxWidthIn As Double = 6.9, Optional ByVal maxHeightIn As Double = 9.5) As Long
    Dim graphics As Object, names As Variant, i As Long, graphic As Object
    Dim w As Double, h As Double, scale As Double, count As Long
    graphics = doc.getGraphicObjects()
    names = graphics.getElementNames()
    For i = LBound(names) To UBound(names)
        On Error Resume Next
        graphic = graphics.getByName(CStr(names(i)))
        w = graphic.getPropertyValue("Width"): h = graphic.getPropertyValue("Height")
        If w > 0 And h > 0 Then
            scale = 1
            If maxWidthIn * 2540 / w < scale Then scale = maxWidthIn * 2540 / w
            If maxHeightIn * 2540 / h < scale Then scale = maxHeightIn * 2540 / h
            If scale < 1 Then
                graphic.setPropertyValue("Width", CLng(w * scale))
                graphic.setPropertyValue("Height", CLng(h * scale))
                count = count + 1
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next i
    VT_ResizeImagesToPage = count
End Function

Public Function VT_FillEmptyTableCells(ByVal doc As Object, Optional ByVal replacement As String = "—") As Long
    Dim tables As Object, tableNames As Variant, i As Long, table As Object
    Dim cells As Variant, j As Long, cell As Object, value As String, count As Long
    tables = doc.getTextTables()
    tableNames = tables.getElementNames()
    For i = LBound(tableNames) To UBound(tableNames)
        table = tables.getByName(CStr(tableNames(i)))
        cells = table.getCellNames()
        For j = LBound(cells) To UBound(cells)
            cell = table.getCellByName(CStr(cells(j)))
            value = Replace(Replace(cell.getString(), Chr(13), ""), Chr(10), "")
            If Len(Trim(value)) = 0 Then
                cell.setString(replacement)
                count = count + 1
            End If
        Next j
    Next i
    VT_FillEmptyTableCells = count
End Function
