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

Public Function VT_BandAllTables(ByVal doc As Object, ByVal scheme As String) As Long
    Dim tables As Object, names As Variant, i As Long, table As Object
    Dim cells As Variant, j As Long, cell As Object, cellName As String
    Dim rowNumber As Long, k As Long, ch As String, color As Long, ink As Long
    Dim enum As Object, para As Object, cursor As Object, count As Long
    If scheme <> "yellow" And scheme <> "gray" And scheme <> "black" And scheme <> "none" Then
        Err.Raise 1201, "VistaType", "Unknown table color scheme: " & scheme
    End If
    tables = doc.getTextTables()
    names = tables.getElementNames()
    For i = LBound(names) To UBound(names)
        table = tables.getByName(CStr(names(i)))
        cells = table.getCellNames()
        For j = LBound(cells) To UBound(cells)
            cellName = CStr(cells(j))
            rowNumber = 0
            For k = 1 To Len(cellName)
                ch = Mid(cellName, k, 1)
                If ch >= "0" And ch <= "9" Then rowNumber = rowNumber * 10 + Val(ch)
            Next k
            ink = -1
            Select Case scheme
                Case "none": color = -1
                Case "yellow"
                    If rowNumber = 1 Or rowNumber Mod 2 = 0 Then color = &HFFFF5B Else color = &HFFFFFF
                Case "gray"
                    If rowNumber = 1 Then
                        color = &HBFBFBF
                    ElseIf rowNumber Mod 2 = 0 Then
                        color = &HD2D2D2
                    Else
                        color = &HFFFFFF
                    End If
                Case "black"
                    If rowNumber = 1 Or rowNumber Mod 2 = 1 Then color = &H000000: ink = &HFFFF00 Else color = &HFFFF5B: ink = &H000000
            End Select
            cell = table.getCellByName(cellName)
            cell.setPropertyValue("BackColor", color)
            If ink <> -1 Then
                enum = cell.createEnumeration()
                Do While enum.hasMoreElements()
                    para = enum.nextElement()
                    If para.supportsService("com.sun.star.text.Paragraph") Then
                        cursor = para.getText().createTextCursorByRange(para)
                        cursor.setPropertyValue("CharColor", ink)
                    End If
                Loop
            End If
            count = count + 1
        Next j
    Next i
    VT_BandAllTables = count
End Function

Public Function VT_RepeatTableHeaders(ByVal doc As Object) As Long
    Dim tables As Object, names As Variant, i As Long, table As Object, count As Long
    tables = doc.getTextTables()
    names = tables.getElementNames()
    For i = LBound(names) To UBound(names)
        table = tables.getByName(CStr(names(i)))
        If VistaTypeCore.Module1.VT_HasProperty(table, "RepeatHeadline") Then
            On Error Resume Next
            table.setPropertyValue("RepeatHeadline", True)
            If Err = 0 Then count = count + 1
            Err.Clear
            On Error GoTo 0
        End If
        If VistaTypeCore.Module1.VT_HasProperty(table, "HeaderRowCount") Then
            On Error Resume Next
            table.setPropertyValue("HeaderRowCount", 1)
            Err.Clear
            On Error GoTo 0
        End If
    Next i
    VT_RepeatTableHeaders = count
End Function

Public Function VT_InspectLargePrintSettings(ByVal doc As Object) As String
    Dim styles As Object, normal As Object, pageStyles As Object, view As Object
    Dim pageName As String, page As Object, message As String
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    If styles.hasByName("Standard") Then
        normal = styles.getByName("Standard")
    Else
        normal = styles.getByName("Default Paragraph Style")
    End If
    view = doc.getCurrentController().getViewCursor()
    pageName = CStr(view.getPropertyValue("PageStyleName"))
    pageStyles = doc.getStyleFamilies().getByName("PageStyles")
    page = pageStyles.getByName(pageName)
    message = "Default font: " & CStr(normal.getPropertyValue("CharFontName")) & Chr(10)
    message = message & "Default size: " & CStr(normal.getPropertyValue("CharHeight")) & " pt" & Chr(10)
    message = message & "Page style: " & pageName & Chr(10)
    message = message & "Page width: " & Format(page.getPropertyValue("Width") / 2540, "0.00") & " in" & Chr(10)
    message = message & "Page height: " & Format(page.getPropertyValue("Height") / 2540, "0.00") & " in"
    VT_InspectLargePrintSettings = message
End Function

Public Function VT_InsertCountedFillLine(ByVal doc As Object, Optional ByVal characterCount As Long = 40) As Long
    Dim cursor As Object, value As String
    If characterCount < 1 Or characterCount > 500 Then Err.Raise 1202, "VistaType", "Fill-in line length must be between 1 and 500."
    cursor = doc.getCurrentController().getViewCursor()
    cursor.collapseToEnd()
    doc.getText().insertControlCharacter(cursor, 0, False)
    value = String(characterCount, "_")
    cursor.setString(value)
    cursor.goLeft(characterCount, True)
    cursor.CharUnderline = 1
    VT_InsertCountedFillLine = characterCount
End Function
