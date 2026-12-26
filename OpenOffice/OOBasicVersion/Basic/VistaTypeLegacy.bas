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
    If UBound(names) >= LBound(names) Then
        For i = LBound(names) To UBound(names)
            On Error Resume Next
            graphic = graphics.getByName(CStr(names(i)))
            graphic.setPropertyValue("AnchorType", com.sun.star.text.TextContentAnchorType.AS_CHARACTER)
            If VistaTypeCore.Module1.VT_HasProperty(graphic, "KeepRatio") Then graphic.setPropertyValue("KeepRatio", True)
            If Err = 0 Then count = count + 1
            Err.Clear
            On Error GoTo 0
        Next i
    End If
    VT_SetImagesInline = count
End Function

Public Function VT_ResizeImagesToPage(ByVal doc As Object, Optional ByVal maxWidthIn As Double = 6.9, Optional ByVal maxHeightIn As Double = 9.5) As Long
    Dim graphics As Object, names As Variant, i As Long, graphic As Object
    Dim w As Double, h As Double, scale As Double, count As Long
    graphics = doc.getGraphicObjects()
    names = graphics.getElementNames()
    If UBound(names) >= LBound(names) Then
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
    End If
    VT_ResizeImagesToPage = count
End Function

Public Function VT_FillEmptyTableCells(ByVal doc As Object, Optional ByVal replacement As String = "—") As Long
    Dim tables As Object, tableNames As Variant, i As Long, table As Object
    Dim cells As Variant, j As Long, cell As Object, value As String, count As Long
    tables = doc.getTextTables()
    tableNames = tables.getElementNames()
    If UBound(tableNames) >= LBound(tableNames) Then
        For i = LBound(tableNames) To UBound(tableNames)
            table = tables.getByName(CStr(tableNames(i)))
            cells = table.getCellNames()
            If UBound(cells) >= LBound(cells) Then
                For j = LBound(cells) To UBound(cells)
                    cell = table.getCellByName(CStr(cells(j)))
                    value = Replace(Replace(cell.getString(), Chr(13), ""), Chr(10), "")
                    If Len(Trim(value)) = 0 Then
                        cell.setString(replacement)
                        count = count + 1
                    End If
                Next j
            End If
        Next i
    End If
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
    If UBound(names) >= LBound(names) Then
        For i = LBound(names) To UBound(names)
            table = tables.getByName(CStr(names(i)))
            cells = table.getCellNames()
            If UBound(cells) >= LBound(cells) Then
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
                            If rowNumber = 1 Or rowNumber Mod 2 = 1 Then
                                color = &H000000: ink = &HFFFF00
                            Else
                                color = &HFFFF5B: ink = &H000000
                            End If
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
            End If
        Next i
    End If
    VT_BandAllTables = count
End Function

Public Function VT_RepeatTableHeaders(ByVal doc As Object) As Long
    Dim tables As Object, names As Variant, i As Long, table As Object, count As Long
    tables = doc.getTextTables()
    names = tables.getElementNames()
    If UBound(names) >= LBound(names) Then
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
    End If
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

Public Function VT_ShowImageDescriptions(ByVal doc As Object) As Long
    Dim graphics As Object, names As Variant, i As Long, graphic As Object
    Dim description As String, anchor As Object, text As Object, cursor As Object, probe As Object
    Dim line As String, count As Long
    graphics = doc.getGraphicObjects()
    names = graphics.getElementNames()
    If UBound(names) >= LBound(names) Then
        For i = LBound(names) To UBound(names)
            On Error Resume Next
            graphic = graphics.getByName(CStr(names(i)))
            description = Trim(CStr(graphic.getPropertyValue("Description")))
            If description = "" Then description = Trim(CStr(graphic.getPropertyValue("Title")))
            If description <> "" Then
                line = "Image description: " & description
                anchor = graphic.getAnchor()
                text = anchor.getText()
                cursor = text.createTextCursorByRange(anchor)
                cursor.gotoEndOfParagraph(False)
                probe = text.createTextCursorByRange(cursor)
                If Not probe.gotoNextParagraph(False) Then
                    text.insertControlCharacter(cursor, 0, False)
                    text.insertString(cursor, line, False)
                    If doc.getStyleFamilies().getByName("ParagraphStyles").hasByName("Caption") Then cursor.setPropertyValue("ParaStyleName", "Caption")
                    count = count + 1
                Else
                    probe.gotoEndOfParagraph(True)
                    If probe.getString() <> line Then
                        text.insertControlCharacter(cursor, 0, False)
                        text.insertString(cursor, line, False)
                        If doc.getStyleFamilies().getByName("ParagraphStyles").hasByName("Caption") Then cursor.setPropertyValue("ParaStyleName", "Caption")
                        count = count + 1
                    End If
                End If
            End If
            Err.Clear
            On Error GoTo 0
        Next i
    End If
    VT_ShowImageDescriptions = count
End Function

Public Function VT_PrepareDocument(ByVal doc As Object, ByVal baseFontSize As Double) As String
    Dim pageStyles As Object, standard As Object, widthHmm As Long, heightHmm As Long
    Dim tables As Object, tableNames As Variant, table As Object, i As Long
    Dim stylesChanged As Long, paletteChanged As Long, cleaned As Long
    Dim banded As Long, headers As Long, pictures As Long, resized As Long
    Dim refreshed As Long, textFormatted As Long, result As String
    If baseFontSize < 12 Or baseFontSize > 72 Then Err.Raise 1401, "VistaType", "Base font size must be between 12 and 72 points."
    ' This preparation workflow deliberately does not assign page dimensions or margins.
    pageStyles = doc.getStyleFamilies().getByName("PageStyles")
    standard = pageStyles.getByName("Standard")
    widthHmm = VistaTypeCore.Module1.VT_GetTextWidthHmm(standard)
    heightHmm = standard.getPropertyValue("Height") - standard.getPropertyValue("TopMargin") - standard.getPropertyValue("BottomMargin")
    ' Normalize known publisher marker spellings; do not guess at ordinary page numbers.
    cleaned = VistaTypeCore.Module1.VT_ReplaceAll(doc, "$ppn", "$pg", False, True)
    cleaned = cleaned + VistaTypeCore.Module1.VT_ReplaceAll(doc, "$pn", "$pg", False, True)
    cleaned = cleaned + VistaTypeCore.Module1.VT_ReplaceAll(doc, "ppn", "$pg", False, True)
    stylesChanged = VistaTypePalette.Module1.VT_ApplyLargePrintStyles(doc, baseFontSize)
    paletteChanged = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, baseFontSize)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_CleanupMultipleSpaces(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_CollapseRepeatedUnderscores(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_RemoveTabsAtParagraphEdges(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_ReplaceNonbreakingSpaces(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_RemoveSpacesBeforePunctuation(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_RemoveParagraphEdgeSpaces(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_NormalizeLegacyHyphens(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_ExpandFractions(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_DeleteZeroWidthSpaces(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_ReplaceManualLineBreaks(doc)
    cleaned = cleaned + VistaTypeConversions.Module1.VT_ReplaceSquareBullets(doc)
    textFormatted = VT_ApplyLargePrintAcrossStories(doc, baseFontSize)
    tables = doc.getTextTables()
    tableNames = tables.getElementNames()
    banded = VT_BandAllTables(doc, "yellow")
    headers = VT_RepeatTableHeaders(doc)
    pictures = VT_ShowImageDescriptions(doc)
    resized = VT_ResizeImagesToPage(doc, widthHmm / 2540 - 0.05, heightHmm / 2540 - 0.25)
    If UBound(tableNames) >= LBound(tableNames) Then
        For i = LBound(tableNames) To UBound(tableNames)
            table = tables.getByName(CStr(tableNames(i)))
            On Error Resume Next
            If table.getPropertyValue("Width") > widthHmm Then table.setPropertyValue("HoriOrient", 6)
            Err.Clear
            On Error GoTo 0
        Next i
    End If
    refreshed = VT_RefreshDocument(doc)
    result = "Large-print preparation finished." & Chr(10)
    result = result & "Base font size: " & CStr(baseFontSize) & " pt" & Chr(10)
    result = result & "Page dimensions and margins: preserved" & Chr(10)
    result = result & "Styles updated: " & CStr(stylesChanged) & Chr(10)
    result = result & "Palette styles updated: " & CStr(paletteChanged) & Chr(10)
    result = result & "Text replacements: " & CStr(cleaned) & Chr(10)
    result = result & "Paragraphs formatted across document stories: " & CStr(textFormatted) & Chr(10)
    result = result & "Table cells banded: " & CStr(banded) & Chr(10)
    result = result & "Tables with repeat-header setting: " & CStr(headers) & Chr(10)
    result = result & "Image descriptions added: " & CStr(pictures) & Chr(10)
    result = result & "Images resized: " & CStr(resized) & Chr(10)
    result = result & "Field/index refresh count: " & CStr(refreshed) & Chr(10)
    result = result & "Page number candidates were not automatically tagged; inspect publisher page markers before printing."
    VT_PrepareDocument = result
End Function

Public Function VT_ApplyLargePrintTextStory(ByVal text As Object, ByVal baseFontSize As Double) As Long
    Dim enum As Object, element As Object, table As Object, cells As Variant
    Dim i As Long, paraText As Object, cursor As Object, count As Long
    On Error GoTo Finished
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        element = enum.nextElement()
        If element.supportsService("com.sun.star.text.Paragraph") Then
            paraText = element.getText()
            cursor = paraText.createTextCursorByRange(element)
            cursor.setPropertyValue("CharFontName", "Atkinson Hyperlegible Next")
            If CDbl(cursor.getPropertyValue("CharHeight")) > 0 And CDbl(cursor.getPropertyValue("CharHeight")) < baseFontSize Then cursor.setPropertyValue("CharHeight", baseFontSize)
            count = count + 1
        ElseIf element.supportsService("com.sun.star.text.TextTable") Then
            table = element
            cells = table.getCellNames()
            For i = LBound(cells) To UBound(cells)
                count = count + VT_ApplyLargePrintTextStory(table.getCellByName(CStr(cells(i))), baseFontSize)
            Next i
        End If
    Loop
Finished:
    VT_ApplyLargePrintTextStory = count
End Function

Public Function VT_ApplyLargePrintAcrossStories(ByVal doc As Object, ByVal baseFontSize As Double) As Long
    Dim count As Long, pages As Object, pageNames As Variant, i As Long, style As Object
    Dim frames As Object, frameNames As Variant, footnotes As Object, j As Long
    count = VT_ApplyLargePrintTextStory(doc.getText(), baseFontSize)
    On Error Resume Next
    pages = doc.getStyleFamilies().getByName("PageStyles")
    pageNames = pages.getElementNames()
    For i = LBound(pageNames) To UBound(pageNames)
        style = pages.getByName(CStr(pageNames(i)))
        If VistaTypeCore.Module1.VT_HasProperty(style, "HeaderText") Then count = count + VT_ApplyLargePrintTextStory(style.getPropertyValue("HeaderText"), baseFontSize)
        If VistaTypeCore.Module1.VT_HasProperty(style, "HeaderTextLeft") Then count = count + VT_ApplyLargePrintTextStory(style.getPropertyValue("HeaderTextLeft"), baseFontSize)
        If VistaTypeCore.Module1.VT_HasProperty(style, "HeaderTextFirst") Then count = count + VT_ApplyLargePrintTextStory(style.getPropertyValue("HeaderTextFirst"), baseFontSize)
        If VistaTypeCore.Module1.VT_HasProperty(style, "FooterText") Then count = count + VT_ApplyLargePrintTextStory(style.getPropertyValue("FooterText"), baseFontSize)
        If VistaTypeCore.Module1.VT_HasProperty(style, "FooterTextLeft") Then count = count + VT_ApplyLargePrintTextStory(style.getPropertyValue("FooterTextLeft"), baseFontSize)
        If VistaTypeCore.Module1.VT_HasProperty(style, "FooterTextFirst") Then count = count + VT_ApplyLargePrintTextStory(style.getPropertyValue("FooterTextFirst"), baseFontSize)
    Next i
    frames = doc.getTextFrames()
    frameNames = frames.getElementNames()
    For i = LBound(frameNames) To UBound(frameNames)
        count = count + VT_ApplyLargePrintTextStory(frames.getByName(CStr(frameNames(i))), baseFontSize)
    Next i
    footnotes = doc.getFootnotes()
    For j = 0 To footnotes.getCount() - 1
        count = count + VT_ApplyLargePrintTextStory(footnotes.getByIndex(j), baseFontSize)
    Next j
    footnotes = doc.getEndnotes()
    For j = 0 To footnotes.getCount() - 1
        count = count + VT_ApplyLargePrintTextStory(footnotes.getByIndex(j), baseFontSize)
    Next j
    Err.Clear
    On Error GoTo 0
    VT_ApplyLargePrintAcrossStories = count
End Function

Public Function VT_CursorAfterTable(ByVal doc As Object, ByVal table As Object) As Object
    Dim text As Object, enum As Object, element As Object, found As Boolean, cursor As Object
    text = doc.getText()
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        element = enum.nextElement()
        If found And element.supportsService("com.sun.star.text.Paragraph") Then
            cursor = text.createTextCursorByRange(element.getStart())
            VT_CursorAfterTable = cursor
            Exit Function
        End If
        If element.supportsService("com.sun.star.text.TextTable") Then
            If CStr(element.getName()) = CStr(table.getName()) Then found = True
        End If
    Loop
    Err.Raise 1501, "VistaType", "Could not find a following body paragraph for this table."
End Function

Public Function VT_TransposeWriterTable(ByVal doc As Object, ByVal table As Object) As Boolean
    Dim rows As Long, cols As Long, cells As Variant, values As Variant
    Dim r As Long, c As Long, cursor As Object, text As Object, destination As Object
    rows = table.Rows.getCount()
    cols = table.Columns.getCount()
    If rows < 1 Or cols < 1 Then Err.Raise 1502, "VistaType", "Cannot transpose an empty table."
    cells = table.getCellNames()
    If UBound(cells) - LBound(cells) + 1 <> rows * cols Then Err.Raise 1503, "VistaType", "Merged or irregular tables cannot be transposed."
    ReDim values(0 To rows - 1, 0 To cols - 1)
    For r = 0 To rows - 1
        For c = 0 To cols - 1
            values(r, c) = table.getCellByPosition(c, r).getString()
        Next c
    Next r
    text = doc.getText()
    cursor = VT_CursorAfterTable(doc, table)
    destination = doc.createInstance("com.sun.star.text.TextTable")
    destination.initialize(cols, rows)
    On Error GoTo Failed
    text.insertTextContent(cursor, destination, False)
    For r = 0 To rows - 1
        For c = 0 To cols - 1
            destination.getCellByPosition(r, c).setString(CStr(values(r, c)))
        Next c
    Next r
    table.dispose()
    VT_TransposeWriterTable = True
    Exit Function
Failed:
    On Error Resume Next
    destination.dispose()
    On Error GoTo 0
    Err.Raise 1504, "VistaType", "Table transpose failed before the source table could be replaced: " & Error$
End Function

Public Function VT_TransposeFirstWriterTable(ByVal doc As Object) As Long
    Dim tables As Object, names As Variant, table As Object
    tables = doc.getTextTables()
    names = tables.getElementNames()
    If UBound(names) < LBound(names) Then VT_TransposeFirstWriterTable = 0: Exit Function
    table = tables.getByName(CStr(names(LBound(names))))
    If VT_TransposeWriterTable(doc, table) Then VT_TransposeFirstWriterTable = 1
End Function

Public Function VT_ConvertWriterTableToAccessibleList(ByVal doc As Object, ByVal table As Object, Optional ByVal separator As String = " — ") As Long
    Dim rows As Long, cols As Long, cells As Variant, values As Variant
    Dim r As Long, c As Long, value As String, line As String, count As Long
    Dim text As Object, cursor As Object
    If separator <> " — " And separator <> "; " And separator <> " | " Then Err.Raise 1510, "VistaType", "Unsupported cell separator."
    rows = table.Rows.getCount()
    cols = table.Columns.getCount()
    cells = table.getCellNames()
    If rows < 1 Or cols < 1 Or UBound(cells) - LBound(cells) + 1 <> rows * cols Then Err.Raise 1511, "VistaType", "Merged or irregular tables cannot be converted."
    ReDim values(0 To rows - 1)
    For r = 0 To rows - 1
        line = ""
        For c = 0 To cols - 1
            value = Trim(CStr(table.getCellByPosition(c, r).getString()))
            If value <> "" Then
                If line <> "" Then line = line & separator
                line = line & value
            End If
        Next c
        values(r) = line
        If line <> "" Then count = count + 1
    Next r
    If count = 0 Then VT_ConvertWriterTableToAccessibleList = 0: Exit Function
    text = doc.getText()
    cursor = VT_CursorAfterTable(doc, table)
    For r = 0 To rows - 1
        If CStr(values(r)) <> "" Then
            text.insertString(cursor, CStr(values(r)), False)
            text.insertControlCharacter(cursor, 0, False)
        End If
    Next r
    table.dispose()
    VT_ConvertWriterTableToAccessibleList = count
End Function

Public Function VT_ConvertHorizontalTablesToParagraphs(ByVal doc As Object) As Long
    Dim tables As Object, names As Variant, i As Long, table As Object
    Dim rows As Long, cols As Long, cells As Variant, count As Long
    tables = doc.getTextTables()
    names = tables.getElementNames()
    If UBound(names) < LBound(names) Then VT_ConvertHorizontalTablesToParagraphs = 0: Exit Function
    For i = LBound(names) To UBound(names)
        On Error Resume Next
        table = tables.getByName(CStr(names(i)))
        rows = table.Rows.getCount()
        cols = table.Columns.getCount()
        cells = table.getCellNames()
        If rows = 1 And cols > 1 And UBound(cells) - LBound(cells) + 1 = cols Then
            If VT_ConvertWriterTableToAccessibleList(doc, table, " — ") > 0 Then count = count + 1
        End If
        Err.Clear
        On Error GoTo 0
    Next i
    VT_ConvertHorizontalTablesToParagraphs = count
End Function

Public Function VT_GetCurrentWriterTable(ByVal doc As Object) As Object
    Dim table As Object, view As Object
    view = doc.getCurrentController().getViewCursor()
    table = view.getPropertyValue("TextTable")
    If IsNull(table) Then Err.Raise 1520, "VistaType", "Place the cursor inside a table first."
    VT_GetCurrentWriterTable = table
End Function


' Hyperlink adapters. Writer exposes hyperlinks as character portions with
' HyperLinkURL; operations are paragraph/story scoped and preserve labels
' unless the selected operation explicitly replaces them with target URLs.
Private Function VT_ClearHyperlink(ByVal cursor As Object)
    On Error Resume Next
    cursor.setPropertyValue("HyperLinkURL", "")
    cursor.setPropertyValue("HyperLinkName", "")
    cursor.setPropertyValue("HyperLinkTarget", "")
    If cursor.getPropertyValue("CharStyleName") = "Internet Link" Or cursor.getPropertyValue("CharStyleName") = "Visited Internet Link" Then
        cursor.setPropertyValue("CharStyleName", "Default Character Style")
    End If
    On Error GoTo 0
End Function

Private Function VT_ProcessHyperlinksInText(ByVal text As Object, ByVal mode As String) As Long
    Dim paragraphs As Object, paragraph As Object, portions As Object, portion As Object
    Dim targets() As Variant, urls() As String, n As Long, i As Long, url As String
    Dim cursor As Object, label As String, changed As Long, cells As Variant, j As Long, cell As Object
    On Error GoTo Finished
    paragraphs = text.createEnumeration()
    Do While paragraphs.hasMoreElements()
        paragraph = paragraphs.nextElement()
        If paragraph.supportsService("com.sun.star.text.TextTable") Then
            cells = paragraph.getCellNames()
            For j = LBound(cells) To UBound(cells)
                cell = paragraph.getCellByName(CStr(cells(j)))
                changed = changed + VT_ProcessHyperlinksInText(cell, mode)
            Next j
        ElseIf paragraph.supportsService("com.sun.star.text.Paragraph") Then
            n = 0
            portions = paragraph.createEnumeration()
            Do While portions.hasMoreElements()
                portion = portions.nextElement()
                url = ""
                On Error Resume Next
                url = CStr(portion.getPropertyValue("HyperLinkURL"))
                On Error GoTo Finished
                If url <> "" Then
                    ReDim Preserve targets(n)
                    ReDim Preserve urls(n)
                    targets(n) = portion
                    urls(n) = url
                    n = n + 1
                End If
            Loop
            For i = n - 1 To 0 Step -1
                portion = targets(i)
                url = urls(i)
                cursor = text.createTextCursorByRange(portion.getStart())
                cursor.gotoRange(portion.getEnd(), True)
                Select Case mode
                    Case "labels"
                        If Left(url, 1) <> "#" Then
                            cursor.setString(Replace(url, "mailto:", "", 1, -1, 1))
                        End If
                        VT_ClearHyperlink(cursor)
                    Case "addresses"
                        label = url
                        If LCase(Left(label, 7)) = "mailto:" Then label = Mid(label, 8)
                        cursor.setString(label)
                        cursor.setPropertyValue("HyperLinkURL", url)
                    Case "remove"
                        VT_ClearHyperlink(cursor)
                        On Error Resume Next
                        cursor.setPropertyValue("CharUnderline", 0)
                        cursor.setPropertyValue("CharColor", -1)
                        On Error GoTo Finished
                End Select
                changed = changed + 1
            Next i
        End If
    Loop
Finished:
    VT_ProcessHyperlinksInText = changed
End Function

Public Function VT_ConvertHyperlinksToText(ByVal doc As Object) As Long
    Dim changed As Long
    changed = VT_ProcessHyperlinksInText(doc.getText(), "labels")
    VT_ConvertHyperlinksToText = changed
End Function

Public Function VT_ConvertHyperlinksToAddresses(ByVal doc As Object) As Long
    VT_ConvertHyperlinksToAddresses = VT_ProcessHyperlinksInText(doc.getText(), "addresses")
End Function

Public Function VT_RemoveHyperlinkFormatting(ByVal doc As Object) As Long
    Dim changed As Long, styles As Object, style As Object
    changed = VT_ProcessHyperlinksInText(doc.getText(), "remove")
    On Error Resume Next
    styles = doc.getStyleFamilies().getByName("CharacterStyles")
    If styles.hasByName("Internet Link") Then
        style = styles.getByName("Internet Link")
        style.setPropertyValue("CharUnderline", 0)
        style.setPropertyValue("CharColor", -1)
        changed = changed + 1
    End If
    If styles.hasByName("Visited Internet Link") Then
        style = styles.getByName("Visited Internet Link")
        style.setPropertyValue("CharUnderline", 0)
        style.setPropertyValue("CharColor", -1)
        changed = changed + 1
    End If
    If styles.hasByName("Internet link") Then
        style = styles.getByName("Internet link")
        style.setPropertyValue("CharUnderline", 0)
        style.setPropertyValue("CharColor", -1)
        changed = changed + 1
    End If
    On Error GoTo 0
    VT_RemoveHyperlinkFormatting = changed
End Function


' -------------------------------------------------------------------------
' TOC and reference-page operations ported from conversions.py/page_layout.py.
' -------------------------------------------------------------------------
Private Function VT_ReplaceLiteral(ByVal value As String, ByVal source As String, ByVal target As String) As String
    VT_ReplaceLiteral = Replace(value, source, target, 1, -1, 0)
End Function

Private Function VT_CleanTocValue(ByVal value As String) As String
    Dim marks As String, i As Long, ch As String
    value = VT_ReplaceLiteral(value, ChrW(&H2666), "")
    value = VT_ReplaceLiteral(value, "*", "")
    value = VT_ReplaceLiteral(value, ChrW(&H2026), "")
    value = VT_ReplaceLiteral(value, ChrW(&HAD), "")
    value = VT_ReplaceLiteral(value, ChrW(&H200B), "")
    value = VT_ReplaceLiteral(value, ChrW(&H200C), "")
    value = VT_ReplaceLiteral(value, ChrW(&H200D), "")
    value = VT_ReplaceLiteral(value, ChrW(&H2013), "-")
    value = VT_ReplaceLiteral(value, ChrW(&H2014), "-")
    value = VT_ReplaceLiteral(value, ChrW(&HB7), "")
    value = VT_ReplaceLiteral(value, ChrW(&HFB01), "fi")
    value = VT_ReplaceLiteral(value, ChrW(&HFB02), "fl")
    value = VT_ReplaceLiteral(value, ChrW(&H9), " ")
    value = VT_ReplaceLiteral(value, ChrW(&HA0), " ")
    marks = ChrW(&H2022) & ChrW(&H2023) & ChrW(&H25AA) & ChrW(&H25E6) & ChrW(&H25CF) & ChrW(&H25CB) & ChrW(&HF0B7)
    For i = 1 To Len(marks)
        value = VT_ReplaceLiteral(value, Mid(marks, i, 1), "")
    Next i
    Do While InStr(value, "  ") > 0
        value = Replace(value, "  ", " ")
    Loop
    VT_CleanTocValue = Trim(value)
End Function

Private Function VT_IsRomanPage(ByVal value As String) As Boolean
    Dim i As Long, ch As String, upperValue As String, total As Long
    Dim currentValue As Long, nextValue As Long, tens As Variant, ones As Variant, canonical As String
    value = Trim(value)
    If Len(value) = 0 Or Len(value) > 10 Then Exit Function
    If value <> UCase(value) And value <> LCase(value) Then Exit Function
    upperValue = UCase(value)
    For i = 1 To Len(upperValue)
        ch = Mid(upperValue, i, 1)
        Select Case ch
            Case "I": currentValue = 1
            Case "V": currentValue = 5
            Case "X": currentValue = 10
            Case "L": currentValue = 50
            Case "C": currentValue = 100
            Case Else: Exit Function
        End Select
        nextValue = 0
        If i < Len(upperValue) Then
            Select Case Mid(upperValue, i + 1, 1)
                Case "I": nextValue = 1
                Case "V": nextValue = 5
                Case "X": nextValue = 10
                Case "L": nextValue = 50
                Case "C": nextValue = 100
            End Select
        End If
        If currentValue < nextValue Then total = total - currentValue Else total = total + currentValue
    Next i
    If total < 1 Or total > 99 Then Exit Function
    tens = Array("", "X", "XX", "XXX", "XL", "L", "LX", "LXX", "LXXX", "XC")
    ones = Array("", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX")
    canonical = CStr(tens(Int(total / 10))) & CStr(ones(total Mod 10))
    VT_IsRomanPage = (canonical = upperValue)
End Function

Private Function VT_IsPageSegment(ByVal value As String) As Boolean
    Dim i As Long, ch As String, digits As Long, letters As Long, phase As Long
    If Len(value) = 0 Then Exit Function
    For i = 1 To Len(value)
        ch = Mid(value, i, 1)
        If ch >= "0" And ch <= "9" Then
            If phase = 2 Then Exit Function
            digits = digits + 1: phase = 1
        ElseIf (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Then
            If phase = 1 Then phase = 2
            letters = letters + 1
        Else
            Exit Function
        End If
    Next i
    ' Supported forms: digits, letters, letters+digits, letters+digits+letters,
    ' or digits+letters. Hyphenated pairs are checked by the caller.
    VT_IsPageSegment = (digits = 0 And letters > 0) Or _
        (digits > 0 And (phase = 1 Or phase = 2) And _
        ((phase = 1 And letters > 0) Or (phase = 2 And letters > 0) Or letters = 0))
End Function

Private Function VT_IsPageToken(ByVal value As String) As Boolean
    Dim dash As Long, leftPart As String, rightPart As String
    value = Trim(value)
    If value = "" Or Len(value) > 30 Then Exit Function
    If VT_IsRomanPage(value) Then VT_IsPageToken = True: Exit Function
    dash = InStr(value, "-")
    If dash = 0 Then
        VT_IsPageToken = VT_IsPageSegment(value)
    Else
        If dash = 1 Or dash = Len(value) Or InStr(dash + 1, value, "-") > 0 Then Exit Function
        leftPart = Left(value, dash - 1)
        rightPart = Mid(value, dash + 1)
        VT_IsPageToken = VT_IsPageSegment(leftPart) And VT_IsPageSegment(rightPart)
    End If
End Function

Private Function VT_IsTocPageNumber(ByVal value As String) As Boolean
    Dim token As String, i As Long
    token = Trim(value)
    If Len(token) = 0 Then Exit Function
    If VT_IsRomanPage(token) Then VT_IsTocPageNumber = True: Exit Function
    If Len(token) > 1 And Len(token) < 12 Then
        If Left(token, 1) Like "[A-Za-z]" Then token = Mid(token, 2)
    End If
    For i = 1 To Len(token)
        If Mid(token, i, 1) < "0" Or Mid(token, i, 1) > "9" Then Exit Function
    Next i
    VT_IsTocPageNumber = True
End Function

Private Function VT_IsTrailingTocNumber(ByVal value As String, ByRef numberStart As Long, ByRef numberLength As Long) As Boolean
    Dim i As Long, token As String
    value = Replace(value, Chr(13), "")
    i = Len(value)
    Do While i > 0 And Mid(value, i, 1) <> " " And Mid(value, i, 1) <> Chr(9)
        i = i - 1
    Loop
    If i = Len(value) Then Exit Function
    token = Mid(value, i + 1)
    If Not VT_IsTocPageNumber(token) Then Exit Function
    numberStart = i + 1
    numberLength = Len(token)
    VT_IsTrailingTocNumber = True
End Function

Public Function VT_CleanTocText(ByVal doc As Object) As Long
    Dim selection As Object, ranges As Variant, i As Long, text As Object, cursor As Object
    Dim value As String, cleaned As String, changed As Long
    selection = doc.getCurrentController().getSelection()
    If IsNull(selection) Then Err.Raise 1601, "VistaType", "Select the table of contents before cleaning it."
    On Error GoTo SingleRange
    For i = 0 To selection.getCount() - 1
        cursor = selection.getByIndex(i)
        value = cursor.getString()
        cleaned = VT_CleanTocValue(value)
        If cleaned <> value Then cursor.setString(cleaned): changed = changed + 1
    Next i
    VT_CleanTocText = changed
    Exit Function
SingleRange:
    Err.Clear
    On Error GoTo Failed
    value = selection.getString()
    cleaned = VT_CleanTocValue(value)
    If cleaned <> value Then selection.setString(cleaned): changed = 1
    VT_CleanTocText = changed
    Exit Function
Failed:
    VT_CleanTocText = changed
End Function

Public Function VT_FormatTocPageNumbers(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, value As String
    Dim numberStart As Long, numberLength As Long, cursor As Object, styleName As String, changed As Long
    text = doc.getText()
    enum = text.createEnumeration()
    styleName = "Contents 1"
    If Not doc.getStyleFamilies().getByName("ParagraphStyles").hasByName(styleName) Then
        If doc.getStyleFamilies().getByName("ParagraphStyles").hasByName("TOC 1") Then
            styleName = "TOC 1"
        Else
            Err.Raise 1602, "VistaType", "A TOC 1 / Contents 1 paragraph style is required."
        End If
    End If
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            value = para.getString()
            If Left(value, 3) <> "$pg" And CStr(para.getPropertyValue("ParaStyleName")) <> "Print Pg Num" Then
                If VT_IsTrailingTocNumber(value, numberStart, numberLength) Then
                    para.setPropertyValue("ParaStyleName", styleName)
                    cursor = text.createTextCursorByRange(para.getStart())
                    cursor.goRight(numberStart - 2, False)
                    cursor.goRight(1, True)
                    cursor.setString(Chr(9))
                    cursor = text.createTextCursorByRange(para.getStart())
                    cursor.goRight(numberStart - 1, False)
                    cursor.goRight(numberLength, True)
                    cursor.setPropertyValue("CharWeight", 150)
                    changed = changed + 1
                End If
            End If
        End If
    Loop
    VT_FormatTocPageNumbers = changed
End Function

Public Function VT_AutoTagPageNumbers(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, value As String
    Dim cursor As Object, tagged As Long, normalized As Long
    normalized = VistaTypeConversions.Module1.VT_RemoveParagraphEdgeSpaces(doc)
    normalized = normalized + VistaTypeConversions.Module1.VT_NormalizeLegacyHyphens(doc)
    normalized = normalized + VistaTypeCore.Module1.VT_ReplaceAll(doc, "$pn", "$pg", False, True)
    normalized = normalized + VistaTypeCore.Module1.VT_ReplaceAll(doc, "$ppn", "$pg", False, True)
    normalized = normalized + VistaTypeCore.Module1.VT_ReplaceAll(doc, "ppn", "$pg", False, True)
    text = doc.getText()
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            value = Trim(para.getString())
            If Left(value, 3) <> "$pg" And value <> "" Then
                If Left(value, 2) = "pn" And Len(value) > 2 And Mid(value, 3, 1) >= "0" And Mid(value, 3, 1) <= "9" Then
                    cursor = text.createTextCursorByRange(para.getStart())
                    cursor.goRight(2, True): cursor.setString("$pg")
                    normalized = normalized + 1
                ElseIf VT_IsPageToken(value) Then
                    text.insertString(text.createTextCursorByRange(para.getStart()), "$pg", False)
                    tagged = tagged + 1
                End If
            End If
        End If
    Loop
    Call VT_ColorPageTags(doc)
    VT_AutoTagPageNumbers = tagged + normalized
End Function

Public Function VT_ColorPageTags(ByVal doc As Object) As Long
    Dim found As Object, count As Long
    ' Use Writer's search descriptor explicitly for literal $pg.
    Dim descriptor As Object
    descriptor = doc.createSearchDescriptor()
    descriptor.setSearchString("$pg")
    descriptor.SearchRegularExpression = False
    found = doc.findAll(descriptor)
    For count = 0 To found.getCount() - 1
        found.getByIndex(count).setPropertyValue("CharColor", 16711680)
    Next count
    VT_ColorPageTags = found.getCount()
End Function

Public Function VT_TagCurrentParagraph(ByVal doc As Object) As String
    Dim view As Object, cursor As Object, text As Object, value As String
    view = doc.getCurrentController().getViewCursor()
    cursor = view.getText().createTextCursorByRange(view)
    cursor.gotoStartOfParagraph(False)
    cursor.gotoEndOfParagraph(True)
    value = cursor.getString()
    If Left(value, 3) = "$pg" Then
        cursor.goLeft(Len(value), True)
        cursor.setString(Mid(value, 4))
    End If
    text = view.getText()
    cursor = text.createTextCursorByRange(view)
    cursor.gotoStartOfParagraph(False)
    text.insertString(cursor, "$pg", False)
    cursor = text.createTextCursorByRange(view)
    cursor.gotoStartOfParagraph(False): cursor.goRight(3, True)
    cursor.setPropertyValue("CharColor", 16711680)
    VT_TagCurrentParagraph = cursor.getString()
End Function

Public Function VT_RemoveCurrentPageTag(ByVal doc As Object) As Boolean
    Dim view As Object, cursor As Object, value As String
    view = doc.getCurrentController().getViewCursor()
    cursor = view.getText().createTextCursorByRange(view)
    cursor.gotoStartOfParagraph(False)
    cursor.gotoEndOfParagraph(True)
    value = cursor.getString()
    If Left(value, 3) <> "$pg" Then Exit Function
    cursor.collapseToStart()
    cursor.goRight(3, True)
    cursor.setString("")
    VT_RemoveCurrentPageTag = True
End Function

Public Function VT_StartPageTagsOnOwnParagraph(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, value As String
    Dim paragraphs() As Variant, n As Long, i As Long, pos As Long, numberEnd As Long
    Dim cursor As Object, beforeStart As Long, afterEnd As Long, changed As Long, ch As String
    text = doc.getText()
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            ReDim Preserve paragraphs(n)
            paragraphs(n) = para
            n = n + 1
        End If
    Loop
    For i = n - 1 To 0 Step -1
        para = paragraphs(i)
        value = para.getString()
        pos = InStr(value, "$pg")
        If pos > 0 Then
            beforeStart = pos - 1
            Do While beforeStart > 0
                ch = Mid(value, beforeStart, 1)
                If ch <> " " And ch <> Chr(9) And ch <> ChrW(&HA0) Then Exit Do
                beforeStart = beforeStart - 1
            Loop
            numberEnd = pos + 3
            Do While numberEnd <= Len(value)
                ch = Mid(value, numberEnd, 1)
                If ch <> " " And ch <> Chr(9) And ch <> ChrW(&HA0) Then Exit Do
                numberEnd = numberEnd + 1
            Loop
            Do While numberEnd <= Len(value)
                ch = Mid(value, numberEnd, 1)
                If ch = " " Or ch = Chr(9) Or ch = ChrW(&HA0) Then Exit Do
                numberEnd = numberEnd + 1
            Loop
            afterEnd = numberEnd - 1
            If afterEnd < Len(value) Then
                cursor = text.createTextCursorByRange(para.getStart())
                cursor.goRight(afterEnd, False)
                text.insertControlCharacter(cursor, 0, False)
                changed = changed + 1
            End If
            If beforeStart > 0 Then
                cursor = text.createTextCursorByRange(para.getStart())
                cursor.goRight(beforeStart, False)
                text.insertControlCharacter(cursor, 0, False)
                changed = changed + 1
            End If
        End If
    Next i
    VT_StartPageTagsOnOwnParagraph = changed
End Function

Public Function VT_FormatPageNumberBars(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, value As String
    Dim label As String, tabPos As Long, styles As Object, bar As Object
    Dim cursor As Object, hidden As Object, changed As Long
    Call VT_StartPageTagsOnOwnParagraph(doc)
    Call VT_SetTocAndPageNumberTabStops(doc)
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    If Not styles.hasByName("Print Pg Num") Then bar = VistaTypePalette.Module1.VT_EnsureParagraphStyle(doc, "Print Pg Num") Else bar = styles.getByName("Print Pg Num")
    bar.setPropertyValue("ParaLeftMargin", 0)
    bar.setPropertyValue("ParaRightMargin", 0)
    bar.setPropertyValue("ParaFirstLineIndent", 0)
    bar.setPropertyValue("ParaBackColor", 16032724)
    bar.setPropertyValue("ParaBackTransparent", False)
    text = doc.getText()
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            value = Trim(Replace(para.getString(), ChrW(&HA0), " "))
            label = ""
            If Left(value, 3) = "$pg" Then
                label = Trim(Mid(value, 4))
            ElseIf CStr(para.getPropertyValue("ParaStyleName")) = "Print Pg Num" Then
                tabPos = InStr(value, Chr(9))
                If tabPos > 0 Then label = Trim(Left(value, tabPos - 1))
            End If
            If Len(label) > 0 And Len(label) <= 20 Then
                cursor = text.createTextCursorByRange(para)
                cursor.setAllPropertiesToDefault()
                cursor.setString(label & Chr(9) & "pn" & label)
                cursor.setPropertyValue("ParaStyleName", "Print Pg Num")
                hidden = text.createTextCursorByRange(para.getStart())
                hidden.goRight(Len(label) + 1, False)
                hidden.goRight(2, True)
                hidden.setPropertyValue("CharColor", 16032724)
                changed = changed + 1
            End If
        End If
    Loop
    VT_FormatPageNumberBars = changed
End Function

Public Function VT_SetTocAndPageNumberTabStops(ByVal doc As Object) As Long
    Dim page As Object, styles As Object, style As Object, names As Variant
    Dim i As Long, position As Long, wordNames As Variant, fills As Variant, name As String
    Dim tabStopObj As Object, count As Long
    page = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
    position = page.getPropertyValue("Width") - page.getPropertyValue("LeftMargin") - page.getPropertyValue("RightMargin")
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    wordNames = Array("Contents 1", "Contents 2", "Contents 3", "Contents 4", "Contents 5", "Print Pg Num")
    fills = Array(".", ".", ".", ".", ".", " ")
    For i = LBound(wordNames) To UBound(wordNames)
        name = CStr(wordNames(i))
        If Not styles.hasByName(name) And i < 5 Then name = "TOC " & CStr(i + 1)
        If styles.hasByName(name) Then
            style = styles.getByName(name)
            tabStopObj = CreateUnoStruct("com.sun.star.style.TabStop")
            tabStopObj.Position = position
            tabStopObj.Alignment = CreateUnoEnum("com.sun.star.style.TabAlign", "RIGHT")
            tabStopObj.FillChar = CStr(fills(i))
            tabStopObj.DecimalChar = "."
            style.setPropertyValue("ParaTabStops", Array(tabStopObj))
            count = count + 1
        End If
    Next i
    VT_SetTocAndPageNumberTabStops = count
End Function

Public Function VT_ValidatePageTags(ByVal doc As Object) As String
    Dim text As Object, enum As Object, para As Object, value As String
    Dim total As Long, emptyCount As Long, misplaced As Long
    text = doc.getText(): enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            value = para.getString()
            If InStr(value, "$pg") > 0 Then
                total = total + 1
                If Trim(Replace(value, "$pg", "")) = "" Then emptyCount = emptyCount + 1
                If Left(value, 3) <> "$pg" Then misplaced = misplaced + 1
            End If
        End If
    Loop
    Call VT_ColorPageTags(doc)
    VT_ValidatePageTags = "Tagged paragraphs: " & total & Chr(10) & "Empty tags: " & emptyCount & Chr(10) & "Tags not at paragraph start: " & misplaced
End Function

Private Function VT_NormalizeParagraphStylesInText(ByVal text As Object, ByVal aliases As Variant, ByVal defaultName As String) As Long
    Dim enum As Object, element As Object, table As Object, cells As Variant
    Dim i As Long, styleName As String, changed As Long
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        element = enum.nextElement()
        If element.supportsService("com.sun.star.text.Paragraph") Then
            styleName = CStr(element.getPropertyValue("ParaStyleName"))
            For i = LBound(aliases) To UBound(aliases)
                If LCase(styleName) = LCase(CStr(aliases(i))) And styleName <> defaultName Then
                    element.setPropertyValue("ParaStyleName", defaultName)
                    changed = changed + 1
                    Exit For
                End If
            Next i
        ElseIf element.supportsService("com.sun.star.text.TextTable") Then
            table = element
            cells = table.getCellNames()
            For i = LBound(cells) To UBound(cells)
                changed = changed + VT_NormalizeParagraphStylesInText(table.getCellByName(CStr(cells(i))), aliases, defaultName)
            Next i
        End If
    Loop
    VT_NormalizeParagraphStylesInText = changed
End Function

Public Function VT_NormalizeParagraphStyles(ByVal doc As Object, ByVal baseFontSize As Double) As Long
    Dim aliases As Variant, defaultName As String, styles As Object, defaultStyle As Object, changed As Long
    aliases = Array("Body Text", "Body Text 2", "Body Text 3", "Body Text First Indent", "Body Text First Indent 2", "Body Text Indent", "Body Text Indent 2", "Body Text Indent 3", "Normal (Web)", "Plain Text", "HTML Address", "Normal Indent", "Normal Indent 2", "Text body")
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    defaultName = "Standard"
    If Not styles.hasByName(defaultName) Then defaultName = "Default Paragraph Style"
    changed = VT_NormalizeParagraphStylesInText(doc.getText(), aliases, defaultName)
    defaultStyle = styles.getByName(defaultName)
    defaultStyle.setPropertyValue("CharHeight", baseFontSize)
    defaultStyle.setPropertyValue("CharFontName", "Atkinson Hyperlegible Next")
    VT_NormalizeParagraphStyles = changed
End Function


' Writer list materialization: preflight every rendered label and numbering
' property before modifying the first paragraph. Roll back text/numbering on failure.
Public Function VT_ConvertWriterListsToText(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, label As String, originalStyle As String
    Dim targets() As Variant, labels() As String, styles() As String, n As Long, i As Long
    Dim isList As Boolean, numberingRules As Object, cursor As Object, prefix As String, changed As Long, failureMessage As String
    Dim changedTargets() As Variant, changedLengths() As Long, changedStyles() As String, changedCount As Long
    text = doc.getText()
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            isList = False
            originalStyle = ""
            On Error Resume Next
            originalStyle = CStr(para.getPropertyValue("NumberingStyleName"))
            If Err = 0 And Len(originalStyle) > 0 Then isList = True
            Err.Clear
            If Not isList And VistaTypeCore.Module1.VT_HasProperty(para, "NumberingRules") Then
                numberingRules = para.getPropertyValue("NumberingRules")
                If Not IsNull(numberingRules) Then isList = True
            End If
            On Error GoTo 0
            If isList Then
                label = ""
                label = ""
                On Error Resume Next
                label = CStr(para.getPropertyValue("ListLabelString"))
                If Err <> 0 Or label = "" Then
                    Err.Clear
                    label = CStr(para.getPropertyValue("NumberingLabelString"))
                End If
                If Err <> 0 Or label = "" Or Not VistaTypeCore.Module1.VT_HasProperty(para, "NumberingStyleName") Then
                    On Error GoTo 0
                    Err.Raise 1701, "VistaType", "Writer did not expose a rendered list label and writable numbering style; no list items were changed."
                End If
                On Error GoTo 0
                ReDim Preserve targets(n): ReDim Preserve labels(n): ReDim Preserve styles(n)
                targets(n) = para: labels(n) = label: styles(n) = originalStyle
                n = n + 1
            End If
        End If
    Loop
    If n = 0 Then VT_ConvertWriterListsToText = 0: Exit Function
    On Error GoTo Rollback
    For i = LBound(targets) To UBound(targets)
        para = targets(i)
        prefix = RTrim(labels(i))
        If prefix <> "" Then
            cursor = text.createTextCursorByRange(para.getStart())
            text.insertString(cursor, prefix & " ", False)
            ReDim Preserve changedTargets(changedCount)
            ReDim Preserve changedLengths(changedCount)
            ReDim Preserve changedStyles(changedCount)
            changedTargets(changedCount) = para
            changedLengths(changedCount) = Len(prefix) + 1
            changedStyles(changedCount) = styles(i)
            changedCount = changedCount + 1
            para.setPropertyValue("NumberingStyleName", "")
            changed = changed + 1
        End If
    Next i
    On Error GoTo 0
    VT_ConvertWriterListsToText = changed
    Exit Function
Rollback:
    failureMessage = Error$
    On Error Resume Next
    For i = changedCount - 1 To 0 Step -1
        para = changedTargets(i)
        cursor = text.createTextCursorByRange(para.getStart())
        cursor.goRight(changedLengths(i), True)
        cursor.setString("")
        para.setPropertyValue("NumberingStyleName", changedStyles(i))
    Next i
    On Error GoTo 0
    Err.Raise 1703, "VistaType", "List conversion failed; rollback was attempted. " & failureMessage
End Function

Public Function VT_FixAbbyyParagraphStyles(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, current As String, replacement As String
    Dim styles As Object, headingLevel As Long, suffix As String, changed As Long
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    text = doc.getText(): enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            current = Trim(CStr(para.getPropertyValue("ParaStyleName")))
            replacement = ""
            If LCase(Left(current, 9)) = "heading #" Then
                suffix = Mid(current, 10)
                If IsNumeric(suffix) Then
                    headingLevel = CLng(suffix)
                    If headingLevel >= 1 And headingLevel <= 9 Then
                        If headingLevel > 5 Then headingLevel = 5
                        replacement = "Heading " & CStr(headingLevel)
                    End If
                End If
            ElseIf LCase(Left(current, 11)) = "body text (" And Right(current, 1) = ")" Then
                suffix = Mid(current, 12, Len(current) - 12)
                If IsNumeric(suffix) And Len(suffix) = 1 Then replacement = "Standard"
            ElseIf LCase(current) = "other" Then
                replacement = "Standard"
            End If
            If replacement <> "" Then
                If replacement = "Standard" And Not styles.hasByName(replacement) Then replacement = "Default Paragraph Style"
                If styles.hasByName(replacement) And current <> replacement Then
                    para.setPropertyValue("ParaStyleName", replacement)
                    changed = changed + 1
                End If
            End If
        End If
    Loop
    VT_FixAbbyyParagraphStyles = changed
End Function

Public Function VT_ApplyLegacyHeadingStyles(ByVal doc As Object, ByVal baseFontSize As Long) As Long
    Dim styles As Object, style As Object, offsets As Variant, spacingPt As Double
    Dim i As Long, name As String, changed As Long
    If baseFontSize < 14 Or baseFontSize > 42 Or baseFontSize Mod 2 <> 0 Then
        Err.Raise 1702, "VistaType", "Heading base size must be an even value from 14 through 42 pt."
    End If
    spacingPt = 1.8 + ((baseFontSize - 14) / 2) * 0.1
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    offsets = Array(10, 8, 6, 4, 2)
    For i = 1 To 5
        name = "Heading " & CStr(i)
        If styles.hasByName(name) Then
            style = styles.getByName(name)
            style.setPropertyValue("CharHeight", CDbl(baseFontSize + offsets(i - 1)))
            style.setPropertyValue("CharWeight", 150)
            style.setPropertyValue("CharEscapement", 0)
            style.setPropertyValue("CharKerning", CLng(spacingPt * 2540 / 72))
            changed = changed + 1
        End If
    Next i
    VT_ApplyLegacyHeadingStyles = changed
End Function


Public Function VT_CountPageTagParagraphs(ByVal doc As Object) As Long
    Dim text As Object, enum As Object, para As Object, count As Long
    text = doc.getText(): enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            If InStr(para.getString(), "$pg") > 0 Then count = count + 1
        End If
    Loop
    VT_CountPageTagParagraphs = count
End Function

Public Function VT_FindPageNumberCandidates(ByVal doc As Object) As String
    Dim text As Object, enum As Object, para As Object, value As String
    Dim count As Long, report As String
    text = doc.getText(): enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            value = Trim(para.getString())
            If value <> "" And Left(value, 3) <> "$pg" And VT_IsPageToken(value) Then
                count = count + 1
                If count <= 40 Then report = report & value & Chr(10)
            End If
        End If
    Loop
    If count = 0 Then report = "No page-number candidates found."
    VT_FindPageNumberCandidates = "Candidates: " & CStr(count) & Chr(10) & report
End Function


Public Function VT_ConvertWriterTableToColumnText(ByVal doc As Object, ByVal table As Object) As Long
    Dim rows As Long, cols As Long, cells As Variant, values As Variant
    Dim r As Long, c As Long, index As Long, text As Object, cursor As Object
    Dim startCursor As Object, endCursor As Object, rollbackCursor As Object, failureMessage As String
    rows = table.Rows.getCount()
    cols = table.Columns.getCount()
    cells = table.getCellNames()
    If rows < 1 Or cols < 1 Or UBound(cells) - LBound(cells) + 1 <> rows * cols Then
        Err.Raise 1530, "VistaType", "Merged or irregular tables cannot be converted to column text."
    End If
    ReDim values(0 To rows * cols - 1)
    For r = 0 To rows - 1
        For c = 0 To cols - 1
            values(index) = Replace(CStr(table.getCellByPosition(c, r).getString()), Chr(13), "")
            index = index + 1
        Next c
    Next r
    text = doc.getText()
    cursor = VT_CursorAfterTable(doc, table)
    startCursor = text.createTextCursorByRange(cursor)
    On Error GoTo Failed
    For index = LBound(values) To UBound(values)
        text.insertString(cursor, CStr(values(index)), False)
        text.insertControlCharacter(cursor, 0, False)
    Next index
    endCursor = text.createTextCursorByRange(cursor)
    table.dispose()
    VT_ConvertWriterTableToColumnText = rows * cols
    Exit Function
Failed:
    failureMessage = Error$
    On Error Resume Next
    endCursor = text.createTextCursorByRange(cursor)
    rollbackCursor = text.createTextCursorByRange(startCursor)
    rollbackCursor.gotoRange(endCursor, True)
    rollbackCursor.setString("")
    On Error GoTo 0
    Err.Raise 1531, "VistaType", "Table-to-column-text conversion failed; inserted text was rolled back where possible: " & failureMessage
End Function
