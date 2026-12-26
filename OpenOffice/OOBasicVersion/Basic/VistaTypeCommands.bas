Option Explicit

' Public macro entry points for the currently implemented native Basic subset.
' Dialog membership mirrors LibreOffice, but commands without a same-named
' procedure remain unavailable and are tracked in PARITY.md.

Public Sub CleanupMultipleSpaces()
    VT_RunCleanup "Remove multiple spaces", "VT_CleanupMultipleSpaces"
End Sub
Public Sub CleanupCollapseUnderscores()
    VT_RunCleanup "Collapse repeated underscores", "VT_CollapseRepeatedUnderscores"
End Sub
Public Sub CleanupTabsToSpaces()
    VT_RunCleanup "Replace tabs with a single space", "VT_ReplaceTabsWithSpaces"
End Sub
Public Sub CleanupTabsAtParagraphEdges()
    VT_RunCleanup "Remove tabs at paragraph edges", "VT_RemoveTabsAtParagraphEdges"
End Sub
Public Sub CleanupManualLineBreaks()
    VT_RunCleanup "Replace manual line breaks with spaces", "VT_ReplaceManualLineBreaks"
End Sub
Public Sub CleanupZeroWidthSpaces()
    VT_RunCleanup "Delete zero-width spaces", "VT_DeleteZeroWidthSpaces"
End Sub
Public Sub CleanupNonbreakingSpaces()
    VT_RunCleanup "Replace non-breaking spaces", "VT_ReplaceNonbreakingSpaces"
End Sub
Public Sub CleanupSpacesBeforePunctuation()
    VT_RunCleanup "Remove spaces before punctuation", "VT_RemoveSpacesBeforePunctuation"
End Sub
Public Sub CleanupEmptyParagraphs()
    VT_RunCleanup "Remove empty paragraphs", "VT_RemoveEmptyParagraphs"
End Sub
Public Sub CleanupDashSpacingBothSides()
    VT_RunCleanup "Normalize dash spacing", "VT_NormalizeDashes"
End Sub
Public Sub CleanupFractions()
    VT_RunCleanup "Expand fraction characters", "VT_ExpandFractions"
End Sub

Private Sub VT_RunCleanup(ByVal title As String, ByVal functionName As String)
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    Select Case functionName
        Case "VT_CleanupMultipleSpaces": count = VistaTypeConversions.Module1.VT_CleanupMultipleSpaces(doc)
        Case "VT_CollapseRepeatedUnderscores": count = VistaTypeConversions.Module1.VT_CollapseRepeatedUnderscores(doc)
        Case "VT_ReplaceTabsWithSpaces": count = VistaTypeConversions.Module1.VT_ReplaceTabsWithSpaces(doc)
        Case "VT_RemoveTabsAtParagraphEdges": count = VistaTypeConversions.Module1.VT_RemoveTabsAtParagraphEdges(doc)
        Case "VT_ReplaceManualLineBreaks": count = VistaTypeConversions.Module1.VT_ReplaceManualLineBreaks(doc)
        Case "VT_DeleteZeroWidthSpaces": count = VistaTypeConversions.Module1.VT_DeleteZeroWidthSpaces(doc)
        Case "VT_ReplaceNonbreakingSpaces": count = VistaTypeConversions.Module1.VT_ReplaceNonbreakingSpaces(doc)
        Case "VT_RemoveSpacesBeforePunctuation": count = VistaTypeConversions.Module1.VT_RemoveSpacesBeforePunctuation(doc)
        Case "VT_RemoveEmptyParagraphs": count = VistaTypeConversions.Module1.VT_RemoveEmptyParagraphs(doc)
        Case "VT_NormalizeDashes": count = VistaTypeConversions.Module1.VT_NormalizeDashes(doc)
        Case "VT_ExpandFractions": count = VistaTypeConversions.Module1.VT_ExpandFractions(doc)
        Case "VT_ReplaceSquareBullets": count = VistaTypeConversions.Module1.VT_ReplaceSquareBullets(doc)
        Case "VT_RemoveParagraphEdgeSpaces": count = VistaTypeConversions.Module1.VT_RemoveParagraphEdgeSpaces(doc)
        Case "VT_RemoveTabSpaceCombinations": count = VistaTypeConversions.Module1.VT_RemoveTabSpaceCombinations(doc)
        Case "VT_NormalizeLegacyHyphens": count = VistaTypeConversions.Module1.VT_NormalizeLegacyHyphens(doc)
        Case "VT_NormalizeEnDash": count = VistaTypeConversions.Module1.VT_NormalizeEnDash(doc)
        Case "VT_NormalizeEmDash": count = VistaTypeConversions.Module1.VT_NormalizeEmDash(doc)
    End Select
    VistaTypeCore.Module1.VT_ShowInfo title, "Completed. Replacements: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError title, Error$
End Sub

Public Sub StylesVistaTypeColors()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 18)
    VistaTypeCore.Module1.VT_ShowInfo "VistaType colors", "Created or updated " & CStr(count) & " styles."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "VistaType colors", Error$
End Sub

Public Sub SetSelectedText18pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeConversions.Module1.VT_SetSelectedTextSize(doc, 18)
    VistaTypeCore.Module1.VT_ShowInfo "Selected text", "Set selected text to 18 pt (" & CStr(count) & " characters)."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Selected text", Error$
End Sub

Public Sub PageLetter1Inch()
    VT_RunLayout "Letter1Inch"
End Sub
Public Sub PageLetter1InchBound()
    VT_RunLayout "Letter1InchBound"
End Sub
Public Sub PageLetter075Inch()
    VT_RunLayout "Letter075Inch"
End Sub
Public Sub PageLetter075InchBound()
    VT_RunLayout "Letter075InchBound"
End Sub
Public Sub PageLetterHalfInch()
    VT_RunLayout "LetterHalfInch"
End Sub
Public Sub PageLetterHalfInchBound()
    VT_RunLayout "LetterHalfInchBound"
End Sub

Private Sub VT_RunLayout(ByVal key As String)
    On Error GoTo Failed
    Dim doc As Object, result As String
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    result = VistaTypeLayout.Module1.VT_ApplyPageLayout(doc, key)
    VistaTypeCore.Module1.VT_ShowInfo "Page layout", result
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Page layout", Error$
End Sub

Public Sub ApplyLargePrint18pt()
    On Error GoTo Failed
    Dim doc As Object, text As Object, enum As Object, para As Object, cursor As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    text = doc.getText()
    enum = text.createEnumeration()
    count = 0
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            cursor = text.createTextCursorByRange(para)
            cursor.CharHeight = 18
            cursor.CharFontName = "Atkinson Hyperlegible Next"
            count = count + 1
        End If
    Loop
    VistaTypeCore.Module1.VT_ShowInfo "Large print 18 pt", "Updated paragraph formatting for " & CStr(count) & " paragraphs. Review the document before saving."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large print 18 pt", Error$
End Sub

Public Sub PrepareDocument18pt()
    VT_RunPreparation 18
End Sub
Public Sub PrepareDocument20pt()
    VT_RunPreparation 20
End Sub
Public Sub PrepareDocument22pt()
    VT_RunPreparation 22
End Sub
Public Sub PrepareDocument24pt()
    VT_RunPreparation 24
End Sub
Public Sub PrepareDocument26pt()
    VT_RunPreparation 26
End Sub
Public Sub PrepareDocument28pt()
    VT_RunPreparation 28
End Sub
Public Sub PrepareDocument30pt()
    VT_RunPreparation 30
End Sub
Public Sub PrepareDocument32pt()
    VT_RunPreparation 32
End Sub
Public Sub PrepareDocument34pt()
    VT_RunPreparation 34
End Sub
Public Sub PrepareDocument36pt()
    VT_RunPreparation 36
End Sub
Public Sub PrepareDocument38pt()
    VT_RunPreparation 38
End Sub
Public Sub PrepareDocument40pt()
    VT_RunPreparation 40
End Sub
Public Sub PrepareDocument42pt()
    VT_RunPreparation 42
End Sub

Private Sub VT_RunPreparation(ByVal points As Double)
    On Error GoTo Failed
    Dim doc As Object, report As String
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    report = VistaTypeLegacy.Module1.VT_PrepareDocument(doc, points)
    VistaTypeCore.Module1.VT_ShowInfo "Document prepared - review before printing", report
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Prepare document", Error$
End Sub

Public Sub CleanupSquareBullets()
    VT_RunCleanup "Delete square bullet characters", "VT_ReplaceSquareBullets"
End Sub
Public Sub CleanupParagraphSpaceErrors()
    VT_RunCleanup "Remove spaces at paragraph edges", "VT_RemoveParagraphEdgeSpaces"
End Sub
Public Sub CleanupTabSpaceCombinations()
    VT_RunCleanup "Remove tab and space combinations", "VT_RemoveTabSpaceCombinations"
End Sub
Public Sub CleanupHyphenSpacing()
    VT_RunCleanup "Fix hyphen errors", "VT_NormalizeLegacyHyphens"
End Sub
Public Sub CleanupLargePrintText()
    CleanupMultipleSpaces
    CleanupCollapseUnderscores
    CleanupTabsAtParagraphEdges
    CleanupNonbreakingSpaces
    CleanupSpacesBeforePunctuation
    CleanupParagraphSpaceErrors
    CleanupHyphenSpacing
    CleanupFractions
    CleanupZeroWidthSpaces
End Sub

Public Sub PageRefresh()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_RefreshDocument(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Update fields and indexes", "Updated indexes: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Update fields and indexes", Error$
End Sub

Public Sub GraphicsInline()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_SetImagesInline(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Anchor pictures inline", "Updated pictures: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Anchor pictures inline", Error$
End Sub

Public Sub ResizeLargePrintGraphics()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ResizeImagesToPage(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Resize pictures", "Resized pictures: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Resize pictures", Error$
End Sub

Public Sub FillEmptyLargePrintTableCells()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_FillEmptyTableCells(doc, "—")
    VistaTypeCore.Module1.VT_ShowInfo "Fill empty table cells", "Filled cells: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Fill empty table cells", Error$
End Sub

Public Sub TableFillEmptyCells()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_FillEmptyTableCells(doc, "—")
    VistaTypeCore.Module1.VT_ShowInfo "Fill empty table cells", "Filled cells: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Fill empty table cells", Error$
End Sub

Public Sub ParagraphTitleCase()
    On Error GoTo Failed
    Dim doc As Object, changed As Boolean
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    changed = VistaTypeLegacy.Module1.VT_ApplyTitleCaseToCurrentParagraph(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Title case", IIf(changed, "Paragraph updated.", "No change required.")
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Title case", Error$
End Sub

Public Sub ParagraphKeepLinesTogether()
    On Error GoTo Failed
    Dim doc As Object, view As Object, cursor As Object, paragraph As Object, keep As Boolean
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    view = doc.getCurrentController().getViewCursor()
    cursor = view.getText().createTextCursorByRange(view)
    cursor.gotoStartOfParagraph(False)
    paragraph = cursor.createEnumeration().nextElement()
    keep = VistaTypeLegacy.Module1.VT_ToggleKeepLinesTogether(paragraph)
    VistaTypeCore.Module1.VT_ShowInfo "Keep lines together", IIf(keep, "Enabled.", "Disabled.")
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Keep lines together", Error$
End Sub

' Size-tier wrappers preserve the LibreOffice public macro names.
Public Sub ApplyLargePrint20pt()
    VT_ApplyBaseSize 20
End Sub
Public Sub ApplyLargePrint22pt()
    VT_ApplyBaseSize 22
End Sub
Public Sub ApplyLargePrint24pt()
    VT_ApplyBaseSize 24
End Sub
Public Sub ApplyLargePrint26pt()
    VT_ApplyBaseSize 26
End Sub
Public Sub ApplyLargePrint28pt()
    VT_ApplyBaseSize 28
End Sub
Public Sub ApplyLargePrint30pt()
    VT_ApplyBaseSize 30
End Sub
Public Sub ApplyLargePrint32pt()
    VT_ApplyBaseSize 32
End Sub
Public Sub ApplyLargePrint34pt()
    VT_ApplyBaseSize 34
End Sub
Public Sub ApplyLargePrint36pt()
    VT_ApplyBaseSize 36
End Sub
Public Sub ApplyLargePrint38pt()
    VT_ApplyBaseSize 38
End Sub
Public Sub ApplyLargePrint40pt()
    VT_ApplyBaseSize 40
End Sub
Public Sub ApplyLargePrint42pt()
    VT_ApplyBaseSize 42
End Sub
Public Sub SetSelectedText20pt()
    VT_SetSelectionSize 20
End Sub
Public Sub SetSelectedText22pt()
    VT_SetSelectionSize 22
End Sub
Public Sub SetSelectedText24pt()
    VT_SetSelectionSize 24
End Sub
Public Sub SetSelectedText26pt()
    VT_SetSelectionSize 26
End Sub
Public Sub SetSelectedText28pt()
    VT_SetSelectionSize 28
End Sub
Public Sub SetSelectedText30pt()
    VT_SetSelectionSize 30
End Sub
Public Sub SetSelectedText32pt()
    VT_SetSelectionSize 32
End Sub
Public Sub SetSelectedText34pt()
    VT_SetSelectionSize 34
End Sub
Public Sub SetSelectedText36pt()
    VT_SetSelectionSize 36
End Sub
Public Sub SetSelectedText38pt()
    VT_SetSelectionSize 38
End Sub
Public Sub SetSelectedText40pt()
    VT_SetSelectionSize 40
End Sub
Public Sub SetSelectedText42pt()
    VT_SetSelectionSize 42
End Sub
Public Sub SetLargePrintStyles18pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 18)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 18 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles20pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 20)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 20 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles22pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 22)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 22 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles24pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 24)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 24 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles26pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 26)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 26 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles28pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 28)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 28 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles30pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 30)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 30 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles32pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 32)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 32 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles34pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 34)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 34 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles36pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 36)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 36 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles38pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 38)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 38 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles40pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 40)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 40 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub
Public Sub SetLargePrintStyles42pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypePalette.Module1.VT_ApplyPaletteStyles(doc, 42)
    VistaTypeCore.Module1.VT_ShowInfo "Large-print styles", "Updated " & CStr(count) & " palette styles at 42 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print styles", Error$
End Sub

Private Sub VT_ApplyBaseSize(ByVal points As Double)
    On Error GoTo Failed
    Dim doc As Object, text As Object, enum As Object, para As Object, cursor As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    text = doc.getText()
    enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            cursor = text.createTextCursorByRange(para)
            cursor.CharHeight = points
            cursor.CharFontName = "Atkinson Hyperlegible Next"
            count = count + 1
        End If
    Loop
    VistaTypeCore.Module1.VT_ShowInfo "Large print " & CStr(points) & " pt", "Updated " & CStr(count) & " top-level paragraphs. Table cells, frames and other text stories are not included by this first-pass operation."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large print", Error$
End Sub

Private Sub VT_SetSelectionSize(ByVal points As Double)
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeConversions.Module1.VT_SetSelectedTextSize(doc, points)
    VistaTypeCore.Module1.VT_ShowInfo "Selected text", "Set selection to " & CStr(points) & " pt (" & CStr(count) & " characters)."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Selected text", Error$
End Sub

' Tablet page presets from LibreOffice page_layout.py.
Public Sub PageIpadMiniPortrait()
    VT_RunLayout "IpadMiniPortrait"
End Sub
Public Sub PageIpadMiniLandscape()
    VT_RunLayout "IpadMiniLandscape"
End Sub
Public Sub PageIpad11Portrait()
    VT_RunLayout "Ipad11Portrait"
End Sub
Public Sub PageIpad11Landscape()
    VT_RunLayout "Ipad11Landscape"
End Sub
Public Sub PageIpadPro11Portrait()
    VT_RunLayout "IpadPro11Portrait"
End Sub
Public Sub PageIpadPro11Landscape()
    VT_RunLayout "IpadPro11Landscape"
End Sub
Public Sub PageIpadAir13Portrait()
    VT_RunLayout "IpadAir13Portrait"
End Sub
Public Sub PageIpadAir13Landscape()
    VT_RunLayout "IpadAir13Landscape"
End Sub
Public Sub PageIpadPro13Portrait()
    VT_RunLayout "IpadPro13Portrait"
End Sub
Public Sub PageIpadPro13Landscape()
    VT_RunLayout "IpadPro13Landscape"
End Sub
Public Sub PageTablet97Portrait()
    VT_RunLayout "Tablet97Portrait"
End Sub
Public Sub PageTablet97Landscape()
    VT_RunLayout "Tablet97Landscape"
End Sub
Public Sub PageTablet101Portrait()
    VT_RunLayout "Tablet101Portrait"
End Sub
Public Sub PageTablet101Landscape()
    VT_RunLayout "Tablet101Landscape"
End Sub
Public Sub PageTablet102Portrait()
    VT_RunLayout "Tablet102Portrait"
End Sub
Public Sub PageTablet102Landscape()
    VT_RunLayout "Tablet102Landscape"
End Sub
Public Sub PageTablet105Portrait()
    VT_RunLayout "Tablet105Portrait"
End Sub
Public Sub PageTablet105Landscape()
    VT_RunLayout "Tablet105Landscape"
End Sub
Public Sub PageTablet11Portrait()
    VT_RunLayout "Tablet11Portrait"
End Sub
Public Sub PageTablet11Landscape()
    VT_RunLayout "Tablet11Landscape"
End Sub

Public Sub TableColorYellowOnWhite()
    VT_RunTableBand "yellow"
End Sub
Public Sub TableColorGrayScale()
    VT_RunTableBand "gray"
End Sub
Public Sub TableColorYellowOnBlack()
    VT_RunTableBand "black"
End Sub
Public Sub TableColorRemove()
    VT_RunTableBand "none"
End Sub
Public Sub TableRepeatHeaderRow()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_RepeatTableHeaders(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Repeat table header", "Updated tables: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Repeat table header", Error$
End Sub
Private Sub VT_RunTableBand(ByVal scheme As String)
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_BandAllTables(doc, scheme)
    VistaTypeCore.Module1.VT_ShowInfo "Table colors", "Cells updated: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Table colors", Error$
End Sub

Public Sub CleanupEnDashSpacing()
    VT_RunCleanup "Remove spaces around en dashes", "VT_NormalizeEnDash"
End Sub
Public Sub CleanupEmDashSpacing()
    VT_RunCleanup "Remove spaces around em dashes", "VT_NormalizeEmDash"
End Sub
Public Sub RunLargePrintConversion18pt()
    VT_ApplyBaseSize 18
End Sub
Public Sub RunLargePrintConversion24pt()
    VT_ApplyBaseSize 24
End Sub

Public Sub InspectLargePrintSettings()
    On Error GoTo Failed
    Dim doc As Object, report As String
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    report = VistaTypeLegacy.Module1.VT_InspectLargePrintSettings(doc)
    MsgBox report, 64, "VistaType: Large-print settings"
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Large-print settings", Error$
End Sub

Public Sub InsertCountedFillInLine()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_InsertCountedFillLine(doc, 40)
    VistaTypeCore.Module1.VT_ShowInfo "Fill-in line", "Inserted " & CStr(count) & " underlined underscores."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Fill-in line", Error$
End Sub

Public Sub TransposeFirstLargePrintTable()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_TransposeFirstWriterTable(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Transpose first table", "Tables transposed: " & CStr(count) & ". Cell text is retained; formatting and embedded content are not."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Transpose first table", Error$
End Sub

Public Sub TableTranspose()
    On Error GoTo Failed
    Dim doc As Object, table As Object
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    table = VistaTypeLegacy.Module1.VT_GetCurrentWriterTable(doc)
    Call VistaTypeLegacy.Module1.VT_TransposeWriterTable(doc, table)
    VistaTypeCore.Module1.VT_ShowInfo "Transpose table", "Table transposed. Cell text is retained; formatting and embedded content are not."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Transpose table", Error$
End Sub

Public Sub TableToAccessibleList()
    On Error GoTo Failed
    Dim doc As Object, table As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    table = VistaTypeLegacy.Module1.VT_GetCurrentWriterTable(doc)
    count = VistaTypeLegacy.Module1.VT_ConvertWriterTableToAccessibleList(doc, table, " — ")
    VistaTypeCore.Module1.VT_ShowInfo "Table to accessible list", "Paragraphs inserted: " & CStr(count) & ". Cell formatting and embedded content are not retained."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Table to accessible list", Error$
End Sub

Public Sub ListsHorizontalToVertical()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ConvertHorizontalTablesToParagraphs(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Horizontal lists", "One-row tables converted: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Horizontal lists", Error$
End Sub


Public Sub LinksShowAddressesAsText()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ConvertHyperlinksToText(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Links as text", "Links converted: " & CStr(count) & ". Internal link labels are retained."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Links as text", Error$
End Sub

Public Sub LinksShowAddresses()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ConvertHyperlinksToAddresses(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Show link addresses", "Links updated: " & CStr(count) & ". Address text remains linked where Writer permits."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Show link addresses", Error$
End Sub

Public Sub LinksRemove()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_RemoveHyperlinkFormatting(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Remove links", "Link portions and styles updated: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Remove links", Error$
End Sub


' TOC and reference-page command adapters.
Public Sub TocCleanText()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_CleanTocText(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Clean contents text", "Selected TOC ranges changed: " & CStr(count) & "."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Clean contents text", Error$
End Sub

Public Sub TocFormatPageNumbers()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_FormatTocPageNumbers(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Format contents page numbers", "TOC paragraphs formatted: " & CStr(count) & "."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Format contents page numbers", Error$
End Sub

Public Sub RefPagesAutoTag()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_AutoTagPageNumbers(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Tag reference page numbers", "Page tags inserted or normalized: " & CStr(count) & ". Review the red tags before publication."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Tag reference page numbers", Error$
End Sub

Public Sub RefPagesTagParagraph()
    On Error GoTo Failed
    Dim doc As Object, value As String
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    value = VistaTypeLegacy.Module1.VT_TagCurrentParagraph(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Tag paragraph", value
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Tag paragraph", Error$
End Sub

Public Sub RefPagesRemoveTag()
    On Error GoTo Failed
    Dim doc As Object, removed As Boolean
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    removed = VistaTypeLegacy.Module1.VT_RemoveCurrentPageTag(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Remove page tag", IIf(removed, "Leading $pg tag removed.", "No leading $pg tag was found.")
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Remove page tag", Error$
End Sub

Public Sub RefPagesTagsOnOwnParagraph()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_StartPageTagsOnOwnParagraph(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Separate page tags", "Paragraph splits performed: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Separate page tags", Error$
End Sub

Public Sub RefPagesColorTags()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ColorPageTags(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Color page tags", "Tags colored red: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Color page tags", Error$
End Sub

Public Sub RefPagesFormatTagged()
    VT_RunPageNumberBars
End Sub
Public Sub RefPagesFormatStyled()
    VT_RunPageNumberBars
End Sub
Public Sub RefPagesHiddenNumber()
    VT_RunPageNumberBars
End Sub

Private Sub VT_RunPageNumberBars()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_FormatPageNumberBars(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Format page number bars", "Reference-page bars formatted: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Format page number bars", Error$
End Sub

Public Sub RefPagesValidate()
    On Error GoTo Failed
    Dim doc As Object, report As String
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    report = VistaTypeLegacy.Module1.VT_ValidatePageTags(doc)
    MsgBox report, 64, "VistaType: Page tag validation"
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Page tag validation", Error$
End Sub

Public Sub RefPagesCount()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ColorPageTags(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Tagged page numbers", "Paragraphs containing tags: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Tagged page numbers", Error$
End Sub

Public Sub RefPagesFindCandidates()
    On Error GoTo Failed
    Dim doc As Object, text As Object, enum As Object, para As Object, value As String, report As String, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    text = doc.getText(): enum = text.createEnumeration()
    Do While enum.hasMoreElements()
        para = enum.nextElement()
        If para.supportsService("com.sun.star.text.Paragraph") Then
            value = Trim(para.getString())
            If value <> "" And Left(value, 3) <> "$pg" Then
                If IsNumeric(value) Or (Len(value) <= 10 And InStr("IVXLCDMivxlcdm", Left(value, 1)) > 0) Then
                    count = count + 1
                    If count <= 40 Then report = report & value & Chr(10)
                End If
            End If
        End If
    Loop
    If count = 0 Then report = "No simple numeric or Roman-numeral candidates found."
    VistaTypeCore.Module1.VT_ShowInfo "Possible page numbers (" & CStr(count) & ")", report
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Possible page numbers", Error$
End Sub

Public Sub RefPagesFixAroundTables()
    On Error GoTo Failed
    Dim doc As Object, text As Object, enum As Object, first As Object, report As String
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    text = doc.getText(): enum = text.createEnumeration()
    If enum.hasMoreElements() Then
        first = enum.nextElement()
        If first.supportsService("com.sun.star.text.TextTable") Then
            report = "The document begins with a table. Insert a paragraph before it manually (Writer does not expose a safe insertion point before the first table)."
        Else
            report = "Writer maintains a paragraph after each table. Check that each table has a paragraph above it."
        End If
    End If
    VistaTypeCore.Module1.VT_ShowInfo "Reference pages around tables", report
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Reference pages around tables", Error$
End Sub

Public Sub PageTabStops()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_SetTocAndPageNumberTabStops(doc)
    VistaTypeCore.Module1.VT_ShowInfo "TOC and page-number tabs", "Styles updated: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "TOC and page-number tabs", Error$
End Sub

Public Sub NormalizeLargePrintStyles()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_NormalizeParagraphStyles(doc, 18)
    VistaTypeCore.Module1.VT_ShowInfo "Normalize large-print styles", "Paragraphs reassigned: " & CStr(count) & ". Default paragraph style set to 18 pt."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Normalize large-print styles", Error$
End Sub


Public Sub CleanupAbbyyStyles()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_FixAbbyyParagraphStyles(doc)
    VistaTypeCore.Module1.VT_ShowInfo "ABBYY styles", "Paragraph styles normalized: " & CStr(count)
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "ABBYY styles", Error$
End Sub

Public Sub ListsToText()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    count = VistaTypeLegacy.Module1.VT_ConvertWriterListsToText(doc)
    VistaTypeCore.Module1.VT_ShowInfo "Lists to text", "Numbered paragraphs converted: " & CStr(count) & ". List labels were captured from Writer before numbering was removed."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Lists to text", Error$
End Sub

Public Sub StylesHeadings()
    On Error GoTo Failed
    Dim doc As Object, count As Long, styles As Object, standard As Object, baseSize As Long
    doc = VistaTypeCore.Module1.VT_GetWriterDocument()
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    If styles.hasByName("Standard") Then
        standard = styles.getByName("Standard")
    Else
        standard = styles.getByName("Default Paragraph Style")
    End If
    baseSize = CLng(standard.getPropertyValue("CharHeight"))
    If baseSize < 14 Or baseSize > 42 Or baseSize Mod 2 <> 0 Then baseSize = 18
    count = VistaTypeLegacy.Module1.VT_ApplyLegacyHeadingStyles(doc, baseSize)
    VistaTypeCore.Module1.VT_ShowInfo "Heading styles", "Heading styles updated: " & CStr(count) & " at the " & CStr(baseSize) & " pt base-size tier."
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError "Heading styles", Error$
End Sub
