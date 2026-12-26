Option Explicit

' Public macro entry points. The first tranche implements selected-text sizing,
' text cleanup, palette creation, and Letter layouts. Remaining commands are
' deliberately surfaced as explicit "not yet ported" notices until their parity
' implementation is complete; they never silently perform a partial conversion.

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
    VistaTypeCore.Module1.VT_ShowError "Prepare document", "The complete ordered preparation workflow is not yet ported. No document changes were made."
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
