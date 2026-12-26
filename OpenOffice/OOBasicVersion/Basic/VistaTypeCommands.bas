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
    doc = VT_GetWriterDocument()
    Select Case functionName
        Case "VT_CleanupMultipleSpaces": count = VT_CleanupMultipleSpaces(doc)
        Case "VT_CollapseRepeatedUnderscores": count = VT_CollapseRepeatedUnderscores(doc)
        Case "VT_ReplaceTabsWithSpaces": count = VT_ReplaceTabsWithSpaces(doc)
        Case "VT_RemoveTabsAtParagraphEdges": count = VT_RemoveTabsAtParagraphEdges(doc)
        Case "VT_ReplaceManualLineBreaks": count = VT_ReplaceManualLineBreaks(doc)
        Case "VT_DeleteZeroWidthSpaces": count = VT_DeleteZeroWidthSpaces(doc)
        Case "VT_ReplaceNonbreakingSpaces": count = VT_ReplaceNonbreakingSpaces(doc)
        Case "VT_RemoveSpacesBeforePunctuation": count = VT_RemoveSpacesBeforePunctuation(doc)
        Case "VT_RemoveEmptyParagraphs": count = VT_RemoveEmptyParagraphs(doc)
        Case "VT_NormalizeDashes": count = VT_NormalizeDashes(doc)
        Case "VT_ExpandFractions": count = VT_ExpandFractions(doc)
    End Select
    VT_ShowInfo title, "Completed. Replacements: " & CStr(count)
    Exit Sub
Failed:
    VT_ShowError title, Error$
End Sub

Public Sub StylesVistaTypeColors()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VT_GetWriterDocument()
    count = VT_ApplyPaletteStyles(doc, 18)
    VT_ShowInfo "VistaType colors", "Created or updated " & CStr(count) & " styles."
    Exit Sub
Failed:
    VT_ShowError "VistaType colors", Error$
End Sub

Public Sub SetSelectedText18pt()
    On Error GoTo Failed
    Dim doc As Object, count As Long
    doc = VT_GetWriterDocument()
    count = VT_SetSelectedTextSize(doc, 18)
    VT_ShowInfo "Selected text", "Set selected text to 18 pt (" & CStr(count) & " characters)."
    Exit Sub
Failed:
    VT_ShowError "Selected text", Error$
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
    doc = VT_GetWriterDocument()
    result = VT_ApplyPageLayout(doc, key)
    VT_ShowInfo "Page layout", result
    Exit Sub
Failed:
    VT_ShowError "Page layout", Error$
End Sub

Public Sub ApplyLargePrint18pt()
    On Error GoTo Failed
    Dim doc As Object, text As Object, enum As Object, para As Object, cursor As Object, count As Long
    doc = VT_GetWriterDocument()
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
    VT_ShowInfo "Large print 18 pt", "Updated paragraph formatting for " & CStr(count) & " paragraphs. Review the document before saving."
    Exit Sub
Failed:
    VT_ShowError "Large print 18 pt", Error$
End Sub

Public Sub PrepareDocument18pt()
    VT_ShowError "Prepare document", "The complete ordered preparation workflow is not yet ported. No document changes were made."
End Sub
