Option Explicit

' Initial native Basic conversion tranche. All operations use Writer UNO services.

Public Function VT_CleanupMultipleSpaces(ByVal doc As Object) As Long
    VT_CleanupMultipleSpaces = VistaTypeCore.Module1.VT_ReplaceAll(doc, " {2,}", " ", True, True)
End Function

Public Function VT_CollapseRepeatedUnderscores(ByVal doc As Object) As Long
    VT_CollapseRepeatedUnderscores = VistaTypeCore.Module1.VT_ReplaceAll(doc, "_{2,}", "_", True, True)
End Function

Public Function VT_ReplaceTabsWithSpaces(ByVal doc As Object) As Long
    VT_ReplaceTabsWithSpaces = VistaTypeCore.Module1.VT_ReplaceAll(doc, Chr(9) & "+", " ", True, True)
End Function

Public Function VT_RemoveTabsAtParagraphEdges(ByVal doc As Object) As Long
    Dim n As Long
    n = VistaTypeCore.Module1.VT_ReplaceAll(doc, "^" & Chr(9) & "+", "", True, True)
    n = n + VistaTypeCore.Module1.VT_ReplaceAll(doc, Chr(9) & "+$", "", True, True)
    VT_RemoveTabsAtParagraphEdges = n
End Function

Public Function VT_ReplaceManualLineBreaks(ByVal doc As Object) As Long
    VT_ReplaceManualLineBreaks = VistaTypeCore.Module1.VT_ReplaceAll(doc, Chr(10), " ", False, True)
End Function

Public Function VT_DeleteZeroWidthSpaces(ByVal doc As Object) As Long
    VT_DeleteZeroWidthSpaces = VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(&H200B), "", False, True)
End Function

Public Function VT_ReplaceNonbreakingSpaces(ByVal doc As Object) As Long
    VT_ReplaceNonbreakingSpaces = VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(&HA0), " ", False, True)
End Function

Public Function VT_RemoveSpacesBeforePunctuation(ByVal doc As Object) As Long
    VT_RemoveSpacesBeforePunctuation = VistaTypeCore.Module1.VT_ReplaceAll(doc, " +([,.;:!?])", "$1", True, True)
End Function

Public Function VT_RemoveEmptyParagraphs(ByVal doc As Object) As Long
    VT_RemoveEmptyParagraphs = VistaTypeCore.Module1.VT_ReplaceAll(doc, "^$", "", True, True)
End Function

Public Function VT_NormalizeDashes(ByVal doc As Object) As Long
    Dim n As Long
    n = VistaTypeCore.Module1.VT_ReplaceAll(doc, " *" & ChrW(&H2013) & " *", ChrW(&H2013), True, True)
    n = n + VistaTypeCore.Module1.VT_ReplaceAll(doc, " *" & ChrW(&H2014) & " *", " " & ChrW(&H2014) & " ", True, True)
    VT_NormalizeDashes = n
End Function

Public Function VT_ExpandFractions(ByVal doc As Object) As Long
    Dim n As Long
    n = VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(&HBD), "1/2")
    n = n + VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(&HBC), "1/4")
    n = n + VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(&HBE), "3/4")
    VT_ExpandFractions = n
End Function

Public Function VT_ConvertHyperlinksToAddresses(ByVal doc As Object) As Long
    Dim links As Object, i As Long, link As Object, count As Long
    links = doc.getBookmarks()
    count = 0
    ' Hyperlink fields are handled by the dedicated text-field pass in the next tranche.
    VT_ConvertHyperlinksToAddresses = count
End Function

Public Function VT_SetSelectedTextSize(ByVal doc As Object, ByVal points As Double) As Long
    Dim viewCursor As Object
    viewCursor = doc.getCurrentController().getViewCursor()
    If viewCursor.isCollapsed() Then
        Err.Raise 1003, "VistaType", "Select text before changing its size."
    End If
    viewCursor.CharHeight = points
    VT_SetSelectedTextSize = Len(viewCursor.getString())
End Function
