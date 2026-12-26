Option Explicit

' Native Basic text transformations. Search behavior uses Writer's own
' Search/Replace descriptor so regex syntax follows the office runtime.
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
    Dim glyphs As Variant, values As Variant, i As Long, n As Long
    glyphs = Array(&HBD, &HBC, &HBE, &H2153, &H2154, &H2155, &H2156, &H2157, &H2158, &H2159, &H215A, &H215B, &H215C, &H215D, &H215E, &H2150, &H2151, &H2152)
    values = Array("1/2", "1/4", "3/4", "1/3", "2/3", "1/5", "2/5", "3/5", "4/5", "1/6", "5/6", "1/8", "3/8", "5/8", "7/8", "1/7", "1/9", "1/10")
    For i = LBound(glyphs) To UBound(glyphs)
        n = n + VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(glyphs(i)), CStr(values(i)), False, True)
    Next i
    VT_ExpandFractions = n
End Function
Public Function VT_ReplaceSquareBullets(ByVal doc As Object) As Long
    VT_ReplaceSquareBullets = VistaTypeCore.Module1.VT_ReplaceAll(doc, ChrW(&H25AA), "", False, True)
End Function
Public Function VT_RemoveParagraphEdgeSpaces(ByVal doc As Object) As Long
    Dim n As Long
    n = VistaTypeCore.Module1.VT_ReplaceAll(doc, "^ +", "", True, True)
    n = n + VistaTypeCore.Module1.VT_ReplaceAll(doc, " +$", "", True, True)
    VT_RemoveParagraphEdgeSpaces = n
End Function
Public Function VT_RemoveTabSpaceCombinations(ByVal doc As Object) As Long
    VT_RemoveTabSpaceCombinations = VistaTypeCore.Module1.VT_ReplaceAll(doc, "(" & Chr(9) & "+ *)|([ ]+" & Chr(9) & "+)", "", True, True)
End Function
Public Function VT_NormalizeLegacyHyphens(ByVal doc As Object) As Long
    VT_NormalizeLegacyHyphens = VistaTypeCore.Module1.VT_ReplaceAll(doc, " +- +", "-", True, True)
End Function
Public Function VT_SetSelectedTextSize(ByVal doc As Object, ByVal points As Double) As Long
    Dim viewCursor As Object
    viewCursor = doc.getCurrentController().getViewCursor()
    If viewCursor.isCollapsed() Then Err.Raise 1003, "VistaType", "Select text before changing its size."
    VT_SetSelectedTextSize = Len(viewCursor.getString())
    viewCursor.CharHeight = points
End Function

Public Function VT_NormalizeEnDash(ByVal doc As Object) As Long
    VT_NormalizeEnDash = VistaTypeCore.Module1.VT_ReplaceAll(doc, " *" & ChrW(&H2013) & " *", ChrW(&H2013), True, True)
End Function
Public Function VT_NormalizeEmDash(ByVal doc As Object) As Long
    VT_NormalizeEmDash = VistaTypeCore.Module1.VT_ReplaceAll(doc, " *" & ChrW(&H2014) & " *", ChrW(&H2014), True, True)
End Function
