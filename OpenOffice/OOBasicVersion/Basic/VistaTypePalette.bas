Option Explicit

' VistaType visual constants and first-pass style application for Apache OpenOffice.

Public Const VT_BLACK As Long = 0
Public Const VT_WHITE As Long = 16777215
Public Const VT_YELLOW_HIGHLIGHT As Long = 16777051
Public Const VT_YELLOW_TEXT As Long = 16776960
Public Const VT_PRODNOTE_RED As Long = 15663104
Public Const VT_BAR_PINK As Long = 16032724

Public Function VT_EnsureParagraphStyle(ByVal doc As Object, ByVal styleName As String) As Object
    Dim styles As Object, style As Object
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    If Not styles.hasByName(styleName) Then
        style = doc.createInstance("com.sun.star.style.ParagraphStyle")
        styles.insertByName(styleName, style)
    End If
    VT_EnsureParagraphStyle = styles.getByName(styleName)
End Function

Public Function VT_EnsureCharacterStyle(ByVal doc As Object, ByVal styleName As String) As Object
    Dim styles As Object, style As Object
    styles = doc.getStyleFamilies().getByName("CharacterStyles")
    If Not styles.hasByName(styleName) Then
        style = doc.createInstance("com.sun.star.style.CharacterStyle")
        styles.insertByName(styleName, style)
    End If
    VT_EnsureCharacterStyle = styles.getByName(styleName)
End Function

Public Function VT_ApplyPaletteStyles(ByVal doc As Object, Optional ByVal baseFontSize As Double = 18) As Long
    Dim style As Object, names As Variant, colors As Variant, i As Long, changed As Long
    names = Array("Box Black", "Box Blue", "Box Red", "Box White", "Box Orange", "Box Violet", "Para Aqua", "Para Blue", "Para Green", "Para Tan", "Para Yellow", "Para Black", "Para Black Inverted", "Print Pg Num", "Prodnote")
    colors = Array(VT_BLACK, 4873727, 16711680, VT_WHITE, 14965293, 12583161, 8255983, 6605055, 65380, 13805923, VT_YELLOW_HIGHLIGHT, VT_BLACK, VT_BLACK, VT_BAR_PINK, VT_YELLOW_HIGHLIGHT)
    changed = 0
    For i = LBound(names) To UBound(names)
        style = VT_EnsureParagraphStyle(doc, CStr(names(i)))
        If Left(CStr(names(i)), 4) = "Para" Or names(i) = "Print Pg Num" Or names(i) = "Prodnote" Then
            If VistaTypeCore.Module1.VT_HasProperty(style, "ParaBackColor") Then style.ParaBackColor = CLng(colors(i))
            If VistaTypeCore.Module1.VT_HasProperty(style, "ParaBackTransparent") Then style.ParaBackTransparent = False
        End If
        changed = changed + 1
    Next i
    style = VT_EnsureParagraphStyle(doc, "Print Pg Num")
    style.CharHeight = baseFontSize
    VT_ApplyPaletteStyles = changed
End Function

Public Function VT_ApplyLargePrintStyles(ByVal doc As Object, ByVal baseFontSize As Double) As Long
    Dim styles As Object, style As Object, names As Variant, i As Long
    Dim headingNames As Variant, factors As Variant, changed As Long, headingSize As Double
    If baseFontSize < 12 Or baseFontSize > 72 Then Err.Raise 1301, "VistaType", "Base font size must be between 12 and 72 points."
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    names = Array("Standard", "Text body", "List", "List 1")
    For i = LBound(names) To UBound(names)
        If styles.hasByName(CStr(names(i))) Then
            style = styles.getByName(CStr(names(i)))
            If VistaTypeCore.Module1.VT_HasProperty(style, "CharFontName") Then style.setPropertyValue("CharFontName", "Atkinson Hyperlegible Next")
            If VistaTypeCore.Module1.VT_HasProperty(style, "CharHeight") Then style.setPropertyValue("CharHeight", baseFontSize)
            changed = changed + 1
        End If
    Next i
    headingNames = Array("Heading 1", "Heading 2", "Heading 3", "Heading 4", "Heading 5")
    factors = Array(1.45, 1.25, 1.12, 1.05, 1)
    For i = LBound(headingNames) To UBound(headingNames)
        If styles.hasByName(CStr(headingNames(i))) Then
            style = styles.getByName(CStr(headingNames(i)))
            If VistaTypeCore.Module1.VT_HasProperty(style, "CharFontName") Then style.setPropertyValue("CharFontName", "Atkinson Hyperlegible Next")
            headingSize = Round(baseFontSize * factors(i), 1)
            If headingSize > 72 Then headingSize = 72
            If VistaTypeCore.Module1.VT_HasProperty(style, "CharHeight") Then style.setPropertyValue("CharHeight", headingSize)
            changed = changed + 1
        End If
    Next i
    VT_ApplyLargePrintStyles = changed
End Function
