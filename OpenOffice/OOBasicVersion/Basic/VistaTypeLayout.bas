Option Explicit

' Letter and tablet page-layout presets. Dimensions mirror LibreOffice page_layout.py.
' The binding allowance is applied to the inside/left margin when GutterMargin is absent.

Public Function VT_ApplyPageLayout(ByVal doc As Object, ByVal layoutKey As String) As String
    Dim widthIn As Double, heightIn As Double, marginIn As Double, bindingIn As Double
    Dim pages As Object, page As Object, names As Variant, i As Long, textWidth As Long
    Select Case layoutKey
        Case "Letter1Inch": widthIn = 8.5: heightIn = 11: marginIn = 1: bindingIn = 0
        Case "Letter1InchBound": widthIn = 8.5: heightIn = 11: marginIn = 1: bindingIn = 0.5
        Case "Letter075Inch": widthIn = 8.5: heightIn = 11: marginIn = 0.75: bindingIn = 0
        Case "Letter075InchBound": widthIn = 8.5: heightIn = 11: marginIn = 0.75: bindingIn = 0.375
        Case "LetterHalfInch": widthIn = 8.5: heightIn = 11: marginIn = 0.5: bindingIn = 0
        Case "LetterHalfInchBound": widthIn = 8.5: heightIn = 11: marginIn = 0.5: bindingIn = 0.25
        Case Else
            Err.Raise 1101, "VistaType", "Unknown or not-yet-ported page layout: " & layoutKey
    End Select
    pages = doc.getStyleFamilies().getByName("PageStyles")
    names = pages.getElementNames()
    For i = LBound(names) To UBound(names)
        page = pages.getByName(CStr(names(i)))
        If CStr(names(i)) = "Standard" Or page.isInUse() Then
            page.IsLandscape = False
            page.Width = VistaTypeCore.Module1.VT_InchesToHmm(widthIn)
            page.Height = VistaTypeCore.Module1.VT_InchesToHmm(heightIn)
            page.LeftMargin = VistaTypeCore.Module1.VT_InchesToHmm(marginIn + bindingIn)
            page.RightMargin = VistaTypeCore.Module1.VT_InchesToHmm(marginIn)
            page.TopMargin = VistaTypeCore.Module1.VT_InchesToHmm(marginIn)
            page.BottomMargin = VistaTypeCore.Module1.VT_InchesToHmm(marginIn)
            If VistaTypeCore.Module1.VT_HasProperty(page, "GutterMargin") Then
                page.GutterMargin = VistaTypeCore.Module1.VT_InchesToHmm(bindingIn)
                page.LeftMargin = VistaTypeCore.Module1.VT_InchesToHmm(marginIn)
            End If
        End If
    Next i
    page = pages.getByName("Standard")
    textWidth = VistaTypeCore.Module1.VT_GetTextWidthHmm(page)
    VT_ApplyPageLayout = layoutKey & "; text width (hmm): " & CStr(textWidth)
End Function
