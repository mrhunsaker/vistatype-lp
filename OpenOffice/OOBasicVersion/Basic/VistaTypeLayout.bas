Option Explicit

' Page presets mirror LibreOffice page_layout.py: 6 Letter layouts and 20
' tablet layouts. AOO fallback adds the binding allowance to the left margin.
Public Function VT_ApplyPageLayout(ByVal doc As Object, ByVal layoutKey As String) As String
    Dim widthIn As Double, heightIn As Double, marginIn As Double, bindingIn As Double
    Dim pages As Object, page As Object, names As Variant, i As Long, textWidth As Long
    Dim key As String, portrait As Boolean
    Select Case layoutKey
        Case "Letter1Inch": widthIn = 8.5: heightIn = 11: marginIn = 1
        Case "Letter1InchBound": widthIn = 8.5: heightIn = 11: marginIn = 1: bindingIn = 0.5
        Case "Letter075Inch": widthIn = 8.5: heightIn = 11: marginIn = 0.75
        Case "Letter075InchBound": widthIn = 8.5: heightIn = 11: marginIn = 0.75: bindingIn = 0.375
        Case "LetterHalfInch": widthIn = 8.5: heightIn = 11: marginIn = 0.5
        Case "LetterHalfInchBound": widthIn = 8.5: heightIn = 11: marginIn = 0.5: bindingIn = 0.25
        Case Else
            key = layoutKey
            portrait = (Right(key, 8) = "Portrait")
            If Right(key, 9) = "Landscape" Then key = Left(key, Len(key) - 9)
            If Right(key, 8) = "Portrait" Then key = Left(key, Len(key) - 8)
            marginIn = 0.2
            Select Case key
                Case "IpadMini": widthIn = 4.64: heightIn = 7.1
                Case "Ipad11": widthIn = 6.21: heightIn = 8.94
                Case "IpadPro11": widthIn = 6.32: heightIn = 9.17
                Case "IpadAir13": widthIn = 7.76: heightIn = 10.35
                Case "IpadPro13": widthIn = 7.82: heightIn = 10.42
                Case "Tablet97": widthIn = 5.82: heightIn = 7.76
                Case "Tablet101": widthIn = 5.33: heightIn = 8.52
                Case "Tablet102": widthIn = 6.14: heightIn = 8.18
                Case "Tablet105": widthIn = 6.32: heightIn = 8.42
                Case "Tablet11": widthIn = 6.3: heightIn = 9.01
                Case Else: Err.Raise 1101, "VistaType", "Unknown page layout: " & layoutKey
            End Select
            If Not portrait Then
                Dim swap As Double
                swap = widthIn: widthIn = heightIn: heightIn = swap
            End If
    End Select
    pages = doc.getStyleFamilies().getByName("PageStyles")
    names = pages.getElementNames()
    For i = LBound(names) To UBound(names)
        page = pages.getByName(CStr(names(i)))
        If CStr(names(i)) = "Standard" Or page.isInUse() Then
            page.IsLandscape = (widthIn > heightIn)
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
