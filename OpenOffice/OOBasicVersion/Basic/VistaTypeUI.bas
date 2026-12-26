Option Explicit

' Seven-dialog toolbar UI mirrors LibreOffice toolbar.py group names and order.
' Command lists are progressively enabled as Basic parity work is completed.

Public Sub Convert()
    VT_OpenGroup "Convert", Array("ApplyLargePrint18pt", "ApplyLargePrint24pt", "RunLargePrintConversion18pt", "RunLargePrintConversion24pt", "ApplyLargePrint20pt", "ApplyLargePrint22pt", "ApplyLargePrint26pt", "ApplyLargePrint28pt", "ApplyLargePrint30pt", "ApplyLargePrint32pt", "ApplyLargePrint34pt", "ApplyLargePrint36pt", "ApplyLargePrint38pt", "ApplyLargePrint40pt", "ApplyLargePrint42pt", "PrepareDocument18pt", "PrepareDocument20pt", "PrepareDocument22pt", "PrepareDocument24pt", "PrepareDocument26pt", "PrepareDocument28pt", "PrepareDocument30pt", "PrepareDocument32pt", "PrepareDocument34pt", "PrepareDocument36pt", "PrepareDocument38pt", "PrepareDocument40pt", "PrepareDocument42pt")
End Sub
Public Sub Cleanup()
    VT_OpenGroup "Text cleanup", Array("CleanupLargePrintText", "CleanupCollapseUnderscores", "CleanupMultipleSpaces", "CleanupUnderlinedTabs", "CleanupTabsAtParagraphEdges", "CleanupTabsToSpaces", "CleanupTabSpaceCombinations", "CleanupManualLineBreaks", "CleanupZeroWidthSpaces", "CleanupNonbreakingSpaces", "CleanupSpacesBeforePunctuation", "CleanupParagraphSpaceErrors", "CleanupHyphenSpacing", "CleanupDashSpacingBothSides", "CleanupSquareBullets", "CleanupFractions", "CleanupOrdinals", "CleanupSmallCaps", "CleanupItalics", "CleanupStrongToBold", "CleanupWhiteText", "CleanupAbbyyStyles", "CleanupEmptyParagraphs", "CleanupBlankParagraphRuns", "CleanupParagraphAfterImages", "CleanupTextBoxesAndFrames", "CleanupBulletsAndNumbering", "CleanupEnDashSpacing", "CleanupEmDashSpacing")
End Sub
Public Sub Styles()
    VT_OpenGroup "Paragraph and styles", Array("NormalizeLargePrintStyles", "SetLargePrintStyles18pt", "SetSelectedText18pt", "ParagraphKeepWithNext", "ParagraphKeepLinesTogether", "ParagraphPageBreakBefore", "ParagraphSpaceAfter", "ParagraphTitleCase", "ParagraphCompressMath", "ParagraphFixSpacing", "StylesResetDirectFontSizes", "StylesRemoveUnused", "StylesUnifiedSizes", "StylesHeadings", "StylesCharacterSpacing", "StylesListIndents", "StylesBorders", "SetLargePrintStyles20pt", "SetSelectedText20pt", "SetLargePrintStyles22pt", "SetSelectedText22pt", "SetLargePrintStyles24pt", "SetSelectedText24pt", "SetLargePrintStyles26pt", "SetSelectedText26pt", "SetLargePrintStyles28pt", "SetSelectedText28pt", "SetLargePrintStyles30pt", "SetSelectedText30pt", "SetLargePrintStyles32pt", "SetSelectedText32pt", "SetLargePrintStyles34pt", "SetSelectedText34pt", "SetLargePrintStyles36pt", "SetSelectedText36pt", "SetLargePrintStyles38pt", "SetSelectedText38pt", "SetLargePrintStyles40pt", "SetSelectedText40pt", "SetLargePrintStyles42pt", "SetSelectedText42pt", "StylesVistaTypeColors", "ParagraphMarkAsCaption")
End Sub
Public Sub Page()
    VT_OpenGroup "Page and graphics", Array("ResizeLargePrintGraphics", "PageSetup", "PageBreaksFromSections", "PageRemoveHeadersAndFooters", "PageTabStops", "PageBlack", "PageWhite", "PageToggleColor", "PageDisplayForLargePrint", "PageRefresh", "GraphicsInline", "GraphicsShowDescriptions", "PageLetter1Inch", "PageLetter1InchBound", "PageLetter075Inch", "PageLetter075InchBound", "PageLetterHalfInch", "PageLetterHalfInchBound", "PageIpadMiniPortrait", "PageIpadMiniLandscape", "PageIpad11Portrait", "PageIpad11Landscape", "PageIpadPro11Portrait", "PageIpadPro11Landscape", "PageIpadAir13Portrait", "PageIpadAir13Landscape", "PageIpadPro13Portrait", "PageIpadPro13Landscape", "PageTablet97Portrait", "PageTablet97Landscape", "PageTablet101Portrait", "PageTablet101Landscape", "PageTablet102Portrait", "PageTablet102Landscape", "PageTablet105Portrait", "PageTablet105Landscape", "PageTablet11Portrait", "PageTablet11Landscape")
End Sub
Public Sub Contents()
    VT_OpenGroup "Contents and page numbers", Array("TocCleanText", "TocFormatPageNumbers", "RefPagesAutoTag", "RefPagesTagParagraph", "RefPagesRemoveTag", "RefPagesTagsOnOwnParagraph", "RefPagesColorTags", "RefPagesFormatTagged", "RefPagesFormatStyled", "RefPagesHiddenNumber", "RefPagesFixAroundTables", "RefPagesValidate", "RefPagesFindCandidates", "RefPagesCount")
End Sub
Public Sub Tables()
    VT_OpenGroup "Tables and lists", Array("FillEmptyLargePrintTableCells", "TransposeFirstLargePrintTable", "ListsToText", "ListsHorizontalToVertical", "TableToAccessibleList", "TableRowHeaderToList", "TableRowColumnHeaderToList", "TableToColumnText", "TableTranspose", "TableReflowTwoColumns", "TableReflowThreeColumns", "TableFillEmptyCells", "TableCleanText", "TableRepeatHeaderRow", "TableHeaderSetup", "TableCaseFirstRow", "TableCaseFirstColumn", "TableKeepTogether", "TablePicturesInline", "TableStyleCellsAndPictures", "TableTranscriberNote", "TableBorderWeight", "TableAllBorderWeights", "TableRemoveBlankLinesBefore", "TableCheckIntegrity", "TableColorYellowOnWhite", "TableColorGrayScale", "TableColorYellowOnBlack", "TableColorRemove")
End Sub
Public Sub Tools()
    VT_OpenGroup "Tools", Array("InsertCountedFillInLine", "InspectLargePrintSettings", "LinksShowAddressesAsText", "LinksShowAddresses", "LinksRemove", "InsertFillInLine", "InsertFillInToMargin", "TemplateAttach", "TemplateAttachAndConvert", "ReportCompatibility")
End Sub

Private Function VT_PrettyName(ByVal macroName As String) As String
    Dim i As Long, result As String, ch As String
    result = ""
    For i = 1 To Len(macroName)
        ch = Mid(macroName, i, 1)
        If i > 1 And ch >= "A" And ch <= "Z" Then result = result & " "
        result = result & ch
    Next i
    VT_PrettyName = result
End Function

Private Sub VT_OpenGroup(ByVal title As String, ByVal commands As Variant)
    On Error GoTo Failed
    Dim model As Object, dialog As Object, toolkit As Object, frame As Object
    Dim listModel As Object, runModel As Object, closeModel As Object
    Dim i As Long, labels() As String, selected As Long, macroName As String
    model = CreateUnoService("com.sun.star.awt.UnoControlDialogModel")
    model.PositionX = 80
    model.PositionY = 40
    model.Width = 220
    model.Height = 190
    model.Title = "VistaType: " & title
    listModel = model.createInstance("com.sun.star.awt.UnoControlListBoxModel")
    listModel.PositionX = 6
    listModel.PositionY = 6
    listModel.Width = 208
    listModel.Height = 158
    ReDim labels(UBound(commands))
    For i = LBound(commands) To UBound(commands)
        labels(i) = VT_PrettyName(CStr(commands(i)))
    Next i
    If UBound(commands) >= LBound(commands) Then
        listModel.StringItemList = labels
        listModel.SelectedItems = Array(0)
    End If
    model.insertByName("list", listModel)
    runModel = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
    runModel.PositionX = 110
    runModel.PositionY = 170
    runModel.Width = 50
    runModel.Height = 14
    runModel.Label = "~Run"
    runModel.PushButtonType = 1
    runModel.DefaultButton = True
    model.insertByName("run", runModel)
    closeModel = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
    closeModel.PositionX = 164
    closeModel.PositionY = 170
    closeModel.Width = 50
    closeModel.Height = 14
    closeModel.Label = "~Close"
    closeModel.PushButtonType = 2
    model.insertByName("close", closeModel)
    dialog = CreateUnoService("com.sun.star.awt.UnoControlDialog")
    dialog.setModel(model)
    frame = ThisComponent.getCurrentController().getFrame()
    toolkit = CreateUnoService("com.sun.star.awt.Toolkit")
    dialog.createPeer(toolkit, frame.getContainerWindow())
    If dialog.execute() = 1 Then
        selected = dialog.getControl("list").getSelectedItemPos()
        dialog.dispose()
        If selected >= 0 And selected <= UBound(commands) Then
            macroName = CStr(commands(selected))
            VT_DispatchMacro macroName
        End If
    Else
        dialog.dispose()
    End If
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError title, Error$
End Sub

Private Sub VT_DispatchMacro(ByVal macroName As String)
    Dim factory As Object, provider As Object, script As Object, uri As String
    On Error GoTo Failed
    uri = "vnd.sun.star.script:VistaTypeCommands.Module1." & macroName & "?language=Basic&location=application"
    factory = CreateUnoService("com.sun.star.script.provider.MasterScriptProviderFactory")
    provider = factory.createScriptProvider("")
    script = provider.getScript(uri)
    script.invoke(Array(), Array(), Array())
    Exit Sub
Failed:
    VistaTypeCore.Module1.VT_ShowError macroName, "This command is not implemented in the current Basic port, or could not be dispatched." & Chr(10) & Error$
End Sub
