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
    VT_OpenGroup "Paragraph and styles", Array("NormalizeLargePrintStyles", "SetLargePrintStyles18pt", "SetSelectedText18pt", "CleanupTabsAtParagraphEdges", "CleanupParagraphSpaceErrors", "CleanupAbbyyStyles", "CleanupEmptyParagraphs", "CleanupBlankParagraphRuns", "CleanupParagraphAfterImages", "ParagraphKeepWithNext", "ParagraphKeepLinesTogether", "ParagraphPageBreakBefore", "ParagraphSpaceAfter", "ParagraphTitleCase", "ParagraphCompressMath", "ParagraphFixSpacing", "StylesResetDirectFontSizes", "StylesRemoveUnused", "StylesUnifiedSizes", "StylesHeadings", "StylesCharacterSpacing", "StylesListIndents", "StylesBorders", "RefPagesTagParagraph", "RefPagesTagsOnOwnParagraph", "SetLargePrintStyles20pt", "SetSelectedText20pt", "SetLargePrintStyles22pt", "SetSelectedText22pt", "SetLargePrintStyles24pt", "SetSelectedText24pt", "SetLargePrintStyles26pt", "SetSelectedText26pt", "SetLargePrintStyles28pt", "SetSelectedText28pt", "SetLargePrintStyles30pt", "SetSelectedText30pt", "SetLargePrintStyles32pt", "SetSelectedText32pt", "SetLargePrintStyles34pt", "SetSelectedText34pt", "SetLargePrintStyles36pt", "SetSelectedText36pt", "SetLargePrintStyles38pt", "SetSelectedText38pt", "SetLargePrintStyles40pt", "SetSelectedText40pt", "SetLargePrintStyles42pt", "SetSelectedText42pt", "StylesVistaTypeColors", "ParagraphMarkAsCaption")
End Sub
Public Sub Page()
    VT_OpenGroup "Page and graphics", Array("ResizeLargePrintGraphics", "ParagraphPageBreakBefore", "PageSetup", "PageBreaksFromSections", "PageRemoveHeadersAndFooters", "PageTabStops", "PageBlack", "PageWhite", "PageToggleColor", "PageDisplayForLargePrint", "PageRefresh", "GraphicsInline", "TocFormatPageNumbers", "RefPagesAutoTag", "RefPagesTagParagraph", "RefPagesRemoveTag", "RefPagesTagsOnOwnParagraph", "RefPagesColorTags", "RefPagesFormatTagged", "RefPagesFormatStyled", "RefPagesHiddenNumber", "RefPagesFixAroundTables", "RefPagesValidate", "RefPagesFindCandidates", "RefPagesCount", "GraphicsShowDescriptions", "PageLetter1Inch", "PageLetter1InchBound", "PageLetter075Inch", "PageLetter075InchBound", "PageLetterHalfInch", "PageLetterHalfInchBound", "PageIpadMiniPortrait", "PageIpadMiniLandscape", "PageIpad11Portrait", "PageIpad11Landscape", "PageIpadPro11Portrait", "PageIpadPro11Landscape", "PageIpadAir13Portrait", "PageIpadAir13Landscape", "PageIpadPro13Portrait", "PageIpadPro13Landscape", "PageTablet97Portrait", "PageTablet97Landscape", "PageTablet101Portrait", "PageTablet101Landscape", "PageTablet102Portrait", "PageTablet102Landscape", "PageTablet105Portrait", "PageTablet105Landscape", "PageTablet11Portrait", "PageTablet11Landscape")
End Sub
Public Sub Contents()
    VT_OpenGroup "Contents and page numbers", Array("TocCleanText", "TocFormatPageNumbers", "RefPagesAutoTag", "RefPagesTagParagraph", "RefPagesRemoveTag", "RefPagesTagsOnOwnParagraph", "RefPagesColorTags", "RefPagesFormatTagged", "RefPagesFormatStyled", "RefPagesHiddenNumber", "RefPagesFixAroundTables", "RefPagesValidate", "RefPagesFindCandidates", "RefPagesCount")
End Sub
Public Sub Tables()
    VT_OpenGroup "Tables and lists", Array("FillEmptyLargePrintTableCells", "TransposeFirstLargePrintTable", "RefPagesFixAroundTables", "ListsToText", "ListsHorizontalToVertical", "TableToAccessibleList", "TableRowHeaderToList", "TableRowColumnHeaderToList", "TableToColumnText", "TableTranspose", "TableReflowTwoColumns", "TableReflowThreeColumns", "TableFillEmptyCells", "TableCleanText", "TableRepeatHeaderRow", "TableHeaderSetup", "TableCaseFirstRow", "TableCaseFirstColumn", "TableKeepTogether", "TablePicturesInline", "TableStyleCellsAndPictures", "TableTranscriberNote", "TableBorderWeight", "TableAllBorderWeights", "TableRemoveBlankLinesBefore", "TableCheckIntegrity", "TableColorYellowOnWhite", "TableColorGrayScale", "TableColorYellowOnBlack", "TableColorRemove", "PageTablet97Portrait", "PageTablet97Landscape", "PageTablet101Portrait", "PageTablet101Landscape", "PageTablet102Portrait", "PageTablet102Landscape", "PageTablet105Portrait", "PageTablet105Landscape", "PageTablet11Portrait", "PageTablet11Landscape")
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

Private Function VT_CommandLabel(ByVal macroName As String) As String
    Select Case macroName
        Case "CleanupCollapseUnderscores": VT_CommandLabel = "Collapse repeated underscores"
        Case "CleanupMultipleSpaces": VT_CommandLabel = "Remove multiple spaces"
        Case "CleanupUnderlinedTabs": VT_CommandLabel = "Replace underlined tabs with underscores"
        Case "CleanupTabsAtParagraphEdges": VT_CommandLabel = "Remove tabs at paragraph edges"
        Case "CleanupTabsToSpaces": VT_CommandLabel = "Replace tabs with a single space"
        Case "CleanupTabSpaceCombinations": VT_CommandLabel = "Remove tab and space combinations"
        Case "CleanupManualLineBreaks": VT_CommandLabel = "Replace manual line breaks with spaces"
        Case "CleanupZeroWidthSpaces": VT_CommandLabel = "Delete zero-width spaces"
        Case "CleanupNonbreakingSpaces": VT_CommandLabel = "Replace non-breaking spaces"
        Case "CleanupSpacesBeforePunctuation": VT_CommandLabel = "Remove spaces before punctuation"
        Case "CleanupParagraphSpaceErrors": VT_CommandLabel = "Remove spaces at paragraph edges"
        Case "CleanupHyphenSpacing": VT_CommandLabel = "Fix hyphen errors"
        Case "CleanupDashSpacingBothSides": VT_CommandLabel = "Put one space on each side of dashes"
        Case "CleanupSquareBullets": VT_CommandLabel = "Delete square bullet characters"
        Case "CleanupFractions": VT_CommandLabel = "Expand fraction characters"
        Case "CleanupOrdinals": VT_CommandLabel = "Take ordinals out of superscript"
        Case "CleanupSmallCaps": VT_CommandLabel = "Change small caps to all caps"
        Case "CleanupItalics": VT_CommandLabel = "Change italics to dashed underline"
        Case "CleanupStrongToBold": VT_CommandLabel = "Change Strong Emphasis to bold"
        Case "CleanupWhiteText": VT_CommandLabel = "Make white text automatic"
        Case "CleanupAbbyyStyles": VT_CommandLabel = "Fix ABBYY styles"
        Case "CleanupEmptyParagraphs": VT_CommandLabel = "Remove empty paragraphs"
        Case "CleanupBlankParagraphRuns": VT_CommandLabel = "Collapse runs of blank paragraphs"
        Case "CleanupParagraphAfterImages": VT_CommandLabel = "End the paragraph after inline pictures"
        Case "CleanupTextBoxesAndFrames": VT_CommandLabel = "Remove text boxes and frames"
        Case "CleanupBulletsAndNumbering": VT_CommandLabel = "Remove box bullets, bullets and numbering"
        Case "CleanupEnDashSpacing": VT_CommandLabel = "Remove spaces around en dashes"
        Case "CleanupEmDashSpacing": VT_CommandLabel = "Remove spaces around em dashes"
        Case "LinksShowAddressesAsText": VT_CommandLabel = "Replace link labels with their addresses"
        Case "LinksShowAddresses": VT_CommandLabel = "Show every link as its address"
        Case "LinksRemove": VT_CommandLabel = "Remove links and their formatting"
        Case "ParagraphKeepWithNext": VT_CommandLabel = "Toggle keep with next"
        Case "ParagraphKeepLinesTogether": VT_CommandLabel = "Toggle keep lines together"
        Case "ParagraphPageBreakBefore": VT_CommandLabel = "Toggle page break before"
        Case "ParagraphSpaceAfter": VT_CommandLabel = "Toggle space after"
        Case "ParagraphTitleCase": VT_CommandLabel = "Apply title case"
        Case "ParagraphCompressMath": VT_CommandLabel = "Compress linear math in this paragraph"
        Case "ParagraphFixSpacing": VT_CommandLabel = "Set paragraph spacing"
        Case "StylesResetDirectFontSizes": VT_CommandLabel = "Clear hand-applied font sizes"
        Case "StylesRemoveUnused": VT_CommandLabel = "Remove unused custom styles"
        Case "StylesUnifiedSizes": VT_CommandLabel = "Set the VistaType style sizes"
        Case "StylesHeadings": VT_CommandLabel = "Set the VistaType heading styles"
        Case "StylesCharacterSpacing": VT_CommandLabel = "Set the VistaType character spacing"
        Case "StylesListIndents": VT_CommandLabel = "Set the VistaType list indents"
        Case "StylesBorders": VT_CommandLabel = "Set the VistaType style borders"
        Case "PageSetup": VT_CommandLabel = "Apply the large-print page setup"
        Case "PageBreaksFromSections": VT_CommandLabel = "Replace section breaks with page breaks"
        Case "PageRemoveHeadersAndFooters": VT_CommandLabel = "Remove all headers and footers"
        Case "PageTabStops": VT_CommandLabel = "Set TOC and print page number tab stops"
        Case "PageBlack": VT_CommandLabel = "Black page"
        Case "PageWhite": VT_CommandLabel = "White page"
        Case "PageToggleColor": VT_CommandLabel = "Toggle page color"
        Case "PageDisplayForLargePrint": VT_CommandLabel = "Set the display for large print"
        Case "PageRefresh": VT_CommandLabel = "Update fields and indexes"
        Case "GraphicsInline": VT_CommandLabel = "Anchor every picture as a character"
        Case "TocCleanText": VT_CommandLabel = "Clean contents text"
        Case "TocFormatPageNumbers": VT_CommandLabel = "Format contents page numbers"
        Case "RefPagesAutoTag": VT_CommandLabel = "Tag reference page numbers"
        Case "RefPagesTagParagraph": VT_CommandLabel = "Tag this paragraph as a page number"
        Case "RefPagesRemoveTag": VT_CommandLabel = "Remove this paragraph's page tag"
        Case "RefPagesTagsOnOwnParagraph": VT_CommandLabel = "Start each page tag on its own paragraph"
        Case "RefPagesColorTags": VT_CommandLabel = "Color page tags red"
        Case "RefPagesFormatTagged": VT_CommandLabel = "Format tagged page numbers"
        Case "RefPagesFormatStyled": VT_CommandLabel = "Format Print Pg Num paragraphs"
        Case "RefPagesHiddenNumber": VT_CommandLabel = "Add hidden page numbers to the page number bar"
        Case "RefPagesFixAroundTables": VT_CommandLabel = "Check page numbers around tables"
        Case "RefPagesValidate": VT_CommandLabel = "Page tag validation"
        Case "RefPagesFindCandidates": VT_CommandLabel = "Possible page numbers"
        Case "RefPagesCount": VT_CommandLabel = "Tagged page numbers"
        Case "InsertFillInLine": VT_CommandLabel = "Insert a fill-in line"
        Case "InsertFillInToMargin": VT_CommandLabel = "Fill in to the right margin"
        Case "ListsToText": VT_CommandLabel = "Change automatic numbering to typed text"
        Case "ListsHorizontalToVertical": VT_CommandLabel = "Change one-row tables to vertical lists"
        Case "TableToAccessibleList": VT_CommandLabel = "Table to list"
        Case "TableRowHeaderToList": VT_CommandLabel = "Row header table to list"
        Case "TableRowColumnHeaderToList": VT_CommandLabel = "Row and column header table to list"
        Case "TableToColumnText": VT_CommandLabel = "Table to one paragraph per cell"
        Case "TableTranspose": VT_CommandLabel = "Transpose this table"
        Case "TableReflowTwoColumns": VT_CommandLabel = "Reflow table to 2 columns"
        Case "TableReflowThreeColumns": VT_CommandLabel = "Reflow table to 3 columns"
        Case "TableFillEmptyCells": VT_CommandLabel = "Fill empty cells in this table"
        Case "TableCleanText": VT_CommandLabel = "Clean this table's text"
        Case "TableRepeatHeaderRow": VT_CommandLabel = "Repeat the header row"
        Case "TableHeaderSetup": VT_CommandLabel = "Set up row and column headers"
        Case "TableCaseFirstRow": VT_CommandLabel = "Apply capitals to the first row"
        Case "TableCaseFirstColumn": VT_CommandLabel = "Apply capitals to the first column"
        Case "TableKeepTogether": VT_CommandLabel = "Keep table rows with the next"
        Case "TablePicturesInline": VT_CommandLabel = "Anchor this table's pictures as characters"
        Case "TableStyleCellsAndPictures": VT_CommandLabel = "Style cell paragraphs and pictures"
        Case "TableTranscriberNote": VT_CommandLabel = "Insert a transcriber note"
        Case "TableBorderWeight": VT_CommandLabel = "Set this table's border weight"
        Case "TableAllBorderWeights": VT_CommandLabel = "Set all table border weights"
        Case "TableRemoveBlankLinesBefore": VT_CommandLabel = "Remove blank lines before tables"
        Case "TableCheckIntegrity": VT_CommandLabel = "Table check"
        Case "TemplateAttach": VT_CommandLabel = "Attach the large-print template"
        Case "TemplateAttachAndConvert": VT_CommandLabel = "Attach the template and convert"
        Case "ReportCompatibility": VT_CommandLabel = "File format check"
        Case "StylesVistaTypeColors": VT_CommandLabel = "Apply the VistaType colors to styles"
        Case "TableColorYellowOnWhite": VT_CommandLabel = "Yellow and white bands on every table"
        Case "TableColorGrayScale": VT_CommandLabel = "Gray bands on every table"
        Case "TableColorYellowOnBlack": VT_CommandLabel = "Yellow on black bands on every table"
        Case "TableColorRemove": VT_CommandLabel = "Remove table colors"
        Case "ParagraphMarkAsCaption": VT_CommandLabel = "Mark this paragraph as a caption"
        Case "GraphicsShowDescriptions": VT_CommandLabel = "Show picture descriptions as captions"
        Case "PageLetter1Inch": VT_CommandLabel = "Page size: letter, 1 inch margins"
        Case "PageLetter1InchBound": VT_CommandLabel = "Page size: letter, 1 inch margins, bound with mirrored margins"
        Case "PageLetter075Inch": VT_CommandLabel = "Page size: letter, 0.75 inch margins"
        Case "PageLetter075InchBound": VT_CommandLabel = "Page size: letter, 0.75 inch margins, bound with mirrored margins"
        Case "PageLetterHalfInch": VT_CommandLabel = "Page size: letter, 0.5 inch margins"
        Case "PageLetterHalfInchBound": VT_CommandLabel = "Page size: letter, 0.5 inch margins, bound with mirrored margins"
        Case "PageIpadMiniPortrait": VT_CommandLabel = "Page size: iPad mini (A20 Pro), portrait"
        Case "PageIpadMiniLandscape": VT_CommandLabel = "Page size: iPad mini (A20 Pro), landscape"
        Case "PageIpad11Portrait": VT_CommandLabel = "Page size: iPad and iPad Air 11-inch, portrait"
        Case "PageIpad11Landscape": VT_CommandLabel = "Page size: iPad and iPad Air 11-inch, landscape"
        Case "PageIpadPro11Portrait": VT_CommandLabel = "Page size: iPad Pro 11-inch (M5), portrait"
        Case "PageIpadPro11Landscape": VT_CommandLabel = "Page size: iPad Pro 11-inch (M5), landscape"
        Case "PageIpadAir13Portrait": VT_CommandLabel = "Page size: iPad Air 13-inch, portrait"
        Case "PageIpadAir13Landscape": VT_CommandLabel = "Page size: iPad Air 13-inch, landscape"
        Case "PageIpadPro13Portrait": VT_CommandLabel = "Page size: iPad Pro 13-inch (M5), portrait"
        Case "PageIpadPro13Landscape": VT_CommandLabel = "Page size: iPad Pro 13-inch (M5), landscape"
        Case "PageTablet97Portrait": VT_CommandLabel = "Page size: older 9.7-inch tablet, portrait"
        Case "PageTablet97Landscape": VT_CommandLabel = "Page size: older 9.7-inch tablet, landscape"
        Case "PageTablet101Portrait": VT_CommandLabel = "Page size: older 10.1-inch tablet, portrait"
        Case "PageTablet101Landscape": VT_CommandLabel = "Page size: older 10.1-inch tablet, landscape"
        Case "PageTablet102Portrait": VT_CommandLabel = "Page size: older 10.2-inch tablet, portrait"
        Case "PageTablet102Landscape": VT_CommandLabel = "Page size: older 10.2-inch tablet, landscape"
        Case "PageTablet105Portrait": VT_CommandLabel = "Page size: older 10.5-inch tablet, portrait"
        Case "PageTablet105Landscape": VT_CommandLabel = "Page size: older 10.5-inch tablet, landscape"
        Case "PageTablet11Portrait": VT_CommandLabel = "Page size: older 11-inch tablet, portrait"
        Case "PageTablet11Landscape": VT_CommandLabel = "Page size: older 11-inch tablet, landscape"
        Case "PrepareDocument18pt": VT_CommandLabel = "Do everything at 18 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument20pt": VT_CommandLabel = "Do everything at 20 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument22pt": VT_CommandLabel = "Do everything at 22 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument24pt": VT_CommandLabel = "Do everything at 24 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument26pt": VT_CommandLabel = "Do everything at 26 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument28pt": VT_CommandLabel = "Do everything at 28 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument30pt": VT_CommandLabel = "Do everything at 30 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument32pt": VT_CommandLabel = "Do everything at 32 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument34pt": VT_CommandLabel = "Do everything at 34 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument36pt": VT_CommandLabel = "Do everything at 36 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument38pt": VT_CommandLabel = "Do everything at 38 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument40pt": VT_CommandLabel = "Do everything at 40 pt (tag page numbers, style, stripe tables)"
        Case "PrepareDocument42pt": VT_CommandLabel = "Do everything at 42 pt (tag page numbers, style, stripe tables)"
        Case Else: VT_CommandLabel = VT_PrettyName(macroName)
    End Select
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
        labels(i) = VT_CommandLabel(CStr(commands(i)))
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
