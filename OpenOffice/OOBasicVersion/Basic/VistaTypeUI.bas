Option Explicit

' Seven-dialog toolbar UI mirrors LibreOffice toolbar.py group names and order.
' Command lists are progressively enabled as Basic parity work is completed.

Public Sub Convert()
    VT_OpenGroup "Convert", Array("ApplyLargePrint18pt", "SetSelectedText18pt", "PrepareDocument18pt")
End Sub
Public Sub Cleanup()
    VT_OpenGroup "Text cleanup", Array("CleanupCollapseUnderscores", "CleanupMultipleSpaces", "CleanupTabsToSpaces", "CleanupTabsAtParagraphEdges", "CleanupManualLineBreaks", "CleanupZeroWidthSpaces", "CleanupNonbreakingSpaces", "CleanupSpacesBeforePunctuation", "CleanupEmptyParagraphs", "CleanupDashSpacingBothSides", "CleanupFractions")
End Sub
Public Sub Styles()
    VT_OpenGroup "Paragraph and styles", Array("StylesVistaTypeColors", "SetSelectedText18pt")
End Sub
Public Sub Page()
    VT_OpenGroup "Page and graphics", Array("PageLetter1Inch", "PageLetter1InchBound", "PageLetter075Inch", "PageLetter075InchBound", "PageLetterHalfInch", "PageLetterHalfInchBound")
End Sub
Public Sub Contents()
    VT_OpenGroup "Contents and page numbers", Array()
End Sub
Public Sub Tables()
    VT_OpenGroup "Tables and lists", Array()
End Sub
Public Sub Tools()
    VT_OpenGroup "Tools", Array()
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
    VT_ShowError title, Error$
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
    VT_ShowError macroName, "This command is not implemented in the current Basic port, or could not be dispatched." & Chr(10) & Error$
End Sub
