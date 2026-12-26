Option Explicit

' VistaType Large Print - Apache OpenOffice Basic
' Shared UNO/document helpers. GPL-3.0-or-later.

Public Function VT_GetWriterDocument() As Object
    Dim doc As Object
    doc = ThisComponent
    If IsNull(doc) Or IsEmpty(doc) Then
        Err.Raise 1001, "VistaType", "No active document."
    End If
    If Not doc.supportsService("com.sun.star.text.TextDocument") Then
        Err.Raise 1002, "VistaType", "The active document is not a Writer document."
    End If
    VT_GetWriterDocument = doc
End Function

Public Function VT_HasProperty(ByVal o As Object, ByVal propertyName As String) As Boolean
    On Error GoTo Missing
    VT_HasProperty = o.getPropertySetInfo().hasPropertyByName(propertyName)
    Exit Function
Missing:
    VT_HasProperty = False
End Function

Public Function VT_TrySetProperty(ByVal o As Object, ByVal propertyName As String, ByVal value As Variant) As Boolean
    On Error GoTo Failed
    If Not VT_HasProperty(o, propertyName) Then GoTo Failed
    o.setPropertyValue(propertyName, value)
    VT_TrySetProperty = True
    Exit Function
Failed:
    VT_TrySetProperty = False
End Function

Public Function VT_ReplaceAll(ByVal doc As Object, ByVal findText As String, ByVal replaceText As String, Optional ByVal useRegex As Boolean = False, Optional ByVal caseSensitive As Boolean = True) As Long
    Dim descriptor As Object
    descriptor = doc.createReplaceDescriptor()
    descriptor.setSearchString(findText)
    descriptor.setReplaceString(replaceText)
    descriptor.SearchRegularExpression = useRegex
    descriptor.SearchCaseSensitive = caseSensitive
    descriptor.SearchWords = False
    VT_ReplaceAll = doc.replaceAll(descriptor)
End Function

Public Function VT_InchesToHmm(ByVal inches As Double) As Long
    VT_InchesToHmm = CLng(inches * 2540)
End Function

Public Function VT_GetTextWidthHmm(ByVal pageStyle As Object) As Long
    Dim gutter As Long
    gutter = 0
    If VT_HasProperty(pageStyle, "GutterMargin") Then gutter = pageStyle.GutterMargin
    VT_GetTextWidthHmm = pageStyle.Width - pageStyle.LeftMargin - pageStyle.RightMargin - gutter
End Function

Public Sub VT_ShowError(ByVal title As String, ByVal message As String)
    MsgBox message, 16, "VistaType: " & title
End Sub

Public Sub VT_ShowInfo(ByVal title As String, ByVal message As String)
    MsgBox message, 64, "VistaType: " & title
End Sub
