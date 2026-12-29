
Option Explicit
' {GP:文档工具}
' {Caption:当前文档信息}
' {ControlTipText:显示当前激活文档的类型与路径}

Sub CATMain()
    On Error Resume Next

    Dim oDoc As Object
    Set oDoc = CATIA.ActiveDocument

    If oDoc Is Nothing Then
        MsgBox "没有激活的文档", vbExclamation, "文档信息"
        Exit Sub
    End If

    Dim info As String
    info = "文档类型: " & TypeName(oDoc) & vbCrLf
    info = info & "文档名称: " & oDoc.Name & vbCrLf

    Dim docPath As String
    docPath = ""
    On Error Resume Next
    docPath = oDoc.Path
    On Error GoTo 0
    If docPath = "" Then docPath = "(未保存)"
    info = info & "文档路径: " & docPath & vbCrLf

    info = info & "打开窗口数: " & CATIA.Windows.Count

    MsgBox info, vbInformation, "当前文档信息"
End Sub
