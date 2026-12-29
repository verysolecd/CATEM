Option Explicit
' {GP:视图工具}
' {Caption:背景颜色切换}
' {ControlTipText:白/深蓝背景一键切换}

Sub CATMain()
    On Error GoTo ErrHandler

    If CATIA.Windows.Count < 1 Then
        MsgBox "没有打开的窗口", vbExclamation
        Exit Sub
    End If

    Dim oViewer As Object
    Set oViewer = CATIA.ActiveWindow.ActiveViewer

    Dim curColor(2) As Variant
    oViewer.GetBackgroundColor curColor

    If curColor(0) = 1 And curColor(1) = 1 And curColor(2) = 1 Then
        oViewer.PutBackgroundColor Array(0.2, 0.2, 0.4)
        MsgBox "已切换为深蓝背景", vbInformation, "背景切换"
    Else
        oViewer.PutBackgroundColor Array(1, 1, 1)
        MsgBox "已切换为白色背景", vbInformation, "背景切换"
    End If

    oViewer.Reframe
    Exit Sub

ErrHandler:
    MsgBox "背景切换失败: " & Err.Description, vbCritical
End Sub
