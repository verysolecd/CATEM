
Option Explicit
'==========================================================================
' Cls_TopBarHandler.cls  -- ?????????????????????????? + ?????? + ????л???
'==========================================================================

Public WithEvents txtSearch As MSForms.TextBox
Public WithEvents chkDevMode As MSForms.CheckBox
Public WithEvents btnViewMode As MSForms.CommandButton

Public OnSearchChange As Object
Public OnDevModeToggle As Object
Public OnViewModeToggle As Object
Public OnSearchSubmit As Object

Private Sub txtSearch_Change()
    On Error Resume Next
    If Not OnSearchChange Is Nothing Then
        OnSearchChange.ApplySearch Trim$(txtSearch.tExt)
    End If
    On Error GoTo 0
End Sub

Private Sub txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error Resume Next
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        If Not OnSearchSubmit Is Nothing Then
            OnSearchSubmit.ExecuteFirstMatchedMacro
        End If
    ElseIf KeyCode = vbKeyEscape Then
        KeyCode = 0
        txtSearch.tExt = ""
    End If
    On Error GoTo 0
End Sub

Private Sub chkDevMode_Click()
    On Error Resume Next
    If Not OnDevModeToggle Is Nothing Then
        OnDevModeToggle.ApplyDevMode chkDevMode.Value
    End If
    On Error GoTo 0
End Sub

Private Sub btnViewMode_Click()
    On Error Resume Next
    If Not OnViewModeToggle Is Nothing Then
        OnViewModeToggle.ToggleViewMode
    End If
    On Error GoTo 0
End Sub
