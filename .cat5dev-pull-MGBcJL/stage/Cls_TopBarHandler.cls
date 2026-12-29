
Option Explicit
'==========================================================================
' Cls_TopBarHandler.cls  -- 顶部栏控件事件代理  (Step 4 配套)
'--------------------------------------------------------------------------
' 动态创建的 txtSearch / chkDevMode 没有设计期事件绑定，
' 用本类的 WithEvents 接管它们的 Change / Click 事件。
'==========================================================================

Public WithEvents txtSearch As MSForms.TextBox

Public WithEvents chkDevMode As MSForms.CheckBox


' 由主窗体注入：当搜索框内容变化时回调主窗体的重绘方法
Public OnSearchChange As Object
Public OnDevModeToggle As Object


Private Sub txtSearch_Change()
    On Error Resume Next
    If Not OnSearchChange Is Nothing Then
        OnSearchChange.ApplySearch Trim$(txtSearch.tExt)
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
