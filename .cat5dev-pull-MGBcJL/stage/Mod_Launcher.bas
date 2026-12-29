Option Explicit
'==========================================================================
' Mod_Launcher.bas  -- 启动入口（CATIA Alt+F8 调用）
'--------------------------------------------------------------------------
' 在 CATIA 中按 Alt+F8 -> 选 Mod_Launcher.CATMain -> 运行
'==========================================================================

Sub CATMain()
    Dim menu As FRM_catem
    Set menu = New FRM_catem
    menu.Show vbModeless
End Sub
