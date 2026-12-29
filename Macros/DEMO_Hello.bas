Attribute VB_Name = "DEMO_Hello"
Option Explicit
' {GP:测试宏} {Caption:你好世界} {ControlTipText:最简单的热导入测试}

Sub CATMain()
    MsgBox "你好！这是热导入测试宏。" & vbCrLf & _
           "当前时间: " & Now, vbInformation, "DEMO_Hello"
End Sub
