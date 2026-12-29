Option Explicit
'==========================================================================
' Mod_DynamicRunner.bas  -- 常驻调度模块（必须预编译进 .catvba 模块表）
'--------------------------------------------------------------------------
' 职责：
'   CATIA 的 ExecuteScript 走【已编译模块表】，不认运行时 VBComponents.Import
'   的新模块。本模块一开始就编译进磁盘 .catvba，永久存在于模块表中。
'
'   DevMode 下，Cls_BtnHandler 会通过 CodeModule 动态改写 RunTarget 的代码体，
'   把它替换成 "Call <业务模块名>.CATMain"。VBA 引擎会即时编译这个改动，
'   从而调起刚 Import 的业务模块。
'
'   静态调用 Mod_DynamicRunner.RunTarget 即可，无需 ExecuteScript。
'==========================================================================

Public Sub RunTarget()
    ' 占位体。DevMode 下会被 Cls_BtnHandler 用 CodeModule.ReplaceLine 重写为：
    '     Call <ModuleName>.<EntryPoint>
    ' 请勿在此写任何业务逻辑。
End Sub
