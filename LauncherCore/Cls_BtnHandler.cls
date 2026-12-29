
Option Explicit
'==========================================================================
' Cls_BtnHandler.cls  -- 动态按钮事件代理（强制落盘保存 + 单槽位动态重建）
'--------------------------------------------------------------------------
' 彻底解决两个核心痛点：
'   1. 解决“新模块未复制到快照内”：SaveSandboxProjectQuietly 恢复了 VBE 保存
'      兜底机制（当 apcProj.Save 静默失效时，自动通过 VBE 触发 Ctrl+S 强制落盘，
'      并严格校验 sandboxProj.Saved = True），确保磁盘 DevSandbox.catvba 100% 同步；
'   2. 解决“槽位文件堆积与 Error 70 锁死”：每次刷新槽位时，主动关闭并移除旧槽位在
'      VBE 中的挂载（释放文件句柄）并直接删除旧槽位文件，始终只保留 1 个活跃槽位。
'==========================================================================

Public WithEvents Btn As MSForms.CommandButton
Public MacroInfo As Cls_MacroItem
Public IsDevMode As Boolean
Public AllMacros As Collection
Public ImportCache As Collection     ' 窗体级 FileDateTime 缓存（未修改文件 0ms 跳过）

' CATIA Automation 官方枚举：catScriptLibraryTypeVBAProject = 2
Private Const SCRIPT_LIB_VBA As Long = 2
Private Const COMMON_LIB_DIR As String = "_CommonLib"
Private Const SLOT_PREFIX As String = "CATEM_ExecSlot_"


Private Sub Btn_Click()
    On Error GoTo ErrHandler

    If Me.MacroInfo.IsExternalCatvba Then
        ' 轨道 1：外部独立 .catvba 稳态包 -> 直接跨工程执行
        ExecuteCatvbaScript Me.MacroInfo.filePath, Me.MacroInfo.moduleName, Me.MacroInfo.EntryPoint
    ElseIf Me.IsDevMode Then
        ' 轨道 2：开发态 -> 本地源码增量导入沙盒 + 强制落盘 + 干净单槽位执行
        RunInIsolatedSandbox Me.MacroInfo
    Else
        ' 轨道 3：发布态 -> 业务模块已固化在自身磁盘 .catvba 中，直接执行
        ExecuteCatvbaScript Mod_VbaEnv.GetSelfVbaPath(), Me.MacroInfo.moduleName, Me.MacroInfo.EntryPoint
    End If
    Exit Sub

ErrHandler:
    Dim msg As String
    msg = "执行宏失败：" & vbCrLf & _
          " 按钮   ：" & Me.MacroInfo.CaptionText & vbCrLf & _
          " 目标   ：" & Me.MacroInfo.moduleName & "." & Me.MacroInfo.EntryPoint & vbCrLf & _
          " 错误   ：" & Err.Description & vbCrLf & _
          " 错误号：" & Err.Number
    MsgBox msg, vbCritical, "CAT_Macro_Launcher"
End Sub


'==========================================================================
' 沙盒隔离增量热加载 + 强制落盘 + 干净单槽位执行
'==========================================================================
Private Sub RunInIsolatedSandbox(ByVal entryItem As Cls_MacroItem)
    Dim sandboxPath As String
    sandboxPath = Mod_VbaEnv.GetCurrentVbaFolder() & "DevSandbox.catvba"

    ' 1. 锁定已挂载的独立沙盒工程
    Dim sandboxProj As Object
    Set sandboxProj = GetMountedSandboxProject(sandboxPath)
    If sandboxProj Is Nothing Then
        Err.Raise vbObjectError + 515, "Cls_BtnHandler", _
                  "未检测到已挂载的沙盒工程：" & vbCrLf & sandboxPath & vbCrLf & vbCrLf & _
                  "请在 CATIA 中按 Alt+F8 -> 点击 [宏库...] -> [添加现有库]，" & vbCrLf & _
                  "选择一次该 DevSandbox.catvba（仅需操作一次，CATIA 会永久记住）。"
    End If

    ' 2. 收集待导入的本地模块（_CommonLib 全局依赖 + 当前目录业务依赖）
    Dim clsList As New Collection
    Dim frmList As New Collection
    Dim basList As New Collection
    Dim allowedNames As Object
    Set allowedNames = CreateObject("Scripting.Dictionary")
    allowedNames.CompareMode = vbTextCompare

    Dim thisFolder As String
    Dim macrosRoot As String
    Dim commonFolder As String
    thisFolder = entryItem.folderPath
    macrosRoot = Mod_VbaEnv.GetMacrosRootFolder()
    commonFolder = macrosRoot & COMMON_LIB_DIR & Chr$(92)

    ' 2.1 先收集 _CommonLib 下的全部公共依赖
    CollectFolderModules commonFolder, clsList, frmList, basList, allowedNames

    ' 2.2 再收集当前业务宏及同目录依赖
    If StrComp(thisFolder, macrosRoot, vbTextCompare) = 0 Then
        AddModuleToTypedList entryItem, clsList, frmList, basList, allowedNames
    ElseIf StrComp(thisFolder, commonFolder, vbTextCompare) <> 0 Then
        CollectFolderModules thisFolder, clsList, frmList, basList, allowedNames
    End If

    ' 3. 清理沙盒中不属于本次依赖集的残留组件（防跨目录同名模块污染）
    Dim hasChanged As Boolean
    hasChanged = CleanupStaleComponents(sandboxProj, allowedNames)

    ' 4. 增量导入本地文件（严格按 .cls -> .frm -> .bas 顺序，仅重导修改过的文件）
    If ImportIfModified(sandboxProj, clsList) Then hasChanged = True
    If ImportIfModified(sandboxProj, frmList) Then hasChanged = True
    If ImportIfModified(sandboxProj, basList) Then hasChanged = True

    ' 5. 确认目标模块确实已在沙盒内存组件列表中
    If Not HasComponent(sandboxProj, entryItem.moduleName) Then
        Err.Raise vbObjectError + 522, "Cls_BtnHandler", _
                  "模块 [" & entryItem.moduleName & "] 未能导入沙盒工程。" & vbCrLf & _
                  "请检查文件头部 Attribute VB_Name 是否与文件名一致：" & entryItem.filePath
    End If

    ' 6. 【关键修复】强制落盘保存 DevSandbox.catvba（含 VBE Ctrl+S 兜底，确保新模块真正写入磁盘）
    If hasChanged Or Not sandboxProj.Saved Then
        SaveSandboxProjectStrict sandboxProj, sandboxPath
        hasChanged = True
    End If

    ' 7. 同步到干净单槽位（自动卸除旧槽位句柄并替换，始终只保留 1 个最新槽位）
    Dim slotPath As String
    slotPath = SyncCleanSingleSlot(sandboxPath, hasChanged)

    ' 8. 通过官方 SystemService.ExecuteScript 执行最新槽位
    ExecuteCatvbaScript slotPath, entryItem.moduleName, entryItem.EntryPoint
End Sub


'==========================================================================
' 严格落盘保存 DevSandbox.catvba（APC 保存 + VBE 保存双重保障，确保新模块写入磁盘）
'==========================================================================
Private Sub SaveSandboxProjectStrict(ByVal vbProj As Object, ByVal sandboxPath As String)
    On Error Resume Next

    ' 方式 1：尝试 APC 工程接口保存
    Dim apc As Object
    Set apc = GetApcHost()
    If Not apc Is Nothing Then
        Dim apcProj As Object
        For Each apcProj In apc.Projects
            Dim dispName As String
            dispName = ""
            dispName = apcProj.DisplayName
            If StrComp(dispName, sandboxPath, vbTextCompare) = 0 Then
                apcProj.Save
                If vbProj.Saved Then
                    On Error GoTo 0
                    Exit Sub
                End If
                Exit For
            End If
        Next apcProj
    End If
    Err.Clear

    ' 方式 2（兜底必杀）：通过 VBE 激活沙盒工程并执行标准 Save 命令（Id:=3）
    Dim vbeObj As Object
    Set vbeObj = vbProj.vbe
    If Not vbeObj Is Nothing Then
        Dim prevVisible As Boolean
        prevVisible = vbeObj.MainWindow.Visible
        vbeObj.MainWindow.Visible = True
        Set vbeObj.ActiveVBProject = vbProj
        If vbProj.VBComponents.Count > 0 Then
            vbProj.VBComponents(vbProj.VBComponents.Count).Activate
        End If
        DoEvents

        Dim saveCtrl As Object
        Set saveCtrl = vbeObj.CommandBars.FindControl(Id:=3)
        If Not saveCtrl Is Nothing Then
            saveCtrl.Execute
            DoEvents
        End If

        vbeObj.MainWindow.Visible = prevVisible
    End If
    Err.Clear
    On Error GoTo 0

    ' 严格校验是否已落盘，若仍未保存则清除缓存并明确提示，绝不拿旧磁盘文件去拷贝
    If Not vbProj.Saved Then
        Set Me.ImportCache = New Collection
        Err.Raise vbObjectError + 521, "Cls_BtnHandler.SaveSandboxProjectStrict", _
                  "沙盒工程 DevSandbox.catvba 自动保存未生效，新模块未能写入磁盘。" & vbCrLf & _
                  "请打开 VBE (Alt+F11) 选中 DevSandbox 按一次 Ctrl+S 后再试。"
    End If
End Sub


'==========================================================================
' 干净单槽位同步：卸载旧槽位 VBE 挂载 -> 释放文件锁 -> 仅保留 1 个最新槽位
'==========================================================================
Private Function SyncCleanSingleSlot(ByVal sandboxPath As String, ByVal needRefresh As Boolean) As String
    Dim sep As String
    sep = Chr$(92)

    Dim tempDir As String
    tempDir = Environ$("TEMP")
    If Len(tempDir) = 0 Then tempDir = Mod_VbaEnv.GetCurrentVbaFolder()
    If Right$(tempDir, 1) <> sep Then tempDir = tempDir & sep

    Dim activeSlot As String
    activeSlot = GetCachedStamp("__ACTIVE_EXEC_SLOT__")

    ' 1. 如果代码/依赖无任何变更，且当前记录的槽位文件仍存在 -> 0ms 直接复用
    If Not needRefresh And Len(activeSlot) > 0 Then
        If Len(Dir$(activeSlot)) > 0 Then
            SyncCleanSingleSlot = activeSlot
            Exit Function
        End If
    End If

    ' 2. 主动从 APC 与 VBE 中卸载所有历史槽位工程（释放 VBE 工程栏堆积与磁盘文件句柄）
    UnloadSlotProjectsFromHost

    ' 3. 尝试清理磁盘上的旧槽位文件
    On Error Resume Next
    Kill tempDir & SLOT_PREFIX & "*.catvba"
    Err.Clear
    On Error GoTo 0

    ' 4. 优先写入 0 号槽位；若极少数情况下 0 号仍被系统延迟释放占用，自动写入 1 号并清除缓存记录
    Dim idx As Long
    Dim candidatePath As String
    For idx = 0 To 20
        candidatePath = tempDir & SLOT_PREFIX & CStr(idx) & ".catvba"
        If TryBinaryCopyFile(sandboxPath, candidatePath) Then
            SetCachedStamp "__ACTIVE_EXEC_SLOT__", candidatePath
            SyncCleanSingleSlot = candidatePath
            Exit Function
        End If
    Next idx

    Err.Raise vbObjectError + 523, "Cls_BtnHandler.SyncCleanSingleSlot", _
              "无法写入执行槽位文件：" & tempDir
End Function


'==========================================================================
' 从 APC 与 VBE 宿主中彻底卸载历史槽位工程（防止工程列表堆积 + 解除文件锁）
'==========================================================================
Private Sub UnloadSlotProjectsFromHost()
    On Error Resume Next
    Dim apc As Object
    Set apc = GetApcHost()
    If apc Is Nothing Then Exit Sub

    Dim i As Long
    Dim apcProj As Object
    Dim dispName As String
    For i = apc.Projects.Count To 1 Step -1
        Set apcProj = apc.Projects(i)
        dispName = ""
        dispName = apcProj.DisplayName
        If InStr(1, dispName, SLOT_PREFIX, vbTextCompare) > 0 Then
            apcProj.Close False
        End If
    Next i
    Err.Clear

    Dim vbeObj As Object
    Set vbeObj = apc.vbe
    If Not vbeObj Is Nothing Then
        Dim vbProj As Object
        Dim projFile As String
        For i = vbeObj.VBProjects.Count To 1 Step -1
            Set vbProj = vbeObj.VBProjects(i)
            projFile = ""
            projFile = vbProj.fileName
            If InStr(1, projFile, SLOT_PREFIX, vbTextCompare) > 0 Then
                vbeObj.VBProjects.Remove vbProj
            End If
        Next i
    End If
    Err.Clear
    On Error GoTo 0
End Sub


Private Function TryBinaryCopyFile(ByVal srcPath As String, ByVal dstPath As String) As Boolean
    On Error GoTo CopyFailed

    If Len(Dir$(dstPath)) > 0 Then
        Kill dstPath
    End If

    Dim fSrc As Integer, fDst As Integer
    Dim fileLenBytes As Long
    Dim buf() As Byte

    fSrc = FreeFile
    Open srcPath For Binary Access Read Shared As #fSrc
        fileLenBytes = LOF(fSrc)
        If fileLenBytes > 0 Then
            ReDim buf(0 To fileLenBytes - 1)
            Get #fSrc, , buf
        End If
    Close #fSrc

    fDst = FreeFile
    Open dstPath For Binary Access Write Lock Read Write As #fDst
        If fileLenBytes > 0 Then
            Put #fDst, , buf
        End If
    Close #fDst

    TryBinaryCopyFile = True
    Exit Function

CopyFailed:
    On Error Resume Next
    If fSrc <> 0 Then Close #fSrc
    If fDst <> 0 Then Close #fDst
    Err.Clear
    TryBinaryCopyFile = False
End Function


Private Sub CollectFolderModules(ByVal targetFolder As String, _
                                 ByRef clsList As Collection, _
                                 ByRef frmList As Collection, _
                                 ByRef basList As Collection, _
                                 ByRef allowedNames As Object)
    Dim mItem As Cls_MacroItem
    For Each mItem In Me.AllMacros
        If Not mItem.IsExternalCatvba And StrComp(mItem.folderPath, targetFolder, vbTextCompare) = 0 Then
            If Not Mod_VbaEnv.IsKernelModule(mItem.moduleName) Then
                AddModuleToTypedList mItem, clsList, frmList, basList, allowedNames
            End If
        End If
    Next mItem
End Sub


Private Sub AddModuleToTypedList(ByVal mItem As Cls_MacroItem, _
                                 ByRef clsList As Collection, _
                                 ByRef frmList As Collection, _
                                 ByRef basList As Collection, _
                                 ByRef allowedNames As Object)
    If allowedNames.Exists(mItem.moduleName) Then Exit Sub
    allowedNames.Add mItem.moduleName, True

    Select Case LCase$(mItem.fileExt)
        Case ".cls": clsList.Add mItem
        Case ".frm": frmList.Add mItem
        Case Else:   basList.Add mItem
    End Select
End Sub


Private Function CleanupStaleComponents(ByVal vbProj As Object, ByVal allowedNames As Object) As Boolean
    CleanupStaleComponents = False
    Dim i As Long
    Dim comp As Object
    For i = vbProj.VBComponents.Count To 1 Step -1
        Set comp = vbProj.VBComponents(i)
        If comp.Type = 1 Or comp.Type = 2 Or comp.Type = 3 Then
            If Not allowedNames.Exists(comp.Name) Then
                On Error Resume Next
                vbProj.VBComponents.Remove comp
                If Err.Number = 0 Then CleanupStaleComponents = True
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next i
End Function


Private Function HasComponent(ByVal vbProj As Object, ByVal compName As String) As Boolean
    On Error Resume Next
    Dim c As Object
    Set c = vbProj.VBComponents(compName)
    HasComponent = (Not c Is Nothing)
    Set c = Nothing
    Err.Clear
    On Error GoTo 0
End Function


Private Function GetApcHost() As Object
    On Error Resume Next
    #If VBA7 Then
        Set GetApcHost = CreateObject("MSAPC.Apc.7.1")
    #Else
        Set GetApcHost = CreateObject("MSAPC.Apc.6.2")
    #End If
    Err.Clear
    On Error GoTo 0
End Function


Private Function GetMountedSandboxProject(ByVal sandboxPath As String) As Object
    Dim apc As Object
    Set apc = GetApcHost()
    If apc Is Nothing Then Exit Function

    On Error Resume Next
    Dim vbeObj As Object
    Set vbeObj = apc.vbe
    If vbeObj Is Nothing Then Exit Function

    Dim p As Object
    For Each p In vbeObj.VBProjects
        Dim pFile As String
        pFile = ""
        pFile = p.fileName
        If StrComp(pFile, sandboxPath, vbTextCompare) = 0 Then
            Set GetMountedSandboxProject = p
            Exit Function
        End If
    Next p
    Err.Clear
    On Error GoTo 0
End Function


Private Function ImportIfModified(ByVal vbProj As Object, ByRef list As Collection) As Boolean
    ImportIfModified = False
    Dim item As Cls_MacroItem
    For Each item In list
        Dim curStamp As String
        curStamp = CStr(FileDateTime(item.filePath))

        Dim lastStamp As String
        lastStamp = GetCachedStamp(item.filePath)

        Dim compExists As Boolean
        compExists = HasComponent(vbProj, item.moduleName)

        If compExists And lastStamp = curStamp Then
            GoTo NextItem
        End If

        On Error Resume Next
        Dim oldComp As Object
        Set oldComp = vbProj.VBComponents(item.moduleName)
        If Not oldComp Is Nothing Then
            vbProj.VBComponents.Remove oldComp
            Set oldComp = Nothing
        End If
        Err.Clear
        On Error GoTo 0

        On Error Resume Next
        Dim importedComp As Object
        Set importedComp = vbProj.VBComponents.Import(item.filePath)
        If Err.Number <> 0 Or importedComp Is Nothing Then
            Dim errDesc As String
            errDesc = Err.Description
            Err.Clear
            On Error GoTo 0
            Err.Raise vbObjectError + 516, "Cls_BtnHandler.ImportIfModified", _
                      "导入沙盒失败：" & item.filePath & vbCrLf & "原因：" & errDesc
        End If

        If StrComp(importedComp.Name, item.moduleName, vbTextCompare) <> 0 Then
            Err.Clear
            importedComp.Name = item.moduleName
            Err.Clear
        End If
        On Error GoTo 0

        SetCachedStamp item.filePath, curStamp
        ImportIfModified = True

NextItem:
    Next item
End Function


Private Function GetCachedStamp(ByVal keyPath As String) As String
    If Me.ImportCache Is Nothing Then Exit Function
    On Error Resume Next
    GetCachedStamp = Me.ImportCache(LCase$(keyPath))
    Err.Clear
    On Error GoTo 0
End Function


Private Sub SetCachedStamp(ByVal keyPath As String, ByVal stampVal As String)
    If Me.ImportCache Is Nothing Then Exit Sub
    Dim k As String
    k = LCase$(keyPath)
    On Error Resume Next
    Me.ImportCache.Remove k
    Err.Clear
    Me.ImportCache.Add stampVal, k
    On Error GoTo 0
End Sub


'==========================================================================
' 统一通过晚绑定 SystemService.ExecuteScript 跨工程执行
'==========================================================================
Private Sub ExecuteCatvbaScript(ByVal vbaPath As String, ByVal modName As String, ByVal EntryPoint As String)
    If Len(vbaPath) = 0 Then Err.Raise vbObjectError + 517, "Cls_BtnHandler", "目标 .catvba 路径为空。"
    If Len(modName) = 0 Then modName = "Main"
    If Len(EntryPoint) = 0 Then EntryPoint = "CATMain"

    Dim ss As Object
    Set ss = CATIA.SystemService

    Dim params As Variant
    params = Array()

    Call ss.ExecuteScript(vbaPath, SCRIPT_LIB_VBA, modName, EntryPoint, params)
End Sub
