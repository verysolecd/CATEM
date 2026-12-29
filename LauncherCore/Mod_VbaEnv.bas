Option Explicit
'==========================================================================
' Mod_VbaEnv.bas  -- 启动器内核·环境与工程定位模块（已移除冗余调度器）
'==========================================================================

#If VBA7 Then
    Private Const APC_PROGID As String = "MSAPC.Apc.7.1"
#ElseIf VBA6 Then
    Private Const APC_PROGID As String = "MSAPC.Apc.6.2"
#Else
    Private Const APC_PROGID As String = ""
#End If

Public Const MACROS_ROOT_DIR As String = "Macros"

Private m_Apc As Object
Private m_SelfProj As Object
Private m_SelfPath As String
Private m_SelfFolder As String


Public Function GetCurrentVbaFolder() As String
    If Len(m_SelfFolder) > 0 Then
        GetCurrentVbaFolder = m_SelfFolder
        Exit Function
    End If

    Dim selfPath As String
    selfPath = GetSelfVbaPath()
    If Len(selfPath) = 0 Then
        GetCurrentVbaFolder = ""
        Exit Function
    End If

    Dim pos As Long
    pos = InStrRev(selfPath, "\")
    If pos > 0 Then
        m_SelfFolder = Left(selfPath, pos)
    Else
        m_SelfFolder = ""
    End If
    GetCurrentVbaFolder = m_SelfFolder
End Function


Public Function GetSelfVbaPath() As String
    If Len(m_SelfPath) > 0 Then
        GetSelfVbaPath = m_SelfPath
        Exit Function
    End If

    Dim vbProj As Object
    Set vbProj = GetSelfVBProject()
    If vbProj Is Nothing Then
        GetSelfVbaPath = ""
        Exit Function
    End If

    On Error Resume Next
    m_SelfPath = vbProj.fileName
    On Error GoTo 0

    If Len(m_SelfPath) = 0 Then
        On Error Resume Next
        m_SelfPath = vbProj.FullName
        On Error GoTo 0
    End If

    GetSelfVbaPath = m_SelfPath
End Function


Public Function GetSelfVBProject() As Object
    If Not m_SelfProj Is Nothing Then
        Set GetSelfVBProject = m_SelfProj
        Exit Function
    End If

    Dim apc As Object
    Set apc = GetApcObject()
    If Not apc Is Nothing Then
        On Error Resume Next
        Dim execProj As Object
        Set execProj = apc.ExecutingProject

        If Not execProj Is Nothing Then
            Dim vbProj As Object
            Set vbProj = execProj.VBProject

            If Not vbProj Is Nothing Then
                Dim fName As String
                fName = vbProj.fileName
                If Len(fName) > 0 Then
                    Set m_SelfProj = vbProj
                    Set GetSelfVBProject = m_SelfProj
                    Exit Function
                End If
            End If
        End If
        Err.Clear
        On Error GoTo 0
    End If

    On Error Resume Next
    Dim vbe As Object
    If Not apc Is Nothing Then Set vbe = apc.vbe

    If Not vbe Is Nothing Then
        Dim activeProj As Object
        Set activeProj = vbe.ActiveVBProject
        If Not activeProj Is Nothing Then Set m_SelfProj = activeProj
    End If
    On Error GoTo 0

    Set GetSelfVBProject = m_SelfProj
End Function


Public Function GetMacrosRootFolder() As String
    Dim base As String
    base = GetCurrentVbaFolder()
    If Len(base) = 0 Then
        GetMacrosRootFolder = ""
        Exit Function
    End If
    GetMacrosRootFolder = base & MACROS_ROOT_DIR & "\"
End Function


Private Function GetApcObject() As Object
    If Not m_Apc Is Nothing Then
        Set GetApcObject = m_Apc
        Exit Function
    End If

    If Len(APC_PROGID) = 0 Then
        Set GetApcObject = Nothing
        Exit Function
    End If

    On Error Resume Next
    Set m_Apc = CreateObject(APC_PROGID)
    On Error GoTo 0

    Set GetApcObject = m_Apc
End Function


'==========================================================================
' 内核白名单保护
'==========================================================================
Public Function IsKernelModule(ByVal moduleName As String) As Boolean
    Dim kernelList As Variant
    kernelList = Array( _
        "Mod_VbaEnv", _
        "Mod_Scanner", _
        "Mod_Launcher", _
        "Mod_MouseWheel", _
        "Cls_MacroItem", _
        "Cls_BtnHandler", _
        "Cls_TopBarHandler", _
        "FRM_catem", _
        "KCL" _
    )

    Dim i As Long
    For i = LBound(kernelList) To UBound(kernelList)
        If StrComp(CStr(kernelList(i)), moduleName, vbTextCompare) = 0 Then
            IsKernelModule = True
            Exit Function
        End If
    Next i

    IsKernelModule = False
End Function
