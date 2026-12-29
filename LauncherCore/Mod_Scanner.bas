' 在 Mod_Scanner.bas 顶部 Declarations 区域加入原生 API 声明
#If VBA7 Then
    Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" ( _
        ByVal CodePage As Long, ByVal dwFlags As Long, _
        ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
        ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
#Else
    Private Declare Function MultiByteToWideChar Lib "kernel32" ( _
        ByVal CodePage As Long, ByVal dwFlags As Long, _
        ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, _
        ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
#End If

Private Const CP_UTF8 As Long = 65001
Private Const CP_ACP As Long = 0
Private Const MB_ERR_INVALID_CHARS As Long = &H8




Option Explicit
'==========================================================================
' Mod_Scanner.bas  -- 双轨文件流扫描 + 标签/JSON解析引擎（零外部依赖）
'--------------------------------------------------------------------------
' 优先级 1：子文件夹内存在独立 .catvba -> 按 Catryx 跨文件稳态模式登记
' 优先级 2：否则扫描 .bas / .cls     -> 按 DevMode 纯文本热加载模式登记
'==========================================================================

Private Const MAX_HEADER_LINES As Long = 35
Private Const TAG_GP As String = "{GP:"
Private Const TAG_CAPTION As String = "{Caption:"
Private Const TAG_TIP As String = "{ControlTipText:"
Private Const TAG_ENTRY As String = "{Entry:"
Private Const TAG_MOD As String = "{Module:"
Private Const DEFAULT_ENTRY As String = "CATMain"


Public Function ScanLocalMacros(ByVal rootFolder As String) As Collection
    Dim result As Collection
    Set result = New Collection

    rootFolder = EnsureTrailingBackslash(rootFolder)
    If Dir(rootFolder, vbDirectory) = "" Then
        Set ScanLocalMacros = result
        Exit Function
    End If

    TraverseFolder rootFolder, result
    Set ScanLocalMacros = result
End Function


Private Sub TraverseFolder(ByVal folderPath As String, ByRef col As Collection)
    Dim subDirs As Collection
    Set subDirs = New Collection

    Dim catvbaFiles As Collection
    Set catvbaFiles = New Collection

    Dim textFiles As Collection
    Set textFiles = New Collection

    Dim selfVbaPath As String
    selfVbaPath = Mod_VbaEnv.GetSelfVbaPath()

    Dim fileName As String
    Dim fullPath As String
    Dim attr As Long

    ' 第一遍：收集当前目录子文件夹、.catvba 文件与 .bas/.cls 文件
    fileName = Dir(folderPath & "*.*", vbDirectory Or vbNormal)
    Do While fileName <> ""
        If fileName <> "." And fileName <> ".." Then
            fullPath = folderPath & fileName
            attr = GetAttr(fullPath)

            If (attr And vbDirectory) = vbDirectory Then
                subDirs.Add fullPath & "\"
            Else
                Dim ext As String
                ext = LCase$(GetFileExt(fileName))
                If ext = ".catvba" Then
                    ' 排除启动器自身 .catvba
                    If StrComp(fullPath, selfVbaPath, vbTextCompare) <> 0 Then
                        catvbaFiles.Add fullPath
                    End If
                ElseIf ext = ".bas" Or ext = ".cls" Then
                    textFiles.Add fullPath
                End If
            End If
        End If
        fileName = Dir()
    Loop

    ' 优先级 1：存在独立 .catvba，按 Catryx 跨文件稳态模式登记（忽略同目录零散脚本）
    If catvbaFiles.Count > 0 Then
        Dim vbaPath As Variant
        For Each vbaPath In catvbaFiles
            Dim vbaItem As Cls_MacroItem
            Set vbaItem = ParseExternalCatvba(CStr(vbaPath), folderPath)
            If Not vbaItem Is Nothing Then col.Add vbaItem
        Next vbaPath
    Else
        ' 优先级 2：无独立 .catvba，扫描纯文本 .bas / .cls 走热加载模式
        Dim txtPath As Variant
        For Each txtPath In textFiles
            Dim tExt As String
            tExt = LCase$(GetFileExt(CStr(txtPath)))
            Dim modItem As Cls_MacroItem
            Set modItem = ParseModuleHeader(CStr(txtPath), folderPath, tExt)
            If Not modItem Is Nothing Then col.Add modItem
        Next txtPath
    End If

    ' 递归处理子目录
    Dim subPath As Variant
    For Each subPath In subDirs
        TraverseFolder CStr(subPath), col
    Next subPath
End Sub


'==========================================================================
' 优先级 1 解析：外部独立 .catvba 包（兼容 Catryx 的 Macro.json 或注释标签）
'==========================================================================
Private Function ParseExternalCatvba(ByVal catvbaPath As String, ByVal parentFolder As String) As Cls_MacroItem
    Dim item As Cls_MacroItem
    Set item = New Cls_MacroItem

    Dim baseName As String
    baseName = GetFileNameWithoutExt(catvbaPath)

    item.IsExternalCatvba = True
    item.IsEntryPoint = True
    item.filePath = catvbaPath
    item.fileExt = ".catvba"
    item.folderPath = EnsureTrailingBackslash(parentFolder)
    item.RelativeDir = GetFolderName(parentFolder)
    item.GroupName = item.RelativeDir
    item.CaptionText = baseName
    item.moduleName = "Main"          ' Catryx 默认入口模块为 Main
    item.EntryPoint = DEFAULT_ENTRY   ' Catryx 默认入口过程为 CATMain
    item.IconPath = FindMatchingIcon(StripExt(catvbaPath))

    ' 1. 若同目录存在 Macro.json，原生轻量解析关键字段
    Dim jsonPath As String
    jsonPath = item.folderPath & "Macro.json"
    If FileExistsNative(jsonPath) Then
        ParseSimpleMacroJson jsonPath, item
    End If

    ' 2. 若同目录存在同名 .txt 说明文件，支持覆盖注释标签
    Dim txtMetaPath As String
    txtMetaPath = StripExt(catvbaPath) & ".txt"
    If FileExistsNative(txtMetaPath) Then
        Dim lines As Collection
        Set lines = ReadHeaderLines(txtMetaPath, MAX_HEADER_LINES)
        Dim l As Variant
        For Each l In lines
            ParseCommentLine CStr(l), item
        Next l
    End If

    Set ParseExternalCatvba = item
End Function


' 轻量原生解析 Catryx 格式的 Macro.json（零第三方库依赖）
Private Sub ParseSimpleMacroJson(ByVal jsonPath As String, ByRef item As Cls_MacroItem)
    Dim lines As Collection
    Set lines = ReadHeaderLines(jsonPath, 60)
    Dim fullText As String, l As Variant
    For Each l In lines
        fullText = fullText & " " & CStr(l)
    Next

    Dim v As String
    v = ExtractJsonValue(fullText, "group")
    If Len(v) > 0 Then
        If InStr(v, ",") > 0 Then v = Trim$(Split(v, ",")(0))
        item.GroupName = v
    End If

    v = ExtractJsonValue(fullText, "Caption")
    If Len(v) > 0 Then item.CaptionText = v

    v = ExtractJsonValue(fullText, "moduleName")
    If Len(v) > 0 Then item.moduleName = v

    v = ExtractJsonValue(fullText, "functionName")
    If Len(v) > 0 Then item.EntryPoint = v

    v = ExtractJsonValue(fullText, "tooltip")
    If Len(v) > 0 Then item.TipText = v
End Sub


Private Function ExtractJsonValue(ByVal jsonStr As String, ByVal keyName As String) As String
    Dim pat As String
    pat = """" & keyName & """"
    Dim p1 As Long
    p1 = InStr(1, jsonStr, pat, vbTextCompare)
    If p1 = 0 Then Exit Function

    p1 = InStr(p1 + Len(pat), jsonStr, ":")
    If p1 = 0 Then Exit Function

    Dim q1 As Long, q2 As Long
    q1 = InStr(p1 + 1, jsonStr, """")
    If q1 = 0 Then Exit Function
    q2 = InStr(q1 + 1, jsonStr, """")
    If q2 <= q1 Then Exit Function

    ExtractJsonValue = Trim$(Mid$(jsonStr, q1 + 1, q2 - q1 - 1))
End Function


'==========================================================================
' 优先级 2 解析：纯文本 .bas / .cls 文件头
'==========================================================================
Private Function ParseModuleHeader(ByVal filePath As String, ByVal parentFolder As String, ByVal fileExt As String) As Cls_MacroItem
    Dim item As Cls_MacroItem
    Set item = New Cls_MacroItem

    Dim baseName As String
    baseName = GetFileNameWithoutExt(filePath)

    item.IsExternalCatvba = False
    item.moduleName = baseName
    item.filePath = filePath
    item.fileExt = fileExt
    item.folderPath = EnsureTrailingBackslash(parentFolder)
    item.RelativeDir = GetFolderName(parentFolder)
    item.GroupName = item.RelativeDir
    item.CaptionText = baseName
    item.EntryPoint = DEFAULT_ENTRY
    item.IconPath = FindMatchingIcon(StripExt(filePath))
    item.IsEntryPoint = False

    Dim headerLines As Collection
    Set headerLines = ReadHeaderLines(filePath, MAX_HEADER_LINES)

    If Not headerLines Is Nothing Then
        Dim lineText As Variant
        For Each lineText In headerLines
            Dim trimmed As String
            trimmed = Trim$(CStr(lineText))
            If trimmed <> "" Then
                If IsProcedureStart(trimmed) Then Exit For
                If Left$(trimmed, 1) = "'" Then
                    ParseCommentLine CStr(lineText), item
                End If
            End If
        Next lineText
    End If

    If fileExt = ".cls" Then item.IsEntryPoint = False
    Set ParseModuleHeader = item
End Function


Private Sub ParseCommentLine(ByVal rawLine As String, ByRef item As Cls_MacroItem)
    Dim v As String
    v = ExtractTag(rawLine, TAG_GP)
    If Len(v) > 0 Then item.GroupName = v

    v = ExtractTag(rawLine, TAG_CAPTION)
    If Len(v) > 0 Then
        item.CaptionText = v
        item.IsEntryPoint = True
    End If

    v = ExtractTag(rawLine, TAG_TIP)
    If Len(v) > 0 Then item.TipText = v

    v = ExtractTag(rawLine, TAG_ENTRY)
    If Len(v) > 0 Then item.EntryPoint = v

    v = ExtractTag(rawLine, TAG_MOD)
    If Len(v) > 0 Then item.moduleName = v
End Sub


Private Function ExtractTag(ByVal line As String, ByVal tagPrefix As String) As String
    Dim p1 As Long, p2 As Long
    p1 = InStr(1, line, tagPrefix, vbTextCompare)
    If p1 = 0 Then Exit Function
    p1 = p1 + Len(tagPrefix)
    p2 = InStr(p1, line, "}")
    If p2 <= p1 Then Exit Function
    ExtractTag = Trim$(Mid$(line, p1, p2 - p1))
End Function


Private Function IsProcedureStart(ByVal trimmedLine As String) As Boolean
    Dim s As String
    s = LCase$(trimmedLine)
    If Left$(s, 7) = "public " Then s = Mid$(s, 8)
    If Left$(s, 9) = "private " Then s = Mid$(s, 10)
    If Left$(s, 8) = "friend " Then s = Mid$(s, 9)
    If Left$(s, 11) = "static " Then s = Mid$(s, 12)

    If Left$(s, 4) = "sub " Or Left$(s, 9) = "function " Then
        IsProcedureStart = True
    ElseIf Left$(s, 3) = "sub" And (Mid$(s, 4, 1) = "(" Or Mid$(s, 4, 1) = " ") Then
        IsProcedureStart = True
    ElseIf Left$(s, 8) = "function" And (Mid$(s, 9, 1) = "(" Or Mid$(s, 9, 1) = " ") Then
        IsProcedureStart = True
    End If
End Function


Private Function ReadHeaderLines(ByVal filePath As String, ByVal maxLines As Long) As Collection
    Dim lines As New Collection
    Dim fNum As Integer
    fNum = FreeFile

    Dim totalBytes As Long
    Open filePath For Binary As #fNum
        totalBytes = LOF(fNum)
        If totalBytes <= 0 Then
            Close #fNum
            Set ReadHeaderLines = lines
            Exit Function
        End If
        Dim buf() As Byte
        ReDim buf(0 To totalBytes - 1)
        Get #fNum, , buf
    Close #fNum

    Dim startIdx As Long
    startIdx = 0
    ' 跳过 UTF-8 BOM (EF BB BF)
    If totalBytes >= 3 Then
        If buf(0) = &HEF And buf(1) = &HBB And buf(2) = &HBF Then startIdx = 3
    End If

    Dim body As String
    ' 1. 优先尝试严格 UTF-8 解码（兼容无 BOM UTF-8）
    body = DecodeBytesWithCodePage(buf, startIdx, CP_UTF8, MB_ERR_INVALID_CHARS)
    ' 2. 若包含非法 UTF-8 字节序列，自动回退系统默认 ANSI/GBK 解码
    If Len(body) = 0 And (totalBytes - startIdx) > 0 Then
        body = DecodeBytesWithCodePage(buf, startIdx, CP_ACP, 0)
    End If

    ' 统一换行符并按行截取
    body = Replace(body, vbCrLf, vbLf)
    body = Replace(body, vbCr, vbLf)
    Dim allLines() As String
    allLines = Split(body, vbLf)

    Dim i As Long
    For i = 0 To UBound(allLines)
        If i >= maxLines Then Exit For
        lines.Add allLines(i)
    Next i

    Set ReadHeaderLines = lines
End Function

Private Function DecodeBytesWithCodePage(ByRef buf() As Byte, ByVal startIdx As Long, ByVal cp As Long, ByVal flags As Long) As String
    Dim byteLen As Long
    byteLen = UBound(buf) - startIdx + 1
    If byteLen <= 0 Then Exit Function

    Dim charCount As Long
    charCount = MultiByteToWideChar(cp, flags, VarPtr(buf(startIdx)), byteLen, 0, 0)
    If charCount <= 0 Then Exit Function

    Dim outStr As String
    outStr = String$(charCount, vbNullChar)
    MultiByteToWideChar cp, flags, VarPtr(buf(startIdx)), byteLen, StrPtr(outStr), charCount
    DecodeBytesWithCodePage = outStr
End Function


Private Function DetectUtf8Bom(ByVal filePath As String) As Boolean
    Dim fNum As Integer
    fNum = FreeFile
    On Error Resume Next
    Open filePath For Binary As #fNum
        If LOF(fNum) >= 3 Then
            Dim b1 As Byte, b2 As Byte, b3 As Byte
            Get #fNum, 1, b1: Get #fNum, 2, b2: Get #fNum, 3, b3
            If b1 = &HEF And b2 = &HBB And b3 = &HBF Then DetectUtf8Bom = True
        End If
    Close #fNum
    On Error GoTo 0
End Function

Private Function FindMatchingIcon(ByVal pathWithoutExt As String) As String
    Dim exts As Variant, i As Long
    exts = Array(".bmp", ".ico", ".jpg", ".jpeg", ".gif")
    For i = 0 To UBound(exts)
        If FileExistsNative(pathWithoutExt & exts(i)) Then
            FindMatchingIcon = pathWithoutExt & exts(i)
            Exit Function
        End If
    Next i
End Function

Private Function FileExistsNative(ByVal filePath As String) As Boolean
    On Error Resume Next
    Dim attr As Long
    attr = GetAttr(filePath)
    If Err.Number = 0 And (attr And vbDirectory) <> vbDirectory Then FileExistsNative = True
    Err.Clear
    On Error GoTo 0
End Function

Private Function GetFileExt(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    If pos > 0 Then GetFileExt = Mid$(fileName, pos)
End Function

Private Function GetFileNameWithoutExt(ByVal fullPath As String) As String
    Dim pos As Long, s As String
    pos = InStrRev(fullPath, "\")
    s = IIf(pos > 0, Mid$(fullPath, pos + 1), fullPath)
    GetFileNameWithoutExt = StripExt(s)
End Function

Private Function StripExt(ByVal fileName As String) As String
    Dim pos As Long
    pos = InStrRev(fileName, ".")
    StripExt = IIf(pos > 0, Left$(fileName, pos - 1), fileName)
End Function

Private Function GetFolderName(ByVal folderPath As String) As String
    Dim s As String
    s = EnsureTrailingBackslash(folderPath)
    s = Left$(s, Len(s) - 1)
    Dim pos As Long
    pos = InStrRev(s, "\")
    GetFolderName = IIf(pos > 0, Mid$(s, pos + 1), s)
End Function

Private Function EnsureTrailingBackslash(ByVal path As String) As String
    If Len(path) = 0 Then
        EnsureTrailingBackslash = ""
    ElseIf Right$(path, 1) = "\" Then
        EnsureTrailingBackslash = path
    Else
        EnsureTrailingBackslash = path & "\"
    End If
End Function
