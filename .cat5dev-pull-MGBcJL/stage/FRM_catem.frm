Option Explicit
'==========================================================================
' FRM_catem.frm  -- 主窗体（智能列数自适应 + 顶部实时搜索 + 单 Frame 流式分组）
'--------------------------------------------------------------------------
' 已集成：
'   1. 智能列数自适应（1~3列）：统计当前过滤结果中单组最大按钮数，自动在 1~3 列间
'      动态切换整窗与顶部栏宽度，彻底解决宏较少时右侧留白过多的问题；
'   2. 按实际内容行数自适应伸缩窗体高度，超出上限自动启用垂直滚动条；
'   3. 顶部实时搜索框 + Dev热加载开关状态实时同步；
'   4. 接入 mImportCache 文件修改时间戳缓存（0ms 跳过未改动依赖）；
'   5. 接入 Mod_MouseWheel 64位安全鼠标滚轮生命周期绑定。
'==========================================================================

' --- 模块级状态 ---
Private mAllMacros As Collection
Private mBtnHandlers As Collection
Private mTopBarHandler As Cls_TopBarHandler
Private mImportCache As Collection

' --- 动态创建的控件引用 ---
Private mTopBar As MSForms.Frame
Private mTxtSearch As MSForms.TextBox
Private mChkDevMode As MSForms.CheckBox
Private mFraMain As MSForms.Frame

' --- 布局常量 ---
Private Const TOP_BAR_H As Single = 36
Private Const MIN_COLS As Long = 1         ' 最小列数
Private Const MAX_COLS As Long = 3         ' 最大列数上限（可按需改为 4）
Private Const BTN_W As Single = 104        ' 单个按钮舒适宽度（足以完整显示6~7个汉字+图标）
Private Const BTN_H As Single = 28         ' 按钮高度
Private Const HDR_H As Single = 20         ' 分组标题高度
Private Const MARGIN_X As Single = 8       ' 左右边距
Private Const GAP_X As Single = 6          ' 按钮水平间距
Private Const GAP_Y As Single = 6          ' 按钮垂直间距
Private Const SCROLLBAR_W As Single = 16   ' 右侧滚动条预留宽度
Private Const MIN_FRAME_H As Single = 130  ' 内容极少时的最小容器高度
Private Const MAX_FRAME_H As Single = 520  ' 内容极多时的最大容器高度上限


'==========================================================================
' 窗体初始化：动态创建基础容器并触发首次智能自适应渲染
'==========================================================================
Private Sub UserForm_Initialize()
    Me.Caption = "CATIA 宏工具箱"
    Set mImportCache = New Collection

    ' 1. 创建顶部固定栏容器
    Set mTopBar = Me.Controls.Add("Forms.Frame.1", "fraTopBar", True)
    With mTopBar
        .Left = 0
        .Top = 0
        .Height = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
    End With

    ' 2. 搜索框
    Set mTxtSearch = mTopBar.Controls.Add("Forms.TextBox.1", "txtSearch", True)
    With mTxtSearch
        .Left = MARGIN_X
        .Top = 8
        .Height = 20
        .ControlTipText = "输入关键字实时过滤：按钮名 / 模块名 / 分组 / 提示"
    End With

    ' 3. Dev热加载开关
    Set mChkDevMode = mTopBar.Controls.Add("Forms.CheckBox.1", "chkDevMode", True)
    With mChkDevMode
        .Top = 8
        .Width = 78
        .Height = 20
        .Caption = "Dev热加载"
        .Value = True
    End With

    ' 4. 主容器 Frame（无边框）
    Set mFraMain = Me.Controls.Add("Forms.Frame.1", "fraMain", True)
    With mFraMain
        .Left = 0
        .Top = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
    End With

    ' 5. 绑定顶部栏事件代理
    Set mTopBarHandler = New Cls_TopBarHandler
    Set mTopBarHandler.txtSearch = mTxtSearch
    Set mTopBarHandler.chkDevMode = mChkDevMode
    Set mTopBarHandler.OnSearchChange = Me
    Set mTopBarHandler.OnDevModeToggle = Me

    ' 6. 扫描宏（双轨：外部独立 .catvba + 纯文本 .bas/.cls）
    Dim macroRoot As String
    macroRoot = Mod_VbaEnv.GetMacrosRootFolder()
    If Len(macroRoot) = 0 Then
        Set mAllMacros = New Collection
    Else
        Set mAllMacros = Mod_Scanner.ScanLocalMacros(macroRoot)
    End If

    ' 7. 首次自适应渲染（同时自动计算最佳列数与宽高）
    RenderMacroGrid ""

    ' 8. 自动聚焦搜索框
    mTxtSearch.SetFocus
End Sub


'==========================================================================
' 窗体生命周期：安全挂载/卸载 64位鼠标滚轮钩子
'==========================================================================
Private Sub UserForm_Activate()
    Mod_MouseWheel.HookMouseWheel Me, mFraMain
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Mod_MouseWheel.UnhookMouseWheel
End Sub

Private Sub UserForm_Terminate()
    Mod_MouseWheel.UnhookMouseWheel
End Sub


'==========================================================================
' 由 Cls_TopBarHandler 回调：搜索框内容变化
'==========================================================================
Public Sub ApplySearch(ByVal keyword As String)
    RenderMacroGrid keyword
End Sub


'==========================================================================
' 由 Cls_TopBarHandler 回调：DevMode 开关切换（实时同步所有按钮）
'==========================================================================
Public Sub ApplyDevMode(ByVal enabled As Boolean)
    If mBtnHandlers Is Nothing Then Exit Sub
    Dim h As Cls_BtnHandler
    For Each h In mBtnHandlers
        h.IsDevMode = enabled
    Next h
End Sub


'==========================================================================
' 智能列数计算：统计当前过滤命中的分组中，单组最多包含多少个按钮（钳制在 1~3 列）
'==========================================================================
Private Function CalcOptimalColCount(ByVal groups As Collection, ByVal kw As String) As Long
    If groups Is Nothing Or groups.Count = 0 Then
        CalcOptimalColCount = 2 ' 空列表时保持中等舒适宽度以完整展示搜索框与提示语
        Exit Function
    End If

    Dim maxInGroup As Long
    maxInGroup = 0

    Dim grpName As Variant
    For Each grpName In groups
        Dim cnt As Long
        cnt = 0
        Dim item As Cls_MacroItem
        For Each item In mAllMacros
            If item.IsEntryPoint And item.GroupName = CStr(grpName) And IsMatchKeyword(item, kw) Then
                cnt = cnt + 1
            End If
        Next item
        If cnt > maxInGroup Then maxInGroup = cnt
    Next grpName

    If maxInGroup < MIN_COLS Then maxInGroup = MIN_COLS
    If maxInGroup > MAX_COLS Then maxInGroup = MAX_COLS
    CalcOptimalColCount = maxInGroup
End Function


'==========================================================================
' 动态同步整窗与顶部栏宽度（适配 1~3 列切换）
'==========================================================================
Private Sub ApplyResponsiveWidth(ByVal colCount As Long)
    Dim contentW As Single
    contentW = MARGIN_X * 2 + colCount * BTN_W + (colCount - 1) * GAP_X + SCROLLBAR_W

    ' 保证顶部搜索框 + Dev热加载开关在 1 列窄窗体下也不重叠
    Dim minTopW As Single
    minTopW = MARGIN_X + 72 + 8 + 78 + MARGIN_X
    If contentW < minTopW Then contentW = minTopW

    Dim borderW As Single
    borderW = Me.Width - Me.InsideWidth
    Me.Width = contentW + borderW

    mTopBar.Width = contentW
    mChkDevMode.Left = contentW - 82
    mTxtSearch.Width = mChkDevMode.Left - MARGIN_X - 6
    mFraMain.Width = contentW
End Sub


'==========================================================================
' 核心渲染与智能宽高自适应伸缩
'==========================================================================
Private Sub RenderMacroGrid(ByVal keyword As String)
    ' 1. 清空 fraMain 旧控件 + 旧处理器
    Set mBtnHandlers = New Collection

    On Error Resume Next
    Dim c As Control
    For Each c In mFraMain.Controls
        mFraMain.Controls.Remove c.Name
    Next c
    On Error GoTo 0

    ' 2. 收集过滤后命中的分组（去重）并计算最佳列数（1~3列）
    Dim groups As Collection
    Set groups = CollectFilteredGroups(keyword)

    Dim activeCols As Long
    activeCols = CalcOptimalColCount(groups, keyword)
    ApplyResponsiveWidth activeCols

    ' 3. 内部可用宽度（扣除滚动条预留位）与动态按钮实际宽度
    Dim innerW As Single
    innerW = mFraMain.Width - SCROLLBAR_W

    ' 若 1 列模式下因顶部栏最小宽度略微撑宽，让单列按钮自动填满可用宽度，消除任何留白
    Dim actualBtnW As Single
    actualBtnW = (innerW - MARGIN_X * 2 - (activeCols - 1) * GAP_X) / activeCols

    ' 4. 流式布局
    Dim curY As Single
    curY = 6
    Dim btnIdx As Long
    btnIdx = 0

    Dim grpName As Variant
    For Each grpName In groups
        ' 4.1 分组标题条
        Dim lblGrp As MSForms.Label
        Set lblGrp = mFraMain.Controls.Add("Forms.Label.1", "lblGrp_" & btnIdx, True)
        With lblGrp
            .Caption = "  ▍ " & CStr(grpName)
            .Left = MARGIN_X
            .Top = curY
            .Width = innerW - MARGIN_X * 2
            .Height = HDR_H
            .BackColor = RGB(232, 236, 242)
            .ForeColor = RGB(45, 65, 95)
            .Font.Bold = True
            .Font.Size = 9
        End With
        curY = curY + HDR_H + 4
        btnIdx = btnIdx + 1

        ' 4.2 按钮网格（按动态列数 activeCols 排布）
        Dim colIdx As Long
        colIdx = 0

        Dim item As Cls_MacroItem
        For Each item In mAllMacros
            If item.IsEntryPoint And item.GroupName = CStr(grpName) And IsMatchKeyword(item, keyword) Then
                btnIdx = btnIdx + 1

                Dim cmdBtn As MSForms.CommandButton
                Set cmdBtn = mFraMain.Controls.Add("Forms.CommandButton.1", "cmdMacro_" & btnIdx, True)

                With cmdBtn
                    .Left = MARGIN_X + colIdx * (actualBtnW + GAP_X)
                    .Top = curY
                    .Width = actualBtnW
                    .Height = BTN_H
                    .Caption = IIf(item.IconPath <> "", " " & item.CaptionText, item.CaptionText)
                    .ControlTipText = IIf(item.TipText <> "", item.TipText, item.moduleName)
                    .BackColor = RGB(250, 251, 252)
                    .ForeColor = RGB(30, 30, 30)
                    .Font.Size = 9

                    If item.IconPath <> "" Then
                        On Error Resume Next
                        .Picture = LoadPicture(item.IconPath)
                        .PicturePosition = fmPicturePositionLeftCenter
                        On Error GoTo 0
                    End If
                End With

                ' 4.3 绑定事件处理器
                Dim handler As Cls_BtnHandler
                Set handler = New Cls_BtnHandler
                Set handler.Btn = cmdBtn
                Set handler.MacroInfo = item
                Set handler.AllMacros = mAllMacros
                Set handler.ImportCache = mImportCache
                handler.IsDevMode = mChkDevMode.Value
                mBtnHandlers.Add handler

                ' 4.4 列前进
                colIdx = colIdx + 1
                If colIdx >= activeCols Then
                    colIdx = 0
                    curY = curY + BTN_H + GAP_Y
                End If
            End If
        Next item

        If colIdx > 0 Then
            curY = curY + BTN_H + GAP_Y
        End If
        curY = curY + 6
    Next grpName

    ' 5. 空列表提示
    If btnIdx = 0 Then
        Dim lblEmpty As MSForms.Label
        Set lblEmpty = mFraMain.Controls.Add("Forms.Label.1", "lblEmpty", True)
        With lblEmpty
            .Caption = "  未找到匹配的宏" & vbCrLf & "  请调整搜索关键字"
            .Left = MARGIN_X
            .Top = 18
            .Width = innerW - MARGIN_X * 2
            .Height = 36
            .ForeColor = RGB(150, 150, 150)
            .Font.Size = 9
        End With
        curY = 64
    End If

    ' 6. 根据实际内容高度 curY 自动伸缩窗体与 Frame 高度
    Dim targetFrameH As Single
    targetFrameH = curY + 8
    If targetFrameH < MIN_FRAME_H Then targetFrameH = MIN_FRAME_H
    If targetFrameH > MAX_FRAME_H Then targetFrameH = MAX_FRAME_H

    mFraMain.Height = targetFrameH

    Dim borderH As Single
    borderH = Me.Height - Me.InsideHeight
    Me.Height = TOP_BAR_H + targetFrameH + borderH

    ' 仅当实际内容超过上限高度时启用垂直滚动条
    If (curY + 8) > targetFrameH Then
        mFraMain.ScrollBars = fmScrollBarsVertical
        mFraMain.ScrollHeight = curY + 10
    Else
        mFraMain.ScrollBars = fmScrollBarsNone
        mFraMain.ScrollHeight = targetFrameH
    End If
End Sub


'==========================================================================
' 关键字匹配
'==========================================================================
Private Function IsMatchKeyword(ByVal item As Cls_MacroItem, ByVal kw As String) As Boolean
    If Len(Trim$(kw)) = 0 Then
        IsMatchKeyword = True
        Exit Function
    End If
    Dim target As String
    target = LCase$(item.CaptionText & "|" & item.moduleName & "|" & item.GroupName & "|" & item.TipText)
    IsMatchKeyword = (InStr(target, LCase$(kw)) > 0)
End Function


'==========================================================================
' 收集过滤后命中的分组（去重）
'==========================================================================
Private Function CollectFilteredGroups(ByVal kw As String) As Collection
    Dim res As Collection
    Set res = New Collection

    Dim item As Cls_MacroItem
    For Each item In mAllMacros
        If item.IsEntryPoint And IsMatchKeyword(item, kw) Then
            On Error Resume Next
            res.Add item.GroupName, item.GroupName
            Err.Clear
            On Error GoTo 0
        End If
    Next item

    Set CollectFilteredGroups = res
End Function
