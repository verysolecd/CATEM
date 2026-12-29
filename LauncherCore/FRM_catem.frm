Option Explicit
'==========================================================================
' FRM_catem.frm  -- 极窄双模工具箱（极限紧致按钮宽度 + Mode左/Dev右布局）
'--------------------------------------------------------------------------
' 更新说明：
'   1. 极限压缩窗口与按钮宽度：左右边距缩至 2pt，文字测宽系数调优，按钮仅比文字宽 4pt；
'   2. 顶部第 2 行互换位置：左侧放 "Mode" 视图切换按钮，右侧放 "Dev" 复选框；
'   3. 折叠分组对称显示 "+ 分组名 +"，展开显示 "- 分组名 -"，居中排版。
'==========================================================================

' --- 模块级状态 ---
Private mAllMacros As Collection
Private mBtnHandlers As Collection
Private mTabHandlers As Collection
Private mTopBarHandler As Cls_TopBarHandler
Private mImportCache As Collection

Private mIsAccordionMode As Boolean      ' True = 极窄手风琴模式；False = 流式卡片全览模式
Private mExpandedGroup As String         ' 手风琴当前展开的分组名

' --- 动态创建的控件引用 ---
Private mTopBar As MSForms.Frame
Private mTxtSearch As MSForms.TextBox
Private mBtnViewMode As MSForms.CommandButton
Private mChkDevMode As MSForms.CheckBox
Private mTopDivider As MSForms.Label
Private mFraMain As MSForms.Frame

' --- Apple 极简风配色常量 ---
Private Const CLR_BG_MAIN As Long = 16250613       ' #F5F6F8 浅冷灰基底
Private Const CLR_BTN_BG As Long = 16777215        ' #FFFFFF 纯白卡片按钮
Private Const CLR_TEXT_PRIMARY As Long = 2039325   ' #1D1D1F 深炭黑主文字
Private Const CLR_TEXT_MUTED As Long = 8418923     ' #6B7280 石板灰折叠标题
Private Const CLR_ACCENT_BLUE As Long = 16742912   ' #007AFF Apple 系统蓝
Private Const CLR_LINE_GRAY As Long = 14802397     ' #DDDDE1 极细分割线

' --- 极限窄条尺寸常量 ---
Private Const TOP_BAR_H As Single = 42
Private Const BTN_H As Single = 20
Private Const HDR_H As Single = 15
Private Const MARGIN_X As Single = 2
Private Const GAP_X As Single = 3
Private Const GAP_Y As Single = 2.5
Private Const SCROLLBAR_W As Single = 12
Private Const MIN_FRAME_H As Single = 105
Private Const MAX_FRAME_H As Single = 430
Private Const MIN_COLS As Long = 1
Private Const MAX_COLS As Long = 3


'==========================================================================
' 窗体初始化
'==========================================================================
Private Sub UserForm_Initialize()
    Me.Caption = "宏工具箱"
    Me.BackColor = CLR_BG_MAIN
    Set mImportCache = New Collection

    ' 默认开启极窄手风琴模式
    mIsAccordionMode = True
    mExpandedGroup = ""

    ' 1. 顶部双行紧凑容器
    Set mTopBar = Me.Controls.Add("Forms.Frame.1", "fraTopBar", True)
    With mTopBar
        .Left = 0
        .Top = 0
        .Height = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
        .BackColor = CLR_BG_MAIN
    End With

    ' 2. 第一行：全宽搜索框
    Set mTxtSearch = mTopBar.Controls.Add("Forms.TextBox.1", "txtSearch", True)
    With mTxtSearch
        .Left = MARGIN_X
        .Top = 3
        .Height = 18
        .BackColor = CLR_BTN_BG
        .ForeColor = CLR_TEXT_PRIMARY
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_LINE_GRAY
        .Font.Size = 9
        .ControlTipText = "输入关键字定位模块（回车运行首个匹配，Esc清空）"
    End With

    ' 3. 第二行：左侧 "Mode" 按钮 + 右侧 "Dev" 复选框同行
    Set mBtnViewMode = mTopBar.Controls.Add("Forms.CommandButton.1", "btnViewMode", True)
    With mBtnViewMode
        .Left = MARGIN_X
        .Top = 23
        .Width = 36
        .Height = 20
        .Caption = "Mode"
        .BackColor = CLR_BTN_BG
        .ForeColor = CLR_ACCENT_BLUE
        .Font.Name = "Segoe UI"
        .Font.Size = 8
        .Font.Bold = True
        UpdateViewToggleTip
    End With

    Set mChkDevMode = mTopBar.Controls.Add("Forms.CheckBox.1", "chkDevMode", True)
    With mChkDevMode
        .Top = 24
        .Width = 36
        .Height = 16
        .Caption = "Dev"
        .BackColor = CLR_BG_MAIN
        .ForeColor = CLR_TEXT_MUTED
        .Font.Name = "Segoe UI"
        .Font.Size = 8
        .Value = True
        .ControlTipText = "开启/关闭本地源码热加载沙盒模式"
    End With

    Set mTopDivider = mTopBar.Controls.Add("Forms.Label.1", "lblTopDiv", True)
    With mTopDivider
        .Left = MARGIN_X
        .Top = TOP_BAR_H - 1
        .Height = 1
        .Caption = ""
        .BackColor = CLR_LINE_GRAY
    End With

    ' 4. 主内容滚动容器
    Set mFraMain = Me.Controls.Add("Forms.Frame.1", "fraMain", True)
    With mFraMain
        .Left = 0
        .Top = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
        .BackColor = CLR_BG_MAIN
    End With

    ' 5. 绑定顶部栏事件代理
    Set mTopBarHandler = New Cls_TopBarHandler
    Set mTopBarHandler.txtSearch = mTxtSearch
    Set mTopBarHandler.chkDevMode = mChkDevMode
    Set mTopBarHandler.btnViewMode = mBtnViewMode
    Set mTopBarHandler.OnSearchChange = Me
    Set mTopBarHandler.OnDevModeToggle = Me
    Set mTopBarHandler.OnViewModeToggle = Me
    Set mTopBarHandler.OnSearchSubmit = Me

    ' 6. 扫描本地宏
    Dim macroRoot As String
    macroRoot = Mod_VbaEnv.GetMacrosRootFolder()
    If Len(macroRoot) = 0 Then
        Set mAllMacros = New Collection
    Else
        Set mAllMacros = Mod_Scanner.ScanLocalMacros(macroRoot)
    End If

    ' 7. 默认选中第一个分组作为手风琴初始展开项
    Dim initGroups As Collection
    Set initGroups = CollectFilteredGroups("")
    If initGroups.Count > 0 Then
        mExpandedGroup = CStr(initGroups(1))
    End If

    ' 8. 首次渲染并自动聚焦搜索框
    RenderMacroGrid ""
    mTxtSearch.SetFocus
End Sub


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
' 外部事件回调接口
'==========================================================================
Public Sub ApplySearch(ByVal keyword As String)
    RenderMacroGrid keyword
End Sub

Public Sub ApplyDevMode(ByVal enabled As Boolean)
    If mBtnHandlers Is Nothing Then Exit Sub
    Dim h As Cls_BtnHandler
    For Each h In mBtnHandlers
        h.IsDevMode = enabled
    Next h
End Sub

Public Sub ToggleViewMode()
    mIsAccordionMode = Not mIsAccordionMode
    UpdateViewToggleTip
    RenderMacroGrid Trim$(mTxtSearch.tExt)
End Sub

Public Sub ToggleAccordionGroup(ByVal grpName As String)
    If StrComp(mExpandedGroup, grpName, vbTextCompare) = 0 Then
        mExpandedGroup = ""
    Else
        mExpandedGroup = grpName
    End If
    RenderMacroGrid Trim$(mTxtSearch.tExt)
End Sub

Public Sub ExecuteFirstMatchedMacro()
    If mBtnHandlers Is Nothing Then Exit Sub
    If mBtnHandlers.Count = 0 Then Exit Sub
    On Error Resume Next
    mBtnHandlers(1).Btn.SetFocus
    SendKeys "{ENTER}", True
    On Error GoTo 0
End Sub

Private Sub UpdateViewToggleTip()
    If mBtnViewMode Is Nothing Then Exit Sub
    mBtnViewMode.Caption = "Mode"
    If mIsAccordionMode Then
        mBtnViewMode.ControlTipText = "当前：极窄手风琴模式（点击切换为流式全览）"
    Else
        mBtnViewMode.ControlTipText = "当前：流式卡片全览（点击切换为极窄手风琴）"
    End If
End Sub


'==========================================================================
' 文本视觉宽度测算（紧贴文字边界，消除多余留白）
'==========================================================================
Private Function MeasureTextWidthPt(ByVal txt As String) As Single
    Dim i As Long
    Dim chCode As Long
    Dim totalW As Single
    totalW = 0
    For i = 1 To Len(txt)
        chCode = AscW(Mid$(txt, i, 1))
        If chCode < 0 Or chCode > 255 Then
            totalW = totalW + 8.3
        Else
            totalW = totalW + 4.6
        End If
    Next i
    MeasureTextWidthPt = totalW
End Function

Private Function CalcRazorSlimButtonWidth(ByVal groups As Collection, ByVal kw As String) As Single
    Dim maxTextW As Single
    maxTextW = 36 ' 兜底最小文字宽度

    Dim item As Cls_MacroItem
    For Each item In mAllMacros
        If item.IsEntryPoint And IsMatchKeyword(item, kw) Then
            Dim btnText As String
            btnText = IIf(item.IconPath <> "", " " & item.CaptionText, item.CaptionText)
            Dim w As Single
            w = MeasureTextWidthPt(btnText)
            If w > maxTextW Then maxTextW = w
        End If
    Next item

    Dim grpName As Variant
    For Each grpName In groups
        Dim gw As Single
        gw = MeasureTextWidthPt("+ " & CStr(grpName) & " +")
        If gw > maxTextW Then maxTextW = gw
    Next grpName

    ' 按钮宽度 = 最长文本宽 + 左右各 2pt 极窄内边距
    CalcRazorSlimButtonWidth = maxTextW + 4
End Function


'==========================================================================
' 核心双模式自适应渲染引擎
'==========================================================================
Private Sub RenderMacroGrid(ByVal keyword As String)
    Set mBtnHandlers = New Collection
    Set mTabHandlers = New Collection

    On Error Resume Next
    Dim c As Control
    For Each c In mFraMain.Controls
        mFraMain.Controls.Remove c.Name
    Next c
    On Error GoTo 0

    Dim kwTrim As String
    kwTrim = Trim$(keyword)
    Dim isSearching As Boolean
    isSearching = (Len(kwTrim) > 0)

    Dim groups As Collection
    Set groups = CollectFilteredGroups(kwTrim)

    Dim slimBtnW As Single
    slimBtnW = CalcRazorSlimButtonWidth(groups, kwTrim)

    Dim activeCols As Long
    If mIsAccordionMode Then
        activeCols = 1
    Else
        activeCols = CalcOptimalColCount(groups, kwTrim)
    End If

    ' 预判是否需要垂直滚动条
    Dim estTotalH As Single
    estTotalH = EstimateTotalContentHeight(groups, kwTrim, activeCols, isSearching)
    Dim needScroll As Boolean
    needScroll = ((estTotalH + 4) > MAX_FRAME_H)
    Dim sbWidth As Single
    sbWidth = IIf(needScroll, SCROLLBAR_W, 0)

    ' 计算窗体客户区精确目标宽度（第二行 Mode(30) + 间距(3) + Dev(36) = 73pt）
    Dim minTopBarW As Single
    minTopBarW = MARGIN_X + 30 + 3 + 36 + MARGIN_X

    Dim contentW As Single
    If mIsAccordionMode Then
        contentW = MARGIN_X * 2 + slimBtnW + sbWidth
        If contentW < minTopBarW Then contentW = minTopBarW
    Else
        contentW = MARGIN_X * 2 + activeCols * slimBtnW + (activeCols - 1) * GAP_X + sbWidth
        If contentW < minTopBarW Then contentW = minTopBarW
    End If

    ApplyResponsiveWidth contentW, sbWidth

    ' 按钮与标题实际可用内部宽度
    Dim innerW As Single
    innerW = mFraMain.InsideWidth - sbWidth
    Dim actualBtnW As Single
    actualBtnW = (innerW - MARGIN_X * 2 - (activeCols - 1) * GAP_X) / activeCols

    Dim curY As Single
    curY = 3
    Dim ctrlIdx As Long
    ctrlIdx = 0

    Dim grpName As Variant
    For Each grpName In groups
        Dim gStr As String
        gStr = CStr(grpName)

        Dim isExpanded As Boolean
        If Not mIsAccordionMode Then
            isExpanded = True
        ElseIf isSearching Then
            isExpanded = True
        Else
            isExpanded = (StrComp(gStr, mExpandedGroup, vbTextCompare) = 0)
        End If

        ctrlIdx = ctrlIdx + 1
        If mIsAccordionMode Then
            RenderCenteredAccordionHeader gStr, isExpanded, curY, innerW, ctrlIdx
        Else
            RenderCenteredFlowHeader gStr, curY, innerW, ctrlIdx
        End If

        If isExpanded Then
            Dim colIdx As Long
            colIdx = 0

            Dim item As Cls_MacroItem
            For Each item In mAllMacros
                If item.IsEntryPoint And item.GroupName = gStr And IsMatchKeyword(item, kwTrim) Then
                    ctrlIdx = ctrlIdx + 1

                    Dim cmdBtn As MSForms.CommandButton
                    Set cmdBtn = mFraMain.Controls.Add("Forms.CommandButton.1", "cmdMacro_" & ctrlIdx, True)

                    With cmdBtn
                        .Left = MARGIN_X + colIdx * (actualBtnW + GAP_X)
                        .Top = curY
                        .Width = actualBtnW
                        .Height = BTN_H
                        .Caption = IIf(item.IconPath <> "", " " & item.CaptionText, item.CaptionText)
                        .ControlTipText = IIf(item.TipText <> "", item.TipText, item.moduleName)
                        .BackColor = CLR_BTN_BG
                        .ForeColor = CLR_TEXT_PRIMARY
                        .Font.Size = 8.5

                        If item.IconPath <> "" Then
                            On Error Resume Next
                            .Picture = LoadPicture(item.IconPath)
                            .PicturePosition = fmPicturePositionLeftCenter
                            On Error GoTo 0
                        End If
                    End With

                    Dim handler As Cls_BtnHandler
                    Set handler = New Cls_BtnHandler
                    Set handler.Btn = cmdBtn
                    Set handler.MacroInfo = item
                    Set handler.AllMacros = mAllMacros
                    Set handler.ImportCache = mImportCache
                    handler.IsDevMode = mChkDevMode.Value
                    mBtnHandlers.Add handler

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
            curY = curY + 2
        End If
    Next grpName

    ' 空搜索结果提示
    If ctrlIdx = 0 Then
        Dim lblEmpty As MSForms.Label
        Set lblEmpty = mFraMain.Controls.Add("Forms.Label.1", "lblEmpty", True)
        With lblEmpty
            .Caption = "无匹配模块"
            .Left = MARGIN_X
            .Top = 12
            .Width = innerW - MARGIN_X * 2
            .Height = 18
            .TextAlign = fmTextAlignCenter
            .BackColor = CLR_BG_MAIN
            .ForeColor = CLR_TEXT_MUTED
            .Font.Size = 8.5
        End With
        curY = 38
    End If

    ' 自适应高度与滚动条
    Dim targetFrameH As Single
    targetFrameH = curY + 3
    If targetFrameH < MIN_FRAME_H Then targetFrameH = MIN_FRAME_H
    If targetFrameH > MAX_FRAME_H Then targetFrameH = MAX_FRAME_H

    mFraMain.Height = targetFrameH

    Dim borderH As Single
    borderH = Me.Height - Me.InsideHeight
    Me.Height = TOP_BAR_H + targetFrameH + borderH

    If (curY + 3) > targetFrameH Then
        mFraMain.ScrollBars = fmScrollBarsVertical
        mFraMain.ScrollWidth = mFraMain.InsideWidth - SCROLLBAR_W
        mFraMain.ScrollHeight = curY + 5
    Else
        mFraMain.ScrollBars = fmScrollBarsNone
        mFraMain.ScrollWidth = mFraMain.InsideWidth
        mFraMain.ScrollHeight = targetFrameH
    End If
End Sub


Private Function EstimateTotalContentHeight(ByVal groups As Collection, ByVal kw As String, ByVal cols As Long, ByVal isSearching As Boolean) As Single
    Dim y As Single
    y = 3
    Dim grpName As Variant
    For Each grpName In groups
        Dim gStr As String
        gStr = CStr(grpName)
        Dim isExp As Boolean
        If Not mIsAccordionMode Or isSearching Then
            isExp = True
        Else
            isExp = (StrComp(gStr, mExpandedGroup, vbTextCompare) = 0)
        End If

        y = y + HDR_H + 2
        If isExp Then
            Dim cnt As Long
            cnt = 0
            Dim item As Cls_MacroItem
            For Each item In mAllMacros
                If item.IsEntryPoint And item.GroupName = gStr And IsMatchKeyword(item, kw) Then
                    cnt = cnt + 1
                End If
            Next item
            Dim rows As Long
            rows = (cnt + cols - 1) \ cols
            y = y + rows * (BTN_H + GAP_Y) + 2
        End If
    Next grpName
    EstimateTotalContentHeight = y
End Function


'==========================================================================
' 极简居中手风琴分组头（两侧对称折叠符号 "+ 分组名 +" / 展开 "- 分组名 -"）
'==========================================================================
Private Sub RenderCenteredAccordionHeader(ByVal grpName As String, ByVal isExpanded As Boolean, ByRef curY As Single, ByVal innerW As Single, ByVal idx As Long)
    Dim dispText As String
    If isExpanded Then
        dispText = "- " & grpName & " -"
    Else
        dispText = "+ " & grpName & " +"
    End If

    Dim accentColor As Long
    accentColor = IIf(isExpanded, CLR_ACCENT_BLUE, CLR_TEXT_MUTED)

    Dim lblHdr As MSForms.Label
    Set lblHdr = mFraMain.Controls.Add("Forms.Label.1", "lblAccHdr_" & idx, True)
    With lblHdr
        .Caption = dispText
        .Left = MARGIN_X
        .Top = curY + 1
        .Width = innerW - MARGIN_X * 2
        .Height = HDR_H
        .TextAlign = fmTextAlignCenter
        .BackColor = CLR_BG_MAIN
        .ForeColor = accentColor
        .Font.Size = 8.5
        .Font.Bold = isExpanded
        .ControlTipText = "点击" & IIf(isExpanded, "收起", "展开") & " [" & grpName & "]"
    End With

    Dim tabH As Cls_TabHandler
    Set tabH = New Cls_TabHandler
    Set tabH.LblHeader = lblHdr
    tabH.GroupName = grpName
    Set tabH.OnGroupSelect = Me
    mTabHandlers.Add tabH

    curY = curY + HDR_H + 2
End Sub


'==========================================================================
' 极简居中流式卡片全览分组头
'==========================================================================
Private Sub RenderCenteredFlowHeader(ByVal grpName As String, ByRef curY As Single, ByVal innerW As Single, ByVal idx As Long)
    Dim lblGrp As MSForms.Label
    Set lblGrp = mFraMain.Controls.Add("Forms.Label.1", "lblFlowHdr_" & idx, True)
    With lblGrp
        .Caption = "- " & grpName & " -"
        .Left = MARGIN_X
        .Top = curY + 1
        .Width = innerW - MARGIN_X * 2
        .Height = HDR_H
        .TextAlign = fmTextAlignCenter
        .BackColor = CLR_BG_MAIN
        .ForeColor = CLR_ACCENT_BLUE
        .Font.Bold = True
        .Font.Size = 8.5
    End With

    curY = curY + HDR_H + 2
End Sub


Private Sub ApplyResponsiveWidth(ByVal targetInsideW As Single, ByVal sbWidth As Single)
    Dim borderW As Single
    borderW = Me.Width - Me.InsideWidth
    Me.Width = targetInsideW + borderW

    Dim realInsideW As Single
    realInsideW = Me.InsideWidth

    mTopBar.Width = realInsideW
    ' 第一行：搜索框占满整行宽度
    mTxtSearch.Left = MARGIN_X
    mTxtSearch.Width = realInsideW - MARGIN_X * 2

    ' 第二行：左侧 Mode 切换按钮 + 右侧 Dev 复选框同行两端对齐
    mBtnViewMode.Left = MARGIN_X
    mChkDevMode.Left = realInsideW - MARGIN_X - mChkDevMode.Width

    mTopDivider.Width = realInsideW - MARGIN_X * 2
    mFraMain.Width = realInsideW
End Sub


Private Function CalcOptimalColCount(ByVal groups As Collection, ByVal kw As String) As Long
    If groups Is Nothing Or groups.Count = 0 Then
        CalcOptimalColCount = 2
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


Private Function IsMatchKeyword(ByVal item As Cls_MacroItem, ByVal kw As String) As Boolean
    If Len(kw) = 0 Then
        IsMatchKeyword = True
        Exit Function
    End If
    Dim target As String
    target = LCase$(item.CaptionText & "|" & item.moduleName & "|" & item.GroupName & "|" & item.TipText)
    IsMatchKeyword = (InStr(target, LCase$(kw)) > 0)
End Function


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
