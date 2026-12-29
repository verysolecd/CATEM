Option Explicit
'==========================================================================
' Mod_MouseWheel.bas  -- 64位安全 Frame 鼠标滚轮支持模块（WH_MOUSE_LL）
'==========================================================================

#If VBA7 Then
    Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
    Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As LongPtr) As Long
    Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hhk As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, lParam As Any) As LongPtr
    Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
    Private mHookHandle As LongPtr
    Private mFormHwnd As LongPtr
#Else
    Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
    Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As Long) As Long
    Private Declare Function CallNextHookEx Lib "user32" (ByVal hhk As Long, ByVal nCode As Long, ByVal wParam As Long, lParam As Any) As Long
    Private Declare Function GetForegroundWindow Lib "user32" () As Long
    Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
    Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
    Private mHookHandle As Long
    Private mFormHwnd As Long
#End If

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type MSLLHOOKSTRUCT
    pt As POINTAPI
    mouseData As Long
    flags As Long
    time As Long
#If VBA7 Then
    dwExtraInfo As LongPtr
#Else
    dwExtraInfo As Long
#End If
End Type

Private Const WH_MOUSE_LL As Long = 14
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const SCROLL_STEP As Single = 34 ' 每次滚轮滚动步长（约一行按钮高度）

Private mTargetForm As Object
Private mTargetFrame As MSForms.Frame


Public Sub HookMouseWheel(ByVal frm As Object, ByVal fra As MSForms.Frame)
    UnhookMouseWheel
    Set mTargetForm = frm
    Set mTargetFrame = fra
    mFormHwnd = FindWindow("ThunderDFrame", frm.Caption)

    If mFormHwnd <> 0 Then
        mHookHandle = SetWindowsHookEx(WH_MOUSE_LL, AddressOf LowLevelMouseProc, 0, 0)
    End If
End Sub


Public Sub UnhookMouseWheel()
    If mHookHandle <> 0 Then
        UnhookWindowsHookEx mHookHandle
        mHookHandle = 0
    End If
    Set mTargetFrame = Nothing
    Set mTargetForm = Nothing
    mFormHwnd = 0
End Sub


#If VBA7 Then
Public Function LowLevelMouseProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByRef lParam As MSLLHOOKSTRUCT) As LongPtr
#Else
Public Function LowLevelMouseProc(ByVal nCode As Long, ByVal wParam As Long, ByRef lParam As MSLLHOOKSTRUCT) As Long
#End If
    On Error GoTo SafeExit

    If nCode >= 0 And wParam = WM_MOUSEWHEEL Then
        If Not mTargetFrame Is Nothing And mFormHwnd <> 0 Then
            If GetForegroundWindow() = mFormHwnd Then
                If mTargetFrame.ScrollBars <> fmScrollBarsNone And mTargetFrame.ScrollHeight > mTargetFrame.InsideHeight Then
                    If IsCursorInsideFrame(lParam.pt) Then
                        Dim wheelDelta As Long
                        wheelDelta = GetHiWord(lParam.mouseData)

                        Dim maxScroll As Single
                        Dim newTop As Single
                        maxScroll = mTargetFrame.ScrollHeight - mTargetFrame.InsideHeight

                        If wheelDelta > 0 Then
                            newTop = mTargetFrame.ScrollTop - SCROLL_STEP
                        Else
                            newTop = mTargetFrame.ScrollTop + SCROLL_STEP
                        End If

                        If newTop < 0 Then newTop = 0
                        If newTop > maxScroll Then newTop = maxScroll

                        mTargetFrame.ScrollTop = newTop
                    End If
                End If
            End If
        End If
    End If

SafeExit:
    LowLevelMouseProc = CallNextHookEx(mHookHandle, nCode, wParam, lParam)
End Function


Private Function GetHiWord(ByVal dwValue As Long) As Long
    Dim hi As Long
    hi = (dwValue \ &H10000) And &HFFFF&
    If hi >= &H8000& Then
        GetHiWord = hi - &H10000
    Else
        GetHiWord = hi
    End If
End Function


Private Function IsCursorInsideFrame(ByRef pt As POINTAPI) As Boolean
    Dim rcForm As RECT
    If GetWindowRect(mFormHwnd, rcForm) = 0 Then Exit Function

    Dim dpiX As Double, dpiY As Double
    GetScreenDpiScale dpiX, dpiY

    Dim frameLeftPx As Long, frameTopPx As Long, frameRightPx As Long, frameBottomPx As Long
    frameLeftPx = rcForm.Left + CLng(mTargetFrame.Left * dpiX) + 4
    frameTopPx = rcForm.Top + CLng(mTargetFrame.Top * dpiY) + 22
    frameRightPx = frameLeftPx + CLng(mTargetFrame.Width * dpiX)
    frameBottomPx = frameTopPx + CLng(mTargetFrame.Height * dpiY)

    If pt.x >= frameLeftPx And pt.x <= frameRightPx And pt.y >= frameTopPx And pt.y <= frameBottomPx Then
        IsCursorInsideFrame = True
    End If
End Function


Private Sub GetScreenDpiScale(ByRef scaleX As Double, ByRef scaleY As Double)
#If VBA7 Then
    Dim hdc As LongPtr
#Else
    Dim hdc As Long
#End If
    hdc = GetDC(0)
    scaleX = GetDeviceCaps(hdc, 88) / 72#
    scaleY = GetDeviceCaps(hdc, 90) / 72#
    ReleaseDC 0, hdc
End Sub
