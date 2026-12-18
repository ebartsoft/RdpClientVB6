Attribute VB_Name = "modKeys"
Option Explicit

' Low-level keyboard hook: captures the two Windows keys while the client
' window is active and forwards them to the remote session instead of letting
' the local shell swallow them.
Private mHook As Long
Private mHwnd As Long
Private mLWin As Boolean
Private mRWin As Boolean

'================================================
' KeysHookStart
'================================================
Public Function KeysHookStart(ByVal hwnd As Long) As Boolean
    mHwnd = hwnd
    If mHook = 0 And hwnd <> 0 Then
        mHook = SetWindowsHookEx(WH_KEYBOARD_LL, AddressOf KeysHookProc, GetModuleHandleW(0), 0)
    End If
    KeysHookStart = (mHook <> 0)
End Function

'================================================
' KeysHookStop
'================================================
Public Sub KeysHookStop()
    If mHook <> 0 Then
        UnhookWindowsHookEx mHook
        mHook = 0
    End If
    mHwnd = 0
    mLWin = False
    mRWin = False
End Sub

'================================================
' HookActive
'================================================
Private Function HookActive() As Boolean
    If mHook = 0 Or mHwnd = 0 Then Exit Function
    If GetForegroundWindow() <> mHwnd Then Exit Function
    If Not SessionIsOpen() Then Exit Function
    HookActive = True
End Function

'================================================
' KeysHookProc
'================================================
Public Function KeysHookProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim ks     As KBDLLHOOKSTRUCT
    Dim isDown As Boolean
    Dim isUp   As Boolean
    If nCode >= 0 Then
        isDown = (wParam = WM_KEYDOWN Or wParam = WM_SYSKEYDOWN)
        isUp = (wParam = WM_KEYUP Or wParam = WM_SYSKEYUP)
        If isDown Or isUp Then
            CopyMemory VarPtr(ks), lParam, Len(ks)
            If ks.vkCode = VK_LWIN Then
                If isDown Then
                    If Not mLWin Then
                        If HookActive() Then
                            mLWin = True
                            SessionSendScancode ks.scanCode, False, True
                        End If
                    End If
                    If mLWin Then
                        KeysHookProc = 1
                        Exit Function
                    End If
                ElseIf mLWin Then
                    mLWin = False
                    If SessionIsOpen() Then SessionSendScancode ks.scanCode, True, True
                    KeysHookProc = 1
                    Exit Function
                End If
            ElseIf ks.vkCode = VK_RWIN Then
                If isDown Then
                    If Not mRWin Then
                        If HookActive() Then
                            mRWin = True
                            SessionSendScancode ks.scanCode, False, True
                        End If
                    End If
                    If mRWin Then
                        KeysHookProc = 1
                        Exit Function
                    End If
                ElseIf mRWin Then
                    mRWin = False
                    If SessionIsOpen() Then SessionSendScancode ks.scanCode, True, True
                    KeysHookProc = 1
                    Exit Function
                End If
            End If
        End If
    End If
    KeysHookProc = CallNextHookEx(0, nCode, wParam, lParam)
End Function
