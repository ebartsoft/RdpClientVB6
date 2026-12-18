Attribute VB_Name = "modWheel"
Option Explicit

' Minimal window-proc subclass for WM_MOUSEWHEEL.  VB6 controls have no wheel
' event, so the canvas window is hooked after connect and restored on unload.
Private mHooked    As Long
Private mOldProc   As Long
' Accumulated wheel delta in multiples of 120; the GUI timer drains it.
Public gWheelDelta As Long
' pointerFlags for one vertical wheel event.  The rotation belongs to the low 9
' bits of pointerFlags (WheelRotationMask, 9-bit two's complement) - xPos/yPos
' are ignored by the server for wheel events.  Putting the rotation in xPos
' made wheel-down scroll by -256 units and wheel-up scroll by zero.

'================================================
' WheelFlags
'================================================
Public Function WheelFlags(ByVal rotation As Long) As Long
    WheelFlags = &H200& Or (rotation And &H1FF&)
End Function

'================================================
' WheelHook
'================================================
Public Sub WheelHook(ByVal hWnd As Long)
    If hWnd = 0 Then Exit Sub
    If mHooked <> 0 Then WheelUnhook
    mOldProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WheelProc)
    If mOldProc <> 0 Then
        mHooked = hWnd
        gWheelDelta = 0
    End If
End Sub

'================================================
' WheelUnhook
'================================================
Public Sub WheelUnhook()
    If mHooked <> 0 And mOldProc <> 0 Then
        SetWindowLong mHooked, GWL_WNDPROC, mOldProc
    End If
    mHooked = 0
    mOldProc = 0
    gWheelDelta = 0
    SetCursor LoadCursor(0, IDC_ARROW)
End Sub

'================================================
' WheelProc
'================================================
Public Function WheelProc(ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim delta As Long
    If Msg = WM_SETCURSOR Then
        ' The remote pointer is drawn into the canvas; hide the local cursor
        ' while it is over our window to avoid a double cursor.
        SetCursor 0
        WheelProc = 1
        Exit Function
    End If
    If Msg = WM_MOUSEWHEEL Then
        delta = (wParam \ &H10000) And &HFFFF&
        If delta >= 32768 Then delta = delta - 65536
        gWheelDelta = gWheelDelta + delta
        WheelProc = 0
        Exit Function
    End If
    If mOldProc <> 0 Then
        WheelProc = CallWindowProc(mOldProc, hWnd, Msg, wParam, lParam)
    End If
End Function
