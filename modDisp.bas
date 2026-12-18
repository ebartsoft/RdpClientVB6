Attribute VB_Name = "modDisp"
Option Explicit

' Display control (MS-RDPEDISP) over the DisplayControl dynamic channel.
'
' The server publishes its limits once the DVC is open; the client then asks
' for a new desktop size by sending a DISPLAYCONTROL_MONITOR_LAYOUT_PDU.  A
' successful request makes the server send Deactivate All followed by a new
' Demand Active, so the frame buffer is resized on that boundary.
Private Const DC_TYPE_MONITOR_LAYOUT As Long = &H2
Private Const DC_TYPE_CAPS As Long = &H5
Private Const DC_MONITOR_PRIMARY As Long = &H1
Private Const DC_MONITOR_SIZE As Long = 40
Private Const DC_MAX_SIDE As Long = 8192
Private Const DC_MIN_SIDE As Long = 200
Private mCapsSeen    As Boolean
Private mMaxMonitors As Long
Private mAreaA       As Long
Private mAreaB       As Long
' Size of the last request that the server accepted on the wire.  Applied to
' the frame buffer when the reactivation sequence starts.
Private mPending     As Boolean
Private mPendingW    As Long
Private mPendingH    As Long
' The first monitor layout must be pushed as soon as the channel opens: the
' server drops layout requests that arrive after it has finished initialising
' the channel (its DISPLAYCONTROL_CAPS_PDU).
Private mInitialDone As Boolean

'================================================
' DispReset
'================================================
Public Sub DispReset()
    mCapsSeen = False
    mMaxMonitors = 0
    mAreaA = 0
    mAreaB = 0
    mPending = False
    mPendingW = 0
    mPendingH = 0
    mInitialDone = False
End Sub

' True exactly once, the first time the display control channel is open AND the
' server has published its caps.

'================================================
' DispNeedInitial
'================================================
Public Function DispNeedInitial() As Boolean
    If mInitialDone Then Exit Function
    If DvcDisplayChannel() = 0 Then Exit Function
    If Not mCapsSeen Then Exit Function
    mInitialDone = True
    DispNeedInitial = True
End Function

' Display control is usable as soon as its DVC is open.  Windows does not
' always send DISPLAYCONTROL_CAPS_PDU first, so the caps are treated as
' advisory: when they do arrive, DispRequestResize honours the area limit.

'================================================
' DispReady
'================================================
Public Function DispReady() As Boolean
    DispReady = (DvcDisplayChannel() <> 0)
End Function

'================================================
' DispHandleMessage
'================================================
Public Sub DispHandleMessage(ByRef b() As Byte)
    Dim n     As Long
    Dim ptype As Long
    Dim plen  As Long
    n = ArrayLen(b)
    If n < 8 Then Exit Sub
    ptype = U32LE(b, 0)
    plen = U32LE(b, 4)
    If plen < 8 Or plen > n Then plen = n
    Select Case ptype
        Case DC_TYPE_CAPS
            If plen < 20 Then
#If DEBUG_BUILD Then
                DvcLog "disp: short caps (" & plen & " bytes)"
#End If
                Exit Sub
            End If
            mMaxMonitors = U32LE(b, 8)
            mAreaA = U32LE(b, 12)
            mAreaB = U32LE(b, 16)
            mCapsSeen = True
#If DEBUG_BUILD Then
            DvcLog "disp: caps monitors=" & mMaxMonitors & _
                   " areaFactor=" & mAreaA & "x" & mAreaB
#End If
        Case DC_TYPE_MONITOR_LAYOUT
            ' Server-side layout notification; nothing to do for a single
            ' monitor client beyond logging the size.
#If DEBUG_BUILD Then
            DvcLog "disp: server layout (" & plen & " bytes)"
#End If
        Case Else
#If DEBUG_BUILD Then
            DvcLog "disp: pdu type=" & ptype & " (" & plen & " bytes)"
#End If
    End Select
End Sub

' Asks the server for a w x h desktop.  Returns False when the channel is not
' ready or the server's limits reject the size.

'================================================
' DispRequestResize
'================================================
Public Function DispRequestResize(ByVal w As Long, ByVal h As Long) As Boolean
    Dim pdu()   As Byte
    Dim maxArea As Double
    Dim side    As Long
    If Not DispReady() Then Exit Function
    side = w
    If side < DC_MIN_SIDE Then side = DC_MIN_SIDE
    If side > DC_MAX_SIDE Then side = DC_MAX_SIDE
    w = side
    side = h
    If side < DC_MIN_SIDE Then side = DC_MIN_SIDE
    If side > DC_MAX_SIDE Then side = DC_MAX_SIDE
    h = side
    If (w And 1) <> 0 Then w = w + 1
    If w > DC_MAX_SIDE Then w = DC_MAX_SIDE
    If mCapsSeen Then
        maxArea = CDbl(mMaxMonitors) * CDbl(mAreaA) * CDbl(mAreaB)
        If maxArea > 0 Then
            If CDbl(w) * CDbl(h) > maxArea Then
#If DEBUG_BUILD Then
                DvcLog "disp: " & w & "x" & h & " above server area limit"
#End If
                Exit Function
            End If
        End If
    End If
    pdu = NewBytes(8 + 4 + 4 + DC_MONITOR_SIZE)
    PutU32LE pdu, 0, DC_TYPE_MONITOR_LAYOUT
    PutU32LE pdu, 4, 8 + 4 + 4 + DC_MONITOR_SIZE
    PutU32LE pdu, 8, DC_MONITOR_SIZE
    PutU32LE pdu, 12, 1                          ' NumMonitors
    ' DISPLAYCONTROL_MONITOR_LAYOUT, primary at (0,0).
    PutU32LE pdu, 16, DC_MONITOR_PRIMARY
    PutU32LE pdu, 20, 0                          ' Left
    PutU32LE pdu, 24, 0                          ' Top
    PutU32LE pdu, 28, w                          ' Width
    PutU32LE pdu, 32, h                          ' Height
    PutU32LE pdu, 36, 0                          ' PhysicalWidth (ignored)
    PutU32LE pdu, 40, 0                          ' PhysicalHeight (ignored)
    PutU32LE pdu, 44, 0                          ' Orientation landscape
    PutU32LE pdu, 48, 100                        ' DesktopScaleFactor %
    PutU32LE pdu, 52, 100                        ' DeviceScaleFactor %
    If Not DvcSendToDisplay(pdu) Then
#If DEBUG_BUILD Then
        DvcLog "disp: send failed"
#End If
        Exit Function
    End If
    mPending = True
    mPendingW = w
    mPendingH = h
    DispRequestResize = True
#If DEBUG_BUILD Then
    DvcLog "disp: requested " & w & "x" & h
#End If
End Function

' Called when the server sends Deactivate All.  The new desktop size takes
' effect on the reactivation that follows, so the frame buffer is switched
' over here - before the Confirm Active advertises the new size.

'================================================
' DispApplyPending
'================================================
Public Function DispApplyPending() As Boolean
    If Not mPending Then Exit Function
    mPending = False
    If mPendingW = FrameWidth() And mPendingH = FrameHeight() Then
        DispApplyPending = True
        Exit Function
    End If
    ' Updates that arrive before the reactivation still describe the old desktop.
    FrameSuspendBitmaps
    FrameResize mPendingW, mPendingH
#If DEBUG_BUILD Then
    DvcLog "disp: frame resized to " & mPendingW & "x" & mPendingH
#End If
    DispApplyPending = True
End Function
