VERSION 5.00
Begin VB.Form frmClient 
   Caption         =   "RDP Client VB6"
   ClientHeight    =   7995
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   12000
   Icon            =   "frmClient.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7995
   ScaleWidth      =   12000
   Begin VB.PictureBox picCanvas 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00161616&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3705
      Left            =   600
      ScaleHeight     =   247
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   424
      TabIndex        =   1
      Top             =   240
      Width           =   6360
   End
   Begin VB.Timer tmrSession 
      Interval        =   15
      Left            =   0
      Top             =   0
   End
   Begin VB.Label lblStatus 
      BackColor       =   &H00161616&
      Caption         =   "Not connected"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FAFAFA&
      Height          =   285
      Left            =   600
      TabIndex        =   0
      Top             =   4080
      Width           =   6360
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileConnect 
         Caption         =   "&Connect..."
      End
      Begin VB.Menu mnuFileDisconnect 
         Caption         =   "&Disconnect"
      End
      Begin VB.Menu mnuFileReconnect 
         Caption         =   "&Reconnect"
      End
      Begin VB.Menu mnuFileSep3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileImport 
         Caption         =   "&Import .rdp..."
      End
      Begin VB.Menu mnuFileExport 
         Caption         =   "&Export .rdp..."
      End
      Begin VB.Menu mnuFileSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuScreenshot 
         Caption         =   "Screenshot"
      End
      Begin VB.Menu mnuFileSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuSession 
      Caption         =   "&Session"
      Begin VB.Menu mnuSessionCad 
         Caption         =   "Send Ctrl+Alt+Del"
      End
      Begin VB.Menu mnuSessionUnlock 
         Caption         =   "Unlock with password"
      End
      Begin VB.Menu mnuSessionCancelClip 
         Caption         =   "Cancel clipboard transfer"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuViewFullScreen 
         Caption         =   "Full screen (F11)"
      End
      Begin VB.Menu mnuViewSep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuViewDynResize 
         Caption         =   "Resize remote desktop to window"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "frmClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'
' O    O    O
'  \__/ \__/
'  /=||=||=\   oouuuunnnnnnnnmmmmmmmmmmmmmm\
' // ||_||               RdpClientVB6       \
' \\ /\ #\     oouuuunnnnnnnnmmmmmmmmmmmmmmmm\
' /=(  \  )==>       by EBArtSoft@ + AI       \
'//  \O_\/         Copyright © 2006 - 2026     \
'\\  || ||        https://www.ebartsoft.com     \
' \==||=||==/  oouuuunnnnnnnnmmmmmmmmmmmmmmmmmmmm\
' ===========
'==== E.B ====
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
'                            AI ASSISTANCE
'
'                  OpenCode - DeepSeek V4.1 Flash 1214
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
' MIT License
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in
' all copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
' THE SOFTWARE.
'

' S7: full screen (borderless over the monitor) and 1:1 panning.
Private Const BAR_SIZE As Long = 12
Private Const BAR_MIN_THUMB As Long = 24
' Automatic reconnection: bounded attempts with capped exponential backoff.
Private Const AR_MAX_ATTEMPTS As Long = 6
Private Const AR_FIRST_DELAY_MS As Long = 300
Private Const AR_MAX_DELAY_MS As Long = 5000
' Idle refresh probes: one probe, one retry, then treat as a stalled link.
Private Const AR_PROBE_RETRY_MS As Long = 10000
' S5 GUI: connect, pump one PDU per timer tick, paint the 32-bpp frame into
' picCanvas.  The protocol work is shared with /session through SessionOpen /
' SessionPump / SessionClose.
Private mLastFrameVersion  As Long
Private mLastFrameW        As Long
Private mLastFrameH        As Long
Private mAnnouncedComplete As Boolean
Private mStatus            As String
Private mLastMouseX        As Long
Private mLastMouseY        As Long
' Local coords and button of the last MouseDown, used to validate DblClick.
Private mLastDownX         As Single
Private mLastDownY         As Single
Private mLastDownButton    As Long
Private mUnlockStep        As Long
Private mUnlockWait        As Long
Private mDynResizeWanted   As Boolean
Private mResizeTicks       As Long
Private mWantW             As Long
Private mWantH             As Long
Private mWantSent          As Boolean
Private mWantTries         As Long
Private mWantWait          As Long
Private mForceLayout       As Boolean
Private mSessionOver       As Boolean
' True when the overlay explains a lost session rather than the idle "start a
' connection" screen.  A resize repaints the matching state.
Private mSessionLost       As Boolean
' Extra line for the idle screen (a failed connect); cleared on success.
Private mIdleNote          As String
Private mClipSeqSeen       As Long
' True while a resized frame is still assembling: painting it early shows black bands.
Private mHoldPaint         As Boolean
Private mHoldUntil         As Long
' A resized canvas must not keep pixels from the old frame.
Private mClearBeforePaint  As Boolean
' One full refresh is requested after a frame resize so the server repaints the
' whole new surface instead of leaving old-size fragments behind.
Private mResizeRefresh     As Boolean
Private mIdleTicks         As Long
Private mProbeSent         As Boolean
Private mProbeWarned       As Boolean
Private mProbeDone         As Boolean
Private mProbeNextTick     As Long
Private mModalOpen         As Boolean
Private mReconnectActive   As Boolean
Private mReconnectAttempt  As Long
Private mReconnectNextTick As Long
Private mReconnectDelayMs  As Long
Private mReconnectTarget   As String
Private mReconnectDetail   As String
Private mConnectBusy       As Boolean
Private mFullScreen        As Boolean
Private mSavedStyle        As Long
Private mSavedMenu         As Long
Private mSavedRect         As RECT
Private mFsKeyDown         As Boolean
Private mBarDrag           As Long
Private mBarGrab           As Long
Private mBarVThumbY        As Long
Private mBarVThumbH        As Long
Private mBarHTrack         As Long
Private mBarHThumbX        As Long
Private mBarHThumbW        As Long

'================================================
' Form_Load
'================================================
Private Sub Form_Load()
    ConfigLoad
    If gWidth <= 0 Then gWidth = 1024
    If gHeight <= 0 Then gHeight = 768
    If gBpp <= 0 Then gBpp = 32
    ' The View menu choice is persisted and loaded by ConfigLoad; the env hook
    ' still forces it off for one run so the no-resize path stays scriptable.
    If DbgEnv("RDP_GUI_NO_DYNRESIZE") = "1" Then gResizeRemote = False
    mDynResizeWanted = gResizeRemote
    FrameSetFit (DbgEnv("RDP_GUI_1TO1") <> "1")
    SyncViewMenu
    mStatus = "Not connected"
    tmrSession.Enabled = False
    mSessionOver = True
    mSessionLost = False
    RestoreWindowGeometry
    Layout
    UpdateStatus
    ' Start in the advertised idle state: no session is attempted and the
    ' canvas ignores clicks; File > Connect... is the only way in.
    ShowIdleScreen
    KeysHookStart Me.hwnd
End Sub

' The window belongs to the user: its rect is restored from the INI, or
' 800x600 centred when nothing valid was saved.  The session itself never
' moves or resizes this window; the remote desktop is scaled into the canvas.

'================================================
' RestoreWindowGeometry
'================================================
Private Sub RestoreWindowGeometry()
    Dim l   As Long
    Dim t   As Long
    Dim w   As Long
    Dim h   As Long
    Dim twx As Long
    Dim twy As Long
    twx = Screen.TwipsPerPixelX
    twy = Screen.TwipsPerPixelY
    If ReadWindowRect(l, t, w, h) Then
        If RectUsable(l, t, w, h) Then
            Me.Move l * twx, t * twy, w * twx, h * twy
            Exit Sub
        End If
    End If
    ' Default: 800x600, centred on the primary screen.
    w = 800
    h = 600
    l = (Screen.width \ twx - w) \ 2
    t = (Screen.height \ twy - h) \ 2
    If l < 0 Then l = 0
    If t < 0 Then t = 0
    Me.Move l * twx, t * twy, w * twx, h * twy
End Sub

'================================================
' ReadWindowRect
'================================================
Private Function ReadWindowRect(ByRef l As Long, ByRef t As Long, ByRef w As Long, ByRef h As Long) As Boolean
    If Len(Trim$(IniRead("Window", "Width", ""))) = 0 Then Exit Function
    w = CLng(Val(IniRead("Window", "Width", "0")))
    h = CLng(Val(IniRead("Window", "Height", "0")))
    l = CLng(Val(IniRead("Window", "Left", "0")))
    t = CLng(Val(IniRead("Window", "Top", "0")))
    ReadWindowRect = (w > 0 And h > 0)
End Function

' Rejects a stored rect that could land off every monitor: a resolution
' change or a disconnected second screen must not hide the window.

'================================================
' RectUsable
'================================================
Private Function RectUsable(ByVal l As Long, ByVal t As Long, ByVal w As Long, ByVal h As Long) As Boolean
    Dim vx As Long
    Dim vy As Long
    Dim vw As Long
    Dim vh As Long
    Dim x2 As Long
    Dim y2 As Long
    If w < 320 Or h < 240 Then Exit Function
    If w > 8192 Or h > 8192 Then Exit Function
    vx = GetSystemMetrics(SM_XVIRTUALSCREEN)
    vy = GetSystemMetrics(SM_YVIRTUALSCREEN)
    vw = GetSystemMetrics(SM_CXVIRTUALSCREEN)
    vh = GetSystemMetrics(SM_CYVIRTUALSCREEN)
    x2 = l + w
    y2 = t + h
    If l < vx Then l = vx
    If t < vy Then t = vy
    If x2 > vx + vw Then x2 = vx + vw
    If y2 > vy + vh Then y2 = vy + vh
    RectUsable = ((x2 - l) >= 120 And (y2 - t) >= 60)
End Function

'================================================
' SaveWindowGeometry
'================================================
Private Sub SaveWindowGeometry()
    Dim r As RECT
    If mFullScreen Then Exit Sub
    If Me.WindowState <> vbNormal Then Exit Sub
    If GetWindowRect(Me.hwnd, r) = 0 Then Exit Sub
    If r.right - r.left < 200 Then Exit Sub
    IniWrite "Window", "Left", CStr(r.left)
    IniWrite "Window", "Top", CStr(r.top)
    IniWrite "Window", "Width", CStr(r.right - r.left)
    IniWrite "Window", "Height", CStr(r.bottom - r.top)
End Sub

'================================================
' Form_Resize
'================================================
Private Sub Form_Resize()
    On Error GoTo Failed
    Layout
    PaintFrame
    QueueResize
    Exit Sub
Failed:
    LogFatal "frmClient.Form_Resize", Err.Number, Err.Description
End Sub

'================================================
' Form_Unload
'================================================
Private Sub Form_Unload(Cancel As Integer)
    ' A local paste can be blocked in the OLE FileContents callback while the
    ' pull is being pumped; closing the window then would destroy the data object.
    If ClipboardRenderActive() Then
        Cancel = 1
        SetStatus "clipboard paste in progress - cancel the transfer first"
        Exit Sub
    End If
    KeysHookStop
    DisconnectSession
    ClipOleShutdown
    SaveWindowGeometry
    SockCleanup
End Sub

'================================================
' mnuScreenshot_Click
'================================================
Private Sub mnuScreenshot_Click()
    ' Only a live desktop is worth a file; a disconnected canvas is blank and
    ' a connected one can still be waiting for its first frame.
    If Not SessionIsOpen() Then
        SetStatus "not connected - nothing to capture"
        Exit Sub
    End If
    If Not FrameReady() Then
        SetStatus "waiting for the desktop - try again in a moment"
        Exit Sub
    End If
    SaveScreenshot
End Sub

'================================================
' SaveScreenshot
'================================================
Private Sub SaveScreenshot()
    Dim folder As String
    Dim base   As String
    Dim path   As String
    Dim n      As Long
    On Error GoTo Failed
    folder = ExeDirW() & "\screenshots"
    If Not FsExistsW(folder) Then MakeDirW folder
    folder = folder & "\"
    ' Colons and spaces are illegal in file names, so the timestamp uses - and _.
    base = "rdp-" & Format$(now, "yyyy-mm-dd_hh-nn-ss")
    path = folder & base & ".bmp"
    n = 1
    ' Now has one-second resolution: keep a second capture in the same second.
    Do While FsExistsW(path)
        n = n + 1
        path = folder & base & "_" & n & ".bmp"
    Loop
    If Not SaveWindowBmpW(picCanvas.hwnd, path) Then
        SetStatus "screenshot failed (capture)"
        Exit Sub
    End If
    SetStatus "screenshot: screenshots\" & mid$(path, Len(folder) + 1)
    Exit Sub
Failed:
    LogFatal "frmClient.SaveScreenshot", Err.Number, Err.Description
    SetStatus "screenshot failed (" & Err.Number & ")"
End Sub

'================================================
' SyncViewMenu
'================================================
Private Sub SyncViewMenu()
    mnuViewFullScreen.Checked = mFullScreen
    mnuViewDynResize.Checked = mDynResizeWanted
End Sub

'================================================
' mnuViewFullScreen_Click
'================================================
Private Sub mnuViewFullScreen_Click()
    ToggleFullScreen
End Sub

'================================================
' mnuViewDynResize_Click
'================================================
Private Sub mnuViewDynResize_Click()
    gResizeRemote = Not gResizeRemote
    mDynResizeWanted = gResizeRemote
    ' Write on the click, not on exit: a crash must not lose the choice.
    If mDynResizeWanted Then
        IniWrite "View", "ResizeRemote", "1"
    Else
        IniWrite "View", "ResizeRemote", "0"
    End If
    SyncViewMenu
    If mDynResizeWanted Then QueueResize
End Sub

' ------------------------------------------------------------------ view state

' Image area of the canvas: in 1:1 mode thin scrollbars are drawn on the right
' and bottom edges when the desktop is larger than the window.

'================================================
' Viewport
'================================================
Private Sub Viewport(ByRef vw As Long, ByRef vh As Long, ByRef needV As Boolean, ByRef needH As Boolean)
    Dim cw As Long
    Dim ch As Long
    cw = picCanvas.ScaleWidth
    ch = picCanvas.ScaleHeight
    needV = False
    needH = False
    If Not FrameFit() And FrameReady() Then
        needV = (FrameHeight() > ch)
        If needV Then
            needH = (FrameWidth() > cw - BAR_SIZE)
        Else
            needH = (FrameWidth() > cw)
        End If
    End If
    ' VB6 True is -1, so no arithmetic on the flags.
    vw = cw
    vh = ch
    If needV Then vw = cw - BAR_SIZE
    If needH Then vh = ch - BAR_SIZE
    If vw < 1 Then vw = 1
    If vh < 1 Then vh = 1
End Sub

'================================================
' ThumbLen
'================================================
Private Function ThumbLen(ByVal track As Long, ByVal content As Long, ByVal view As Long) As Long
    Dim n As Long
    If content <= 0 Or track <= 0 Then
        ThumbLen = track
        Exit Function
    End If
    n = track * view \ content
    If n < BAR_MIN_THUMB Then n = BAR_MIN_THUMB
    If n > track Then n = track
    ThumbLen = n
End Function

'================================================
' ThumbPos
'================================================
Private Function ThumbPos(ByVal track As Long, ByVal content As Long, ByVal view As Long, ByVal pan As Long, ByVal thumb As Long) As Long
    Dim span   As Long
    Dim maxPan As Long
    span = track - thumb
    If span < 0 Then span = 0
    maxPan = content - view
    If maxPan <= 0 Or span = 0 Then Exit Function
    ThumbPos = pan * span \ maxPan
    If ThumbPos < 0 Then ThumbPos = 0
    If ThumbPos > span Then ThumbPos = span
End Function

' Fills the bar geometry members from the current sizes and pan.

'================================================
' BarGeom
'================================================
Private Sub BarGeom(ByVal vw As Long, ByVal vh As Long, ByVal needV As Boolean, ByVal needH As Boolean)
    Dim cw As Long
    Dim ch As Long
    cw = picCanvas.ScaleWidth
    ch = picCanvas.ScaleHeight
    mBarVThumbH = ThumbLen(ch, FrameHeight(), vh)
    mBarVThumbY = ThumbPos(ch, FrameHeight(), vh, FramePanY(), mBarVThumbH)
    mBarHTrack = cw
    If needV Then mBarHTrack = cw - BAR_SIZE
    mBarHThumbW = ThumbLen(mBarHTrack, FrameWidth(), vw)
    mBarHThumbX = ThumbPos(mBarHTrack, FrameWidth(), vw, FramePanX(), mBarHThumbW)
End Sub

'================================================
' DrawBars
'================================================
Private Sub DrawBars(ByVal vw As Long, ByVal vh As Long, ByVal needV As Boolean, ByVal needH As Boolean)
    Dim cw As Long
    Dim ch As Long
    If Not needV And Not needH Then Exit Sub
    cw = picCanvas.ScaleWidth
    ch = picCanvas.ScaleHeight
    BarGeom vw, vh, needV, needH
    If needV Then
        picCanvas.Line (vw, 0)-(cw - 1, ch - 1), &H303030, BF
        picCanvas.Line (vw + 2, mBarVThumbY)-(cw - 3, mBarVThumbY + mBarVThumbH - 1), &H909090, BF
    End If
    If needH Then
        picCanvas.Line (0, vh)-(vw - 1, ch - 1), &H303030, BF
        picCanvas.Line (mBarHThumbX, vh + 2)-(mBarHThumbX + mBarHThumbW - 1, ch - 3), &H909090, BF
    End If
End Sub

' 1 = vertical bar, 2 = horizontal bar, 0 = not on a bar.

'================================================
' BarHit
'================================================
Private Function BarHit(ByVal x As Long, ByVal y As Long) As Long
    Dim vw    As Long
    Dim vh    As Long
    Dim needV As Boolean
    Dim needH As Boolean
    Viewport vw, vh, needV, needH
    If needV And x >= vw Then
        BarHit = 1
    ElseIf needH And y >= vh Then
        BarHit = 2
    End If
End Function

'================================================
' BarDown
'================================================
Private Sub BarDown(ByVal which As Long, ByVal x As Long, ByVal y As Long)
    Dim vw    As Long
    Dim vh    As Long
    Dim needV As Boolean
    Dim needH As Boolean
    Viewport vw, vh, needV, needH
    BarGeom vw, vh, needV, needH
    mBarDrag = which
    SetCapture picCanvas.hwnd
    If which = 1 Then
        If y >= mBarVThumbY And y < mBarVThumbY + mBarVThumbH Then
            mBarGrab = y - mBarVThumbY
        Else
            mBarGrab = mBarVThumbH \ 2
            BarDragTo x, y
        End If
    Else
        If x >= mBarHThumbX And x < mBarHThumbX + mBarHThumbW Then
            mBarGrab = x - mBarHThumbX
        Else
            mBarGrab = mBarHThumbW \ 2
            BarDragTo x, y
        End If
    End If
End Sub

'================================================
' BarDragTo
'================================================
Private Sub BarDragTo(ByVal x As Long, ByVal y As Long)
    Dim vw    As Long
    Dim vh    As Long
    Dim needV As Boolean
    Dim needH As Boolean
    Dim pos   As Long
    Dim span  As Long
    If mBarDrag = 0 Then Exit Sub
    Viewport vw, vh, needV, needH
    BarGeom vw, vh, needV, needH
    If mBarDrag = 1 Then
        span = picCanvas.ScaleHeight - mBarVThumbH
        If span <= 0 Then Exit Sub
        pos = y - mBarGrab
        If pos < 0 Then pos = 0
        If pos > span Then pos = span
        FrameSetPan FramePanX(), pos * (FrameHeight() - vh) \ span
    Else
        span = mBarHTrack - mBarHThumbW
        If span <= 0 Then Exit Sub
        pos = x - mBarGrab
        If pos < 0 Then pos = 0
        If pos > span Then pos = span
        FrameSetPan pos * (FrameWidth() - vw) \ span, FramePanY()
    End If
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
#If DEBUG_BUILD Then
        DvcLog "view: pan " & FramePanX() & "," & FramePanY()
#End If
    End If
    PaintFrame
End Sub

'================================================
' BarUp
'================================================
Private Sub BarUp()
    If mBarDrag = 0 Then Exit Sub
    mBarDrag = 0
    ReleaseCapture
End Sub

' ------------------------------------------------------------------ full screen

'================================================
' ToggleFullScreen
'================================================
Private Sub ToggleFullScreen()
    If mFullScreen Then
        ExitFullScreen
    Else
        EnterFullScreen
    End If
End Sub

'================================================
' EnterFullScreen
'================================================
Private Sub EnterFullScreen()
    Dim mi As MONITORINFO
    Dim w  As Long
    Dim h  As Long
    If mFullScreen Then Exit Sub
    GetWindowRect Me.hwnd, mSavedRect
    mSavedStyle = GetWindowLong(Me.hwnd, GWL_STYLE)
    mFullScreen = True
    SyncViewMenu
    lblStatus.visible = False
    Layout
    mSavedMenu = GetMenu(Me.hwnd)
    SetMenu Me.hwnd, 0&
    SetWindowLong Me.hwnd, GWL_STYLE, (mSavedStyle And Not (WS_CAPTION Or WS_THICKFRAME Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX)) Or WS_POPUP
    mi.cbSize = Len(mi)
    If GetMonitorInfo(MonitorFromWindow(Me.hwnd, MONITOR_DEFAULTTONEAREST), mi) <> 0 Then
        w = mi.rcMonitor.right - mi.rcMonitor.left
        h = mi.rcMonitor.bottom - mi.rcMonitor.top
        SetWindowPos Me.hwnd, 0, mi.rcMonitor.left, mi.rcMonitor.top, w, h, SWP_FRAMECHANGED Or SWP_NOZORDER Or SWP_SHOWWINDOW
        lblStatus.visible = False
        WantDesktop w, h
    End If
    Layout
    PaintFrame
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
#If DEBUG_BUILD Then
        DvcLog "view: full screen style=0x" & Hex$(GetWindowLong(Me.hwnd, GWL_STYLE)) & _
               " client=" & picCanvas.ScaleWidth & "x" & picCanvas.ScaleHeight
#End If
    End If
    SetStatus "full screen - F11 to leave"
End Sub

'================================================
' ExitFullScreen
'================================================
Private Sub ExitFullScreen()
    If Not mFullScreen Then Exit Sub
    mFullScreen = False
    SyncViewMenu
    lblStatus.visible = True
    SetWindowLong Me.hwnd, GWL_STYLE, mSavedStyle
    SetWindowPos Me.hwnd, 0, mSavedRect.left, mSavedRect.top, mSavedRect.right - mSavedRect.left, mSavedRect.bottom - mSavedRect.top, SWP_FRAMECHANGED Or SWP_NOZORDER
    If mSavedMenu <> 0 Then
        SetMenu Me.hwnd, mSavedMenu
        DrawMenuBar Me.hwnd
    End If
    Layout
    PaintFrame
    If mDynResizeWanted Then WantDesktop picCanvas.ScaleWidth, picCanvas.ScaleHeight
End Sub

'================================================
' WantDesktop
'================================================
Private Sub WantDesktop(ByVal w As Long, ByVal h As Long)
    ' The user's "Resize remote desktop to window" choice wins everywhere,
    ' including full screen entry and the first display-control layout.
    If Not mDynResizeWanted Then
        mForceLayout = False
        Exit Sub
    End If
    If w < 200 Or h < 200 Then Exit Sub
    ' Windows rejects odd widths; some servers also dislike odd heights.
    If (w And 1) <> 0 Then w = w - 1
    If (h And 1) <> 0 Then h = h - 1
    mWantW = w
    mWantH = h
    mWantSent = False
    mWantTries = 0
    mWantWait = 0
End Sub

' Debounces window resizes: once the user stops dragging, ask the server for a
' desktop that matches the canvas.  Without display control the frame is simply
' scaled to fit (see FramePaintTo).

'================================================
' QueueResize
'================================================
Private Sub QueueResize()
    If Not mDynResizeWanted Then Exit Sub
    If Not SessionIsOpen() Then Exit Sub
    If Not DispReady() Then Exit Sub
    If picCanvas.ScaleWidth < 200 Or picCanvas.ScaleHeight < 200 Then Exit Sub
    If picCanvas.ScaleWidth = FrameWidth() And picCanvas.ScaleHeight = FrameHeight() Then
        mResizeTicks = 0
        Exit Sub
    End If
    mResizeTicks = 30                    ' ~450 ms at the 15 ms timer interval
End Sub

'================================================
' ResizeTick
'================================================
Private Sub ResizeTick()
    Dim cw As Long
    Dim ch As Long
    On Error GoTo Failed
    ' Push the client's monitor layout as soon as display control opens - the
    ' server only honours a layout it receives while the channel is fresh.
    If DispNeedInitial() Then
        mForceLayout = True
        WantDesktop picCanvas.ScaleWidth, picCanvas.ScaleHeight
    End If
    ' Debounced window resize -> desired desktop size.
    If mResizeTicks > 0 Then
        mResizeTicks = mResizeTicks - 1
        If mResizeTicks = 0 And mDynResizeWanted Then
            cw = picCanvas.ScaleWidth
            ch = picCanvas.ScaleHeight
            If cw >= 200 And ch >= 200 Then
                If cw <> FrameWidth() Or ch <> FrameHeight() Then WantDesktop cw, ch
            End If
        End If
    End If
    ' Apply the desired size, and re-ask while the server ignores it.
    If mWantW = 0 Then Exit Sub
    If Not SessionIsOpen() Then Exit Sub
    If Not DispReady() Then Exit Sub
    If Not mForceLayout Then
        If FrameWidth() = mWantW And FrameHeight() = mWantH Then
            mWantW = 0
            mWantSent = False
            mWantTries = 0
            mWantWait = 0
            Exit Sub
        End If
    End If
    If mWantSent Then
        mWantWait = mWantWait + 1
        If mWantWait < 200 Then Exit Sub      ' ~3 s at the 15 ms interval
        mWantWait = 0
        mWantTries = mWantTries + 1
        If mWantTries > 5 Then
            mWantW = 0
            mWantSent = False
            SetStatus "desktop stays " & FrameWidth() & "x" & FrameHeight() & " (scaled)"
            Exit Sub
        End If
    End If
    If DispRequestResize(mWantW, mWantH) Then
        mWantSent = True
        mForceLayout = False
        If mWantTries = 0 Then SetStatus "requested desktop " & mWantW & "x" & mWantH
    End If
    Exit Sub
Failed:
    LogFatal "frmClient.ResizeTick", Err.Number, Err.Description
End Sub

'================================================
' Layout
'================================================
Private Sub Layout()
    If Me.WindowState = vbMinimized Then Exit Sub
    ' During creation/teardown the form can report a zero or tiny client size;
    ' moving the canvas to a negative height raises error 5 from Form_Resize.
    If Me.ScaleWidth < 1 Or Me.ScaleHeight < 1 Then Exit Sub
    ' mFullScreen, not lblStatus.Visible: VB can re-show the label when the
    ' window style changes, and the canvas must still fill the screen.
    If mFullScreen Then
        picCanvas.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
    Else
        If Me.ScaleHeight <= lblStatus.height Then Exit Sub
        lblStatus.Move 0, Me.ScaleHeight - lblStatus.height, Me.ScaleWidth
        picCanvas.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight - lblStatus.height
    End If
End Sub

' Paints the explanatory screen for a session that ended, so a dead connection
' does not look like a frozen desktop.  Also used when the server takes the
' session over for another client.  Repainted from PaintFrame on every resize.

'================================================
' ShowBanner
'================================================
Private Sub ShowBanner()
    PaintEndedScreen
    picCanvas.Refresh
End Sub

'================================================
' PaintEndedScreen
'================================================
Private Sub PaintEndedScreen()
    Dim reason As String
    reason = SessionLastError()
    If Len(reason) = 0 Then reason = "connection closed"
    PaintSessionOverlay "Session ended", reason, "Use the File menu > Reconnect to try again."
End Sub

' Startup / File > Disconnect: advertise the menu path, not a click gesture.
' Only File > Connect... may start a session.

'================================================
' ShowIdleScreen
'================================================
Private Sub ShowIdleScreen()
    PaintIdleScreen
    picCanvas.Refresh
End Sub

'================================================
' ShowReconnectOverlay
'================================================
Private Sub ShowReconnectOverlay()
    PaintReconnectScreen
    picCanvas.Refresh
End Sub

'================================================
' PaintReconnectScreen
'================================================
Private Sub PaintReconnectScreen()
    Dim detail As String
    detail = mReconnectDetail
    If Len(detail) = 0 Then detail = "Connection interrupted."
    If mReconnectAttempt > 0 Then
        detail = detail & vbCrLf & "Attempt " & mReconnectAttempt & " of " & AR_MAX_ATTEMPTS
    End If
    PaintSessionOverlay "Reconnecting", detail, "Use the File menu > Disconnect to stop."
End Sub

'================================================
' PaintIdleScreen
'================================================
Private Sub PaintIdleScreen()
    Dim detail As String
    If Len(mIdleNote) > 0 Then
        detail = mIdleNote
    ElseIf Len(gHost) > 0 Then
        detail = "Last target: "
        If Len(gUser) > 0 Then detail = detail & gUser & "@"
        detail = detail & TargetAddress()
    Else
        detail = "No remote session."
    End If
    PaintSessionOverlay "Not connected", detail, "Use the File menu > Connect... to start a session."
End Sub

' Draws one overlay for the current canvas size.  The caller refreshes; this
' must not call Refresh itself (it runs from the resize/paint path).

'================================================
' PaintSessionOverlay
'================================================
Private Sub PaintSessionOverlay(ByVal title As String, ByVal detail As String, ByVal hintText As String)
    Dim r      As RECT
    Dim hbr    As Long
    Dim body() As String
    Dim hint() As String
    Dim i      As Long
    Dim maxW   As Long
    Dim titleH As Long
    Dim lineH  As Long
    Dim totalH As Long
    Dim y      As Long
    If picCanvas.ScaleWidth < 80 Or picCanvas.ScaleHeight < 60 Then Exit Sub
    On Error Resume Next
    r.left = 0
    r.top = 0
    r.right = picCanvas.ScaleWidth
    r.bottom = picCanvas.ScaleHeight
    hbr = CreateSolidBrush(&H1E1E1E)
    If hbr <> 0 Then
        FillRect picCanvas.hdc, r, hbr
        DeleteObject hbr
    End If
    picCanvas.ForeColor = &HE0E0E0
    picCanvas.FontName = "Segoe UI"
    maxW = picCanvas.ScaleWidth - 48
    If maxW < 120 Then maxW = picCanvas.ScaleWidth
    ' Details are protocol/winsock strings and can be long; wrap them (and the
    ' hint) so they fit narrow windows.
    picCanvas.FontBold = False
    picCanvas.FontSize = 10
    body = WrapCanvasText(detail, maxW)
    hint = WrapCanvasText(hintText, maxW)
    lineH = picCanvas.TextHeight("X")
    picCanvas.FontBold = True
    picCanvas.FontSize = 14
    titleH = picCanvas.TextHeight("X")
    totalH = titleH + 8 + (UBound(body) + 1) * lineH + 6 + (UBound(hint) + 1) * lineH
    y = (picCanvas.ScaleHeight - totalH) \ 2
    If y < 16 Then y = 16
    picCanvas.FontBold = True
    picCanvas.FontSize = 14
    picCanvas.CurrentX = (picCanvas.ScaleWidth - picCanvas.TextWidth(title)) \ 2
    picCanvas.CurrentY = y
    picCanvas.Print title
    y = y + titleH + 8
    picCanvas.FontBold = False
    picCanvas.FontSize = 10
    For i = 0 To UBound(body)
        picCanvas.CurrentX = (picCanvas.ScaleWidth - picCanvas.TextWidth(body(i))) \ 2
        picCanvas.CurrentY = y
        picCanvas.Print body(i)
        y = y + lineH
    Next i
    y = y + 6
    For i = 0 To UBound(hint)
        picCanvas.CurrentX = (picCanvas.ScaleWidth - picCanvas.TextWidth(hint(i))) \ 2
        picCanvas.CurrentY = y
        picCanvas.Print hint(i)
        y = y + lineH
    Next i
End Sub

' Greedy word wrap measured with the canvas's current font.  Explicit line
' breaks (CR/LF) start a new centered line, so a composite detail such as
' "reason" + CRLF + "Attempt 1 of 6" is measured and centered line by line.

'================================================
' WrapCanvasText
'================================================
Private Function WrapCanvasText(ByVal text As String, ByVal maxW As Long) As String()
    Dim paras() As String
    Dim words() As String
    Dim lines() As String
    Dim n       As Long
    Dim cur     As String
    Dim i       As Long
    Dim j       As Long
    Dim para    As String
    text = replace(text, vbCrLf, vbLf)
    text = replace(text, vbCr, vbLf)
    paras = Split(text, vbLf)
    ReDim lines(0 To 0)
    n = 0
    For j = 0 To UBound(paras)
        para = paras(j)
        If Len(Trim$(para)) = 0 Then
            If n > 0 Then ReDim Preserve lines(0 To n)
            lines(n) = ""
            n = n + 1
        Else
            words = Split(para, " ")
            cur = ""
            For i = 0 To UBound(words)
                If Len(cur) = 0 Then
                    cur = words(i)
                ElseIf picCanvas.TextWidth(cur & " " & words(i)) <= maxW Then
                    cur = cur & " " & words(i)
                Else
                    If n > 0 Then ReDim Preserve lines(0 To n)
                    lines(n) = cur
                    n = n + 1
                    cur = words(i)
                End If
            Next i
            If Len(cur) > 0 Then
                If n > 0 Then ReDim Preserve lines(0 To n)
                lines(n) = cur
                n = n + 1
            End If
        End If
    Next j
    If n = 0 Then
        n = 1
        lines(0) = ""
    End If
    ReDim Preserve lines(0 To n - 1)
    WrapCanvasText = lines
End Function

'================================================
' SetStatus
'================================================
Private Sub SetStatus(ByVal text As String)
    mStatus = text
    UpdateStatus
End Sub

'================================================
' UpdateStatus
'================================================
Private Sub UpdateStatus()
    Dim cap As String
    If Len(mStatus) > 0 Then
        cap = " " & mStatus
    ElseIf Len(gHost) = 0 Then
        cap = " Not connected"
    Else
        If gPort <= 0 Or gPort > 65535 Then gPort = 3389
        cap = " " & gHost & ":" & gPort & "  |  " & gWidth & "x" & gHeight
    End If
    ' The timer sets "painting n/m tiles" on every painted frame; skip the
    ' label update when nothing changed so it does not repaint at 30+ Hz.
    If lblStatus.Caption <> cap Then lblStatus.Caption = cap
End Sub

' S1: in 1:1 mode the image sits inside the viewport; the bars take 12 px on
' the right/bottom edges, so the pointer is mapped against the viewport only.

'================================================
' PaintFrame
'================================================
Private Sub PaintFrame()
    On Error GoTo Failed
    Dim vw      As Long
    Dim vh      As Long
    Dim needV   As Boolean
    Dim needH   As Boolean
    Dim painted As Long
    If mSessionOver Then
        ' A resize must repaint the terminal state too: the overlay used to be
        ' painted once, so growing the window left it clipped at the old size.
        If mReconnectActive Then
            PaintReconnectScreen
        ElseIf mSessionLost Then
            PaintEndedScreen
        Else
            PaintIdleScreen
        End If
        picCanvas.Refresh
        Exit Sub
    End If
    If Not FrameReady() Then Exit Sub
    ' A resized frame starts zeroed; keep the previous image until the new one
    ' is complete (or briefly, if the server never sends every tile).
    If mHoldPaint Then
        If FrameComplete() Or GetTickCount() > mHoldUntil Then
            mHoldPaint = False
        Else
            Exit Sub
        End If
    End If
    If mClearBeforePaint Then
        mClearBeforePaint = False
        picCanvas.cls
        FrameInvalidateAll
    End If
    Viewport vw, vh, needV, needH
    FrameClampPan vw, vh
    painted = FramePaintUpdateTo(picCanvas.hdc, vw, vh, picCanvas.hwnd)
    If painted = 2 Then
        DrawBars vw, vh, needV, needH
        picCanvas.Refresh
    ElseIf painted = 1 Then
        UpdateWindow picCanvas.hwnd
    End If
    Exit Sub
Failed:
    LogFatal "frmClient.PaintFrame", Err.Number, Err.Description
End Sub

' ------------------------------------------------------------------ input

'================================================
' picCanvas_MouseMove
'================================================
Private Sub picCanvas_MouseMove(Button As Integer, shift As Integer, x As Single, y As Single)
    Dim cx As Long
    Dim cy As Long
    ' The idle/ended overlay is paint-only: clicks and moves must not reach the
    ' session or the view.  File > Connect... is the only way in.
    If mSessionOver Then Exit Sub
    cx = CLng(x)
    cy = CLng(y)
    If mBarDrag <> 0 Then
        BarDragTo cx, cy
        Exit Sub
    End If
    If BarHit(cx, cy) <> 0 Then Exit Sub
    SendMouse &H800&, x, y
End Sub

'================================================
' picCanvas_MouseDown
'================================================
Private Sub picCanvas_MouseDown(Button As Integer, shift As Integer, x As Single, y As Single)
    Dim which As Long
    If mSessionOver Then Exit Sub
    picCanvas.SetFocus
    mLastDownX = x
    mLastDownY = y
    which = BarHit(CLng(x), CLng(y))
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
#If DEBUG_BUILD Then
        If which <> 0 Then DvcLog "view: bar down " & which & " at " & CLng(x) & "," & CLng(y)
#End If
    End If
    If which <> 0 Then
        BarDown which, CLng(x), CLng(y)
        Exit Sub
    End If
    Select Case Button
        Case 1: mLastDownButton = 1: SendMouse &H9000&, x, y
        Case 2: mLastDownButton = 2: SendMouse &HA000&, x, y
        Case 4: mLastDownButton = 4: SendMouse &HC000&, x, y
    End Select
End Sub

'================================================
' picCanvas_MouseUp
'================================================
Private Sub picCanvas_MouseUp(Button As Integer, shift As Integer, x As Single, y As Single)
    If mSessionOver Then Exit Sub
    If mBarDrag <> 0 Then
        BarUp
        Exit Sub
    End If
    Select Case Button
        Case 1: SendMouse &H1000&, x, y
        Case 2: SendMouse &H2000&, x, y
        Case 4: SendMouse &H4000&, x, y
    End Select
End Sub

' VB6 reports the second press of a double-click as DblClick instead of a
' second MouseDown, so the remote used to see only down, up, up.  Send the
' missing left-button down here at the last click position; the MouseUp that
' follows DblClick supplies the matching release.

'================================================
' picCanvas_DblClick
'================================================
Private Sub picCanvas_DblClick()
    If mSessionOver Then Exit Sub
    If mBarDrag <> 0 Then Exit Sub
    If mLastDownButton <> 1 Then Exit Sub
    If BarHit(CLng(mLastDownX), CLng(mLastDownY)) <> 0 Then Exit Sub
    If mLastMouseX < 0 Or mLastMouseY < 0 Then Exit Sub
    SendMouseRemote &H9000&, mLastMouseX, mLastMouseY
End Sub

'================================================
' picCanvas_KeyDown
'================================================
Private Sub picCanvas_KeyDown(KeyCode As Integer, shift As Integer)
    If mSessionOver Then Exit Sub
    If FullScreenKey(KeyCode, shift) Then Exit Sub
    SendKey KeyCode, False
End Sub

'================================================
' picCanvas_KeyUp
'================================================
Private Sub picCanvas_KeyUp(KeyCode As Integer, shift As Integer)
    If mSessionOver Then Exit Sub
    If KeyCode = VK_F11 Or KeyCode = VK_CANCEL Then
        mFsKeyDown = False
        Exit Sub
    End If
    SendKey KeyCode, True
End Sub

'================================================
' Form_KeyDown
'================================================
Private Sub Form_KeyDown(KeyCode As Integer, shift As Integer)
    If mSessionOver Then Exit Sub
    If FullScreenKey(KeyCode, shift) Then Exit Sub
    SendKey KeyCode, False
End Sub

'================================================
' Form_KeyUp
'================================================
Private Sub Form_KeyUp(KeyCode As Integer, shift As Integer)
    If mSessionOver Then Exit Sub
    If KeyCode = VK_F11 Or KeyCode = VK_CANCEL Then
        mFsKeyDown = False
        Exit Sub
    End If
    SendKey KeyCode, True
End Sub

' F11 or Ctrl+Alt+Break toggles full screen and is not forwarded.

'================================================
' FullScreenKey
'================================================
Private Function FullScreenKey(ByVal vk As Long, ByVal shift As Integer) As Boolean
    If mFsKeyDown Then
        If vk = VK_F11 Or vk = VK_CANCEL Then FullScreenKey = True
        Exit Function
    End If
    If vk = VK_F11 Or (vk = VK_CANCEL And (shift And 6) = 6) Then
        mFsKeyDown = True
        ToggleFullScreen
        FullScreenKey = True
    End If
End Function

'================================================
' SendMouse
'================================================
Private Sub SendMouse(ByVal flags As Long, ByVal x As Single, ByVal y As Single)
    Dim fx    As Long
    Dim fy    As Long
    Dim dx    As Long
    Dim dy    As Long
    Dim dw    As Long
    Dim dh    As Long
    Dim vw    As Long
    Dim vh    As Long
    Dim needV As Boolean
    Dim needH As Boolean
    If picCanvas.ScaleWidth <= 0 Or picCanvas.ScaleHeight <= 0 Then Exit Sub
    ' Map through the same destination rectangle the frame was drawn into, so
    ' the pointer lands where the user clicked even when letterboxed or panned.
    Viewport vw, vh, needV, needH
    FrameImageRect vw, vh, dx, dy, dw, dh
    If dw <= 0 Or dh <= 0 Then Exit Sub
    fx = CLng((x - dx) * FrameWidth() / dw)
    fy = CLng((y - dy) * FrameHeight() / dh)
    If fx < 0 Then fx = 0
    If fy < 0 Then fy = 0
    If fx >= FrameWidth() Then fx = FrameWidth() - 1
    If fy >= FrameHeight() Then fy = FrameHeight() - 1
    ' Button events always go out; pure moves are coalesced.
    If flags = &H800& Then
        If fx = mLastMouseX And fy = mLastMouseY Then Exit Sub
    End If
    SendMouseRemote flags, fx, fy
End Sub

' Sends one mouse event at remote frame coordinates.  All events update the
' last remote position so DblClick (which carries no coordinates in VB6) can
' reuse the click position.

'================================================
' SendMouseRemote
'================================================
Private Sub SendMouseRemote(ByVal flags As Long, ByVal fx As Long, ByVal fy As Long)
    Dim ok As Boolean
    mLastMouseX = fx
    mLastMouseY = fy
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
#If DEBUG_BUILD Then
        DvcLog "view: mouse flags=0x" & Hex$(flags) & " at " & fx & "," & fy
#End If
    End If
    PointerSetPosition fx, fy
    ok = SessionSendInput(&H8001&, flags, fx, fy)
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
#If DEBUG_BUILD Then
        If Not ok Then DvcLog "view: input send FAILED flags=0x" & Hex$(flags)
#End If
    End If
End Sub

'================================================
' DrainWheel
'================================================
Private Sub DrainWheel()
    Do While gWheelDelta >= 120
        SessionSendInput &H8001&, WheelFlags(120), 0, 0
#If DEBUG_BUILD Then
        If DbgEnv("RDP_GUI_DEBUG") = "1" Then ClipDiag "wheel: up flags=0x" & Hex$(WheelFlags(120))
#End If
        gWheelDelta = gWheelDelta - 120
    Loop
    Do While gWheelDelta <= -120
        SessionSendInput &H8001&, WheelFlags(-120), 0, 0
#If DEBUG_BUILD Then
        If DbgEnv("RDP_GUI_DEBUG") = "1" Then ClipDiag "wheel: down flags=0x" & Hex$(WheelFlags(-120))
#End If
        gWheelDelta = gWheelDelta + 120
    Loop
End Sub

'================================================
' SendKey
'================================================
Private Sub SendKey(ByVal vk As Long, ByVal isUp As Boolean)
    Dim sc    As Long
    Dim flags As Long
    sc = MapVirtualKey(vk, 0)
    If sc = 0 Then Exit Sub
    flags = 0
    If isUp Then flags = flags Or &H8000&
    If IsExtendedKey(vk) Then flags = flags Or &H100&
    SessionSendInput &H4&, flags, sc, 0
End Sub

'================================================
' IsExtendedKey
'================================================
Private Function IsExtendedKey(ByVal vk As Long) As Boolean
    Select Case vk
        Case &H21, &H22, &H23, &H24, &H25, &H26, &H27, &H28, &H2D, &H2E, &H5B, &H5C, &H5D, &H6F, &HA3, &HA5
            IsExtendedKey = True
    End Select
End Function

'================================================
' ResetSessionLiveness
'================================================
Private Sub ResetSessionLiveness()
    mIdleTicks = 0
    mProbeSent = False
    mProbeWarned = False
    mProbeDone = False
    mProbeNextTick = 0
End Sub

'================================================
' mnuFileConnect_Click
'================================================
Private Sub mnuFileConnect_Click()
    Dim target As String
    On Error GoTo Failed
    If mConnectBusy Then
        gConnectCancel = True
        Exit Sub
    End If
    ' Ask before acting: opening the dialog - or cancelling it - must not
    ' touch the live session.  A hidden form is reused, so refresh its fields.
    frmConnect.RefreshFields
    mModalOpen = True
    frmConnect.Show vbModal, Me
    mModalOpen = False
    ResetSessionLiveness
    If Not frmConnect.Accepted Then
        If SessionIsOpen() Then picCanvas.SetFocus
        Exit Sub
    End If
    DisconnectSession
    ' frmConnect.cmdOK already stored host, port, credentials and geometry.
    target = TargetAddress()
    BeginSession target
    Exit Sub
Failed:
    mModalOpen = False
    LogFatal "frmClient.mnuFileConnect_Click", Err.Number, Err.Description
    SetStatus "connect error " & Err.Number
End Sub

' Loads an .rdp file into the settings, then confirms it in the connect dialog:
' the file carries no usable password on another machine, and the dialog is
' where the clipboard options and credentials are checked.  Same rule as
' File > Connect: nothing is torn down until OK.

'================================================
' mnuFileImport_Click
'================================================
Private Sub mnuFileImport_Click()
    Dim path    As String
    Dim errText As String
    On Error GoTo Failed
    If mConnectBusy Then
        gConnectCancel = True
        Exit Sub
    End If
    path = PickRdpOpen(Me.hwnd)
    If Len(path) = 0 Then Exit Sub
    If Not RdpFileLoad(path, errText) Then
        MsgBox errText, vbExclamation, "Import .rdp"
        Exit Sub
    End If
    SetStatus "imported " & path & " (" & TargetAddress() & ")"
    ' Per-session choices from the file (dynamic resolution, full screen and the
    ' saved window position) apply before the next connect.
    mDynResizeWanted = gResizeRemote
    SyncViewMenu
    ApplyImportedWinPos
    ' prompt for credentials:i:0 with a known password skips the dialog; the
    ' file's own settings are already in the globals.
    If gPromptCreds Or Len(gPassword) = 0 Then
        frmConnect.RefreshFields
        mModalOpen = True
        frmConnect.Show vbModal, Me
        mModalOpen = False
        ResetSessionLiveness
        If Not frmConnect.Accepted Then
            If SessionIsOpen() Then picCanvas.SetFocus
            Exit Sub
        End If
    End If
    DisconnectSession
    BeginSession TargetAddress()
    Exit Sub
Failed:
    mModalOpen = False
    LogFatal "frmClient.mnuFileImport_Click", Err.Number, Err.Description
    SetStatus "import error " & Err.Number
End Sub

' Applies the .rdp winposstr, but only before any geometry has been saved: the
' window belongs to the user afterwards and a connection never moves it.

'================================================
' ApplyImportedWinPos
'================================================
Private Sub ApplyImportedWinPos()
    Dim parts() As String
    Dim l       As Long
    Dim t       As Long
    Dim w       As Long
    Dim h       As Long
    Dim sl      As Long
    Dim st      As Long
    Dim sw      As Long
    Dim sh      As Long
    If Len(gRdpWinPos) = 0 Then Exit Sub
    If ReadWindowRect(sl, st, sw, sh) Then Exit Sub
    parts = Split(gRdpWinPos, ",")
    If UBound(parts) < 5 Then Exit Sub
    If CLng(Val(parts(1))) <> 3 Then Exit Sub          ' 3 = normal window
    l = CLng(Val(parts(2)))
    t = CLng(Val(parts(3)))
    w = CLng(Val(parts(4))) - l
    h = CLng(Val(parts(5))) - t
    If w <= 0 Or h <= 0 Then Exit Sub
    If Not RectUsable(l, t, w, h) Then Exit Sub
    Me.Move l * Screen.TwipsPerPixelX, t * Screen.TwipsPerPixelY, w * Screen.TwipsPerPixelX, h * Screen.TwipsPerPixelY
    Layout
End Sub

'================================================
' mnuFileExport_Click
'================================================
Private Sub mnuFileExport_Click()
    Dim path    As String
    Dim errText As String
    On Error GoTo Failed
    If Len(gHost) = 0 Then
        MsgBox "Set or import a host first.", vbExclamation, "Export .rdp"
        Exit Sub
    End If
    path = PickRdpSave(Me.hwnd, gHost & ".rdp")
    If Len(path) = 0 Then Exit Sub
    If RdpFileSave(path, errText) Then
        SetStatus "exported " & path
    Else
        MsgBox "Could not write " & path & ": " & errText, vbExclamation, "Export .rdp"
    End If
    Exit Sub
Failed:
    LogFatal "frmClient.mnuFileExport_Click", Err.Number, Err.Description
    SetStatus "export error " & Err.Number
End Sub

' Used by /gui so the connect dialog can be skipped during a scripted test.

#If DEBUG_BUILD Then
'================================================
' StartSession
'================================================
Public Sub StartSession()
    Dim probeBpp As Long
    If Len(gHost) = 0 Then Exit Sub
    gWidth = 1024
    gHeight = 768
    gBpp = 32
#If DEBUG_BUILD Then
    ' Diagnostic: RDP_BPP selects a depth for the /gui probe (4..32).
    probeBpp = CLng(Val(DbgEnv("RDP_BPP")))
    If probeBpp > 0 Then gBpp = probeBpp
#End If
    BeginSession TargetAddress()
End Sub
#End If

'================================================
' BeginSession
'================================================
Private Sub BeginSession(ByVal target As String)
    Dim report    As String
    Dim cw        As Long
    Dim ch        As Long
    Dim connected As Boolean
    SetStatus "connecting to " & target & "..."
    DoEvents
    gConnectCancel = False
    ' GUI connections may ask the user to trust an untrusted certificate; the
    ' debug CLI probes leave this False so they never block on a message box.
    gAllowCertPrompt = True
    ' An imported .rdp applies for this connection: the dynamic-resolution
    ' choice is per session, and full screen is entered before the canvas size
    ' is read so the server opens at the screen's resolution.
    mDynResizeWanted = gResizeRemote
    If gFullScreen Then EnterFullScreen
    ' With "Resize remote desktop to window" on the canvas is authoritative:
    ' asking for its size up front avoids a second, visible layout right after
    ' the first desktop appears.
    gClientWidth = 0
    gClientHeight = 0
    If mDynResizeWanted Then
        cw = picCanvas.ScaleWidth
        ch = picCanvas.ScaleHeight
        If (cw And 1) <> 0 Then cw = cw - 1
        If (ch And 1) <> 0 Then ch = ch - 1
        If cw >= 200 And ch >= 200 Then
            gClientWidth = cw
            gClientHeight = ch
        End If
    End If
    connected = SessionOpen(target, gUser, gDomain, gPassword, report)
    If Not connected And Len(gAltHost) > 0 Then
        ' The .rdp alternate address is a fallback, tried once.
        SessionClose
        target = gAltHost & ":" & gAltPort
        SetStatus "connecting to alternate " & target & "..."
        DoEvents
        connected = SessionOpen(target, gUser, gDomain, gPassword, report)
    End If
    If connected Then
#If DEBUG_BUILD Then
        If DbgEnv("RDP_PROBE_LIVE") = "1" Then SessionLogReport report
#End If
        OnSessionConnected False
    Else
        SessionClose
#If DEBUG_BUILD Then
        SessionLogReport report
#End If
        SetStatus "connect failed (see probe.log)"
        mSessionOver = True
        mSessionLost = False
        mIdleNote = "Connect failed: " & SessionLastError()
        ShowIdleScreen
    End If
End Sub

'================================================
' OnSessionConnected
'================================================
Private Sub OnSessionConnected(ByVal viaReconnect As Boolean)
    ' A reconnect follows DisconnectSession, which turns clipboard handling off
    ' for the dead session; re-arm it before the new channel handshake runs.
    gEnableClipboard = (gClipText Or gClipBitmap Or gClipFiles)
    mLastFrameVersion = 0
    mAnnouncedComplete = False
    mLastMouseX = -1
    mLastMouseY = -1
    mLastDownButton = 0
    mResizeTicks = 0
    mWantW = 0
    mWantSent = False
    mWantTries = 0
    mWantWait = 0
    mSessionOver = False
    mSessionLost = False
    mReconnectActive = False
    If Not viaReconnect Then mReconnectAttempt = 0
    mReconnectDetail = ""
    mConnectBusy = False
    gConnectCancel = False
    mIdleNote = ""
    mHoldPaint = False
    mResizeRefresh = False
    mClearBeforePaint = False
    mLastFrameW = 0
    mLastFrameH = 0
    mIdleTicks = 0
    mProbeSent = False
    mProbeWarned = False
    mProbeDone = False
    mProbeNextTick = 0
    FrameSetPan 0, 0
    If Not viaReconnect Then ConfigSave
    If viaReconnect Then
        SetStatus "reconnected; waiting for the desktop"
    Else
        SetStatus "connected; waiting for the desktop"
    End If
    If DbgEnv("RDP_GUI_FULLSCREEN") = "1" Then EnterFullScreen
    picCanvas.SetFocus
    PointerSetPosition FrameWidth() \ 2, FrameHeight() \ 2
    WheelHook picCanvas.hwnd
    tmrSession.Enabled = True
End Sub

'================================================
' HandleTransportLoss
'================================================
Private Sub HandleTransportLoss()
    If gAutoReconnect And SessionCanAutoReconnect() Then
        StartAutoReconnect
        Exit Sub
    End If
    LogFatal "frmClient.session_lost", 0, SessionLastError()
    DisconnectSession False
    SetStatus "session ended: " & SessionLastError()
    mSessionOver = True
    mSessionLost = True
    ShowBanner
End Sub

'================================================
' StartAutoReconnect
'================================================
Private Sub StartAutoReconnect()
    Dim tgt      As String
    Dim rejected As Boolean
    tgt = SessionConnectedTarget()
    If Len(tgt) = 0 Then tgt = TargetAddress()
    rejected = SessionReconnectVerifying()
    mReconnectTarget = tgt
    mReconnectDetail = "Connection lost: " & SessionLastError()
    DisconnectSession False, True
    mReconnectActive = True
    mConnectBusy = False
    gConnectCancel = False
    If rejected Then
        ' The reconnect logon was refused because the old connection was still
        ' active.  Keep the attempt count and cookie, back off, then retry.
        If mReconnectDelayMs < AR_MAX_DELAY_MS Then
            mReconnectDelayMs = mReconnectDelayMs * 2
            If mReconnectDelayMs > AR_MAX_DELAY_MS Then mReconnectDelayMs = AR_MAX_DELAY_MS
        End If
    Else
        mReconnectAttempt = 0
        mReconnectDelayMs = AR_FIRST_DELAY_MS
    End If
    mReconnectNextTick = GetTickCount() + mReconnectDelayMs
    mSessionOver = True
    mSessionLost = False
    tmrSession.Enabled = True
    SetStatus "connection lost; reconnecting..."
    ShowReconnectOverlay
#If DEBUG_BUILD Then
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
        GuiLogReport "dvc: reconnect: scheduled after transport loss (" & SessionLastError() & ")"
    End If
#End If
End Sub

'================================================
' ReconnectTick
'================================================
Private Sub ReconnectTick()
    Dim now       As Long
    Dim report    As String
    Dim connected As Boolean
    If Not mReconnectActive Then Exit Sub
    now = GetTickCount()
    If now < mReconnectNextTick Then Exit Sub
    gConnectCancel = False
    mReconnectAttempt = mReconnectAttempt + 1
    If mReconnectAttempt > AR_MAX_ATTEMPTS Then
        FinishAutoReconnect "reconnect attempts exhausted"
        Exit Sub
    End If
    SetStatus "reconnecting (" & mReconnectAttempt & "/" & AR_MAX_ATTEMPTS & ")..."
    gConnectCancel = False
    mConnectBusy = True
    connected = SessionOpen(mReconnectTarget, gUser, gDomain, gPassword, report, True)
    mConnectBusy = False
    If gConnectCancel Then
#If DEBUG_BUILD Then
        If DbgEnv("RDP_GUI_DEBUG") = "1" Then
            GuiLogReport "dvc: reconnect: cancelled by user"
        End If
#End If
        gConnectCancel = False
        DisconnectSession
        SetStatus "disconnected"
        Exit Sub
    End If
    If connected Then
#If DEBUG_BUILD Then
        If DbgEnv("RDP_PROBE_LIVE") = "1" Then SessionLogReport report
        If DbgEnv("RDP_GUI_DEBUG") = "1" Then
            GuiLogReport "dvc: reconnect: attempt " & mReconnectAttempt & " succeeded"
        End If
#End If
        OnSessionConnected True
        Exit Sub
    End If
    SessionClose
    mReconnectDetail = "Connection lost: " & SessionLastError()
    If mReconnectAttempt >= AR_MAX_ATTEMPTS Then
        FinishAutoReconnect mReconnectDetail
        Exit Sub
    End If
    If mReconnectDelayMs < AR_MAX_DELAY_MS Then
        mReconnectDelayMs = mReconnectDelayMs * 2
        If mReconnectDelayMs > AR_MAX_DELAY_MS Then mReconnectDelayMs = AR_MAX_DELAY_MS
    End If
    mReconnectNextTick = GetTickCount() + mReconnectDelayMs
    SetStatus "reconnect failed; retrying in " & Format$(mReconnectDelayMs / 1000#, "0.0") & " s"
    ShowReconnectOverlay
#If DEBUG_BUILD Then
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
        GuiLogReport "dvc: reconnect: attempt " & mReconnectAttempt & " failed (" & _
                     SessionLastError() & "), next in " & mReconnectDelayMs & " ms"
    End If
#End If
End Sub

'================================================
' FinishAutoReconnect
'================================================
Private Sub FinishAutoReconnect(ByVal detail As String)
    mReconnectActive = False
    mReconnectAttempt = 0
    mConnectBusy = False
    gConnectCancel = False
    tmrSession.Enabled = False
    SessionClearReconnect
    mSessionOver = True
    mSessionLost = True
    mReconnectDetail = detail
    SetStatus "reconnect failed: " & detail
    ShowBanner
#If DEBUG_BUILD Then
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
        GuiLogReport "dvc: reconnect: stopped (" & detail & ")"
    End If
#End If
End Sub

'================================================
' tmrSession_Timer
'================================================
Private Sub tmrSession_Timer()
    Dim report  As String
    Dim rc      As Long
    Dim t0      As Long
    Dim pdus    As Long
    Dim cs      As String
    Dim sawData As Boolean
    Dim errNum  As Long
    Dim errDesc As String
    On Error GoTo Failed
    If mConnectBusy Then Exit Sub
    If mReconnectActive Then
        ReconnectTick
        Exit Sub
    End If
    ' Drain whatever is already buffered instead of one PDU per timer tick: a
    ' clipboard image arrives as ~2000 1.6 KB PDUs, which used to take a minute.
    ' The 8 ms budget at a 15 ms tick keeps the same duty cycle as before while
    ' letting painting and input run twice as often.
    t0 = GetTickCount()
    Do
        rc = SessionPump(0, report)
        If rc <= 0 Then Exit Do
        sawData = True
        pdus = pdus + 1
        If pdus >= 512 Then Exit Do
        If GetTickCount() - t0 >= 8 Then Exit Do
    Loop
#If DEBUG_BUILD Then
    If DbgEnv("RDP_GUI_DEBUG") = "1" Then GuiLogReport report
#End If
    If rc < 0 Then
        HandleTransportLoss
        Exit Sub
    End If
    ' Liveness: an idle desktop legitimately sends nothing, so probe once with a
    ' full refresh before blaming the connection.  One missed probe gets a retry
    ' after ten seconds; only a second miss is treated as a stalled link, so a
    ' slow repaint or a modal dialog cannot tear down an otherwise healthy
    ' session after just one idle interval.
    If mModalOpen Then
        ' Do not age a live session while File > Connect/Import is modal.
        ResetSessionLiveness
    ElseIf sawData Then
        ' The drain loop ends with rc = 0 after the last buffered PDU, so the
        ' final rc cannot tell whether this tick received anything.
        mIdleTicks = 0
        mProbeSent = False
        mProbeWarned = False
        mProbeDone = False
        mProbeNextTick = 0
    ElseIf SessionIsOpen() Then
        mIdleTicks = mIdleTicks + 1
        If Not mProbeSent And mIdleTicks >= 1000 Then        ' ~15 s
            mProbeSent = True
            mProbeNextTick = GetTickCount() + AR_PROBE_RETRY_MS
            If Not SessionRequestRefresh() Then
                HandleTransportLoss
                Exit Sub
            End If
        ElseIf mProbeSent And Not mProbeDone And GetTickCount() >= mProbeNextTick Then
            If Not mProbeWarned Then
                mProbeWarned = True
                SetStatus "no response from server - retrying"
                If Not SessionRequestRefresh() Then
                    HandleTransportLoss
                    Exit Sub
                End If
                mProbeNextTick = GetTickCount() + AR_PROBE_RETRY_MS
            Else
                mProbeDone = True
                ' A link can stall while TCP stays open (NAT/relay gone silent).
                ' With auto-reconnect armed, treat the second unanswered refresh
                ' as transport loss instead of only warning and freezing.
                If gAutoReconnect And SessionCanAutoReconnect() Then
                    SessionSetLastError "server stopped responding"
#If DEBUG_BUILD Then
                    If DbgEnv("RDP_GUI_DEBUG") = "1" Then
                        GuiLogReport "dvc: reconnect: idle probe timeout"
                    End If
#End If
                    HandleTransportLoss
                    Exit Sub
                End If
                LogFatal "frmClient.idle", 0, "refresh probe unanswered twice"
                SetStatus "no response from server - File > Reconnect"
                ' The status bar is hidden in full screen; return to windowed mode so
                ' the message is visible.
                If mFullScreen Then ExitFullScreen
            End If
        End If
    End If
    DrainWheel
    ClipboardPump
    SndPump
    report = SndTakeLog()
#If DEBUG_BUILD Then
    If Len(report) > 0 Then ClipDiag "audio: " & replace(report, vbCrLf, " | ")
#End If
    UnlockTick
    ResizeTick
    ' A server-side resize swaps the frame buffer and restarts the tile count,
    ' so completion has to be announced again for the new size.
    If FrameWidth() <> mLastFrameW Or FrameHeight() <> mLastFrameH Then
        ' First frame of a session paints progressively; a later change is a
        ' server resize and is held back until complete.
        mClearBeforePaint = True
        If mLastFrameW <> 0 Then
            mResizeRefresh = True
            mHoldPaint = True
            mHoldUntil = GetTickCount() + 2000
        End If
        mLastFrameW = FrameWidth()
        mLastFrameH = FrameHeight()
        mAnnouncedComplete = False
        mLastFrameVersion = -1
    End If
    If FrameVersion() <> mLastFrameVersion Then
        PaintFrame
        mLastFrameVersion = FrameVersion()
        SetStatus "painting  " & FrameTilesSeen() & "/" & FrameTilesTotal() & " tiles"
    End If
    ' The hold deadline must repaint even when no further bitmap update arrives.
    If mHoldPaint And GetTickCount() > mHoldUntil Then
        mHoldPaint = False
        PaintFrame
    End If
    If FrameComplete() And Not mAnnouncedComplete Then
        mAnnouncedComplete = True
        PaintFrame
        SetStatus "desktop complete  (" & FrameTilesSeen() & "/" & FrameTilesTotal() & " tiles)"
        If DbgEnv("RDP_GUI_DEBUG") = "1" Then
#If DEBUG_BUILD Then
            DvcLog "view: desktop complete " & FrameTilesSeen() & "/" & FrameTilesTotal() & _
                   " frame=" & FrameWidth() & "x" & FrameHeight()
#End If
        End If
    End If
    ' Ask for a full repaint as soon as the resized frame receives any bitmap;
    ' do not wait for every tile to be covered by a single rectangle.
    If mResizeRefresh And FramePixelCount() > 0 Then
        mResizeRefresh = False
        SessionRequestRefresh
    End If
    ' Last, so a clipboard message is not overwritten by the paint status in the
    ' same tick.  It stays until the next status update replaces it.
    If ClipboardMessageSeq() <> mClipSeqSeen Then
        mClipSeqSeen = ClipboardMessageSeq()
        SetStatus "clipboard activity"
#If DEBUG_BUILD Then
        If DbgEnv("RDP_GUI_DEBUG") = "1" Then DvcLog "clip: activity #" & mClipSeqSeen
#End If
    End If
    ' Virtual-file paste activity and one-shot notices (refused/cancelled/ready).
    ' The cancel item is only enabled while a streamed range read is running.
    mnuSessionCancelClip.Enabled = ClipboardPullActive()
    cs = ClipboardTakeNotice()
    If Len(cs) > 0 Then
#If DEBUG_BUILD Then
        ClipDiag "info " & cs
#End If
        SetStatus cs
    End If
    Exit Sub
Failed:
    ' Capture Err before LogFatal/AppendTextW can reset it.
    errNum = Err.Number
    errDesc = Err.Description
    mConnectBusy = False
    gConnectCancel = False
    LogFatal "frmClient.tmrSession_Timer", errNum, errDesc & " | last pdu " & SessionLastPduHead()
    tmrSession.Enabled = False
    SetStatus "session error " & errNum
End Sub

'================================================
' mnuFileDisconnect_Click
'================================================
Private Sub mnuFileDisconnect_Click()
    If mConnectBusy Then
        gConnectCancel = True
        SetStatus "cancelling connection..."
        Exit Sub
    End If
    DisconnectSession
    SetStatus "disconnected"
End Sub

' ------------------------------------------------------------------ session

'================================================
' mnuSessionCad_Click
'================================================
Private Sub mnuSessionCad_Click()
    If Not SessionIsOpen() Then
        SetStatus "not connected"
        Exit Sub
    End If
    If SessionSendSas() Then
        SetStatus "sent Ctrl+Alt+Del"
    Else
        SetStatus "Ctrl+Alt+Del send failed"
    End If
End Sub

' Sends Ctrl+Alt+Del, waits for the secure logon UI, then types the password
' entered in the connect dialog followed by Enter.  RDP_UNLOCK_NO_SAS=1 skips
' the SAS step so the text path can be tested on an unlocked desktop.

'================================================
' mnuSessionCancelClip_Click
'================================================
Private Sub mnuSessionCancelClip_Click()
    ClipboardCancelPull
End Sub

'================================================
' mnuSessionUnlock_Click
'================================================
Private Sub mnuSessionUnlock_Click()
    Dim skipSas As Boolean
    If Not SessionIsOpen() Then
        SetStatus "not connected"
        Exit Sub
    End If
    If Len(gPassword) = 0 Then
        SetStatus "no password to send"
        Exit Sub
    End If
    skipSas = (DbgEnv("RDP_UNLOCK_NO_SAS") = "1")
    If Not skipSas Then
        If Not SessionSendSas() Then
            SetStatus "Ctrl+Alt+Del send failed"
            Exit Sub
        End If
    End If
    mUnlockStep = 1
    mUnlockWait = 80                    ' ~1.2 s at the 15 ms timer interval
    If skipSas Then
        SetStatus "sending password"
    Else
        SetStatus "sent Ctrl+Alt+Del; sending password"
    End If
End Sub

'================================================
' UnlockTick
'================================================
Private Sub UnlockTick()
    If mUnlockStep = 0 Then Exit Sub
    If mUnlockStep <> 1 Then Exit Sub
    If mUnlockWait > 0 Then
        mUnlockWait = mUnlockWait - 1
        Exit Sub
    End If
    mUnlockStep = 0
    If Not SessionSendText(gPassword) Then
        SetStatus "password send failed"
        Exit Sub
    End If
    SessionSendScancode &H1C&, False, False       ' Enter down
    SessionSendScancode &H1C&, True, False        ' Enter up
    SetStatus "unlock sequence sent"
End Sub

' Diagnostic trace of bitmap/pointer traffic (RDP_GUI_DEBUG=1).

#If DEBUG_BUILD Then
'================================================
' GuiLogReport
'================================================
Private Sub GuiLogReport(ByVal report As String)
    Dim lines() As String
    Dim i       As Long
    Dim s       As String
    Dim keep    As String
    On Error Resume Next
    lines = Split(report, vbCrLf)
    For i = 0 To UBound(lines)
        s = Trim$(lines(i))
        If DbgEnv("RDP_GUI_VERBOSE") = "1" Then
            keep = keep & Format$(now, "hh:nn:ss") & "  " & s & vbCrLf
        ElseIf InStr(s, "bitmap") > 0 Or InStr(s, "fastpath:") > 0 Or InStr(s, "pointer") > 0 Or InStr(s, "frame:") > 0 Or InStr(s, "frame resized") > 0 Or InStr(s, "server input") > 0 Or InStr(s, "capabilities=") > 0 Or InStr(s, "disp:") > 0 Or InStr(s, "dvc:") > 0 Or InStr(s, "resize") > 0 Then
            keep = keep & Format$(now, "hh:nn:ss") & "  " & s & vbCrLf
        End If
    Next i
    If Len(keep) = 0 Then Exit Sub
    AppendTextW ExeDirW() & "\gui.log", keep
End Sub
#End If

'================================================
' mnuFileReconnect_Click
'================================================
Private Sub mnuFileReconnect_Click()
    Dim target As String
    If mConnectBusy Then
        gConnectCancel = True
        Exit Sub
    End If
    If Len(gHost) = 0 Then Exit Sub
    DisconnectSession False
    target = TargetAddress()
    BeginSession target
End Sub

' clearScreen = False keeps the last frame on screen: used by Reconnect and by
' the session-lost path, which paints the "session ended" banner right after.
' keepReconnect = True is the internal auto-reconnect cleanup: it preserves
' the cookie, full-screen state and the timer so attempts can continue.

'================================================
' DisconnectSession
'================================================
Private Sub DisconnectSession(Optional ByVal clearScreen As Boolean = True, Optional ByVal keepReconnect As Boolean = False)
    tmrSession.Enabled = False
    mUnlockStep = 0
    mWantW = 0
    mWantSent = False
    If Not keepReconnect Then
        gConnectCancel = False
        mReconnectActive = False
        mReconnectAttempt = 0
        mReconnectDetail = ""
        SessionClearReconnect
    End If
    If mFullScreen And Not keepReconnect Then ExitFullScreen
    WheelUnhook
    ClipboardStop
    mClipSeqSeen = 0
    gEnableClipboard = False
    SessionClose
    FrameShutdown
    mHoldPaint = False
    mResizeRefresh = False
    mSessionOver = True
    mSessionLost = False
    If clearScreen Then
        ' File > Disconnect returns to the idle screen, which advertises the
        ' menu path instead of leaving a blank or the dead desktop behind.
        mIdleNote = ""
        ShowIdleScreen
    End If
End Sub

'================================================
' mnuFileExit_Click
'================================================
Private Sub mnuFileExit_Click()
    If mConnectBusy Then
        gConnectCancel = True
        Exit Sub
    End If
    DisconnectSession
    Unload Me
End Sub

'================================================
' mnuHelpAbout_Click
'================================================
Private Sub mnuHelpAbout_Click()
    MsgBox "RdpClientVB6" & vbCrLf & vbCrLf & "A Minimalist RDP Client Written in Visual Basic 6" & vbCrLf & "By EBArtSoft@ - AI Assistant OpenCode + DeepSeek V4.1", vbInformation, "About"
End Sub
