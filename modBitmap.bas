Attribute VB_Name = "modBitmap"
Option Explicit

' Fast-path update handling and bitmap blitting.
'
' HandleFastpathPdu is deliberately a self-contained entry point: RunSessionProbe
' only calls it after the existing slow-path branch, so the old If/Else chain is
' left untouched.  It walks every TS_FP_UPDATE in one fast-path PDU, reassembles
' fragmented updates, bulk-decompresses RDP 6.1 payloads and parses
' TS_UPDATE_BITMAP.  The rectangles are RLE-decoded and blitted into a 32-bpp
' frame buffer, which can be written out as a BMP for verification.
Private Const FASTPATH_UPDATETYPE_BITMAP As Long = &H1
Private Const FASTPATH_FRAGMENT_SINGLE As Long = &H0
Private Const FASTPATH_FRAGMENT_LAST As Long = &H1
Private Const FASTPATH_FRAGMENT_FIRST As Long = &H2
Private Const FASTPATH_FRAGMENT_NEXT As Long = &H3
Private Const FASTPATH_OUTPUT_COMPRESSION_USED As Long = &H2
Public Const BITMAP_COMPRESSION As Long = &H1
Public Const NO_BITMAP_COMPRESSION_HDR As Long = &H400
' Per-tile coverage: 64 rows x 8 mask bytes (one bit per pixel) for each 64x64
' tile.  A tile completes once the union of all bitmap rectangles covers it.
Private Const TILE_BYTES As Long = 512
Private gFrame()            As Byte
Private gFrameW             As Long
Private gFrameH             As Long
Private gFrameReady         As Boolean
Private gFrameVersion       As Long
Private gFrameContent       As Long
' When True the frame is scaled to fit the canvas with the aspect ratio kept
' (letterboxed); when False it is drawn 1:1 and can be panned.
Private gFitMode            As Boolean
Private gFitModeSet         As Boolean
Private gPanX               As Long
Private gPanY               As Long
' Offscreen composite: frame + pointer at 1:1 frame resolution, blitted once
' per update.  Keeps the canvas from flickering and stops the pointer from
' being scaled separately from the frame.
Private gBackDC             As Long
Private gBackBmp            As Long
Private gBackOldBmp         As Long
Private gBackBits           As Long
Private gBackW              As Long
Private gBackH              As Long
Private gBackContent        As Long
Private gBackPtrValid       As Boolean
Private gBackPtrX0          As Long
Private gBackPtrY0          As Long
Private gBackPtrX1          As Long
Private gBackPtrY1          As Long
' Cached black brush for the letterbox bars (was created/deleted every paint).
Private gBlackBrush         As Long
Private gFragActive         As Boolean
Private gFragCode           As Long
Private gFrag()             As Byte
Private gFragLen            As Long
Private gFragCap            As Long
' RGB565 -> BGRA byte tables.  Built once: the per-pixel shifts/multiplies
' otherwise dominate the 16 bpp fast-path blit.
Private mLut16Built         As Boolean
Private mLut16B(0 To 65535) As Byte
Private mLut16G(0 To 65535) As Byte
Private mLut16R(0 To 65535) As Byte
' RGB555 -> BGRA tables, used when 15-bpp bitmaps arrive.
Private mLut15Built         As Boolean
Private mLut15B(0 To 32767) As Byte
Private mLut15G(0 To 32767) As Byte
Private mLut15R(0 To 32767) As Byte
Private gRectCount          As Long
' Bitmap updates arriving between Deactivate All and the next Demand Active belong to
' the previous desktop size; blitting them into the resized buffer smears the image.
Private gSuspend            As Boolean
Private gSuspendTick        As Long
Private gPixelCount         As Long
Private gTilesSeen          As Long
Private gTilesTotal         As Long
Private gTilesX             As Long
Private gTilesY             As Long
Private gTileSeen()         As Byte
Private gTileCov()          As Byte
' Tier-2 incremental paint: changed frame rectangles since the last sync, plus
' the target state needed to know whether an incremental blit is still valid.
Private Const DIRTY_MAX As Long = 64
Private gDirtyX0(0 To DIRTY_MAX - 1) As Long
Private gDirtyY0(0 To DIRTY_MAX - 1) As Long
Private gDirtyX1(0 To DIRTY_MAX - 1) As Long
Private gDirtyY1(0 To DIRTY_MAX - 1) As Long
Private gDirtyCount         As Long
Private gDirtyFull          As Boolean
Private gPaintHdc           As Long
Private gPaintW             As Long
Private gPaintH             As Long
Private gPaintDx            As Long
Private gPaintDy            As Long
Private gPaintDw            As Long
Private gPaintDh            As Long
Private gPaintFrameW        As Long
Private gPaintFrameH        As Long
Private gPaintVersion       As Long
Private gPaintValid         As Boolean
' ------------------------------------------------------------------ frame

'================================================
' FrameInit
'================================================
Public Sub FrameInit()
    FrameBackRelease
    gFrameW = ClientWidth()
    gFrameH = ClientHeight()
    If gFrameW < 1 Then gFrameW = 1024
    If gFrameH < 1 Then gFrameH = 768
    ReDim gFrame(0 To gFrameW * gFrameH * 4 - 1)
    If Not gFitModeSet Then gFitMode = True
    gPanX = 0
    gPanY = 0
    gSuspend = False
    gFrameReady = False
    gFrameVersion = 0
    gFrameContent = 0
    gRectCount = 0
    gPixelCount = 0
    gTilesX = (gFrameW + 63) \ 64
    gTilesY = (gFrameH + 63) \ 64
    gTilesTotal = gTilesX * gTilesY
    gTilesSeen = 0
    ReDim gTileSeen(0 To gTilesTotal - 1)
    ReDim gTileCov(0 To gTilesTotal * TILE_BYTES - 1)
    gFragActive = False
    gFrag = NewBytes(0)
    gFragLen = 0
    gFragCap = 0
    PointerReset
    BulkReset
    gDirtyCount = 0
    gDirtyFull = True
    gPaintValid = False
    gPaintVersion = -1
End Sub

'================================================
' FrameReady
'================================================
Public Function FrameReady() As Boolean
    FrameReady = gFrameReady
End Function

'================================================
' FrameWidth
'================================================
Public Function FrameWidth() As Long
    FrameWidth = gFrameW
End Function

' True while a display-control resize is waiting for its reactivation.

'================================================
' FrameSuspendBitmaps
'================================================
Public Sub FrameSuspendBitmaps()
    gSuspend = True
    gSuspendTick = GetTickCount()
End Sub

'================================================
' FrameResumeBitmaps
'================================================
Public Sub FrameResumeBitmaps()
    gSuspend = False
End Sub

'================================================
' BitmapsSuspended
'================================================
Public Function BitmapsSuspended() As Boolean
    If gSuspend Then
        ' A reactivation always follows; this only guards against a lost one.
        If GetTickCount() - gSuspendTick > 3000 Then
            gSuspend = False
        Else
            BitmapsSuspended = True
        End If
    End If
End Function

'================================================
' FrameHeight
'================================================
Public Function FrameHeight() As Long
    FrameHeight = gFrameH
End Function

#If DEBUG_BUILD Then
'================================================
' FrameRectCount
'================================================
Public Function FrameRectCount() As Long
    FrameRectCount = gRectCount
End Function
#End If

'================================================
' FramePixelCount
'================================================
Public Function FramePixelCount() As Long
    FramePixelCount = gPixelCount
End Function

'================================================
' FrameTilesSeen
'================================================
Public Function FrameTilesSeen() As Long
    FrameTilesSeen = gTilesSeen
End Function

'================================================
' FrameTilesTotal
'================================================
Public Function FrameTilesTotal() As Long
    FrameTilesTotal = gTilesTotal
End Function

'================================================
' FrameComplete
'================================================
Public Function FrameComplete() As Boolean
    FrameComplete = gFrameReady And (gTilesTotal > 0) And (gTilesSeen >= gTilesTotal)
End Function

'================================================
' FrameVersion
'================================================
Public Function FrameVersion() As Long
    FrameVersion = gFrameVersion
End Function

' Used by pointer updates, which repaint without changing bitmap content.

'================================================
' FrameTouch
'================================================
Public Sub FrameTouch()
    gFrameVersion = gFrameVersion + 1
End Sub

' Draws the frame into any device context, scaling to destW x destH.  The
' frame and the remote pointer are composited into an offscreen DIB at frame
' resolution first, so the canvas receives exactly one complete blit per
' update.  That removes flicker and keeps the pointer aligned with its
' hotspot at any window size.

' Paints one update through the GUI path.  Returns 0 when nothing was painted,
' 1 when the caller should flush hwndInvalidate, 2 after a full repaint.
'
' Full repaint path: redraws the whole target and resets the paint cache.

'================================================
' FramePaintTo
'================================================
Public Function FramePaintTo(ByVal hdc As Long, ByVal destW As Long, ByVal destH As Long) As Boolean
    Dim bi       As BITMAPINFO
    Dim px0      As Long
    Dim py0      As Long
    Dim px1      As Long
    Dim py1      As Long
    Dim haveRect As Boolean
    Dim dx       As Long
    Dim dy       As Long
    Dim dw       As Long
    Dim dh       As Long
    Dim sysPtr   As Boolean
    If Not gFrameReady Then Exit Function
    If destW <= 0 Or destH <= 0 Then Exit Function
    If gFrameW <= 0 Or gFrameH <= 0 Then Exit Function
    FrameImageRect destW, destH, dx, dy, dw, dh
    FillMargins hdc, destW, destH, dx, dy, dw, dh
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = gFrameW
    ' gFrame is stored top-down (row 0 is the top scanline), so use a negative
    ' height to tell StretchDIBits not to flip it again.
    bi.bmiHeader.biHeight = -gFrameH
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = gFrameW * gFrameH * 4
    If NoBackBufferOn() Then
        ' Diagnostic: bypass the offscreen composite.
        SetStretchBltMode hdc, COLORONCOLOR
        If StretchDIBits(hdc, dx, dy, dw, dh, 0, 0, gFrameW, gFrameH, gFrame(0), bi, 0, SRCCOPY) <> 0 Then
            PointerPaint hdc, dw, dh, gFrameW, gFrameH, dx, dy
            FramePaintTo = True
            gPaintValid = False
            ClearDirty
        End If
        Exit Function
    End If
    If Not FrameBackEnsure() Then
        ' No offscreen surface available: draw straight to the target.
        SetStretchBltMode hdc, COLORONCOLOR
        If StretchDIBits(hdc, dx, dy, dw, dh, 0, 0, gFrameW, gFrameH, gFrame(0), bi, 0, SRCCOPY) <> 0 Then
            PointerPaint hdc, dw, dh, gFrameW, gFrameH, dx, dy
            FramePaintTo = True
            gPaintValid = False
            ClearDirty
        End If
        Exit Function
    End If
    On Error GoTo paintFail
    If gBackContent <> gFrameContent Or gDirtyFull Then
        ' Frame content changed: refresh the whole back buffer in one copy.
        CopyMemory ByVal gBackBits, VarPtr(gFrame(0)), gFrameW * gFrameH * 4
        gBackContent = gFrameContent
        gBackPtrValid = False
    ElseIf gBackPtrValid Then
        ' Only the pointer moved: restore the pixels under the old pointer
        ' from the frame instead of copying the whole surface.
        RestoreBackRect gBackPtrX0, gBackPtrY0, gBackPtrX1, gBackPtrY1
        gBackPtrValid = False
    End If
    ' Draw the pointer 1:1 in frame coordinates so it cannot drift from its
    ' hotspot; the whole buffer is scaled once by the final blit.
    haveRect = PointerRect(px0, py0, px1, py1)
    sysPtr = PointerVisible() And Not haveRect
    If PointerVisible() Then
        PointerPaint gBackDC, gFrameW, gFrameH, gFrameW, gFrameH
        If haveRect Then
            gBackPtrX0 = px0
            gBackPtrY0 = py0
            gBackPtrX1 = px1
            gBackPtrY1 = py1
            gBackPtrValid = True
        Else
            ' System cursor: bounds are not tracked, so force a full copy on
            ' the next paint to avoid leaving a ghost behind.
            gBackContent = -1
        End If
    End If
    SetStretchBltMode hdc, COLORONCOLOR
    If dw = gFrameW And dh = gFrameH Then
        ' 1:1 - a plain BitBlt is considerably cheaper than a scaled StretchBlt.
        FramePaintTo = (BitBlt(hdc, dx, dy, dw, dh, gBackDC, 0, 0, SRCCOPY) <> 0)
    Else
        FramePaintTo = (StretchBlt(hdc, dx, dy, dw, dh, gBackDC, 0, 0, gFrameW, gFrameH, SRCCOPY) <> 0)
    End If
    If FramePaintTo Then
        SavePaintState hdc, destW, destH, dx, dy, dw, dh
        ClearDirty
        If sysPtr Then gDirtyFull = True
    Else
        gPaintValid = False
    End If
    Exit Function
paintFail:
    FramePaintTo = False
End Function

'================================================
' FramePaintUpdateTo
'================================================
Public Function FramePaintUpdateTo(ByVal hdc As Long, ByVal destW As Long, ByVal destH As Long, ByVal hwndInvalidate As Long) As Long
    Dim dx       As Long
    Dim dy       As Long
    Dim dw       As Long
    Dim dh       As Long
    Dim visible  As Boolean
    Dim haveRect As Boolean
    Dim px0      As Long
    Dim py0      As Long
    Dim px1      As Long
    Dim py1      As Long
    Dim full     As Boolean
    Dim i        As Long
    Dim x0       As Long
    Dim y0       As Long
    Dim x1       As Long
    Dim y1       As Long
    Dim sxx      As Long
    Dim syy      As Long
    Dim ddw      As Long
    Dim ddh      As Long
    Dim painted  As Boolean
    Dim r        As RECT
    If Not gFrameReady Then Exit Function
    If destW <= 0 Or destH <= 0 Then Exit Function
    If gFrameW <= 0 Or gFrameH <= 0 Then Exit Function
    FrameImageRect destW, destH, dx, dy, dw, dh
    If NoBackBufferOn() Or Not FrameBackEnsure() Then
        If FramePaintTo(hdc, destW, destH) Then FramePaintUpdateTo = 2
        Exit Function
    End If
    visible = PointerVisible()
    haveRect = PointerRect(px0, py0, px1, py1)
    full = (Not gPaintValid) Or gDirtyFull
    If gPaintHdc <> hdc Or gPaintW <> destW Or gPaintH <> destH Or gPaintFrameW <> gFrameW Or gPaintFrameH <> gFrameH Or gPaintDx <> dx Or gPaintDy <> dy Or gPaintDw <> dw Or gPaintDh <> dh Then full = True
    If visible And Not haveRect Then full = True
    If gDirtyCount = 0 And gFrameVersion = gPaintVersion And gBackContent = gFrameContent Then Exit Function
    If full Then
        If FramePaintTo(hdc, destW, destH) Then FramePaintUpdateTo = 2
        Exit Function
    End If
    If gBackPtrValid Then
        AddDirtyRect gBackPtrX0, gBackPtrY0, gBackPtrX1, gBackPtrY1
        gBackPtrValid = False
    End If
    If visible And haveRect Then AddDirtyRect px0, py0, px1, py1
    If gDirtyFull Then
        If FramePaintTo(hdc, destW, destH) Then FramePaintUpdateTo = 2
        Exit Function
    End If
    For i = 0 To gDirtyCount - 1
        CopyBackRect gDirtyX0(i), gDirtyY0(i), gDirtyX1(i), gDirtyY1(i)
    Next i
    gBackContent = gFrameContent
    If visible Then
        PointerPaint gBackDC, gFrameW, gFrameH, gFrameW, gFrameH
        If haveRect Then
            gBackPtrX0 = px0
            gBackPtrY0 = py0
            gBackPtrX1 = px1
            gBackPtrY1 = py1
            gBackPtrValid = True
        End If
    End If
    If gDirtyCount = 0 Then
        gPaintVersion = gFrameVersion
        FramePaintUpdateTo = 0
        Exit Function
    End If
    SetStretchBltMode hdc, COLORONCOLOR
    If dw = gFrameW And dh = gFrameH Then
        For i = 0 To gDirtyCount - 1
            x0 = dx + gDirtyX0(i)
            y0 = dy + gDirtyY0(i)
            x1 = dx + gDirtyX1(i)
            y1 = dy + gDirtyY1(i)
            sxx = gDirtyX0(i)
            syy = gDirtyY0(i)
            If x0 < 0 Then
                sxx = sxx - x0
                x0 = 0
            End If
            If y0 < 0 Then
                syy = syy - y0
                y0 = 0
            End If
            If x1 > destW Then x1 = destW
            If y1 > destH Then y1 = destH
            ddw = x1 - x0
            ddh = y1 - y0
            If ddw > 0 And ddh > 0 Then
                If BitBlt(hdc, x0, y0, ddw, ddh, gBackDC, sxx, syy, SRCCOPY) <> 0 Then
                    painted = True
                    If hwndInvalidate <> 0 Then
                        r.Left = x0
                        r.Top = y0
                        r.Right = x1
                        r.Bottom = y1
                        InvalidateRect hwndInvalidate, r, 0
                    End If
                End If
            End If
        Next i
    Else
        If StretchBlt(hdc, dx, dy, dw, dh, gBackDC, 0, 0, gFrameW, gFrameH, SRCCOPY) <> 0 Then
            SavePaintState hdc, destW, destH, dx, dy, dw, dh
            ClearDirty
            FramePaintUpdateTo = 2
            Exit Function
        End If
    End If
    SavePaintState hdc, destW, destH, dx, dy, dw, dh
    ClearDirty
    If painted Then FramePaintUpdateTo = 1
End Function

'================================================
' ClearDirty
'================================================
Private Sub ClearDirty()
    gDirtyCount = 0
    gDirtyFull = False
End Sub

'================================================
' AddDirtyRect
'================================================
Private Sub AddDirtyRect(ByVal x0 As Long, ByVal y0 As Long, ByVal x1 As Long, ByVal y1 As Long)
    Dim i As Long
    If gDirtyFull Then Exit Sub
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 > gFrameW Then x1 = gFrameW
    If y1 > gFrameH Then y1 = gFrameH
    If x1 <= x0 Or y1 <= y0 Then Exit Sub
    For i = 0 To gDirtyCount - 1
        If x0 >= gDirtyX0(i) And x1 <= gDirtyX1(i) And y0 >= gDirtyY0(i) And y1 <= gDirtyY1(i) Then Exit Sub
    Next i
    If gDirtyCount >= DIRTY_MAX Then
        gDirtyFull = True
        gDirtyCount = 0
        Exit Sub
    End If
    gDirtyX0(gDirtyCount) = x0
    gDirtyY0(gDirtyCount) = y0
    gDirtyX1(gDirtyCount) = x1
    gDirtyY1(gDirtyCount) = y1
    gDirtyCount = gDirtyCount + 1
End Sub

'================================================
' CopyBackRect
'================================================
Private Sub CopyBackRect(ByVal x0 As Long, ByVal y0 As Long, ByVal x1 As Long, ByVal y1 As Long)
    Dim stride   As Long
    Dim rowBytes As Long
    Dim y        As Long
    Dim dstp     As Long
    Dim srcp     As Long
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 > gFrameW Then x1 = gFrameW
    If y1 > gFrameH Then y1 = gFrameH
    If x1 <= x0 Or y1 <= y0 Then Exit Sub
    stride = gFrameW * 4
    rowBytes = (x1 - x0) * 4
    srcp = VarPtr(gFrame(0)) + y0 * stride + x0 * 4
    dstp = gBackBits + y0 * stride + x0 * 4
    For y = y0 To y1 - 1
        CopyMemory dstp, srcp, rowBytes
        srcp = srcp + stride
        dstp = dstp + stride
    Next y
End Sub

'================================================
' SavePaintState
'================================================
Private Sub SavePaintState(ByVal hdc As Long, ByVal destW As Long, ByVal destH As Long, ByVal dx As Long, ByVal dy As Long, ByVal dw As Long, ByVal dh As Long)
    gPaintHdc = hdc
    gPaintW = destW
    gPaintH = destH
    gPaintDx = dx
    gPaintDy = dy
    gPaintDw = dw
    gPaintDh = dh
    gPaintFrameW = gFrameW
    gPaintFrameH = gFrameH
    gPaintVersion = gFrameVersion
    gPaintValid = True
End Sub

' Forces the next paint to repaint the whole target (used after Cls/geometry changes).

'================================================
' FrameInvalidateAll
'================================================
Public Sub FrameInvalidateAll()
    gDirtyCount = 0
    gDirtyFull = True
    gPaintValid = False
    gBackContent = -1
    gBackPtrValid = False
End Sub

' Destination rectangle of the frame inside a destW x destH canvas.  In fit
' mode the aspect ratio is preserved and the image is centred; otherwise the
' frame is drawn 1:1 from the top-left, shifted by the pan offset and clipped.

'================================================
' FrameImageRect
'================================================
Public Sub FrameImageRect(ByVal destW As Long, ByVal destH As Long, ByRef dx As Long, ByRef dy As Long, ByRef dw As Long, ByRef dh As Long)
    Dim zoom As Double
    dx = 0
    dy = 0
    dw = gFrameW
    dh = gFrameH
    If gFrameW <= 0 Or gFrameH <= 0 Then Exit Sub
    If destW <= 0 Or destH <= 0 Then Exit Sub
    If Not gFitMode Then
        ' 1:1 with the scroll offset; FrameClampPan keeps it in range.
        dx = -gPanX
        dy = -gPanY
        Exit Sub
    End If
    zoom = CDbl(destW) / CDbl(gFrameW)
    If CDbl(destH) / CDbl(gFrameH) < zoom Then zoom = CDbl(destH) / CDbl(gFrameH)
    dw = CLng(gFrameW * zoom + 0.5)
    dh = CLng(gFrameH * zoom + 0.5)
    If dw < 1 Then dw = 1
    If dh < 1 Then dh = 1
    dx = (destW - dw) \ 2
    dy = (destH - dh) \ 2
End Sub

' Scroll offset used in 1:1 mode (ignored while fit is on).

'================================================
' FrameSetPan
'================================================
Public Sub FrameSetPan(ByVal x As Long, ByVal y As Long)
    gPanX = x
    gPanY = y
    gPaintValid = False
End Sub

'================================================
' FramePanX
'================================================
Public Function FramePanX() As Long
    FramePanX = gPanX
End Function

'================================================
' FramePanY
'================================================
Public Function FramePanY() As Long
    FramePanY = gPanY
End Function

' Keeps the pan inside [0, frame - viewport].  Fit mode leaves it untouched so
' switching back to 1:1 restores the old position.

'================================================
' FrameClampPan
'================================================
Public Sub FrameClampPan(ByVal viewW As Long, ByVal viewH As Long)
    Dim maxX As Long
    Dim maxY As Long
    If gFitMode Then Exit Sub
    maxX = gFrameW - viewW
    maxY = gFrameH - viewH
    If maxX < 0 Then maxX = 0
    If maxY < 0 Then maxY = 0
    If gPanX < 0 Then gPanX = 0
    If gPanY < 0 Then gPanY = 0
    If gPanX > maxX Then gPanX = maxX
    If gPanY > maxY Then gPanY = maxY
End Sub

'================================================
' FrameSetFit
'================================================
Public Sub FrameSetFit(ByVal enable As Boolean)
    gFitMode = enable
    gFitModeSet = True
    gPaintValid = False
End Sub

'================================================
' FrameFit
'================================================
Public Function FrameFit() As Boolean
    FrameFit = gFitMode
End Function

' Clears the letterbox bars so a shrinking canvas does not keep stale pixels.

'================================================
' FillMargins
'================================================
Private Sub FillMargins(ByVal hdc As Long, ByVal destW As Long, ByVal destH As Long, ByVal dx As Long, ByVal dy As Long, ByVal dw As Long, ByVal dh As Long)
    Dim r   As RECT
    Dim hbr As Long
    If dx <= 0 And dy <= 0 And dw >= destW And dh >= destH Then Exit Sub
    If dx < 0 Or dy < 0 Then Exit Sub
    If gBlackBrush = 0 Then gBlackBrush = CreateSolidBrush(0)
    hbr = gBlackBrush
    If hbr = 0 Then Exit Sub
    If dx > 0 Then
        r.Left = 0
        r.Top = 0
        r.Right = dx
        r.Bottom = destH
        FillRect hdc, r, hbr
        r.Left = dx + dw
        r.Right = destW
        FillRect hdc, r, hbr
    End If
    If dy > 0 Then
        r.Left = 0
        r.Top = 0
        r.Right = destW
        r.Bottom = dy
        FillRect hdc, r, hbr
        r.Top = dy + dh
        r.Bottom = destH
        FillRect hdc, r, hbr
    End If
End Sub

' Switches the frame buffer to a new desktop size after a server-side resize.
' The pointer state is kept: the server owns it and will resend it if the new
' desktop invalidates it.

'================================================
' FrameResize
'================================================
Public Sub FrameResize(ByVal w As Long, ByVal h As Long)
    If w < 1 Or h < 1 Then Exit Sub
    If w = gFrameW And h = gFrameH Then Exit Sub
    FrameBackRelease
    gWidth = w
    gHeight = h
    gFrameW = w
    gFrameH = h
    ReDim gFrame(0 To gFrameW * gFrameH * 4 - 1)
    gFrameReady = False
    gFrameVersion = gFrameVersion + 1
    gFrameContent = 0
    gRectCount = 0
    gPixelCount = 0
    gTilesX = (gFrameW + 63) \ 64
    gTilesY = (gFrameH + 63) \ 64
    gTilesTotal = gTilesX * gTilesY
    gTilesSeen = 0
    ReDim gTileSeen(0 To gTilesTotal - 1)
    ReDim gTileCov(0 To gTilesTotal * TILE_BYTES - 1)
    gFragActive = False
    gFrag = NewBytes(0)
    gFragLen = 0
    gFragCap = 0
    gDirtyCount = 0
    gDirtyFull = True
    gPaintValid = False
    gPaintVersion = -1
End Sub

' Zeroes a frame of the current size and restarts the tile/counter bookkeeping.
' Test/reset helper: same state FrameResize produces when the geometry changes.

#If DEBUG_BUILD Then
'================================================
' FrameClear
'================================================
Public Sub FrameClear()
    Dim i As Long
    If gFrameW <= 0 Or gFrameH <= 0 Then Exit Sub
    For i = 0 To gFrameW * gFrameH * 4 - 1
        gFrame(i) = 0
    Next i
    gFrameReady = False
    gFrameVersion = gFrameVersion + 1
    gFrameContent = 0
    gRectCount = 0
    gPixelCount = 0
    gTilesSeen = 0
    If gTilesTotal > 0 Then
        ReDim gTileSeen(0 To gTilesTotal - 1)
        ReDim gTileCov(0 To gTilesTotal * TILE_BYTES - 1)
    End If
    gDirtyCount = 0
    gDirtyFull = True
    gPaintValid = False
    gPaintVersion = -1
End Sub
#End If

' Hot-path debug switches, read once (paint and per-update paths).

'================================================
' NoBackBufferOn
'================================================
Private Function NoBackBufferOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_NOBACKBUFFER") = "1")
        done = True
    End If
    NoBackBufferOn = v
End Function

'================================================
' SaveFrameOn
'================================================
Private Function SaveFrameOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_SAVE_FRAME") = "1")
        done = True
    End If
    SaveFrameOn = v
End Function

' Creates (or recreates) the offscreen composite surface when the frame size
' changes.  Returns False when GDI could not provide one.

'================================================
' FrameBackEnsure
'================================================
Private Function FrameBackEnsure() As Boolean
    Dim bi  As BITMAPINFO
    Dim hdc As Long
    If gBackDC <> 0 And gBackBmp <> 0 And gBackW = gFrameW And gBackH = gFrameH Then
        FrameBackEnsure = True
        Exit Function
    End If
    FrameBackRelease
    If gFrameW <= 0 Or gFrameH <= 0 Then Exit Function
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = gFrameW
    bi.bmiHeader.biHeight = -gFrameH
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = gFrameW * gFrameH * 4
    hdc = CreateCompatibleDC(0)
    If hdc = 0 Then Exit Function
    gBackBmp = CreateDIBSection(hdc, bi, 0, gBackBits, 0, 0)
    If gBackBmp = 0 Or gBackBits = 0 Then
        DeleteDC hdc
        gBackBmp = 0
        gBackBits = 0
        Exit Function
    End If
    gBackOldBmp = SelectObject(hdc, gBackBmp)
    gBackDC = hdc
    gBackW = gFrameW
    gBackH = gFrameH
    gBackContent = -1
    gBackPtrValid = False
    FrameBackEnsure = True
End Function

'================================================
' FrameBackRelease
'================================================
Private Sub FrameBackRelease()
    If gBackDC <> 0 Then
        If gBackOldBmp <> 0 Then SelectObject gBackDC, gBackOldBmp
        gBackOldBmp = 0
        DeleteDC gBackDC
        gBackDC = 0
    End If
    If gBackBmp <> 0 Then
        DeleteObject gBackBmp
        gBackBmp = 0
    End If
    gBackBits = 0
    gBackW = 0
    gBackH = 0
    gBackContent = -1
    gBackPtrValid = False
End Sub

' Frees the offscreen surface when a session ends.

'================================================
' FrameShutdown
'================================================
Public Sub FrameShutdown()
    FrameBackRelease
    gPaintValid = False
    gDirtyCount = 0
    gDirtyFull = True
End Sub

' Copies a rectangle of frame pixels back into the composite surface, undoing
' the previous pointer draw.

'================================================
' RestoreBackRect
'================================================
Private Sub RestoreBackRect(ByVal x0 As Long, ByVal y0 As Long, ByVal x1 As Long, ByVal y1 As Long)
    Dim bi As BITMAPINFO
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 > gFrameW Then x1 = gFrameW
    If y1 > gFrameH Then y1 = gFrameH
    If x1 <= x0 Or y1 <= y0 Then Exit Sub
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = gFrameW
    bi.bmiHeader.biHeight = -gFrameH
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = gFrameW * gFrameH * 4
    ' GDI still measures ySrc for a top-down DIB from the bottom-left of the
    ' bitmap, so mirror the rectangle: effective top row = gFrameH - ySrc - h.
    ' Passing y0 here would restore a vertically flipped patch (the "bad tile"
    ' left behind when the pointer moves).
    StretchDIBits gBackDC, x0, y0, x1 - x0, y1 - y0, x0, gFrameH - y1, x1 - x0, y1 - y0, gFrame(0), bi, 0, SRCCOPY
End Sub

' Returns one frame pixel as 0x00RRGGBB (0 when out of range).

#If DEBUG_BUILD Then
'================================================
' FramePixel
'================================================
Public Function FramePixel(ByVal x As Long, ByVal y As Long) As Long
    Dim o As Long
    If x < 0 Or y < 0 Or x >= gFrameW Or y >= gFrameH Then Exit Function
    o = (y * gFrameW + x) * 4
    FramePixel = (gFrame(o + 2) And &HFF) * &H10000 + (gFrame(o + 1) And &HFF) * &H100& + (gFrame(o) And &HFF)
End Function
#End If

' Raw BGRA byte of the frame, for the pixel-exact bitmap tests.

#If DEBUG_BUILD Then
'================================================
' FrameByte
'================================================
Public Function FrameByte(ByVal i As Long) As Long
    If i < 0 Or i >= gFrameW * gFrameH * 4 Then Exit Function
    FrameByte = gFrame(i) And &HFF
End Function
#End If

' Test/bench hook: runs full-frame blits of a synthetic pattern and returns the
' elapsed microseconds.  Kept for /bench and before/after comparisons; the
' decode path used by the client is the same BlitRect.

#If DEBUG_BUILD Then
'================================================
' FrameTestBlit
'================================================
Public Function FrameTestBlit(ByVal bpp As Long, ByVal w As Long, ByVal h As Long, ByVal iters As Long) As Long
    Dim src()    As Byte
    Dim bytesPer As Long
    Dim n        As Long
    Dim i        As Long
    Dim t0       As Currency
    Dim t1       As Currency
    Dim freq     As Currency
    Dim report   As String
    If w < 1 Or h < 1 Or iters < 1 Then Exit Function
    bytesPer = (bpp + 7) \ 8
    If bpp = 15 Then bytesPer = 2
    n = w * h * bytesPer
    src = NewBytes(n)
    For i = 0 To n - 1
        src(i) = (i * 7 + 13) And &HFF
    Next i
    FrameResize w, h
    QueryPerformanceFrequency freq
    QueryPerformanceCounter t0
    For i = 1 To iters
        BlitRect src, n, w, h, w, h, bpp, 0, 0, report
    Next i
    QueryPerformanceCounter t1
    If freq > 0 Then
        FrameTestBlit = CLng((CDbl(t1) - CDbl(t0)) * 1000000# / CDbl(freq))
    End If
End Function
' Test/bench hook: one 64x64 update plus one paint through the normal update
' path per iteration, 1:1 into a 1024x768 DIB.  Used by /bench for tier-2
' before/after comparisons of incremental painting.

'================================================
' FrameTestDirtyPaint
'================================================
Public Function FrameTestDirtyPaint(ByVal iters As Long) As Long
    Dim src()   As Byte
    Dim memDC   As Long
    Dim memBmp  As Long
    Dim oldBmp  As Long
    Dim bits    As Long
    Dim bi      As BITMAPINFO
    Dim report  As String
    Dim i       As Long
    Dim t0      As Currency
    Dim t1      As Currency
    Dim freq    As Currency
    If iters < 1 Then Exit Function
    FrameResize 1024, 768
    FrameSetFit True
    src = NewBytes(64 * 64 * 4)
    For i = 0 To UBound(src)
        src(i) = (i * 5 + 7) And &HFF
    Next i
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = 1024
    bi.bmiHeader.biHeight = -768
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = 1024 * 768 * 4
    memDC = CreateCompatibleDC(0)
    If memDC = 0 Then Exit Function
    memBmp = CreateDIBSection(memDC, bi, 0, bits, 0, 0)
    If memBmp = 0 Then
        DeleteDC memDC
        Exit Function
    End If
    oldBmp = SelectObject(memDC, memBmp)
    BlitRect src, 16384, 64, 64, 64, 64, 32, 0, 0, report
    FramePaintTo memDC, 1024, 768
    QueryPerformanceFrequency freq
    QueryPerformanceCounter t0
    For i = 1 To iters
        BlitRect src, 16384, 64, 64, 64, 64, 32, (i * 7) Mod 900, (i * 5) Mod 640, report
        FramePaintUpdateTo memDC, 1024, 768, 0
    Next i
    QueryPerformanceCounter t1
    If freq > 0 Then
        FrameTestDirtyPaint = CLng((CDbl(t1) - CDbl(t0)) * 1000000# / CDbl(freq))
    End If
    SelectObject memDC, oldBmp
    DeleteObject memBmp
    DeleteDC memDC
End Function

' Verifies that incremental painting leaves the target pixel-identical to a full
' repaint after several small blits (including clipped edge rectangles).

'================================================
' FrameTestIncremental
'================================================
Public Function FrameTestIncremental() As Boolean
    Dim full()  As Byte
    Dim src()   As Byte
    Dim snap()  As Byte
    Dim snap2() As Byte
    Dim memDC   As Long
    Dim memBmp  As Long
    Dim oldBmp  As Long
    Dim bits    As Long
    Dim bi      As BITMAPINFO
    Dim report  As String
    Dim n       As Long
    Dim i       As Long
    Dim j       As Long
    Dim ok      As Boolean
    FrameResize 256, 128
    FrameSetFit True
    PointerReset
    n = 256& * 128& * 4&
    full = NewBytes(n)
    For i = 0 To n - 1
        full(i) = (i * 3 + 11) And &HFF
    Next i
    BlitRect full, n, 256, 128, 256, 128, 32, 0, 0, report
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = 256
    bi.bmiHeader.biHeight = -128
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = n
    memDC = CreateCompatibleDC(0)
    If memDC = 0 Then Exit Function
    memBmp = CreateDIBSection(memDC, bi, 0, bits, 0, 0)
    If memBmp = 0 Then
        DeleteDC memDC
        Exit Function
    End If
    oldBmp = SelectObject(memDC, memBmp)
    FramePaintTo memDC, 256, 128
    src = NewBytes(16384)
    snap = NewBytes(n)
    snap2 = NewBytes(n)
    ok = True
    For i = 1 To 8
        For j = 0 To UBound(src)
            src(j) = (i * 29 + j * 3) And &HFF
        Next j
        BlitRect src, 16384, 64, 64, 64, 64, 32, (i * 17) Mod 200, (i * 11) Mod 80, report
        If FramePaintUpdateTo(memDC, 256, 128, 0) <> 1 Then ok = False
        CopyMemory VarPtr(snap(0)), bits, n
        FramePaintTo memDC, 256, 128
        CopyMemory VarPtr(snap2(0)), bits, n
        For j = 0 To n - 1
            If snap(j) <> snap2(j) Then
                ok = False
                Exit For
            End If
        Next j
    Next i
    SelectObject memDC, oldBmp
    DeleteObject memBmp
    DeleteDC memDC
    FrameTestIncremental = ok
End Function
#End If

' 32-bpp BI_RGB BMP, bottom-up (the natural DIB orientation).

'================================================
' SaveFrameBmp
'================================================
Public Function SaveFrameBmp(ByVal path As String) As Boolean
    Dim hdr()   As Byte
    Dim out()   As Byte
    Dim y       As Long
    Dim rowSize As Long
    Dim imgSize As Long
    Dim o       As Long
    If Not gFrameReady Then Exit Function
    rowSize = gFrameW * 4
    imgSize = rowSize * gFrameH
    hdr = NewBytes(54)
    hdr(0) = &H42                       ' 'B'
    hdr(1) = &H4D                       ' 'M'
    PutU32LE hdr, 2, 54 + imgSize
    PutU32LE hdr, 10, 54                ' pixel data offset
    PutU32LE hdr, 14, 40                ' BITMAPINFOHEADER size
    PutU32LE hdr, 18, gFrameW
    PutU32LE hdr, 22, gFrameH
    PutU16LE hdr, 26, 1
    PutU16LE hdr, 28, 32
    PutU32LE hdr, 34, imgSize
    PutU32LE hdr, 38, 2835              ' 72 dpi
    PutU32LE hdr, 42, 2835
    out = NewBytes(54 + imgSize)
    CopyMemory VarPtr(out(0)), VarPtr(hdr(0)), 54
    For y = gFrameH - 1 To 0 Step -1
        CopyMemory VarPtr(out(o + 54)), VarPtr(gFrame(y * rowSize)), rowSize
        o = o + rowSize
    Next y
    SaveFrameBmp = WriteAllBytesW(path, out)
End Function

' ------------------------------------------------------------------ fast path

' Parses one complete fast-path PDU (including its 1/2/3-byte fast-path
' header).  Returns the number of bitmap rectangles blitted.

'================================================
' HandleFastpathPdu
'================================================
Public Sub HandleFastpathPdu(ByRef pdu() As Byte, ByRef report As String)
    Dim n         As Long
    Dim o         As Long
    Dim total     As Long
    Dim uh        As Long
    Dim code      As Long
    Dim frag      As Long
    Dim comp      As Long
    Dim cf        As Long
    Dim sz        As Long
    Dim payload() As Byte
    Dim plain()   As Byte
    Dim plainLen  As Long
    Dim ok        As Boolean
    On Error GoTo fpFail
    n = ArrayLen(pdu)
    If n < 3 Then Exit Sub
    If (pdu(0) And &H3) <> 0 Then Exit Sub       ' not fast-path action
    If gVerbose Then report = report & "  fastpath: pdu " & n & " bytes" & vbCrLf
    If (pdu(0) And &HC0) <> 0 Then
        report = report & "  fastpath: encrypted update, skipped" & vbCrLf
        Exit Sub
    End If
    ' The PER length counts the whole PDU including the header.
    o = 1
    total = PerReadLength(pdu, o)
    If total <= 0 Then Exit Sub
    If total > n Then total = n
    Do While o + 3 <= total
        uh = pdu(o) And &HFF
        o = o + 1
        code = uh And &HF
        frag = (uh \ &H10) And &H3
        comp = (uh \ &H40) And &H3
        cf = 0
        If comp = FASTPATH_OUTPUT_COMPRESSION_USED Then
            If o >= total Then Exit Do
            cf = pdu(o) And &HFF
            o = o + 1
        End If
        If o + 2 > total Then Exit Do
        sz = U16LE(pdu, o)
        o = o + 2
        If sz > total - o Then sz = total - o
        payload = DerBytes(pdu, o, sz)
        o = o + sz
        If sz = 0 Then
            plain = NewBytes(0)
            plainLen = 0
            ok = True
        ElseIf (cf And PACKET_COMPRESSED) <> 0 Then
            ok = Rdp61Decompress(payload, sz, plain, plainLen, cf, report)
        Else
            plain = payload
            plainLen = sz
            ok = True
        End If
        If Not ok Then
            report = report & "  fastpath: update code=" & code & " decompression failed" & vbCrLf
            Exit Do
        End If
        HandleUpdate code, frag, plain, plainLen, report
    Loop
    Exit Sub
fpFail:
    report = report & "  fastpath: update handling failed (" & Err.Number & ": " & _
             Err.Description & ")" & vbCrLf
End Sub

'================================================
' HandleUpdate
'================================================
Private Sub HandleUpdate(ByVal code As Long, ByVal frag As Long, ByRef data() As Byte, ByVal dataLen As Long, ByRef report As String)
    On Error GoTo huFail
    If code <> FASTPATH_UPDATETYPE_BITMAP Then
        If frag = FASTPATH_FRAGMENT_SINGLE Then
            PointerHandleUpdate code, data, dataLen, report
        End If
        Exit Sub
    End If
    Select Case frag
        Case FASTPATH_FRAGMENT_SINGLE
            ParseUpdate code, data, dataLen, report
        Case FASTPATH_FRAGMENT_FIRST
            gFragActive = True
            gFragCode = code
            gFragLen = 0
            FragAppend data, dataLen
        Case FASTPATH_FRAGMENT_NEXT
            If gFragActive Then
                FragAppend data, dataLen
            Else
                report = report & "  fastpath: orphan NEXT fragment" & vbCrLf
            End If
        Case FASTPATH_FRAGMENT_LAST
            If gFragActive Then
                FragAppend data, dataLen
                ParseUpdate gFragCode, gFrag, gFragLen, report
                gFragActive = False
                gFragLen = 0
            Else
                report = report & "  fastpath: orphan LAST fragment" & vbCrLf
            End If
    End Select
    Exit Sub
huFail:
    ' Kept so an unexpected failure inside a fragment merge is reported rather
    ' than tearing down the whole pump.
    report = report & "  fastpath: update error " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

' Appends one fast-path fragment to the reassembly buffer.  The buffer grows
' geometrically and keeps its capacity across updates, so fragmented 64 KB
' bitmap updates are not re-copied in full for every fragment.

'================================================
' FragAppend
'================================================
Private Sub FragAppend(ByRef data() As Byte, ByVal dataLen As Long)
    Dim need    As Long
    Dim newCap  As Long
    Dim grown() As Byte
    If dataLen <= 0 Then Exit Sub
    need = gFragLen + dataLen
    If gFragCap < need Then
        newCap = gFragCap * 2
        If newCap < need Then newCap = need
        If newCap < 4096 Then newCap = 4096
        ReDim grown(0 To newCap - 1)
        If gFragLen > 0 Then CopyMemory VarPtr(grown(0)), VarPtr(gFrag(0)), gFragLen
        gFrag = grown
        gFragCap = newCap
    End If
    CopyMemory VarPtr(gFrag(gFragLen)), VarPtr(data(0)), dataLen
    gFragLen = need
End Sub

'================================================
' ParseUpdate
'================================================
Private Sub ParseUpdate(ByVal code As Long, ByRef data() As Byte, ByVal dataLen As Long, ByRef report As String)
    If code <> FASTPATH_UPDATETYPE_BITMAP Then Exit Sub
    ParseBitmapUpdate data, dataLen, report
End Sub

' ------------------------------------------------------------------ bitmap

'================================================
' ParseBitmapUpdate
'================================================
Private Sub ParseBitmapUpdate(ByRef d() As Byte, ByVal n As Long, ByRef report As String)
    If BitmapsSuspended() Then Exit Sub
    Dim o           As Long
    Dim updateType  As Long
    Dim count       As Long
    Dim i           As Long
    Dim left        As Long
    Dim top         As Long
    Dim right       As Long
    Dim bottom      As Long
    Dim w           As Long
    Dim h           As Long
    Dim bpp         As Long
    Dim flags       As Long
    Dim blen        As Long
    Dim cbMain      As Long
    Dim bmp()       As Byte
    Dim rgb()       As Byte
    Dim rgbLen      As Long
    Dim ok          As Boolean
    Dim stage       As Long
    Dim drawW       As Long
    Dim drawH       As Long
    Dim validExtent As Boolean
    On Error GoTo parseFail
    stage = 1
    If n < 4 Then
        report = report & "  bitmap: short update (" & n & ")" & vbCrLf
        Exit Sub
    End If
    ' TS_UPDATE_BITMAP_DATA: updateType(2) + numberRectangles(2) + rectangles.
    ' The fast-path variant carries the same updateType field as the slow path.
    updateType = U16LE(d, 0)
    count = U16LE(d, 2)
    o = 4
    stage = 2
    If gVerbose Then report = report & "  bitmap update: type=" & updateType & " " & count & _
             " rectangle(s), " & n & " bytes" & vbCrLf
    For i = 1 To count
        If o + 18 > n Then
            report = report & "  bitmap: truncated rectangle header" & vbCrLf
            Exit For
        End If
        left = U16LE(d, o)
        top = U16LE(d, o + 2)
        right = U16LE(d, o + 4)
        bottom = U16LE(d, o + 6)
        w = U16LE(d, o + 8)
        h = U16LE(d, o + 10)
        bpp = U16LE(d, o + 12)
        flags = U16LE(d, o + 14)
        blen = U16LE(d, o + 16)
        o = o + 18
        stage = 3
        If (flags And BITMAP_COMPRESSION) <> 0 Then
            If (flags And NO_BITMAP_COMPRESSION_HDR) = 0 Then
                If o + 8 > n Then
                    report = report & "  bitmap: truncated compression header" & vbCrLf
                    Exit For
                End If
                cbMain = U16LE(d, o + 2)
                o = o + 8
                blen = cbMain
            End If
        End If
        If blen > n - o Then blen = n - o
        If blen < 0 Then blen = 0
        bmp = DerBytes(d, o, blen)
        o = o + blen
        If gVerbose Then report = report & "    rect " & i & ": " & left & "," & top & "-" & right & "," & bottom & _
                 " " & w & "x" & h & " " & bpp & "bpp flags=0x" & Hex$(flags) & _
                 " data=" & blen & vbCrLf
        If w < 1 Or h < 1 Then
            report = report & "    bitmap: empty rectangle" & vbCrLf
            Exit For
        End If
        ' The bitmap may be padded wider/taller than the destination rectangle
        ' (the stride may be padded to a multiple of 4).  Only the rectangle is
        ' painted; width/height stay the source stride.
        drawW = right - left + 1
        drawH = bottom - top + 1
        validExtent = (drawW >= 1 And drawH >= 1 And w >= drawW And h >= drawH)
        If Not validExtent Then
            report = report & "    bitmap: bad rectangle extent " & left & "," & top & "-" & _
                     right & "," & bottom & " bitmap " & w & "x" & h & vbCrLf
        Else
            If (flags And BITMAP_COMPRESSION) <> 0 Then
                If bpp = 32 Then
                    ok = PlanarDecompress(bmp, blen, w, h, rgb, rgbLen, report)
                Else
                    ok = RleDecompress(bmp, blen, w, h, bpp, rgb, rgbLen, report)
                End If
            Else
                rgb = bmp
                rgbLen = blen
                ok = (blen >= w * h * ((bpp + 7) \ 8))
            End If
            If ok Then
                BlitRect rgb, rgbLen, w, h, drawW, drawH, bpp, left, top, report
            Else
                report = report & "    bitmap: decode failed (" & w & "x" & h & " " & bpp & _
                         "bpp flags=0x" & Hex$(flags) & ")" & vbCrLf
            End If
        End If
    Next i
    If gFrameReady Then
        If SaveFrameOn() Then
            If SaveFrameBmp(ExeDirW() & "\frame.bmp") Then
                report = report & "    frame saved: " & ExeDirW() & "\frame.bmp" & vbCrLf
            End If
        End If
    End If
    Exit Sub
parseFail:
    report = report & "    bitmap: parse error " & Err.Number & " stage " & stage & _
             " rect " & i & " o=" & o & " w=" & w & " h=" & h & " bpp=" & bpp & _
             " flags=0x" & Hex$(flags) & " blen=" & blen & vbCrLf
End Sub

' Interleaved RLE bitmap decompression (MS-RDPBCGR 3.1.9 / RLE_BITMAP_STREAM).
' Decoded rows stay in the wire order (bottom-up); BlitRect flips them.

'================================================
' RleDecompress
'================================================
Private Function RleDecompress(ByRef src() As Byte, ByVal srcLen As Long, ByVal width As Long, ByVal height As Long, ByVal bpp As Long, ByRef dst() As Byte, ByRef dstLen As Long, ByRef report As String) As Boolean
    Dim bytesPer As Long
    Dim rowDelta As Long
    Dim total    As Long
    Dim sp       As Long
    Dim dp       As Long
    Dim code     As Long
    Dim runLen   As Long
    Dim adv      As Long
    Dim fgPel    As Long
    Dim pixelA   As Long
    Dim pixelB   As Long
    Dim temp     As Long
    Dim fInsert  As Boolean
    Dim fFirst   As Boolean
    Dim bitmask  As Long
    Dim k        As Long
    Dim v        As Long
    bytesPer = (bpp + 7) \ 8
    If bytesPer < 1 Or bytesPer > 4 Then Exit Function
    If bpp = 15 Then bytesPer = 2
    rowDelta = width * bytesPer
    total = rowDelta * height
    If total <= 0 Then Exit Function
    On Error GoTo rleFail
    fgPel = WhitePixel(bytesPer, bpp)
    dst = NewBytes(total)
    dstLen = total
    sp = 0
    dp = 0
    fInsert = False
    fFirst = True
    Do While sp < srcLen
        If fFirst Then
            If dp >= rowDelta Then
                fFirst = False
                fInsert = False
            End If
        End If
        code = RleCode(src(sp) And &HFF)
        If code = &H0 Or code = &HF0 Then
            ' Background run.
            runLen = RleRun(code, src, sp, srcLen, adv)
            If adv = 0 Then Exit Function
            sp = sp + adv
            If fFirst Then
                If fInsert Then
                    PixWrite dst, dp, fgPel, bytesPer
                    dp = dp + bytesPer
                    runLen = runLen - 1
                End If
                For k = 1 To runLen
                    PixWrite dst, dp, 0, bytesPer
                    dp = dp + bytesPer
                Next k
            Else
                If fInsert Then
                    temp = PixRead(dst, dp - rowDelta, bytesPer)
                    PixWrite dst, dp, temp Xor fgPel, bytesPer
                    dp = dp + bytesPer
                    runLen = runLen - 1
                End If
                For k = 1 To runLen
                    temp = PixRead(dst, dp - rowDelta, bytesPer)
                    PixWrite dst, dp, temp, bytesPer
                    dp = dp + bytesPer
                Next k
            End If
            fInsert = True
        Else
            fInsert = False
            Select Case code
                Case &H1, &HF1, &HC, &HF6
                    ' Foreground run.
                    runLen = RleRun(code, src, sp, srcLen, adv)
                    If adv = 0 Then Exit Function
                    sp = sp + adv
                    If code = &HC Or code = &HF6 Then
                        If sp + bytesPer > srcLen Then Exit Function
                        fgPel = PixRead(src, sp, bytesPer)
                        sp = sp + bytesPer
                    End If
                    For k = 1 To runLen
                        If fFirst Then
                            v = fgPel
                        Else
                            v = PixRead(dst, dp - rowDelta, bytesPer) Xor fgPel
                        End If
                        PixWrite dst, dp, v, bytesPer
                        dp = dp + bytesPer
                    Next k
                Case &HE, &HF8
                    ' Dithered run: two alternating pixels.
                    runLen = RleRun(code, src, sp, srcLen, adv)
                    If adv = 0 Then Exit Function
                    sp = sp + adv
                    If sp + bytesPer * 2 > srcLen Then Exit Function
                    pixelA = PixRead(src, sp, bytesPer)
                    sp = sp + bytesPer
                    pixelB = PixRead(src, sp, bytesPer)
                    sp = sp + bytesPer
                    For k = 1 To runLen
                        PixWrite dst, dp, pixelA, bytesPer
                        dp = dp + bytesPer
                        PixWrite dst, dp, pixelB, bytesPer
                        dp = dp + bytesPer
                    Next k
                Case &H3, &HF3
                    ' Color run.
                    runLen = RleRun(code, src, sp, srcLen, adv)
                    If adv = 0 Then Exit Function
                    sp = sp + adv
                    If sp + bytesPer > srcLen Then Exit Function
                    pixelA = PixRead(src, sp, bytesPer)
                    sp = sp + bytesPer
                    For k = 1 To runLen
                        PixWrite dst, dp, pixelA, bytesPer
                        dp = dp + bytesPer
                    Next k
                Case &H2, &HF2, &HD, &HF7
                    ' Foreground/background image, 8 pixels per mask byte.
                    runLen = RleRun(code, src, sp, srcLen, adv)
                    If adv = 0 Then Exit Function
                    sp = sp + adv
                    If code = &HD Or code = &HF7 Then
                        If sp + bytesPer > srcLen Then Exit Function
                        fgPel = PixRead(src, sp, bytesPer)
                        sp = sp + bytesPer
                    End If
                    Do While runLen > 8
                        If sp >= srcLen Then Exit Function
                        bitmask = src(sp) And &HFF
                        sp = sp + 1
                        FgbgBlock dst, dp, rowDelta, bitmask, fgPel, 8, bytesPer, fFirst
                        runLen = runLen - 8
                    Loop
                    If runLen > 0 Then
                        If sp >= srcLen Then Exit Function
                        bitmask = src(sp) And &HFF
                        sp = sp + 1
                        FgbgBlock dst, dp, rowDelta, bitmask, fgPel, runLen, bytesPer, fFirst
                    End If
                Case &H4, &HF4
                    ' Color image: raw pixels.
                    runLen = RleRun(code, src, sp, srcLen, adv)
                    If adv = 0 Then Exit Function
                    sp = sp + adv
                    If sp + runLen * bytesPer > srcLen Then Exit Function
                    If dp + runLen * bytesPer > total Then Exit Function
                    CopyMemory VarPtr(dst(dp)), VarPtr(src(sp)), runLen * bytesPer
                    dp = dp + runLen * bytesPer
                    sp = sp + runLen * bytesPer
                Case &HF9, &HFA
                    sp = sp + 1
                    If sp > srcLen Then Exit Function
                    If code = &HF9 Then bitmask = &H3 Else bitmask = &H5
                    FgbgBlock dst, dp, rowDelta, bitmask, fgPel, 8, bytesPer, fFirst
                Case &HFD
                    sp = sp + 1
                    PixWrite dst, dp, WhitePixel(bytesPer, bpp), bytesPer
                    dp = dp + bytesPer
                Case &HFE
                    sp = sp + 1
                    PixWrite dst, dp, 0, bytesPer
                    dp = dp + bytesPer
                Case Else
                    report = report & "    bitmap: unknown RLE code 0x" & Hex$(code) & _
                             " hdr=0x" & Hex$(src(sp) And &HFF) & " sp=" & sp & _
                             " dp=" & dp & vbCrLf
                    Exit Function
            End Select
        End If
    Loop
    RleDecompress = True
    Exit Function
rleFail:
    report = report & "    bitmap: RLE error " & Err.Number & " code=" & code & _
             " sp=" & sp & " dp=" & dp & " bpp=" & bpp & vbCrLf
End Function

'================================================
' FgbgBlock
'================================================
Private Sub FgbgBlock(ByRef dst() As Byte, ByRef dp As Long, ByVal rowDelta As Long, ByVal bitmask As Long, ByVal fgPel As Long, ByVal count As Long, ByVal bytesPer As Long, ByVal fFirst As Boolean)
    Dim k     As Long
    Dim mask  As Long
    Dim above As Long
    mask = 1
    For k = 1 To count
        If fFirst Then
            If (bitmask And mask) <> 0 Then
                PixWrite dst, dp, fgPel, bytesPer
            Else
                PixWrite dst, dp, 0, bytesPer
            End If
        Else
            above = PixRead(dst, dp - rowDelta, bytesPer)
            If (bitmask And mask) <> 0 Then
                PixWrite dst, dp, above Xor fgPel, bytesPer
            Else
                PixWrite dst, dp, above, bytesPer
            End If
        End If
        dp = dp + bytesPer
        mask = mask * 2
    Next k
End Sub

'================================================
' RleCode
'================================================
Private Function RleCode(ByVal hdr As Long) As Long
    If (hdr And &HC0) <> &HC0 Then
        RleCode = hdr \ &H20
    ElseIf (hdr And &HF0) = &HF0 Then
        RleCode = hdr
    Else
        RleCode = hdr \ &H10
    End If
End Function

' Returns the run length and the number of source bytes the header occupies.

'================================================
' RleRun
'================================================
Private Function RleRun(ByVal code As Long, ByRef src() As Byte, ByVal sp As Long, ByVal n As Long, ByRef adv As Long) As Long
    Dim hdr As Long
    Dim v   As Long
    adv = 0
    If sp >= n Then Exit Function
    hdr = src(sp) And &HFF
    Select Case code
        Case &H0, &H1, &H3, &H4
            v = hdr And &H1F
            If v = 0 Then
                If sp + 1 >= n Then Exit Function
                v = (src(sp + 1) And &HFF) + 32
                adv = 2
            Else
                adv = 1
            End If
        Case &HC, &HE
            v = hdr And &HF
            If v = 0 Then
                If sp + 1 >= n Then Exit Function
                v = (src(sp + 1) And &HFF) + 16
                adv = 2
            Else
                adv = 1
            End If
        Case &H2, &HD
            If code = &H2 Then
                v = hdr And &H1F
            Else
                v = hdr And &HF
            End If
            If v = 0 Then
                If sp + 1 >= n Then Exit Function
                v = (src(sp + 1) And &HFF) + 1
                adv = 2
            Else
                v = v * 8
                adv = 1
            End If
        Case Else
            ' MEGA and the eight-bit run forms.
            If sp + 2 >= n Then Exit Function
            v = (src(sp + 1) And &HFF) + (src(sp + 2) And &HFF) * 256
            adv = 3
    End Select
    RleRun = v
End Function

' ------------------------------------------------------------------ pixels

'================================================
' PixRead
'================================================
Private Function PixRead(ByRef d() As Byte, ByVal pos As Long, ByVal bytesPer As Long) As Long
    Select Case bytesPer
        Case 1
            PixRead = d(pos) And &HFF
        Case 2
            PixRead = (d(pos) And &HFF) + (d(pos + 1) And &HFF) * &H100&
        Case 3
            PixRead = (d(pos) And &HFF) + (d(pos + 1) And &HFF) * &H100& + (d(pos + 2) And &HFF) * &H10000
        Case Else
            PixRead = U32LE(d, pos)
    End Select
End Function

'================================================
' PixWrite
'================================================
Private Sub PixWrite(ByRef d() As Byte, ByVal pos As Long, ByVal v As Long, ByVal bytesPer As Long)
    If bytesPer = 4 Then
        PutU32LE d, pos, v
        Exit Sub
    End If
    d(pos) = v And &HFF
    If bytesPer >= 2 Then d(pos + 1) = (v \ &H100&) And &HFF
    If bytesPer >= 3 Then d(pos + 2) = (v \ &H10000) And &HFF
End Sub

'================================================
' WhitePixel
'================================================
Private Function WhitePixel(ByVal bytesPer As Long, ByVal bpp As Long) As Long
    Select Case bytesPer
        Case 1: WhitePixel = &HFF
        Case 2
            If bpp = 15 Then
                WhitePixel = &H7FFF
            Else
                WhitePixel = &HFFFF&
            End If
        Case Else: WhitePixel = &HFFFFFF
    End Select
End Function

' Builds the 16 bpp conversion tables once per process.  The formulas are the
' ones the per-pixel path used, so the output is byte-identical.

'================================================
' BuildLut16
'================================================
Private Sub BuildLut16()
    Dim p As Long
    Dim r As Long
    Dim g As Long
    Dim b As Long
    If mLut16Built Then Exit Sub
    For p = 0 To 65535
        r = (p \ &H800&) And &H1F
        g = (p \ &H20&) And &H3F
        b = p And &H1F
        mLut16B(p) = (b * &H8&) Or (b \ &H4&)
        mLut16G(p) = (g * &H4&) Or (g \ &H10&)
        mLut16R(p) = (r * &H8&) Or (r \ &H4&)
    Next p
    mLut16Built = True
End Sub

' RGB555 (15-bpp: xrrrrrgggggbbbbb) to BGRA tables.

'================================================
' BuildLut15
'================================================
Private Sub BuildLut15()
    Dim p As Long
    Dim r As Long
    Dim g As Long
    Dim b As Long
    If mLut15Built Then Exit Sub
    For p = 0 To 32767
        r = (p \ &H400&) And &H1F
        g = (p \ &H20&) And &H1F
        b = p And &H1F
        mLut15B(p) = (b * &H8&) Or (b \ &H4&)
        mLut15G(p) = (g * &H8&) Or (g \ &H4&)
        mLut15R(p) = (r * &H8&) Or (r \ &H4&)
    Next p
    mLut15Built = True
End Sub

' Blits one decoded (bottom-up) rectangle into the 32-bpp frame.  Output
' pixels are BGRX, which is the byte order of a 32-bpp BI_RGB DIB.
' Draws the drawW x drawH destination rectangle at (left, top) from a
' w x h source bitmap.  w/h are the source stride and may be larger than the
' destination extent when the server pads a bitmap (for example, width
' padded to a multiple of 4 for interleaved RLE); only the destination extent
' is painted and counted as covered.

'================================================
' BlitRect
'================================================
Private Sub BlitRect(ByRef src() As Byte, ByVal srcLen As Long, ByVal w As Long, ByVal h As Long, ByVal drawW As Long, ByVal drawH As Long, ByVal bpp As Long, ByVal left As Long, ByVal top As Long, ByRef report As String)
    Dim bytesPer As Long
    Dim srcRow   As Long
    Dim x0       As Long
    Dim x1       As Long
    Dim y0       As Long
    Dim y1       As Long
    Dim x        As Long
    Dim y        As Long
    Dim s        As Long
    Dim d        As Long
    Dim p        As Long
    Dim drawn    As Long
    If w < 1 Or h < 1 Or drawW < 1 Or drawH < 1 Then Exit Sub
    If drawW > w Or drawH > h Then Exit Sub
    bytesPer = (bpp + 7) \ 8
    If bpp = 15 Then bytesPer = 2
    If bytesPer < 1 Or bytesPer > 4 Then
        report = report & "    bitmap: unsupported bpp " & bpp & vbCrLf
        Exit Sub
    End If
    On Error GoTo blitFail
    x0 = left
    If x0 < 0 Then x0 = 0
    x1 = left + drawW
    If x1 > gFrameW Then x1 = gFrameW
    y0 = top
    If y0 < 0 Then y0 = 0
    y1 = top + drawH
    If y1 > gFrameH Then y1 = gFrameH
    If x0 >= x1 Or y0 >= y1 Then Exit Sub
    If bytesPer = 2 Then
        If bpp = 15 Then BuildLut15 Else BuildLut16
    End If
    For y = y0 To y1 - 1
        ' Wire row 0 is the bottom row of the rectangle.
        srcRow = (drawH - 1) - (y - top)
        If srcRow >= 0 And srcRow < h Then
            ' Source offset of the first visible pixel of this row; the inner
            ' loop only adds bytesPer, no multiplies.
            s = (srcRow * w + (x0 - left)) * bytesPer
            d = (y * gFrameW + x0) * 4
            If bytesPer = 4 Then
                ' 32 bpp needs no conversion: one copy per row instead of four
                ' bounds-checked byte writes per pixel.  CopyMemory cannot fault
                ' on a short source, so the row is validated first.
                If s < 0 Or s + (x1 - x0) * 4 > srcLen Then
                    report = report & "    bitmap: short source row" & vbCrLf
                    Exit Sub
                End If
                CopyMemory ByVal VarPtr(gFrame(d)), ByVal VarPtr(src(s)), (x1 - x0) * 4
            Else
                For x = x0 To x1 - 1
                    Select Case bytesPer
                        Case 2
                            ' RGB565/RGB555 -> BGRA through byte tables; the
                            ' shifts/multiplies per pixel dominated this loop.
                            p = src(s) + src(s + 1) * &H100&
                            If bpp = 15 Then
                                p = p And &H7FFF&
                                gFrame(d) = mLut15B(p)
                                gFrame(d + 1) = mLut15G(p)
                                gFrame(d + 2) = mLut15R(p)
                            Else
                                gFrame(d) = mLut16B(p)
                                gFrame(d + 1) = mLut16G(p)
                                gFrame(d + 2) = mLut16R(p)
                            End If
                            gFrame(d + 3) = 255
                        Case 3
                            gFrame(d) = src(s)
                            gFrame(d + 1) = src(s + 1)
                            gFrame(d + 2) = src(s + 2)
                            gFrame(d + 3) = 255
                        Case Else
                            gFrame(d) = src(s)
                            gFrame(d + 1) = src(s)
                            gFrame(d + 2) = src(s)
                            gFrame(d + 3) = 255
                    End Select
                    s = s + bytesPer
                    d = d + 4
                Next x
            End If
            drawn = drawn + (x1 - x0)
        End If
    Next y
    AddDirtyRect x0, y0, x1, y1
    gFrameReady = True
    gFrameVersion = gFrameVersion + 1
    gFrameContent = gFrameContent + 1
    gRectCount = gRectCount + 1
    gPixelCount = gPixelCount + drawn
    MarkTiles left, top, drawW, drawH
    Exit Sub
blitFail:
    report = report & "    bitmap: blit error " & Err.Number & " at " & x & "," & y & _
             " d=" & d & " s=" & s & vbCrLf
End Sub

' Marks per-pixel coverage of 64x64 tiles.  A tile is counted once the union of
' all rectangles drawn since the frame was reset covers it, so a desktop
' assembled from partial or stitched updates completes too.  Edge tiles only
' need their in-frame pixels covered.

'================================================
' MarkTiles
'================================================
Private Sub MarkTiles(ByVal left As Long, ByVal top As Long, ByVal w As Long, ByVal h As Long)
    Dim x0    As Long
    Dim x1    As Long
    Dim y0    As Long
    Dim y1    As Long
    Dim tx    As Long
    Dim ty    As Long
    Dim idx   As Long
    Dim base  As Long
    Dim tw    As Long
    Dim th    As Long
    Dim tileL As Long
    Dim tileT As Long
    Dim cx0   As Long
    Dim cx1   As Long
    Dim cy0   As Long
    Dim cy1   As Long
    Dim ry    As Long
    If gTilesTotal <= 0 Then Exit Sub
    If ArrayLen(gTileCov) < gTilesTotal * TILE_BYTES Then Exit Sub
    x0 = left
    x1 = left + w - 1
    y0 = top
    y1 = top + h - 1
    If x1 < 0 Or y1 < 0 Or x0 >= gFrameW Or y0 >= gFrameH Then Exit Sub
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 >= gFrameW Then x1 = gFrameW - 1
    If y1 >= gFrameH Then y1 = gFrameH - 1
    For ty = y0 \ 64 To y1 \ 64
        tileT = ty * 64
        th = gFrameH - tileT
        If th > 64 Then th = 64
        cy0 = y0 - tileT
        If cy0 < 0 Then cy0 = 0
        cy1 = y1 - tileT
        If cy1 >= th Then cy1 = th - 1
        For tx = x0 \ 64 To x1 \ 64
            idx = ty * gTilesX + tx
            If idx >= 0 And idx < gTilesTotal Then
                If gTileSeen(idx) = 0 Then
                    tileL = tx * 64
                    tw = gFrameW - tileL
                    If tw > 64 Then tw = 64
                    cx0 = x0 - tileL
                    If cx0 < 0 Then cx0 = 0
                    cx1 = x1 - tileL
                    If cx1 >= tw Then cx1 = tw - 1
                    base = idx * TILE_BYTES
                    For ry = cy0 To cy1
                        MarkTileRow gTileCov, base + ry * 8, cx0, cx1
                    Next ry
                    If TileCovered(base, tw, th) Then
                        gTileSeen(idx) = 1
                        gTilesSeen = gTilesSeen + 1
                    End If
                End If
            End If
        Next tx
    Next ty
End Sub

' Sets the pixel bits cx0..cx1 (0-based inside the tile) in one coverage row.

'================================================
' MarkTileRow
'================================================
Private Sub MarkTileRow(ByRef cov() As Byte, ByVal rowBase As Long, ByVal cx0 As Long, ByVal cx1 As Long)
    Dim b0 As Long
    Dim b1 As Long
    Dim lo As Long
    Dim hi As Long
    Dim i  As Long
    b0 = cx0 \ 8
    b1 = cx1 \ 8
    lo = cx0 And 7
    hi = cx1 And 7
    If b0 = b1 Then
        cov(rowBase + b0) = cov(rowBase + b0) Or (LowBits(hi + 1) And Not LowBits(lo))
    Else
        cov(rowBase + b0) = cov(rowBase + b0) Or (255 And Not LowBits(lo))
        For i = b0 + 1 To b1 - 1
            cov(rowBase + i) = 255
        Next i
        cov(rowBase + b1) = cov(rowBase + b1) Or LowBits(hi + 1)
    End If
End Sub

' Low n bits set (n = 0..8).

'================================================
' LowBits
'================================================
Private Function LowBits(ByVal n As Long) As Long
    If n <= 0 Then Exit Function
    If n >= 8 Then
        LowBits = 255
    Else
        LowBits = CLng(2 ^ n) - 1
    End If
End Function

' True when every in-frame pixel of the tw x th tile is covered.

'================================================
' TileCovered
'================================================
Private Function TileCovered(ByVal base As Long, ByVal tw As Long, ByVal th As Long) As Boolean
    Dim y        As Long
    Dim b        As Long
    Dim nb       As Long
    Dim need     As Long
    Dim lastNeed As Long
    nb = (tw + 7) \ 8
    lastNeed = 255
    If (tw And 7) <> 0 Then lastNeed = LowBits(tw And 7)
    For y = 0 To th - 1
        For b = 0 To nb - 1
            need = 255
            If b = nb - 1 Then need = lastNeed
            If gTileCov(base + y * 8 + b) <> need Then Exit Function
        Next b
    Next y
    TileCovered = True
End Function
