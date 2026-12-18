Attribute VB_Name = "modPointer"
Option Explicit

' Fast-path mouse pointer support.  The server sends pointer position, system
' pointer default/hidden, and colour pointer bitmaps.  Colour pointers are
' turned into a real HICON with CreateIconIndirect, then drawn on top of the
' frame in FramePaintTo.
Private Const CACHE_MAX As Long = 64
Private mKind                           As Long          ' 0 hidden, 1 system default, 2 custom
Private mIcon                           As Long
Private mHotX                           As Long
Private mHotY                           As Long
Private mX                              As Long
Private mY                              As Long
Private mW                              As Long
Private mH                              As Long
Private mCacheIcon(0 To CACHE_MAX - 1)  As Long
Private mCacheHotX(0 To CACHE_MAX - 1)  As Long
Private mCacheHotY(0 To CACHE_MAX - 1)  As Long
Private mCacheW(0 To CACHE_MAX - 1)     As Long
Private mCacheH(0 To CACHE_MAX - 1)     As Long
Private mCacheValid(0 To CACHE_MAX - 1) As Boolean
Private mNewIcon                        As Long
Private mNewHotX                        As Long
Private mNewHotY                        As Long
Private mNewW                           As Long
Private mNewH                           As Long
' ------------------------------------------------------------------ state

'================================================
' PointerReset
'================================================
Public Sub PointerReset()
    Dim i As Long
    For i = 0 To CACHE_MAX - 1
        If mCacheIcon(i) <> 0 Then DestroyIcon mCacheIcon(i)
        mCacheIcon(i) = 0
        mCacheValid(i) = False
    Next i
    mIcon = 0
    mKind = 0
    mHotX = 0
    mHotY = 0
    mW = 0
    mH = 0
    mX = 0
    mY = 0
    mNewIcon = 0
End Sub

'================================================
' PointerHandleUpdate
'================================================
Public Sub PointerHandleUpdate(ByVal code As Long, ByRef d() As Byte, ByVal n As Long, ByRef report As String)
    Dim ok    As Boolean
    Dim showN As Long
    If PointerDebugOn() Then
        showN = n
        If showN > 24 Then showN = 24
#If DEBUG_BUILD Then
        PointerLog "code=" & code & " n=" & n & " raw=" & HexEncode(DerBytes(d, 0, showN))
#End If
    End If
    Select Case code
        Case &H5
            mKind = 0
        Case &H6
            mKind = 1
        Case &H8
            If n >= 4 Then
                mX = U16LE(d, 0)
                mY = U16LE(d, 2)
            End If
        Case &H9
            ok = ParseColorPointer(d, n, 0, 24, report)
        Case &HA
            If n >= 2 Then SelectCache U16LE(d, 0)
        Case &HB
            If n >= 2 Then
                ok = ParseColorPointer(d, n, 2, U16LE(d, 0), report)
            End If
        Case &HC
            ok = ParseLargePointer(d, n, report)
    End Select
    FrameTouch
End Sub

'================================================
' PointerSetPosition
'================================================
Public Sub PointerSetPosition(ByVal x As Long, ByVal y As Long)
    mX = x
    mY = y
    FrameTouch
End Sub

' ------------------------------------------------------------------ parsing

'================================================
' ParseColorPointer
'================================================
Private Function ParseColorPointer(ByRef d() As Byte, ByVal n As Long, ByVal start As Long, ByVal xorBpp As Long, ByRef report As String) As Boolean
    Dim cacheIndex As Long
    Dim hotX       As Long
    Dim hotY       As Long
    Dim w          As Long
    Dim h          As Long
    Dim lenAnd     As Long
    Dim lenXor     As Long
    Dim o          As Long
    Dim xorData()  As Byte
    Dim andData()  As Byte
    If start + 14 > n Then Exit Function
    o = start
    cacheIndex = U16LE(d, o)
    hotX = U16LE(d, o + 2)
    hotY = U16LE(d, o + 4)
    w = U16LE(d, o + 6)
    h = U16LE(d, o + 8)
    lenAnd = U16LE(d, o + 10)
    lenXor = U16LE(d, o + 12)
    o = o + 14
    If w < 1 Or h < 1 Or w > 256 Or h > 256 Then Exit Function
    If lenXor <= 0 Or o + lenXor > n Then Exit Function
    xorData = DerBytes(d, o, lenXor)
    o = o + lenXor
    If lenAnd > 0 And o + lenAnd <= n Then
        andData = DerBytes(d, o, lenAnd)
    Else
        andData = NewBytes(0)
    End If
    ParseColorPointer = MakeIcon(hotX, hotY, w, h, xorBpp, xorData, andData)
    If ParseColorPointer Then
        StoreCache cacheIndex
    Else
        report = report & "  pointer: colour icon build failed " & w & "x" & h & vbCrLf
    End If
End Function

'================================================
' ParseLargePointer
'================================================
Private Function ParseLargePointer(ByRef d() As Byte, ByVal n As Long, ByRef report As String) As Boolean
    Dim xorBpp     As Long
    Dim cacheIndex As Long
    Dim hotX       As Long
    Dim hotY       As Long
    Dim w          As Long
    Dim h          As Long
    Dim lenAnd     As Long
    Dim lenXor     As Long
    Dim o          As Long
    Dim xorData()  As Byte
    Dim andData()  As Byte
    If n < 20 Then Exit Function
    xorBpp = U16LE(d, 0)
    cacheIndex = U16LE(d, 2)
    hotX = U16LE(d, 4)
    hotY = U16LE(d, 6)
    w = U16LE(d, 8)
    h = U16LE(d, 10)
    lenAnd = U32LE(d, 12)
    lenXor = U32LE(d, 16)
    o = 20
    If w < 1 Or h < 1 Or w > 384 Or h > 384 Then Exit Function
    If lenXor <= 0 Or o + lenXor > n Then Exit Function
    xorData = DerBytes(d, o, lenXor)
    o = o + lenXor
    If lenAnd > 0 And o + lenAnd <= n Then
        andData = DerBytes(d, o, lenAnd)
    Else
        andData = NewBytes(0)
    End If
    ParseLargePointer = MakeIcon(hotX, hotY, w, h, xorBpp, xorData, andData)
    If ParseLargePointer Then
        StoreCache cacheIndex
    Else
        report = report & "  pointer: large icon build failed " & w & "x" & h & vbCrLf
    End If
End Function

'================================================
' MakeIcon
'================================================
Private Function MakeIcon(ByVal hotX As Long, ByVal hotY As Long, ByVal w As Long, ByVal h As Long, ByVal xorBpp As Long, ByRef xorData() As Byte, ByRef andData() As Byte) As Boolean
    Dim bytesPer  As Long
    Dim srcStride As Long
    Dim andStride As Long
    Dim pixels()  As Byte
    Dim mask()    As Byte
    Dim x         As Long
    Dim y         As Long
    Dim i         As Long
    Dim sy        As Long
    Dim si        As Long
    Dim di        As Long
    Dim b         As Long
    Dim g         As Long
    Dim r         As Long
    Dim a         As Long
    Dim p         As Long
    Dim bit       As Long
    Dim hdc       As Long
    Dim hbmColor  As Long
    Dim hbmMask   As Long
    Dim bits      As Long
    Dim hIcon     As Long
    Dim bi        As BITMAPINFO
    Dim ii        As ICONINFO
    Dim useAlpha  As Boolean
    Dim maskRow   As Long
    Dim maskByte  As Long
    Dim maskBit   As Long
    bytesPer = (xorBpp + 7) \ 8
    If bytesPer <> 2 And bytesPer <> 3 And bytesPer <> 4 Then Exit Function
    srcStride = ((w * bytesPer + 1) \ 2) * 2
    ' Rows are padded to a 2-byte boundary.  Parenthesise the \ 2 before the
    ' * 2: in VB6 '*' binds tighter than '\', so "X \ 2 * 2" would become
    ' "X \ 4".
    andStride = ((((w + 7) \ 8) + 1) \ 2) * 2
    If ArrayLen(xorData) < srcStride * h Then Exit Function
    If bytesPer = 4 Then
        For i = 3 To w * h * 4 - 1 Step 4
            If (xorData(i) And &HFF) <> 0 Then
                useAlpha = True
                Exit For
            End If
        Next i
    End If
#If DEBUG_BUILD Then
    PointerLog "icon w=" & w & " h=" & h & " bpp=" & xorBpp & " useAlpha=" & CStr(useAlpha) & _
               " hot=" & hotX & "," & hotY & " xor=" & ArrayLen(xorData) & " and=" & ArrayLen(andData)
#End If
    pixels = NewBytes(w * h * 4)
    For y = 0 To h - 1
        sy = h - 1 - y
        For x = 0 To w - 1
            si = sy * srcStride + x * bytesPer
            di = (y * w + x) * 4
            If bytesPer = 3 Then
                b = xorData(si) And &HFF
                g = xorData(si + 1) And &HFF
                r = xorData(si + 2) And &HFF
            ElseIf bytesPer = 4 Then
                b = xorData(si) And &HFF
                g = xorData(si + 1) And &HFF
                r = xorData(si + 2) And &HFF
            Else
                p = (xorData(si) And &HFF) + (xorData(si + 1) And &HFF) * &H100&
                r = ((p \ &H800&) And &H1F) * &H8&
                g = ((p \ &H20&) And &H3F) * &H4&
                b = (p And &H1F) * &H8&
            End If
            If useAlpha Then
                a = xorData(si + 3) And &HFF
            Else
                a = 255
                If ArrayLen(andData) > 0 Then
                    p = andData(sy * andStride + (x \ 8)) And &HFF
                    bit = 7 - (x Mod 8)
                    If (p And CLng(2 ^ bit)) <> 0 Then a = 0
                End If
            End If
            pixels(di) = b
            pixels(di + 1) = g
            pixels(di + 2) = r
            pixels(di + 3) = a
        Next x
    Next y
    mask = NewBytes(andStride * h)
    If useAlpha Then
        ' Build the AND mask from alpha so the icon has no opaque square.
        For y = 0 To h - 1
            maskRow = h - 1 - y
            For x = 0 To w - 1
                If pixels((y * w + x) * 4 + 3) = 0 Then
                    maskByte = maskRow * andStride + (x \ 8)
                    maskBit = 7 - (x Mod 8)
                    mask(maskByte) = mask(maskByte) Or CByte(2 ^ maskBit)
                End If
            Next x
        Next y
    ElseIf ArrayLen(andData) >= andStride * h Then
        For y = 0 To andStride * h - 1
            mask(y) = andData(y)
        Next y
    End If
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = w
    bi.bmiHeader.biHeight = -h
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = w * h * 4
    hdc = CreateCompatibleDC(0)
    hbmColor = CreateDIBSection(hdc, bi, 0, bits, 0, 0)
    If hbmColor = 0 Or bits = 0 Then
        If hdc <> 0 Then DeleteDC hdc
        Exit Function
    End If
    CopyMemory ByVal bits, VarPtr(pixels(0)), w * h * 4
    hbmMask = CreateBitmap(w, h, 1, 1, mask(0))
    ii.fIcon = 0
    ii.xHotspot = hotX
    ii.yHotspot = hotY
    ii.hbmMask = hbmMask
    ii.hbmColor = hbmColor
    hIcon = CreateIconIndirect(ii)
    DeleteObject hbmColor
    If hbmMask <> 0 Then DeleteObject hbmMask
    DeleteDC hdc
    If hIcon = 0 Then Exit Function
    mNewIcon = hIcon
    mNewHotX = hotX
    mNewHotY = hotY
    mNewW = w
    mNewH = h
    MakeIcon = True
End Function

' Stores the icon just built by MakeIcon at a cache index and makes it current.

'================================================
' StoreCache
'================================================
Private Sub StoreCache(ByVal cacheIndex As Long)
    If cacheIndex < 0 Or cacheIndex >= CACHE_MAX Then cacheIndex = 0
    If mCacheIcon(cacheIndex) <> 0 Then DestroyIcon mCacheIcon(cacheIndex)
    mCacheIcon(cacheIndex) = mNewIcon
    mCacheHotX(cacheIndex) = mNewHotX
    mCacheHotY(cacheIndex) = mNewHotY
    mCacheW(cacheIndex) = mNewW
    mCacheH(cacheIndex) = mNewH
    mCacheValid(cacheIndex) = (mNewIcon <> 0)
    mNewIcon = 0
    SelectCache cacheIndex
End Sub

'================================================
' SelectCache
'================================================
Private Sub SelectCache(ByVal cacheIndex As Long)
    If cacheIndex < 0 Or cacheIndex >= CACHE_MAX Then Exit Sub
    If Not mCacheValid(cacheIndex) Then Exit Sub
    mIcon = mCacheIcon(cacheIndex)
    mHotX = mCacheHotX(cacheIndex)
    mHotY = mCacheHotY(cacheIndex)
    mW = mCacheW(cacheIndex)
    mH = mCacheH(cacheIndex)
    mKind = 2
End Sub

' ------------------------------------------------------------------ paint

'================================================
' PointerVisible
'================================================
Public Function PointerVisible() As Boolean
    If mKind = 0 Then Exit Function
    If mKind = 1 Then
        PointerVisible = True
    Else
        PointerVisible = (mIcon <> 0)
    End If
End Function

' Bounds of the drawn pointer in frame pixels (exclusive), used to restore the
' pixels underneath it.  Returns False for the default system cursor, whose
' size is not tracked here.

'================================================
' PointerRect
'================================================
Public Function PointerRect(ByRef x0 As Long, ByRef y0 As Long, ByRef x1 As Long, ByRef y1 As Long) As Boolean
    If mKind <> 2 Then Exit Function
    If mIcon = 0 Then Exit Function
    x0 = mX - mHotX
    y0 = mY - mHotY
    x1 = x0 + mW
    y1 = y0 + mH
    PointerRect = True
End Function

'================================================
' PointerPaint
'================================================
Public Sub PointerPaint(ByVal hdc As Long, ByVal destW As Long, ByVal destH As Long, ByVal frameW As Long, ByVal frameH As Long, Optional ByVal offX As Long = 0, Optional ByVal offY As Long = 0)
    Dim hIcon As Long
    Dim hotX  As Long
    Dim hotY  As Long
    Dim dx    As Long
    Dim dy    As Long
    Dim hx    As Long
    Dim hy    As Long
    Dim cw    As Long
    Dim ch    As Long
    If mKind = 0 Then Exit Sub
    If destW <= 0 Or destH <= 0 Or frameW <= 0 Or frameH <= 0 Then Exit Sub
    If mKind = 1 Then
        hIcon = LoadCursor(0, IDC_ARROW)
        hotX = 0
        hotY = 0
        cw = 0
        ch = 0
    Else
        hIcon = mIcon
        hotX = mHotX
        hotY = mHotY
        cw = (mW * destW) \ frameW
        ch = (mH * destH) \ frameH
        If cw < 1 Then cw = 1
        If ch < 1 Then ch = 1
    End If
    If hIcon = 0 Then Exit Sub
    dx = (mX * destW) \ frameW
    dy = (mY * destH) \ frameH
    hx = (hotX * destW) \ frameW
    hy = (hotY * destH) \ frameH
    DrawIconEx hdc, offX + dx - hx, offY + dy - hy, hIcon, cw, ch, 0, 0, DI_NORMAL
End Sub

' Pointer tracing is opt-in: no pointer.log is created unless RDP_POINTER_DEBUG=1.

'================================================
' PointerDebugOn
'================================================
Private Function PointerDebugOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_POINTER_DEBUG") = "1")
        done = True
    End If
    PointerDebugOn = v
End Function

#If DEBUG_BUILD Then
'================================================
' PointerLog
'================================================
Private Sub PointerLog(ByVal text As String)
    If Not PointerDebugOn() Then Exit Sub
    AppendTextW ExeDirW() & "\pointer.log", Format$(Now, "hh:nn:ss") & " " & text & vbCrLf
End Sub
#End If
