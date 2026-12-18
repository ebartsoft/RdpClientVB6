Attribute VB_Name = "modPlanar"
Option Explicit

' RDP 6.0 bitmap compression (planar), MS-RDPEGDI 3.1.9.
'
' Used by the server for 32-bpp bitmap updates (TS_BITMAP_DATA with
' BITMAP_COMPRESSION).  The stream starts with a FormatHeader:
'   bits 0-2: Color Loss Level (0 = ARGB, 1-7 = YCoCg)
'   bit 3   : chroma subsampling (only valid with YCoCg)
'   bit 4   : RLE compressed planes
'   bit 5   : no alpha plane
'   bits 6-7: reserved
'
' Each color plane is either raw or a sequence of RDP 6.0 RLE segments.
' Planes are bottom-up, like the interleaved RLE bitmap path, so the caller
' can blit them through the same vertical flip.
Private Const PLANAR_NA As Long = &H20
Private Const PLANAR_RLE As Long = &H10
Private Const PLANAR_CS As Long = &H8
Private Const PLANAR_CLL_MASK As Long = &H7
' Reusable plane scratch buffers; tiles are decoded one at a time on the UI
' thread, so per-tile allocations (4 arrays + 3 plane copies) are avoided.
Private mPlaneA()                    As Byte
Private mPlaneY()                    As Byte
Private mPlaneCo()                   As Byte
Private mPlaneCg()                   As Byte
' Conversion lookup tables, built once: chroma sign/subsample expansion per
' CLL, and clamped output bytes indexed by value + 255 (-255..511).
Private mPlanarLutBuilt              As Boolean
Private mSignedLut(0 To 7, 0 To 255) As Integer
Private mSignedCur(0 To 255)         As Long
Private mClampLut(0 To 767)          As Byte
' Debug switch read once; it is consulted for every decoded rectangle.

'================================================
' PlanarCsOn
'================================================
Private Function PlanarCsOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_PLANAR_CS") = "1")
        done = True
    End If
    PlanarCsOn = v
End Function

'================================================
' BuildPlanarLuts
'================================================
Private Sub BuildPlanarLuts()
    Dim c     As Long
    Dim shift As Long
    Dim raw   As Long
    Dim v     As Long
    Dim i     As Long
    If mPlanarLutBuilt Then Exit Sub
    For c = 1 To 7
        shift = c - 1
        For raw = 0 To 255
            v = (raw * CLng(2 ^ shift)) And &HFF
            If v >= 128 Then v = v - 256
            mSignedLut(c, raw) = v
        Next raw
    Next c
    For i = 0 To 767
        v = i - 255
        If v < 0 Then
            mClampLut(i) = 0
        ElseIf v > 255 Then
            mClampLut(i) = 255
        Else
            mClampLut(i) = v
        End If
    Next i
    mPlanarLutBuilt = True
End Sub

'================================================
' EnsurePlane
'================================================
Private Sub EnsurePlane(ByRef plane() As Byte, ByVal count As Long)
    If count <= 0 Then Exit Sub
    If ArrayLen(plane) <> count Then ReDim plane(0 To count - 1)
End Sub

' Decodes an RDP 6.0 planar stream into a bottom-up BGRX (4 bytes/pixel)
' buffer.  Supports the formats the Windows server sends in practice:
' RLE or raw planes, optional alpha, 0-7 color loss, optional chroma subsampling.

'================================================
' PlanarDecompress
'================================================
Public Function PlanarDecompress(ByRef src() As Byte, ByVal srcLen As Long, ByVal width As Long, ByVal height As Long, ByRef dst() As Byte, ByRef dstLen As Long, ByRef report As String) As Boolean
    Dim header    As Long
    Dim cll       As Long
    Dim cs        As Boolean
    Dim rle       As Boolean
    Dim hasAlpha  As Boolean
    Dim planeSize As Long
    Dim subW      As Long
    Dim subH      As Long
    Dim coLen     As Long
    Dim pos       As Long
    Dim planeUsed As Long
    Dim x         As Long
    Dim y         As Long
    Dim i         As Long
    Dim ci        As Long
    Dim n         As Long
    Dim cg        As Long
    Dim co        As Long
    Dim yy        As Long
    Dim t         As Long
    dstLen = 0
    If srcLen < 1 Then Exit Function
    If width < 1 Or height < 1 Then Exit Function
    header = src(0) And &HFF
    cll = header And PLANAR_CLL_MASK
    cs = (header And PLANAR_CS) <> 0
    rle = (header And PLANAR_RLE) <> 0
    hasAlpha = (header And PLANAR_NA) = 0
    ' Diagnostic override: some servers forget to set the CS bit even though
    ' the two chroma planes are 2x2 subsampled.  RDP_PLANAR_CS=1 forces the
    ' subsampled layout for a comparison run.
    If PlanarCsOn() Then cs = True
    ' Chroma subsampling only exists in YCoCg; RGB (CLL 0) with the CS bit is
    ' an invalid header and would index the smaller chroma planes out of bounds.
    If cll = 0 And cs Then
        report = report & "    planar: chroma subsampling needs YCoCg (header 0x" & _
                 Hex2(header) & ")" & vbCrLf
        Exit Function
    End If
    planeSize = width * height
    If planeSize <= 0 Then Exit Function
    subW = width
    subH = height
    If cs Then
        subW = (width + 1) \ 2
        subH = (height + 1) \ 2
    End If
    coLen = subW * subH
    BuildPlanarLuts
    If cll > 0 Then
        For i = 0 To 255
            mSignedCur(i) = mSignedLut(cll, i)
        Next i
    End If
    pos = 1
    If rle Then
        If hasAlpha Then
            EnsurePlane mPlaneA, planeSize
            planeUsed = PlanarDecodePlane(src, pos, srcLen, width, height, mPlaneA, report)
            If planeUsed <= 0 Then Exit Function
            pos = pos + planeUsed
        End If
        EnsurePlane mPlaneY, planeSize
        planeUsed = PlanarDecodePlane(src, pos, srcLen, width, height, mPlaneY, report)
        If planeUsed <= 0 Then Exit Function
        pos = pos + planeUsed
        EnsurePlane mPlaneCo, coLen
        planeUsed = PlanarDecodePlane(src, pos, srcLen, subW, subH, mPlaneCo, report)
        If planeUsed <= 0 Then Exit Function
        pos = pos + planeUsed
        EnsurePlane mPlaneCg, coLen
        planeUsed = PlanarDecodePlane(src, pos, srcLen, subW, subH, mPlaneCg, report)
        If planeUsed <= 0 Then Exit Function
        pos = pos + planeUsed
    Else
        ' Raw planes: plain byte planes in the same order as the RLE path, with
        ' no delta coding.  The server uses this when RLE would not shrink a
        ' plane (RLE bit clear, e.g. header 0x23: CLL 3, no alpha).  A trailing
        ' pad byte after the last plane is allowed.
        If hasAlpha Then
            If pos + planeSize > srcLen Then
                report = report & "    planar: raw alpha plane truncated" & vbCrLf
                Exit Function
            End If
            EnsurePlane mPlaneA, planeSize
            CopyMemory VarPtr(mPlaneA(0)), VarPtr(src(pos)), planeSize
            pos = pos + planeSize
        End If
        If pos + planeSize > srcLen Then
            report = report & "    planar: raw luma plane truncated" & vbCrLf
            Exit Function
        End If
        EnsurePlane mPlaneY, planeSize
        CopyMemory VarPtr(mPlaneY(0)), VarPtr(src(pos)), planeSize
        pos = pos + planeSize
        If pos + coLen > srcLen Then
            report = report & "    planar: raw Co plane truncated" & vbCrLf
            Exit Function
        End If
        EnsurePlane mPlaneCo, coLen
        CopyMemory VarPtr(mPlaneCo(0)), VarPtr(src(pos)), coLen
        pos = pos + coLen
        If pos + coLen > srcLen Then
            report = report & "    planar: raw Cg plane truncated" & vbCrLf
            Exit Function
        End If
        EnsurePlane mPlaneCg, coLen
        CopyMemory VarPtr(mPlaneCg(0)), VarPtr(src(pos)), coLen
        pos = pos + coLen
    End If
    ReDim dst(0 To planeSize * 4 - 1)
    dstLen = planeSize * 4
    n = 0
    If cll = 0 Then
        ' ARGB planes: luma plane carries red, then green, then blue.
        If hasAlpha Then
            For i = 0 To planeSize - 1
                dst(n) = mPlaneCg(i)
                dst(n + 1) = mPlaneCo(i)
                dst(n + 2) = mPlaneY(i)
                dst(n + 3) = mPlaneA(i)
                n = n + 4
            Next i
        Else
            For i = 0 To planeSize - 1
                dst(n) = mPlaneCg(i)
                dst(n + 1) = mPlaneCo(i)
                dst(n + 2) = mPlaneY(i)
                dst(n + 3) = 255
                n = n + 4
            Next i
        End If
    ElseIf Not cs Then
        If hasAlpha Then
            For i = 0 To planeSize - 1
                yy = mPlaneY(i)
                cg = mSignedCur(mPlaneCg(i))
                co = mSignedCur(mPlaneCo(i))
                t = yy - cg
                dst(n) = mClampLut(t + co + 255)
                dst(n + 1) = mClampLut(yy + cg + 255)
                dst(n + 2) = mClampLut(t - co + 255)
                dst(n + 3) = mPlaneA(i)
                n = n + 4
            Next i
        Else
            For i = 0 To planeSize - 1
                yy = mPlaneY(i)
                cg = mSignedCur(mPlaneCg(i))
                co = mSignedCur(mPlaneCo(i))
                t = yy - cg
                dst(n) = mClampLut(t + co + 255)
                dst(n + 1) = mClampLut(yy + cg + 255)
                dst(n + 2) = mClampLut(t - co + 255)
                dst(n + 3) = 255
                n = n + 4
            Next i
        End If
    Else
        ' Chroma subsampling: chroma planes are subW x subH and shared by 2x2
        ' luma pixels.
        i = 0
        For y = 0 To height - 1
            ci = (y \ 2) * subW
            If hasAlpha Then
                For x = 0 To width - 1
                    yy = mPlaneY(i)
                    cg = mSignedCur(mPlaneCg(ci))
                    co = mSignedCur(mPlaneCo(ci))
                    t = yy - cg
                    dst(n) = mClampLut(t + co + 255)
                    dst(n + 1) = mClampLut(yy + cg + 255)
                    dst(n + 2) = mClampLut(t - co + 255)
                    dst(n + 3) = mPlaneA(i)
                    i = i + 1
                    n = n + 4
                    If (x And 1) = 1 Then ci = ci + 1
                Next x
            Else
                For x = 0 To width - 1
                    yy = mPlaneY(i)
                    cg = mSignedCur(mPlaneCg(ci))
                    co = mSignedCur(mPlaneCo(ci))
                    t = yy - cg
                    dst(n) = mClampLut(t + co + 255)
                    dst(n + 1) = mClampLut(yy + cg + 255)
                    dst(n + 2) = mClampLut(t - co + 255)
                    dst(n + 3) = 255
                    i = i + 1
                    n = n + 4
                    If (x And 1) = 1 Then ci = ci + 1
                Next x
            End If
        Next y
    End If
    PlanarDecompress = True
End Function

' Decodes one RLE-compressed plane into a pre-sized byte array.  Returns the
' number of source bytes used, or 0 on error.  The output is bottom-up,
' matching the bitmap path.

'================================================
' PlanarDecodePlane
'================================================
Private Function PlanarDecodePlane(ByRef src() As Byte, ByVal start As Long, ByVal srcLen As Long, ByVal width As Long, ByVal height As Long, ByRef plane() As Byte, ByRef report As String) As Long
    Dim used     As Long
    Dim sp       As Long
    Dim x        As Long
    Dim y        As Long
    Dim control  As Long
    Dim runLen   As Long
    Dim rawCount As Long
    Dim pixel    As Long
    Dim v        As Long
    Dim d        As Long
    Dim i        As Long
    Dim base     As Long
    sp = start
    used = 0
    For y = 0 To height - 1
        base = y * width
        x = 0
        pixel = 0
        Do While x < width
            If sp >= srcLen Then Exit Function
            control = src(sp) And &HFF
            sp = sp + 1
            used = used + 1
            runLen = control And &HF
            rawCount = (control \ &H10) And &HF
            If runLen = 1 Then
                runLen = rawCount + 16
                rawCount = 0
            ElseIf runLen = 2 Then
                runLen = rawCount + 32
                rawCount = 0
            End If
            If y = 0 Then
                For i = 1 To rawCount
                    If sp >= srcLen Or x >= width Then Exit Function
                    pixel = src(sp) And &HFF
                    sp = sp + 1
                    used = used + 1
                    plane(base + x) = pixel
                    x = x + 1
                Next i
                For i = 1 To runLen
                    If x >= width Then Exit Function
                    plane(base + x) = pixel
                    x = x + 1
                Next i
            Else
                For i = 1 To rawCount
                    If sp >= srcLen Or x >= width Then Exit Function
                    d = src(sp) And &HFF
                    sp = sp + 1
                    used = used + 1
                    If (d And 1) <> 0 Then
                        d = (d \ 2) + 1
                        pixel = -d
                    Else
                        pixel = d \ 2
                    End If
                    v = (plane(base - width + x) + pixel) And &HFF
                    plane(base + x) = v
                    x = x + 1
                Next i
                For i = 1 To runLen
                    If x >= width Then Exit Function
                    v = (plane(base - width + x) + pixel) And &HFF
                    plane(base + x) = v
                    x = x + 1
                Next i
            End If
        Loop
    Next y
    PlanarDecodePlane = used
End Function

'================================================
' Hex2
'================================================
Private Function Hex2(ByVal v As Long) As String
    Hex2 = Right$("0" & Hex$(v And &HFF), 2)
End Function
