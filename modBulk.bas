Attribute VB_Name = "modBulk"
Option Explicit

' RDP 6.1 bulk data decompression (RDP61-BC), MS-RDPEGDI 2.2.2.4 and 3.1.8.
'
' The server sends fast-path updates compressed with compressionFlags 0x23:
' PACKET_COMPRESSED | PACKET_COMPR_TYPE_RDP61.  RDP 6.1 is a two-level codec:
'
'   RDP61_COMPRESSED_DATA {
'       Level1ComprFlags  (1 byte)
'       Level2ComprFlags  (1 byte)
'       ... level-2 (RDP 5.0 / MPPC 64K) compressed bytes, which expand to ...
'   }
'
' and the level-1 data is:
'
'   MatchCount        (UINT16)
'   MatchDetails[]    (MatchCount * 8 bytes: length, output offset, history offset)
'   Literals[]        (remaining bytes)
'
' Level 1 is a byte-level matcher against a 2,000,000-byte history buffer;
' level 2 is the normal MPPC 64K bit-level compressor.  Both histories are
' kept for the lifetime of the session, exactly as the server keeps them.
Public Const PACKET_COMPRESSED As Long = &H20
Public Const PACKET_AT_FRONT As Long = &H40
Public Const PACKET_FLUSHED As Long = &H80
Private Const L1_PACKET_AT_FRONT As Long = &H4
Private Const L1_NO_COMPRESSION As Long = &H2
Private Const L1_COMPRESSED As Long = &H1
Private Const XC_HISTORY_SIZE As Long = 2000000
Private Const MPPC_HISTORY_SIZE As Long = 65536
' Level-1 history.
Private xHistory() As Byte
Private xOffset    As Long
Private xReady     As Boolean
' Level-2 (MPPC) history.
Private mHistory() As Byte
Private mPos       As Long
' Bit reader used by the MPPC decoder.  Bits are consumed MSB first, as in
' the RDP 4.0/5.0 bitstream.
Private mBits()    As Byte
Private mBitsCap   As Long
Private mBitCount  As Long
Private mBitPos    As Long
Private Pow2(0 To 24) As Long
Private mPowReady  As Boolean
' Output accumulator used while expanding one MPPC block.
Private mOut()     As Byte
Private mOutLen    As Long
Private mOutCap    As Long
' ------------------------------------------------------------------ public
' Called once before the first update of a session (and again on a brand new
' connection).  The server starts both histories zeroed.

'================================================
' BulkReset
'================================================
Public Sub BulkReset()
    EnsureTables
    If Not xReady Then
        ReDim xHistory(0 To XC_HISTORY_SIZE - 1)
        ReDim mHistory(0 To MPPC_HISTORY_SIZE - 1)
        xReady = True
    Else
        ZeroMemory VarPtr(xHistory(0)), XC_HISTORY_SIZE
        ZeroMemory VarPtr(mHistory(0)), MPPC_HISTORY_SIZE
    End If
    xOffset = 0
    mPos = 0
End Sub

' One-time lookup table for the O(1) MPPC bit reader.

'================================================
' EnsureTables
'================================================
Private Sub EnsureTables()
    Dim i As Long
    If mPowReady Then Exit Sub
    Pow2(0) = 1
    For i = 1 To 24
        Pow2(i) = Pow2(i - 1) * 2
    Next i
    mPowReady = True
End Sub

' Decompresses one RDP61 compressed stream.  fastpathFlags is the
' compressionFlags byte from the fast-path update header (or the share data
' header); the RDP61 level flags live in the first two payload bytes.

'================================================
' Rdp61Decompress
'================================================
Public Function Rdp61Decompress(ByRef src() As Byte, ByVal srcLen As Long, ByRef dst() As Byte, ByRef dstLen As Long, ByVal fastpathFlags As Long, ByRef report As String) As Boolean
    Dim l1      As Long
    Dim l2      As Long
    Dim work()  As Byte
    Dim workLen As Long
    dstLen = 0
    If srcLen < 2 Then
        report = report & "  bulk: short stream (" & srcLen & ")" & vbCrLf
        Exit Function
    End If
    If Not xReady Then BulkReset
    If Not mPowReady Then EnsureTables
    l1 = U8(src, 0)
    l2 = U8(src, 1)
    ' A flushed packet tells both decompressors to start over.
    If (fastpathFlags And PACKET_FLUSHED) <> 0 Then
        ZeroMemory VarPtr(xHistory(0)), XC_HISTORY_SIZE
        xOffset = 0
    End If
    If (l2 And PACKET_COMPRESSED) <> 0 Then
        If Not MppcDecompress(src, 2, srcLen - 2, work, workLen, l2, report) Then
            report = report & "  bulk: level-2 failed" & vbCrLf
            Exit Function
        End If
        If Not Rdp61DecompressL1(work, 0, workLen, l1, dst, dstLen, report) Then
            report = report & "  bulk: level-1 failed (l1=0x" & Hex2(l1) & " l2=0x" & Hex2(l2) & _
                     " in=" & srcLen & " l2out=" & workLen & ")" & vbCrLf
            Exit Function
        End If
    Else
        workLen = srcLen - 2
        If Not Rdp61DecompressL1(src, 2, workLen, l1, dst, dstLen, report) Then
            report = report & "  bulk: level-1 failed (l1=0x" & Hex2(l1) & " l2=0x" & Hex2(l2) & _
                     " in=" & srcLen & " l2out=" & workLen & ")" & vbCrLf
            Exit Function
        End If
    End If
    report = report & "  bulk: l1=0x" & Hex2(l1) & " l2=0x" & Hex2(l2) & _
             " in=" & srcLen & " l2out=" & workLen & " out=" & dstLen & _
             " history=" & xOffset & vbCrLf
    Rdp61Decompress = True
End Function

' ------------------------------------------------------------------ level 1

'================================================
' Rdp61DecompressL1
'================================================
Private Function Rdp61DecompressL1(ByRef src() As Byte, ByVal srcStart As Long, ByVal srcLen As Long, ByVal flags As Long, ByRef dst() As Byte, ByRef dstLen As Long, ByRef report As String) As Boolean
    Dim startPos   As Long
    Dim pos        As Long
    Dim matchCount As Long
    Dim det        As Long
    Dim litPos     As Long
    Dim outOffset  As Long
    Dim litRun     As Long
    Dim mlen       As Long
    Dim moff       As Long
    Dim hoff       As Long
    Dim dist       As Long
    Dim first      As Long
    Dim copied     As Long
    Dim amount     As Long
    Dim i          As Long
    Dim b          As Long
    dstLen = 0
    If (flags And L1_PACKET_AT_FRONT) <> 0 Then xOffset = 0
    startPos = xOffset
    pos = startPos
    If (flags And L1_NO_COMPRESSION) <> 0 Then
        ' Raw bytes: every byte is a literal.
        If pos + srcLen > XC_HISTORY_SIZE Then
            report = report & "  bulk: l1 raw overflow pos=" & pos & " len=" & srcLen & vbCrLf
            Exit Function
        End If
        If srcLen > 0 Then CopyMemory VarPtr(xHistory(pos)), VarPtr(src(srcStart)), srcLen
        pos = pos + srcLen
    ElseIf (flags And L1_COMPRESSED) <> 0 Then
        If srcLen < 2 Then
            report = report & "  bulk: l1 short packet len=" & srcLen & vbCrLf
            Exit Function
        End If
        matchCount = U16LE(src, srcStart)
        det = 2
        litPos = 2 + matchCount * 8
        If litPos > srcLen Then
            report = report & "  bulk: l1 match table too long mc=" & matchCount & _
                     " len=" & srcLen & vbCrLf
            Exit Function
        End If
        outOffset = 0
        For i = 1 To matchCount
            mlen = U16LE(src, srcStart + det)
            moff = U16LE(src, srcStart + det + 2)
            hoff = U32LE(src, srcStart + det + 4)
            det = det + 8
            If moff < outOffset Then
                report = report & "  bulk: l1 offset backwards i=" & i & " moff=" & moff & _
                         " out=" & outOffset & vbCrLf
                Exit Function
            End If
            litRun = moff - outOffset
            If litRun > 0 Then
                If litPos + litRun > srcLen Then
                    report = report & "  bulk: l1 literal truncated i=" & i & " lit=" & litRun & _
                             " pos=" & litPos & " len=" & srcLen & vbCrLf
                    Exit Function
                End If
                If pos + litRun > XC_HISTORY_SIZE Then
                    report = report & "  bulk: l1 history overflow lit i=" & i & " pos=" & pos & _
                             " lit=" & litRun & vbCrLf
                    Exit Function
                End If
                CopyMemory VarPtr(xHistory(pos)), VarPtr(src(srcStart + litPos)), litRun
                pos = pos + litRun
                litPos = litPos + litRun
                outOffset = outOffset + litRun
            End If
            If hoff + mlen > XC_HISTORY_SIZE Then
                report = report & "  bulk: l1 history ref out of range i=" & i & " hoff=" & hoff & _
                         " mlen=" & mlen & vbCrLf
                Exit Function
            End If
            If pos + mlen > XC_HISTORY_SIZE Then
                report = report & "  bulk: l1 history overflow match i=" & i & " pos=" & pos & _
                         " mlen=" & mlen & vbCrLf
                Exit Function
            End If
            If mlen > 0 Then
                If hoff + mlen <= pos Or hoff >= pos + mlen Then
                    CopyMemory VarPtr(xHistory(pos)), VarPtr(xHistory(hoff)), mlen
                ElseIf hoff < pos Then
                    ' Replicating forward copy: copy the available distance once,
                    ' then double the written block until the match is complete.
                    dist = pos - hoff
                    first = mlen
                    If first > dist Then first = dist
                    CopyMemory VarPtr(xHistory(pos)), VarPtr(xHistory(hoff)), first
                    copied = first
                    Do While copied < mlen
                        amount = copied
                        If amount > mlen - copied Then amount = mlen - copied
                        CopyMemory VarPtr(xHistory(pos + copied)), VarPtr(xHistory(pos)), amount
                        copied = copied + amount
                    Loop
                Else
                    For b = 0 To mlen - 1
                        xHistory(pos + b) = xHistory(hoff + b)
                    Next b
                End If
                pos = pos + mlen
            End If
            outOffset = outOffset + mlen
        Next i
        If litPos < srcLen Then
            b = srcLen - litPos
            If pos + b > XC_HISTORY_SIZE Then
                report = report & "  bulk: l1 history overflow tail pos=" & pos & " len=" & b & vbCrLf
                Exit Function
            End If
            CopyMemory VarPtr(xHistory(pos)), VarPtr(src(srcStart + litPos)), b
            pos = pos + b
        End If
    Else
        report = report & "  bulk: l1 unsupported flags 0x" & Hex2(flags) & vbCrLf
        Exit Function
    End If
    xOffset = pos
    dstLen = pos - startPos
    If dstLen > 0 Then
        ReDim dst(0 To dstLen - 1)
        CopyMemory VarPtr(dst(0)), VarPtr(xHistory(startPos)), dstLen
    End If
    Rdp61DecompressL1 = True
End Function

' ------------------------------------------------------------------ level 2

' MPPC / RDP 5.0 decompression over a 64K history.  returns the expanded
' block in dst.  flags are the RDP61 Level2ComprFlags byte.

'================================================
' MppcDecompress
'================================================
Public Function MppcDecompress(ByRef src() As Byte, ByVal start As Long, ByVal count As Long, ByRef dst() As Byte, ByRef dstLen As Long, ByVal flags As Long, ByRef report As String) As Boolean
    Dim i      As Long
    Dim v      As Long
    Dim off    As Long
    Dim length As Long
    Dim ones   As Long
    Dim srcIdx As Long
    dstLen = 0
    If count < 0 Then Exit Function
    If Not xReady Then BulkReset
    If Not mPowReady Then EnsureTables
    If (flags And PACKET_COMPRESSED) = 0 Then
        If count > 0 Then
            ReDim dst(0 To count - 1)
            CopyMemory VarPtr(dst(0)), VarPtr(src(start)), count
        End If
        dstLen = count
        MppcDecompress = True
        Exit Function
    End If
    If (flags And PACKET_FLUSHED) <> 0 Then
        ZeroMemory VarPtr(mHistory(0)), MPPC_HISTORY_SIZE
        mPos = 0
    ElseIf (flags And PACKET_AT_FRONT) <> 0 Then
        mPos = 0
    End If
    If count > 0 Then
        If mBitsCap < count Then
            mBitsCap = count
            ReDim mBits(0 To mBitsCap - 1)
        End If
        CopyMemory VarPtr(mBits(0)), VarPtr(src(start)), count
    End If
    mBitCount = count
    mBitPos = 0
    mOutLen = 0
    If mOutCap < 65536 Then
        mOutCap = 65536
        ReDim mOut(0 To mOutCap - 1)
    End If
    Do While (mBitCount * 8 - mBitPos) >= 8
        If GetBitsFast(1) = 0 Then
            ' Literal 0x00-0x7F: 0 + 7 bits.
            v = GetBitsFast(7)
            If mOutLen >= mOutCap Then
                mOutCap = mOutCap * 2
                ReDim Preserve mOut(0 To mOutCap - 1)
            End If
            mOut(mOutLen) = v
            mOutLen = mOutLen + 1
            mHistory(mPos And &HFFFF&) = v
            mPos = mPos + 1
        ElseIf GetBitsFast(1) = 0 Then
            ' Literal 0x80-0xFF: 10 + 7 bits.
            v = &H80 + GetBitsFast(7)
            If mOutLen >= mOutCap Then
                mOutCap = mOutCap * 2
                ReDim Preserve mOut(0 To mOutCap - 1)
            End If
            mOut(mOutLen) = v
            mOutLen = mOutLen + 1
            mHistory(mPos And &HFFFF&) = v
            mPos = mPos + 1
        Else
            ' Copy-offset encoding.  The prefixes are read MSB first:
            '   110  + 16 bits -> 2368..
            '   1110 + 11 bits -> 320..2367
            '   11110 + 8 bits -> 64..319
            '   11111 + 6 bits -> 0..63
            If GetBitsFast(1) = 0 Then
                off = 2368 + GetBitsFast(16)
            ElseIf GetBitsFast(1) = 0 Then
                off = 320 + GetBitsFast(11)
            ElseIf GetBitsFast(1) = 0 Then
                off = 64 + GetBitsFast(8)
            Else
                off = GetBitsFast(6)
            End If
            ' Length-of-match: n leading ones, a zero, then n+1 value bits;
            ' n = 0 means length 3.
            ones = 0
            Do While GetBitsFast(1) = 1
                ones = ones + 1
                If ones > 14 Then
                    report = report & "  bulk: bad length prefix" & vbCrLf
                    Exit Function
                End If
            Loop
            If ones = 0 Then
                length = 3
            Else
                length = Pow2(ones + 1) + GetBitsFast(ones + 1)
            End If
            For i = 1 To length
                srcIdx = (mPos - off) And &HFFFF&
                v = mHistory(srcIdx)
                If mOutLen >= mOutCap Then
                    mOutCap = mOutCap * 2
                    ReDim Preserve mOut(0 To mOutCap - 1)
                End If
                mOut(mOutLen) = v
                mOutLen = mOutLen + 1
                mHistory(mPos And &HFFFF&) = v
                mPos = mPos + 1
            Next i
        End If
    Loop
    dstLen = mOutLen
    If dstLen > 0 Then
        ReDim dst(0 To dstLen - 1)
        CopyMemory VarPtr(dst(0)), VarPtr(mOut(0)), dstLen
    End If
    MppcDecompress = True
End Function

' O(1) MSB-first bit field reader over mBits.  Reads up to 16 bits from a
' 24-bit window built from the current byte and the next two bytes.

'================================================
' GetBitsFast
'================================================
Private Function GetBitsFast(ByVal n As Long) As Long
    Dim byteIdx As Long
    Dim bitOff  As Long
    Dim b0      As Long
    Dim b1      As Long
    Dim b2      As Long
    Dim w       As Long
    If n <= 0 Then Exit Function
    byteIdx = mBitPos \ 8
    bitOff = mBitPos And 7
    If byteIdx < mBitCount Then b0 = mBits(byteIdx) And &HFF
    If byteIdx + 1 < mBitCount Then b1 = mBits(byteIdx + 1) And &HFF
    If byteIdx + 2 < mBitCount Then b2 = mBits(byteIdx + 2) And &HFF
    mBitPos = mBitPos + n
    w = b0 * 65536 + b1 * 256 + b2
    GetBitsFast = (w \ Pow2(24 - bitOff - n)) And (Pow2(n) - 1)
End Function

'================================================
' Hex2
'================================================
Private Function Hex2(ByVal v As Long) As String
    Hex2 = Right$("0" & Hex$(v And &HFF), 2)
End Function
