Attribute VB_Name = "modTest"
Option Explicit

#If DEBUG_BUILD Then
' Headless self-tests: RdpClientVB6Debug.exe /selftest
' Results go to test.log next to the executable; build.ps1 asserts on it.
Private gFailures As Long
Private gLog      As String
Private gLogPath  As String

'================================================
' RunSelfTests
'================================================
Public Sub RunSelfTests()
    Dim logPath As String
    logPath = ExeDirW() & "\test.log"
    gLogPath = logPath
    gFailures = 0
    gLog = ""
    ' start from a clean file; every line is flushed as it is produced so a
    ' crash still leaves a usable trace
    WriteTextW logPath, ""
    On Error GoTo Failed
    TestReaders
    TestWriters
    TestHex
    TestText
    TestConcatAndDump
    TestX224
    TestDer
    TestSha256
    TestTlsCrypto
    TestNtlm2
    TestPer
    TestBignum
    TestBulk
    TestBitmap
    TestBitmapGolden
    TestBitmapVariants
    TestFrameGeom
    TestWheel
    TestConnectDialog
    TestOptionsDialog
    TestDepthNegotiation
    TestNetworkFeatures
    TestAutoReconnect
    TestRdpdrPaths
    TestRdpdrTransfer
    TestPlanar
    TestIni
    TestCertCheck
    TestExperienceFlags
    TestRdpFile
    TestRdpsnd
    TestClipboard
    TestClipPull
    TestClipTree
Complete:
    On Error GoTo 0
    If gFailures = 0 Then
        AppendLog "RESULT: PASS"
    Else
        AppendLog "RESULT: FAIL (" & gFailures & " failed)"
    End If
    End
    Exit Sub
Failed:
    gFailures = gFailures + 1
    AppendLog "FAIL runtime error " & Err.Number & ": " & Err.Description
    Resume Complete
End Sub

'================================================
' Check
'================================================
Private Sub Check(ByVal label As String, ByVal ok As Boolean)
    If ok Then
        AppendLog "ok   " & label
    Else
        gFailures = gFailures + 1
        AppendLog "FAIL " & label
    End If
End Sub

' ------------------------------------------------------------------ clipboard pull guard

' The pull gate must refuse a tree over the configured cap, refuse when the
' staging disk has no room (with 64 MB headroom), and allow everything when the
' cap is 0 (unlimited).

'================================================
' TestClipPull
'================================================
Private Sub TestClipPull()
    Check "clip pull cap", ClipPullCheck(600# * 1048576#, 10# * 1073741824#, 512) = 1
    Check "clip pull disk", ClipPullCheck(100# * 1048576#, 120# * 1048576#, 512) = 2
    Check "clip pull fits", ClipPullCheck(100# * 1048576#, 10# * 1073741824#, 512) = 0
    Check "clip pull uncapped", ClipPullCheck(900# * 1048576#, 10# * 1073741824#, 0) = 0
    Check "clip pull status text", InStr(1, ClipPullText(2, 10, 5# * 1048576#, 20# * 1048576#), "2/10") > 0
    Check "clip pull status total", InStr(1, ClipPullText(2, 10, 5# * 1048576#, 20# * 1048576#), "20.0 MB") > 0
    ' Announce watchdog: only an unacknowledged, old-enough list is resent, and
    ' the retry count is capped.
    Check "clip list retry waits", Not ClipboardTestRetryDue(0, False, 1000)
    Check "clip list retry due", ClipboardTestRetryDue(0, False, 2000)
    Check "clip list retry acked", Not ClipboardTestRetryDue(0, True, 5000)
    Check "clip list retry capped", Not ClipboardTestRetryDue(3, False, 5000)
End Sub

' Local folder copy: a clipboard copy of a directory must announce the whole
' tree with relative names (and keep empty folders), not just the root.

'================================================
' TestClipTree
'================================================
Private Sub TestClipTree()
    Dim root As String
    Dim r    As String
    Dim thin As String
    root = TempDirW()
    If Right$(root, 1) <> "\" Then root = root & "\"
    root = root & "cliptree-selftest"
    thin = "thin" & ChrW$(&H2009) & ".txt"
    On Error GoTo failed
    CleanupClipTree root
    MakeDirW root
    MakeDirW root & "\empty"
    MakeDirW root & "\sub"
    MakeDirW root & "\sub\deep"
    WriteTestText root & "\a.txt", "hello"
    WriteTestText root & "\sub\b.bin", "abc"
    WriteTestText root & "\sub\deep\c.txt", "world!"
    WriteTestAsciiW root & "\" & thin, "thin"
    r = ClipboardTestExpandTree(root)
    Check "clip tree entries", Left$(r, 2) = "8|"
    Check "clip tree file", InStr(1, r, "a.txt" & vbTab & "5") > 0
    Check "clip tree nested", InStr(1, r, "sub\deep\c.txt" & vbTab & "6") > 0
    Check "clip tree empty dir", InStr(1, r, "empty") > 0
    Check "clip tree unicode name", InStr(1, r, thin & vbTab & "4") > 0
    r = ClipboardTestExpandTree(root & "\a.txt")
    Check "clip tree single", (Left$(r, 2) = "1|") And InStr(1, r, "a.txt" & vbTab & "5") > 0
    ' A smaller copy followed by a bigger one: the entry arrays keep their
    ' allocation between clipboard changes, so the second walk must not write
    ' past the end of the first one.
    MakeDirW root & "\small"
    WriteTestText root & "\small\x.txt", "x"
    r = ClipboardTestExpandTreeSeq(root & "\small", root)
    Check "clip tree sequential larger", Left$(r, 2) = "10"
    Check "clip tree sequential nested", InStr(1, r, "sub\deep\c.txt" & vbTab & "6") > 0
    Check "clip tree sequential unicode", InStr(1, r, thin) > 0
    ' Directory descriptors carry no size flag; file descriptors do.
    ClipboardTestFiles root & "\empty|" & root & "\a.txt"
    Check "clip dir no size flag", Mid$(ClipboardTestFgdHex(), 9, 8) = "24400000"
    Check "clip file size flag", Mid$(ClipboardTestFgdHex(), (4 + 592) * 2 + 1, 8) = "64400000"
    ClipboardTestFiles ""
    CleanupClipTree root
    Exit Sub
failed:
    Check "clip tree (error " & Err.Number & ")", False
    On Error Resume Next
    ClipboardTestFiles ""
    CleanupClipTree root
End Sub

' ASCII content at a Unicode path (VB6 Open would use the ANSI name).

'================================================
' WriteTestAsciiW
'================================================
Private Sub WriteTestAsciiW(ByVal path As String, ByVal text As String)
    Dim b() As Byte
    Dim i   As Long
    If Len(text) = 0 Then Exit Sub
    b = NewBytes(Len(text))
    For i = 1 To Len(text)
        b(i - 1) = Asc(Mid$(text, i, 1)) And &HFF
    Next i
    WriteAllBytesW path, b
End Sub

'================================================
' CleanupClipTree
'================================================
Private Sub CleanupClipTree(ByVal root As String)
    DeleteFileAnyW root & "\small\x.txt"
    WinRemoveDirectoryW root & "\small"
    DeleteFileAnyW root & "\sub\deep\c.txt"
    DeleteFileAnyW root & "\sub\b.bin"
    DeleteFileAnyW root & "\a.txt"
    DeleteFileAnyW root & "\thin" & ChrW$(&H2009) & ".txt"
    WinRemoveDirectoryW root & "\sub\deep"
    WinRemoveDirectoryW root & "\sub"
    WinRemoveDirectoryW root & "\empty"
    WinRemoveDirectoryW root
End Sub

' ------------------------------------------------------------------ bench
' /bench: times full-frame blits of the decoder path and writes bench.log,
' then exits.  Debug tooling, kept next to the self-tests.

'================================================
' RunBench
'================================================
Public Sub RunBench()
    Dim bpps(0 To 3) As Long
    Dim i            As Long
    Dim us           As Long
    Dim px           As Double
    Dim s            As String
    Dim iters        As Long
    Dim raw()        As Byte
    Dim rle()        As Byte
    Dim outb()       As Byte
    Dim outLen       As Long
    Dim rep          As String
    Dim ok           As Boolean
    Dim plane        As Long
    Dim row          As Long
    Dim k            As Long
    Dim c0           As Currency
    Dim c1           As Currency
    Dim freq         As Currency
    Dim memDC        As Long
    Dim memBmp       As Long
    Dim oldBmp       As Long
    Dim bits         As Long
    Dim bi           As BITMAPINFO
    Dim bsrc()       As Byte
    Dim bmpp()       As Byte
    Dim rlen         As Long
    bpps(0) = 8
    bpps(1) = 16
    bpps(2) = 24
    bpps(3) = 32
    iters = 10
    s = "bench " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbCrLf
    For i = 0 To 3
        us = FrameTestBlit(bpps(i), 1024, 768, iters)
        If us < 1 Then us = 1
        px = 1024# * 768# * iters
        s = s & "blit " & bpps(i) & "bpp 1024x768 x" & iters & ": " & us & " us  " & _
            Format$(px / us, "0.000") & " px/us" & vbCrLf
    Next i
    QueryPerformanceFrequency freq
    ' Copy helpers: 16 KB block.
    raw = NewBytes(16384)
    For i = 0 To 16383
        raw(i) = (i * 7 + 3) And &HFF
    Next i
    QueryPerformanceCounter c0
    For k = 1 To 5000
        outb = DerBytes(raw, 0, 16384)
    Next k
    QueryPerformanceCounter c1
    s = s & "derbytes 16KB x5000: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us" & vbCrLf
    QueryPerformanceCounter c0
    For k = 1 To 2000
        outb = Concat(raw, raw)
    Next k
    QueryPerformanceCounter c1
    s = s & "concat 16KB+16KB x2000: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us" & vbCrLf
    ' Planar tiles: 64x64 32-bpp, CLL 3, no alpha, no chroma subsampling.
    raw = NewBytes(1 + 3 * 4096 + 1)
    raw(0) = &H23
    For i = 1 To 3 * 4096
        raw(i) = &H80
    Next i
    QueryPerformanceCounter c0
    For k = 1 To 300
        ok = PlanarDecompress(raw, ArrayLen(raw), 64, 64, outb, outLen, rep)
    Next k
    QueryPerformanceCounter c1
    s = s & "planar raw 64x64 x300: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us ok=" & CStr(ok) & vbCrLf
    rle = NewBytes(1 + 3 * 64 * 2)
    rle(0) = &H33
    i = 1
    For plane = 0 To 2
        For row = 0 To 63
            rle(i) = &HF2
            rle(i + 1) = &H11
            i = i + 2
        Next row
    Next plane
    QueryPerformanceCounter c0
    For k = 1 To 300
        ok = PlanarDecompress(rle, ArrayLen(rle), 64, 64, outb, outLen, rep)
    Next k
    QueryPerformanceCounter c1
    s = s & "planar rle 64x64 x300: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us ok=" & CStr(ok) & vbCrLf
    ' Bulk decompression: RDP 6.1 raw literals, level-1 matches, MPPC literals.
    bsrc = NewBytes(2 + 16384)
    bsrc(0) = &H16
    bsrc(1) = 0
    For i = 0 To 16383
        bsrc(2 + i) = (i * 7 + 3) And &HFF
    Next i
    BulkReset
    QueryPerformanceCounter c0
    For k = 1 To 100
        rep = ""
        ok = Rdp61Decompress(bsrc, ArrayLen(bsrc), outb, outLen, 0, rep)
    Next k
    QueryPerformanceCounter c1
    s = s & "bulk rdp61 raw 16KB x100: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us ok=" & CStr(ok) & vbCrLf
    bsrc = NewBytes(2 + 2 + 16 + 256)
    bsrc(0) = &H5
    bsrc(1) = 0
    PutU16LE bsrc, 2, 2
    PutU16LE bsrc, 4, 8000
    PutU16LE bsrc, 6, 256
    PutU32LE bsrc, 8, 0
    PutU16LE bsrc, 12, 8000
    PutU16LE bsrc, 14, 8256
    PutU32LE bsrc, 16, 0
    For i = 0 To 255
        bsrc(20 + i) = i And &HFF
    Next i
    QueryPerformanceCounter c0
    For k = 1 To 200
        rep = ""
        ok = Rdp61Decompress(bsrc, ArrayLen(bsrc), outb, outLen, 0, rep)
    Next k
    QueryPerformanceCounter c1
    s = s & "bulk rdp61 match 16KB x200: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us ok=" & CStr(ok) & vbCrLf
    bmpp = NewBytes(4096)
    For i = 0 To 4095
        bmpp(i) = i And &H7F
    Next i
    QueryPerformanceCounter c0
    For k = 1 To 10
        rep = ""
        ok = MppcDecompress(bmpp, 0, ArrayLen(bmpp), outb, outLen, PACKET_COMPRESSED Or PACKET_FLUSHED Or 1, rep)
    Next k
    QueryPerformanceCounter c1
    s = s & "bulk mppc literal 4KB x10: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us ok=" & CStr(ok) & vbCrLf
    ' RDPDR redirector reassembly and response framing.
    bsrc = NewBytes(4194304)
    bsrc(0) = 1
    bsrc(4194303) = 2
    QueryPerformanceCounter c0
    For k = 1 To 3
        RdpdrTestFrameBench bsrc
    Next k
    QueryPerformanceCounter c1
    s = s & "rdpdr frame 4MB x3: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & " us" & vbCrLf
    QueryPerformanceCounter c0
    rlen = RdpdrTestRxBench(4194304, 5)
    QueryPerformanceCounter c1
    s = s & "rdpdr rx 4MB x5: " & Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & _
        " us bytes=" & rlen & vbCrLf
    ' Frame composite + scaled blit into a 784x522 DIB (the paint path).
    bi.bmiHeader.biSize = Len(bi.bmiHeader)
    bi.bmiHeader.biWidth = 784
    bi.bmiHeader.biHeight = -522
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = 0
    bi.bmiHeader.biSizeImage = 784 * 522 * 4
    memDC = CreateCompatibleDC(0)
    If memDC <> 0 Then
        memBmp = CreateDIBSection(memDC, bi, 0, bits, 0, 0)
        If memBmp <> 0 Then
            oldBmp = SelectObject(memDC, memBmp)
            QueryPerformanceCounter c0
            For k = 1 To 30
                ok = FramePaintTo(memDC, 784, 522)
            Next k
            QueryPerformanceCounter c1
            s = s & "paint 1024x768->784x522 x30: " & _
                Format$(CDbl(c1 - c0) * 1000000# / CDbl(freq), "0") & " us" & vbCrLf
            SelectObject memDC, oldBmp
            DeleteObject memBmp
        End If
        DeleteDC memDC
    End If
    us = FrameTestDirtyPaint(30)
    s = s & "paint update 64x64 x30: " & us & " us" & vbCrLf
    WriteTextW ExeDirW() & "\bench.log", s
    End
End Sub

'================================================
' AppendLog
'================================================
Private Sub AppendLog(ByVal s As String)
    gLog = gLog & s & vbCrLf
    AppendTextW gLogPath, s & vbCrLf
End Sub

'================================================
' TestReaders
'================================================
Private Sub TestReaders()
    Dim b() As Byte
    b = HexDecode("01 02 03 04 05 06 07 08")
    Check "u8", U8(b, 0) = 1
    Check "u16le", U16LE(b, 0) = &H0201
    Check "u16be", U16BE(b, 0) = &H0102
    Check "u32le", U32LE(b, 0) = &H04030201
    Check "u32be", U32BE(b, 0) = &H01020304
    Check "u8 offset", U8(b, 7) = 8
    Check "u16le offset", U16LE(b, 6) = &H0807
End Sub

'================================================
' TestWriters
'================================================
Private Sub TestWriters()
    Dim b() As Byte
    Dim c() As Byte
    Dim s   As String
    b = NewBytes(8)
    PutU8 b, 0, &HAA
    PutU16LE b, 1, &H1234
    PutU32LE b, 3, -1985229329
    Check "putu8", U8(b, 0) = &HAA
    Check "putu16le", U16LE(b, 1) = &H1234
    Check "putu32le", U32LE(b, 3) = -1985229329
    s = HexEncode(b)
    Check "hex after puts", s = "AA3412EFCDAB8900"
    c = NewBytes(4)
    PutU32BE c, 0, &H01020304
    s = HexEncode(c)
    Check "putu32be", s = "01020304"
    Check "putu16be", U16BE(c, 0) = &H0102
End Sub

'================================================
' TestHex
'================================================
Private Sub TestHex()
    Dim b() As Byte
    Dim e() As Byte
    Dim s   As String
    b = HexDecode("00 ff 10 7F")
    Check "hex length", (UBound(b) - LBound(b) + 1) = 4
    Check "hex value", b(1) = &HFF
    s = HexEncode(b)
    Check "hex encode", s = "00FF107F"
    b = HexDecode("DE AD BE EF")
    s = HexEncode(b)
    Check "hex with spaces", s = "DEADBEEF"
    e = NewBytes(0)
    s = HexEncode(e)
    Check "hex empty", Len(s) = 0
End Sub

'================================================
' TestText
'================================================
Private Sub TestText()
    Dim b() As Byte
    Dim u() As Byte
    Dim s   As String
    b = AsciiBytes("RDP")
    s = HexEncode(b)
    Check "ascii bytes", s = "524450"
    Check "ascii back", ToAscii(b, 0, 3) = "RDP"
    u = Utf16LeBytes("A")
    Check "utf16 A length", (UBound(u) - LBound(u) + 1) = 2
    s = HexEncode(u)
    Check "utf16 A bytes", s = "4100"
    u = Utf16LeBytes("AB")
    s = HexEncode(u)
    Check "utf16 AB bytes", s = "41004200"
    u = Utf16LeBytes("")
    s = HexEncode(u)
    Check "utf16 empty", Len(s) = 0
End Sub

'================================================
' TestX224
'================================================
Private Sub TestX224()
    Dim cr()     As Byte
    Dim cc()     As Byte
    Dim s        As String
    Dim selected As Long
    Dim detail   As String
    Dim ok       As Boolean
    cr = BuildX224Cr(NEG_SSL Or NEG_HYBRID)
    Check "x224 cr length", ArrayLen(cr) = 19
    s = HexEncode(cr)
    Check "x224 cr bytes", s = "030000130EE000000000000100080003000000"
    Check "x224 requested", U32LE(cr, 15) = (NEG_SSL Or NEG_HYBRID)
    cc = HexDecode("030000130DD000001234000200080002000000")
    ok = ParseX224Cc(cc, selected, detail)
    Check "x224 cc parsed", ok
    Check "x224 selected hybrid", selected = NEG_HYBRID
    cc = HexDecode("0300000B06D00000123400")
    ok = ParseX224Cc(cc, selected, detail)
    Check "x224 cc without negotiation", ok And selected = NEG_RDP
    Check "x224 no extended data flag", Not X224ExtendedDataSupported()
    cc = HexDecode("030000130DD000001234000201080002000000")
    ok = ParseX224Cc(cc, selected, detail)
    Check "x224 extended data flag", ok And X224ExtendedDataSupported() And (selected = NEG_HYBRID)
    ' Routing cookie, as a real client sends it.
    Check "x224 cr cookie", HexEncode(BuildX224CrCookie(NEG_SSL Or NEG_HYBRID, "AB")) = "0300002823E00000000000" & "436F6F6B69653A206D737473686173683D41420D0A" & "0100080003000000"
End Sub

'================================================
' TestDer
'================================================
Private Sub TestDer()
    Dim b()      As Byte
    Dim s        As String
    Dim req()    As Byte
    Dim none()   As Byte
    Dim version  As Long
    Dim nego()   As Byte
    Dim hasNego  As Boolean
    Dim errCode  As Long
    Dim hasErr   As Boolean
    Dim pub()    As Byte
    Dim hasPub   As Boolean
    Dim nonce()  As Byte
    Dim hasNonce As Boolean
    Dim ok       As Boolean
    b = DerInt(5)
    s = HexEncode(b)
    Check "der int", s = "020105"
    b = DerOctet(AsciiBytes("AB"))
    s = HexEncode(b)
    Check "der octet", s = "04024142"
    b = DerSeq(DerInt(5))
    s = HexEncode(b)
    Check "der seq", s = "3003020105"
    req = BuildTSRequest(5, none, False, none, False, none, False, none, False)
    s = HexEncode(req)
    Check "tsrequest v5", s = "3005A003020105"
    ok = ParseTSRequest(req, version, nego, hasNego, errCode, hasErr, pub, hasPub, nonce, hasNonce)
    Check "tsrequest parse", ok And version = 5
    Check "tsrequest no nego", Not hasNego
    req = BuildTSRequest(5, AsciiBytes("ABC"), True, AsciiBytes("NONCE"), True, none, False, none, False)
    ok = ParseTSRequest(req, version, nego, hasNego, errCode, hasErr, pub, hasPub, nonce, hasNonce)
    Check "tsrequest roundtrip", ok And hasNego And hasNonce
    Check "tsrequest token", HexEncode(nego) = "414243"
    Check "tsrequest nonce", HexEncode(nonce) = "4E4F4E4345"
End Sub

'================================================
' TestSha256
'================================================
Private Sub TestSha256()
    Dim h() As Byte
    h = Sha256(AsciiBytes("abc"))
    Check "sha256 abc", HexEncode(h) = "BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD"
    h = Sha256(NewBytes(0))
    Check "sha256 empty", HexEncode(h) = "E3B0C44298FC1C149AFBF4C8996FB92427AE41E4649B934CA495991B7852B855"
    h = RandomBytes(32)
    Check "random 32", ArrayLen(h) = 32
    h = RandomBytes(32)
    Check "random differs", ArrayLen(h) = 32 And HexEncode(h) <> HexEncode(RandomBytes(32))
End Sub

'================================================
' TestTlsCrypto
'================================================
Private Sub TestTlsCrypto()
    Dim k()     As Byte
    Dim h()     As Byte
    Dim nonce() As Byte
    Dim aad()   As Byte
    Dim pt()    As Byte
    Dim ct()    As Byte
    Dim tag()   As Byte
    Dim back()  As Byte
    Dim ok      As Boolean
    Dim p1      As String
    Dim p2      As String
    h = Sha384(AsciiBytes("abc"))
    Check "sha384 abc", HexEncode(h) = "CB00753F45A35E8BB5A03D699AC65007272C32AB0EDED1631A8B605A43FF5BED" & "8086072BA1E7CC2358BAECA134C825A7"
    k = HexDecode("0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B")
    h = HmacSha384(k, AsciiBytes("Hi There"))
    Check "hmac384 rfc4231 tc1", HexEncode(h) = "AFD03944D84895626B0825F4AB46907F15F9DADBE4101EC682AA034C7CEBC59C" & "FAEA9EA9076EDE7F4AF152E8B2FA9CB6"
    k = AsciiBytes("Jefe")
    h = HmacSha384(k, AsciiBytes("what do ya want for nothing?"))
    Check "hmac384 rfc4231 tc2", HexEncode(h) = "AF45D2E376484031617F78D2B58A6B1B9C7EF464F5A01B47E42EC3736322445E" & "8E2240CA5E69E2C78B3239ECFAB21649"
    k = HexDecode("000102030405060708090A0B0C0D0E0F101112131415161718191A1B1C1D1E1F")
    h = HexDecode("00112233445566778899AABBCCDDEEFF")
    AesEncryptBlockForTest h, k
    Check "aes256 block", HexEncode(h) = "8EA2B7CA516745BFEAFC49904B496089"
    nonce = HexDecode("A0A1A2A3A4A5A6A7A8A9AAAB")
    aad = HexDecode("000102030405060708090A0B0C")
    pt = HexDecode("101112131415161718191A1B1C1D1E1F")
    Check "gcm begin", True
    AppendLog "trace " & GcmTrace(k, nonce, aad, pt)
    ct = AesGcmEncrypt(k, nonce, aad, pt, tag)
    Check "gcm ciphertext", HexEncode(ct) = "F6096E3E51DE14A87A7C9DC81B67DEC1"
    Check "gcm tag", HexEncode(tag) = "AA51AF0D97D9F690687213D7803BAE15"
    ok = AesGcmDecrypt(k, nonce, aad, ct, tag, back)
    Check "gcm roundtrip", ok And HexEncode(back) = "101112131415161718191A1B1C1D1E1F"
    tag(0) = tag(0) Xor 1
    ok = AesGcmDecrypt(k, nonce, aad, ct, tag, back)
    Check "gcm rejects bad tag", Not ok
    p1 = HexEncode(TlsPrf12(AsciiBytes("master"), "key expansion", AsciiBytes("seed"), 72))
    p2 = HexEncode(TlsPrf12(AsciiBytes("master"), "key expansion", AsciiBytes("seed"), 72))
    Check "prf length", Len(p1) = 144
    Check "prf stable", p1 = p2
    p2 = HexEncode(TlsPrf12(AsciiBytes("master"), "client finished", AsciiBytes("seed"), 72))
    Check "prf label matters", p1 <> p2
End Sub

'================================================
' TestNtlm2
'================================================
Private Sub TestNtlm2()
    Dim k()     As Byte
    Check "md4 empty", HexEncode(Md4(NewBytes(0))) = "31D6CFE0D16AE931B73C59D7E0C089C0"
    Check "md4 abc", HexEncode(Md4(AsciiBytes("abc"))) = "A448017AAF21D8525FC10AE87AA6729D"
    Check "md5 abc", HexEncode(Md5(AsciiBytes("abc"))) = "900150983CD24FB0D6963F7D28E17F72"
    k = HexDecode("0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B0B")
    Check "hmacmd5 rfc2202 tc1", HexEncode(HmacMd5(k, AsciiBytes("Hi There"))) = "9294727A3638BB1C13F48EF8158BFC9D"
    k = AsciiBytes("Jefe")
    Check "hmacmd5 rfc2202 tc2", HexEncode(HmacMd5(k, AsciiBytes("what do ya want for nothing?"))) = "750C783E6AB0B503EAA86E310A5DB738"
    Dim rkey()  As Byte
    Dim rdata() As Byte
    rkey = AsciiBytes("Key")
    rdata = AsciiBytes("Plaintext")
    AppendLog "rc4 about to call"
    Check "rc4 KAT", HexEncode(Rc4ForTest(rkey, rdata)) = "BBF316E8D940AF0AD3"
    AppendLog "rc4 done"
    ' MS-NLMP 4.2.4.1.1: User/Domain/Password
    Check "ntowfv2", HexEncode(NtlmV2Hash("Password", "User", "Domain")) = "0C868A403BFD7A93A3001EF22EF02E3F"
    ' SPNEGO mechListMIC: a 16-byte NTLM SIGN token (version 1, seq 0) whose
    ' checksum is deterministic for a fixed session key.
    Dim mic()   As Byte
    Dim mech()  As Byte
    Ntlm2SetTestKey HexDecode("0123456789ABCDEF0123456789ABCDEF")
    mech = SpnegoMechTypes()
    Check "mechTypes der", HexEncode(mech) = "300C060A2B06010401823702020A"
    mic = NtlmMechListMic(mech)
    Check "mechListMIC length", ArrayLen(mic) = 16
    Check "mechListMIC version", U32LE(mic, 0) = 1
    Check "mechListMIC seq", U32LE(mic, 12) = 0
    ' the SIGN checksum must change with the message
    Dim mech2() As Byte
    mech2 = DerSeq(HexDecode("060A2B0601040182370202FF"))
    Check "mechListMIC binds message", HexEncode(mic) <> HexEncode(NtlmMechListMic(mech2))
    ' MsvAvChannelBindings layout, pinned against SSPI's own output for the
    ' same application data (20-byte gss_channel_bindings header + data).
    Dim cb()    As Byte
    cb = ChannelBindingsHashFromData(Concat(AsciiBytes("tls-server-end-point:"), HexDecode(Replace(Space$(32), " ", "A5"))))
    Check "channel bindings hash", HexEncode(cb) = "A884243FD97894019E16060E528B3F0C"
    ' SPNEGO token extraction: round trip, and no read before the buffer start
    ' (VB6 And does not short-circuit; this used to raise error 9).
    Dim tok()   As Byte
    Dim resp()  As Byte
    Dim hexText As String
    tok = HexDecode("4E544C4D53535000AABBCCDD")
    resp = SpnegoAuthEx(tok, NewBytes(0), 5)
    Check "spnego token roundtrip", HexEncode(SpnegoToken(resp)) = HexEncode(tok)
    Check "spnego token short buffer", ArrayLen(SpnegoToken(HexDecode("A1153013A0030A0101A10C060A2B06010401823702020A"))) = 0
    ' shape bit mask: [0] negState, [1] supportedMech, [3] mechListMIC
    hexText = HexEncode(SpnegoAuthEx(tok, NewBytes(0), 0))
    Check "spnego shape bare", InStr(hexText, "0A0100") = 0 And InStr(hexText, "060A2B06010401823702020A") = 0
    hexText = HexEncode(SpnegoAuthEx(tok, NewBytes(0), 5))
    Check "spnego shape negstate", InStr(hexText, "0A0100") > 0 And InStr(hexText, "060A2B06010401823702020A") > 0
    hexText = HexEncode(SpnegoAuthEx(tok, HexDecode("0102030405060708090A0B0C0D0E0F10"), 13))
    Check "spnego shape mic", InStr(hexText, "0102030405060708090A0B0C0D0E0F10") > 0
End Sub

'================================================
' TestPer
'================================================
Private Sub TestPer()
    Check "per len 0", HexEncode(PerLength(0)) = "00"
    Check "per len 127", HexEncode(PerLength(127)) = "7F"
    Check "per len 128", HexEncode(PerLength(128)) = "8180"
    Check "per len 314", HexEncode(PerLength(314)) = "82013A"
    Check "per len 328", HexEncode(PerLength(328)) = "820148"
    Check "per len 439", HexEncode(PerLength(439)) = "8201B7"
    Check "ber len 439", HexEncode(BerLength(439)) = "8201B7"
    Check "ber len 314", HexEncode(BerLength(314)) = "82013A"
    Check "ber len 127", HexEncode(BerLength(127)) = "7F"
    Dim b()   As Byte
    Dim pos   As Long
    b = HexDecode("81B7FF")
    pos = 0
    Check "per read long", PerReadLength(b, pos) = 439 And pos = 2
    b = HexDecode("7F00")
    pos = 0
    Check "per read short", PerReadLength(b, pos) = 127 And pos = 1
    Dim pdu() As Byte
    pdu = TpktX224(HexDecode("0401000100"))
    Check "tpkt+x224", HexEncode(pdu) = "0300000C02F0800401000100"
    ' MCS SendData: userData length is a PER determinant, not a 16-bit field.
    Check "mcs senddata framing", HexEncode(McsSendData(HexDecode("AABBCCDD"))) = "0300001202F08064000003EB7004AABBCCDD"
End Sub

'================================================
' TestBignum
'================================================
Private Sub TestBignum()
    Dim m()   As Byte
    Dim b()   As Byte
    Dim out() As Byte
    m = HexDecode("C7")                 ' 199
    b = HexDecode("03")
    out = RawRsaLe(m, 65537, b)
    Check "modexp 3^65537 mod 199", ArrayLen(out) = 256 And HexEncode(DerBytes(out, 0, 2)) = "8500"
    b = HexDecode("3412")               ' 0x1234 (little-endian)
    out = RawRsaLe(m, 65537, b)
    Check "modexp 0x1234^65537 mod 199", ArrayLen(out) = 256 And HexEncode(DerBytes(out, 0, 2)) = "0C00"
    Check "modexp selftest", RawRsaSelfTest()
    ' round trip with exponent 1 must return the base unchanged
    m = HexDecode("E1D2C3B4A5968778695A4B3C2D1E0F07")
    b = HexDecode("78563412")
    out = RawRsaLe(m, 1, b)
    Check "modexp exp1 16-byte", ArrayLen(out) = 256 And HexEncode(DerBytes(out, 0, 4)) = "78563412"
    m = HexDecode("E1D2C3B4A5968778695A4B3C2D1E0F07")
    b = HexDecode("78563412")
    out = RawRsaLe(m, 2, b)
    Check "modexp exp2 16-byte", ArrayLen(out) = 256 And HexEncode(DerBytes(out, 0, 8)) = "40D8F41DDC664B01"
    ' two-limb modulus with the real exponent
    m = HexDecode("F1234567")
    b = HexDecode("3412")
    out = RawRsaLe(m, 65537, b)
    Check "modexp 2-limb 65537", ArrayLen(out) = 256 And HexEncode(DerBytes(out, 0, 4)) = "A517BE0C"
End Sub

'================================================
' TestConcatAndDump
'================================================
Private Sub TestConcatAndDump()
    Dim a()   As Byte
    Dim b()   As Byte
    Dim c()   As Byte
    Dim big() As Byte
    Dim s     As String
    Dim dump  As String
    a = HexDecode("0102")
    b = HexDecode("0304")
    c = Concat(a, b)
    Check "concat length", (UBound(c) - LBound(c) + 1) = 4
    s = HexEncode(c)
    Check "concat bytes", s = "01020304"
    dump = HexDump(c)
    Check "hexdump header", InStr(1, dump, "0000") = 1
    Check "hexdump bytes", InStr(1, dump, "01 02 03 04") > 0
    big = HexDecode(String$(64, "A"))
    dump = HexDump(big, 16)
    Check "hexdump truncates", Len(dump) < 60
End Sub

' ------------------------------------------------------------------ bulk

'================================================
' TestBulk
'================================================
Private Sub TestBulk()
    Dim src()  As Byte
    Dim out()  As Byte
    Dim outLen As Long
    Dim report As String
    Dim ok     As Boolean
    Dim bits() As Byte
    Dim bitPos As Long
    Dim n      As Long
    Dim i      As Long
    Dim v      As Long
    Dim okAll  As Boolean
    Dim bsrc() As Byte
    Dim vals(0 To 4) As Long
    ' MS-RDPEGDI 3.1.8.2.2.1 example, packet 1: level-2 flush, raw literals.
    BulkReset
    src = HexDecode("16806162636465666768696A")
    ok = Rdp61Decompress(src, ArrayLen(src), out, outLen, 0, report)
    Check "rdp61 example 1", ok
    Check "rdp61 example 1 length", outLen = 10
    If outLen = 10 Then
        Check "rdp61 example 1 text", ToAscii(out, 0, 10) = "abcdefghij"
    End If
    ' Same example, packet 2, with level 2 uncompressed so the level-1
    ' match details are exercised directly.
    src = HexDecode("1100" & "0200" & "0900" & "0500" & "03000000" & _
                    "0400" & "0E00" & "00000000" & "6B6C6D6E6F75")
    ok = Rdp61Decompress(src, ArrayLen(src), out, outLen, 0, report)
    Check "rdp61 example 2", ok
    Check "rdp61 example 2 length", outLen = 19
    If outLen = 19 Then
        Check "rdp61 example 2 text", ToAscii(out, 0, 19) = "klmnodefghijklabcdu"
    End If
    ' MPPC literals: values below 0x80 are encoded as themselves.
    BulkReset
    src = AsciiBytes("ABCDEFGH")
    ok = MppcDecompress(src, 0, ArrayLen(src), out, outLen, PACKET_COMPRESSED Or 1, report)
    Check "mppc literals", ok And outLen = 8
    If outLen = 8 Then
        Check "mppc literal text", ToAscii(out, 0, 8) = "ABCDEFGH"
    End If
    ' MPPC match: "abc" + <offset 3, length 6> -> "abcabcabc".
    ReDim bits(0 To 8)
    bitPos = 0
    BitPut bits, bitPos, Asc("a"), 8
    BitPut bits, bitPos, Asc("b"), 8
    BitPut bits, bitPos, Asc("c"), 8
    BitPut bits, bitPos, 31, 5          ' copy-offset prefix 11111
    BitPut bits, bitPos, 3, 6           ' offset 3
    BitPut bits, bitPos, 2, 2           ' length prefix 10
    BitPut bits, bitPos, 2, 2           ' length 6 = 4 + 2
    n = (bitPos + 7) \ 8
    BulkReset
    ok = MppcDecompress(bits, 0, n, out, outLen, PACKET_COMPRESSED Or PACKET_FLUSHED Or 1, report)
    Check "mppc match", ok And outLen = 9
    If outLen = 9 Then
        Check "mppc match text", ToAscii(out, 0, 9) = "abcabcabc"
    End If
    ' Overlapping level-1 match: literals write 256 bytes, then two 8000-byte
    ' matches from history offset 0; the first overlaps and replicates.
    bsrc = NewBytes(2 + 2 + 16 + 256)
    bsrc(0) = &H5
    bsrc(1) = 0
    PutU16LE bsrc, 2, 2
    PutU16LE bsrc, 4, 8000
    PutU16LE bsrc, 6, 256
    PutU32LE bsrc, 8, 0
    PutU16LE bsrc, 12, 8000
    PutU16LE bsrc, 14, 8256
    PutU32LE bsrc, 16, 0
    For i = 0 To 255
        bsrc(20 + i) = i And &HFF
    Next i
    BulkReset
    ok = Rdp61Decompress(bsrc, ArrayLen(bsrc), out, outLen, 0, report)
    Check "rdp61 overlap", ok And outLen = 16256
    If outLen = 16256 Then
        okAll = True
        For i = 0 To outLen - 1
            If i < 8256 Then
                v = i And &HFF
            Else
                v = (i - 8256) And &HFF
            End If
            If out(i) <> v Then
                okAll = False
                Exit For
            End If
        Next i
        Check "rdp61 overlap bytes", okAll
    End If
    ' MPPC low literals across byte boundaries.
    ReDim src(0 To 299)
    For i = 0 To 299
        src(i) = i And &H7F
    Next i
    BulkReset
    ok = MppcDecompress(src, 0, 300, out, outLen, PACKET_COMPRESSED Or PACKET_FLUSHED Or 1, report)
    Check "mppc low literals long", ok And outLen = 300
    If outLen = 300 Then
        okAll = True
        For i = 0 To 299
            If out(i) <> (i And &H7F) Then
                okAll = False
                Exit For
            End If
        Next i
        Check "mppc low literals long bytes", okAll
    End If
    ' MPPC high literals: 10-bit tokens (10 + 7 value bits), unaligned.
    vals(0) = &H80
    vals(1) = &H81
    vals(2) = &HFF
    vals(3) = &H90
    vals(4) = &H80
    ReDim bits(0 To 0)
    bitPos = 0
    For i = 0 To 4
        BitPut bits, bitPos, 1, 1
        BitPut bits, bitPos, 0, 1
        BitPut bits, bitPos, vals(i) - &H80, 7
    Next i
    n = (bitPos + 7) \ 8
    BulkReset
    ok = MppcDecompress(bits, 0, n, out, outLen, PACKET_COMPRESSED Or PACKET_FLUSHED Or 1, report)
    Check "mppc high literals", ok And outLen = 5
    If outLen = 5 Then
        okAll = True
        For i = 0 To 4
            If (out(i) And &HFF) <> vals(i) Then okAll = False
        Next i
        Check "mppc high literals bytes", okAll
    End If
    ' MPPC long match crosses the 64K ring and grows the output buffer.
    ReDim bits(0 To 0)
    bitPos = 0
    BitPut bits, bitPos, Asc("a"), 8
    BitPut bits, bitPos, Asc("b"), 8
    BitPut bits, bitPos, Asc("c"), 8
    BitPut bits, bitPos, 31, 5
    BitPut bits, bitPos, 3, 6
    BitPut bits, bitPos, &H3FFF, 14
    BitPut bits, bitPos, 0, 1
    BitPut bits, bitPos, 32767, 15
    n = (bitPos + 7) \ 8
    BulkReset
    ok = MppcDecompress(bits, 0, n, out, outLen, PACKET_COMPRESSED Or PACKET_FLUSHED Or 1, report)
    Check "mppc wrap length", ok And outLen = 65538
    If outLen = 65538 Then
        okAll = True
        For i = 0 To outLen - 1
            Select Case i Mod 3
                Case 0
                    v = Asc("a")
                Case 1
                    v = Asc("b")
                Case Else
                    v = Asc("c")
            End Select
            If out(i) <> v Then
                okAll = False
                Exit For
            End If
        Next i
        Check "mppc wrap bytes", okAll
    End If
End Sub

'================================================
' BitPut
'================================================
Private Sub BitPut(ByRef b() As Byte, ByRef bitPos As Long, ByVal value As Long, ByVal count As Long)
    Dim mask As Long
    Dim i    As Long
    mask = 1
    For i = 1 To count - 1
        mask = mask * 2
    Next i
    For i = 1 To count
        If bitPos \ 8 >= ArrayLen(b) Then
            ReDim Preserve b(0 To bitPos \ 8 + 16)
        End If
        If (value And mask) <> 0 Then
            b(bitPos \ 8) = b(bitPos \ 8) Or CByte(2 ^ (7 - (bitPos Mod 8)))
        End If
        bitPos = bitPos + 1
        mask = mask \ 2
    Next i
End Sub

' ------------------------------------------------------------------ bitmap

'================================================
' TestBitmap
'================================================
Private Sub TestBitmap()
    Dim rle()  As Byte
    Dim upd()  As Byte
    Dim pdu()  As Byte
    Dim report As String
    Dim n      As Long
    Dim total  As Long
    Dim i      As Long
    FrameInit
    ' 4x2 16-bpp image, bottom-up.  Two REGULAR_COLOR_IMAGE runs of 4 pixels.
    ' Bottom row: red, green, blue, white.  Top row: black, red, green, blue.
    rle = HexDecode("84" & "00F8" & "E007" & "1F00" & "FFFF" & _
                    "84" & "0000" & "00F8" & "E007" & "1F00")
    n = 4 + 18 + ArrayLen(rle)
    upd = NewBytes(n)
    PutU16LE upd, 0, 1                  ' updateType = UPDATETYPE_BITMAP
    PutU16LE upd, 2, 1                  ' numberRectangles
    PutU16LE upd, 4, 0                  ' destLeft
    PutU16LE upd, 6, 0                  ' destTop
    PutU16LE upd, 8, 3                  ' destRight
    PutU16LE upd, 10, 1                 ' destBottom
    PutU16LE upd, 12, 4                 ' width
    PutU16LE upd, 14, 2                 ' height
    PutU16LE upd, 16, 16                ' bitsPerPixel
    PutU16LE upd, 18, BITMAP_COMPRESSION Or NO_BITMAP_COMPRESSION_HDR
    PutU16LE upd, 20, ArrayLen(rle)
    For i = 0 To ArrayLen(rle) - 1
        upd(22 + i) = rle(i)
    Next i
    total = 2 + 3 + n
    pdu = NewBytes(total)
    pdu(0) = 0                          ' fast-path action 0
    pdu(1) = total                      ' PER length (short form)
    pdu(2) = 1                          ' updateCode BITMAP, fragmentation SINGLE
    PutU16LE pdu, 3, n
    For i = 0 To n - 1
        pdu(5 + i) = upd(i)
    Next i
    Call HandleFastpathPdu(pdu, report)
    Check "bitmap frame ready", FrameReady()
    Check "bitmap rectangle count", FrameRectCount() = 1
    Check "bitmap pixel count", FramePixelCount() = 8
    Check "bitmap top black", FramePixel(0, 0) = 0
    Check "bitmap top red", FramePixel(1, 0) = &HFF0000
    Check "bitmap top green", FramePixel(2, 0) = &HFF00&
    Check "bitmap top blue", FramePixel(3, 0) = &HFF
    Check "bitmap bottom red", FramePixel(0, 1) = &HFF0000
    Check "bitmap bottom white", FramePixel(3, 1) = &HFFFFFF
    Check "frame incremental paint", FrameTestIncremental()
End Sub

' Reference blits for every bpp: the production path decodes a raw bitmap
' rectangle (partly off the left edge) and the result is compared with a buffer
' built here, pixel by pixel.  Any drift in BlitRect's conversion, clipping or
' bottom-up handling fails the checksum.

'================================================
' TestBitmapGolden
'================================================
Private Sub TestBitmapGolden()
    Dim bpps(0 To 4) As Long
    Dim i            As Long
    Dim oldW         As Long
    Dim oldH         As Long
    oldW = FrameWidth()
    oldH = FrameHeight()
    bpps(0) = 8
    bpps(1) = 15
    bpps(2) = 16
    bpps(3) = 24
    bpps(4) = 32
    For i = 0 To 4
        Check "bitmap golden " & bpps(i) & "bpp", GoldenBlit(bpps(i))
    Next i
    If oldW > 0 And oldH > 0 Then FrameResize oldW, oldH
End Sub

' Bitmap update variants: RLE scanline INSERT reset, padded source extents,
' malformed extents and cumulative tile coverage.

'================================================
' TestBitmapVariants
'================================================
Private Sub TestBitmapVariants()
    Dim src()  As Byte
    Dim pdu()  As Byte
    Dim report As String
    Dim i      As Long
    Dim oldW   As Long
    Dim oldH   As Long
    oldW = FrameWidth()
    oldH = FrameHeight()
    ' A background run ending the first scanline followed by a background run
    ' at the start of the next: the INSERT flag must be cleared at the line
    ' boundary.  4x2 8-bpp, two background runs of 4: all pixels stay black.
    FrameResize 4, 2
    FrameClear
    src = HexDecode("0404")
    pdu = RectBitmapPdu(0, 0, 4, 2, 4, 2, 8, BITMAP_COMPRESSION Or NO_BITMAP_COMPRESSION_HDR, src)
    HandleFastpathPdu pdu, report
    Check "rle scanline insert reset", FrameReady() And FramePixel(0, 0) = 0 And FramePixel(0, 1) = 0
    Check "rle scanline insert reset end", FramePixel(3, 1) = 0
    ' A padded source width (34 columns for a 32-column destination) must only
    ' paint the destination extent.
    FrameResize 128, 128
    FrameClear
    src = NewBytes(34 * 8 * 4)
    For i = 0 To ArrayLen(src) - 1
        src(i) = &HFF
    Next i
    pdu = RectBitmapPdu(0, 0, 32, 8, 34, 8, 32, 0, src)
    HandleFastpathPdu pdu, report
    Check "padded width dest pixel", FramePixel(31, 0) = &HFFFFFF
    Check "padded width clipped", FramePixel(32, 0) = 0
    Check "padded width clipped top", FramePixel(32, 7) = 0
    ' A destination wider than the source bitmap is malformed and not painted.
    FrameClear
    src = NewBytes(32 * 8 * 4)
    pdu = RectBitmapPdu(0, 0, 33, 8, 32, 8, 32, 0, src)
    HandleFastpathPdu pdu, report
    Check "bad extent rejected", Not FrameReady()
    ' Stitched updates: tiles complete from the union of partial rectangles.
    FrameResize 128, 128
    FrameClear
    Check "tile coverage initial", FrameTilesTotal() = 4 And FrameTilesSeen() = 0 And Not FrameComplete()
    src = NewBytes(32 * 64 * 4)
    pdu = RawBitmapPdu(32, 0, 0, 32, 64, src)
    HandleFastpathPdu pdu, report
    Check "tile coverage half", FrameTilesSeen() = 0 And Not FrameComplete()
    pdu = RawBitmapPdu(32, 32, 0, 32, 64, src)
    HandleFastpathPdu pdu, report
    Check "tile coverage stitched tile", FrameTilesSeen() = 1 And Not FrameComplete()
    pdu = RawBitmapPdu(32, 64, 0, 32, 64, src)
    HandleFastpathPdu pdu, report
    pdu = RawBitmapPdu(32, 96, 0, 32, 64, src)
    HandleFastpathPdu pdu, report
    pdu = RawBitmapPdu(32, 0, 64, 32, 64, src)
    HandleFastpathPdu pdu, report
    pdu = RawBitmapPdu(32, 32, 64, 32, 64, src)
    HandleFastpathPdu pdu, report
    pdu = RawBitmapPdu(32, 64, 64, 32, 64, src)
    HandleFastpathPdu pdu, report
    pdu = RawBitmapPdu(32, 96, 64, 32, 64, src)
    HandleFastpathPdu pdu, report
    Check "tile coverage stitched complete", FrameTilesSeen() = 4 And FrameComplete()
    FrameClear
    Check "tile coverage cleared", FrameTilesSeen() = 0 And Not FrameComplete()
    If oldW > 0 And oldH > 0 Then FrameResize oldW, oldH
End Sub

'================================================
' GoldenBlit
'================================================
Private Function GoldenBlit(ByVal bpp As Long) As Boolean
    Dim fw       As Long
    Dim fh       As Long
    Dim w        As Long
    Dim h        As Long
    Dim left     As Long
    Dim top      As Long
    Dim bytesPer As Long
    Dim src()    As Byte
    Dim pdu()    As Byte
    Dim report   As String
    Dim ref()    As Byte
    Dim x        As Long
    Dim y        As Long
    Dim k        As Long
    Dim sx       As Long
    Dim sy       As Long
    Dim s        As Long
    Dim d        As Long
    Dim p        As Long
    Dim r        As Long
    Dim g        As Long
    Dim b        As Long
    Dim seed     As Long
    fw = 37
    fh = 23
    w = 29
    h = 17
    left = -5
    top = 3
    seed = 41 + bpp
    bytesPer = (bpp + 7) \ 8
    If bpp = 15 Then bytesPer = 2
    FrameResize fw, fh
    FrameClear
    ' Source in wire order: row 0 is the bottom row of the rectangle.
    src = NewBytes(w * h * bytesPer)
    For y = 0 To h - 1
        For x = 0 To w - 1
            For k = 0 To bytesPer - 1
                src((y * w + x) * bytesPer + k) = (x * 7 + y * 13 + seed + k * 37) And &HFF
            Next k
        Next x
    Next y
    pdu = RawBitmapPdu(bpp, left, top, w, h, src)
    HandleFastpathPdu pdu, report
    ' Reference: same rectangle, same clipping, independent conversion.
    ref = NewBytes(fw * fh * 4)
    For y = 0 To h - 1
        For x = 0 To w - 1
            sx = left + x
            sy = top + y
            If sx >= 0 And sy >= 0 And sx < fw And sy < fh Then
                s = ((h - 1 - (sy - top)) * w + (sx - left)) * bytesPer
                d = (sy * fw + sx) * 4
                Select Case bpp
                    Case 15
                        p = (src(s) + src(s + 1) * &H100&) And &H7FFF&
                        r = (p \ &H400&) And &H1F
                        g = (p \ &H20&) And &H1F
                        b = p And &H1F
                        ref(d) = (b * &H8&) Or (b \ &H4&)
                        ref(d + 1) = (g * &H8&) Or (g \ &H4&)
                        ref(d + 2) = (r * &H8&) Or (r \ &H4&)
                        ref(d + 3) = 255
                    Case 16
                        p = src(s) + src(s + 1) * &H100&
                        r = (p \ &H800&) And &H1F
                        g = (p \ &H20&) And &H3F
                        b = p And &H1F
                        ref(d) = (b * &H8&) Or (b \ &H4&)
                        ref(d + 1) = (g * &H4&) Or (g \ &H10&)
                        ref(d + 2) = (r * &H8&) Or (r \ &H4&)
                        ref(d + 3) = 255
                    Case 24
                        ref(d) = src(s)
                        ref(d + 1) = src(s + 1)
                        ref(d + 2) = src(s + 2)
                        ref(d + 3) = 255
                    Case 32
                        ref(d) = src(s)
                        ref(d + 1) = src(s + 1)
                        ref(d + 2) = src(s + 2)
                        ref(d + 3) = src(s + 3)
                    Case Else
                        ref(d) = src(s)
                        ref(d + 1) = src(s)
                        ref(d + 2) = src(s)
                        ref(d + 3) = 255
                End Select
            End If
        Next x
    Next y
    GoldenBlit = SameFrame(ref)
    If Not GoldenBlit Then
        AppendLog "FAIL bitmap golden detail " & bpp & "bpp: " & GoldenMismatch(ref) & _
                  " | " & Replace(Trim$(report), vbCrLf, " / ")
    End If
End Function

' Byte-for-byte comparison against a reference BGRA buffer.

'================================================
' SameFrame
'================================================
Private Function SameFrame(ByRef ref() As Byte) As Boolean
    Dim i As Long
    Dim n As Long
    n = FrameWidth() * FrameHeight() * 4
    If ArrayLen(ref) < n Then Exit Function
    For i = 0 To n - 1
        If (FrameByte(i) And &HFF) <> (ref(i) And &HFF) Then Exit Function
    Next i
    SameFrame = True
End Function

' First differing pixel, for a readable failure line.

'================================================
' GoldenMismatch
'================================================
Private Function GoldenMismatch(ByRef ref() As Byte) As String
    Dim x As Long
    Dim y As Long
    Dim o As Long
    For y = 0 To FrameHeight() - 1
        For x = 0 To FrameWidth() - 1
            o = (y * FrameWidth() + x) * 4
            If (FrameByte(o) And &HFF) <> (ref(o) And &HFF) Or (FrameByte(o + 1) And &HFF) <> (ref(o + 1) And &HFF) Or (FrameByte(o + 2) And &HFF) <> (ref(o + 2) And &HFF) Then
                GoldenMismatch = "at " & x & "," & y & " got " & Hex$(FrameByte(o)) & Hex$(FrameByte(o + 1)) & Hex$(FrameByte(o + 2)) & " want " & Hex$(ref(o)) & Hex$(ref(o + 1)) & Hex$(ref(o + 2))
                Exit Function
            End If
        Next x
    Next y
    GoldenMismatch = "no differing pixel"
End Function

' One-rectangle uncompressed bitmap update wrapped in a fast-path PDU.

'================================================
' RawBitmapPdu
'================================================
Private Function RawBitmapPdu(ByVal bpp As Long, ByVal left As Long, ByVal top As Long, ByVal w As Long, ByVal h As Long, ByRef src() As Byte) As Byte()
    Dim upd() As Byte
    Dim pdu() As Byte
    Dim sn    As Long
    Dim n     As Long
    Dim total As Long
    Dim i     As Long
    sn = ArrayLen(src)
    n = 4 + 18 + sn
    upd = NewBytes(n)
    PutU16LE upd, 0, 1
    PutU16LE upd, 2, 1
    PutI16LE upd, 4, left
    PutI16LE upd, 6, top
    PutI16LE upd, 8, left + w - 1
    PutI16LE upd, 10, top + h - 1
    PutU16LE upd, 12, w
    PutU16LE upd, 14, h
    PutU16LE upd, 16, bpp
    PutU16LE upd, 18, 0                      ' uncompressed
    PutU16LE upd, 20, sn
    For i = 0 To sn - 1
        upd(22 + i) = src(i)
    Next i
    total = 1 + 2 + 1 + 2 + n                ' action + PER length + update + size
    pdu = NewBytes(total)
    pdu(0) = 0
    pdu(1) = &H80 Or ((total \ 256) And &H3F)
    pdu(2) = total And &HFF
    pdu(3) = 1                               ' UPDATETYPE_BITMAP, single fragment
    PutU16LE pdu, 4, n
    For i = 0 To n - 1
        pdu(6 + i) = upd(i)
    Next i
    RawBitmapPdu = pdu
End Function

' One-rectangle bitmap update wrapped in a fast-path PDU with explicit source
' and destination extents (for padded or malformed-rectangle tests).

'================================================
' RectBitmapPdu
'================================================
Private Function RectBitmapPdu(ByVal left As Long, ByVal top As Long, ByVal dw As Long, ByVal dh As Long, ByVal sw As Long, ByVal sh As Long, ByVal bpp As Long, ByVal flags As Long, ByRef data() As Byte) As Byte()
    Dim upd() As Byte
    Dim pdu() As Byte
    Dim sn    As Long
    Dim n     As Long
    Dim total As Long
    Dim i     As Long
    sn = ArrayLen(data)
    n = 4 + 18 + sn
    upd = NewBytes(n)
    PutU16LE upd, 0, 1
    PutU16LE upd, 2, 1
    PutI16LE upd, 4, left
    PutI16LE upd, 6, top
    PutI16LE upd, 8, left + dw - 1
    PutI16LE upd, 10, top + dh - 1
    PutU16LE upd, 12, sw
    PutU16LE upd, 14, sh
    PutU16LE upd, 16, bpp
    PutU16LE upd, 18, flags
    PutU16LE upd, 20, sn
    For i = 0 To sn - 1
        upd(22 + i) = data(i)
    Next i
    total = 1 + 2 + 1 + 2 + n
    pdu = NewBytes(total)
    pdu(0) = 0
    pdu(1) = &H80 Or ((total \ 256) And &H3F)
    pdu(2) = total And &HFF
    pdu(3) = 1
    PutU16LE pdu, 4, n
    For i = 0 To n - 1
        pdu(6 + i) = upd(i)
    Next i
    RectBitmapPdu = pdu
End Function

' Two's-complement 16-bit write; PutU16LE truncates negative Longs toward zero.

'================================================
' PutI16LE
'================================================
Private Sub PutI16LE(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    If v < 0 Then v = v + 65536
    PutU16LE b, off, v
End Sub

' ------------------------------------------------------------------ input encoding

' A wheel event carries its rotation in pointerFlags bits 0-8 (9-bit two's
' complement); xPos/yPos are ignored by the server.  Sending the rotation in
' xPos made wheel-up rotate by 0 and wheel-down by -256.

'================================================
' TestWheel
'================================================
Private Sub TestWheel()
    Check "wheel up flags", WheelFlags(120) = &H278&
    Check "wheel down flags", WheelFlags(-120) = &H388&
    Check "wheel up double", WheelFlags(240) = &H2F0&
    Check "wheel down double", WheelFlags(-240) = &H310&
End Sub

' ------------------------------------------------------------------ frame geometry
' FrameImageRect decides where the scaled frame lands inside the canvas; mouse
' mapping depends on the same rectangle, so the letterbox maths is tested here.

'================================================
' TestFrameGeom
'================================================
Private Sub TestFrameGeom()
    Dim dx     As Long
    Dim dy     As Long
    Dim dw     As Long
    Dim dh     As Long
    Dim oldW   As Long
    Dim oldH   As Long
    Dim oldFit As Boolean
    Dim rfb()  As Byte
    oldW = FrameWidth()
    oldH = FrameHeight()
    oldFit = FrameFit()
    FrameResize 1024, 768
    FrameSetFit True
    ' The full refresh requested after a resize must cover the new desktop, not
    ' the geometry the session was opened with.
    rfb = RefreshRectBody()
    Check "refresh rect follows frame", (U16LE(rfb, 4) = 0) And (U16LE(rfb, 6) = 0) And (U16LE(rfb, 8) = 1023) And (U16LE(rfb, 10) = 767)
    FrameImageRect 800, 800, dx, dy, dw, dh
    Check "frame fit letterbox size", (dw = 800 And dh = 600)
    Check "frame fit letterbox offset", (dx = 0 And dy = 100)
    FrameImageRect 512, 384, dx, dy, dw, dh
    Check "frame fit exact", (dx = 0 And dy = 0 And dw = 512 And dh = 384)
    FrameImageRect 2048, 1536, dx, dy, dw, dh
    Check "frame fit upscale", (dx = 0 And dy = 0 And dw = 2048 And dh = 1536)
    FrameImageRect 100, 100, dx, dy, dw, dh
    Check "frame fit small", (dw = 100 And dy = 12)
    FrameSetFit False
    FrameImageRect 300, 200, dx, dy, dw, dh
    Check "frame 1:1", (dx = 0 And dy = 0 And dw = 1024 And dh = 768)
    ' Panning: the viewport shows a window into the 1:1 frame.
    FrameSetPan 120, 40
    FrameImageRect 800, 600, dx, dy, dw, dh
    Check "frame pan offset", (dx = -120 And dy = -40 And dw = 1024 And dh = 768)
    FrameClampPan 800, 600
    Check "frame pan clamp", (FramePanX() = 120 And FramePanY() = 40)
    FrameSetPan 5000, 5000
    FrameClampPan 800, 600
    Check "frame pan clamp max", (FramePanX() = 224 And FramePanY() = 168)
    FrameSetPan -5, -5
    FrameClampPan 800, 600
    Check "frame pan clamp min", (FramePanX() = 0 And FramePanY() = 0)
    ' Fit mode ignores the pan.
    FrameSetPan 200, 100
    FrameSetFit True
    FrameClampPan 800, 600
    FrameImageRect 800, 800, dx, dy, dw, dh
    Check "frame fit ignores pan", (dx = 0 And dy = 100 And dw = 800 And dh = 600)
    FrameSetPan 0, 0
    FrameSetFit oldFit
    If oldW > 0 And oldH > 0 Then FrameResize oldW, oldH
End Sub

' ------------------------------------------------------------------ connect dialog

' The dialog builds its labels at run time; a caption with punctuation used to
' produce an illegal control name ("lblTimeout(s)"), so Form_Load aborted after
' the second label.  Loading the form here covers that whole path.

'================================================
' TestConnectDialog
'================================================
Private Sub TestConnectDialog()
    Dim f   As frmConnect
    Dim cap As String
    On Error GoTo failed
    ' Speed and clipboard now live on the Advanced page; the connect dialog
    ' keeps only the address, credentials, size and window options.
    gClipBitmap = False
    gFullScreen = True
    gResizeRemote = False
    gConnType = 3
    Set f = New frmConnect
    Load f
    Check "connect dialog labels", (f.Controls.Count >= 20)
    Check "connect dialog bit depths", (f.cboBpp.ListCount = 3)
    Check "connect dialog session boxes", (f.chkFullScreen.value = 1) And (f.chkDynResize.value = 0)
    gClipBitmap = True
    gFullScreen = False
    gResizeRemote = True
    gConnType = 6
    ' The control name must be alphanumeric: derived naively from the caption it
    ' would be "lblTimeout(s)", which some VB6 builds reject outright (50132).
    cap = f.Controls("lblTimeouts").Caption
    Check "connect dialog timeout label", (cap = "Timeout (s)")
    Unload f
    Set f = Nothing
    Exit Sub
failed:
    Check "connect dialog loaded (error " & Err.Number & ")", False
    On Error Resume Next
    gClipBitmap = True
    gFullScreen = False
    gResizeRemote = True
    gConnType = 6
    Unload f
    Set f = Nothing
End Sub

' ------------------------------------------------------------------ depth negotiation

'================================================
' TestDepthNegotiation
'================================================
Private Sub TestDepthNegotiation()
    Dim ob      As Long
    Dim oct     As Long
    Dim oar     As Boolean
    Dim ona     As Boolean
    Dim obw     As Boolean
    Dim badCaps As Variant
    Dim v       As Variant
    Dim i       As Long
    ob = gBpp
    oct = gConnType
    oar = gAutoReconnect
    ona = gNetworkAutoDetect
    obw = gBandwidthAutoDetect
    gNetworkAutoDetect = True
    gBandwidthAutoDetect = True
    gConnType = 6
    On Error GoTo failed
    ' 16 bpp: exact Core Data values and Bitmap preferred depth.
    gBpp = 16
    Check "depth 16 core", (RequestedBpp() = 16) And (McsTestCoreU16(8) = &HCA03) And (McsTestCoreU16(128) = &HCA03) And (McsTestCoreU16(136) = 16) And (McsTestCoreU16(138) = &H2) And (McsTestCoreU16(140) = &H29)
    Check "depth 16 bitmap cap", SessionTestClientBitmapBpp() = 16
    gBpp = 24
    Check "depth 24 core", (RequestedBpp() = 24) And (McsTestCoreU16(8) = &HCA04) And (McsTestCoreU16(128) = &HCA04) And (McsTestCoreU16(136) = 24) And (McsTestCoreU16(138) = &H1) And (McsTestCoreU16(140) = &H29)
    Check "depth 24 bitmap cap", SessionTestClientBitmapBpp() = 24
    gBpp = 32
    Check "depth 32 core", (RequestedBpp() = 32) And (McsTestCoreU16(8) = &HCA04) And (McsTestCoreU16(128) = &HCA04) And (McsTestCoreU16(136) = 24) And (McsTestCoreU16(138) = &H8) And (McsTestCoreU16(140) = &H2B)
    Check "depth 32 bitmap cap", SessionTestClientBitmapBpp() = 32
    ' Depths the server refuses or silently upgrades fall back to 32.
    gBpp = 8
    Check "depth invalid fallback", (RequestedBpp() = 32) And (SessionTestClientBitmapBpp() = 32)
    gBpp = 15
    Check "depth 15 dropped", RequestedBpp() = 32
    ' Capability sets with no decoder must not be advertised.
    badCaps = Array(10, 12, 14, 15, 16, 17, 19, 21, 24, 28)
    For i = 0 To UBound(badCaps)
        v = badCaps(i)
        Check "cap absent " & CStr(v), SessionTestClientCapCount(CLng(v)) = 0
    Next i
    Check "cap present general", SessionTestClientCapCount(1) > 0
    Check "cap present bitmap", SessionTestClientCapCount(2) > 0
    Check "cap present pointer", SessionTestClientCapCount(8) > 0
    Check "cap present multifrag", SessionTestClientCapCount(26) > 0
    Check "cap present large pointer", SessionTestClientCapCount(27) > 0
    ' General capability extraFlags: autoreconnect flag follows the option.
    gAutoReconnect = True
    Check "cap autoreconnect on", SessionTestClientExtraFlags() = &H40D
    gAutoReconnect = False
    Check "cap autoreconnect off", SessionTestClientExtraFlags() = &H405
    gAutoReconnect = oar
    ' Selected protocol from X.224 is echoed into CS_CORE.
    McsSetSelectedProtocol 1
    Check "core selected protocol ssl", (McsTestCoreByte(208) = 1) And (McsTestCoreByte(209) = 0)
    McsSetSelectedProtocol 2
    Check "core selected protocol hybrid", (McsTestCoreByte(208) = 2) And (McsTestCoreByte(209) = 0)
    ' Fixed speeds do not advertise NETCHAR support; connection type 7 does
    ' only while both auto-detect options are enabled.
    gConnType = 7
    Check "conn type autodetect", (ConnTypeByte() = 7) And (McsTestCoreByte(206) = 7) And ((McsTestCoreU16(140) And &H80) <> 0)
    gNetworkAutoDetect = False
    Check "conn type autodetect off falls back", (ConnTypeByte() = 6) And (McsTestCoreByte(206) = 6) And ((McsTestCoreU16(140) And &H80) = 0)
    gNetworkAutoDetect = True
    gBandwidthAutoDetect = False
    Check "conn type bandwidth off falls back", (ConnTypeByte() = 6) And (McsTestCoreByte(206) = 6) And ((McsTestCoreU16(140) And &H80) = 0)
    gBandwidthAutoDetect = True
    gConnType = 3
    Check "conn type concrete", (ConnTypeByte() = 3) And (McsTestCoreByte(206) = 3)
    gBpp = ob
    gConnType = oct
    gAutoReconnect = oar
    gNetworkAutoDetect = ona
    gBandwidthAutoDetect = obw
    Exit Sub
failed:
    Check "depth negotiation test (error " & Err.Number & ")", False
    gBpp = ob
    gConnType = oct
    gAutoReconnect = oar
    gNetworkAutoDetect = ona
    gBandwidthAutoDetect = obw
End Sub

' ------------------------------------------------------------------ network features

' Covers the message channel block, auto-detect request/response messages and
' slow-path bulk decompression.

'================================================
' TestNetworkFeatures
'================================================
Private Sub TestNetworkFeatures()
    Dim ona   As Boolean
    Dim obw   As Boolean
    Dim ocmp  As Boolean
    Dim oct   As Long
    Dim h()   As Byte
    Dim comp() As Byte
    Dim pdu() As Byte
    Dim res   As String
    ona = gNetworkAutoDetect
    obw = gBandwidthAutoDetect
    ocmp = gCompression
    oct = gConnType
    On Error GoTo failed
    gNetworkAutoDetect = True
    gBandwidthAutoDetect = True
    gConnType = 7
    McsSetExtendedData True
    Check "mcs msg channel block", McsTestHasMsgChannel()
    gConnType = 6
    Check "mcs msg channel fixed speed off", Not McsTestHasMsgChannel()
    gConnType = 7
    gNetworkAutoDetect = False
    Check "mcs msg channel off", Not McsTestHasMsgChannel()
    gNetworkAutoDetect = True
    McsSetExtendedData False
    Check "mcs msg channel needs extended data", Not McsTestHasMsgChannel()
    Check "autodetect rtt response", SessionTestAutoDetect("060034120100") = "060134120000"
    Check "autodetect rtt connecttime", SessionTestAutoDetect("060034120110") = "060134120000"
    Check "autodetect bw start", SessionTestAutoDetect("060034121410") = ""
    Check "autodetect bw payload", SessionTestAutoDetect("0800351202000400DEADBEEF") = ""
    res = SessionTestAutoDetect("080036122B000400AABBCCDD")
    Check "autodetect bw stop", (Len(res) = 28) And (Left$(res, 12) = "0E0136120300") And (Right$(res, 8) = "18000000")
    Check "autodetect bw continuous start", SessionTestAutoDetect("060037121400") = ""
    res = SessionTestAutoDetect("060038122904")
    Check "autodetect bw continuous stop", (Len(res) = 28) And (Left$(res, 12) = "0E0138120B00") And (Right$(res, 8) = "00000000")
    ' A cliprdr chunk whose total message length has the SEC_AUTODETECT_REQ
    ' and SEC_ENCRYPT bits must stay on the clipboard path, not be decrypted
    ' with an empty RDP key (which caused error 9 and froze the GUI timer).
    McsTestSetChannels 1002, 1006
    pdu = HexDecode("0300065702F08068000103EEF0864808B00000010000000500010000B000002800000074000000780000000100180000")
    Check "autodetect ignores clip channel", Not SessionTestTryAutoDetect(pdu)
    ' The same flags on the explicit message channel are still recognized.
    McsTestSetChannels 1002, 1002
    pdu = HexDecode("0300001802F08068000103EAF00A00100000060034129999")
    Check "autodetect message channel", SessionTestTryAutoDetect(pdu)
    McsTestSetChannels 0, 0
    ' Slow-path Share Data PDU compressed with RDP 6.1 raw literals.
    h = NewBytes(18)
    PutU16LE h, 0, 30
    PutU16LE h, 2, &H17
    PutU16LE h, 4, 0
    PutU32LE h, 6, 0
    h(10) = 0
    h(11) = 1
    PutU16LE h, 12, 14
    h(14) = 2
    h(15) = &H23
    PutU16LE h, 16, 30
    comp = HexDecode("16806162636465666768696A")
    pdu = Concat(h, comp)
    res = SessionTestDecompressSlow(HexEncode(pdu))
    Check "slow path rdp61 decompress", res = "1C001700" & "0000" & "00000000" & "00" & "01" & "0E00" & "02" & "00" & "0000" & "6162636465666768696A"
    McsSetExtendedData False
    gNetworkAutoDetect = ona
    gBandwidthAutoDetect = obw
    gCompression = ocmp
    gConnType = oct
    Exit Sub
failed:
    Check "network features test (error " & Err.Number & ")", False
    McsSetExtendedData False
    gNetworkAutoDetect = ona
    gBandwidthAutoDetect = obw
    gCompression = ocmp
    gConnType = oct
End Sub

' ------------------------------------------------------------------ auto-reconnect

'================================================
' TestAutoReconnect
'================================================
Private Sub TestAutoReconnect()
    Dim server(0 To 27) As Byte
    Dim client()        As Byte
    Dim pdu(0 To 63)    As Byte
    Dim errPdu(0 To 31) As Byte
    Dim info()          As Byte
    Dim i               As Long
    Dim hexOut          As String
    On Error GoTo failed
    ' Server packet layout from the live host: cbLen=28, version=1, logonId,
    ' 16-byte random.  HMAC-MD5(key=random bytes 0..15, data=32 zero bytes)
    ' has the known verifier B639C8731638618B707972AA6E96CF90.
    PutU32LE server, 0, 28
    PutU32LE server, 4, 1
    PutU32LE server, 8, &H11223344
    For i = 0 To 15
        server(12 + i) = i
    Next i
    client = RdpSecMakeArCookie(server)
    Check "ar cookie length", ArrayLen(client) = 28
    Check "ar cookie header", (U32LE(client, 0) = 28) And (U32LE(client, 4) = 1) And (U32LE(client, 8) = &H11223344)
    hexOut = HexEncode(DerBytes(client, 12, 16))
    Check "ar cookie verifier", StrComp(hexOut, "B639C8731638618B707972AA6E96CF90", vbTextCompare) = 0
    Check "ar cookie extended info size", RdpSecTestExtLenWithArCookie(server) = 300
    Check "ar cookie bad input", ArrayLen(RdpSecMakeArCookie(NewBytes(10))) = 0
    ' TS_INFO_PACKET string lengths exclude the mandatory null terminator, so
    ' Extended Info starts at the same offset the server expects.
    info = RdpSecInfoPayload("", "TestUser", "Pass1", "", "")
    Check "info string lengths exclude null", (U16LE(info, 8) = 0) And (U16LE(info, 10) = 16) And (U16LE(info, 12) = 10) And (U16LE(info, 14) = 0) And (U16LE(info, 16) = 0)
    Check "info string terminators", (info(18) = 0) And (info(19) = 0) And (info(36) = 0) And (info(37) = 0) And (info(48) = 0) And (info(49) = 0) And (info(50) = 0) And (info(51) = 0) And (info(52) = 0) And (info(53) = 0)
    Check "info extended offset", (ArrayLen(info) = 348) And (U16LE(info, 54) = 2) And (U16LE(info, 56) = 20) And (info(58) = Asc("1"))
    ' Synthetic Save Session Info (type 3) with the server cookie field.
    PutU32LE pdu, 18, 3                 ' infoType = INFOTYPE_LOGON_EXTENDED_INFO
    PutU16LE pdu, 22, 38                ' Length
    PutU32LE pdu, 24, 1                 ' LOGON_EX_AUTORECONNECTCOOKIE
    PutU32LE pdu, 28, 28                ' cbFieldData
    For i = 0 To 27
        pdu(32 + i) = server(i)
    Next i
    SessionClearReconnect
    Check "ar parse cookie", SessionTestSaveInfo(pdu, 0) = 28
    Check "ar parse logonid", (SessionTestCookieByte(8) = &H44) And (SessionTestCookieByte(9) = &H33) And (SessionTestCookieByte(10) = &H22) And (SessionTestCookieByte(11) = &H11)
    Check "ar can reconnect", SessionCanAutoReconnect()
    Check "ar parse wrong type ignored", SessionTestSaveInfo(pdu, 0) = 28
    PutU32LE pdu, 18, 1
    SessionClearReconnect
    Check "ar parse type1 no cookie", SessionTestSaveInfo(pdu, 0) = 0
    Check "ar none cannot reconnect", Not SessionCanAutoReconnect()
    ' Set Error Info (0x2F) carries the error code at pl+18.  ERRINFO_NONE
    ' (0) is harmless; any real error is the server ending the session, so a
    ' stored cookie must be invalidated rather than retried in a loop.
    PutU32LE pdu, 18, 3
    Check "ar reload cookie", SessionTestSaveInfo(pdu, 0) = 28
    PutU32LE errPdu, 18, &H111F
    Check "ar errorinfo bad cookie fails", SessionTestErrorInfo(errPdu, 0) = 2
    Check "ar errorinfo clears cookie", (Not SessionHasReconnectCookie()) And (Not SessionCanAutoReconnect())
    Check "ar errorinfo text", InStr(1, SessionLastError(), "invalid auto-reconnect cookie length", vbTextCompare) > 0
    SessionClearReconnect
    Check "ar reload cookie 2", SessionTestSaveInfo(pdu, 0) = 28
    PutU32LE errPdu, 18, 0
    errPdu(17) = &H1F                 ' old misread offset must be ignored
    Check "ar errorinfo none keeps cookie", SessionTestErrorInfo(errPdu, 0) = 1
    PutU32LE errPdu, 18, 5
    Check "ar errorinfo takeover fails", SessionTestErrorInfo(errPdu, 0) = 2
    Check "ar errorinfo takeover text", InStr(1, SessionLastError(), "another connection", vbTextCompare) > 0
    SessionClearReconnect
    ' A takeover error during the reconnect handshake means the old connection
    ' is still active; keep the cookie and retry instead of ending the session.
    Check "ar reload cookie 3", SessionTestSaveInfo(pdu, 0) = 28
    SessionTestSetReconnectVerify True
    PutU32LE errPdu, 18, 5
    Check "ar reconnect takeover retries", SessionTestErrorInfo(errPdu, 0) = 1
    Check "ar reconnect keeps verify", SessionReconnectVerifying()
    Check "ar reconnect takeover retry text", InStr(1, SessionLastError(), "previous connection", vbTextCompare) > 0
    SessionTestSetReconnectVerify False
    SessionClearReconnect
    Exit Sub
failed:
    Check "auto reconnect unit test (error " & Err.Number & ")", False
    SessionClearReconnect
End Sub

' ------------------------------------------------------------------ rdpdr paths

'================================================
' TestRdpdrPaths
'================================================
Private Sub TestRdpdrPaths()
    Dim root As String
    Dim ir   As Boolean
    Dim s    As String
    On Error GoTo failed
    root = TempDirW() & "\rdpdr-root-selftest"
    s = RdpdrTestPath(root, "\sub\file.txt", False, ir)
    Check "rdpdr path relative", (Not ir) And (StrComp(s, root & "\sub\file.txt", vbTextCompare) = 0)
    s = RdpdrTestPath(root, "\", False, ir)
    Check "rdpdr path root", ir And (StrComp(s, root, vbTextCompare) = 0)
    Check "rdpdr path dotdot rejected", RdpdrTestPath(root, "\..\escape.txt", False, ir) = ""
    Check "rdpdr path nested dotdot rejected", RdpdrTestPath(root, "\sub\..\..\escape.txt", False, ir) = ""
    Check "rdpdr path colon rejected", RdpdrTestPath(root, "\foo:bar", False, ir) = ""
    Check "rdpdr path wildcard rejected", RdpdrTestPath(root, "\*", False, ir) = ""
    Check "rdpdr path trailing dot rejected", RdpdrTestPath(root, "\sub\file.", False, ir) = ""
    Check "rdpdr path dotdot-space rejected", RdpdrTestPath(root, "\.. \escape.txt", False, ir) = ""
    Check "rdpdr path device name rejected", RdpdrTestPath(root, "\NUL", False, ir) = ""
    Check "rdpdr path com device rejected", RdpdrTestPath(root, "\COM1.txt", False, ir) = ""
    s = RdpdrTestPath(root, "\*", True, ir)
    Check "rdpdr path wildcard for dir", StrComp(s, root & "\*", vbTextCompare) = 0
    Exit Sub
failed:
    Check "rdpdr path test (error " & Err.Number & ")", False
End Sub

' ------------------------------------------------------------------ rdpdr transfer

'================================================
' RdpdrReferenceFrames
'================================================
Private Function RdpdrReferenceFrames(ByRef body() As Byte) As Byte()
    Dim out()   As Byte
    Dim chunk() As Byte
    Dim framed() As Byte
    Dim off     As Long
    Dim take    As Long
    Dim n       As Long
    Dim flags   As Long
    n = ArrayLen(body)
    off = 0
    Do While off < n
        take = n - off
        If take > 1592 Then take = 1592
        flags = 0
        If off = 0 Then flags = flags Or 1
        If off + take >= n Then flags = flags Or 2
        chunk = NewBytes(8 + take)
        PutU32LE chunk, 0, n
        PutU32LE chunk, 4, flags
        CopyMemory VarPtr(chunk(8)), VarPtr(body(off)), take
        framed = McsSendDataTo(McsRdpdrChannel(), chunk)
        out = Concat(out, framed)
        off = off + take
    Loop
    RdpdrReferenceFrames = out
End Function

'================================================
' TestRdpdrTransfer
'================================================
Private Sub TestRdpdrTransfer()
    Dim body()  As Byte
    Dim hdr()   As Byte
    Dim data()  As Byte
    Dim joined() As Byte
    Dim expect() As Byte
    Dim cap     As String
    Dim i       As Long
    body = NewBytes(4000)
    For i = 0 To 3999
        body(i) = (i * 13 + 5) And &HFF
    Next i
    RdpdrTestBeginCapture
    RdpdrTestSend body
    cap = RdpdrTestEndCapture()
    expect = RdpdrReferenceFrames(body)
    Check "rdpdr frame multi", cap = HexEncode(expect)
    Check "rdpdr rx multi", RdpdrTestRx(HexEncode(body), 1592) = HexEncode(body)
    Check "rdpdr rx small chunks", RdpdrTestRx(HexEncode(body), 333) = HexEncode(body)
    hdr = NewBytes(20)
    For i = 0 To 19
        hdr(i) = (i * 3 + 1) And &HFF
    Next i
    data = NewBytes(3500)
    For i = 0 To 3499
        data(i) = (i * 11 + 7) And &HFF
    Next i
    joined = Concat(hdr, data)
    RdpdrTestBeginCapture
    RdpdrTestSendParts hdr, 20, data, 3500
    cap = RdpdrTestEndCapture()
    expect = RdpdrReferenceFrames(joined)
    Check "rdpdr frame parts", cap = HexEncode(expect)
End Sub

' ------------------------------------------------------------------ planar

'================================================
' TestPlanar
'================================================
Private Sub TestPlanar()
    Dim hexText As String
    Dim src()   As Byte
    Dim out()   As Byte
    Dim outLen  As Long
    Dim report  As String
    Dim ok      As Boolean
    Dim plane   As Long
    Dim row     As Long
    Dim first   As String
    Dim i       As Long
    ' 4x4, CLL=3, RLE, no alpha.  Y=128, Co=Cg=4 after the CLL shift.
    hexText = "33"
    For plane = 0 To 2
        If plane = 0 Then first = "80" Else first = "01"
        hexText = hexText & "40" & first & first & first & first
        For row = 2 To 4
            hexText = hexText & "40" & "00000000"
        Next row
    Next plane
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar 4x4 decode", ok
    Check "planar 4x4 size", outLen = 64
    If outLen >= 4 Then
        Check "planar 4x4 blue", out(0) = 128
        Check "planar 4x4 green", out(1) = 132
        Check "planar 4x4 red", out(2) = 120
        Check "planar 4x4 alpha", out(3) = 255
    End If
    ' Same image with 2x2 chroma subsampling (header 0x3B, CS set).
    hexText = "3B"
    For row = 1 To 4
        hexText = hexText & "40" & "80808080"
    Next row
    For plane = 0 To 1
        For row = 1 To 2
            hexText = hexText & "20" & "0101"
        Next row
    Next plane
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar cs decode", ok
    Check "planar cs size", outLen = 64
    If outLen >= 4 Then
        Check "planar cs blue", out(0) = 128
        Check "planar cs green", out(1) = 132
        Check "planar cs red", out(2) = 120
    End If
    ' A run-only row must restart its delta accumulator at 0.  Row 0 is
    ' Y=16; rows 1-3 are a bare run and must stay at Y=16, not accumulate.
    hexText = "33" & "4010101010" & "04" & "04" & "04" & _
              "4000000000" & "04" & "04" & "04" & _
              "4000000000" & "04" & "04" & "04"
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar row reset decode", ok
    If outLen >= 20 Then
        Check "planar row reset value", out(16) = 16 And out(18) = 16
    End If
    ' Raw planes, same image as the RLE case: header 0x23 (CLL 3, no CS, RLE
    ' bit clear, no alpha), then 16 bytes each of Y=128, Co=1, Cg=1, and the
    ' optional pad byte.  SignedPlane(1, 3) = 4, giving the same pixels.
    hexText = "23"
    For i = 1 To 16
        hexText = hexText & "80"
    Next i
    For i = 1 To 16
        hexText = hexText & "01"
    Next i
    For i = 1 To 16
        hexText = hexText & "01"
    Next i
    hexText = hexText & "00"
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar raw decode", ok
    Check "planar raw size", outLen = 64
    If outLen >= 4 Then
        Check "planar raw blue", out(0) = 128
        Check "planar raw green", out(1) = 132
        Check "planar raw red", out(2) = 120
        Check "planar raw alpha", out(3) = 255
    End If
    ' Raw planes with 2x2 chroma subsampling: header 0x2B (CLL 3, CS set, RLE
    ' bit clear, no alpha).  Y is 16 bytes; Co and Cg are 2x2 = 4 bytes each.
    hexText = "2B"
    For i = 1 To 16
        hexText = hexText & "80"
    Next i
    For i = 1 To 4
        hexText = hexText & "01"
    Next i
    For i = 1 To 4
        hexText = hexText & "01"
    Next i
    hexText = hexText & "00"
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar raw cs decode", ok
    Check "planar raw cs size", outLen = 64
    If outLen >= 4 Then
        Check "planar raw cs blue", out(0) = 128
        Check "planar raw cs green", out(1) = 132
        Check "planar raw cs red", out(2) = 120
    End If
    ' The trailing pad byte is optional; one byte short of the planes must fail.
    src = HexDecode(Left$(hexText, Len(hexText) - 2))
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar raw cs no pad decode", ok
    src = HexDecode(Left$(hexText, Len(hexText) - 4))
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar raw truncated fails", Not ok
    ' Raw planes with an alpha plane: header 0x03 (CLL 3, RLE off, alpha
    ' present, no CS).  Planes are A, Y, Co, Cg.
    hexText = "03"
    For i = 1 To 16
        hexText = hexText & "80"
    Next i
    For i = 1 To 16
        hexText = hexText & "80"
    Next i
    For i = 1 To 16
        hexText = hexText & "01"
    Next i
    For i = 1 To 16
        hexText = hexText & "01"
    Next i
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar raw alpha decode", ok
    If outLen >= 4 Then
        Check "planar raw alpha blue", out(0) = 128
        Check "planar raw alpha green", out(1) = 132
        Check "planar raw alpha red", out(2) = 120
        Check "planar raw alpha value", out(3) = 128
    End If
    ' ARGB raw planes (CLL 0, RLE off, alpha present): header 0x00, planes
    ' A, R (Y plane), G (Co plane), B (Cg plane).
    hexText = "00"
    For i = 1 To 16
        hexText = hexText & "7F"
    Next i
    For i = 1 To 16
        hexText = hexText & "10"
    Next i
    For i = 1 To 16
        hexText = hexText & "20"
    Next i
    For i = 1 To 16
        hexText = hexText & "30"
    Next i
    src = HexDecode(hexText)
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar argb raw decode", ok
    If outLen >= 4 Then
        Check "planar argb blue", out(0) = &H30
        Check "planar argb green", out(1) = &H20
        Check "planar argb red", out(2) = &H10
        Check "planar argb alpha", out(3) = &H7F
    End If
    ' RGB (CLL 0) with chroma subsampling is an invalid header and must fail
    ' cleanly instead of indexing the smaller chroma planes out of bounds.
    src = HexDecode("08")
    ok = PlanarDecompress(src, ArrayLen(src), 4, 4, out, outLen, report)
    Check "planar cll0 cs rejected", Not ok
End Sub

' ------------------------------------------------------------------ ini

'================================================
' TestIni
'================================================
Private Sub TestIni()
    Dim path    As String
    Dim v       As String
    path = ExeDirW() & "\ini_selftest.ini"
    DeleteFileAnyW path
    Check "ini write", IniWriteFile(path, "Connection", "Host", "example.test")
    v = IniReadFile(path, "Connection", "Host", "")
    Check "ini read", v = "example.test"
    Check "ini default", IniReadFile(path, "Connection", "Missing", "fallback") = "fallback"
    ' Unicode values survive the BOM migration and the W profile APIs.
    v = "C:\Users\" & ChrW$(&HE4) & " " & ChrW$(&H4E2D) & ChrW$(&H6587)
    Check "ini unicode write", IniWriteFile(path, "Connection", "ShellDir", v)
    Check "ini unicode read", IniReadFile(path, "Connection", "ShellDir", "") = v
    ' Clearing a section (used by Forget pinned certificates) removes its keys.
    Check "ini section write", IniWriteFile(path, "CertPin", "host_3389", "ABCD")
    Check "ini section read", IniReadFile(path, "CertPin", "host_3389", "") = "ABCD"
    Check "ini section delete", IniDeleteSectionFile(path, "CertPin")
    Check "ini section gone", IniReadFile(path, "CertPin", "host_3389", "") = ""
    ' DPAPI round trip: the ciphertext must differ from the plaintext and
    ' decrypt back exactly, including non-ANSI characters.  The specials are
    ' built with ChrW so this source file stays plain ASCII for VB6.
    Dim special As String
    special = "p" & ChrW$(&HE4&) & "ssw" & ChrW$(&HF6&) & "rd 123"
    v = ProtectText(special)
    Check "ini secret nonempty", Len(v) > 0 And v <> special
    Check "ini secret roundtrip", UnprotectText(v) = special
    Check "ini secret empty", UnprotectText("") = ""
    Check "ini secret junk", UnprotectText("00010203") = ""
    On Error Resume Next
    DeleteFileAnyW path
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------ certificate checks

'================================================
' TestCertCheck
'================================================
Private Sub TestCertCheck()
    Dim ov      As Boolean
    Dim oc      As Boolean
    Dim logText As String
    Dim reason  As String
    Dim ok      As Boolean
    ov = gVerifyCert
    oc = gAllowCertPrompt
    On Error GoTo failed
    Check "cert pin key", CertPinKey("Host.Example", 3390) = "host.example_3390"
    Check "cert fingerprint", LCase$(CertFingerprintSha256(AsciiBytes("abc"))) = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
    ' With verification off the certificate is accepted without touching TLS.
    gVerifyCert = False
    gAllowCertPrompt = False
    logText = ""
    ok = CertValidateServer("example.test", 3389, logText, reason)
    Check "cert verification opt-out", ok And (Len(reason) = 0) And (InStr(1, logText, "verification disabled", vbTextCompare) > 0)
    ' Verification on with no TLS certificate fails cleanly, without prompting.
    gVerifyCert = True
    logText = ""
    ok = CertValidateServer("example.test", 3389, logText, reason)
    Check "cert verification no cert", (Not ok) And (reason = "no server certificate")
    gVerifyCert = ov
    gAllowCertPrompt = oc
    Exit Sub
failed:
    Check "cert check test (error " & Err.Number & ")", False
    gVerifyCert = ov
    gAllowCertPrompt = oc
End Sub

' ------------------------------------------------------------------ options dialog

' The advanced page is where the .rdp extras live; loading it covers the layout
' and the mirror of the globals.

'================================================
' TestOptionsDialog
'================================================
Private Sub TestOptionsDialog()
    Dim f     As frmOptions
    Dim oh    As String
    Dim op    As Long
    Dim ow    As Boolean
    Dim oct   As Long
    Dim octx  As Boolean
    Dim ocb   As Boolean
    Dim ocf   As Boolean
    Dim onla  As Boolean
    Dim overc As Boolean
    Dim oar   As Boolean
    Dim ocmp  As Boolean
    Dim osh   As String
    Dim oprm  As Boolean
    Dim opm   As Long
    On Error GoTo failed
    oh = gAltHost
    op = gAltPort
    ow = gPerfWallpaper
    oct = gConnType
    octx = gClipText
    ocb = gClipBitmap
    ocf = gClipFiles
    onla = gEnableNla
    overc = gVerifyCert
    oar = gAutoReconnect
    ocmp = gCompression
    osh = gSharedFolder
    oprm = gPromptCreds
    opm = gClipPullMaxMB
    gAltHost = "alt.host"
    gAltPort = 3390
    gPerfWallpaper = False
    gConnType = 3
    gClipText = True
    gClipBitmap = False
    gClipFiles = True
    gEnableNla = False
    gVerifyCert = False
    gAutoReconnect = False
    gCompression = False
    gSharedFolder = "C:\SharedMirrorTest"
    gPromptCreds = True
    gClipPullMaxMB = 123
    Set f = New frmOptions
    Load f
    Check "options dialog mirrors globals", (f.txtAltHost.text = "alt.host") And (f.txtAltPort.text = "3390") And (f.chkWallpaper.value = 0) And (f.chkDrag.value = 1)
    Check "options speed list", f.cboSpeed.ListCount = 7
    Check "options speed detect entry", f.cboSpeed.ItemData(0) = 7
    Check "options speed mirrors globals", f.cboSpeed.ItemData(f.cboSpeed.ListIndex) = 3
    Check "options clipboard mirrors globals", (f.chkClipText.value = 1) And (f.chkClipBitmap.value = 0) And (f.chkClipFiles.value = 1)
    Check "options limits mirrors globals", (f.chkEnableNla.value = 0) And (f.chkVerifyCert.value = 0) And (f.chkAutoReconnect.value = 0) And (f.chkPromptCreds.value = 1) And (f.txtPullMax.text = "123")
    Check "options shared folder mirrors globals", (f.txtSharedFolder.text = "C:\SharedMirrorTest") And HasControl(f, "cmdBrowseShare")
    Check "options compression mirrors globals", HasControl(f, "chkCompression") And (f.chkCompression.value = 0)
    Check "options forget pins control", HasControl(f, "cmdForgetPins")
    Unload f
    Set f = Nothing
    ' A prefilled Advanced page (opened from Connect) uses the drafts and
    ' returns speed/clipboard as pending values instead of touching globals.
    Set f = New frmOptions
    f.PrefSet = True
    f.PrefSpeed = 1
    f.PrefClipText = False
    f.PrefClipBitmap = True
    f.PrefClipFiles = False
    Load f
    Check "options prefill speed", f.cboSpeed.ItemData(f.cboSpeed.ListIndex) = 1
    Check "options prefill clipboard", (f.chkClipText.value = 0) And (f.chkClipBitmap.value = 1) And (f.chkClipFiles.value = 0)
    f.chkEnableNla.value = 1
    f.chkVerifyCert.value = 1
    f.chkAutoReconnect.value = 1
    f.chkPromptCreds.value = 0
    f.chkCompression.value = 1
    f.txtPullMax.text = "0"
    f.txtSharedFolder.text = TempDirW()
    f.TestOk
    Check "options accepted", f.Accepted
    Check "options pending speed", f.PendingSpeed = 1
    Check "options pending clipboard", (Not f.PendingClipText) And f.PendingClipBitmap And (Not f.PendingClipFiles)
    Check "options pending leaves globals", (gConnType = 3) And gClipText And (Not gClipBitmap) And gClipFiles
    Check "options limits committed", gEnableNla And gVerifyCert And gAutoReconnect And (Not gPromptCreds) And (gClipPullMaxMB = 0)
    Check "options compression committed", gCompression
    Check "options shared folder committed", gSharedFolder = TempDirW()
    Unload f
    Set f = Nothing
    gAltHost = oh
    gAltPort = op
    gPerfWallpaper = ow
    gConnType = oct
    gClipText = octx
    gClipBitmap = ocb
    gClipFiles = ocf
    gEnableNla = onla
    gVerifyCert = overc
    gAutoReconnect = oar
    gCompression = ocmp
    gSharedFolder = osh
    gPromptCreds = oprm
    gClipPullMaxMB = opm
    Exit Sub
failed:
    Check "options dialog loaded (error " & Err.Number & ")", False
    On Error Resume Next
    gAltHost = oh
    gAltPort = op
    gPerfWallpaper = ow
    gConnType = oct
    gClipText = octx
    gClipBitmap = ocb
    gClipFiles = ocf
    gEnableNla = onla
    gVerifyCert = overc
    gAutoReconnect = oar
    gCompression = ocmp
    gSharedFolder = osh
    gPromptCreds = oprm
    gClipPullMaxMB = opm
    Unload f
    Set f = Nothing
End Sub

' VB6 Controls collections have no Exists; this helper keeps the check above
' readable and explicit.

'================================================
' HasControl
'================================================
Private Function HasControl(ByVal frm As Object, ByVal name As String) As Boolean
    Dim c As Object
    On Error GoTo missing
    Set c = frm.Controls(name)
    HasControl = True
    Exit Function
missing:
    HasControl = False
End Function

' ------------------------------------------------------------------ .rdp files

'================================================
' TestRdpFile
'================================================
Private Sub TestRdpFile()
    Dim p       As String
    Dim errText As String
    Dim s       As String
    Dim hdr()   As Byte
    Dim oh      As String
    Dim op      As Long
    Dim ou      As String
    Dim od      As String
    Dim ow      As Long
    Dim ohe     As Long
    Dim ob      As Long
    Dim ot      As Boolean
    Dim obm     As Boolean
    Dim ofl     As Boolean
    Dim oah     As String
    Dim oap     As Long
    Dim opc     As Boolean
    Dim ofs     As Boolean
    Dim odr     As Boolean
    Dim oct     As Long
    Dim oas     As String
    Dim osd     As String
    Dim opf     As Long
    Dim owp     As String
    Dim owall   As Boolean
    Dim odrag   As Boolean
    Dim oanim   As Boolean
    Dim othem   As Boolean
    Dim ocur    As Boolean
    Dim osmoo   As Boolean
    Dim ocomp   As Boolean
    Dim oaudio  As Boolean
    Dim onla    As Boolean
    Dim over    As Boolean
    Dim oar     As Boolean
    Dim osh     As String
    Dim ocmp    As Boolean
    Dim ona     As Boolean
    Dim obw     As Boolean
    ' Save the settings the import is about to overwrite.
    oh = gHost
    op = gPort
    ou = gUser
    od = gDomain
    ow = gWidth
    ohe = gHeight
    ob = gBpp
    ot = gClipText
    obm = gClipBitmap
    ofl = gClipFiles
    oah = gAltHost
    oap = gAltPort
    opc = gPromptCreds
    ofs = gFullScreen
    odr = gResizeRemote
    oct = gConnType
    oas = gAltShell
    osd = gShellDir
    owp = gRdpWinPos
    owall = gPerfWallpaper
    odrag = gPerfDrag
    oanim = gPerfAnims
    othem = gPerfThemes
    ocur = gPerfCursor
    osmoo = gPerfSmooth
    ocomp = gPerfComposition
    oaudio = gAudioOut
    onla = gEnableNla
    over = gVerifyCert
    oar = gAutoReconnect
    osh = gSharedFolder
    ocmp = gCompression
    ona = gNetworkAutoDetect
    obw = gBandwidthAutoDetect
    On Error GoTo failed
    p = TempDirW()
    If Right$(p, 1) <> "\" Then p = p & "\"
    p = p & "rdpfile-selftest.rdp"
    ' ANSI file (no BOM) with the supported keys plus one unknown key.
    s = "full address:s:example.test:3390" & vbCrLf & _
        "alternate full address:s:alt.test:3391" & vbCrLf & _
        "username:s:alice" & vbCrLf & _
        "domain:s:WORK" & vbCrLf & _
        "prompt for credentials:i:0" & vbCrLf & _
        "screen mode id:i:2" & vbCrLf & _
        "desktopwidth:i:1280" & vbCrLf & _
        "desktopheight:i:800" & vbCrLf & _
        "session bpp:i:24" & vbCrLf & _
        "dynamic resolution:i:0" & vbCrLf & _
        "enablecredsspsupport:i:0" & vbCrLf & _
        "authentication level:i:0" & vbCrLf & _
        "autoreconnection enabled:i:0" & vbCrLf & _
        "drivestoredirect:s:C:\ShareTest" & vbCrLf & _
        "connection type:i:3" & vbCrLf & _
        "alternate shell:s:cmd.exe" & vbCrLf & _
        "shell working directory:s:C:\" & vbCrLf & _
        "disable wallpaper:i:1" & vbCrLf & _
        "allow font smoothing:i:1" & vbCrLf & _
        "winposstr:s:0,3,10,20,810,620" & vbCrLf & _
        "redirectclipboard:i:1" & vbCrLf & _
        "audiomode:i:2" & vbCrLf & _
        "some unknown key:s:ignored" & vbCrLf
    WriteTestText p, s
    Check "rdp import ansi", RdpFileLoad(p, errText)
    Check "rdp import address", (gHost = "example.test") And (gPort = 3390)
    Check "rdp import identity", (gUser = "alice") And (gDomain = "WORK")
    Check "rdp import geometry", (gWidth = 1280) And (gHeight = 800) And (gBpp = 24)
    Check "rdp import alternate", (gAltHost = "alt.test") And (gAltPort = 3391)
    Check "rdp import prompt/screen", (Not gPromptCreds) And gFullScreen
    Check "rdp import nla off", Not gEnableNla
    Check "rdp import auth level 0", Not gVerifyCert
    Check "rdp import autoreconnect 0", Not gAutoReconnect
    Check "rdp import shared folder", gSharedFolder = "C:\ShareTest"
    Check "rdp import dynresize", Not gResizeRemote
    Check "rdp import conn type", (gConnType = 3) And (ConnTypeByte() = 3) And (McsTestCoreByte(206) = 3)
    Check "rdp import shell", (gAltShell = "cmd.exe") And (gShellDir = "C:\")
    Check "rdp import perf flags", (Not gPerfWallpaper) And gPerfSmooth And gPerfDrag And gPerfThemes
    Check "rdp import perf core", (RdpSecTestPerfFlags() = ExperienceFlags()) And (ExperienceFlags() <> 0)
    ' This server drops the connection with the spec-minimum 186-byte tail, so
    ' the padded shape stays; assert it does not drift.
    Check "rdp extended info shape", RdpSecTestExtLen() = 294
    Check "rdp import winpos", gRdpWinPos = "0,3,10,20,810,620"
    Check "rdp import audiomode", Not gAudioOut
    Check "rdp import feature defaults", (Not gCompression) And gNetworkAutoDetect And gBandwidthAutoDetect
    ' Export writes UTF-16LE with a BOM and reads back identically.
    gHost = "export.test"
    gPort = 3391
    Check "rdp export", RdpFileSave(p, errText)
    hdr = ReadAllBytesW(p)
    Check "rdp export bom", (ArrayLen(hdr) >= 2) And (hdr(0) = &HFF) And (hdr(1) = &HFE)
    s = FromUtf16Bytes(hdr, 2, ArrayLen(hdr) - 2)
    Check "rdp export auth level off", InStr(1, s, "authentication level:i:0", vbTextCompare) > 0
    Check "rdp export autoreconnect off", InStr(1, s, "autoreconnection enabled:i:0", vbTextCompare) > 0
    Check "rdp export shared folder", InStr(1, s, "drivestoredirect:s:C:\ShareTest", vbTextCompare) > 0
    Check "rdp export compression off", InStr(1, s, "compression:i:0", vbTextCompare) > 0
    Check "rdp export autodetect keys", (InStr(1, s, "networkautodetect:i:1", vbTextCompare) > 0) And (InStr(1, s, "bandwidthautodetect:i:1", vbTextCompare) > 0)
    gHost = ""
    gPort = 0
    Check "rdp import unicode", RdpFileLoad(p, errText)
    Check "rdp roundtrip", (gHost = "export.test") And (gPort = 3391)
    Check "rdp roundtrip options", (gAltHost = "alt.test") And (gConnType = 3) And gFullScreen And (Not gPromptCreds)
    Check "rdp roundtrip nla", Not gEnableNla
    Check "rdp roundtrip auth level off", Not gVerifyCert
    Check "rdp roundtrip autoreconnect off", Not gAutoReconnect
    Check "rdp roundtrip shared folder", gSharedFolder = "C:\ShareTest"
    Check "rdp roundtrip shell", (gAltShell = "cmd.exe") And (gShellDir = "C:\")
    Check "rdp roundtrip perf", (Not gPerfWallpaper) And gPerfSmooth And (RdpSecTestPerfFlags() = ExperienceFlags()) And (ExperienceFlags() <> 0)
    Check "rdp roundtrip audio off", Not gAudioOut
    ' Audio on exports audiomode:i:0 and reads back as enabled.
    gAudioOut = True
    Check "rdp export audio on", RdpFileSave(p, errText)
    gAudioOut = False
    Check "rdp import audio on", RdpFileLoad(p, errText) And gAudioOut
    ' NLA enabled exports enablecredsspsupport:i:1 and reads back enabled.
    gEnableNla = True
    Check "rdp export nla on", RdpFileSave(p, errText)
    gEnableNla = False
    Check "rdp import nla on", RdpFileLoad(p, errText) And gEnableNla
    ' Certificate verification on exports authentication level 2 and reads back.
    gVerifyCert = True
    gAutoReconnect = True
    Check "rdp export auth level on", RdpFileSave(p, errText)
    hdr = ReadAllBytesW(p)
    s = FromUtf16Bytes(hdr, 2, ArrayLen(hdr) - 2)
    Check "rdp export auth level 2", InStr(1, s, "authentication level:i:2", vbTextCompare) > 0
    Check "rdp export autoreconnect on", InStr(1, s, "autoreconnection enabled:i:1", vbTextCompare) > 0
    gVerifyCert = False
    gAutoReconnect = False
    Check "rdp import auth level 2", RdpFileLoad(p, errText) And gVerifyCert And gAutoReconnect
    ' Connection type 7 (autodetect) is preserved and exported.
    s = "full address:s:auto.test" & vbCrLf & "connection type:i:7" & vbCrLf
    WriteTestText p, s
    Check "rdp import autodetect", RdpFileLoad(p, errText) And (gConnType = 7) And (ConnTypeByte() = 7) And (McsTestCoreByte(206) = 7)
    Check "rdp export autodetect", RdpFileSave(p, errText)
    hdr = ReadAllBytesW(p)
    s = FromUtf16Bytes(hdr, 2, ArrayLen(hdr) - 2)
    Check "rdp export autodetect value", InStr(1, s, "connection type:i:7", vbTextCompare) > 0
    ' Compression and auto-detect keys import and drive the info packet.
    s = "full address:s:comp.test" & vbCrLf & "compression:i:0" & vbCrLf & "networkautodetect:i:0" & vbCrLf & "bandwidthautodetect:i:0" & vbCrLf
    WriteTestText p, s
    Check "rdp import compression off", RdpFileLoad(p, errText) And (Not gCompression) And (Not gNetworkAutoDetect) And (Not gBandwidthAutoDetect)
    Check "rdp info compression off", (RdpSecTestInfoFlags() And &H680&) = 0
    s = "full address:s:comp.test" & vbCrLf & "compression:i:1" & vbCrLf
    WriteTestText p, s
    Check "rdp import compression on", RdpFileLoad(p, errText) And gCompression
    Check "rdp info compression imported on", (RdpSecTestInfoFlags() And &H680&) = &H680&
    gCompression = True
    Check "rdp export compression on", RdpFileSave(p, errText)
    hdr = ReadAllBytesW(p)
    s = FromUtf16Bytes(hdr, 2, ArrayLen(hdr) - 2)
    Check "rdp export compression on value", InStr(1, s, "compression:i:1", vbTextCompare) > 0
    ' redirectclipboard:i:0 clears all three clipboard choices.
    s = "full address:s:clip.test" & vbCrLf & "redirectclipboard:i:0" & vbCrLf
    WriteTestText p, s
    gClipText = True
    gClipBitmap = True
    gClipFiles = True
    Check "rdp import clipboard off", RdpFileLoad(p, errText) And (Not gClipText) And (Not gClipBitmap) And (Not gClipFiles)
    ' A file without full address is rejected.
    WriteTestText p, "username:s:nobody" & vbCrLf
    Check "rdp import needs address", Not RdpFileLoad(p, errText)
    On Error Resume Next
    DeleteFileAnyW p
    On Error GoTo 0
    gHost = oh
    gPort = op
    gUser = ou
    gDomain = od
    gWidth = ow
    gHeight = ohe
    gBpp = ob
    gClipText = ot
    gClipBitmap = obm
    gClipFiles = ofl
    gAltHost = oah
    gAltPort = oap
    gPromptCreds = opc
    gFullScreen = ofs
    gResizeRemote = odr
    gConnType = oct
    gAltShell = oas
    gShellDir = osd
    gPerfWallpaper = owall
    gPerfDrag = odrag
    gPerfAnims = oanim
    gPerfThemes = othem
    gPerfCursor = ocur
    gPerfSmooth = osmoo
    gPerfComposition = ocomp
    gAudioOut = oaudio
    gEnableNla = onla
    gVerifyCert = over
    gAutoReconnect = oar
    gSharedFolder = osh
    gRdpWinPos = owp
    gCompression = ocmp
    gNetworkAutoDetect = ona
    gBandwidthAutoDetect = obw
    Exit Sub
failed:
    Check "rdp file test (error " & Err.Number & ")", False
    On Error Resume Next
    DeleteFileAnyW p
    On Error GoTo 0
    gHost = oh
    gPort = op
    gUser = ou
    gDomain = od
    gWidth = ow
    gHeight = ohe
    gBpp = ob
    gClipText = ot
    gClipBitmap = obm
    gClipFiles = ofl
    gAltHost = oah
    gAltPort = oap
    gPromptCreds = opc
    gFullScreen = ofs
    gResizeRemote = odr
    gConnType = oct
    gAltShell = oas
    gShellDir = osd
    gPerfWallpaper = owall
    gPerfDrag = odrag
    gPerfAnims = oanim
    gPerfThemes = othem
    gPerfCursor = ocur
    gPerfSmooth = osmoo
    gPerfComposition = ocomp
    gAudioOut = oaudio
    gEnableNla = onla
    gVerifyCert = over
    gAutoReconnect = oar
    gSharedFolder = osh
    gRdpWinPos = owp
    gCompression = ocmp
    gNetworkAutoDetect = ona
    gBandwidthAutoDetect = obw
End Sub

' Exact performanceFlags bits for every Experience checkbox.  The old test
' only compared the helper with the packet, so inverted enable flags passed.

'================================================
' TestExperienceFlags
'================================================
Private Sub TestExperienceFlags()
    Dim ob  As Long
    Dim ow  As Boolean
    Dim od  As Boolean
    Dim oa  As Boolean
    Dim ot  As Boolean
    Dim ocu As Boolean
    Dim os  As Boolean
    Dim oc  As Boolean
    ob = gBpp
    ow = gPerfWallpaper: od = gPerfDrag: oa = gPerfAnims: ot = gPerfThemes
    ocu = gPerfCursor: os = gPerfSmooth: oc = gPerfComposition
    gBpp = 32
    gPerfWallpaper = True: gPerfDrag = True: gPerfAnims = True: gPerfThemes = True
    gPerfCursor = True: gPerfSmooth = True: gPerfComposition = True
    Check "perf default bits", ExperienceFlags() = &H180&
    gPerfWallpaper = False
    Check "perf wallpaper bit", ExperienceFlags() = &H181&
    gPerfWallpaper = True
    gPerfDrag = False
    Check "perf drag bit", ExperienceFlags() = &H182&
    gPerfDrag = True
    gPerfAnims = False
    Check "perf anims bit", ExperienceFlags() = &H184&
    gPerfAnims = True
    gPerfThemes = False
    Check "perf themes bit", ExperienceFlags() = &H188&
    gPerfThemes = True
    gPerfCursor = False
    Check "perf pointer shadow bit", ExperienceFlags() = &H1A0&
    gPerfCursor = True
    gPerfSmooth = False
    Check "perf font smoothing off", ExperienceFlags() = &H100&
    gPerfSmooth = True
    gPerfComposition = False
    Check "perf composition off", ExperienceFlags() = &H80&
    gPerfComposition = True
    gBpp = 16
    Check "perf composition needs 32bpp", ExperienceFlags() = &H80&
    gBpp = ob
    gPerfWallpaper = ow: gPerfDrag = od: gPerfAnims = oa: gPerfThemes = ot
    gPerfCursor = ocu: gPerfSmooth = os: gPerfComposition = oc
End Sub

'================================================
' WriteTestText
'================================================
Private Sub WriteTestText(ByVal path As String, ByVal text As String)
    Dim b() As Byte
    b = AsciiBytes(text)
    WriteAllBytesW path, b
End Sub

' ------------------------------------------------------------------ audio

'================================================
' TestRdpsnd
'================================================
Private Sub TestRdpsnd()
    Dim bodyHex As String
    Dim sel     As String
    ' Server Audio Formats body from the MS-RDPEA annotated dump (144 bytes):
    ' PCM 22050 stereo 16-bit first, then A-law, mu-law, ADPCM, DVI ADPCM.
    bodyHex = "08FB8B00E0F1090070271F7700000500FF050000" & _
              "010002002256000088580100040010000000" & _
              "060002002256000044AC0000020008000000" & _
              "070002002256000044AC0000020008000000" & _
              "020002002256000027570000000404002000F403070000010000000200FF00000000C0004000F0000000CC0130FF880118FF" & _
              "1100020022560000B9560000000404000200F903"
    sel = SndTestSelectBody(bodyHex)
    Check "rdpsnd selects pcm", sel = "pcm 2 22050 16"
    Check "rdpsnd client formats length", SndTestClientFormatsLen() = 42
    Check "rdpsnd client formats flags", SndTestClientFormatsFlags() = 3
    Check "rdpsnd volume pdu", SndTestVolumeAfter("0300040000400080") = U32LE(HexDecode("00400080"), 0)
    Check "rdpsnd short volume ignored", SndTestVolumeAfter("03000200FFFF") = -1
    ' The Wave2 BodySize is an unsigned 16-bit field: a 32 KB wave arrives as
    ' 0x8000 and must not be rejected as a negative size.
    Check "rdpsnd wave2 unsigned body", InStr(1, SndTestProcess("0D000080" & String$(65536, "0")), "wave #1 bytes=32756", vbTextCompare) > 0
    ' The WaveInfo prefix replaces the four pad bytes of the Wave PDU.
    Check "rdpsnd wave assembly", SndTestAssembleWave("3412000007000000DEADBEEF", "00000000112233") = "DEADBEEF112233"
    SndStop
End Sub

' ------------------------------------------------------------------ clipboard

'================================================
' TestClipboard
'================================================
Private Sub TestClipboard()
    Dim pdu()  As Byte
    Dim data() As Byte
    Dim text   As String
    Dim tf     As String
    Dim tb()   As Byte
    Dim i      As Long
    Dim nm()   As Byte
    Dim dib()  As Byte
    ClipboardTestBegin "local text"
    ' Server data response with "Hello".
    data = Concat(Utf16LeBytes("Hello"), NewBytes(2))
    pdu = MakeClipServerPdu(5, 1, data)
    ClipboardHandlePdu pdu
    Check "clipboard inbound text", ClipboardTestText() = "Hello"
    ' Server format list advertising CF_UNICODETEXT -> client asks for 13.
    data = NewBytes(36)
    PutU32LE data, 0, 13
    pdu = MakeClipServerPdu(2, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard format request", ClipboardTestLastMsg() = 4
    Check "clipboard requested unicode", ClipboardTestLastDataHex() = "0D000000"
    Check "clipboard message seq", ClipboardMessageSeq() = 2
    ' Server data request for 13 -> client answers with local text.
    data = NewBytes(4)
    PutU32LE data, 0, 13
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard data response", ClipboardTestLastMsg() = 5
    Check "clipboard response text", InStr(1, ClipboardTestLastDataHex(), "6C006F00630061006C00", vbTextCompare) > 0
    ' Image list without text -> client asks for CF_DIB.
    data = NewBytes(36)
    PutU32LE data, 0, 8
    pdu = MakeClipServerPdu(2, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard image request", ClipboardTestLastMsg() = 4
    Check "clipboard requested dib", ClipboardTestLastDataHex() = "08000000"
    ' A list that only offers CF_TEXT (1) must be answered with a request for 1.
    data = NewBytes(36)
    PutU32LE data, 0, 1
    pdu = MakeClipServerPdu(2, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard requested ansi", ClipboardTestLastDataHex() = "01000000"
    ' ... and the ANSI response must decode as text, not UTF-16.
    data = Concat(AsciiBytes("ansi ok"), NewBytes(1))
    pdu = MakeClipServerPdu(5, 1, data)
    ClipboardHandlePdu pdu
    Check "clipboard inbound ansi", ClipboardTestText() = "ansi ok"
    ' Both DIB variants offered -> CF_DIB is requested (Paint and most CF_DIB
    ' readers draw nothing from a V5 header).  Format list entries are 36 bytes
    ' (id + 32-byte name block), like the server sends them.
    data = NewBytes(72)
    PutU32LE data, 0, 8
    PutU32LE data, 36, 17
    pdu = MakeClipServerPdu(2, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard requested dib preferred", ClipboardTestLastDataHex() = "08000000"
    ' A long-name list whose first entry carries a real name: the parser must
    ' step over it and still find the text id that follows.  This is the shape
    ' of a server file list plus text.
    ClipboardTestLongNames True
    nm = Utf16LeBytes("FileGroupDescriptorW")
    data = NewBytes(4 + ArrayLen(nm) + 2 + 6)
    PutU32LE data, 0, &HC013&
    CopyIntoTest nm, data, 4
    PutU32LE data, 46, 13
    pdu = MakeClipServerPdu(2, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard requested unicode after named entry", ClipboardTestLastDataHex() = "0D000000"
    ' Negotiated long names but the sender used short entries: the fallback
    ' must still parse the list.
    data = NewBytes(72)
    PutU32LE data, 0, 8
    PutU32LE data, 36, 17
    pdu = MakeClipServerPdu(2, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard short fallback", ClipboardTestLastDataHex() = "08000000"
    ClipboardTestLongNames False
    ' Inbound image response -> handed to the clipboard layer (size in the sink).
    data = NewBytes(64)
    PutU32LE data, 0, 40
    PutU32LE data, 4, 4
    PutU32LE data, 8, 2
    pdu = MakeClipServerPdu(5, 1, data)
    ClipboardHandlePdu pdu
    Check "clipboard inbound image", ClipboardTestText() = "image:64"
    ' Outbound image: served from the cached DIB when the server asks.
    ClipboardTestImage data, 8
    Check "clipboard image held", ClipboardTestImageFormat() = 8
    data = NewBytes(4)
    PutU32LE data, 0, 8
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard outbound image", ClipboardTestLastMsg() = 5
    Check "clipboard outbound image bytes", InStr(1, ClipboardTestLastDataHex(), "28000000", vbTextCompare) = 1
    ' A CF_DIBV5 header (124 bytes, BI_BITFIELDS) must reach a CF_DIB request as
    ' a plain 40-byte BI_RGB header with the pixels intact: Paint drew nothing
    ' when it received the V5 bytes.
    data = NewBytes(124 + 16)
    PutU32LE data, 0, 124               ' BITMAPV5HEADER
    PutU32LE data, 4, 2                 ' width
    PutU32LE data, 8, 2                 ' height
    PutU16LE data, 12, 1                ' planes
    PutU16LE data, 14, 32               ' bpp
    PutU32LE data, 16, 3                ' BI_BITFIELDS
    ClipboardTestImage data, 17
    data = NewBytes(4)
    PutU32LE data, 0, 8
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard dib v5 header converted", Mid$(ClipboardTestLastDataHex(), 1, 8) = "28000000"
    Check "clipboard dib v5 compression cleared", Mid$(ClipboardTestLastDataHex(), 33, 8) = "00000000"
    Check "clipboard dib v5 pixels kept", Len(ClipboardTestLastDataHex()) = (40 + 16) * 2
    ' Clipboard handles can be padded: GlobalSize is an allocation size.  A
    ' 36x38 24-bpp DIB in an 8192-byte buffer must be served as exactly 4144
    ' bytes, or the remote paste stays pending.
    data = NewBytes(8192)
    PutU32LE data, 0, 40
    PutU32LE data, 4, 36
    PutU32LE data, 8, 38
    PutU16LE data, 12, 1
    PutU16LE data, 14, 24
    PutU32LE data, 20, 4104
    ClipboardTestImage data, 8
    data = NewBytes(4)
    PutU32LE data, 0, 8
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard dib padded trimmed", Len(ClipboardTestLastDataHex()) = 4144 * 2
    ' Same with a padded V5 blob (100x100 24 bpp): convert and trim together.
    ' Literals only: VB6 folds "124 + 30000 + 4096" as Integer and overflows.
    data = NewBytes(34220)
    PutU32LE data, 0, 124
    PutU32LE data, 4, 100
    PutU32LE data, 8, 100
    PutU16LE data, 12, 1
    PutU16LE data, 14, 24
    PutU32LE data, 16, 3
    ClipboardTestImage data, 17
    data = NewBytes(4)
    PutU32LE data, 0, 8
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard dib v5 padded trimmed", Len(ClipboardTestLastDataHex()) = 60080
    ' Inbound CF_DIB carrying V5/BI_BITFIELDS bytes must be normalised to a
    ' 40-byte BI_RGB header before it is placed on the local clipboard.
    data = NewBytes(124 + 16)
    PutU32LE data, 0, 124
    PutU32LE data, 4, 2
    PutU32LE data, 8, 2
    PutU16LE data, 12, 1
    PutU16LE data, 14, 32
    PutU32LE data, 16, 3
    tf = ClipboardTestPrepareImageHex(data, 8)
    Check "clipboard inbound dib header", Mid$(tf, 1, 8) = "28000000"
    Check "clipboard inbound dib compression", Mid$(tf, 33, 8) = "00000000"
    Check "clipboard inbound dib pixels", Len(tf) = (40 + 16) * 2
    ' The format list may only offer layouts we can actually serve: a V3 blob
    ' must never be advertised as DIBV5, or the server asks for a header we
    ' cannot produce and its paste never completes.
    ClipboardTestBegin ""
    data = NewBytes(40 + 16)
    PutU32LE data, 0, 40
    PutU32LE data, 4, 2
    PutU32LE data, 8, 2
    PutU16LE data, 12, 1
    PutU16LE data, 14, 32
    ClipboardTestImage data, 8
    ClipboardTestAnnounce
    Check "clipboard announce dib only", Len(ClipboardTestLastDataHex()) = 36 * 2
    Check "clipboard announce dib first", Mid$(ClipboardTestLastDataHex(), 1, 8) = "08000000"
    data = NewBytes(124 + 16)
    PutU32LE data, 0, 124
    PutU32LE data, 4, 2
    PutU32LE data, 8, 2
    PutU16LE data, 12, 1
    PutU16LE data, 14, 32
    PutU32LE data, 16, 3
    ClipboardTestImage data, 17
    ClipboardTestAnnounce
    Check "clipboard announce dibv5 pair", Len(ClipboardTestLastDataHex()) = 72 * 2
    Check "clipboard announce dibv5 first", Mid$(ClipboardTestLastDataHex(), 1, 8) = "11000000"
    Check "clipboard announce dib second", Mid$(ClipboardTestLastDataHex(), 73, 8) = "08000000"
    ' Files: the format list matches Windows (FileGroupDescriptorW, FileContents,
    ' Preferred DropEffect) and the descriptor is 4 + n*592, name at +72.
    data = NewBytes(0)
    ClipboardTestImage data, 0
    ClipboardTestFiles "C:\a\alpha.txt|C:\b\beta.txt"
    ClipboardTestLongNames True
    ClipboardTestAnnounce
    Check "clipboard files announced", Len(ClipboardTestLastDataHex()) = 122 * 2
    ' Long names are not padded: the second id starts right after the first NUL.
    Check "clipboard files second id offset", Mid$(ClipboardTestLastDataHex(), 46 * 2 + 1, 8) = "14C00000"
    Check "clipboard files drop effect announced", Mid$(ClipboardTestLastDataHex(), 76 * 2 + 1, 8) = "15C00000"
    ' Registered formats are matched by name, not by id.
    Check "clipboard files fgd name announced", InStr(1, ClipboardTestLastDataHex(), "460069006C006500470072006F0075007000440065007300630072006900700074006F0072005700", vbTextCompare) > 0
    Check "clipboard files drop effect name announced", InStr(1, ClipboardTestLastDataHex(), "5000720065006600650072007200650064002000440072006F007000450066006600650063007400", vbTextCompare) > 0
    data = NewBytes(4)
    PutU32LE data, 0, &HC013&
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard files fgd length", Len(ClipboardTestLastDataHex()) = (4 + 2 * 592) * 2
    Check "clipboard files fgd count", Mid$(ClipboardTestLastDataHex(), 1, 8) = "02000000"
    Check "clipboard files fgd name offset", Mid$(ClipboardTestLastDataHex(), (4 + 72) * 2 + 1, 36) = "61006C007000680061002E00740078007400"
    ' nFileSizeHigh at +64, nFileSizeLow at +68: these are fake paths, so the
    ' size is 0 and the order is only meaningful for a real file below.
    Check "clipboard files fgd size high", Mid$(ClipboardTestLastDataHex(), (4 + 64) * 2 + 1, 8) = "00000000"
    data = NewBytes(4)
    PutU32LE data, 0, 15
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard files hdrop", Len(ClipboardTestLastDataHex()) = 80 * 2
    data = NewBytes(4)
    PutU32LE data, 0, &HC015&
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard files drop effect", ClipboardTestLastDataHex() = "01000000"
    ' File contents: FILECONTENTS_SIZE answers the 64-bit size, FILECONTENTS_RANGE
    ' answers data.  A real temp file exercises the range path end to end.
    tf = TempDirW()
    If Right$(tf, 1) <> "\" Then tf = tf & "\"
    tf = tf & "rdpclip-selftest.dat"
    DeleteFileAnyW tf
    tb = NewBytes(40)
    For i = 0 To 39
        tb(i) = i + 1
    Next i
    WriteAllBytesW tf, tb
    ClipboardTestFiles tf
    ' The descriptor for a real 40-byte file must carry the size in the right
    ' fields: high at +64 = 0, low at +68 = 40.
    data = NewBytes(4)
    PutU32LE data, 0, &HC013&
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard files size high zero", Mid$(ClipboardTestLastDataHex(), (4 + 64) * 2 + 1, 8) = "00000000"
    Check "clipboard files size low 40", Mid$(ClipboardTestLastDataHex(), (4 + 68) * 2 + 1, 8) = "28000000"
    data = NewBytes(24)
    PutU32LE data, 0, 7                  ' streamId
    PutU32LE data, 4, 0                  ' lindex
    PutU32LE data, 8, 1                  ' FILECONTENTS_SIZE
    PutU32LE data, 20, 8                 ' cbRequested
    pdu = MakeClipServerPdu(8, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard files size response", ClipboardTestLastDataHex() = "07000000" & "2800000000000000"
    data = NewBytes(24)
    PutU32LE data, 0, 8                  ' streamId
    PutU32LE data, 8, 2                  ' FILECONTENTS_RANGE
    PutU32LE data, 20, 16                ' cbRequested
    pdu = MakeClipServerPdu(8, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard files range length", Len(ClipboardTestLastDataHex()) = (4 + 16) * 2
    Check "clipboard files range data", Mid$(ClipboardTestLastDataHex(), 9, 6) = "010203"
    On Error Resume Next
    DeleteFileAnyW tf
    On Error GoTo 0
    ' Connect-dialog gates: an unchecked feature is never announced, and a data
    ' request for it is answered with a failure.
    ClipboardTestBegin ""
    ClipboardTestFiles ""
    data = NewBytes(0)
    ClipboardTestImage data, 0
    gClipText = False
    ClipboardTestAnnounce
    Check "clipboard gate text off", Len(ClipboardTestLastDataHex()) = 0
    ClipboardTestBegin "text"
    gClipText = False
    data = NewBytes(4)
    PutU32LE data, 0, 13
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard gate text request fails", ClipboardTestLastMsg() = 5 And ClipboardTestLastDataHex() = ""
    gClipText = True
    ClipboardTestBegin ""
    ClipboardTestLongNames True
    ClipboardTestFiles "C:\a\alpha.txt"
    gClipFiles = False
    ClipboardTestAnnounce
    Check "clipboard gate files off", Len(ClipboardTestLastDataHex()) = 0
    data = NewBytes(4)
    PutU32LE data, 0, &HC013&
    pdu = MakeClipServerPdu(4, 0, data)
    ClipboardHandlePdu pdu
    Check "clipboard gate file request fails", ClipboardTestLastMsg() = 5 And ClipboardTestLastDataHex() = ""
    gClipFiles = True
    ClipboardTestFiles ""
    ClipboardTestBegin ""
    dib = NewBytes(64)
    PutU32LE dib, 0, 40
    PutU32LE dib, 4, 4
    PutU32LE dib, 8, 2
    ClipboardTestImage dib, 8
    gClipBitmap = False
    ClipboardTestAnnounce
    Check "clipboard gate bitmap off", Len(ClipboardTestLastDataHex()) = 0
    gClipBitmap = True
    ClipboardTestImage data, 0
    ClipboardTestEnd
End Sub

'================================================
' MakeClipServerPdu
'================================================
Private Function MakeClipServerPdu(ByVal msgType As Long, ByVal msgFlags As Long, ByRef data() As Byte) As Byte()
    Dim nData   As Long
    Dim clipLen As Long
    Dim vcLen   As Long
    Dim total   As Long
    Dim out()   As Byte
    nData = ArrayLen(data)
    clipLen = 8 + nData
    vcLen = 8 + clipLen
    total = 14 + vcLen
    out = NewBytes(total)
    out(0) = &H3
    out(1) = 0
    PutU16BE out, 2, total
    out(4) = &H2
    out(5) = &HF0
    out(6) = &H80
    out(7) = &H68
    PutU16BE out, 8, 1
    PutU16BE out, 10, &H3EE
    out(12) = &HF0
    out(13) = vcLen And &HFF
    PutU32LE out, 14, clipLen
    PutU32LE out, 18, 3
    PutU16LE out, 22, msgType
    PutU16LE out, 24, msgFlags
    PutU32LE out, 26, nData
    CopyIntoTest data, out, 30
    MakeClipServerPdu = out
End Function

'================================================
' CopyIntoTest
'================================================
Private Sub CopyIntoTest(ByRef src() As Byte, ByRef dst() As Byte, ByVal off As Long)
    Dim i As Long
    For i = 0 To ArrayLen(src) - 1
        dst(off + i) = src(i)
    Next i
End Sub

#End If
