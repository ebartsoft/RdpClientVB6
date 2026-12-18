Attribute VB_Name = "modRdpSec"
Option Explicit

' RDP standard security (MS-RDPBCGR 5.3): client random exchange, key
' derivation, RC4 stream state, MAC, and the Client Info packet.
'
' Standard security derivation:
'   SaltedHash(Salt, Input, Salt1, Salt2) = MD5(Salt + SHA1(Input + Salt + Salt1 + Salt2))
'   PremasterSecret = ClientRandom[0..23] + ServerRandom[0..23]
'   MasterSecret   = SaltedHash(pre, 'A') + ('BB') + ('CCC')
'   SessionKeyBlob = MasterHash('A') + ('BB') + ('CCC'), MasterHash swaps the randoms
'   SignKey    = SessionKeyBlob[0..15]
'   DecryptKey = MD5(SessionKeyBlob[16..31] + ClientRandom + ServerRandom)
'   EncryptKey = MD5(SessionKeyBlob[32..47] + ClientRandom + ServerRandom)
'   MAC        = first 8 bytes of MD5(SignKey + pad2 + SHA1(SignKey + pad1 + lenLE + data))
Private Const SEC_EXCHANGE_PKT As Long = &H1&
Private Const SEC_ENCRYPT As Long = &H8&
Public Const SEC_INFO_PKT As Long = &H40&
Private Const SEC_LICENSE_ENCRYPT_SC As Long = &H200&
Private Const INFO_MOUSE As Long = &H1&
Private Const INFO_DISABLECTRLALTDEL As Long = &H2&
Private Const INFO_UNICODE As Long = &H10&
Private Const INFO_MAXIMIZESHELL As Long = &H20&
Private Const INFO_LOGONERRORS As Long = &H40&
Private Const INFO_COMPRESSION As Long = &H80&
Private Const INFO_COMPRESSION_RDP61 As Long = &H600&
Private Const INFO_ENABLEWINDOWSKEY As Long = &H100&
Private Const INFO_FORCE_ENCRYPTED_CS_PDU As Long = &H4000&
Private Const INFO_MOUSE_HAS_WHEEL As Long = &H20000&
Private mClientRandom() As Byte
Private mServerRandom() As Byte
Private mServerCert()   As Byte
Private mSignKey()      As Byte
Private mEncryptKey()   As Byte
Private mDecryptKey()   As Byte
Private mEncActive      As Boolean
Private mDecActive      As Boolean
Private mModulus()      As Byte
Private mPubExp         As Long
Private mExponent()     As Byte
' Client auto-reconnect packet ready for Extended Client Info (empty unless
' this connection is an automatic reconnect attempt).
Private mArCookie()     As Byte
' Derives the 28-byte ARC_CS_PRIVATE_PACKET (MS-RDPBCGR 2.2.4.3) from the
' server's ARC_SC_PRIVATE_PACKET.  Enhanced RDP Security (TLS) assumes a
' 32-byte zero client random, so SecurityVerifier = HMAC-MD5(random, zeros).

'================================================
' RdpSecMakeArCookie
'================================================
Public Function RdpSecMakeArCookie(ByRef server() As Byte) As Byte()
    Dim none()     As Byte
    Dim random()   As Byte
    Dim zeros()    As Byte
    Dim verifier() As Byte
    Dim out()      As Byte
    RdpSecMakeArCookie = none
    If ArrayLen(server) <> 28 Then Exit Function
    If U32LE(server, 0) <> 28 Or U32LE(server, 4) <> 1 Then Exit Function
    random = DerBytes(server, 12, 16)
    zeros = NewBytes(32)
    verifier = HmacMd5(random, zeros)
    If ArrayLen(verifier) < 16 Then Exit Function
    out = NewBytes(28)
    PutU32LE out, 0, 28
    PutU32LE out, 4, 1
    PutU32LE out, 8, U32LE(server, 8)
    CopyPart verifier, 0, out, 12, 16
    RdpSecMakeArCookie = out
End Function

'================================================
' RdpSecSetArCookie
'================================================
Public Sub RdpSecSetArCookie(ByRef cookie() As Byte)
    If ArrayLen(cookie) = 28 Then
        mArCookie = DerBytes(cookie, 0, 28)
    Else
        RdpSecClearArCookie
    End If
End Sub

'================================================
' RdpSecClearArCookie
'================================================
Public Sub RdpSecClearArCookie()
    Dim none() As Byte
    mArCookie = none
End Sub

' ------------------------------------------------------------------ setup

' Locates the server security block in the MCS Connect Response and derives
' the session keys. Returns False when the server did not offer RDP security.

'================================================
' RdpSecPrepare
'================================================
Public Function RdpSecPrepare(ByRef connectResponse() As Byte, ByRef logText As String) As Boolean
    Dim i         As Long
    Dim n         As Long
    Dim encMethod As Long
    Dim encLevel  As Long
    Dim randLen   As Long
    Dim certLen   As Long
    Dim pos       As Long
    Dim pre()     As Byte
    Dim master()  As Byte
    Dim blob()    As Byte
    Dim pad()     As Byte
    RdpSecPrepare = False
    n = ArrayLen(connectResponse)
    ' Scan for TS_UD_SC_SECURITY (type 0x0C02 little-endian).
    For i = 20 To n - 16
        If connectResponse(i) = &H2 And connectResponse(i + 1) = &HC Then
            encMethod = U32LE(connectResponse, i + 4)
            encLevel = U32LE(connectResponse, i + 8)
            randLen = U32LE(connectResponse, i + 12)
            certLen = U32LE(connectResponse, i + 16)
            If randLen = 32 And certLen > 50 And certLen < 4096 Then
                pos = i + 20
                If pos + randLen + certLen > n Then Exit Function
                mServerRandom = DerBytes(connectResponse, pos, randLen)
                mServerCert = DerBytes(connectResponse, pos + randLen, certLen)
                logText = logText & "RDP: server security block at " & i & _
                          " encMethod=0x" & Hex$(encMethod) & " level=" & encLevel & _
                          " cert=" & certLen & " bytes" & vbCrLf
                GoTo Found
            End If
        End If
    Next i
    logText = logText & "RDP: no server security block (not standard RDP security)" & vbCrLf
    Exit Function
Found:
    If Not ParseServerCert(mServerCert, logText) Then
        logText = logText & "RDP: no usable key in the server certificate" & vbCrLf
        Exit Function
    End If
    logText = logText & "RDP: server RSA modulus " & ArrayLen(mModulus) & " bytes" & vbCrLf
    mClientRandom = RandomBytes(32)
    ' PremasterSecret = ClientRandom[0..23] + ServerRandom[0..23]
    pre = NewBytes(48)
    If DbgEnv("RDP_PRE_ZERO") = "1" Then
        ' diagnostic: the server may store the decrypted block big-endian,
        ' making the first 24 bytes of its premaster zero
        CopyPart mServerRandom, 0, pre, 24, 24
    Else
        CopyPart mClientRandom, 0, pre, 0, 24
        CopyPart mServerRandom, 0, pre, 24, 24
    End If
    master = Concat(SaltedHash(pre, AsciiBytes("A"), mClientRandom, mServerRandom), SaltedHash(pre, AsciiBytes("BB"), mClientRandom, mServerRandom))
    master = Concat(master, SaltedHash(pre, AsciiBytes("CCC"), mClientRandom, mServerRandom))
    blob = Concat(SaltedHash(master, AsciiBytes("X"), mClientRandom, mServerRandom), SaltedHash(master, AsciiBytes("YY"), mClientRandom, mServerRandom))
    blob = Concat(blob, SaltedHash(master, AsciiBytes("ZZZ"), mClientRandom, mServerRandom))
    mSignKey = DerBytes(blob, 0, 16)
    mDecryptKey = Md5(Concat(DerBytes(blob, 16, 16), Concat(mClientRandom, mServerRandom)))
    mEncryptKey = Md5(Concat(DerBytes(blob, 32, 16), Concat(mClientRandom, mServerRandom)))
    mEncActive = False
    mDecActive = False
    logText = logText & "srandom: " & HexEncode(mServerRandom) & vbCrLf
    logText = logText & "crandom: " & HexEncode(mClientRandom) & vbCrLf
    logText = logText & "modulus: " & HexEncode(mModulus) & vbCrLf
    logText = logText & "signkey: " & HexEncode(mSignKey) & vbCrLf
    logText = logText & "enckey: " & HexEncode(mEncryptKey) & vbCrLf
    logText = logText & "deckey: " & HexEncode(mDecryptKey) & vbCrLf
    RdpSecPrepare = True
    logText = logText & "RDP: session keys derived" & vbCrLf
End Function

' Parses either an X.509 certificate or the RDP proprietary certificate and
' fills mModulus/mExponent (big-endian, as RsaPkcs1Encrypt expects).

'================================================
' ParseServerCert
'================================================
Private Function ParseServerCert(ByRef cert() As Byte, ByRef logText As String) As Boolean
    Dim n       As Long
    Dim magic   As Long
    Dim keyLen  As Long
    Dim bitLen  As Long
    Dim dataLen As Long
    Dim pubExp  As Long
    Dim pos     As Long
    Dim i       As Long
    Dim modLen  As Long
    ParseServerCert = False
    n = ArrayLen(cert)
    If n < 20 Then Exit Function
    ' X.509 starts with a SEQUENCE
    If cert(0) = &H30 Then
        logText = logText & "RDP: X.509 server certificate" & vbCrLf
        ParseServerCert = RsaKeyFromCertDer(cert, mModulus, mExponent)
        Exit Function
    End If
    ' PROPRIETARYSERVERCERTIFICATE: dwVersion, dwSigAlgId, dwKeyAlgId,
    ' wPublicKeyBlobType, wPublicKeyBlobLen, blob...
    If U32LE(cert, 0) <> 1 Then Exit Function
    If U32LE(cert, 4) <> 1 Or U32LE(cert, 8) <> 1 Then
        logText = logText & "RDP: unsupported proprietary certificate algorithms" & vbCrLf
        Exit Function
    End If
    If U16LE(cert, 12) <> 6 Then
        logText = logText & "RDP: unsupported key blob type " & U16LE(cert, 12) & vbCrLf
        Exit Function
    End If
    pos = 16
    magic = U32LE(cert, pos)
    If magic <> &H31415352 Then
        logText = logText & "RDP: bad RSA key blob magic 0x" & Hex$(magic) & vbCrLf
        Exit Function
    End If
    keyLen = U32LE(cert, pos + 4)
    bitLen = U32LE(cert, pos + 8)
    dataLen = U32LE(cert, pos + 12)
    pubExp = U32LE(cert, pos + 16)
    logText = logText & "RDP: proprietary certificate keyLen=" & keyLen & " bitLen=" & bitLen & _
              " dataLen=" & dataLen & " pubExp=" & pubExp & vbCrLf
    modLen = keyLen - 8
    If modLen <= 0 Or modLen > 512 Then Exit Function
    If pos + 20 + modLen > n Then Exit Function
    ' The blob stores the modulus little-endian; keep a canonical big-endian
    ' copy for the CNG key blob.
    mModulus = ReverseBytes(DerBytes(cert, pos + 20, modLen))
    mPubExp = pubExp
    mExponent = NewBytes(4)
    PutU32BE mExponent, 0, pubExp
    i = 0
    Do While i < 3 And mExponent(i) = 0
        i = i + 1
    Loop
    mExponent = DerBytes(mExponent, i, 4 - i)
    ParseServerCert = True
End Function

'================================================
' ReverseBytes
'================================================
Private Function ReverseBytes(ByRef b() As Byte) As Byte()
    Dim out() As Byte
    Dim i     As Long
    Dim n     As Long
    n = ArrayLen(b)
    If n = 0 Then Exit Function
    ReDim out(0 To n - 1)
    For i = 0 To n - 1
        out(i) = b(LBound(b) + n - 1 - i)
    Next i
    ReverseBytes = out
End Function

' Raw RSA (no padding), as RDP standard security uses: the client random is
' treated as a little-endian integer and exponentiated directly.
' Returns the little-endian ciphertext, zero padded to the modulus length.

'================================================
' RsaRawEncrypt
'================================================
Public Function RsaRawEncrypt(ByRef inputLE() As Byte) As Byte()
    RsaRawEncrypt = RawRsaLe(mModulus, mPubExp, inputLE)
End Function

' SaltedHash(Salt, Input, Salt1, Salt2) = MD5(Salt + SHA1(Input + Salt + Salt1 + Salt2))

'================================================
' SaltedHash
'================================================
Private Function SaltedHash(ByRef salt() As Byte, ByRef inputBytes() As Byte, ByRef salt1() As Byte, ByRef salt2() As Byte) As Byte()
    Dim h() As Byte
    h = Concat(inputBytes, salt)
    h = Concat(h, salt1)
    h = Concat(h, salt2)
    SaltedHash = Md5(Concat(salt, Sha1(h)))
End Function

' ------------------------------------------------------------------ PDUs

' Client Security Exchange payload (MCS SendData body).

'================================================
' RdpSecClientRandom
'================================================
Public Function RdpSecClientRandom() As Byte()
    RdpSecClientRandom = mClientRandom
End Function

'================================================
' RdpSecExchangePayload
'================================================
Public Function RdpSecExchangePayload() As Byte()
    Dim enc()  As Byte
    Dim hdr()  As Byte
    Dim modLen As Long
    modLen = ArrayLen(mModulus)
    enc = RsaRawEncrypt(mClientRandom)
    If ArrayLen(enc) <> modLen Then Exit Function
    hdr = NewBytes(8)
    PutU32LE hdr, 0, SEC_EXCHANGE_PKT Or SEC_LICENSE_ENCRYPT_SC
    PutU32LE hdr, 4, modLen + 8
    RdpSecExchangePayload = Concat(Concat(hdr, enc), NewBytes(8))
End Function

' Wraps a plaintext RDP PDU in the basic security header with SEC_ENCRYPT.

'================================================
' RdpSecSeal
'================================================
Public Function RdpSecSeal(ByRef plain() As Byte, ByVal extraFlags As Long) As Byte()
    Dim hdr()    As Byte
    Dim mac()    As Byte
    Dim cipher() As Byte
    If Not mEncActive Then
        Rc4Init mEncryptKey
        mEncActive = True
    End If
    mac = RdpSecMac(plain)
    hdr = NewBytes(12)
    PutU32LE hdr, 0, SEC_ENCRYPT Or extraFlags
    CopyPart mac, 0, hdr, 4, 8
    cipher = Rc4Crypt(plain)
    RdpSecSeal = Concat(hdr, cipher)
End Function

' Strips the security header and decrypts, returning the plaintext.

'================================================
' RdpSecOpen
'================================================
Public Function RdpSecOpen(ByRef payload() As Byte, ByRef logText As String) As Byte()
    Dim flags    As Long
    Dim cipher() As Byte
    If ArrayLen(payload) < 12 Then
        logText = logText & "RDP: short security payload " & ArrayLen(payload) & vbCrLf
        Exit Function
    End If
    flags = U32LE(payload, 0)
    If (flags And SEC_ENCRYPT) = 0 Then
        ' Not encrypted (e.g. license PDU before keys)
        RdpSecOpen = DerBytes(payload, 4, ArrayLen(payload) - 4)
        Exit Function
    End If
    If Not mDecActive Then
        If ArrayLen(mDecryptKey) = 0 Then
            logText = logText & "RDP: no decrypt key" & vbCrLf
            Exit Function
        End If
        Rc4Init mDecryptKey
        mDecActive = True
    End If
    cipher = DerBytes(payload, 12, ArrayLen(payload) - 12)
    RdpSecOpen = Rc4Crypt(cipher)
End Function

'================================================
' RdpSecMac
'================================================
Private Function RdpSecMac(ByRef data() As Byte) As Byte()
    Dim pad1()  As Byte
    Dim pad2()  As Byte
    Dim lenLe() As Byte
    Dim h()     As Byte
    Dim sig()   As Byte
    Dim i       As Long
    pad1 = NewBytes(40)
    pad2 = NewBytes(48)
    For i = 0 To 39
        pad1(i) = &H36
    Next i
    For i = 0 To 47
        pad2(i) = &H5C
    Next i
    lenLe = NewBytes(4)
    PutU32LE lenLe, 0, ArrayLen(data)
    h = Concat(mSignKey, pad1)
    h = Concat(h, lenLe)
    h = Concat(h, data)
    sig = Md5(Concat(Concat(mSignKey, pad2), Sha1(h)))
    RdpSecMac = DerBytes(sig, 0, 8)
End Function

' ------------------------------------------------------------------ Client Info

'================================================
' RdpSecInfoPayload
'================================================
Public Function RdpSecInfoPayload(ByVal domain As String, ByVal user As String, ByVal password As String, ByVal shell As String, ByVal workDir As String) As Byte()
    Dim flags    As Long
    Dim domB()   As Byte
    Dim userB()  As Byte
    Dim passB()  As Byte
    Dim shellB() As Byte
    Dim dirB()   As Byte
    Dim body()   As Byte
    Dim nul2()   As Byte
    ' Advertise RDP 6.1 bulk compression (CompressionTypeMask = 3 << 9) when
    ' the .rdp compression option is on; the decompressor handles both
    ' fast-path and slow-path streams.
    flags = INFO_MOUSE Or INFO_DISABLECTRLALTDEL Or INFO_UNICODE Or INFO_MAXIMIZESHELL Or INFO_LOGONERRORS Or INFO_ENABLEWINDOWSKEY Or INFO_MOUSE_HAS_WHEEL Or INFO_FORCE_ENCRYPTED_CS_PDU
    If gCompression Then flags = flags Or INFO_COMPRESSION Or INFO_COMPRESSION_RDP61
    ' TS_INFO_PACKET: cb* fields count the string bytes WITHOUT the mandatory
    ' 2-byte null terminator, which is still written after each string.  When
    ' these lengths included the terminator (as older code did), NLA logon
    ' still worked but every subsequent field, including Extended Info and its
    ' auto-reconnect cookie, was parsed from a 10-byte-shifted offset.
    domB = Utf16LeBytes(domain)
    userB = Utf16LeBytes(user)
    passB = Utf16LeBytes(password)
    shellB = Utf16LeBytes(shell)
    dirB = Utf16LeBytes(workDir)
    nul2 = NewBytes(2)
    body = NewBytes(18)
    PutU32LE body, 0, 0                  ' CodePage
    PutU32LE body, 4, flags
    PutU16LE body, 8, ArrayLen(domB)
    PutU16LE body, 10, ArrayLen(userB)
    PutU16LE body, 12, ArrayLen(passB)
    PutU16LE body, 14, ArrayLen(shellB)
    PutU16LE body, 16, ArrayLen(dirB)
    body = Concat(body, domB)
    body = Concat(body, nul2)
    body = Concat(body, userB)
    body = Concat(body, nul2)
    body = Concat(body, passB)
    body = Concat(body, nul2)
    body = Concat(body, shellB)
    body = Concat(body, nul2)
    body = Concat(body, dirB)
    body = Concat(body, nul2)
    ' RDP 5+ servers expect the Extended Client Info block (address and client
    ' DLL directory) right after the working directory.
    body = Concat(body, ExtendedClientInfo())
    RdpSecInfoPayload = body
End Function

' TS_EXTENDED_INFO: clientAddressFamily, clientAddress, clientDir, then the
' optional tail.  The tail is 204 bytes: 172 time zone + 4 clientSessionId +
' 4 performanceFlags + 2 cbAutoReconnectCookie and zero padding.  An "exact"
' 186-byte tail (the spec's minimum) makes this server drop the connection
' right after the Client Info PDU, so the padding stays.

'================================================
' ExtendedClientInfo
'================================================
Private Function ExtendedClientInfo() As Byte()
    Dim hdr()  As Byte
    Dim mid()  As Byte
    Dim addr() As Byte
    Dim dir()  As Byte
    Dim tail() As Byte
    Dim i      As Long
    addr = Utf16LeBytes("127.0.0.1" & vbNullChar)
    dir = Utf16LeBytes("C:\WINDOWS\System32\mstscax.dll" & vbNullChar)
    hdr = NewBytes(4)
    PutU16LE hdr, 0, 2                   ' AF_INET
    PutU16LE hdr, 2, ArrayLen(addr)
    mid = NewBytes(2)
    PutU16LE mid, 0, ArrayLen(dir)
    If ArrayLen(mArCookie) = 28 Then
        ' clientTimeZone(172) + clientSessionId(4) + performanceFlags(4) +
        ' cbAutoReconnectCookie(2) + cookie(28).  The packet ends here; extra
        ' trailing zero padding must not follow the cookie.
        tail = NewBytes(210)
        PutU16LE tail, 180, 28
        For i = 0 To 27
            tail(182 + i) = mArCookie(i)
        Next i
    Else
        tail = NewBytes(204)             ' time zone + session/perf/terminators
    End If
    ' clientTimeZone(172) + clientSessionId(4) then performanceFlags.
    PutU32LE tail, 176, ExperienceFlags()
    ExtendedClientInfo = Concat(Concat(Concat(hdr, addr), Concat(mid, dir)), tail)
End Function

#If DEBUG_BUILD Then
' Test hook: size of Extended Client Info while an auto-reconnect client
' packet is attached (must grow by exactly the 28-byte cookie).

'================================================
' RdpSecTestExtLenWithArCookie
'================================================
Public Function RdpSecTestExtLenWithArCookie(ByRef serverCookie() As Byte) As Long
    Dim c() As Byte
    c = RdpSecMakeArCookie(serverCookie)
    RdpSecSetArCookie c
    RdpSecTestExtLenWithArCookie = ArrayLen(ExtendedClientInfo())
    RdpSecClearArCookie
End Function

#End If

' Test hook: the performanceFlags dword actually placed in the extended info.

#If DEBUG_BUILD Then
'================================================
' RdpSecTestPerfFlags
'================================================
Public Function RdpSecTestPerfFlags() As Long
    Dim b() As Byte
    Dim off As Long
    b = ExtendedClientInfo()
    ' hdr(4) + addr + cbClientDir(2) + dir + 172 time zone + 4 session id
    off = 4 + Len("127.0.0.1" & vbNullChar) * 2 + 2 + Len("C:\WINDOWS\System32\mstscax.dll" & vbNullChar) * 2 + 176
    RdpSecTestPerfFlags = U32LE(b, off)
End Function
#End If

' Test hook: size of the extended info block (must be the exact working shape).

#If DEBUG_BUILD Then
'================================================
' RdpSecTestExtLen
'================================================
Public Function RdpSecTestExtLen() As Long
    RdpSecTestExtLen = ArrayLen(ExtendedClientInfo())
End Function
#End If

' Test hook: the flags dword placed in TS_INFO_PACKET.

#If DEBUG_BUILD Then
'================================================
' RdpSecTestInfoFlags
'================================================
Public Function RdpSecTestInfoFlags() As Long
    Dim b() As Byte
    b = RdpSecInfoPayload("", "", "", "", "")
    RdpSecTestInfoFlags = U32LE(b, 4)
End Function
#End If

' ------------------------------------------------------------------ helpers

'================================================
' CopyPart
'================================================
Private Sub CopyPart(ByRef src() As Byte, ByVal srcOff As Long, ByRef dst() As Byte, ByVal dstOff As Long, ByVal count As Long)
    Dim i As Long
    For i = 0 To count - 1
        dst(dstOff + i) = src(srcOff + i)
    Next i
End Sub
