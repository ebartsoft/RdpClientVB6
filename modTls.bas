Attribute VB_Name = "modTls"
Option Explicit

' TLS 1.2 client, implemented in-project:
'   TLS_RSA_WITH_AES_256_GCM_SHA384 (RSA key exchange, no ECDHE)
'   extended master secret (RFC 7627) when the server agrees
'   AES-256-GCM records via modAesGcm
'
' This replaces the Schannel/SSPI record layer: Schannel completed the
' handshake and accepted our records, but DecryptMessage rejected every valid
' record from the peer with SEC_E_INVALID_TOKEN on this machine, for both a
' C client and VB6, while curl and SslStream worked. Owning the record layer
' removes that dependency and gives full visibility.
Private Const CT_CCS As Long = 20
Private Const CT_ALERT As Long = 21
Private Const CT_HANDSHAKE As Long = 22
Private Const CT_APPDATA As Long = 23
Private Const HS_CLIENT_HELLO As Long = 1
Private Const HS_SERVER_HELLO As Long = 2
Private Const HS_CERTIFICATE As Long = 11
Private Const HS_SERVER_HELLO_DONE As Long = 14
Private Const HS_CLIENT_KEY_EXCHANGE As Long = 16
Private Const HS_FINISHED As Long = 20
Private Const SUITE_AES256_GCM_SHA384 As Long = &H9D
Private Const TLS12 As Long = &H303
Private Const MAX_PLAIN As Long = 16384
Private mActive         As Boolean
Private mSock           As Long
Private mSuite          As Long
Private mEms            As Boolean
Private mClientRandom() As Byte
Private mServerRandom() As Byte
Private mMaster()       As Byte
Private mClientKey()    As Byte
Private mServerKey()    As Byte
Private mClientIv()     As Byte
Private mServerIv()     As Byte
Private mWriteSeq       As Double
Private mReadSeq        As Double
Private mWriteEnc       As Boolean
Private mReadEnc        As Boolean
Private mIn()           As Byte
Private mInLen          As Long
Private mHs()           As Byte
Private mHsLen          As Long
Private mTranscript()   As Byte
Private mCertDer()      As Byte
' ------------------------------------------------------------------ public

'================================================
' TlsCustomActive
'================================================
Private Function TlsCustomActive() As Boolean
    TlsCustomActive = mActive
End Function

'================================================
' TlsCustomServerCertDer
'================================================
Private Function TlsCustomServerCertDer() As Byte()
    TlsCustomServerCertDer = mCertDer
End Function

'================================================
' TlsCustomConnect
'================================================
Private Function TlsCustomConnect(ByVal sock As Long, ByVal host As String, ByRef logText As String) As Boolean
    Dim errText       As String
    Dim ch()          As Byte
    Dim hsType        As Long
    Dim body()        As Byte
    Dim modulus()     As Byte
    Dim exponent()    As Byte
    Dim premaster()   As Byte
    Dim enc()         As Byte
    Dim cke()         As Byte
    Dim sessionHash() As Byte
    Dim seed()        As Byte
    Dim kb()          As Byte
    Dim ccs(0 To 0)   As Byte
    Dim verify()      As Byte
    Dim fin()         As Byte
    Dim serverFin()   As Byte
    Dim ckeMsg()      As Byte
    Dim hdr4()        As Byte
    Dim th()          As Byte
    Dim i             As Long
    TlsCustomConnect = False
    TlsCustomClose
    mSock = sock
    mClientRandom = RandomBytes(32)
    mTranscript = EmptyBytes()
    mHs = EmptyBytes()
    mIn = EmptyBytes()
    mHsLen = 0
    mInLen = 0
    mWriteSeq = 0
    mReadSeq = 0
    mWriteEnc = False
    mReadEnc = False
    ch = BuildClientHello()
    AppendTranscriptMsg HS_CLIENT_HELLO, DerBytes(ch, 4, ArrayLen(ch) - 4)
    If Not SendRecord(CT_HANDSHAKE, ch, False, errText) Then
        logText = logText & "ClientHello send failed: " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "TLS ClientHello sent (" & ArrayLen(ch) & " bytes)" & vbCrLf
    Do
        If Not NextHandshakeMessage(5000, hsType, body, errText) Then
            logText = logText & "handshake read failed: " & errText & vbCrLf
            Exit Function
        End If
        AppendTranscriptMsg hsType, body
        Select Case hsType
            Case HS_SERVER_HELLO
                If Not ParseServerHello(body) Then
                    logText = logText & "ServerHello rejected (suite 0x" & Hex$(mSuite) & ")" & vbCrLf
                    Exit Function
                End If
                logText = logText & "TLS ServerHello: suite=0x" & Hex$(mSuite) & _
                          " ems=" & CStr(mEms) & vbCrLf
            Case HS_CERTIFICATE
                If Not ParseCertificate(body) Then
                    logText = logText & "certificate parse failed" & vbCrLf
                    Exit Function
                End If
                logText = logText & "TLS certificate: " & ArrayLen(mCertDer) & " bytes" & vbCrLf
            Case HS_SERVER_HELLO_DONE
                Exit Do
            Case Else
                logText = logText & "TLS ignoring handshake type " & hsType & vbCrLf
        End Select
    Loop
    If ArrayLen(mCertDer) = 0 Then
        logText = logText & "no server certificate" & vbCrLf
        Exit Function
    End If
    If Not RsaKeyFromCertDer(mCertDer, modulus, exponent) Then
        logText = logText & "no RSA key in server certificate" & vbCrLf
        Exit Function
    End If
    logText = logText & "server RSA modulus: " & ArrayLen(modulus) & " bytes" & vbCrLf
    ' premaster secret and RSA ClientKeyExchange
    premaster = RandomBytes(48)
    premaster(0) = &H3
    premaster(1) = &H3
    enc = RsaPkcs1Encrypt(modulus, exponent, premaster)
    If ArrayLen(enc) = 0 Then
        logText = logText & "RSA encryption of the premaster failed" & vbCrLf
        Exit Function
    End If
    ' TLS (unlike SSLv3) prefixes the RSA premaster with a 2-byte length
    cke = NewBytes(2 + ArrayLen(enc))
    PutU16BE cke, 0, ArrayLen(enc)
    For i = 0 To ArrayLen(enc) - 1
        cke(2 + i) = enc(i)
    Next i
    AppendTranscriptMsg HS_CLIENT_KEY_EXCHANGE, cke
    ' master secret (extended, when negotiated)
    If mEms Then
        sessionHash = TranscriptHash()
        mMaster = TlsPrf12(premaster, "extended master secret", sessionHash, 48)
    Else
        mMaster = TlsPrf12(premaster, "master secret", Concat(mClientRandom, mServerRandom), 48)
    End If
    seed = Concat(mServerRandom, mClientRandom)
    kb = TlsPrf12(mMaster, "key expansion", seed, 72)
    mClientKey = DerBytes(kb, 0, 32)
    mServerKey = DerBytes(kb, 32, 32)
    mClientIv = DerBytes(kb, 64, 4)
    mServerIv = DerBytes(kb, 68, 4)
    hdr4 = NewBytes(4)
    PutU8 hdr4, 0, HS_CLIENT_KEY_EXCHANGE
    PutU8 hdr4, 1, (ArrayLen(cke) \ 65536) And &HFF
    PutU8 hdr4, 2, (ArrayLen(cke) \ 256) And &HFF
    PutU8 hdr4, 3, ArrayLen(cke) And &HFF
    ckeMsg = Concat(hdr4, cke)
    If Not SendRecord(CT_HANDSHAKE, ckeMsg, False, errText) Then
        logText = logText & "ClientKeyExchange send failed: " & errText & vbCrLf
        Exit Function
    End If
    ccs(0) = 1
    If Not SendRecord(CT_CCS, ccs, False, errText) Then
        logText = logText & "CCS send failed: " & errText & vbCrLf
        Exit Function
    End If
    mWriteSeq = 0
    mWriteEnc = True
    th = TranscriptHash()
    verify = TlsPrf12(mMaster, "client finished", th, 12)
    fin = HsHdr(HS_FINISHED, 12)
    fin = Concat(fin, verify)
    AppendTranscriptMsg HS_FINISHED, verify
    If Not SendRecord(CT_HANDSHAKE, fin, True, errText) Then
        logText = logText & "Finished send failed: " & errText & vbCrLf
        Exit Function
    End If
    If Not NextHandshakeMessage(5000, hsType, body, errText) Then
        logText = logText & "server Finished read failed: " & errText & vbCrLf
        Exit Function
    End If
    If hsType <> HS_FINISHED Then
        logText = logText & "expected Finished, got type " & hsType & vbCrLf
        Exit Function
    End If
    th = TranscriptHash()
    serverFin = TlsPrf12(mMaster, "server finished", th, 12)
    If ArrayLen(body) <> 12 Then
        logText = logText & "bad server Finished length " & ArrayLen(body) & vbCrLf
        Exit Function
    End If
    For i = 0 To 11
        If body(i) <> serverFin(i) Then
            logText = logText & "server Finished mismatch" & vbCrLf
            Exit Function
        End If
    Next i
    mActive = True
    TlsCustomConnect = True
    logText = logText & "TLS established, server Finished verified" & vbCrLf
End Function

'================================================
' TlsCustomSend
'================================================
Private Function TlsCustomSend(ByVal sock As Long, ByRef data() As Byte, ByRef errText As String) As Boolean
    Dim n      As Long
    Dim off    As Long
    Dim take   As Long
    Dim part() As Byte
    TlsCustomSend = False
    If Not mActive Then
        errText = "TLS is not active"
        Exit Function
    End If
    n = ArrayLen(data)
    If n = 0 Then
        TlsCustomSend = True
        Exit Function
    End If
    off = 0
    Do While off < n
        take = n - off
        If take > MAX_PLAIN Then take = MAX_PLAIN
        part = DerBytes(data, LBound(data) + off, take)
        If Not SendRecord(CT_APPDATA, part, True, errText) Then Exit Function
        off = off + take
    Loop
    TlsCustomSend = True
End Function

' Returns the number of plaintext bytes, 0 on clean close, -1 on error.

'================================================
' TlsCustomRecv
'================================================
Private Function TlsCustomRecv(ByVal sock As Long, ByVal timeoutMs As Long, ByRef plain() As Byte, ByRef errText As String) As Long
    Dim ct        As Long
    Dim payload() As Byte
    TlsCustomRecv = -1
    If Not mActive Then
        errText = "TLS is not active"
        Exit Function
    End If
    Do
        If Not ReadRecord(ct, payload, timeoutMs, errText) Then Exit Function
        Select Case ct
            Case CT_APPDATA
                plain = payload
                TlsCustomRecv = ArrayLen(payload)
                Exit Function
            Case CT_HANDSHAKE
                ' post-handshake messages (e.g. NewSessionTicket) are ignored
            Case CT_ALERT
                errText = "TLS alert: " & AlertText(payload)
                If ArrayLen(payload) >= 2 Then
                    If payload(1) = 0 Then TlsCustomRecv = 0
                End If
                Exit Function
            Case Else
                errText = "unexpected TLS record type " & ct
                Exit Function
        End Select
    Loop
End Function

'================================================
' TlsCustomClose
'================================================
Private Sub TlsCustomClose()
    mActive = False
    mSock = 0
    mMaster = EmptyBytes()
    mClientKey = EmptyBytes()
    mServerKey = EmptyBytes()
    mIn = EmptyBytes()
    mInLen = 0
    mHs = EmptyBytes()
    mHsLen = 0
    mTranscript = EmptyBytes()
    mCertDer = EmptyBytes()
End Sub

' ------------------------------------------------------------------ records

'================================================
' SendRecord
'================================================
Private Function SendRecord(ByVal ct As Long, ByRef payload() As Byte, ByVal encrypt As Boolean, ByRef errText As String) As Boolean
    Dim rec()      As Byte
    Dim hdr()      As Byte
    Dim aad()      As Byte
    Dim nonce()    As Byte
    Dim explicit() As Byte
    Dim ctBytes()  As Byte
    Dim tag()      As Byte
    Dim n          As Long
    Dim wireLen    As Long
    Dim seq()      As Byte
    SendRecord = False
    n = ArrayLen(payload)
    If encrypt Then
        hdr = RecHdr(ct, n + 24)
    Else
        hdr = RecHdr(ct, n)
    End If
    If Not encrypt Then
        rec = Concat(hdr, payload)
        If SendRecord2(rec, errText) Then
            mWriteSeq = mWriteSeq + 1
            SendRecord = True
        End If
        Exit Function
    End If
    seq = SeqBytes(mWriteSeq)
    ' AAD uses TLSCompressed.length (the plaintext length), not the wire length
    aad = Concat(seq, RecHdr(ct, n))
    nonce = Concat(mClientIv, seq)
    ctBytes = AesGcmEncrypt(mClientKey, nonce, aad, payload, tag)
    If ArrayLen(ctBytes) <> n Then
        errText = "GCM sealing failed"
        Exit Function
    End If
    rec = Concat(hdr, seq)
    rec = Concat(rec, ctBytes)
    rec = Concat(rec, tag)
    If SendRecord2(rec, errText) Then
        mWriteSeq = mWriteSeq + 1
        SendRecord = True
    End If
End Function

'================================================
' SendRecord2
'================================================
Private Function SendRecord2(ByRef rec() As Byte, ByRef errText As String) As Boolean
    SendRecord2 = TcpSendAll(mSock, rec, errText)
End Function

'================================================
' ReadRecord
'================================================
Private Function ReadRecord(ByRef ct As Long, ByRef payload() As Byte, ByVal timeoutMs As Long, ByRef errText As String) As Boolean
    Dim hdr()      As Byte
    Dim body()     As Byte
    Dim wireLen    As Long
    Dim ctLen      As Long
    Dim explicit() As Byte
    Dim nonce()    As Byte
    Dim aad()      As Byte
    Dim seq()      As Byte
    Dim cipher()   As Byte
    Dim tag()      As Byte
    Dim plain()    As Byte
    ReadRecord = False
    If Not EnsureBytes(5, timeoutMs, errText) Then Exit Function
    hdr = DerBytes(mIn, 0, 5)
    ct = U8(hdr, 0)
    wireLen = U16BE(hdr, 3)
    If wireLen > MAX_PLAIN + 2048 Then
        errText = "record too large: " & wireLen
        Exit Function
    End If
    If Not EnsureBytes(5 + wireLen, timeoutMs, errText) Then Exit Function
    body = DerBytes(mIn, 5, wireLen)
    ConsumeIn 5 + wireLen
    If mReadEnc Then
        If wireLen < 24 Then
            errText = "short encrypted record"
            Exit Function
        End If
        explicit = DerBytes(body, 0, 8)
        ctLen = wireLen - 24
        cipher = DerBytes(body, 8, ctLen)
        tag = DerBytes(body, 8 + ctLen, 16)
        seq = SeqBytes(mReadSeq)
        aad = Concat(seq, RecHdr(ct, ctLen))
        nonce = Concat(mServerIv, explicit)
        If Not AesGcmDecrypt(mServerKey, nonce, aad, cipher, tag, plain) Then
            errText = "record authentication failed (type " & ct & ", " & wireLen & " bytes)"
            Exit Function
        End If
        payload = plain
    Else
        payload = body
    End If
    mReadSeq = mReadSeq + 1
    ReadRecord = True
End Function

'================================================
' EnsureBytes
'================================================
Private Function EnsureBytes(ByVal need As Long, ByVal timeoutMs As Long, ByRef errText As String) As Boolean
    Dim chunk() As Byte
    Dim n       As Long
    Do While mInLen < need
        n = TcpRecv(mSock, timeoutMs, chunk, errText)
        If n <= 0 Then
            If n = 0 Then errText = "peer closed"
            Exit Function
        End If
        mIn = Concat(mIn, chunk)
        mInLen = mInLen + n
    Loop
    EnsureBytes = True
End Function

'================================================
' ConsumeIn
'================================================
Private Sub ConsumeIn(ByVal n As Long)
    If n >= mInLen Then
        mIn = EmptyBytes()
        mInLen = 0
    Else
        mIn = DerBytes(mIn, n, mInLen - n)
        mInLen = mInLen - n
    End If
End Sub

' ------------------------------------------------------------------ handshake

'================================================
' NextHandshakeMessage
'================================================
Private Function NextHandshakeMessage(ByVal timeoutMs As Long, ByRef hsType As Long, ByRef body() As Byte, ByRef errText As String) As Boolean
    Dim ct        As Long
    Dim payload() As Byte
    Dim msgLen    As Long
    NextHandshakeMessage = False
    Do
        If mHsLen >= 4 Then
            msgLen = (mHs(1) And &HFF) * 65536 + (mHs(2) And &HFF) * 256 + (mHs(3) And &HFF)
            If mHsLen >= 4 + msgLen Then
                hsType = mHs(0) And &HFF
                body = DerBytes(mHs, 4, msgLen)
                ConsumeHs 4 + msgLen
                NextHandshakeMessage = True
                Exit Function
            End If
        End If
        If Not ReadRecord(ct, payload, timeoutMs, errText) Then Exit Function
        Select Case ct
            Case CT_CCS
                mReadSeq = 0
                mReadEnc = True
            Case CT_HANDSHAKE
                mHs = Concat(mHs, payload)
                mHsLen = mHsLen + ArrayLen(payload)
            Case CT_ALERT
                errText = "TLS alert: " & AlertText(payload)
                Exit Function
            Case Else
                errText = "unexpected record type " & ct & " during handshake"
                Exit Function
        End Select
    Loop
End Function

'================================================
' ConsumeHs
'================================================
Private Sub ConsumeHs(ByVal n As Long)
    If n >= mHsLen Then
        mHs = EmptyBytes()
        mHsLen = 0
    Else
        mHs = DerBytes(mHs, n, mHsLen - n)
        mHsLen = mHsLen - n
    End If
End Sub

'================================================
' BuildClientHello
'================================================
Private Function BuildClientHello() As Byte()
    Dim body() As Byte
    Dim msg()  As Byte
    Dim i      As Long
    ReDim body(0 To 57)
    PutU16BE body, 0, TLS12
    For i = 0 To 31
        body(2 + i) = mClientRandom(i)
    Next i
    PutU8 body, 34, 0                      ' session id length
    PutU16BE body, 35, 8                   ' cipher suites length
    PutU16BE body, 37, SUITE_AES256_GCM_SHA384
    PutU16BE body, 39, &H9C                ' AES-128-GCM (unused fallback)
    PutU16BE body, 41, &H3D                ' AES-256-CBC-SHA256
    PutU16BE body, 43, &H3C                ' AES-128-CBC-SHA256
    PutU8 body, 45, 1                      ' compression methods length
    PutU8 body, 46, 0                      ' null compression
    PutU16BE body, 47, 9                   ' extensions length
    PutU16BE body, 49, &H17                ' extended_master_secret
    PutU16BE body, 51, 0
    PutU16BE body, 53, &HFF01              ' renegotiation_info
    PutU16BE body, 55, 1
    PutU8 body, 57, 0
    msg = HsHdr(HS_CLIENT_HELLO, ArrayLen(body))
    BuildClientHello = Concat(msg, body)
End Function

'================================================
' ParseServerHello
'================================================
Private Function ParseServerHello(ByRef body() As Byte) As Boolean
    Dim pos    As Long
    Dim sidLen As Long
    Dim extLen As Long
    Dim extEnd As Long
    Dim t      As Long
    Dim l      As Long
    ParseServerHello = False
    If ArrayLen(body) < 38 Then Exit Function
    mServerRandom = DerBytes(body, 2, 32)
    sidLen = U8(body, 34)
    pos = 35 + sidLen
    If pos + 3 > ArrayLen(body) Then Exit Function
    mSuite = U16BE(body, pos)
    If mSuite <> SUITE_AES256_GCM_SHA384 Then Exit Function
    pos = pos + 3
    mEms = False
    If pos + 2 <= ArrayLen(body) Then
        extLen = U16BE(body, pos)
        pos = pos + 2
        extEnd = pos + extLen
        If extEnd > ArrayLen(body) Then extEnd = ArrayLen(body)
        Do While pos + 4 <= extEnd
            t = U16BE(body, pos)
            l = U16BE(body, pos + 2)
            If t = &H17 Then mEms = True
            pos = pos + 4 + l
        Loop
    End If
    ParseServerHello = True
End Function

'================================================
' ParseCertificate
'================================================
Private Function ParseCertificate(ByRef body() As Byte) As Boolean
    Dim listLen As Long
    Dim certLen As Long
    ParseCertificate = False
    If ArrayLen(body) < 6 Then Exit Function
    listLen = (body(0) And &HFF) * 65536 + (body(1) And &HFF) * 256 + (body(2) And &HFF)
    certLen = (body(3) And &HFF) * 65536 + (body(4) And &HFF) * 256 + (body(5) And &HFF)
    If certLen <= 0 Or certLen + 6 > ArrayLen(body) Then Exit Function
    mCertDer = DerBytes(body, 6, certLen)
    ParseCertificate = True
End Function

'================================================
' AppendTranscriptMsg
'================================================
Private Sub AppendTranscriptMsg(ByVal hsType As Long, ByRef body() As Byte)
    Dim msg() As Byte
    msg = Concat(HsHdr(hsType, ArrayLen(body)), body)
    mTranscript = Concat(mTranscript, msg)
End Sub

'================================================
' TranscriptHash
'================================================
Private Function TranscriptHash() As Byte()
    TranscriptHash = Sha384(mTranscript)
End Function

' ------------------------------------------------------------------ helpers

'================================================
' HsHdr
'================================================
Private Function HsHdr(ByVal hsType As Long, ByVal n As Long) As Byte()
    Dim h() As Byte
    ReDim h(0 To 3)
    PutU8 h, 0, hsType
    PutU8 h, 1, (n \ 65536) And &HFF
    PutU8 h, 2, (n \ 256) And &HFF
    PutU8 h, 3, n And &HFF
    HsHdr = h
End Function

'================================================
' RecHdr
'================================================
Private Function RecHdr(ByVal ct As Long, ByVal n As Long) As Byte()
    Dim h() As Byte
    ReDim h(0 To 4)
    PutU8 h, 0, ct
    PutU16BE h, 1, TLS12
    PutU16BE h, 3, n
    RecHdr = h
End Function

'================================================
' SeqBytes
'================================================
Private Function SeqBytes(ByVal v As Double) As Byte()
    Dim b() As Byte
    Dim i   As Long
    ReDim b(0 To 7)
    For i = 7 To 0 Step -1
        b(i) = CByte(v - Int(v / 256#) * 256#)
        v = Int(v / 256#)
    Next i
    SeqBytes = b
End Function

'================================================
' AlertText
'================================================
Private Function AlertText(ByRef payload() As Byte) As String
    Dim level As Long
    Dim desc  As Long
    If ArrayLen(payload) < 2 Then
        AlertText = "malformed"
        Exit Function
    End If
    level = payload(0) And &HFF
    desc = payload(1) And &HFF
    AlertText = "level=" & level & " description=" & desc
End Function

'================================================
' EmptyBytes
'================================================
Private Function EmptyBytes() As Byte()
    Dim b() As Byte
    EmptyBytes = b
End Function

' ------------------------------------------------------------------ provider

' Windows SChannel is the default TLS provider: it supports the modern cipher
' suites and extensions (SNI, ECDHE) that custom stacks and older servers
' expect.  RDP_TLS_CUSTOM=1 keeps the in-project TLS 1.2 stack.

'================================================
' UseSchannel
'================================================
Private Function UseSchannel() As Boolean
    UseSchannel = (DbgEnv("RDP_TLS_CUSTOM") <> "1")
End Function

'================================================
' TlsActive
'================================================
Public Function TlsActive() As Boolean
    If UseSchannel() Then
        TlsActive = SchannelActive()
    Else
        TlsActive = TlsCustomActive()
    End If
End Function

'================================================
' TlsServerCertDer
'================================================
Public Function TlsServerCertDer() As Byte()
    If UseSchannel() Then
        TlsServerCertDer = SchannelServerCertDer()
    Else
        TlsServerCertDer = TlsCustomServerCertDer()
    End If
End Function

'================================================
' TlsConnect
'================================================
Public Function TlsConnect(ByVal sock As Long, ByVal host As String, ByRef logText As String) As Boolean
    If UseSchannel() Then
        TlsConnect = SchannelConnect(sock, host, logText)
    Else
        TlsConnect = TlsCustomConnect(sock, host, logText)
    End If
End Function

'================================================
' TlsSend
'================================================
Public Function TlsSend(ByVal sock As Long, ByRef data() As Byte, ByRef errText As String) As Boolean
    If UseSchannel() Then
        TlsSend = SchannelSend(sock, data, errText)
    Else
        TlsSend = TlsCustomSend(sock, data, errText)
    End If
End Function

'================================================
' TlsRecv
'================================================
Public Function TlsRecv(ByVal sock As Long, ByVal timeoutMs As Long, ByRef plain() As Byte, ByRef errText As String) As Long
    If UseSchannel() Then
        TlsRecv = SchannelRecv(sock, timeoutMs, plain, errText)
    Else
        TlsRecv = TlsCustomRecv(sock, timeoutMs, plain, errText)
    End If
End Function

'================================================
' TlsClose
'================================================
Public Sub TlsClose()
    If UseSchannel() Then
        SchannelClose
    Else
        TlsCustomClose
    End If
End Sub
