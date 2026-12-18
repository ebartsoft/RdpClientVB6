Attribute VB_Name = "modCredSsp"
Option Explicit

' CredSSP (MS-CSSP) client: TSRequest framing plus the NTLM handshake and
' pubKeyAuth signature. Runs inside the TLS tunnel established by modTls.

'================================================
' DerRaw
'================================================
Public Function DerRaw(ByVal tag As Long, ByRef content() As Byte) As Byte()
    Dim n     As Long
    Dim hdr() As Byte
    n = ArrayLen(content)
    hdr = Concat(NewBytes(1), PerLength(n))
    hdr(0) = CByte(tag)
    DerRaw = Concat(hdr, content)
End Function

' SPNEGO NegTokenResp carrying an NTLMSSP AUTHENTICATE (the client's last leg).
' shape is a bit mask of the optional fields, so the space can be enumerated:
'   bit0 (1) include negState [0]
'   bit1 (2) use negState = accept-incomplete (1) instead of accept-completed (0)
'   bit2 (4) include supportedMech [1]
'   bit3 (8) include mechListMIC [3] when one is available
' Shape 5 is the combination this server has so far been willing to parse.

'================================================
' SpnegoAuthEx
'================================================
Public Function SpnegoAuthEx(ByRef ntlm() As Byte, ByRef mechMic() As Byte, ByVal shape As Long) As Byte()
    Dim body()    As Byte
    Dim oidNtlm() As Byte
    oidNtlm = HexDecode("060A2B06010401823702020A")
    body = NewBytes(0)
    If (shape And 1) <> 0 Then
        If (shape And 2) <> 0 Then
            body = Concat(body, DerExplicit(&HA0, HexDecode("0A0101")))
        Else
            body = Concat(body, DerExplicit(&HA0, HexDecode("0A0100")))
        End If
    End If
    If (shape And 4) <> 0 Then
        body = Concat(body, DerExplicit(&HA1, oidNtlm))
    End If
    body = Concat(body, DerExplicit(&HA2, DerOctet(ntlm)))
    If (shape And 8) <> 0 And ArrayLen(mechMic) > 0 Then
        body = Concat(body, DerExplicit(&HA3, DerOctet(mechMic)))
    End If
    SpnegoAuthEx = DerRaw(&HA1, DerSeq(body))
End Function

' The DER-encoded mechTypes list exactly as SpnegoInit sends it; it is the
' input to the mechListMIC.

'================================================
' SpnegoMechTypes
'================================================
Public Function SpnegoMechTypes() As Byte()
    SpnegoMechTypes = DerSeq(HexDecode("060A2B06010401823702020A"))
End Function

' Same list wrapped in its [0] context tag, the other plausible MIC input.

'================================================
' SpnegoMechTypesTagged
'================================================
Public Function SpnegoMechTypesTagged() As Byte()
    SpnegoMechTypesTagged = DerExplicit(&HA0, SpnegoMechTypes())
End Function

' Sends one TSRequest and parses the reply into the caller's fields.

'================================================
' NlaExchange
'================================================
Private Function NlaExchange(ByVal sock As Long, ByRef req() As Byte, ByRef logText As String, ByRef version As Long, ByRef nego() As Byte, ByRef hasNego As Boolean, ByRef errCode As Long, ByRef hasErr As Boolean) As Boolean
    Dim rx()          As Byte
    Dim n             As Long
    Dim errText       As String
    Dim pubKeyAuth()  As Byte
    Dim hasPubKey     As Boolean
    Dim clientNonce() As Byte
    Dim hasNonce      As Boolean
    If Not TlsSend(sock, req, errText) Then
        logText = logText & "TLS send failed: " & errText & vbCrLf
        Exit Function
    End If
    n = TlsRecv(sock, 5000, rx, errText)
    If n <= 0 Then
        logText = logText & "no TSRequest response (" & n & "): " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "TSRequest response: " & n & " bytes" & vbCrLf
    If Not ParseTSRequest(rx, version, nego, hasNego, errCode, hasErr, pubKeyAuth, hasPubKey, clientNonce, hasNonce) Then
        logText = logText & "TSRequest parse failed" & vbCrLf
        Exit Function
    End If
    logText = logText & "server version=" & version & " nego=" & CStr(hasNego) & _
              " err=" & CStr(hasErr) & " pub=" & CStr(hasPubKey) & vbCrLf
    NlaExchange = True
End Function

' Pulls the NTLMSSP token out of a SPNEGO NegTokenResp ([2] OCTET STRING).
' Pulls the NTLMSSP token out of a SPNEGO NegTokenResp. The token is the last
' element, so locating the signature is sufficient and avoids DER walking.
' Pulls the NTLMSSP token out of a SPNEGO NegTokenResp: locate the signature,
' then read the length from the OCTET STRING header just in front of it, so
' the token is exactly what the server sent (the MIC depends on it).

'================================================
' SpnegoToken
'================================================
Public Function SpnegoToken(ByRef buf() As Byte) As Byte()
    Dim i As Long
    Dim n As Long
    Dim b As Long
    Dim L As Long
    n = ArrayLen(buf)
    If n < 8 Then Exit Function
    b = LBound(buf)
    For i = 0 To n - 8
        ' Nested Ifs, not one compound condition: VB6 And does not short-circuit,
        ' so buf(b + i - 4) would be evaluated (and raise error 9) at i = 0.
        If buf(b + i) = &H4E Then
            If buf(b + i + 1) = &H54 And buf(b + i + 2) = &H4C And buf(b + i + 3) = &H4D And buf(b + i + 4) = &H53 And buf(b + i + 5) = &H53 And buf(b + i + 6) = &H50 And buf(b + i + 7) = 0 Then
                L = n - i
                If i >= 4 Then
                    If buf(b + i - 4) = &H4 And buf(b + i - 3) = &H82 Then
                        L = CLng(buf(b + i - 2)) * 256 + CLng(buf(b + i - 1))
                    End If
                ElseIf i >= 3 Then
                    If buf(b + i - 3) = &H4 And buf(b + i - 2) = &H81 Then
                        L = CLng(buf(b + i - 1))
                    End If
                ElseIf i >= 2 Then
                    If buf(b + i - 2) = &H4 Then
                        L = CLng(buf(b + i - 1))
                    End If
                End If
                If L > n - i Then L = n - i
                If L > 0 Then SpnegoToken = DerBytes(buf, i, L)
                Exit Function
            End If
        End If
    Next i
End Function

'================================================
' SpnegoInit
'================================================
Public Function SpnegoInit(ByRef ntlm() As Byte) As Byte()
    Dim oidSpnego() As Byte
    Dim oidNtlm()   As Byte
    Dim mechList()  As Byte
    Dim negInit()   As Byte
    oidSpnego = HexDecode("06062B0601050502")
    oidNtlm = HexDecode("060A2B06010401823702020A")
    mechList = DerSeq(oidNtlm)
    If ArrayLen(ntlm) > 0 Then
        negInit = DerSeq(Concat(DerExplicit(&HA0, mechList), DerExplicit(&HA2, DerOctet(ntlm))))
    Else
        ' no optimistic token: mechTypes only, the acceptor answers with its
        ' preferred mechanism and the mechToken follows in the next leg
        negInit = DerSeq(DerExplicit(&HA0, mechList))
    End If
    SpnegoInit = DerRaw(&H60, Concat(oidSpnego, DerExplicit(&HA0, negInit)))
End Function

'================================================
' BuildTSRequest
'================================================
Public Function BuildTSRequest(ByVal version As Long, ByRef negoToken() As Byte, ByVal hasNego As Boolean, ByRef clientNonce() As Byte, ByVal hasNonce As Boolean, ByRef pubKeyAuth() As Byte, ByVal hasPubKey As Boolean, ByRef authInfo() As Byte, ByVal hasAuthInfo As Boolean) As Byte()
    Dim body()     As Byte
    Dim item()     As Byte
    Dim seqItem()  As Byte
    Dim negoData() As Byte
    body = DerExplicit(&HA0, DerInt(version))
    If hasNego Then
        item = DerExplicit(&HA0, DerOctet(negoToken))
        seqItem = DerSeq(item)
        negoData = DerSeq(seqItem)
        body = Concat(body, DerExplicit(&HA1, negoData))
    End If
    If hasAuthInfo Then
        body = Concat(body, DerExplicit(&HA2, DerOctet(authInfo)))
    End If
    If hasPubKey Then
        body = Concat(body, DerExplicit(&HA3, DerOctet(pubKeyAuth)))
    End If
    If hasNonce Then
        body = Concat(body, DerExplicit(&HA5, DerOctet(clientNonce)))
    End If
    BuildTSRequest = DerSeq(body)
End Function

'================================================
' ParseTSRequest
'================================================
Public Function ParseTSRequest(ByRef buf() As Byte, ByRef version As Long, ByRef negoToken() As Byte, ByRef hasNego As Boolean, ByRef errorCode As Long, ByRef hasError As Boolean, ByRef pubKeyAuth() As Byte, ByRef hasPubKey As Boolean, ByRef clientNonce() As Byte, ByRef hasNonce As Boolean) As Boolean
    Dim tag     As Long
    Dim cs      As Long
    Dim cl      As Long
    Dim pos     As Long
    Dim endPos  As Long
    Dim t2      As Long
    Dim c2      As Long
    Dim l2      As Long
    Dim t3      As Long
    Dim c3      As Long
    Dim l3      As Long
    Dim t4      As Long
    Dim c4      As Long
    Dim l4      As Long
    Dim sub1    As Long
    Dim sub1Len As Long
    version = 0
    hasNego = False
    hasError = False
    hasPubKey = False
    hasNonce = False
    If Not DerRead(buf, 0, tag, cs, cl) Then Exit Function
    If tag <> &H30 Then Exit Function
    pos = cs
    endPos = cs + cl
    Do While pos < endPos
        If Not DerRead(buf, pos, tag, cs, cl) Then Exit Function
        Select Case tag
            Case &HA0
                If DerRead(buf, cs, t2, c2, l2) Then
                    If t2 = &H2 Then version = IntValue(buf, c2, l2)
                End If
            Case &HA1
                ' [1] SEQUENCE OF SEQUENCE { [0] OCTET STRING }
                hasNego = False
                If DerRead(buf, cs, t2, c2, l2) Then
                    If t2 = &H30 Then
                        If DerRead(buf, c2, t3, c3, l3) Then
                            If t3 = &H30 Then
                                If DerFind(buf, c3, l3, &HA0, sub1, sub1Len) Then
                                    If DerRead(buf, sub1, t4, c4, l4) Then
                                        If t4 = &H4 Then
                                            negoToken = DerBytes(buf, c4, l4)
                                            hasNego = True
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Case &HA3
                If DerRead(buf, cs, t2, c2, l2) Then
                    If t2 = &H4 Then
                        pubKeyAuth = DerBytes(buf, c2, l2)
                        hasPubKey = True
                    End If
                End If
            Case &HA4
                If DerRead(buf, cs, t2, c2, l2) Then
                    If t2 = &H2 Then
                        errorCode = IntValue(buf, c2, l2)
                        hasError = True
                    End If
                End If
            Case &HA5
                If DerRead(buf, cs, t2, c2, l2) Then
                    If t2 = &H4 Then
                        clientNonce = DerBytes(buf, c2, l2)
                        hasNonce = True
                    End If
                End If
        End Select
        pos = cs + cl
    Loop
    ParseTSRequest = True
End Function

'================================================
' IntValue
'================================================
Private Function IntValue(ByRef buf() As Byte, ByVal start As Long, ByVal length As Long) As Long
    Dim i As Long
    Dim d As Double
    ' Build in Double: a 4-byte INTEGER such as errorCode 0x80090308 has the
    ' high bit set and would overflow a Long during accumulation.
    For i = 0 To length - 1
        d = d * 256# + CDbl(buf(start + i) And &HFF)
    Next i
    If d > 2147483647# Then d = d - 4294967296#
    IntValue = CLng(d)
End Function

' CredSSP v5+ client-to-server binding hash. The default is
' SHA256("CredSSP Client-To-Server Binding Hash" 0x00 || clientNonce || SPKI
' subjectPublicKey); RDP_PUB_VARIANT selects the other plausible encodings so
' the server can be used as the oracle.

'================================================
' CredSspBindingHash
'================================================
Public Function CredSspBindingHash(ByRef nonce() As Byte, ByRef certDer() As Byte) As Byte()
    Dim label()  As Byte
    Dim nul()    As Byte
    Dim pubKey() As Byte
    Dim v        As Long
    label = AsciiBytes("CredSSP Client-To-Server Binding Hash")
    nul = HexDecode("00")
    pubKey = SubjectPublicKeyFromCertDer(certDer)
    v = Val(DbgEnv("RDP_PUB_VARIANT"))
    Select Case v
        Case 1
            CredSspBindingHash = Sha256(Concat(label, Concat(nonce, pubKey)))
        Case 2
            CredSspBindingHash = Sha256(Concat(Concat(label, nul), Concat(nonce, SpkiFromCertDer(certDer))))
        Case 3
            CredSspBindingHash = Sha256(Concat(Concat(label, nul), Concat(pubKey, nonce)))
        Case 4
            CredSspBindingHash = Sha256(Concat(nonce, pubKey))
        Case Else
            CredSspBindingHash = Sha256(Concat(Concat(label, nul), Concat(nonce, pubKey)))
    End Select
End Function

' Rewrites a NegTokenResp's negState [0] ENUMERATED to accept-completed (0).
' Returns True when the field was found and changed.

'================================================
' SetNegStateCompleted
'================================================
Public Function SetNegStateCompleted(ByRef tok() As Byte) As Boolean
    Dim i As Long
    Dim n As Long
    n = ArrayLen(tok)
    For i = 0 To n - 3
        If tok(i) = &HA0 Then
            If tok(i + 1) = &H3 And tok(i + 2) = &HA Then
                If tok(i + 3) = 1 Then
                    If i + 4 <= n - 1 Then
                        If tok(i + 4) <> 0 Then
                            tok(i + 4) = 0
                            SetNegStateCompleted = True
                        Else
                            SetNegStateCompleted = True
                        End If
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

' CredSSP's last client message: TSCredentials (credType 1 + TSPasswordCreds,
' all strings UTF-16LE) sealed with the NLA context and carried in authInfo [2].
' The server does not answer it; MCS starts right after.

'================================================
' SendNlaCredentials
'================================================
Public Function SendNlaCredentials(ByVal sock As Long, ByVal dom As String, ByRef nonce() As Byte, ByRef logText As String) As Boolean
    Dim tsPwd()  As Byte
    Dim tsCred() As Byte
    Dim sealed() As Byte
    Dim req()    As Byte
    Dim errText  As String
    tsPwd = DerSeq(Concat(DerExplicit(&HA0, DerOctet(Utf16LeBytes(dom))), Concat(DerExplicit(&HA1, DerOctet(Utf16LeBytes(gUser))), DerExplicit(&HA2, DerOctet(Utf16LeBytes(gPassword))))))
    tsCred = DerSeq(Concat(DerExplicit(&HA0, DerInt(1)), DerExplicit(&HA1, DerOctet(tsPwd))))
    If Not NtlmSealSeq(tsCred, sealed, Val(DbgEnv("RDP_CRED_SEQ")), logText) Then
        logText = logText & "credentials sealing failed" & vbCrLf
        Exit Function
    End If
    req = BuildTSRequest(6, NewBytes(0), False, nonce, True, NewBytes(0), False, sealed, True)
    If Not TlsSend(sock, req, errText) Then
        logText = logText & "credentials send failed: " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "NLA credentials sent (" & ArrayLen(tsCred) & " bytes plaintext)" & vbCrLf
    SendNlaCredentials = True
End Function

' NLA driven by SSPI's Negotiate package: we hand it a mechTypes-only
' NegTokenInit and it emits the SPNEGO wrappers (and the NTLM token inside
' them) exactly as a Windows client would. pubKeyAuth comes from
' EncryptMessage, so no session key has to be exported by hand.

'================================================
' NlaConnectWrapped
'================================================
Public Function NlaConnectWrapped(ByVal sock As Long, ByVal host As String, ByRef logText As String) As Boolean
    Dim dom       As String
    Dim init()    As Byte
    Dim tok()     As Byte
    Dim req()     As Byte
    Dim nonce()   As Byte
    Dim pubKey()  As Byte
    Dim hash()    As Byte
    Dim sealed2() As Byte
    Dim version   As Long
    Dim nego()    As Byte
    Dim hasNego   As Boolean
    Dim errCode   As Long
    Dim hasErr    As Boolean
    Dim skey()    As Byte
    On Error GoTo Failed
    dom = gDomain
    If dom = "." Then dom = ""
    If Not NtlmInitPkg("Negotiate", host, gUser, dom, gPassword, logText) Then Exit Function
    nonce = RandomBytes(32)
    init = SpnegoInit(NewBytes(0))
    logText = logText & "seed NegTokenInit: " & HexEncode(init) & vbCrLf
    If Not NtlmStepEx2(init, False, NewBytes(0), tok, logText) Then Exit Function
    req = BuildTSRequest(6, tok, True, nonce, True, NewBytes(0), False, NewBytes(0), False)
    If Not NlaExchange(sock, req, logText, version, nego, hasNego, errCode, hasErr) Then Exit Function
    logText = logText & "wrapped msg2: " & HexEncode(nego) & vbCrLf
    If hasErr Then
        logText = logText & "server error 0x" & Hex$(errCode) & vbCrLf
        Exit Function
    End If
    If Not NtlmStepEx2(nego, True, ChannelBindingData(TlsServerCertDer()), tok, logText) Then Exit Function
    logText = logText & "wrapped authenticate: " & ArrayLen(tok) & " bytes" & vbCrLf
    ' SSPI leaves the SPNEGO state at accept-incomplete because it still expects
    ' the acceptor's final token. This server only parses a final NegTokenResp
    ' that declares accept-completed, so rewrite the ENUMERATED in place.
    If DbgEnv("RDP_WRAP_FORCE") <> "0" Then
        If SetNegStateCompleted(tok) Then
            logText = logText & "negState forced to accept-completed" & vbCrLf
        End If
    End If
    pubKey = SubjectPublicKeyFromCertDer(TlsServerCertDer())
    hash = CredSspBindingHash(nonce, TlsServerCertDer())
    ' The SPNEGO context is still incomplete at this point (ISC returns
    ' SEC_I_CONTINUE_NEEDED), so EncryptMessage is not usable; seal with the
    ' exported session key the NTLM context has already produced.
    skey = NtlmSessionKey()
    If ArrayLen(skey) <> 16 Then
        ' The SPNEGO context is still incomplete, so SSPI will not export the
        ' key; derive it from the authenticate it just built instead.
        skey = Ntlm2ExportedFromAuthenticate(SpnegoToken(tok), gUser, dom, gPassword)
        logText = logText & "session key from authenticate: " & ArrayLen(skey) & " bytes" & vbCrLf
    Else
        logText = logText & "session key from SSPI: 16 bytes" & vbCrLf
    End If
    If ArrayLen(skey) <> 16 Then
        logText = logText & "no session key available" & vbCrLf
        Exit Function
    End If
    logText = logText & "skeyhex " & HexEncode(skey) & vbCrLf
    logText = logText & "wraphauth " & HexEncode(tok) & vbCrLf
    Ntlm2UseSessionKey skey
    ' Optional: keep Windows' NTLM token but rebuild the SPNEGO wrapper around
    ' it, so our own mechListMIC can be included.
    If DbgEnv("RDP_WRAP_REWRAP") = "1" Then
        tok = SpnegoAuthEx(SpnegoToken(tok), NtlmMechListMic(SpnegoMechTypes()), Val(DbgEnv("RDP_SPNEGO_SHAPE")))
        logText = logText & "rewrapped: " & HexEncode(DerBytes(tok, 0, 40)) & vbCrLf
    End If
    If Not Ntlm2Seal(hash, sealed2) Then
        logText = logText & "pubKeyAuth sealing failed" & vbCrLf
        Exit Function
    End If
    If DbgEnv("RDP_NLA_NOPUB") = "1" Then
        req = BuildTSRequest(6, tok, True, nonce, True, NewBytes(0), False, NewBytes(0), False)
        If Not NlaExchange(sock, req, logText, version, nego, hasNego, errCode, hasErr) Then Exit Function
        logText = logText & "wrapped step4: err=" & CStr(hasErr) & " nego=" & CStr(hasNego) & _
                  " code=0x" & Hex$(errCode) & vbCrLf
        If hasErr Then Exit Function
        If hasNego Then
            logText = logText & "step4 token: " & HexEncode(nego) & vbCrLf
            ' Feed the acceptor's final token (it carries the mechListMIC) back
            ' into SSPI so the SPNEGO context reaches SEC_E_OK.
            If Not NtlmStepEx2(nego, True, NewBytes(0), tok, logText) Then
                logText = logText & "SPNEGO completion failed" & vbCrLf
                Exit Function
            End If
            logText = logText & "SPNEGO context complete" & vbCrLf
        End If
        If DbgEnv("RDP_NLA_STOP4") = "1" Then
        logText = logText & "stopping after SPNEGO completion (no pubKeyAuth)" & vbCrLf
        NlaConnectWrapped = True
        Exit Function
    End If
    ' The context should be complete now; seal with EncryptMessage.
        If Not NtlmSeal(hash, sealed2, logText) Then
            logText = logText & "pubKeyAuth sealing failed (post-auth)" & vbCrLf
            Exit Function
        End If
        If DbgEnv("RDP_STEP5_NEGO") = "1" Then
            req = BuildTSRequest(6, NewBytes(0), True, nonce, True, sealed2, True, NewBytes(0), False)
        ElseIf DbgEnv("RDP_STEP5_NEGO") = "2" Then
            ' bare NegTokenResp { negState = accept-completed }
            req = BuildTSRequest(6, DerRaw(&HA1, DerSeq(DerExplicit(&HA0, HexDecode("0A0100")))), True, nonce, True, sealed2, True, NewBytes(0), False)
        Else
            req = BuildTSRequest(6, NewBytes(0), False, nonce, True, sealed2, True, NewBytes(0), False)
        End If
        If Not NlaExchange(sock, req, logText, version, nego, hasNego, errCode, hasErr) Then Exit Function
        logText = logText & "wrapped step5: err=" & CStr(hasErr) & " code=0x" & Hex$(errCode) & vbCrLf
        If hasErr Then Exit Function
        NlaConnectWrapped = True
        Exit Function
    End If
    req = BuildTSRequest(6, tok, True, nonce, True, sealed2, True, NewBytes(0), False)
    If Not NlaExchange(sock, req, logText, version, nego, hasNego, errCode, hasErr) Then Exit Function
    logText = logText & "wrapped final: err=" & CStr(hasErr) & " code=0x" & Hex$(errCode) & vbCrLf
    If hasErr Then Exit Function
    NlaConnectWrapped = True
    Exit Function
Failed:
    logText = logText & "NLA(wrapped) exception " & Err.Number & ": " & Err.Description & vbCrLf
End Function

' Full NLA exchange over an established TLS tunnel.

'================================================
' NlaConnect
'================================================
Public Function NlaConnect(ByVal sock As Long, ByVal host As String, ByRef logText As String) As Boolean
    Dim negotiate()  As Byte
    Dim challenge()  As Byte
    Dim headLen      As Long
    Dim auth()       As Byte
    Dim nonce()      As Byte
    Dim req()        As Byte
    Dim rx()         As Byte
    Dim n            As Long
    Dim version      As Long
    Dim nego()       As Byte
    Dim hasNego      As Boolean
    Dim errCode      As Long
    Dim hasErr       As Boolean
    Dim pubResp()    As Byte
    Dim hasPubResp   As Boolean
    Dim respNonce()  As Byte
    Dim hasRespNonce As Boolean
    Dim spki()       As Byte
    Dim pubKey()     As Byte
    Dim hash()       As Byte
    Dim sealed2()    As Byte
    Dim errText      As String
    Dim dom          As String
    Dim mechMic()    As Byte
    Dim shape        As Long
    Dim cut          As Long
    Dim sspi         As Boolean
    Dim okSeal       As Boolean
    Dim multi        As Boolean
    Dim shape2       As Long
    If Len(gUser) = 0 Or Len(gPassword) = 0 Then
        logText = logText & "NLA needs explicit credentials (user and password)" & vbCrLf
        Exit Function
    End If
    On Error GoTo Failed
    If DbgEnv("RDP_NLA_WRAP") = "1" Then
        NlaConnect = NlaConnectWrapped(sock, host, logText)
        Exit Function
    End If
    ' "." means a local account on the target: NTLM wants an empty domain,
    ' not our own computer name.
    dom = gDomain
    If dom = "." Then dom = ""
    sspi = (DbgEnv("RDP_NLA_LEGACY") <> "1")
    logText = logText & "sspi=" & CStr(sspi) & " spnego=" & CStr(DbgEnv("RDP_NLA_SPNEGO") = "1") & vbCrLf
    If sspi Then
        If Not NtlmInitEx(host, gUser, dom, gPassword, logText) Then Exit Function
        If Not NtlmFirstToken(negotiate, logText) Then Exit Function
    Else
        negotiate = NtlmNegotiate()
    End If
    logText = logText & "NTLM negotiate: " & ArrayLen(negotiate) & " bytes" & vbCrLf
    logText = logText & "negohex " & HexEncode(negotiate) & vbCrLf
    nonce = RandomBytes(32)
    multi = (DbgEnv("RDP_NLA_MULTI") = "1")
    shape2 = Val(DbgEnv("RDP_SPNEGO_SHAPE2"))
    If Len(DbgEnv("RDP_SPNEGO_SHAPE2")) = 0 Then shape2 = 1
    If multi Then
        ' Non-optimistic SPNEGO: mechTypes first, then the mechToken in its own
        ' leg. The server only creates the NTLM context once it has chosen the
        ' mechanism and received our NEGOTIATE.
        req = BuildTSRequest(6, SpnegoInit(NewBytes(0)), True, nonce, True, NewBytes(0), False, NewBytes(0), False)
        If Not NlaExchange(sock, req, logText, version, nego, hasNego, errCode, hasErr) Then Exit Function
        logText = logText & "leg1: " & HexEncode(nego) & vbCrLf
        If hasErr Then
            logText = logText & "server error code 0x" & Hex$(errCode) & vbCrLf
            Exit Function
        End If
        req = BuildTSRequest(6, SpnegoAuthEx(negotiate, NewBytes(0), shape2), True, NewBytes(0), False, NewBytes(0), False, NewBytes(0), False)
    ElseIf DbgEnv("RDP_NLA_SPNEGO") <> "1" Then
        logText = logText & "spnego disabled: raw NTLM" & vbCrLf
        req = BuildTSRequest(6, negotiate, True, nonce, True, NewBytes(0), False, NewBytes(0), False)
    Else
        req = BuildTSRequest(6, SpnegoInit(negotiate), True, nonce, True, NewBytes(0), False, NewBytes(0), False)
    End If
    If Not NlaExchange(sock, req, logText, version, nego, hasNego, errCode, hasErr) Then Exit Function
    If hasErr Then
        logText = logText & "server error code 0x" & Hex$(errCode) & vbCrLf
        Exit Function
    End If
    If Not hasNego Then
        logText = logText & "server sent no NTLM challenge" & vbCrLf
        Exit Function
    End If
    logText = logText & "respnegohex " & HexEncode(nego) & vbCrLf
    challenge = SpnegoToken(nego)
    If ArrayLen(challenge) = 0 Then challenge = nego
    logText = logText & "challenge len " & ArrayLen(challenge) & vbCrLf
    headLen = ArrayLen(challenge)
    If headLen > 24 Then headLen = 24
    logText = logText & "challenge head: " & HexEncode(DerBytes(challenge, 0, headLen)) & vbCrLf
    logText = logText & "chalhex " & HexEncode(challenge) & vbCrLf
    logText = logText & "NTLM challenge: " & ArrayLen(challenge) & " bytes, " & _
              AvPairDump(challenge) & vbCrLf
    ' "." means a local account on the target: NTLM wants an empty domain,
    ' not our own computer name.
    If sspi Then
        If Not NtlmNextTokenEx(challenge, ChannelBindingData(TlsServerCertDer()), auth, logText) Then
            logText = logText & "SSPI did not produce an authenticate token" & vbCrLf
            Exit Function
        End If
    Else
        NtlmTargetName = "TERMSRV/" & host
        auth = NtlmAuthenticate(negotiate, challenge, TlsServerCertDer(), gUser, dom, gPassword, ComputerNameW(), errText)
    End If
    If ArrayLen(auth) = 0 Then
        logText = logText & "NTLM authenticate failed: " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "NTLM authenticate: " & ArrayLen(auth) & " bytes" & vbCrLf
    logText = logText & "authenticate:" & vbCrLf & HexDump(auth, 420) & vbCrLf
    logText = logText & "authhex " & HexEncode(auth) & vbCrLf
    ' CredSSP v5+: pubKeyAuth is the NTLM-sealed SHA-256 of
    ' "CredSSP Client-To-Server Binding Hash\0" + ClientNonce + SubjectPublicKey.
    pubKey = SubjectPublicKeyFromCertDer(TlsServerCertDer())
    hash = CredSspBindingHash(nonce, TlsServerCertDer())
    logText = logText & "pubKey " & ArrayLen(pubKey) & " bytes, hash=" & HexEncode(hash) & vbCrLf
    logText = logText & "noncehex " & HexEncode(nonce) & vbCrLf
    logText = logText & "certhex " & HexEncode(TlsServerCertDer()) & vbCrLf
    If sspi Then
        okSeal = NtlmSeal(hash, sealed2, logText)
    Else
        okSeal = Ntlm2Seal(hash, sealed2)
    End If
    If Not okSeal Then
        logText = logText & "pubKeyAuth sealing failed" & vbCrLf
        Exit Function
    End If
    logText = logText & "pubKeyAuth: " & ArrayLen(sealed2) & " bytes" & vbCrLf
    ' SPNEGO mechListMIC over the DER-encoded mechTypes, signed with the NTLM
    ' client-to-server keys that NtlmAuthenticate has just derived.
    mechMic = NtlmMechListMic(SpnegoMechTypes())
    Select Case Val(DbgEnv("RDP_MIC_VARIANT"))
        Case 1: mechMic = NtlmMechListMic(SpnegoMechTypesTagged())
        Case 2: mechMic = NtlmMechListMicDirect(SpnegoMechTypes())
        Case 3: mechMic = NtlmMechListMicDirect(SpnegoMechTypesTagged())
    End Select
    If ArrayLen(mechMic) > 0 Then
        logText = logText & "mechListMIC: " & HexEncode(mechMic) & vbCrLf
    Else
        logText = logText & "mechListMIC: none (no session keys)" & vbCrLf
    End If
    shape = Val(DbgEnv("RDP_SPNEGO_SHAPE"))
    If Len(DbgEnv("RDP_SPNEGO_SHAPE")) = 0 Then shape = 5
    logText = logText & "spnego shape=" & shape & vbCrLf
    If version < 5 Then version = 5
    ' MS-CSSP: clientNonce belongs to the first TSRequest only; re-sending it in
    ' the third makes the server treat the message as a new exchange.
    If DbgEnv("RDP_NLA_SPNEGO") <> "1" Then
        If Val(DbgEnv("RDP_NLA_NOPUB")) = 1 Then
            req = BuildTSRequest(version, auth, True, nonce, True, NewBytes(0), False, NewBytes(0), False)
        Else
            req = BuildTSRequest(version, auth, True, nonce, True, sealed2, True, NewBytes(0), False)
        End If
    ElseIf Val(DbgEnv("RDP_NLA_NOPUB")) = 1 Then
        req = BuildTSRequest(version, SpnegoAuthEx(auth, mechMic, shape), True, nonce, True, NewBytes(0), False, NewBytes(0), False)
    Else
        req = BuildTSRequest(version, SpnegoAuthEx(auth, mechMic, shape), True, nonce, True, sealed2, True, NewBytes(0), False)
    End If
    cut = ArrayLen(req)
    If cut > 64 Then cut = 64
    logText = logText & "spnego req head: " & HexEncode(DerBytes(req, 0, cut)) & vbCrLf
    If Not TlsSend(sock, req, errText) Then
        logText = logText & "TLS send failed: " & errText & vbCrLf
        Exit Function
    End If
    n = TlsRecv(sock, 5000, rx, errText)
    If n <= 0 Then
        logText = logText & "no final TSRequest response (" & n & "): " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "final response: " & n & " bytes" & vbCrLf
    logText = logText & "finalhex " & HexEncode(rx) & vbCrLf
    If ParseTSRequest(rx, version, nego, hasNego, errCode, hasErr, pubResp, hasPubResp, respNonce, hasRespNonce) Then
        logText = logText & "final: version=" & version & " err=" & CStr(hasErr) & _
                  " code=0x" & Hex$(errCode) & vbCrLf
        If hasErr Then Exit Function
    End If
    ' CredSSP is not finished until the client hands over its credentials.
    If sspi Then
        If Not SendNlaCredentials(sock, dom, nonce, logText) Then Exit Function
    End If
    NlaConnect = True
    Exit Function
Failed:
    logText = logText & "NLA exception " & Err.Number & ": " & Err.Description & vbCrLf
End Function
