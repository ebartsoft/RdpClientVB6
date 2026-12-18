Attribute VB_Name = "modNtlm2"
Option Explicit

' Negotiate flags (MS-NLMP 2.2.2.5)
Private Const NEG_UNICODE As Long = &H1&
Private Const NEG_OEM As Long = &H2&
Private Const NEG_REQUEST_TARGET As Long = &H4&
Private Const NEG_SIGN As Long = &H10&
Private Const NEG_SEAL As Long = &H20&
Private Const NEG_NTLM As Long = &H200&
Private Const NEG_ALWAYS_SIGN As Long = &H8000&
Private Const NEG_EXTENDED_SESSIONSECURITY As Long = &H80000&
Private Const NEG_TARGET_INFO As Long = &H800000&
Private Const NEG_VERSION As Long = &H2000000
Private Const NEG_128 As Long = &H20000000
Private Const NEG_KEY_EXCH As Long = &H40000000
Private Const NEG_56 As Long = -2147483648     ' &H80000000
' AV pair ids
Private Const AV_EOL As Long = 0
Private Const AV_FLAGS As Long = 6
Private Const AV_TIMESTAMP As Long = 7
Private Const AV_SINGLE_HOST As Long = 8
Private Const AV_TARGET_NAME As Long = 9
Private Const AV_CHANNEL_BINDINGS As Long = 10
' MIC present (MS-NLMP 2.2.2.1 MsvAvFlags)
Private Const AV_FLAG_MIC_PRESENT As Long = &H2&
' NTLMv2 (MS-NLMP) implemented in-project, including the parts SSPI will not
' give us:
'   * explicit credentials (this process's restricted token makes SSPI's
'     "current user" credentials anonymous)
'   * the CredSSP MIC (MsvAvFlags/MsvAvMic), which SSPI never inserts
'   * NTLM SEAL for CredSSP pubKeyAuth
'
' Primitives: MD4/MD5 from CryptoAPI, HMAC-MD5 built on MD5, RC4 in VB6.
' Known-answer tests live in modTest (MS-NLMP 4.2.4 vectors).
' SPN handed to the server as MsvAvTargetName ("TERMSRV/host"); set by the
' CredSSP caller. SSPI always includes it, and the server uses it to pick the
' account the target name refers to.
Public NtlmTargetName   As String
' module state for sealing
Private mExportedKey()  As Byte
Private mSignKey()      As Byte
Private mSealKey()      As Byte
Private mSealSeq        As Long
Private mRc4S(0 To 255) As Byte
Private mRc4I           As Long
Private mRc4J           As Long
' ------------------------------------------------------------------ hashes

'================================================
' Md4
'================================================
Public Function Md4(ByRef data() As Byte) As Byte()
    Md4 = HashWith(CALG_MD4, data, 16)
End Function

'================================================
' Md5
'================================================
Public Function Md5(ByRef data() As Byte) As Byte()
    Md5 = HashWith(CALG_MD5, data, 16)
End Function

'================================================
' Sha1
'================================================
Public Function Sha1(ByRef data() As Byte) As Byte()
    Sha1 = HashWith(CALG_SHA1, data, 20)
End Function

' RC4 state, exposed so the RDP security layer can keep a running stream.

'================================================
' Rc4Init
'================================================
Public Sub Rc4Init(ByRef key() As Byte)
    Rc4Setup key
End Sub

'================================================
' Rc4Crypt
'================================================
Public Function Rc4Crypt(ByRef data() As Byte) As Byte()
    Rc4Crypt = Rc4Apply(data)
End Function

'================================================
' HmacMd5
'================================================
Public Function HmacMd5(ByRef key() As Byte, ByRef data() As Byte) As Byte()
    Dim k()     As Byte
    Dim ipad()  As Byte
    Dim opad()  As Byte
    Dim inner() As Byte
    Dim i       As Long
    Dim n       As Long
    k = key()
    n = ArrayLen(k)
    If n > 64 Then
        k = Md5(k)
        n = ArrayLen(k)
    End If
    ReDim ipad(0 To 63)
    ReDim opad(0 To 63)
    For i = 0 To 63
        If i < n Then
            ipad(i) = (k(LBound(k) + i) And &HFF) Xor &H36
            opad(i) = (k(LBound(k) + i) And &HFF) Xor &H5C
        Else
            ipad(i) = &H36
            opad(i) = &H5C
        End If
    Next i
    inner = Md5(Concat(ipad, data))
    HmacMd5 = Md5(Concat(opad, inner))
End Function

'================================================
' HashWith
'================================================
Private Function HashWith(ByVal algid As Long, ByRef data() As Byte, ByVal outLen As Long) As Byte()
    Dim hProv  As Long
    Dim hHash  As Long
    Dim out()  As Byte
    Dim n      As Long
    Dim lenOut As Long
    If Not AcquireProvider(hProv) Then Exit Function
    If CryptCreateHash(hProv, algid, 0&, 0&, hHash) = 0 Then
        CryptReleaseContext hProv, 0&
        Exit Function
    End If
    n = ArrayLen(data)
    If n > 0 Then
        If CryptHashData(hHash, VarPtr(data(LBound(data))), n, 0&) = 0 Then
            CryptDestroyHash hHash
            CryptReleaseContext hProv, 0&
            Exit Function
        End If
    End If
    lenOut = outLen
    ReDim out(0 To outLen - 1)
    If CryptGetHashParam(hHash, HP_HASHVAL, VarPtr(out(0)), lenOut, 0&) <> 0 Then
        HashWith = out
    End If
    CryptDestroyHash hHash
    CryptReleaseContext hProv, 0&
End Function

' ------------------------------------------------------------------ RC4

'================================================
' Rc4Setup
'================================================
Private Sub Rc4Setup(ByRef key() As Byte)
    Dim i As Long
    Dim j As Long
    Dim t As Long
    Dim n As Long
    n = ArrayLen(key)
    If n <= 0 Then Exit Sub
    For i = 0 To 255
        mRc4S(i) = i
    Next i
    j = 0
    For i = 0 To 255
        j = (j + CLng(mRc4S(i)) + CLng(key(LBound(key) + (i Mod n)))) And &HFF
        t = mRc4S(i)
        mRc4S(i) = mRc4S(j)
        mRc4S(j) = t
    Next i
    mRc4I = 0
    mRc4J = 0
End Sub

'================================================
' Rc4Apply
'================================================
Private Function Rc4Apply(ByRef data() As Byte) As Byte()
    Dim out() As Byte
    Dim n     As Long
    Dim i     As Long
    Dim t     As Long
    n = ArrayLen(data)
    If n <= 0 Then Exit Function
    ReDim out(0 To n - 1)
    For i = 0 To n - 1
        mRc4I = (mRc4I + 1) And &HFF
        mRc4J = (mRc4J + mRc4S(mRc4I)) And &HFF
        t = mRc4S(mRc4I)
        mRc4S(mRc4I) = mRc4S(mRc4J)
        mRc4S(mRc4J) = t
        out(i) = (data(LBound(data) + i) And &HFF) Xor mRc4S((CLng(mRc4S(mRc4I)) + CLng(mRc4S(mRc4J))) And &HFF)
    Next i
    Rc4Apply = out
End Function

' ------------------------------------------------------------------ NTLMv2

' NTOWFv2 = HMAC_MD5(MD4(UTF16LE(password)), UTF16LE(UCase(user) & domain))

'================================================
' NtlmV2Hash
'================================================
Public Function NtlmV2Hash(ByVal password As String, ByVal user As String, ByVal domain As String) As Byte()
    Dim ntHash()   As Byte
    Dim identity() As Byte
    ntHash = Md4(Utf16LeBytes(password))
    identity = Utf16LeBytes(UCase$(user) & domain)
    NtlmV2Hash = HmacMd5(ntHash, identity)
End Function

' HMAC_MD5(NTOWFv2, serverChallenge & blob) -- exposed for the KAT.

'================================================
' NtlmV2Proof
'================================================
Public Function NtlmV2Proof(ByRef ntowf() As Byte, ByRef serverChallenge() As Byte, ByRef blob() As Byte) As Byte()
    NtlmV2Proof = HmacMd5(ntowf, Concat(serverChallenge, blob))
End Function

' Builds the Negotiate message (with Version field).

'================================================
' NtlmNegotiate
'================================================
Public Function NtlmNegotiate() As Byte()
    Dim b()   As Byte
    Dim flags As Long
    ' Exactly the flags a Windows 10 client offers (SSPI's NEGOTIATE):
    ' UNICODE|OEM|REQUEST_TARGET|SIGN|SEAL|LM_KEY|NTLM|ALWAYS_SIGN|
    ' EXT_SESSIONSECURITY|VERSION|128|KEY_EXCH|56. Note TARGET_INFO is a
    ' server-side flag and is deliberately not offered here.
    flags = &HE20882B7
    ReDim b(0 To 39)
    b(0) = Asc("N"): b(1) = Asc("T"): b(2) = Asc("L"): b(3) = Asc("M")
    b(4) = Asc("S"): b(5) = Asc("S"): b(6) = Asc("P"): b(7) = 0
    PutU32LE b, 8, 1
    PutU32LE b, 12, flags
    PutU32LE b, 16, 0
    PutU32LE b, 20, 0
    PutU32LE b, 24, 0
    PutU32LE b, 28, 0
    ' Version: 6.1 build 7601, NTLMSSP revision 15
    b(32) = &HA: b(33) = &H0: b(34) = &H61: b(35) = &H4A
    b(36) = 0: b(37) = 0: b(38) = 0: b(39) = &HF
    NtlmNegotiate = b
End Function

' Parses a CHALLENGE_MESSAGE, returning the server challenge, its AV pairs and
' the negotiated flags.

'================================================
' NtlmParseChallenge
'================================================
Public Function NtlmParseChallenge(ByRef token() As Byte, ByRef serverChallenge() As Byte, ByRef targetInfo() As Byte, ByRef flags As Long) As Boolean
    Dim n     As Long
    Dim tiLen As Long
    Dim tiOff As Long
    NtlmParseChallenge = False
    n = ArrayLen(token)
    If n < 32 Then Exit Function
    If token(0) <> Asc("N") Or token(8) <> 2 Then Exit Function
    flags = U32LE(token, 20)
    serverChallenge = DerBytes(token, 24, 8)
    tiLen = U16LE(token, 40)
    tiOff = U32LE(token, 44)
    If tiLen > 0 And tiOff + tiLen <= n Then
        targetInfo = DerBytes(token, tiOff, tiLen)
    Else
        targetInfo = NewBytes(0)
    End If
    NtlmParseChallenge = True
End Function

' Builds the Authenticate message, including the CredSSP MIC.

'================================================
' NtlmAuthenticate
'================================================
Public Function NtlmAuthenticate(ByRef negotiateToken() As Byte, ByRef challengeToken() As Byte, ByRef serverCertDer() As Byte, ByVal user As String, ByVal domain As String, ByVal password As String, ByVal workstation As String, ByRef errText As String) As Byte()
    Dim serverChallenge() As Byte
    Dim targetInfo()      As Byte
    Dim serverFlags       As Long
    Dim ntowf()           As Byte
    Dim clientChallenge() As Byte
    Dim ft                As FileTimeType
    Dim stamp()           As Byte
    Dim av()              As Byte
    Dim blob()            As Byte
    Dim proof()           As Byte
    Dim lmResp()          As Byte
    Dim ntResp()          As Byte
    Dim sessionKey()      As Byte
    Dim encKey()          As Byte
    Dim flags             As Long
    Dim domB()            As Byte
    Dim userB()           As Byte
    Dim wsB()             As Byte
    Dim msg()             As Byte
    Dim off               As Long
    Dim mic()             As Byte
    Dim micInput()        As Byte
    Dim cbt()             As Byte
    If Not NtlmParseChallenge(challengeToken, serverChallenge, targetInfo, serverFlags) Then
        errText = "bad NTLM challenge"
        Exit Function
    End If
    If (serverFlags And NEG_UNICODE) = 0 Then
        errText = "server does not offer NTLM Unicode"
        Exit Function
    End If
    ' Echo the negotiated flags exactly: Windows compares them with the ones it
    ' sent in the challenge and rejects the token on any mismatch.
    flags = serverFlags And Not &H20000&   ' the reserved bit SSPI clears
    ntowf = NtlmV2Hash(password, user, domain)
    clientChallenge = RandomBytes(8)
    GetSystemTimeAsFileTime ft
    stamp = NewBytes(8)
    PutU32LE stamp, 0, ft.dwLowDateTime
    PutU32LE stamp, 4, ft.dwHighDateTime
    ' RFC 5929 tls-server-end-point channel binding (CredSSP Extended Protection)
    cbt = ChannelBindingsHash(serverCertDer)
    If DbgEnv("RDP_NO_CBT") = "1" Then cbt = NewBytes(0)
    av = MergeAvPairs(targetInfo, stamp, cbt)
    ' NTLMv2 blob: resp type/version, reserved, timestamp, client challenge,
    ' reserved, AV pairs
    blob = NewBytes(8)
    blob(0) = 1
    blob(1) = 1
    blob = Concat(blob, stamp)
    blob = Concat(blob, clientChallenge)
    blob = Concat(blob, NewBytes(4))
    blob = Concat(blob, av)
    proof = NtlmV2Proof(ntowf, serverChallenge, blob)
    ntResp = Concat(proof, blob)
    lmResp = Concat(HmacMd5(ntowf, Concat(serverChallenge, clientChallenge)), clientChallenge)
    sessionKey = HmacMd5(ntowf, proof)
    If (flags And NEG_KEY_EXCH) <> 0 Then
        mExportedKey = RandomBytes(16)
        encKey = Rc4WithKey(sessionKey, mExportedKey)
    Else
        mExportedKey = sessionKey
        encKey = NewBytes(0)
    End If
    domB = Utf16LeBytes(domain)
    userB = Utf16LeBytes(user)
    wsB = Utf16LeBytes(workstation)
    ' fixed part: 88 bytes with MIC, 72 without
    off = 88
    msg = NewBytes(off)
    msg(0) = Asc("N"): msg(1) = Asc("T"): msg(2) = Asc("L"): msg(3) = Asc("M")
    msg(4) = Asc("S"): msg(5) = Asc("S"): msg(6) = Asc("P"): msg(7) = 0
    PutU32LE msg, 8, 3
    PutField msg, 12, lmResp, off
    PutField msg, 20, ntResp, off
    PutField msg, 28, domB, off
    PutField msg, 36, userB, off
    PutField msg, 44, wsB, off
    PutField msg, 52, encKey, off
    PutU32LE msg, 60, flags
    msg(64) = &HA: msg(65) = &H0: msg(66) = &H61: msg(67) = &H4A
    msg(68) = 0: msg(69) = 0: msg(70) = 0: msg(71) = &HF
    msg = Concat(msg, lmResp)
    msg = Concat(msg, ntResp)
    msg = Concat(msg, domB)
    msg = Concat(msg, userB)
    msg = Concat(msg, wsB)
    msg = Concat(msg, encKey)
    ' MIC = HMAC_MD5(ExportedSessionKey, negotiate || challenge || authenticate)
    micInput = Concat(negotiateToken, challengeToken)
    micInput = Concat(micInput, msg)
    mic = HmacMd5(mExportedKey, micInput)
    For off = 0 To 15
        msg(72 + off) = mic(off)
    Next off
    SetSealKeys
    NtlmAuthenticate = msg
End Function

' SEAL (MS-NLMP 3.4.5): signature || RC4(plaintext)

'================================================
' Ntlm2Seal
'================================================
Public Function Ntlm2Seal(ByRef plain() As Byte, ByRef sealedOut() As Byte) As Boolean
    Dim checksum() As Byte
    Dim sig()      As Byte
    Dim cipher()   As Byte
    Dim seqBytes() As Byte
    Ntlm2Seal = False
    If ArrayLen(mExportedKey) <> 16 Then Exit Function
    seqBytes = NewBytes(4)
    PutU32LE seqBytes, 0, mSealSeq
    checksum = HmacMd5(mSignKey, Concat(seqBytes, plain))
    ReDim Preserve checksum(0 To 7)
    Rc4Setup mSealKey
    checksum = Rc4Apply(checksum)
    cipher = Rc4Apply(plain)
    sig = NewBytes(4)
    sig(0) = 1
    sig = Concat(sig, checksum)
    sig = Concat(sig, seqBytes)
    sealedOut = Concat(sig, cipher)
    mSealSeq = mSealSeq + 1
    Ntlm2Seal = True
End Function

' SPNEGO mechListMIC (MS-SPNG 4.1.4): the negotiated mechanism signs the
' DER-encoded mechTypes list. For NTLM that is a SIGN token (MS-NLMP 3.4.4.2):
' version || RC4(checksum) || seqnum, where checksum is the first 8 bytes of
' HMAC_MD5(signKey, seqnum || message). It has its own sequence counter, so it
' does not disturb the CredSSP pubKeyAuth seal sequence.

'================================================
' NtlmMechListMic
'================================================
Public Function NtlmMechListMic(ByRef msg() As Byte) As Byte()
    Dim checksum()       As Byte
    Dim sig()            As Byte
    Dim seqBytes(0 To 3) As Byte
    If ArrayLen(mSignKey) <> 16 Or ArrayLen(mSealKey) <> 16 Then Exit Function
    checksum = HmacMd5(mSignKey, Concat(seqBytes, msg))
    ReDim Preserve checksum(0 To 7)
    Rc4Setup mSealKey
    checksum = Rc4Apply(checksum)
    sig = NewBytes(4)
    sig(0) = 1
    NtlmMechListMic = Concat(Concat(sig, checksum), seqBytes)
End Function

' Self-test hook: installs an exported session key so the SIGN construction can
' be exercised without a live exchange.

#If DEBUG_BUILD Then
'================================================
' Ntlm2SetTestKey
'================================================
Public Sub Ntlm2SetTestKey(ByRef key() As Byte)
    mExportedKey = key
    SetSealKeys
End Sub
#End If

' Installs an exported session key obtained from SSPI (Same key that
' NtlmAuthenticate would derive by hand) so the seal can be produced without
' the hand-rolled exchange.

'================================================
' Ntlm2UseSessionKey
'================================================
Public Sub Ntlm2UseSessionKey(ByRef key() As Byte)
    mExportedKey = key
    SetSealKeys
End Sub

' Recovers the exported session key from an AUTHENTICATE message, so a token
' built by SSPI can still be sealed for CredSSP pubKeyAuth:
'   SessionBaseKey = HMAC_MD5(NTOWFv2, NTProofStr)
'   ExportedKey    = KEY_EXCH ? RC4(SessionBaseKey, EncryptedRandomSessionKey)
'                             : SessionBaseKey

'================================================
' Ntlm2ExportedFromAuthenticate
'================================================
Public Function Ntlm2ExportedFromAuthenticate(ByRef auth() As Byte, ByVal user As String, ByVal domain As String, ByVal password As String) As Byte()
    Dim n            As Long
    Dim ntLen        As Long
    Dim ntOff        As Long
    Dim keyLen       As Long
    Dim keyOff       As Long
    Dim flags        As Long
    Dim proof()      As Byte
    Dim ntowf()      As Byte
    Dim sessionKey() As Byte
    Dim encKey()     As Byte
    n = ArrayLen(auth)
    If n < 64 Then Exit Function
    If auth(LBound(auth)) <> Asc("N") Then Exit Function
    If auth(LBound(auth) + 8) <> 3 Then Exit Function
    ntLen = U16LE(auth, 20)
    ntOff = U32LE(auth, 24)
    If ntLen < 16 Then Exit Function
    If ntOff + ntLen > n Then Exit Function
    proof = DerBytes(auth, ntOff, 16)
    flags = U32LE(auth, 60)
    ntowf = NtlmV2Hash(password, user, domain)
    sessionKey = HmacMd5(ntowf, proof)
    If (flags And NEG_KEY_EXCH) <> 0 Then
        keyLen = U16LE(auth, 52)
        keyOff = U32LE(auth, 56)
        If keyLen <> 16 Then Exit Function
        If keyOff + keyLen > n Then Exit Function
        encKey = DerBytes(auth, keyOff, 16)
        Ntlm2ExportedFromAuthenticate = Rc4WithKey(sessionKey, encKey)
    Else
        Ntlm2ExportedFromAuthenticate = sessionKey
    End If
End Function

' Alternative mechListMIC form: HMAC_MD5 keyed directly with the exported
' session key instead of the NTLM SIGN construction.

'================================================
' NtlmMechListMicDirect
'================================================
Public Function NtlmMechListMicDirect(ByRef msg() As Byte) As Byte()
    If ArrayLen(mExportedKey) <> 16 Then Exit Function
    NtlmMechListMicDirect = HmacMd5(mExportedKey, msg)
End Function

' MsvAvChannelBindings for a CredSSP tls-server-end-point channel binding.
' MS-NLMP wants the MD5 of the serialized gss_channel_bindings structure:
' four empty address fields (address type and length, 4 bytes each) followed
' by the application-data length and bytes -- a 20-byte header, no offsets.
' Verified byte for byte against SSPI (see modTest), which is the same code
' path the real server uses to compare.

'================================================
' ChannelBindingsHash
'================================================
Public Function ChannelBindingsHash(ByRef serverCertDer() As Byte) As Byte()
    ChannelBindingsHash = ChannelBindingsHashFromData(ChannelBindingData(serverCertDer))
End Function

' RFC 5929 tls-server-end-point application data for the channel binding.

'================================================
' ChannelBindingData
'================================================
Public Function ChannelBindingData(ByRef serverCertDer() As Byte) As Byte()
    ChannelBindingData = Concat(AsciiBytes("tls-server-end-point:"), Sha256(serverCertDer))
End Function

'================================================
' ChannelBindingsHashFromData
'================================================
Public Function ChannelBindingsHashFromData(ByRef appData() As Byte) As Byte()
    Dim hdr() As Byte
    hdr = NewBytes(20)
    PutU32LE hdr, 16, ArrayLen(appData)
    ChannelBindingsHashFromData = Md5(Concat(hdr, appData))
End Function

' ------------------------------------------------------------------ helpers

' Diagnostic helper for the SSPI seal cross-check.

'================================================
' SetSealKeys
'================================================
Private Sub SetSealKeys
    Dim k() As Byte
    mSignKey = Md5(Concat(mExportedKey, AsciiBytes("session key to client-to-server signing key magic constant" & vbNullChar)))
    mSealKey = Md5(Concat(mExportedKey, AsciiBytes("session key to client-to-server sealing key magic constant" & vbNullChar)))
    mSealSeq = 0
    k = mSealKey
    mRc4I = 0
    mRc4J = 0
End Sub

'================================================
' Rc4WithKey
'================================================
Private Function Rc4WithKey(ByRef key() As Byte, ByRef data() As Byte) As Byte()
    Rc4Setup key
    Rc4WithKey = Rc4Apply(data)
End Function

' Exposed for the RC4 known-answer test.

#If DEBUG_BUILD Then
'================================================
' Rc4ForTest
'================================================
Public Function Rc4ForTest(ByRef key() As Byte, ByRef data() As Byte) As Byte()
    Rc4ForTest = Rc4WithKey(key, data)
End Function
#End If

' Diagnostic: lists the AV pairs of a challenge token as "flags=0x.. id=len; ...".

'================================================
' AvPairDump
'================================================
Public Function AvPairDump(ByRef token() As Byte) As String
    Dim sc()  As Byte
    Dim ti()  As Byte
    Dim flags As Long
    Dim pos   As Long
    Dim n     As Long
    Dim id    As Long
    Dim len2  As Long
    Dim s     As String
    If Not NtlmParseChallenge(token, sc, ti, flags) Then
        AvPairDump = "(unparsable)"
        Exit Function
    End If
    n = ArrayLen(ti)
    pos = 0
    s = "flags=0x" & Hex$(flags) & " "
    Do While pos + 4 <= n
        id = U16LE(ti, pos)
        len2 = U16LE(ti, pos + 2)
        If id = 0 Then
            s = s & "EOL"
            Exit Do
        End If
        s = s & id & "=" & len2 & "; "
        pos = pos + 4 + len2
    Loop
    AvPairDump = s
End Function

' Copies the server's AV pairs verbatim -- MsvAvTimestamp in particular must be
' echoed exactly as the server sent it, otherwise SSPI rejects the AUTHENTICATE
' message with SEC_E_INVALID_TOKEN -- then appends our MsvAvFlags and (when we
' have one) the channel binding. Verified against a local SSPI NTLM server.

'================================================
' MergeAvPairs
'================================================
Private Function MergeAvPairs(ByRef targetInfo() As Byte, ByRef stamp() As Byte, ByRef cbt() As Byte) As Byte()
    Dim out()     As Byte
    Dim n         As Long
    Dim pos       As Long
    Dim id        As Long
    Dim len2      As Long
    Dim entry()   As Byte
    Dim flagsAv() As Byte
    Dim haveStamp As Boolean
    Dim tgt()     As Byte
    Dim spn()     As Byte
    Dim i         As Long
    out = NewBytes(0)
    n = ArrayLen(targetInfo)
    pos = 0
    haveStamp = False
    Do While pos + 4 <= n
        id = U16LE(targetInfo, pos)
        len2 = U16LE(targetInfo, pos + 2)
        If id = AV_EOL Then Exit Do
        If pos + 4 + len2 > n Then Exit Do
        If (id <> AV_FLAGS) And (id <> AV_CHANNEL_BINDINGS) Then
            entry = DerBytes(targetInfo, pos, 4 + len2)
            out = Concat(out, entry)
            If id = AV_TIMESTAMP Then haveStamp = True
        End If
        pos = pos + 4 + len2
    Loop
    If Not haveStamp Then
        entry = NewBytes(4)
        PutU16LE entry, 0, AV_TIMESTAMP
        PutU16LE entry, 2, 8
        out = Concat(out, entry)
        out = Concat(out, stamp)
    End If
    If DbgEnv("RDP_NO_MIC") = "1" Then
        flagsAv = NewBytes(0)
    Else
        ' MsvAvTargetName: the SPN the server passes to NTLM.
    If Len(NtlmTargetName) > 0 Then
        spn = Utf16LeBytes(NtlmTargetName)
        tgt = NewBytes(4)
        PutU16LE tgt, 0, AV_TARGET_NAME
        PutU16LE tgt, 2, ArrayLen(spn)
        out = Concat(out, tgt)
        out = Concat(out, spn)
    End If
    ' MsvAvSingleHost: 48-byte machine block that SSPI always includes.
    entry = NewBytes(48)
    PutU32LE entry, 0, 48
    PutU32LE entry, 4, 0
    PutU32LE entry, 8, 1
    PutU32LE entry, 12, &H2000
    For i = 16 To 47
        entry(i) = &HAA
    Next i
    tgt = NewBytes(4)
    PutU16LE tgt, 0, AV_SINGLE_HOST
    PutU16LE tgt, 2, 48
    out = Concat(out, tgt)
    out = Concat(out, entry)
    flagsAv = NewBytes(8)
        PutU16LE flagsAv, 0, AV_FLAGS
    PutU16LE flagsAv, 2, 4
    PutU32LE flagsAv, 4, AV_FLAG_MIC_PRESENT
    End If
    out = Concat(out, flagsAv)
    If ArrayLen(cbt) = 16 Then
        entry = NewBytes(4)
        PutU16LE entry, 0, AV_CHANNEL_BINDINGS
        PutU16LE entry, 2, 16
        out = Concat(out, entry)
        out = Concat(out, cbt)
    End If
    out = Concat(out, NewBytes(4))       ' MsvAvEOL
    MergeAvPairs = out
End Function

'================================================
' PutField
'================================================
Private Sub PutField(ByRef msg() As Byte, ByVal fieldPos As Long, ByRef data() As Byte, ByRef payloadOff As Long)
    Dim n As Long
    n = ArrayLen(data)
    PutU16LE msg, fieldPos, n
    PutU16LE msg, fieldPos + 2, n
    PutU32LE msg, fieldPos + 4, payloadOff
    payloadOff = payloadOff + n
End Sub

'================================================
' AcquireProvider
'================================================
Private Function AcquireProvider(ByRef hProv As Long) As Boolean
    hProv = 0
    If WinCryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT Or CRYPT_SILENT) <> 0 Then
        AcquireProvider = True
    End If
End Function
