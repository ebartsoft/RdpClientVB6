Attribute VB_Name = "modNtlm"
Option Explicit

' NTLM security context via SSPI, used by CredSSP.
' The default path uses the current user's credentials; NtlmInitEx supplies
' explicit ones through SEC_WINNT_AUTH_IDENTITY, which is what NLA needs when
' the process token is restricted.
' SEC_WINNT_AUTH_IDENTITY_A: six pointer/length pairs plus flags. The strings
' are ANSI and not necessarily NUL-terminated; the lengths are authoritative.
' SECPKG_ATTR_SESSION_KEY: the exported session key, which is what CredSSP
' seals pubKeyAuth with when the context is not complete yet.
Private mCred        As SecHandle
Private mCtx         As SecHandle
Private mCtxNew      As SecHandle
Private mHaveCred    As Boolean
Private mHaveCtx     As Boolean
Private mSizes       As SecPkgContext_Sizes
Private mHost        As String
' ANSI copies kept alive so the pointers handed to AcquireCredentialsHandleA
' stay valid. VB6 strings are UTF-16: StrPtr would hand SSPI UTF-16 bytes while
' the identity is declared ANSI, which yields STATUS_LOGON_FAILURE.
Private mUserB()     As Byte
Private mDomainB()   As Byte
Private mPasswordB() As Byte
' Fills a SEC_WINNT_AUTH_IDENTITY_ANSI from VB6 strings.

'================================================
' FillIdentity
'================================================
Private Sub FillIdentity(ByRef auth As SecWinntAuthIdentity, ByVal user As String, ByVal domain As String, ByVal password As String)
    mUserB = StrConv(user, vbFromUnicode)
    mDomainB = StrConv(domain, vbFromUnicode)
    mPasswordB = StrConv(password, vbFromUnicode)
    auth.User = BytePtr(mUserB)
    auth.UserLength = ArrayLen(mUserB)
    auth.Domain = BytePtr(mDomainB)
    auth.DomainLength = ArrayLen(mDomainB)
    auth.Password = BytePtr(mPasswordB)
    auth.PasswordLength = ArrayLen(mPasswordB)
    auth.Flags = SEC_WINNT_AUTH_IDENTITY_ANSI
End Sub

'================================================
' BytePtr
'================================================
Private Function BytePtr(ByRef b() As Byte) As Long
    If ArrayLen(b) <= 0 Then Exit Function
    BytePtr = VarPtr(b(0))
End Function

' Initialises with explicit credentials (SEC_WINNT_AUTH_IDENTITY_ANSI). NLA on a
' restricted process token cannot use the "current user" form.

'================================================
' NtlmInitEx
'================================================
Public Function NtlmInitEx(ByVal host As String, ByVal user As String, ByVal domain As String, ByVal password As String, ByRef logText As String) As Boolean
    Dim expiry As TimeStamp
    Dim r      As Long
    Dim auth   As SecWinntAuthIdentity
    mHost = host
    If mHaveCred Then
        NtlmClose
    End If
    FillIdentity auth, user, domain, password
    r = WinAcquireCredentialsHandle(vbNullString, "NTLM", SECPKG_CRED_OUTBOUND, 0&, VarPtr(auth), 0&, 0&, mCred, expiry)
    If r <> 0 Then
        logText = logText & "NTLM AcquireCredentialsHandle(explicit) failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    mHaveCred = True
    NtlmInitEx = True
End Function

'================================================
' NtlmFirstToken
'================================================
Public Function NtlmFirstToken(ByRef token() As Byte, ByRef logText As String) As Boolean
    NtlmFirstToken = NtlmStep(NewBytes(0), False, token, logText)
End Function

' Second leg with CredSSP's channel binding: a SEC_CHANNEL_BINDINGS header
' (application-data length/offset) followed by the tls-server-end-point bytes.
' SSPI then computes MsvAvChannelBindings and the MIC itself, the same way a
' real Windows CredSSP client does.

'================================================
' NtlmNextTokenEx
'================================================
Public Function NtlmNextTokenEx(ByRef challenge() As Byte, ByRef cbtData() As Byte, ByRef token() As Byte, ByRef logText As String) As Boolean
    Dim outBuf        As SecBuffer
    Dim outArr()      As Byte
    Dim outDesc       As SecBufferDesc
    Dim inBuf(0 To 1) As SecBuffer
    Dim inDesc        As SecBufferDesc
    Dim cb()          As Byte
    Dim cbtLen        As Long
    Dim r             As Long
    Dim flags         As Long
    Dim expiry        As TimeStamp
    Dim attr          As Long
    Dim i             As Long
    On Error GoTo Failed
    cbtLen = ArrayLen(cbtData)
    cb = NewBytes(32 + cbtLen)
    PutU32LE cb, 24, cbtLen
    PutU32LE cb, 28, 32
    For i = 0 To cbtLen - 1
        cb(32 + i) = cbtData(LBound(cbtData) + i)
    Next i
    ReDim outArr(0 To 8191)
    outBuf.cbBuffer = 8192
    outBuf.BufferType = SECBUFFER_TOKEN
    outBuf.pvBuffer = VarPtr(outArr(0))
    outDesc.ulVersion = 0
    outDesc.cBuffers = 1
    outDesc.pBuffers = VarPtr(outBuf)
    inBuf(0).cbBuffer = ArrayLen(challenge)
    inBuf(0).BufferType = SECBUFFER_TOKEN
    inBuf(0).pvBuffer = VarPtr(challenge(LBound(challenge)))
    inBuf(1).cbBuffer = 32 + cbtLen
    inBuf(1).BufferType = SECBUFFER_CHANNEL_BINDINGS
    inBuf(1).pvBuffer = VarPtr(cb(0))
    inDesc.ulVersion = 0
    inDesc.cBuffers = 2
    inDesc.pBuffers = VarPtr(inBuf(0))
    flags = ISC_REQ_CONNECTION Or ISC_REQ_CONFIDENTIALITY Or ISC_REQ_INTEGRITY Or ISC_REQ_SEQUENCE_DETECT Or ISC_REQ_REPLAY_DETECT
    r = WinInitializeSecurityContext(VarPtr(mCred), VarPtr(mCtx), "TERMSRV/" & mHost, flags, 0&, SECURITY_NATIVE_DREP, VarPtr(inDesc), 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
    mCtx = mCtxNew
    mHaveCtx = True
    logText = logText & "NTLM ISC(bindings) -> 0x" & Hex$(r) & ", out=" & outBuf.cbBuffer & vbCrLf
    If outBuf.cbBuffer <= 0 Then Exit Function
    token = NewBytes(outBuf.cbBuffer)
    CopyMemoryArray token, outArr, outBuf.cbBuffer
    NtlmNextTokenEx = True
    Exit Function
Failed:
    logText = logText & "NTLM exception: " & Err.Description & vbCrLf
End Function

'================================================
' NtlmStep
'================================================
Private Function NtlmStep(ByRef inputToken() As Byte, ByVal haveInput As Boolean, ByRef token() As Byte, ByRef logText As String) As Boolean
    Dim outBuf   As SecBuffer
    Dim outArr() As Byte
    Dim outDesc  As SecBufferDesc
    Dim inBuf    As SecBuffer
    Dim inDesc   As SecBufferDesc
    Dim r        As Long
    Dim flags    As Long
    Dim expiry   As TimeStamp
    Dim attr     As Long
    Dim inLen    As Long
    On Error GoTo Failed
    ReDim outArr(0 To 8191)
    outBuf.cbBuffer = 8192
    outBuf.BufferType = SECBUFFER_TOKEN
    outBuf.pvBuffer = VarPtr(outArr(0))
    outDesc.ulVersion = 0
    outDesc.cBuffers = 1
    outDesc.pBuffers = VarPtr(outBuf)
    flags = ISC_REQ_CONNECTION Or ISC_REQ_CONFIDENTIALITY Or ISC_REQ_INTEGRITY Or ISC_REQ_SEQUENCE_DETECT Or ISC_REQ_REPLAY_DETECT
    If haveInput Then
        inLen = ArrayLen(inputToken)
        If inLen <= 0 Then
            logText = logText & "NTLM: empty challenge" & vbCrLf
            Exit Function
        End If
        inBuf.cbBuffer = inLen
        inBuf.BufferType = SECBUFFER_TOKEN
        inBuf.pvBuffer = VarPtr(inputToken(0))
        inDesc.ulVersion = 0
        inDesc.cBuffers = 1
        inDesc.pBuffers = VarPtr(inBuf)
        r = WinInitializeSecurityContext(VarPtr(mCred), ChooseCtx(haveInput), "TERMSRV/" & mHost, flags, 0&, SECURITY_NATIVE_DREP, VarPtr(inDesc), 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
    Else
        r = WinInitializeSecurityContext(VarPtr(mCred), 0&, "TERMSRV/" & mHost, flags, 0&, SECURITY_NATIVE_DREP, 0&, 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
    End If
    mCtx = mCtxNew
    mHaveCtx = True
    logText = logText & "NTLM ISC -> 0x" & Hex$(r) & ", out=" & outBuf.cbBuffer & vbCrLf
    If outBuf.cbBuffer <= 0 Then
        logText = logText & "NTLM: no token produced" & vbCrLf
        Exit Function
    End If
    token = NewBytes(outBuf.cbBuffer)
    CopyMemoryArray token, outArr, outBuf.cbBuffer
    NtlmStep = True
    Exit Function
Failed:
    logText = logText & "NTLM exception: " & Err.Description & vbCrLf
End Function

' Same, but with an explicit package name ("Negotiate" makes Windows build and
' parse the SPNEGO wrappers itself).

'================================================
' NtlmInitPkg
'================================================
Public Function NtlmInitPkg(ByVal pkg As String, ByVal host As String, ByVal user As String, ByVal domain As String, ByVal password As String, ByRef logText As String) As Boolean
    Dim expiry As TimeStamp
    Dim r      As Long
    Dim auth   As SecWinntAuthIdentity
    mHost = host
    If mHaveCred Then NtlmClose
    FillIdentity auth, user, domain, password
    r = WinAcquireCredentialsHandle(vbNullString, pkg, SECPKG_CRED_OUTBOUND, 0&, VarPtr(auth), 0&, 0&, mCred, expiry)
    If r <> 0 Then
        logText = logText & "AcquireCredentialsHandle(" & pkg & ") failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    mHaveCred = True
    NtlmInitPkg = True
End Function

' One SSPI step with a caller-supplied input token (which may be a SPNEGO
' NegTokenInit on the first call) and optional channel bindings.

'================================================
' NtlmStepEx2
'================================================
Public Function NtlmStepEx2(ByRef inputToken() As Byte, ByVal haveCtx As Boolean, ByRef cbtData() As Byte, ByRef token() As Byte, ByRef logText As String) As Boolean
    Dim outBuf        As SecBuffer
    Dim outArr()      As Byte
    Dim outDesc       As SecBufferDesc
    Dim inBuf(0 To 1) As SecBuffer
    Dim inDesc        As SecBufferDesc
    Dim cb()          As Byte
    Dim cbtLen        As Long
    Dim nIn           As Long
    Dim r             As Long
    Dim flags         As Long
    Dim expiry        As TimeStamp
    Dim attr          As Long
    Dim i             As Long
    On Error GoTo Failed
    nIn = ArrayLen(inputToken)
    If nIn <= 0 Then
        logText = logText & "SPNEGO: empty input token" & vbCrLf
        Exit Function
    End If
    inBuf(0).cbBuffer = nIn
    inBuf(0).BufferType = SECBUFFER_TOKEN
    inBuf(0).pvBuffer = VarPtr(inputToken(LBound(inputToken)))
    inDesc.ulVersion = 0
    inDesc.cBuffers = 1
    cbtLen = ArrayLen(cbtData)
    If cbtLen > 0 Then
        cb = NewBytes(32 + cbtLen)
        PutU32LE cb, 24, cbtLen
        PutU32LE cb, 28, 32
        For i = 0 To cbtLen - 1
            cb(32 + i) = cbtData(LBound(cbtData) + i)
        Next i
        inBuf(1).cbBuffer = 32 + cbtLen
        inBuf(1).BufferType = SECBUFFER_CHANNEL_BINDINGS
        inBuf(1).pvBuffer = VarPtr(cb(0))
        inDesc.cBuffers = 2
    End If
    inDesc.pBuffers = VarPtr(inBuf(0))
    ReDim outArr(0 To 8191)
    outBuf.cbBuffer = 8192
    outBuf.BufferType = SECBUFFER_TOKEN
    outBuf.pvBuffer = VarPtr(outArr(0))
    outDesc.ulVersion = 0
    outDesc.cBuffers = 1
    outDesc.pBuffers = VarPtr(outBuf)
    flags = ISC_REQ_CONNECTION Or ISC_REQ_CONFIDENTIALITY Or ISC_REQ_INTEGRITY
    If haveCtx Then
        r = WinInitializeSecurityContext(VarPtr(mCred), VarPtr(mCtx), "TERMSRV/" & mHost, flags, 0&, SECURITY_NATIVE_DREP, VarPtr(inDesc), 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
    Else
        r = WinInitializeSecurityContext(VarPtr(mCred), 0&, "TERMSRV/" & mHost, flags, 0&, SECURITY_NATIVE_DREP, VarPtr(inDesc), 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
    End If
    mCtx = mCtxNew
    mHaveCtx = True
    logText = logText & "SPNEGO ISC -> 0x" & Hex$(r) & ", out=" & outBuf.cbBuffer & vbCrLf
    If outBuf.cbBuffer <= 0 Then
        ' SEC_E_OK with no output means the context is now complete.
        If r = 0 Then
            token = NewBytes(0)
            NtlmStepEx2 = True
        End If
        Exit Function
    End If
    token = NewBytes(outBuf.cbBuffer)
    CopyMemoryArray token, outArr, outBuf.cbBuffer
    NtlmStepEx2 = True
    Exit Function
Failed:
    logText = logText & "SPNEGO ISC exception: " & Err.Description & vbCrLf
End Function

'================================================
' ChooseCtx
'================================================
Private Function ChooseCtx(ByVal haveInput As Boolean) As Long
    If haveInput Then
        ChooseCtx = VarPtr(mCtx)
    Else
        ChooseCtx = 0
    End If
End Function

'================================================
' CopyMemoryArray
'================================================
Private Sub CopyMemoryArray(ByRef dst() As Byte, ByRef src() As Byte, ByVal count As Long)
    Dim i As Long
    For i = 0 To count - 1
        dst(i) = src(i)
    Next i
End Sub

'================================================
' NtlmSeal
'================================================
Public Function NtlmSeal(ByRef plain() As Byte, ByRef sealed() As Byte, ByRef logText As String) As Boolean
    Dim dat          As SecBuffer
    Dim sig          As SecBuffer
    Dim bufs(0 To 1) As SecBuffer
    Dim desc         As SecBufferDesc
    Dim r            As Long
    Dim n            As Long
    Dim i            As Long
    Dim trail        As Long
    Dim work()       As Byte
    Dim out()        As Byte
    NtlmSeal = False
    If Not mHaveCtx Then Exit Function
    r = QueryContextAttributes(VarPtr(mCtx), SECPKG_ATTR_SIZES, mSizes)
    If r <> 0 Then
        logText = logText & "NTLM sizes failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    n = ArrayLen(plain)
    If n <= 0 Then Exit Function
    trail = mSizes.cbSecurityTrailer
    ' EncryptMessage seals SECBUFFER_DATA in place, so work on a copy.
    work = NewBytes(n)
    For i = 0 To n - 1
        work(i) = plain(LBound(plain) + i)
    Next i
    dat.cbBuffer = n
    dat.BufferType = SECBUFFER_DATA
    dat.pvBuffer = VarPtr(work(0))
    ReDim sealed(0 To trail - 1)
    sig.cbBuffer = trail
    sig.BufferType = SECBUFFER_TOKEN
    sig.pvBuffer = VarPtr(sealed(0))
    bufs(0) = dat
    bufs(1) = sig
    desc.ulVersion = 0
    desc.cBuffers = 2
    desc.pBuffers = VarPtr(bufs(0))
    r = EncryptMessage(VarPtr(mCtx), 0&, desc, Val(DbgEnv("RDP_SEAL_SEQ")))
    If r <> 0 Then
        logText = logText & "NTLM EncryptMessage failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    ' CredSSP pubKeyAuth is signature || ciphertext.
    out = NewBytes(bufs(1).cbBuffer + n)
    For i = 0 To bufs(1).cbBuffer - 1
        out(i) = sealed(i)
    Next i
    For i = 0 To n - 1
        out(bufs(1).cbBuffer + i) = work(i)
    Next i
    sealed = out
    NtlmSeal = True
End Function

' The exported session key of the current context (16 bytes for NTLM with
' KEY_EXCH). CredSSP needs it to seal pubKeyAuth; empty when unavailable.

'================================================
' NtlmSessionKey
'================================================
Public Function NtlmSessionKey() As Byte()
    Dim sk    As SecPkgContext_SessionKey
    Dim out() As Byte
    Dim r     As Long
    Dim i     As Long
    If Not mHaveCtx Then Exit Function
    sk.SessionKeyLength = 0
    sk.SessionKey = 0
    r = QueryContextAttributes(VarPtr(mCtx), SECPKG_ATTR_SESSION_KEY, sk)
    If r <> 0 Or sk.SessionKey = 0 Or sk.SessionKeyLength <= 0 Then Exit Function
    If sk.SessionKeyLength > 64 Then Exit Function
    out = NewBytes(sk.SessionKeyLength)
    CopyMemory VarPtr(out(0)), sk.SessionKey, sk.SessionKeyLength
    NtlmSessionKey = out
End Function

' Same as NtlmSeal but with an explicit sequence number. CredSSP seals several
' messages in a row (pubKeyAuth is 0, the credentials blob is 1).

'================================================
' NtlmSealSeq
'================================================
Public Function NtlmSealSeq(ByRef plain() As Byte, ByRef sealed() As Byte, ByVal seq As Long, ByRef logText As String) As Boolean
    Dim dat          As SecBuffer
    Dim sig          As SecBuffer
    Dim bufs(0 To 1) As SecBuffer
    Dim desc         As SecBufferDesc
    Dim r            As Long
    Dim n            As Long
    Dim i            As Long
    Dim trail        As Long
    Dim work()       As Byte
    Dim out()        As Byte
    NtlmSealSeq = False
    If Not mHaveCtx Then Exit Function
    r = QueryContextAttributes(VarPtr(mCtx), SECPKG_ATTR_SIZES, mSizes)
    If r <> 0 Then
        logText = logText & "NTLM sizes failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    n = ArrayLen(plain)
    If n <= 0 Then Exit Function
    trail = mSizes.cbSecurityTrailer
    work = NewBytes(n)
    For i = 0 To n - 1
        work(i) = plain(LBound(plain) + i)
    Next i
    dat.cbBuffer = n
    dat.BufferType = SECBUFFER_DATA
    dat.pvBuffer = VarPtr(work(0))
    ReDim sealed(0 To trail - 1)
    sig.cbBuffer = trail
    sig.BufferType = SECBUFFER_TOKEN
    sig.pvBuffer = VarPtr(sealed(0))
    bufs(0) = dat
    bufs(1) = sig
    desc.ulVersion = 0
    desc.cBuffers = 2
    desc.pBuffers = VarPtr(bufs(0))
    r = EncryptMessage(VarPtr(mCtx), 0&, desc, seq)
    If r <> 0 Then
        logText = logText & "NTLM EncryptMessage(seq=" & seq & ") failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    out = NewBytes(bufs(1).cbBuffer + n)
    For i = 0 To bufs(1).cbBuffer - 1
        out(i) = sealed(i)
    Next i
    For i = 0 To n - 1
        out(bufs(1).cbBuffer + i) = work(i)
    Next i
    sealed = out
    NtlmSealSeq = True
End Function

'================================================
' NtlmClose
'================================================
Public Sub NtlmClose()
    If mHaveCtx Then
        DeleteSecurityContext VarPtr(mCtx)
        mHaveCtx = False
    End If
    If mHaveCred Then
        FreeCredentialsHandle mCred
        mHaveCred = False
    End If
End Sub
