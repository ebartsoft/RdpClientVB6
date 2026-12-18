Attribute VB_Name = "modSspi"
Option Explicit

' TLS client via SChannel (SSPI). Windows only, no third-party code.
' Flow: AcquireCredentialsHandle -> InitializeSecurityContext loop over the
' socket -> QueryContextAttributes(STREAM_SIZES) -> Encrypt/DecryptMessage.
'
' The RDP listener negotiates HYBRID (TLS+CredSSP), so this is the transport
' every later layer rides on.
Private mCred     As SecHandle
Private mCtx      As SecHandle
Private mCtxNew   As SecHandle
Private mHaveCred As Boolean
Private mHaveCtx  As Boolean
Private mSizes    As SecPkgContext_StreamSizes
Private mInBuf()  As Byte
Private mInLen    As Long
Private mCertCtx  As Long

'================================================
' SchannelServerCertDer
'================================================
Public Function SchannelServerCertDer() As Byte()
    SchannelServerCertDer = CertDerFromContext(mCertCtx)
End Function

'================================================
' SchannelActive
'================================================
Public Function SchannelActive() As Boolean
    SchannelActive = mHaveCtx
End Function

'================================================
' SspiBytes
'================================================
Private Function SspiBytes(ByVal ptr As Long, ByVal count As Long) As Byte()
    Dim b() As Byte
    If ptr = 0 Or count <= 0 Then
        SspiBytes = b
        Exit Function
    End If
    ReDim b(0 To count - 1)
    CopyMemory VarPtr(b(0)), ptr, count
    SspiBytes = b
End Function

' Reads raw TLS record bytes from the socket, appending to mInBuf.  The buffer
' keeps its capacity across records (and across SchannelRecv's EXTRA handling),
' so a steady stream of records does not allocate/copy through TcpRecv first.

'================================================
' PumpRaw
'================================================
Private Function PumpRaw(ByVal sock As Long, ByVal timeoutMs As Long, ByRef errText As String) As Boolean
    Dim rd      As FdSet
    Dim tv      As TimeVal
    Dim r       As Long
    Dim n       As Long
    Dim cap     As Long
    Dim need    As Long
    Dim started As Long
    Dim elapsed As Long
    Dim remain  As Long
    Dim sliceMs As Long
    rd.fd_count = 1
    rd.fd_array(0) = sock
    started = GetTickCount()
    Do
        If gConnectWaiting Then
            If gConnectCancel Then
                errText = "connect cancelled"
                Exit Function
            End If
            If timeoutMs <= 0 Then
                errText = "timeout"
                Exit Function
            End If
            elapsed = GetTickCount() - started
            If elapsed >= timeoutMs Then
                errText = "timeout"
                Exit Function
            End If
            remain = timeoutMs - elapsed
            If remain > 100 Then sliceMs = 100 Else sliceMs = remain
            If sliceMs < 1 Then sliceMs = 1
            DoEvents
            If gConnectCancel Then
                errText = "connect cancelled"
                Exit Function
            End If
        Else
            sliceMs = timeoutMs
        End If
        rd.fd_count = 1
        rd.fd_array(0) = sock
        tv.tv_sec = sliceMs \ 1000
        tv.tv_usec = (sliceMs Mod 1000) * 1000
        r = ws_select(0, rd, ByVal 0&, ByVal 0&, tv)
        If r > 0 Then Exit Do
        If r < 0 Then
            errText = "select(): " & SockErrorText(WSAGetLastError())
            Exit Function
        End If
        If Not gConnectWaiting Then
            errText = "timeout"
            Exit Function
        End If
        If GetTickCount() - started >= timeoutMs Then
            errText = "timeout"
            Exit Function
        End If
    Loop
    ' Room for one maximum-size TLS record beyond the bytes already buffered.
    need = mInLen + 18432
    cap = ArrayLen(mInBuf)
    If cap < need Then
        cap = cap * 2
        If cap < need Then cap = need
        ReDim Preserve mInBuf(0 To cap - 1)
    End If
    n = recv(sock, mInBuf(mInLen), cap - mInLen, 0)
    If n < 0 Then
        errText = "recv(): " & SockErrorText(WSAGetLastError())
        Exit Function
    End If
    If n = 0 Then
        errText = "peer closed"
        Exit Function
    End If
    mInLen = mInLen + n
    PumpRaw = True
End Function

'================================================
' SchannelConnect
'================================================
Public Function SchannelConnect(ByVal sock As Long, ByVal host As String, ByRef logText As String) As Boolean
    Dim pkg        As String
    Dim r          As Long
    Dim expiry     As TimeStamp
    Dim flags      As Long
    Dim outBuf     As SecBuffer
    Dim outDesc    As SecBufferDesc
    Dim inBuf      As SecBuffer
    Dim inDesc     As SecBufferDesc
    Dim haveIn     As Boolean
    Dim token()    As Byte
    Dim flights    As Long
    Dim attr       As Long
    Dim cert       As Long
    Dim chan       As SCHANNEL_CRED
    On Error GoTo Failed
    If Not mHaveCred Then
        ' Explicit Schannel credentials, TLS 1.2 only: predictable record layer.
        chan.dwVersion = SCHANNEL_CRED_VERSION
        chan.dwFlags = SCH_CRED_MANUAL_CRED_VALIDATION Or SCH_CRED_NO_SERVERNAME_CHECK
        chan.grbitEnabledProtocols = &HA80&   ' TLS 1.0/1.1/1.2 client
        r = WinAcquireCredentialsHandle("", "Schannel", SECPKG_CRED_OUTBOUND, 0&, VarPtr(chan), 0&, 0&, mCred, expiry)
        If r <> 0 Then
            logText = logText & "AcquireCredentialsHandle failed 0x" & Hex$(r) & vbCrLf
            Exit Function
        End If
        mHaveCred = True
    End If
    flags = ISC_REQ_STREAM Or ISC_REQ_SEQUENCE_DETECT Or ISC_REQ_REPLAY_DETECT Or ISC_REQ_CONFIDENTIALITY Or ISC_REQ_EXTENDED_ERROR Or ISC_REQ_ALLOCATE_MEMORY Or ISC_REQ_MANUAL_CRED_VALIDATION
    mInLen = 0
    Erase mInBuf
    Do
        flights = flights + 1
        If flights > 12 Then
            logText = logText & "TLS handshake exceeded 12 flights" & vbCrLf
            Exit Function
        End If
        outBuf.cbBuffer = 0
        outBuf.BufferType = SECBUFFER_TOKEN
        outBuf.pvBuffer = 0
        outDesc.ulVersion = 0
        outDesc.cBuffers = 1
        outDesc.pBuffers = VarPtr(outBuf)
        If haveIn Then
            inBuf.cbBuffer = ArrayLen(token)
            inBuf.BufferType = SECBUFFER_TOKEN
            inBuf.pvBuffer = VarPtr(token(0))
            inDesc.ulVersion = 0
            inDesc.cBuffers = 1
            inDesc.pBuffers = VarPtr(inBuf)
            r = WinInitializeSecurityContext(VarPtr(mCred), ChooseCtx(flights), host, flags, 0&, SECURITY_NATIVE_DREP, VarPtr(inDesc), 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
        Else
            r = WinInitializeSecurityContext(VarPtr(mCred), ChooseCtx(flights), host, flags, 0&, SECURITY_NATIVE_DREP, 0&, 0&, VarPtr(mCtxNew), outDesc, attr, expiry)
        End If
        mCtx.dwLower = mCtxNew.dwLower
        mCtx.dwUpper = mCtxNew.dwUpper
        mHaveCtx = True
        logText = logText & "ISC flight " & flights & " -> 0x" & Hex$(r) & _
                  ", out=" & outBuf.cbBuffer & vbCrLf
        If outBuf.cbBuffer > 0 And outBuf.pvBuffer <> 0 Then
            token = SspiBytes(outBuf.pvBuffer, outBuf.cbBuffer)
            FreeContextBuffer outBuf.pvBuffer
            If Not TcpSendAll(sock, token, logText) Then Exit Function
        End If
        If r = SEC_E_OK Then
            ' the final server flight was consumed by ISC; drop it so the next
            ' DecryptMessage sees only application data
            mInLen = 0
            Erase mInBuf
            Exit Do
        End If
        If r <> SEC_I_CONTINUE_NEEDED Then
            logText = logText & "TLS handshake failed 0x" & Hex$(r) & vbCrLf
            Exit Function
        End If
        ' Next flight: read whatever the server sent.
        mInLen = 0
        Erase mInBuf
        If Not PumpRaw(sock, 5000, logText) Then
            logText = logText & "no TLS response from server" & vbCrLf
            Exit Function
        End If
        token = mInBuf
        haveIn = True
    Loop
    r = QueryContextAttributes(VarPtr(mCtx), SECPKG_ATTR_STREAM_SIZES, mSizes)
    If r <> 0 Then
        logText = logText & "QueryContextAttributes(stream sizes) failed 0x" & Hex$(r) & vbCrLf
        Exit Function
    End If
    logText = logText & "TLS established: header=" & mSizes.cbHeader & _
              " trailer=" & mSizes.cbTrailer & " maxmsg=" & mSizes.cbMaximumMessage & vbCrLf
    Dim ci(0 To 6) As Long
    If QueryContextAttributes(VarPtr(mCtx), 90, ci(0)) = 0 Then
        logText = logText & "conninfo: protocol=" & ci(0) & " cipher=" & ci(1) & _
                  " hash=" & ci(3) & " exch=" & ci(5) & vbCrLf
    End If
    r = QueryContextAttributes(VarPtr(mCtx), SECPKG_ATTR_REMOTE_CERT_CONTEXT, cert)
    If r = 0 And cert <> 0 Then
        mCertCtx = cert
        logText = logText & "remote certificate context=0x" & Hex$(cert) & vbCrLf
    End If
    SchannelConnect = True
    Exit Function
Failed:
    logText = logText & "TLS exception: " & Err.Description & vbCrLf
End Function

'================================================
' ChooseCtx
'================================================
Private Function ChooseCtx(ByVal flight As Long) As Long
    If flight = 1 Then
        ChooseCtx = 0
    Else
        ChooseCtx = VarPtr(mCtx)
    End If
End Function

'================================================
' SchannelSend
'================================================
Public Function SchannelSend(ByVal sock As Long, ByRef data() As Byte, ByRef errText As String) As Boolean
    Dim total      As Long
    Dim off        As Long
    Dim take       As Long
    Dim bufLen     As Long
    Dim buf()      As Byte
    Dim sb(0 To 8) As Long
    Dim sd(0 To 2) As Long
    Dim r          As Long
    Dim outLen     As Long
    total = ArrayLen(data)
    If total <= 0 Then
        SchannelSend = True
        Exit Function
    End If
    ' SChannel encrypts one record per EncryptMessage call, and a record cannot
    ' exceed cbMaximumMessage (16 KB).  Larger buffers are split here so callers
    ' (e.g. the clipboard, which batches channel chunks) can hand over 48 KB.
    off = 0
    Do While off < total
        take = total - off
        If take > mSizes.cbMaximumMessage Then take = mSizes.cbMaximumMessage
        bufLen = mSizes.cbHeader + take + mSizes.cbTrailer
        ReDim buf(0 To bufLen - 1)
        CopyMemory VarPtr(buf(mSizes.cbHeader)), VarPtr(data(LBound(data) + off)), take
        sb(0) = mSizes.cbHeader
        sb(1) = SECBUFFER_STREAM_HEADER
        sb(2) = VarPtr(buf(0))
        sb(3) = take
        sb(4) = SECBUFFER_DATA
        sb(5) = VarPtr(buf(mSizes.cbHeader))
        sb(6) = mSizes.cbTrailer
        sb(7) = SECBUFFER_STREAM_TRAILER
        sb(8) = VarPtr(buf(mSizes.cbHeader + take))
        sd(0) = 0
        sd(1) = 3
        sd(2) = VarPtr(sb(0))
        r = EncryptMessagePtr(VarPtr(mCtx), 0&, VarPtr(sd(0)), 0&)
        If r <> 0 Then
            errText = "EncryptMessage failed 0x" & Hex$(r)
            Exit Function
        End If
        outLen = sb(0) + sb(3) + sb(6)
        ReDim Preserve buf(0 To outLen - 1)
        If Not TcpSendAll(sock, buf, errText) Then Exit Function
        off = off + take
    Loop
    SchannelSend = True
End Function

' Returns plaintext bytes, 0 on clean close, -1 on error/timeout.

'================================================
' SchannelRecv
'================================================
Public Function SchannelRecv(ByVal sock As Long, ByVal timeoutMs As Long, ByRef plain() As Byte, ByRef errText As String) As Long
    Dim bufs(0 To 3) As SecBuffer
    Dim desc         As SecBufferDesc
    Dim r            As Long
    Dim qop          As Long
    Dim k            As Long
    Dim i            As Long
    Dim dataLen      As Long
    Dim dataPtr      As Long
    Dim extraLen     As Long
    Dim origLen      As Long
    Dim first()      As Byte
    SchannelRecv = -1
    Do
        If mInLen = 0 Then
            If Not PumpRaw(sock, timeoutMs, errText) Then Exit Function
        End If
        bufs(0).cbBuffer = mInLen
        bufs(0).BufferType = SECBUFFER_DATA
        bufs(0).pvBuffer = VarPtr(mInBuf(0))
        For k = 1 To 3
            bufs(k).cbBuffer = 0
            bufs(k).BufferType = SECBUFFER_EMPTY
            bufs(k).pvBuffer = 0
        Next k
        desc.ulVersion = 0
        desc.cBuffers = 4
        desc.pBuffers = VarPtr(bufs(0))
        r = DecryptMessagePtr(VarPtr(mCtx), VarPtr(desc), 0&, qop)
        If r = SEC_E_INCOMPLETE_MESSAGE Then
            If Not PumpRaw(sock, timeoutMs, errText) Then Exit Function
        ElseIf r = 0 Then
            dataLen = 0
            dataPtr = 0
            extraLen = 0
            For k = 0 To 3
                If bufs(k).BufferType = SECBUFFER_DATA And dataLen = 0 Then
                    dataLen = bufs(k).cbBuffer
                    dataPtr = bufs(k).pvBuffer
                End If
                If bufs(k).BufferType = SECBUFFER_EXTRA Then
                    extraLen = bufs(k).cbBuffer
                End If
            Next k
            If dataLen > 0 And dataPtr <> 0 Then
                ReDim plain(0 To dataLen - 1)
                CopyMemory VarPtr(plain(0)), dataPtr, dataLen
            Else
                plain = NewBytes(0)
            End If
            origLen = mInLen
            If extraLen > origLen Then extraLen = origLen
            If extraLen > 0 Then
                ' Move the remaining record bytes to the front in place; the
                ' array capacity is reused by the next PumpRaw.
                If origLen > extraLen Then
                    CopyMemory VarPtr(mInBuf(0)), VarPtr(mInBuf(origLen - extraLen)), extraLen
                End If
                mInLen = extraLen
            Else
                mInLen = 0
            End If
            SchannelRecv = dataLen
            Exit Function
        ElseIf r = SEC_I_CONTEXT_EXPIRED Then
            errText = "TLS context expired"
            Exit Function
        Else
            first = NewBytes(mInLen)
            For i = 0 To mInLen - 1
                first(i) = mInBuf(i)
            Next i
            errText = "DecryptMessage failed 0x" & Hex$(r) & " len=" & mInLen & _
                      " first16=" & HexEncode(DerBytes(first, 0, 16))
            Exit Function
        End If
    Loop
End Function

' Returns plaintext bytes, 0 on clean close, -1 on error/timeout.

'================================================
' SchannelClose
'================================================
Public Sub SchannelClose()
    If mHaveCtx Then
        DeleteSecurityContext VarPtr(mCtx)
        mHaveCtx = False
    End If
    If mHaveCred Then
        FreeCredentialsHandle mCred
        mHaveCred = False
    End If
    mInLen = 0
    Erase mInBuf
    If mCertCtx <> 0 Then
        CertFreeCertificateContext mCertCtx
        mCertCtx = 0
    End If
End Sub
