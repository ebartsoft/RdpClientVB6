Attribute VB_Name = "modSock"
Option Explicit

' Client-side TCP transport: ws2_32, blocking socket bounded by select().
' Patterns taken from the workspace's TinyGitServerVB6\modWinsock.bas
' (proven declarations, FdSet layout, "select" aliasing).
Private mStarted           As Boolean
Private mLastError         As Long
' Reused 64 KB receive buffer: TcpRecv used to ReDim a fresh 64 KB array on
' every call, which added up during fast-path bitmap bursts.
Private mRxBuf(0 To 65535) As Byte

'================================================
' SockStartup
'================================================
Public Function SockStartup() As Boolean
    Dim wsa As WSADATA
    Dim r   As Long
    If mStarted Then
        SockStartup = True
        Exit Function
    End If
    r = WSAStartup(WS_VERSION_REQD, wsa)
    If r <> 0 Then
        mLastError = r
        Exit Function
    End If
    mStarted = True
    SockStartup = True
End Function

'================================================
' SockCleanup
'================================================
Public Sub SockCleanup()
    If mStarted Then
        WSACleanup
        mStarted = False
    End If
End Sub

'================================================
' SockErrorText
'================================================
Public Function SockErrorText(ByVal code As Long) As String
    Select Case code
        Case 0: SockErrorText = "ok"
        Case 10013: SockErrorText = "access denied"
        Case 10035: SockErrorText = "would block"
        Case 10048: SockErrorText = "address in use"
        Case 10049: SockErrorText = "address not available"
        Case 10060: SockErrorText = "connection timed out"
        Case 10061: SockErrorText = "connection refused"
        Case 10065: SockErrorText = "host unreachable"
        Case Else: SockErrorText = "winsock error " & code
    End Select
End Function

' Network byte order. sin_port is a 16-bit field declared As Integer, so the
' result is folded into the signed 16-bit range: the bit pattern is identical
' and assigning it can never raise Overflow (e.g. port 14570 -> 34360).

'================================================
' WsHtons
'================================================
Public Function WsHtons(ByVal v As Long) As Long
    Dim h As Long
    h = ((v And &HFF&) * 256) Or ((v \ 256) And &HFF&)
    If h > 32767 Then h = h - 65536
    WsHtons = h
End Function

'================================================
' ResolveIPv4
'================================================
Public Function ResolveIPv4(ByVal host As String) As Long
    Dim addr    As Long
    Dim he      As Long
    Dim listPtr As Long
    Dim first   As Long
    addr = inet_addr(host)
    If addr <> -1 Then
        ResolveIPv4 = addr
        Exit Function
    End If
    he = gethostbyname(host)
    If he = 0 Then
        ResolveIPv4 = -1
        Exit Function
    End If
    CopyMemory VarPtr(listPtr), he + 12, 4          ' h_addr_list
    If listPtr = 0 Then
        ResolveIPv4 = -1
        Exit Function
    End If
    CopyMemory VarPtr(first), listPtr, 4            ' first address
    ResolveIPv4 = first
End Function

#If DEBUG_BUILD Then
'================================================
' TcpConnect
'================================================
Public Function TcpConnect(ByVal host As String, ByVal port As Long, ByRef errText As String) As Long
    TcpConnect = TcpConnectTimeout(host, port, 10000, errText)
End Function
#End If

' Connects with a bounded wait.  The socket is switched to non-blocking mode,
' so an unreachable host cannot freeze the UI for the OS default connect
' timeout.  WSAGetLastError() can return 0 for an in-progress connect in
' native builds, so the final result is taken from select() + SO_ERROR.

'================================================
' TcpConnectTimeout
'================================================
Public Function TcpConnectTimeout(ByVal host As String, ByVal port As Long, ByVal timeoutMs As Long, ByRef errText As String, Optional ByVal cancelable As Boolean = False) As Long
    Dim s       As Long
    Dim sa      As SockAddrIn
    Dim addr    As Long
    Dim r       As Long
    Dim nb      As Long
    Dim wr      As FdSet
    Dim tv      As TimeVal
    Dim optval  As Long
    Dim optlen  As Long
    Dim ka      As TCP_KEEPALIVE_VALS
    Dim sent    As Long
    Dim started As Long
    Dim elapsed As Long
    Dim remain  As Long
    Dim sliceMs As Long
    TcpConnectTimeout = 0
    If timeoutMs <= 0 Then timeoutMs = 10000
    If Not mStarted Then
        If Not SockStartup() Then
            errText = "WSAStartup failed: " & SockErrorText(mLastError)
            Exit Function
        End If
    End If
    If LCase$(Trim$(host)) = "localhost" Then host = "127.0.0.1"
    addr = ResolveIPv4(host)
    If addr = -1 Then
        errText = "cannot resolve host " & host
        Exit Function
    End If
    s = socket(AF_INET, SOCK_STREAM, IPPROTO_TCP)
    If s = INVALID_SOCKET Then
        mLastError = WSAGetLastError()
        errText = "socket(): " & SockErrorText(mLastError)
        Exit Function
    End If
    sa.sin_family = AF_INET
    sa.sin_port = WsHtons(port)
    sa.sin_addr = addr
    nb = 1
    If ioctlsocket(s, FIONBIO, nb) <> 0 Then
        mLastError = WSAGetLastError()
        errText = "ioctlsocket(): " & SockErrorText(mLastError)
        closesocket s
        Exit Function
    End If
    r = connect(s, sa, Len(sa))
    If r <> 0 Then
        started = GetTickCount()
        Do
            If cancelable Then
                If gConnectCancel Then
                    errText = "connect cancelled"
                    closesocket s
                    Exit Function
                End If
                elapsed = GetTickCount() - started
                If elapsed >= timeoutMs Then
                    errText = "connect timeout (" & (timeoutMs \ 1000) & " s)"
                    closesocket s
                    Exit Function
                End If
                remain = timeoutMs - elapsed
                If remain > 100 Then sliceMs = 100 Else sliceMs = remain
                If sliceMs < 1 Then sliceMs = 1
                DoEvents
                If gConnectCancel Then
                    errText = "connect cancelled"
                    closesocket s
                    Exit Function
                End If
            Else
                sliceMs = timeoutMs
            End If
            wr.fd_count = 1
            wr.fd_array(0) = s
            tv.tv_sec = sliceMs \ 1000
            tv.tv_usec = (sliceMs Mod 1000) * 1000
            r = ws_select(0, ByVal 0&, wr, ByVal 0&, tv)
            If r > 0 Then Exit Do
            If r < 0 Then
                mLastError = WSAGetLastError()
                errText = "select(): " & SockErrorText(mLastError)
                closesocket s
                Exit Function
            End If
            If Not cancelable Then
                errText = "connect timeout (" & (timeoutMs \ 1000) & " s)"
                closesocket s
                Exit Function
            End If
        Loop
        optval = 0
        optlen = 4
        If getsockopt(s, SOL_SOCKET, SO_ERROR, optval, optlen) = 0 Then
            If optval <> 0 Then
                mLastError = optval
                errText = "connect(): " & SockErrorText(optval)
                closesocket s
                Exit Function
            End If
        End If
    End If
    nb = 0
    ioctlsocket s, FIONBIO, nb
    ' Dead-peer watchdog: TCP keepalive fails a half-open socket even while
    ' the application has nothing to send.  SIO_KEEPALIVE_VALS: 5 s idle then
    ' 1 s probes; failures surface as a normal socket error/peer closed.
    optval = 1
    setsockopt s, SOL_SOCKET, SO_KEEPALIVE, optval, 4
    ka.onoff = 1
    ka.keepalivetime = 5000
    ka.keepaliveinterval = 1000
    sent = 0
    WSAIoctl s, SIO_KEEPALIVE_VALS, VarPtr(ka), Len(ka), 0&, 0&, sent, 0&, 0&
    TcpConnectTimeout = s
End Function

'================================================
' TcpSendAll
'================================================
Public Function TcpSendAll(ByVal s As Long, ByRef data() As Byte, ByRef errText As String) As Boolean
    Dim total As Long
    Dim n     As Long
    Dim off   As Long
    Dim sent  As Long
    Dim p     As Long
    total = ArrayLenBytes(data)
    If total = 0 Then
        TcpSendAll = True
        Exit Function
    End If
    off = LBound(data)
    Do While sent < total
        p = VarPtr(data(off + sent))
        n = send(s, ByVal p, total - sent, 0)
        If n <= 0 Then
            mLastError = WSAGetLastError()
            errText = "send(): " & SockErrorText(mLastError)
            Exit Function
        End If
        sent = sent + n
    Loop
    TcpSendAll = True
End Function

' Returns bytes received, 0 if the peer closed, -1 on timeout/error.

'================================================
' TcpRecv
'================================================
Public Function TcpRecv(ByVal s As Long, ByVal timeoutMs As Long, ByRef data() As Byte, ByRef errText As String) As Long
    Dim rd      As FdSet
    Dim tv      As TimeVal
    Dim r       As Long
    Dim n       As Long
    Dim started As Long
    Dim elapsed As Long
    Dim remain  As Long
    Dim sliceMs As Long
    TcpRecv = -1
    rd.fd_count = 1
    rd.fd_array(0) = s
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
        rd.fd_array(0) = s
        tv.tv_sec = sliceMs \ 1000
        tv.tv_usec = (sliceMs Mod 1000) * 1000
        r = ws_select(0, rd, ByVal 0&, ByVal 0&, tv)
        If r > 0 Then Exit Do
        If r < 0 Then
            mLastError = WSAGetLastError()
            errText = "select(): " & SockErrorText(mLastError)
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
    n = recv(s, mRxBuf(0), 65536, 0)
    If n < 0 Then
        mLastError = WSAGetLastError()
        errText = "recv(): " & SockErrorText(mLastError)
        Exit Function
    End If
    If n = 0 Then
        TcpRecv = 0
        errText = "peer closed"
        Exit Function
    End If
    ReDim data(0 To n - 1)
    CopyMemory VarPtr(data(0)), VarPtr(mRxBuf(0)), n
    TcpRecv = n
End Function

'================================================
' TcpClose
'================================================
Public Sub TcpClose(ByVal s As Long)
    If s <> 0 Then closesocket s
End Sub

'================================================
' ArrayLenBytes
'================================================
Private Function ArrayLenBytes(ByRef b() As Byte) As Long
    On Error Resume Next
    ArrayLenBytes = UBound(b) - LBound(b) + 1
    If Err.Number <> 0 Then ArrayLenBytes = 0
    Err.Clear
End Function
