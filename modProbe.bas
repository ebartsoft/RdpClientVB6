Attribute VB_Name = "modProbe"
Option Explicit

#If DEBUG_BUILD Then
' S1 probe: TCP connect + X.224 Connection Request, parse the Connection
' Confirm and log the selected security protocol. No credentials, no MCS.
' Usage: RdpClientVB6.exe /probe host:port

'================================================
' RunX224Probe
'================================================
Public Sub RunX224Probe(ByVal target As String)
    Dim host     As String
    Dim port     As Long
    Dim colon    As Long
    Dim s        As Long
    Dim errText  As String
    Dim cr()     As Byte
    Dim rx()     As Byte
    Dim n        As Long
    Dim selected As Long
    Dim detail   As String
    Dim ok       As Boolean
    Dim report   As String
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 3389
    End If
    If port <= 0 Or port > 65535 Then port = 3389
    report = "probe " & host & ":" & port & vbCrLf
    s = TcpConnect(host, port, errText)
    If s = 0 Then
        report = report & "connect failed: " & errText
        WriteProbeLog report
        Exit Sub
    End If
    report = report & "connected, socket=" & s & vbCrLf
    cr = BuildX224Cr(NEG_SSL Or NEG_HYBRID)
    report = report & "tx " & CStr(ArrayLen(cr)) & " bytes:" & vbCrLf & HexDump(cr, 64) & vbCrLf
    If Not TcpSendAll(s, cr, errText) Then
        report = report & "send failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    n = TcpRecv(s, 5000, rx, errText)
    If n <= 0 Then
        report = report & "recv failed: " & errText & " (" & n & ")"
    Else
        report = report & "rx " & n & " bytes:" & vbCrLf & HexDump(rx, 128) & vbCrLf
        ok = ParseX224Cc(rx, selected, detail)
        report = report & "parse: " & detail & vbCrLf
        If ok Then
            report = report & "selected protocol: " & ProtocolName(selected) & " (" & selected & ")"
        Else
            report = report & "no usable Connection Confirm"
        End If
    End If
    TcpClose s
    WriteProbeLog report
End Sub

' S7 probe: X.224 negotiation followed by the TLS handshake. No credentials.

'================================================
' RunTlsProbe
'================================================
Public Sub RunTlsProbe(ByVal target As String)
    Dim host      As String
    Dim port      As Long
    Dim colon     As Long
    Dim s         As Long
    Dim errText   As String
    Dim cr()      As Byte
    Dim rx()      As Byte
    Dim n         As Long
    Dim selected  As Long
    Dim detail    As String
    Dim report    As String
    Dim ok        As Boolean
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 3389
    End If
    If port <= 0 Or port > 65535 Then port = 3389
    report = "TLS probe " & host & ":" & port & vbCrLf
    s = TcpConnect(host, port, errText)
    If s = 0 Then
        report = report & "connect failed: " & errText
        WriteProbeLog report
        Exit Sub
    End If
    cr = BuildX224Cr(NEG_SSL Or NEG_HYBRID)
    If Not TcpSendAll(s, cr, errText) Then
        report = report & "send failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    n = TcpRecv(s, 5000, rx, errText)
    If n <= 0 Then
        report = report & "no X.224 response: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    report = report & "x224 rx " & n & " bytes:" & vbCrLf & HexDump(rx, 64) & vbCrLf
    ok = ParseX224Cc(rx, selected, detail)
    report = report & "x224: " & detail & vbCrLf
    If Not ok Or (selected And (NEG_SSL Or NEG_HYBRID)) = 0 Then
        report = report & "server did not select TLS; nothing to handshake"
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    ok = TlsConnect(s, host, report)
    report = report & "TlsConnect=" & CStr(ok) & vbCrLf
    If ok Then
        Dim rx2() As Byte
        Dim n2    As Long
        Dim er2   As String
        n2 = TlsRecv(s, 3000, rx2, er2)
        report = report & "TlsRecv=" & n2 & " err=" & er2 & vbCrLf
        If n2 > 0 Then
            report = report & "plain=" & ToAscii(rx2, LBound(rx2), n2) & vbCrLf
        End If
    End If
    TlsClose
    TcpClose s
    WriteProbeLog report
End Sub

' S8 probe: X.224 -> TLS -> CredSSP/NLA (current-user NTLM).

'================================================
' RunNlaProbe
'================================================
Public Sub RunNlaProbe(ByVal target As String)
    Dim host     As String
    Dim port     As Long
    Dim colon    As Long
    Dim s        As Long
    Dim errText  As String
    Dim cr()     As Byte
    Dim rx()     As Byte
    Dim n        As Long
    Dim selected As Long
    Dim detail   As String
    Dim report   As String
    Dim ok       As Boolean
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 3389
    End If
    If port <= 0 Or port > 65535 Then port = 3389
    report = "NLA probe " & host & ":" & port & vbCrLf
    s = TcpConnect(host, port, errText)
    If s = 0 Then
        report = report & "connect failed: " & errText
        WriteProbeLog report
        Exit Sub
    End If
    cr = BuildX224Cr(NEG_SSL Or NEG_HYBRID)
    If Not TcpSendAll(s, cr, errText) Then
        report = report & "send failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    n = TcpRecv(s, 5000, rx, errText)
    If n <= 0 Then
        report = report & "no X.224 response: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    ok = ParseX224Cc(rx, selected, detail)
    report = report & "x224: " & detail & vbCrLf
    If Not ok Or (selected And (NEG_SSL Or NEG_HYBRID)) = 0 Then
        report = report & "no TLS selected"
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    ok = TlsConnect(s, host, report)
    report = report & "TLS=" & CStr(ok) & vbCrLf
    If ok Then
        ok = NlaConnect(s, host, report)
        report = report & "NLA=" & CStr(ok) & vbCrLf
    End If
    NtlmClose
    TlsClose
    TcpClose s
    WriteProbeLog report
End Sub

' S7 control: plain TLS + HTTP GET, no RDP. Proves the record layer works.

'================================================
' RunHttpsProbe
'================================================
Public Sub RunHttpsProbe(ByVal target As String)
    Dim host    As String
    Dim port    As Long
    Dim colon   As Long
    Dim s       As Long
    Dim errText As String
    Dim report  As String
    Dim req()   As Byte
    Dim rx()    As Byte
    Dim n       As Long
    Dim ok      As Boolean
    Dim headLen As Long
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 443
    End If
    If port <= 0 Or port > 65535 Then port = 443
    report = "HTTPS probe " & host & ":" & port & vbCrLf
    s = TcpConnect(host, port, errText)
    If s = 0 Then
        report = report & "connect failed: " & errText
        WriteProbeLog report
        Exit Sub
    End If
    ok = TlsConnect(s, host, report)
    report = report & "TLS=" & CStr(ok) & vbCrLf
    If ok Then
        req = AsciiBytes("GET / HTTP/1.0" & vbCrLf & "Host: " & host & vbCrLf & vbCrLf)
        If TlsSend(s, req, errText) Then
            n = TlsRecv(s, 5000, rx, errText)
            report = report & "TlsRecv=" & n & " err=" & errText & vbCrLf
            If n > 0 Then
                headLen = n
                If headLen > 120 Then headLen = 120
                report = report & "plain first 120: " & Replace(ToAscii(rx, 0, headLen), vbCrLf, " | ") & vbCrLf
            End If
        Else
            report = report & "TLS send failed: " & errText
        End If
    End If
    TlsClose
    TcpClose s
    WriteProbeLog report
End Sub

' S1b probe: which security protocols does the server accept when we do not
' insist on NLA? Tries each request mask on its own connection.

'================================================
' RunProtocolProbe
'================================================
Public Sub RunProtocolProbe(ByVal target As String)
    Dim host          As String
    Dim port          As Long
    Dim colon         As Long
    Dim report        As String
    Dim masks(0 To 7) As Long
    Dim i             As Long
    Dim s             As Long
    Dim errText       As String
    Dim cr()          As Byte
    Dim rx()          As Byte
    Dim n             As Long
    Dim selected      As Long
    Dim detail        As String
    Dim ok            As Boolean
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 3389
    End If
    If port <= 0 Or port > 65535 Then port = 3389
    masks(0) = NEG_RDP
    masks(1) = NEG_SSL
    masks(2) = NEG_HYBRID
    masks(3) = NEG_HYBRID_EX
    masks(4) = NEG_SSL Or NEG_RDP
    masks(5) = NEG_HYBRID Or NEG_SSL Or NEG_RDP
    masks(6) = NEG_HYBRID_EX Or NEG_HYBRID Or NEG_SSL Or NEG_RDP
    masks(7) = NEG_SSL Or NEG_HYBRID
    report = "protocol probe " & host & ":" & port & vbCrLf
    For i = 0 To 7
        report = report & "req=" & Hex$(masks(i)) & " (" & ProtocolName(masks(i)) & ") -> "
    s = TcpConnect(host, port, errText)
        If s = 0 Then
            report = report & "connect failed: " & errText & vbCrLf
        Else
            cr = BuildX224Cr(masks(i))
            If Not TcpSendAll(s, cr, errText) Then
                report = report & "send failed: " & errText & vbCrLf
            Else
                n = TcpRecv(s, 4000, rx, errText)
                If n <= 0 Then
                    report = report & "no answer (" & n & ")" & vbCrLf
                Else
                    ok = ParseX224Cc(rx, selected, detail)
                    If ok Then
                        report = report & "selected=" & selected & " " & ProtocolName(selected) & _
                                 " [" & HexDump(rx, 19) & "]" & vbCrLf
                    Else
                        report = report & "rejected: " & detail & " [" & HexDump(rx, 19) & "]" & vbCrLf
                    End If
                End If
            End If
            TcpClose s
        End If
    Next i
    WriteProbeLog report
End Sub

' RSA isolation probe: reads modulus/exponent/data hex from rsa_in.txt and
' writes the PKCS#1 v1.5 ciphertext to rsa_out.txt so a local key can check it.

'================================================
' RunRsaProbe
'================================================
Public Sub RunRsaProbe()
    Dim modulus()  As Byte
    Dim exponent() As Byte
    Dim data()     As Byte
    Dim ct()       As Byte
    Dim lines()    As String
    Dim i          As Long
    Dim path       As String
    Dim txt        As String
    path = ExeDirW() & "\rsa_in.txt"
    txt = ReadAllTextW(path)
    txt = Replace(txt, vbCr, "")
    lines = Split(txt, vbLf)
    If UBound(lines) < 2 Then Exit Sub
    modulus = HexDecode(Trim$(lines(0)))
    exponent = HexDecode(Trim$(lines(1)))
    data = HexDecode(Trim$(lines(2)))
    ct = RsaPkcs1Encrypt(modulus, exponent, data)
    WriteTextW ExeDirW() & "\rsa_out.txt", HexEncode(ct) & vbCrLf & _
               "modlen=" & ArrayLen(modulus) & " ctlen=" & ArrayLen(ct) & vbCrLf
End Sub

' S2 probe: X.224 then the MCS connection sequence (Connect Initial, Erect
' Domain, Attach User, Channel Joins).

'================================================
' RunMcsProbe
'================================================
Public Sub RunMcsProbe(ByVal target As String)
    Dim host      As String
    Dim port      As Long
    Dim colon     As Long
    Dim s         As Long
    Dim errText   As String
    Dim cr()      As Byte
    Dim rx()      As Byte
    Dim n         As Long
    Dim selected  As Long
    Dim detail    As String
    Dim report    As String
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 3389
    End If
    If port <= 0 Or port > 65535 Then port = 3389
    report = "MCS probe " & host & ":" & port & vbCrLf
    s = TcpConnect(host, port, errText)
    If s = 0 Then
        report = report & "connect failed: " & errText
        WriteProbeLog report
        Exit Sub
    End If
    cr = BuildX224Cr(NEG_SSL Or NEG_HYBRID)
    If Not TcpSendAll(s, cr, errText) Then
        report = report & "x224 send failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    n = TcpRecv(s, 5000, rx, errText)
    If n <= 0 Then
        report = report & "no x224 response: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    If ParseX224Cc(rx, selected, detail) Then
        report = report & "x224: " & detail & vbCrLf
    Else
        report = report & "x224: " & detail & vbCrLf
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    If (selected And NEG_SSL) <> 0 Then
        Dim okTls As Boolean
        okTls = TlsConnect(s, host, report)
        report = report & "TLS=" & CStr(okTls) & vbCrLf
        If Not okTls Then
            NtlmClose
            TlsClose
            TcpClose s
            WriteProbeLog report
            Exit Sub
        End If
        McsUseTls True
    End If
    If McsConnect(s, report) Then
        report = report & "MCS OK, user channel=" & McsUserChannel() & vbCrLf
    Else
        report = report & "MCS failed" & vbCrLf
    End If
    TcpClose s
    WriteProbeLog report
End Sub

' Raw RSA known-answer probe: reads modulus (BE) and base (LE) hex from
' big_in.txt and writes the little-endian result to big_out.txt.

'================================================
' RunBigProbe
'================================================
Public Sub RunBigProbe()
    Dim lines()   As String
    Dim modulus() As Byte
    Dim base()    As Byte
    Dim out()     As Byte
    Dim expValue  As Long
    Dim txt       As String
    txt = Replace(ReadAllTextW(ExeDirW() & "\big_in.txt"), vbCr, "")
    lines = Split(txt, vbLf)
    If UBound(lines) < 1 Then Exit Sub
    expValue = 65537
    If UBound(lines) >= 2 Then
        If Len(Trim$(lines(2))) > 0 Then expValue = Val(Trim$(lines(2)))
    End If
    modulus = HexDecode(Trim$(lines(0)))
    base = HexDecode(Trim$(lines(1)))
    out = RawRsaLe(modulus, expValue, base)
    WriteTextW ExeDirW() & "\big_out.txt", HexEncode(out) & vbCrLf
End Sub

' NTLM validator probe: exchanges a negotiate/authenticate pair with a local
' SSPI AcceptSecurityContext server so the exact status can be reported.

'================================================
' RunNtlmTestProbe
'================================================
Public Sub RunNtlmTestProbe(ByVal target As String, ByVal user As String, ByVal domain As String, ByVal password As String)
    Dim host        As String
    Dim port        As Long
    Dim colon       As Long
    Dim s           As Long
    Dim errText     As String
    Dim report      As String
    Dim nego()      As Byte
    Dim chal()      As Byte
    Dim auth()      As Byte
    Dim hdr(0 To 3) As Byte
    Dim rx()        As Byte
    Dim n           As Long
    Dim lenField    As Long
    Dim status      As Long
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 14400
    End If
    report = "NTLM validator probe " & host & ":" & port & " user=" & user & vbCrLf
    If domain = "." Then domain = ""
    s = TcpConnect(host, port, errText)
    If s = 0 Then
        report = report & "connect failed: " & errText
        WriteProbeLog report
        Exit Sub
    End If
    nego = NtlmNegotiate()
    PutU32BE hdr, 0, ArrayLen(nego)
    If Not TcpSendAll(s, Concat(hdr, nego), errText) Then
        report = report & "send negotiate failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    n = TcpRecv(s, 5000, rx, errText)
    If n < 4 Then
        report = report & "no challenge: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    lenField = U32BE(rx, 0)
    If lenField + 4 > n Then
        report = report & "short challenge"
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    chal = DerBytes(rx, 4, lenField)
    report = report & "challenge: " & ArrayLen(chal) & " bytes" & vbCrLf
    report = report & "chalhex: " & HexEncode(chal) & vbCrLf
    auth = NtlmAuthenticate(nego, chal, NewBytes(0), user, domain, password, EnvW("COMPUTERNAME"), errText)
    If ArrayLen(auth) = 0 Then
        report = report & "authenticate build failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    report = report & "authenticate: " & ArrayLen(auth) & " bytes" & vbCrLf
    report = report & "authhex: " & HexEncode(auth) & vbCrLf
    PutU32BE hdr, 0, ArrayLen(auth)
    If Not TcpSendAll(s, Concat(hdr, auth), errText) Then
        report = report & "send authenticate failed: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    n = TcpRecv(s, 5000, rx, errText)
    If n < 4 Then
        report = report & "no status: " & errText
        TcpClose s
        WriteProbeLog report
        Exit Sub
    End If
    status = U32BE(rx, 0)
    report = report & "server status: 0x" & Hex$(status) & _
              " (" & NtlmStatusName(status) & ")" & vbCrLf
    TcpClose s
    WriteProbeLog report
End Sub

'================================================
' NtlmStatusName
'================================================
Private Function NtlmStatusName(ByVal st As Long) As String
    Select Case st
        Case 0: NtlmStatusName = "SEC_E_OK"
        Case &H80090308: NtlmStatusName = "SEC_E_INVALID_TOKEN"
        Case &H8009030C: NtlmStatusName = "SEC_E_LOGON_DENIED"
        Case &H8009030F: NtlmStatusName = "SEC_E_MESSAGE_ALTERED"
        Case &H8009030D: NtlmStatusName = "SEC_E_UNKNOWN_CREDENTIALS"
        Case &H80090311: NtlmStatusName = "SEC_E_NO_AUTHENTICATING_AUTHORITY"
        Case &H80090304: NtlmStatusName = "SEC_E_INTERNAL_ERROR"
        Case Else: NtlmStatusName = "unknown"
    End Select
End Function

'================================================
' WriteProbeLog
'================================================
Private Sub WriteProbeLog(ByVal text As String)
    WriteTextW ExeDirW() & "\probe.log", text
End Sub

#End If
