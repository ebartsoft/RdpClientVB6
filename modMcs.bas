Attribute VB_Name = "modMcs"
Option Explicit

' MCS (T.125) connection sequence for RDP: Connect Initial, Erect Domain,
' Attach User and Channel Joins, plus SendData framing.
'
' The Connect Initial template below is a captured reference byte image. It
' isolates the transport and the MCS request/confirm exchange from the
' PER/GCC packing of the initial block set; the builder below constructs the
' Connect Initial from the specification.
' Captured reference PDUs
Private Const gRefConnectInitial As String = "030001C302F0807F658201B70401010401010101FF301A020122020102020100020101020100020101020300FFFF0201023019020101020101020101020101020100020101020204200201023020020300FFFF020300FC17020300FFFF020101020100020101020300FFFF02010204820151000500147C00018148000800100001C00044756361813A01C0EA000C0008002003580201CA03AA09040000BB4700007200640070002D0074006500730074000000000000000000000000000000000004000000000000000C0000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000001CA01000000000018000F00E3050000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000007000000000000000000000000000000000000000000000004C00C000D0000000000000002C00C001B0000000000000003C03800040000007264706472000000000080C0726470736E640000000000C0636C6970726472000000A0C0647264796E766300000080C0"
Private Const REF_ERECT As String = "0300000C02F0800401000100"
Private Const REF_ATTACH As String = "0300000802F08028"
Private Const REF_JOIN_CHANNELS As String = "03F0,03EB,03EC,03ED,03EE"
Private Const MCS_DOMAIN_PARAMS As String = "0401010401010101FF301A020122020102020100020101020100020101020300FFFF0201023019020101020101020101020101020100020101020204200201023020020300FFFF020300FC17020300FFFF020101020100020101020300FFFF020102"
Private Const GCC_PREFIX As String = "000500147C00018148000800100001C00044756361"
Private mUserChannel      As Long
Private mLastChannel      As Long
Private mSock             As Long
Private mIn()             As Byte
Private mInLen            As Long
Private mInOff            As Long
Private mUseTls           As Boolean
Private mSelectedProtocol As Long
Private mLastResponse()   As Byte
' Channel ids assigned by the server in the Server Network Data block, in the
' same order as the CS_NET requests.  Only the first 16 are ever needed.
Private mChanIds(0 To 15) As Long
Private mChanCount        As Long
Private mIoChannel        As Long
Private mMsgChannel       As Long
Private mServerExtendedData As Boolean
' ------------------------------------------------------------------ public
' MCS rides inside TLS when the server negotiated SSL/HYBRID.

'================================================
' McsUseTls
'================================================
Public Sub McsUseTls(ByVal active As Boolean)
    mUseTls = active
End Sub

' The protocol value selected by the server in the X.224 Connection Confirm.
' It is echoed back in CS_CORE serverSelectedProtocol (correct also when no
' negotiation response was received: PROTOCOL_RDP = 0).

'================================================
' McsSetSelectedProtocol
'================================================
Public Sub McsSetSelectedProtocol(ByVal selected As Long)
    mSelectedProtocol = selected
End Sub

' Extended Client Data Blocks (CS_MCS_MSGCHANNEL) are only allowed when the
' server's X.224 Negotiation Response advertised EXTENDED_CLIENT_DATA_SUPPORTED.

'================================================
' McsSetExtendedData
'================================================
Public Sub McsSetExtendedData(ByVal supported As Boolean)
    mServerExtendedData = supported
End Sub

'================================================
' McsConnect
'================================================
Public Function McsConnect(ByVal sock As Long, ByRef logText As String) As Boolean
    Dim pdu()   As Byte
    Dim ids()   As String
    Dim i       As Long
    Dim errText As String
    Dim ct      As Long
    Dim userCh  As Long
    McsConnect = False
    mSock = sock
    mIn = NewBytes(0)
    mInLen = 0
    mInOff = 0
    mUserChannel = 0
    mLastChannel = 0
    ' 1. Connect Initial (captured image)
    If DbgEnv("RDP_MCS_CAPTURE") = "1" Then
        pdu = ConnectInitialImage()
    Else
        pdu = BuildConnectInitial()
    End If
    If Not SendBytes(pdu, errText) Then
        logText = logText & "MCS: connect initial send failed: " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "MCS: connect initial sent (" & ArrayLen(pdu) & " bytes)" & vbCrLf
    If Not ReadPdu(pdu, 5000, errText) Then
        logText = logText & "MCS: no connect response: " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "MCS: connect response rx " & ArrayLen(pdu) & " bytes, first bytes " & _
              HexEncode(DerBytes(pdu, 7, MinLong(4, ArrayLen(pdu) - 7))) & vbCrLf
    mLastResponse = pdu
    ParseServerNet pdu, logText
    If ArrayLen(pdu) < 10 Or pdu(7) <> &H7F Or pdu(8) <> &H66 Then
        logText = logText & "MCS: unexpected connect response tag" & vbCrLf
        Exit Function
    End If
    ' 2. Erect Domain Request
    If Not SendPdu(HexDecode(REF_ERECT), errText) Then
        logText = logText & "MCS: erect domain send failed: " & errText & vbCrLf
        Exit Function
    End If
    logText = logText & "MCS: erect domain sent" & vbCrLf
    ' 3. Attach User Request
    If Not SendPdu(HexDecode(REF_ATTACH), errText) Then
        logText = logText & "MCS: attach user send failed: " & errText & vbCrLf
        Exit Function
    End If
    If Not ReadPdu(pdu, 5000, errText) Then
        logText = logText & "MCS: no attach user confirm: " & errText & vbCrLf
        Exit Function
    End If
    If ArrayLen(pdu) < 11 Or pdu(7) <> &H2E Then
        logText = logText & "MCS: unexpected attach confirm: " & HexEncode(pdu) & vbCrLf
        Exit Function
    End If
    userCh = U16BE(pdu, 9)
    mUserChannel = userCh
    logText = logText & "MCS: attach user confirm, user channel=" & userCh & " raw=" & HexEncode(pdu) & vbCrLf
    ' 4. Channel joins: the user channel (required by MS-RDPBCGR 2.2.1.8),
    ' then the I/O channel and the virtual channels.  The ids the server
    ' assigned are used when they could be parsed out of the connect response.
    ids = Split(BuildJoinList(userCh), ",")
    For i = 0 To UBound(ids)
        If Not SendPdu(BuildJoin(userCh, CLng("&H" & ids(i))), errText) Then
            logText = logText & "MCS: channel join send failed: " & errText & vbCrLf
            Exit Function
        End If
        If Not ReadPdu(pdu, 5000, errText) Then
            logText = logText & "MCS: no join confirm for " & ids(i) & ": " & errText & vbCrLf
            Exit Function
        End If
        If ArrayLen(pdu) < 11 Or pdu(7) <> &H3E Then
            logText = logText & "MCS: unexpected join confirm: " & HexEncode(pdu) & vbCrLf
            Exit Function
        End If
        logText = logText & "MCS: join " & ids(i) & " confirmed (result " & U16BE(pdu, 8) & ")" & vbCrLf
    Next i
    McsConnect = True
    logText = logText & "MCS: connected" & vbCrLf
End Function

'================================================
' McsUserChannel
'================================================
Public Function McsUserChannel() As Long
    McsUserChannel = mUserChannel
End Function

'================================================
' McsLastChannel
'================================================
Public Function McsLastChannel() As Long
    McsLastChannel = mLastChannel
End Function

' The third virtual channel advertised in CS_NET is cliprdr.  The server
' normally assigns 1004/1005/1006 for rdpdr/rdpsnd/cliprdr; the parsed ids are
' used when available so a different assignment still works.

'================================================
' McsCliprdrChannel
'================================================
Public Function McsCliprdrChannel() As Long
    Dim id As Long
    id = McsChannelId(2)
    If id = 0 Then id = &H3EE
    McsCliprdrChannel = id
End Function

' The fourth virtual channel advertised in CS_NET is drdynvc, which carries
' the dynamic channels.  Zero means the server did not assign it (no dynamic
' channel support, or virtual channels were disabled).

'================================================
' McsDrdynvcChannel
'================================================
Public Function McsDrdynvcChannel() As Long
    If DbgEnv("RDP_NOVC") = "1" Then Exit Function
    If mChanCount >= 4 Then McsDrdynvcChannel = mChanIds(3)
End Function

' The second virtual channel advertised in CS_NET is rdpsnd (audio output).

'================================================
' McsSndChannel
'================================================
Public Function McsSndChannel() As Long
    Dim id As Long
    id = McsChannelId(1)
    If id = 0 Then id = &H3ED&
    McsSndChannel = id
End Function

' The first virtual channel advertised in CS_NET is rdpdr (device redirector).

'================================================
' McsRdpdrChannel
'================================================
Public Function McsRdpdrChannel() As Long
    Dim id As Long
    id = McsChannelId(0)
    If id = 0 Then id = &H3EC&
    McsRdpdrChannel = id
End Function

' 0-based index into the Server Network Data channel list.

'================================================
' McsChannelId
'================================================
Public Function McsChannelId(ByVal index As Long) As Long
    If index >= 0 And index < mChanCount Then McsChannelId = mChanIds(index)
End Function

' The Server Network Data block (TS_UD_SC_NET, 0x0C03) sits inside the GCC
' response blob: type, length, MCS channel id, channel count, then the ids of
' the virtual channels in the order they were requested.  It is located by its
' header signature and a length that matches the channel count exactly.

'================================================
' ParseServerNet
'================================================
Private Sub ParseServerNet(ByRef pdu() As Byte, ByRef logText As String)
    Dim n    As Long
    Dim i    As Long
    Dim blen As Long
    Dim cnt  As Long
    Dim j    As Long
    Dim id   As Long
    Dim ok   As Boolean
    Dim ids  As String
    mChanCount = 0
    mIoChannel = 0
    mMsgChannel = 0
    n = ArrayLen(pdu)
    For i = 7 To n - 8
        If pdu(i) = &H3 And pdu(i + 1) = &HC Then
            blen = U16LE(pdu, i + 2)
            cnt = U16LE(pdu, i + 6)
            If cnt > 0 And cnt <= 16 And blen = 8 + 2 * cnt And i + blen <= n Then
                ok = True
                For j = 0 To cnt - 1
                    id = U16LE(pdu, i + 8 + 2 * j)
                    If id < 1000 Then ok = False
                Next j
                If ok Then
                    mIoChannel = U16LE(pdu, i + 4)
                    For j = 0 To cnt - 1
                        mChanIds(j) = U16LE(pdu, i + 8 + 2 * j)
                        If j > 0 Then ids = ids & ","
                        ids = ids & mChanIds(j)
                    Next j
                    mChanCount = cnt
                    logText = logText & "MCS: io channel " & mIoChannel & _
                              ", vc ids " & ids & vbCrLf
                    Exit For
                End If
            End If
        End If
    Next i
    If mChanCount = 0 Then
        logText = logText & "MCS: server channel ids not parsed" & vbCrLf
        Exit Sub
    End If
    For i = 7 To n - 6
        If pdu(i) = &H4 And pdu(i + 1) = &HC And U16LE(pdu, i + 2) = 6 Then
            mMsgChannel = U16LE(pdu, i + 4)
            logText = logText & "MCS: message channel " & mMsgChannel & vbCrLf
            Exit For
        End If
    Next i
End Sub

'================================================
' Hex4
'================================================
Private Function Hex4(ByVal v As Long) As String
    Hex4 = Right$("0000" & Hex$(v And &HFFFF&), 4)
End Function

' User channel first, then the ids a minimal client always joins, then every
' id the server actually assigned (so drdynvc is joined wherever it landed).

'================================================
' BuildJoinList
'================================================
Private Function BuildJoinList(ByVal userCh As Long) As String
    Dim s    As String
    Dim seen As String
    Dim i    As Long
    Dim id   As Long
    Dim h    As String
    s = Hex4(userCh)
    If DbgEnv("RDP_NOVC") = "1" Then
        BuildJoinList = s & ",03EB"
        Exit Function
    End If
    s = s & "," & REF_JOIN_CHANNELS
    seen = "," & s & ","
    If mIoChannel <> 0 Then
        If InStr(1, seen, "," & Hex4(mIoChannel) & ",", vbTextCompare) = 0 Then
            s = s & "," & Hex4(mIoChannel)
            seen = seen & Hex4(mIoChannel) & ","
        End If
    End If
    For i = 0 To mChanCount - 1
        id = mChanIds(i)
        h = Hex4(id)
        If InStr(1, seen, "," & h & ",", vbTextCompare) = 0 Then
            s = s & "," & h
            seen = seen & h & ","
        End If
    Next i
    If mMsgChannel <> 0 Then
        h = Hex4(mMsgChannel)
        If InStr(1, seen, "," & h & ",", vbTextCompare) = 0 Then
            s = s & "," & h
            seen = seen & h & ","
        End If
    End If
    BuildJoinList = s
End Function

'================================================
' McsConnectResponse
'================================================
Public Function McsConnectResponse() As Byte()
    McsConnectResponse = mLastResponse
End Function

'================================================
' McsReadPdu
'================================================
Public Function McsReadPdu(ByRef pdu() As Byte, ByVal timeoutMs As Long, ByRef errText As String) As Boolean
    McsReadPdu = ReadPdu(pdu, timeoutMs, errText)
End Function

' Builds an MCS SendData Request carrying one RDP PDU. The userData length is
' a PER length determinant (1 byte below 128), as captured from a real client:
'   03 .. 02 F0 80 64 <initiator:2> <channel:2> 70 <perlen> <data>

'================================================
' McsSendData
'================================================
Public Function McsSendData(ByRef payload() As Byte) As Byte()
    McsSendData = McsSendDataTo(McsIoChannel(), payload)
End Function

' Channel that carries slow-path share PDUs (1003 in practice).

'================================================
' McsIoChannel
'================================================
Public Function McsIoChannel() As Long
    If mIoChannel <> 0 Then
        McsIoChannel = mIoChannel
    Else
        McsIoChannel = &H3EB
    End If
End Function

' Explicit MCS message channel id from SC_MCS_MSGCHANNEL (0 when absent).

'================================================
' McsHasMsgChannel
'================================================
Public Function McsHasMsgChannel() As Boolean
    McsHasMsgChannel = (mMsgChannel <> 0)
End Function

' Auto-detect responses go there; fall back to the I/O channel if absent.

'================================================
' McsMsgChannel
'================================================
Public Function McsMsgChannel() As Long
    If mMsgChannel <> 0 Then
        McsMsgChannel = mMsgChannel
    Else
        McsMsgChannel = McsIoChannel()
    End If
End Function

'================================================
' McsSendDataTo
'================================================
Public Function McsSendDataTo(ByVal channelId As Long, ByRef payload() As Byte) As Byte()
    Dim hdr() As Byte
    Dim n     As Long
    n = ArrayLen(payload)
    hdr = NewBytes(6)
    hdr(0) = &H64
    PutU16BE hdr, 1, mUserChannel
    PutU16BE hdr, 3, channelId
    hdr(5) = &H70                          ' dataPriority (high) + segmentation (begin|end)
    McsSendDataTo = TpktX224(Concat(hdr, Concat(PerLenBytes(n), payload)))
End Function

' ------------------------------------------------------------------ helpers

'================================================
' BuildJoin
'================================================
Private Function BuildJoin(ByVal userCh As Long, ByVal channelId As Long) As Byte()
    Dim body() As Byte
    body = NewBytes(5)
    body(0) = &H38
    PutU16BE body, 1, userCh
    PutU16BE body, 3, channelId
    BuildJoin = TpktX224(body)
End Function

'================================================
' SendPdu
'================================================
Private Function SendPdu(ByRef pdu() As Byte, ByRef errText As String) As Boolean
    SendPdu = SendBytes(pdu, errText)
End Function

'================================================
' SendBytes
'================================================
Private Function SendBytes(ByRef data() As Byte, ByRef errText As String) As Boolean
    If mUseTls Then
        SendBytes = TlsSend(mSock, data, errText)
    Else
        SendBytes = TcpSendAll(mSock, data, errText)
    End If
End Function

'================================================
' RecvBytes
'================================================
Private Function RecvBytes(ByVal timeoutMs As Long, ByRef data() As Byte, ByRef errText As String) As Long
    If mUseTls Then
        RecvBytes = TlsRecv(mSock, timeoutMs, data, errText)
    Else
        RecvBytes = TcpRecv(mSock, timeoutMs, data, errText)
    End If
End Function

' Copy of the captured image, adjusted for the negotiated transport.

'================================================
' ConnectInitialImage
'================================================
Private Function ConnectInitialImage() As Byte()
    Dim b() As Byte
    b = HexDecode(RefConnectInitial())
    If mUseTls And ArrayLen(b) > 390 Then
        ' CS_SECURITY encryptionMethods/extEncryptionMethods must be zero when
        ' the transport already provides confidentiality (TLS).
        b(387) = 0: b(388) = 0: b(389) = 0: b(390) = 0
    End If
    ConnectInitialImage = b
End Function

' ------------------------------------------------------------------ builder
'
' The captured image above is malformed as GCC: its first block declares
' length 0x4400 and its "version" field is not a version. A Windows server
' resets the connection, so the Connect Initial is built from the
' specification instead. Only the MCS domain parameters (constant) are taken
' from the capture.

' One GCC user-data block: type (LE) + length (LE, header included) + body.

'================================================
' GccBlock
'================================================
Private Function GccBlock(ByVal btype As Long, ByRef body() As Byte) As Byte()
    Dim hdr() As Byte
    hdr = NewBytes(4)
    PutU16LE hdr, 0, btype
    PutU16LE hdr, 2, ArrayLen(body) + 4
    GccBlock = Concat(hdr, body)
End Function

'================================================
' PadTo
'================================================
Private Function PadTo(ByRef src() As Byte, ByVal n As Long) As Byte()
    Dim out() As Byte
    Dim i     As Long
    Dim lim   As Long
    out = NewBytes(n)
    lim = ArrayLen(src)
    If lim > n Then lim = n
    For i = 0 To lim - 1
        out(i) = src(LBound(src) + i)
    Next i
    PadTo = out
End Function

'================================================
' ClientWidth
'================================================
Public Function ClientWidth() As Long
    If gClientWidth > 0 Then
        ClientWidth = gClientWidth
    ElseIf gWidth > 0 Then
        ClientWidth = gWidth
    Else
        ClientWidth = 1024
    End If
End Function

'================================================
' ClientHeight
'================================================
Public Function ClientHeight() As Long
    If gClientHeight > 0 Then
        ClientHeight = gClientHeight
    ElseIf gHeight > 0 Then
        ClientHeight = gHeight
    Else
        ClientHeight = 768
    End If
End Function

' Requested session colour depth for the Core Data fields.  The test host
' refuses 4/8/15 bpp (or silently upgrades them to 16), so only 16/24/32 are
' offered and negotiated; anything else falls back to 32.

'================================================
' RequestedBpp
'================================================
Public Function RequestedBpp() As Long
    Select Case gBpp
        Case 16, 24, 32
            RequestedBpp = gBpp
        Case Else
            RequestedBpp = 32
    End Select
End Function

' CS_CORE: desktop geometry, keyboard, client name and colour support.

'================================================
' BuildCore
'================================================
Private Function BuildCore() As Byte()
    Dim body()  As Byte
    Dim bpp     As Long
    Dim legacy  As Long
    Dim high    As Long
    Dim support As Long
    Dim early   As Long
    bpp = RequestedBpp()
    ' Advertise exactly the requested depth as supported; a broad mask lets
    ' the server silently upgrade a lower request to 16 bpp.
    Select Case bpp
        Case 16
            legacy = &HCA03&: high = 16: support = &H2&
        Case 24
            legacy = &HCA04&: high = 24: support = &H1&
        Case Else
            ' 32 bpp is requested through WANT_32BPP_SESSION; highColorDepth
            ' carries the 24-bpp fallback required by the spec.
            legacy = &HCA04&: high = 24: support = &H8&
    End Select
    early = &H1& Or &H8& Or &H20&        ' ERRINFO | STRONG_KEYS | CONN_TYPE
    If bpp = 32 Then early = early Or &H2& ' WANT_32BPP_SESSION
    If NetCharActive() Then early = early Or &H80& ' SUPPORT_NETCHAR_AUTODETECT
    ' 230-byte body, matching the layout a real client sends (block length 234).
    ' keyboardType/SubType/FunctionKey are UINT32, not UINT16.
    body = NewBytes(230)
    PutU32LE body, 0, &H8000D               ' version 8.13, as a real client sends
    PutU16LE body, 4, ClientWidth()
    PutU16LE body, 6, ClientHeight()
    PutU16LE body, 8, legacy                ' colour depth (ignored, post-beta2 follows)
    PutU16LE body, 10, &HAA03&              ' SAS sequence
    PutU32LE body, 12, &H409                ' US keyboard layout
    PutU32LE body, 16, &HE00&               ' client build
    CopyInto PadTo(Utf16LeBytes("RdpClientVB6"), 32), body, 20
    PutU32LE body, 52, 4                    ' keyboard type (IBM enhanced)
    PutU32LE body, 56, 0                    ' keyboard sub-type
    PutU32LE body, 60, 12                   ' function key count
    ' 64..127: imeFileName, zero
    PutU16LE body, 128, legacy              ' post-beta2 colour depth
    PutU16LE body, 130, 1                   ' client product id
    PutU32LE body, 132, 0                   ' serial number
    PutU16LE body, 136, high                ' high colour depth
    PutU16LE body, 138, support             ' supported colour depth flags
    PutU16LE body, 140, early               ' early capability flags
    ' 142..205: client dig product id, zero
    body(206) = ConnTypeByte()              ' connection type (as mstsc, .rdp overridable)
    PutU32LE body, 208, mSelectedProtocol   ' serverSelectedProtocol from X.224
    ' 207 pad, 208 serverSelectedProtocol, 212/216 physical size,
    ' 220 orientation, 222/226 scale factors: zero is accepted
    BuildCore = GccBlock(&HC001&, body)
End Function

' Network characteristics detection is only advertised when the connection
' speed is Detect (auto) and both auto-detect options are enabled.  Fixed
' speeds never ask the server to run continuous bandwidth measurement.

'================================================
' NetCharActive
'================================================
Public Function NetCharActive() As Boolean
    NetCharActive = (gConnType = 7) And gNetworkAutoDetect And gBandwidthAutoDetect
End Function

' The .rdp "connection type" byte (1 modem .. 6 LAN, 7 autodetect).  Value 7
' is only meaningful with SUPPORT_NETCHAR_AUTODETECT; when network autodetect
' is disabled it falls back to LAN so the server does not ignore the byte.

'================================================
' ConnTypeByte
'================================================
Public Function ConnTypeByte() As Long
    Dim n As Long
    n = gConnType
    If n < 1 Or n > 7 Then n = 6
    If n = 7 Then
        If Not gNetworkAutoDetect Or Not gBandwidthAutoDetect Then n = 6
    End If
    ConnTypeByte = n
End Function

' Test hook: one byte of the CS_CORE body (the GCC block header is skipped).

#If DEBUG_BUILD Then
'================================================
' McsTestCoreByte
'================================================
Public Function McsTestCoreByte(ByVal index As Long) As Long
    Dim b() As Byte
    If index < 0 Or index >= 230 Then Exit Function
    b = BuildCore()
    McsTestCoreByte = b(4 + index) And &HFF
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' McsTestCoreU16
'================================================
Public Function McsTestCoreU16(ByVal index As Long) As Long
    Dim b() As Byte
    If index < 0 Or index > 228 Then Exit Function
    b = BuildCore()
    McsTestCoreU16 = U16LE(b, 4 + index)
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' McsTestHasMsgChannel
'================================================
Public Function McsTestHasMsgChannel() As Boolean
    Dim b() As Byte
    Dim i As Long
    b = BuildConnectInitial()
    For i = 0 To ArrayLen(b) - 5
        If b(i) = &H6 And b(i + 1) = &HC0 And U16LE(b, i + 2) = 8 Then
            McsTestHasMsgChannel = True
            Exit Function
        End If
    Next i
End Function

'================================================
' McsTestSetChannels
'================================================
Public Sub McsTestSetChannels(ByVal msgChannel As Long, ByVal lastChannel As Long)
    mMsgChannel = msgChannel
    mLastChannel = lastChannel
End Sub
#End If

' CS_SECURITY: no RDP-level encryption, TLS provides it.

'================================================
' BuildSecurity
'================================================
Private Function BuildSecurity() As Byte()
    Dim body() As Byte
    body = NewBytes(8)
    PutU32LE body, 0, &H1B&                 ' encryption methods offered (as mstsc)
    BuildSecurity = GccBlock(&HC002&, body)
End Function

' CS_NET: the virtual channels requested in the GCC and joined later.

'================================================
' BuildNet
'================================================
Private Function BuildNet() As Byte()
    Dim body()        As Byte
    Dim names(0 To 3) As String
    Dim opts(0 To 3)  As Long
    Dim i             As Long
    Dim chunk()       As Byte
    If DbgEnv("RDP_NOVC") = "1" Then
        body = NewBytes(4)
        PutU32LE body, 0, 0
        BuildNet = GccBlock(&HC003&, body)
        Exit Function
    End If
    ' rdpdr: no COMPRESS_RDP, so its channel chunks stay uncompressed even
    ' when bulk compression is advertised in the Client Info PDU.
    names(0) = "rdpdr": opts(0) = &HC0000000
    ' Diagnostics: advertising rdpdr without completing its handshake may keep
    ' Windows from starting audio redirection.  RDP_RDPDR_OFF=1 advertises a
    ' dummy name so the server never loads the redirector (channel ids keep
    ' their order, so the other channels still resolve).
    If DbgEnv("RDP_RDPDR_OFF") = "1" Then names(0) = "rdpdrx"
    ' Audio output can be switched off in Advanced; advertise an inert channel
    ' name then so Windows does not start audio redirection at all.  When a
    ' shared folder is active, keep the real rdpsnd channel: Windows otherwise
    ' does not initialize the RDPDR redirector, and the redirected drive never
    ' reaches the session.  The client still ignores incoming audio when
    ' Play remote audio here is off.
    If gAudioOut Or Len(gSharedFolder) > 0 Then
        names(1) = "rdpsnd"
    Else
        names(1) = "rdpsndx"
    End If
    opts(1) = &HC0000000
    ' cliprdr: keep INITIALIZED | ENCRYPT_RDP | SHOW_PROTOCOL but drop
    ' COMPRESS_RDP.  Windows then sends channel PDUs uncompressed, which this
    ' client can parse without a virtual-channel bulk decompressor.
    names(2) = "cliprdr": opts(2) = &HC0200000
    ' drdynvc: the dynamic channel manager.  Also without COMPRESS_RDP so DVC
    ' chunks need no decompression.  RDP_NODVC=1 leaves it out (diagnostics).
    If DbgEnv("RDP_NODVC") = "1" Then
        body = NewBytes(4 + 3 * 12)
        PutU32LE body, 0, 3
        For i = 0 To 2
            chunk = PadTo(AsciiBytes(names(i)), 8)
            CopyInto chunk, body, 4 + i * 12
            PutU32LE body, 4 + i * 12 + 8, opts(i)
        Next i
        BuildNet = GccBlock(&HC003&, body)
        Exit Function
    End If
    names(3) = "drdynvc": opts(3) = &HC0000000
    body = NewBytes(4 + 4 * 12)
    PutU32LE body, 0, 4
    For i = 0 To 3
        chunk = PadTo(AsciiBytes(names(i)), 8)
        CopyInto chunk, body, 4 + i * 12
        PutU32LE body, 4 + i * 12 + 8, opts(i)
    Next i
    BuildNet = GccBlock(&HC003&, body)
End Function

' CS_MCS_MSGCHANNEL: request the message channel used by network
' characteristics detection.  Only valid with extended client data support.

'================================================
' BuildMsgChannel
'================================================
Private Function BuildMsgChannel() As Byte()
    Dim body() As Byte
    body = NewBytes(4)
    PutU32LE body, 0, 0
    BuildMsgChannel = GccBlock(&HC006&, body)
End Function

' CS_CLUSTER: redirect a desktop session, no session id.

'================================================
' BuildCluster
'================================================
Private Function BuildCluster() As Byte()
    Dim body() As Byte
    body = NewBytes(8)
    PutU32LE body, 0, &H15&                 ' cluster flags (as mstsc)
    BuildCluster = GccBlock(&HC004&, body)
End Function

' PER length determinant (T.125): 1 byte below 128, else 0x80|hi then lo.

'================================================
' PerLenBytes
'================================================
Private Function PerLenBytes(ByVal n As Long) As Byte()
    Dim out() As Byte
    If n < 128 Then
        out = NewBytes(1)
        out(0) = n And &HFF
    ElseIf n < 16384 Then
        out = NewBytes(2)
        out(0) = &H80 Or ((n \ &H100) And &H3F)
        out(1) = n And &HFF
    Else
        out = NewBytes(3)
        out(0) = &HC0 Or ((n \ &H10000) And &H3F)
        out(1) = (n \ &H100) And &HFF
        out(2) = n And &HFF
    End If
    PerLenBytes = out
End Function

'================================================
' BuildGcc
'================================================
Private Function BuildGcc() As Byte()
    Dim gcc()    As Byte
    Dim blocks() As Byte
    blocks = BuildCore()
    Select Case Val(DbgEnv("RDP_GCC_BLOCKS"))
        Case 1
            ' core only
        Case 2
            blocks = Concat(blocks, BuildSecurity())
        Case 3
            blocks = Concat(blocks, BuildCluster())
        Case 4
            blocks = Concat(blocks, BuildNet())
        Case 5
            blocks = Concat(blocks, Concat(BuildCluster(), BuildSecurity()))
        Case 6
            blocks = Concat(blocks, Concat(BuildCluster(), BuildNet()))
        Case 7
            blocks = Concat(blocks, Concat(BuildSecurity(), BuildNet()))
        Case Else
            blocks = Concat(blocks, Concat(BuildCluster(), Concat(BuildSecurity(), BuildNet())))
    End Select
    If NetCharActive() And mServerExtendedData Then
        blocks = Concat(blocks, BuildMsgChannel())
    End If
    ' GCC conference create request: fixed header + h221 key "Duca", then the
    ' block-list length as a PER determinant, then the blocks themselves.
    gcc = Concat(HexDecode(GCC_PREFIX), Concat(PerLenBytes(ArrayLen(blocks)), blocks))
    BuildGcc = gcc
End Function

'================================================
' BuildConnectInitial
'================================================
Public Function BuildConnectInitial() As Byte()
    Dim body() As Byte
    Dim gcc()  As Byte
    Dim hdr()  As Byte
    Dim t()    As Byte
    Dim total  As Long
    gcc = BuildGcc()
    body = Concat(HexDecode(MCS_DOMAIN_PARAMS), Concat(HexDecode("04"), Concat(BerLength(ArrayLen(gcc)), gcc)))
    t = NewBytes(9)
    t(0) = &H3
    t(4) = &H2: t(5) = &HF0: t(6) = &H80
    t(7) = &H7F: t(8) = &H65
    hdr = Concat(t, BerLength(ArrayLen(body)))
    total = ArrayLen(hdr) + ArrayLen(body)
    PutU16BE hdr, 2, total
    BuildConnectInitial = Concat(hdr, body)
End Function

'================================================
' CopyInto
'================================================
Private Sub CopyInto(ByRef src() As Byte, ByRef dst() As Byte, ByVal off As Long)
    Dim i As Long
    Dim n As Long
    n = ArrayLen(src)
    For i = 0 To n - 1
        dst(off + i) = src(LBound(src) + i)
    Next i
End Sub

'================================================
' ReadPdu
'================================================
Private Function ReadPdu(ByRef pdu() As Byte, ByVal timeoutMs As Long, ByRef errText As String) As Boolean
    Dim hb()   As Byte
    Dim total  As Long
    Dim flen   As Long
    Dim hdrLen As Long
    ReadPdu = False
    ReDim hb(0 To 3)
    If Not ReadExactInto(hb, 0, 1, timeoutMs, errText) Then Exit Function
    If hb(0) <> &H3 Then
        ' Fast-path PDU (MS-RDPBCGR 2.2.9.1.1): one header byte (action and
        ' flags), then a PER length that counts the whole PDU.
        If Not ReadExactInto(hb, 1, 1, timeoutMs, errText) Then Exit Function
        flen = CLng(hb(1))
        hdrLen = 2
        If (hb(1) And &H80) <> 0 Then
            If Not ReadExactInto(hb, 2, 1, timeoutMs, errText) Then Exit Function
            flen = CLng(hb(1) And &H7F) * 256 + CLng(hb(2))
            hdrLen = 3
        End If
        If flen < hdrLen + 1 Or flen > 32768 Then
            errText = "bad fastpath length " & flen
            Exit Function
        End If
        pdu = NewBytes(flen)
        CopyMemory VarPtr(pdu(0)), VarPtr(hb(0)), hdrLen
        If flen > hdrLen Then
            If Not ReadExactInto(pdu, hdrLen, flen - hdrLen, timeoutMs, errText) Then
                Exit Function
            End If
        End If
        mLastChannel = 0
        ReadPdu = True
        Exit Function
    End If
    If Not ReadExactInto(hb, 1, 3, timeoutMs, errText) Then Exit Function
    total = CLng(hb(2) And &HFF) * 256 + CLng(hb(3) And &HFF)
    If total < 4 Or total > 65535 Then
        errText = "bad TPKT length " & total
        Exit Function
    End If
    pdu = NewBytes(total)
    CopyMemory VarPtr(pdu(0)), VarPtr(hb(0)), 4
    If total > 4 Then
        If Not ReadExactInto(pdu, 4, total - 4, timeoutMs, errText) Then Exit Function
    End If
    mLastChannel = 0
    If total >= 13 Then
        If pdu(7) = &H64 Or pdu(7) = &H68 Then mLastChannel = U16BE(pdu, 10)
    End If
    ReadPdu = True
End Function

' Reads exactly want bytes from the decrypted byte stream into dst(off..).
' mIn keeps a read cursor (mInOff) so consuming a PDU's 1-byte fast-path
' headers does not copy the whole buffered remainder each time; the buffer is
' compacted only when it is mostly consumed.

'================================================
' ReadExactInto
'================================================
Private Function ReadExactInto(ByRef dst() As Byte, ByVal off As Long, ByVal want As Long, ByVal timeoutMs As Long, ByRef errText As String) As Boolean
    Dim chunk() As Byte
    Dim n       As Long
    Dim keep    As Long
    Dim need    As Long
    Dim newCap  As Long
    Dim grown() As Byte
    ReadExactInto = False
    If want < 0 Then Exit Function
    If want = 0 Then
        ReadExactInto = True
        Exit Function
    End If
    Do While mInLen - mInOff < want
        n = RecvBytes(timeoutMs, chunk, errText)
        If n <= 0 Then
            If n = 0 Then errText = "peer closed"
            Exit Function
        End If
        If mInOff > 0 Then
            keep = mInLen - mInOff
            If keep > 0 Then CopyMemory VarPtr(mIn(0)), VarPtr(mIn(mInOff)), keep
            mInLen = keep
            mInOff = 0
        End If
        If mInLen = 0 Then
            If ArrayLen(mIn) < n Then ReDim mIn(0 To n - 1)
            CopyMemory VarPtr(mIn(0)), VarPtr(chunk(0)), n
            mInLen = n
        Else
            need = mInLen + n
            If ArrayLen(mIn) < need Then
                newCap = ArrayLen(mIn) * 2
                If newCap < need Then newCap = need
                ReDim grown(0 To newCap - 1)
                CopyMemory VarPtr(grown(0)), VarPtr(mIn(0)), mInLen
                mIn = grown
            End If
            CopyMemory VarPtr(mIn(mInLen)), VarPtr(chunk(0)), n
            mInLen = need
        End If
    Loop
    CopyMemory VarPtr(dst(off)), VarPtr(mIn(mInOff)), want
    mInOff = mInOff + want
    If mInOff = mInLen Then
        mInOff = 0
        mInLen = 0
    ElseIf mInOff >= 8192 Or mInOff * 2 >= mInLen Then
        keep = mInLen - mInOff
        CopyMemory VarPtr(mIn(0)), VarPtr(mIn(mInOff)), keep
        mInLen = keep
        mInOff = 0
    End If
    ReadExactInto = True
End Function

'================================================
' MinLong
'================================================
Private Function MinLong(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLong = a Else MinLong = b
End Function

' The byte image is injected by the build helper from the captured PDU.

'================================================
' RefConnectInitial
'================================================
Public Function RefConnectInitial() As String
    RefConnectInitial = gRefConnectInitial
End Function
