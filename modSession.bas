Attribute VB_Name = "modSession"
Option Explicit

' Client capability sets captured from a real mstsc Confirm Active.  The
' unhandled sets are filtered out in ClientCapabilitySet: Surface Commands
' (28), Bitmap Codecs (29), Frame Ack (30) and the legacy cache/font/sound
' sets.  Split into literals because VB6 limits a string literal to 1023 chars.
Private Const ClientCaps1 As String = "01001800010003000002000000001D04000000000000000002001C002000010001000100A0068504000001000100001A0100000003005800000000000000000000000000000000000000000001001400000001000000AA000101010101000001010100010000000101010101010101000101010000000000A1060600000000000084030000000000E4040000130028000200000378000000780000005101000000000000000000000000000000000000000000000A0008000600000007000C000000000000000000"
Private Const ClientCaps2 As String = "05000C00000000000200020008000A0001001400150009000800000000000D005800910020000C04000004000000000000000C000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000C000800010000000E0008000100000010003400FE000400FE000400FE000800FE000800FE001000FE002000FE004000FE008000FE0000014000000800010001030000000F0008000100000011000C000100"
Private Const ClientCaps3 As String = "00000028640014000C00010000000000000015000C0002000000000A00011A0008002B4809001C000C0052000000000000001B000600030018000B0002000000030C00"
' Slow-path input event types and keyboard flags (MS-RDPBCGR 2.2.8.1.1.3).
Private Const INPUT_EVENT_SCANCODE As Long = &H4&
Private Const INPUT_EVENT_UNICODE As Long = &H5&
Private Const KBDFLAGS_EXTENDED As Long = &H100&
Private Const KBDFLAGS_RELEASE As Long = &H8000&
' Security header flags used by the network characteristics PDUs.
Private Const SEC_ENCRYPT As Long = &H8&
Private Const SEC_AUTODETECT_REQ As Long = &H1000&
Private Const SEC_AUTODETECT_RSP As Long = &H2000&
Private gShareId           As Long
Private gSrcId             As Long
Private gCaps()            As Byte
Private gCapsCount         As Long
' Live session state, shared by the /session probe and the GUI timer.
Private mSock              As Long
Private mTls               As Boolean
Private mOpened            As Boolean
Private mSentRefresh2      As Boolean
Private mAutoResizeDone    As Boolean
' First bytes of the last PDU, kept raw and hex-encoded only when an error is
' logged (the encode used to run for every PDU).
Private mLastPdu()         As Byte
Private mLastPduLen        As Long
Private mLastError         As String
' Server auto-reconnect cookie (ARC_SC_PRIVATE_PACKET, 28 bytes) and the
' target that actually connected (may be the alternate host).  Survive a
' SessionClose so the GUI can reconnect to the same session.
Private mReconnectCookie() As Byte
Private mConnectedTarget   As String
Private mFatalError        As Boolean
' True between a reconnect's Client Info and the server's Demand Active:
' an Error Info 0x5 in that window means the old connection is still being
' released, not that someone else owns the session.
Private mReconnectVerify   As Boolean
' Connect-time / continuous bandwidth measurement state.
Private mBwTimerActive     As Boolean
Private mBwStartTick       As Long
Private mBwBytes           As Long
' S4 probe: MCS at standard RDP security, Client Security Exchange, Client
' Info, then read what the server sends next (license, Demand Active).
' Opens the transport and walks the connection sequence through Client Info.
' The caller then pumps PDUs with SessionPump and finally calls SessionClose.

'================================================
' SessionOpen
'================================================
Public Function SessionOpen(ByVal target As String, ByVal user As String, ByVal domain As String, ByVal password As String, ByRef report As String, Optional ByVal reconnecting As Boolean = False) As Boolean
    Dim host                  As String
    Dim port                  As Long
    Dim colon                 As Long
    Dim errText               As String
    Dim cr()                  As Byte
    Dim rx()                  As Byte
    Dim n                     As Long
    Dim selected              As Long
    Dim detail                As String
    Dim payload()             As Byte
    Dim plain()               As Byte
    Dim tlsActive             As Boolean
    Dim okSend                As Boolean
    Dim hdr4()                As Byte
    Dim reqProto              As Long
    Dim certErr               As String
    Dim ar()                  As Byte
    Dim none()                As Byte
    Dim certOk                As Boolean
    Dim oldAllowPrompt        As Boolean
    mLastPduLen = 0
    mLastError = ""
    mFatalError = False
    mConnectedTarget = ""
    mOpened = False
    mReconnectVerify = False
    mSentRefresh2 = False
    mBwTimerActive = False
    mBwStartTick = 0
    mBwBytes = 0
    ' A fresh (non-reconnect) connection starts without a cookie; an automatic
    ' reconnect keeps the stored cookie and sends its derived verifier.
    If Not reconnecting Then mReconnectCookie = none
    gConnectWaiting = reconnecting
    colon = InStrRev(target, ":")
    If colon > 0 Then
        host = Left$(target, colon - 1)
        port = Val(Mid$(target, colon + 1))
    Else
        host = target
        port = 3389
    End If
    If port <= 0 Or port > 65535 Then port = 3389
    If Len(domain) = 0 Then domain = "."
    report = report & "session " & host & ":" & port & " user=" & user & vbCrLf
    If gConnectCancel Then
        mLastError = "connect cancelled"
        report = report & "connect cancelled" & vbCrLf
        gConnectWaiting = False
        Exit Function
    End If
    FrameInit
    DvcReset
    DispReset
    mAutoResizeDone = False
    If gConnectTimeout <= 0 Or gConnectTimeout > 600 Then gConnectTimeout = 10
    mSock = TcpConnectTimeout(host, port, gConnectTimeout * 1000, errText, reconnecting)
    If mSock = 0 Then
        If errText = "connect cancelled" Then
            mLastError = "connect cancelled"
        Else
            mLastError = "connect failed: " & errText
        End If
        report = report & "connect failed: " & errText & vbCrLf
        SessionClose
        Exit Function
    End If
    If gConnectCancel Then
        mLastError = "connect cancelled"
        report = report & "connect cancelled" & vbCrLf
        SessionClose
        Exit Function
    End If
    If gEnableNla Then reqProto = NEG_SSL Or NEG_HYBRID Else reqProto = NEG_SSL
    If Len(user) > 0 Then
        cr = BuildX224CrCookie(reqProto, user)
    Else
        cr = BuildX224Cr(reqProto)
    End If
    If Not TcpSendAll(mSock, cr, errText) Then
        mLastError = "x224 send failed: " & errText
        report = report & "x224 send failed: " & errText & vbCrLf
        SessionClose
        Exit Function
    End If
    n = TcpRecv(mSock, 5000, rx, errText)
    If n <= 0 Then
        mLastError = "no x224 response: " & errText
        report = report & "no x224 response: " & errText & vbCrLf
        SessionClose
        Exit Function
    End If
    If Not ParseX224Cc(rx, selected, detail) Then
        mLastError = "x224: " & detail
        report = report & "x224: " & detail & vbCrLf
        SessionClose
        Exit Function
    End If
    report = report & "x224: " & detail & vbCrLf
    McsSetSelectedProtocol selected
    McsSetExtendedData X224ExtendedDataSupported()
    tlsActive = False
    If (selected And (NEG_SSL Or NEG_HYBRID)) <> 0 Then
        tlsActive = TlsConnect(mSock, host, report)
        report = report & "TLS=" & CStr(tlsActive) & vbCrLf
        If Not tlsActive Then
            mLastError = "TLS handshake failed"
            TlsClose
            SessionClose
            Exit Function
        End If
        McsUseTls True
    End If
    mTls = tlsActive
    ' Verify the peer certificate before sending credentials or session data.
    ' Skipped only when the user turned verification off in Advanced.
    If tlsActive Then
        ' Automatic reconnect retries must never pop a certificate prompt from
        ' the background; an untrusted/unpinned certificate fails the attempt.
        oldAllowPrompt = gAllowCertPrompt
        If reconnecting Then gAllowCertPrompt = False
        certOk = CertValidateServer(host, port, report, certErr)
        gAllowCertPrompt = oldAllowPrompt
        If Not certOk Then
            mLastError = "server certificate: " & certErr
            report = report & "certificate rejected: " & certErr & vbCrLf
            SessionClose
            Exit Function
        End If
    End If
    If Not tlsActive Then
        ' standard RDP security: nothing to negotiate
    ElseIf Len(user) > 0 Then
        gUser = user
        gDomain = domain
        gPassword = password
        If gEnableNla And ((selected And NEG_HYBRID) <> 0) Then
            report = report & "NLA start" & vbCrLf
            If NlaConnect(mSock, host, report) Then
                report = report & "NLA=True" & vbCrLf
            Else
                report = report & "NLA=False (continuing)" & vbCrLf
            End If
            If DbgEnv("RDP_NLA_ONLY") = "1" Then
                Dim probeRx() As Byte
                Dim probeErr  As String
                Dim probeN    As Long
                Dim probeWait As Long
                probeWait = CLng(Val(DbgEnv("RDP_NLA_WAIT")))
                If probeWait <= 0 Then probeWait = 2500
                probeN = TlsRecv(mSock, probeWait, probeRx, probeErr)
                report = report & "post-NLA read: " & probeN & " (" & probeErr & ")" & vbCrLf
                mLastError = "probe exited after NLA"
                SessionClose
                Exit Function
            End If
        Else
            report = report & "NLA skipped (disabled or not negotiated)" & vbCrLf
        End If
    End If
    If Not McsConnect(mSock, report) Then
        mLastError = "MCS failed"
        report = report & "MCS failed" & vbCrLf
        SessionClose
        Exit Function
    End If
    If Not tlsActive Then
        If Not RdpSecPrepare(McsConnectResponse(), report) Then
            mLastError = "RDP security negotiation failed"
            SessionClose
            Exit Function
        End If
    End If
    ' Client Security Exchange (standard RDP security only)
    If Not tlsActive Then
        payload = RdpSecExchangePayload()
        If ArrayLen(payload) = 0 Then
            mLastError = "security exchange payload build failed"
            report = report & "exchange payload build failed" & vbCrLf
            SessionClose
            Exit Function
        End If
        If Not TcpSendAll(mSock, McsSendData(payload), errText) Then
            mLastError = "security exchange send failed: " & errText
            report = report & "exchange send failed: " & errText & vbCrLf
            SessionClose
            Exit Function
        End If
        report = report & "RDP: security exchange sent (" & ArrayLen(payload) & " bytes)" & vbCrLf
        If gVerbose Then report = report & "rand: " & HexEncode(RdpSecClientRandom()) & vbCrLf
        If gVerbose Then report = report & "enc: " & HexEncode(DerBytes(payload, 8, 256)) & vbCrLf
    End If
    ' Client Info: the constructed packet includes the Extended Client
    ' Info block that RDP 5+ servers require.
    If domain = "." Then domain = ""
    If reconnecting And ArrayLen(mReconnectCookie) = 28 Then
        ar = RdpSecMakeArCookie(mReconnectCookie)
        If ArrayLen(ar) = 28 Then
            RdpSecSetArCookie ar
#If DEBUG_BUILD Then
            report = report & "RDP: auto-reconnect cookie sent (logonId=" & _
                     U32LE(ar, 8) & ")" & vbCrLf
#End If
        Else
            RdpSecClearArCookie
#If DEBUG_BUILD Then
            report = report & "RDP: auto-reconnect cookie invalid; not sent" & vbCrLf
#End If
        End If
    Else
        RdpSecClearArCookie
    End If
    plain = RdpSecInfoPayload(domain, user, password, gAltShell, gShellDir)
    RdpSecClearArCookie
    If tlsActive Then
        hdr4 = NewBytes(4)
        PutU32LE hdr4, 0, SEC_INFO_PKT
        payload = Concat(hdr4, plain)
    Else
        payload = RdpSecSeal(plain, SEC_INFO_PKT)
    End If
    If tlsActive Then
        okSend = TlsSend(mSock, McsSendData(payload), errText)
    Else
        okSend = TcpSendAll(mSock, McsSendData(payload), errText)
    End If
    If Not okSend Then
        mLastError = "client info send failed: " & errText
        report = report & "client info send failed: " & errText & vbCrLf
        SessionClose
        Exit Function
    End If
    report = report & "RDP: client info sent (" & ArrayLen(plain) & " bytes plaintext)" & vbCrLf
#If DEBUG_BUILD Then
    ClipDiag "info perf=0x" & Hex$(ExperienceFlags())
#End If
    If gVerbose Then report = report & "info: " & HexEncode(plain) & vbCrLf
    If gVerbose Then report = report & "sealed: " & HexEncode(payload) & vbCrLf
    mOpened = True
    mReconnectVerify = reconnecting
    mConnectedTarget = host & ":" & CStr(port)
    gConnectWaiting = False
    SessionOpen = True
End Function

' Reads and processes one PDU.  Returns 1 for a PDU, 0 for a timeout/read
' failure, and -1 when the session is not open.

'================================================
' SessionPump
'================================================
Public Function SessionPump(ByVal timeoutMs As Long, ByRef report As String) As Long
    Dim pdu()         As Byte
    Dim errText       As String
    Dim payload()     As Byte
    Dim plain()       As Byte
    Dim stage         As String
    Dim pl            As Long
    Dim rf()          As Byte
    Dim caPdu()       As Byte
    Dim refreshBody() As Byte
    Dim headLen       As Long
    If Not mOpened Then
        SessionPump = -1
        Exit Function
    End If
    If Not McsReadPdu(pdu, timeoutMs, errText) Then
        mLastError = errText
        report = report & "read failed: " & errText & vbCrLf
        ' Flush anything the GUI queued between PDUs (resize requests) so the
        ' trace is complete even when the desktop is idle.
        report = report & DvcTakeLog()
        ' A zero-timeout poll with no data reports "timeout" and is normal;
        ' any other read error is a lost transport (peer closed, reset, TLS
        ' alert, corrupt stream) and ends the pump so auto-reconnect can act.
        If InStr(1, errText, "timeout", vbTextCompare) = 0 Then
            SessionPump = -1
        End If
        Exit Function
    End If
    ' Keep only the first bytes; encoding them to hex is deferred to
    ' SessionLastPduHead(), which is called when something goes wrong.
    mLastPduLen = ArrayLen(pdu)
    If mLastPduLen > 48 Then mLastPduLen = 48
    If mLastPduLen > 0 Then
        If ArrayLen(mLastPdu) < 48 Then mLastPdu = NewBytes(48)
        CopyMemory VarPtr(mLastPdu(0)), VarPtr(pdu(0)), mLastPduLen
    End If
    If gVerbose Then
        If ArrayLen(pdu) = 0 Then
            report = report & "rx pdu empty" & vbCrLf
        Else
            If pdu(0) <> &H3 Then
                report = report & "rx fastpath (" & ArrayLen(pdu) & " bytes) " & _
                         HexEncode(pdu) & vbCrLf
            ElseIf ArrayLen(pdu) > 7 Then
                report = report & "rx pdu (" & ArrayLen(pdu) & " bytes) " & _
                         HexEncode(DerBytes(pdu, 7, ArrayLen(pdu) - 7)) & vbCrLf
            Else
                report = report & "rx pdu (" & ArrayLen(pdu) & " bytes) " & _
                         HexEncode(pdu) & vbCrLf
            End If
        End If
    End If
    If ArrayLen(pdu) > 0 Then
        If pdu(0) = &H3 Then
            ' Server auto-detect PDUs live only on the explicitly negotiated
            ' MCS message channel.  Applying this test to every slow-path PDU
            ' misreads virtual-channel payloads as security flags.
            If McsHasMsgChannel() Then
                If McsLastChannel() = McsMsgChannel() Then
                    If NetCharActive() Then TryAutoDetectPdu pdu, report
                    SessionPump = 1
                    Exit Function
                End If
            End If
            If mBwTimerActive Then mBwBytes = mBwBytes + ArrayLen(pdu)
            If ClipDebugOn() Then
                headLen = ArrayLen(pdu)
                If headLen > 64 Then headLen = 64
                ClipboardTrace "slow chan=" & McsLastChannel() & " len=" & ArrayLen(pdu) & _
                               " " & HexEncode(DerBytes(pdu, 0, headLen))
            End If
            If McsDrdynvcChannel() <> 0 Then
                If McsLastChannel() = McsDrdynvcChannel() Then
                    DvcHandlePdu pdu
                    report = report & DvcTakeLog()
                    AutoResizeTick report
#If DEBUG_BUILD Then
                    If ProbeLiveOn() Then WriteProbeLog report
#End If
                    SessionPump = 1
                    Exit Function
                End If
            End If
            If McsLastChannel() = McsCliprdrChannel() Then
                If gEnableClipboard Then ClipboardHandlePdu pdu
                SessionPump = 1
                Exit Function
            End If
            If McsLastChannel() = McsRdpdrChannel() Then
                RdpdrHandlePdu pdu
                SessionPump = 1
                Exit Function
            End If
            If McsLastChannel() = McsSndChannel() Then
                If gAudioOut Then SndHandlePdu pdu
                SessionPump = 1
                Exit Function
            End If
        End If
    End If
    If ArrayLen(pdu) > 32 Then
        If pdu(0) = &H3 Then
            pl = 14
            If (pdu(13) And &H80) <> 0 Then pl = 15
            If pdu(pl + 2) = &H17 And pdu(pl + 3) = 0 Then
                If Not DecompressSharePdu(pdu, pl, report) Then
                    report = report & "slow-path decompression failed" & vbCrLf
                    SessionPump = 1
                    Exit Function
                End If
                report = report & "rx slow-path pduType2=0x" & Hex$(pdu(pl + 14)) & vbCrLf
                If pdu(pl + 14) = &H26 Then
                    ' Save Session Info: logon has completed (and may carry an
                    ' auto-reconnect cookie).  Ask for the whole desktop once so
                    ' an idle session paints.
                    HandleSaveSessionInfo pdu, pl, report
                    SendInputEvent mSock, mTls, &H8001&, &H800&, 100, 100, report
                    rf = RefreshRectBody()
                    SendSlowPdu mSock, mTls, "refresh rect after logon", &H21, 4 + ArrayLen(rf), rf, report
                End If
                If pdu(pl + 14) = &H8 Then
                    HandleSlowPointer pdu, pl, report
                End If
                If pdu(pl + 14) = &H2F Then
                    HandleErrorInfo pdu, pl, report
                End If
                If pdu(pl + 14) = &H16 Then
                    ' Deactivate All: the server reissues Demand Active next,
                    ' possibly at a new desktop size.
                    report = report & "deactivate all" & vbCrLf
                    mSentRefresh2 = False
                    If DispApplyPending() Then
                        report = report & "  frame now " & FrameWidth() & "x" & _
                                 FrameHeight() & vbCrLf
                    End If
                    report = report & DvcTakeLog()
                End If
            End If
            If pdu(pl + 2) = &H11 And pdu(pl + 3) = 0 Then
                If gVerbose Then report = report & "dapdu: " & HexEncode(pdu) & vbCrLf
                ParseDemandActive pdu, pl, report
                mReconnectVerify = False
                FrameResumeBitmaps
                caPdu = McsSendData(BuildConfirmActive(McsUserChannel()))
                report = report & "confirm active: " & ArrayLen(caPdu) & " bytes" & vbCrLf
                If mTls Then
                    TlsSend mSock, caPdu, errText
                Else
                    TcpSendAll mSock, caPdu, errText
                End If
                SendClientFinalization mSock, mTls, report
                If gEnableClipboard Then ClipboardStart
#If DEBUG_BUILD Then
                If ProbeLiveOn() Then WriteProbeLog report
#End If
            End If
        End If
    End If
    ' Fast-path updates are handled by a separate entry point so the
    ' slow-path If/Else chain above stays unchanged.
    If ArrayLen(pdu) > 0 Then
        If pdu(0) <> &H3 Then
            If mBwTimerActive Then mBwBytes = mBwBytes + ArrayLen(pdu)
            HandleFastpathPdu pdu, report
#If DEBUG_BUILD Then
            If ProbeLiveOn() Then WriteProbeLog report
#End If
            If Not mSentRefresh2 And FramePixelCount() > 0 Then
                ' Ask once for the whole desktop after the first painted update,
                ' so the missing tiles are requested explicitly.
                refreshBody = RefreshRectBody()
                SendSlowPdu mSock, mTls, "refresh rect after first bitmap", &H21, 4 + ArrayLen(refreshBody), refreshBody, report
                mSentRefresh2 = True
            End If
        End If
    End If
    If ArrayLen(pdu) > 32 Then
        If pdu(0) = &H3 Then
            If pdu(7) = &H64 Then
                payload = DerBytes(pdu, 15, ArrayLen(pdu) - 15)
                plain = RdpSecOpen(payload, report)
                If ArrayLen(plain) > 0 Then
                    stage = HexEncode(DerBytes(plain, 0, MinLong(8, ArrayLen(plain))))
                    report = report & "  plaintext " & ArrayLen(plain) & " bytes: " & stage & vbCrLf
                    If InStr(1, stage, "02", vbTextCompare) = 1 Then
                        report = report & "  (looks like share control / demand active)" & vbCrLf
                    End If
                End If
            End If
        End If
    End If
    AutoResizeTick report
    SessionPump = 1
End Function

' Test hook: RDP_RESIZE_TO=WxH asks for that desktop size once the display
' control channel is ready.  Keeps /session and /gui runs scriptable.

'================================================
' AutoResizeTick
'================================================
Private Sub AutoResizeTick(ByRef report As String)
    Dim spec As String
    Dim p    As Long
    Dim w    As Long
    Dim h    As Long
    If mAutoResizeDone Then Exit Sub
    spec = DbgEnv("RDP_RESIZE_TO")
    If Len(spec) = 0 Then Exit Sub
    If Not DispReady() Then Exit Sub
    p = InStr(1, spec, "x", vbTextCompare)
    If p <= 1 Then Exit Sub
    w = CLng(Val(Left$(spec, p - 1)))
    h = CLng(Val(Mid$(spec, p + 1)))
    If w <= 0 Or h <= 0 Then Exit Sub
    mAutoResizeDone = True
    If DispRequestResize(w, h) Then
        report = report & "resize: request sent" & vbCrLf
    Else
        report = report & "resize: request failed" & vbCrLf
    End If
    report = report & DvcTakeLog()
End Sub

' Asks the server to repaint the desktop.  Used once after logon and as a
' liveness probe: a healthy server always answers, a silently detached client
' gets nothing.

'================================================
' SessionRequestRefresh
'================================================
Public Function SessionRequestRefresh() As Boolean
    Dim rf()   As Byte
    Dim report As String
    If Not mOpened Then Exit Function
    rf = RefreshRectBody()
    If Not SendSlowPdu(mSock, mTls, "refresh rect", &H21, 4 + ArrayLen(rf), rf, report) Then
        mLastError = "refresh probe send failed"
        Exit Function
    End If
    SessionRequestRefresh = True
End Function

'================================================
' SessionLastPduHead
'================================================
Public Function SessionLastPduHead() As String
    If mLastPduLen > 0 Then
        SessionLastPduHead = HexEncode(DerBytes(mLastPdu, 0, mLastPduLen))
    End If
End Function

' Hot-path copies of the debug switches used per PDU / per channel write.
' Environment lookups there showed up during bulk clipboard transfers; read
' once, on first use, so behaviour is unchanged.

'================================================
' ClipDebugOn
'================================================
Private Function ClipDebugOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_CLIP_DEBUG") = "1")
        done = True
    End If
    ClipDebugOn = v
End Function

'================================================
' ProbeLiveOn
'================================================
Private Function ProbeLiveOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_PROBE_LIVE") = "1")
        done = True
    End If
    ProbeLiveOn = v
End Function

' Reason for the most recent failed read ("peer closed", "winsock error ...").

'================================================
' SessionLastError
'================================================
Public Function SessionLastError() As String
    If Len(mLastError) > 0 Then
        SessionLastError = mLastError
    Else
        SessionLastError = "connection closed"
    End If
End Function

' Records a client-side liveness failure (e.g. an unanswered refresh probe)
' so the GUI's reconnect overlay can show why the session was abandoned.

'================================================
' SessionSetLastError
'================================================
Public Sub SessionSetLastError(ByVal text As String)
    mLastError = text
End Sub

' True once the RDP_RESIZE_TO request has been issued.

#If DEBUG_BUILD Then
'================================================
' SessionAutoResizeDone
'================================================
Public Function SessionAutoResizeDone() As Boolean
    SessionAutoResizeDone = mAutoResizeDone
End Function
#End If

'================================================
' SessionClose
'================================================
Public Sub SessionClose()
    If mSock <> 0 Then
        On Error Resume Next
        If mTls Then TlsClose
        TcpClose mSock
    End If
    mSock = 0
    mTls = False
    mOpened = False
    mReconnectVerify = False
    gConnectWaiting = False
    DvcReset
    DispReset
    SndStop
    RdpdrReset
End Sub

' True while the last logged-on session has a usable server reconnect cookie
' and no fatal server error/logoff invalidated it.

'================================================
' SessionCanAutoReconnect
'================================================
Public Function SessionCanAutoReconnect() As Boolean
    SessionCanAutoReconnect = (ArrayLen(mReconnectCookie) = 28) And Not mFatalError
End Function

' True while an automatic reconnect is waiting for its first Demand Active.

'================================================
' SessionReconnectVerifying
'================================================
Public Function SessionReconnectVerifying() As Boolean
    SessionReconnectVerifying = mReconnectVerify
End Function

#If DEBUG_BUILD Then
'================================================
' SessionHasReconnectCookie
'================================================
Public Function SessionHasReconnectCookie() As Boolean
    SessionHasReconnectCookie = (ArrayLen(mReconnectCookie) = 28)
End Function
#End If

'================================================
' SessionConnectedTarget
'================================================
Public Function SessionConnectedTarget() As String
    SessionConnectedTarget = mConnectedTarget
End Function

' Forgets the reconnect cookie (explicit Disconnect, failed reconnect cycle).

'================================================
' SessionClearReconnect
'================================================
Public Sub SessionClearReconnect()
    Dim none() As Byte
    mReconnectCookie = none
    mFatalError = False
    mReconnectVerify = False
End Sub

' Parses TS_SAVE_SESSION_INFO_PDU_DATA.  For INFOTYPE_LOGON_EXTENDED_INFO
' (3) with LOGON_EX_AUTORECONNECTCOOKIE (0x1) the first logon field is
' cbFieldData=28 followed by ARC_SC_PRIVATE_PACKET (28 bytes).

'================================================
' HandleSaveSessionInfo
'================================================
Private Sub HandleSaveSessionInfo(ByRef pdu() As Byte, ByVal pl As Long, ByRef report As String)
    Dim o        As Long
    Dim n        As Long
    Dim infoType As Long
    Dim fields   As Long
    Dim cb       As Long
    Dim idx      As Long
    Dim cookie() As Byte
    n = ArrayLen(pdu)
    o = pl + 18
    If o + 4 > n Then Exit Sub
    infoType = U32LE(pdu, o)
#If DEBUG_BUILD Then
    report = report & "save session info type=" & infoType & vbCrLf
#End If
    If infoType <> 3 Then Exit Sub
    ' TS_LOGON_INFO_EXTENDED: Length(2), FieldsPresent(4), then logon fields.
    If o + 4 + 6 > n Then Exit Sub
    fields = U32LE(pdu, o + 4 + 2)
    If (fields And 1) = 0 Then Exit Sub
    ' First present field is the auto-reconnect cookie: cbFieldData(4) + data.
    idx = o + 4 + 6
    If idx + 4 > n Then Exit Sub
    cb = U32LE(pdu, idx)
    If cb <> 28 Or idx + 4 + cb > n Then
#If DEBUG_BUILD Then
        report = report & "  auto-reconnect cookie: bad field length " & cb & vbCrLf
#End If
        Exit Sub
    End If
    cookie = DerBytes(pdu, idx + 4, 28)
    If U32LE(cookie, 0) <> 28 Or U32LE(cookie, 4) <> 1 Then
#If DEBUG_BUILD Then
        report = report & "  auto-reconnect cookie: unsupported packet version" & vbCrLf
#End If
        Exit Sub
    End If
    mReconnectCookie = cookie
    mReconnectVerify = False
#If DEBUG_BUILD Then
    report = report & "  auto-reconnect cookie stored (logonId=" & U32LE(cookie, 8) & ")" & vbCrLf
#End If
End Sub

#If DEBUG_BUILD Then
' Test hooks: feed synthetic slow-path PDU bodies and inspect the state
' they leave behind.  pl is the shareControlHeader offset as in SessionPump.

'================================================
' SessionTestSaveInfo
'================================================
Public Function SessionTestSaveInfo(ByRef pdu() As Byte, ByVal pl As Long) As Long
    Dim rep As String
    HandleSaveSessionInfo pdu, pl, rep
    SessionTestSaveInfo = ArrayLen(mReconnectCookie)
End Function

'================================================
' SessionTestCookieByte
'================================================
Public Function SessionTestCookieByte(ByVal index As Long) As Long
    If index < 0 Or index >= ArrayLen(mReconnectCookie) Then Exit Function
    SessionTestCookieByte = mReconnectCookie(index) And &HFF
End Function

' Bit 0: cookie still stored, bit 1: fatal error latched.

'================================================
' SessionTestErrorInfo
'================================================
Public Function SessionTestErrorInfo(ByRef pdu() As Byte, ByVal pl As Long) As Long
    Dim rep As String
    HandleErrorInfo pdu, pl, rep
    If ArrayLen(mReconnectCookie) = 28 Then SessionTestErrorInfo = 1
    If mFatalError Then SessionTestErrorInfo = SessionTestErrorInfo Or 2
End Function

'================================================
' SessionTestSetReconnectVerify
'================================================
Public Sub SessionTestSetReconnectVerify(ByVal value As Boolean)
    mReconnectVerify = value
End Sub

#End If

' Lets the GUI write the detailed connection log without reaching into the
' probe's private writer.

#If DEBUG_BUILD Then
'================================================
' SessionLogReport
'================================================
Public Sub SessionLogReport(ByVal text As String)
    WriteProbeLog text
End Sub
#End If

' Sends one slow-path input event on the live session.  Used by the GUI's
' mouse/keyboard handlers; the probe uses the same helper internally.

'================================================
' SessionSendInput
'================================================
Public Function SessionSendInput(ByVal messageType As Long, ByVal flags As Long, ByVal param1 As Long, ByVal param2 As Long) As Boolean
    Dim report As String
    If Not mOpened Then Exit Function
    SessionSendInput = SendInputEvent(mSock, mTls, messageType, flags, param1, param2, report)
End Function

' Sends one or more already-framed PDUs (TPKT + X.224 + MCS) in a single socket
' write.  Used by the clipboard to batch channel chunks.

'================================================
' SessionSendRaw
'================================================
Public Function SessionSendRaw(ByRef data() As Byte) As Boolean
    Dim errText As String
    If Not mOpened Then Exit Function
    If ArrayLen(data) = 0 Then
        SessionSendRaw = True
        Exit Function
    End If
    If mTls Then
        SessionSendRaw = TlsSend(mSock, data, errText)
    Else
        SessionSendRaw = TcpSendAll(mSock, data, errText)
    End If
End Function

'================================================
' SessionIsOpen
'================================================
Public Function SessionIsOpen() As Boolean
    SessionIsOpen = mOpened
End Function

' Ctrl+Alt+Del as the server expects it, using slow-path scancodes with the
' MS-RDPBCGR keyboard flags (release 0x8000, extended 0x0100).

'================================================
' SessionSendSas
'================================================
Public Function SessionSendSas() As Boolean
    Dim report As String
    If Not mOpened Then Exit Function
    If Not SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, 0&, &H1D&, 0, report) Then Exit Function
    If Not SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, 0&, &H38&, 0, report) Then Exit Function
    If Not SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, KBDFLAGS_EXTENDED, &H53&, 0, report) Then Exit Function
    If Not SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, KBDFLAGS_RELEASE Or KBDFLAGS_EXTENDED, &H53&, 0, report) Then Exit Function
    If Not SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, KBDFLAGS_RELEASE, &H38&, 0, report) Then Exit Function
    SessionSendSas = SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, KBDFLAGS_RELEASE, &H1D&, 0, report)
End Function

' One scancode press (or release) with the correct slow-path flags.

'================================================
' SessionSendScancode
'================================================
Public Function SessionSendScancode(ByVal scanCode As Long, ByVal isUp As Boolean, ByVal extended As Boolean) As Boolean
    Dim flags  As Long
    Dim report As String
    If Not mOpened Then Exit Function
    If isUp Then flags = flags Or KBDFLAGS_RELEASE
    If extended Then flags = flags Or KBDFLAGS_EXTENDED
    SessionSendScancode = SendInputEvent(mSock, mTls, INPUT_EVENT_SCANCODE, flags, scanCode, 0, report)
End Function

' One Unicode code unit, press and release.  The client advertises
' INPUT_FLAG_UNICODE, so this types characters independently of the server's
' keyboard layout.

'================================================
' SessionSendUnicode
'================================================
Public Function SessionSendUnicode(ByVal codeUnit As Long, ByVal isUp As Boolean) As Boolean
    Dim flags  As Long
    Dim report As String
    If Not mOpened Then Exit Function
    If isUp Then flags = KBDFLAGS_RELEASE
    SessionSendUnicode = SendInputEvent(mSock, mTls, INPUT_EVENT_UNICODE, flags, codeUnit, 0, report)
End Function

' Types a string as Unicode input events.  Returns False on the first failed
' send so callers can stop a logon sequence.

'================================================
' SessionSendText
'================================================
Public Function SessionSendText(ByVal text As String) As Boolean
    Dim i  As Long
    Dim ch As Long
    If Not mOpened Then Exit Function
    For i = 1 To Len(text)
        ch = AscW(Mid$(text, i, 1)) And &HFFFF&
        If Not SessionSendUnicode(ch, False) Then Exit Function
        If Not SessionSendUnicode(ch, True) Then Exit Function
    Next i
    SessionSendText = True
End Function

' Sends a complete payload on a virtual channel (MCS SendData target channel).

'================================================
' SessionSendChannel
'================================================
Public Function SessionSendChannel(ByVal channelId As Long, ByRef payload() As Byte) As Boolean
    Dim frame() As Byte
    Dim errText As String
    Dim headLen As Long
    If Not mOpened Then Exit Function
    frame = McsSendDataTo(channelId, payload)
    If ClipDebugOn() And channelId = McsCliprdrChannel() Then
        headLen = ArrayLen(frame)
        If headLen > 24 Then headLen = 24
        ClipboardTrace "tx mcs len=" & ArrayLen(frame) & " " & _
                       HexEncode(DerBytes(frame, 0, headLen))
    End If
    If mTls Then
        SessionSendChannel = TlsSend(mSock, frame, errText)
    Else
        SessionSendChannel = TcpSendAll(mSock, frame, errText)
    End If
End Function

' Refresh Rect PDU body covering the whole current desktop.  FrameWidth and
' FrameHeight are authoritative: after a server-side resize the session keeps
' gClientWidth at the geometry it was opened with, and a refresh limited to that
' area leaves the newly added region unpainted (the mid-session resize bug).

'================================================
' RefreshRectBody
'================================================
Public Function RefreshRectBody() As Byte()
    Dim rf() As Byte
    Dim w    As Long
    Dim h    As Long
    w = FrameWidth()
    If w <= 0 Then w = ClientWidth()
    h = FrameHeight()
    If h <= 0 Then h = ClientHeight()
    rf = NewBytes(12)
    rf(0) = 1                                  ' numberOfAreas
    PutU16LE rf, 4, 0
    PutU16LE rf, 6, 0
    PutU16LE rf, 8, w - 1
    PutU16LE rf, 10, h - 1
    RefreshRectBody = rf
End Function

' Probe wrapper: open, pump until silence or the overall cap, then log.

#If DEBUG_BUILD Then
'================================================
' RunSessionProbe
'================================================
Public Sub RunSessionProbe(ByVal target As String, ByVal user As String, ByVal domain As String, ByVal password As String)
    Dim report      As String
    Dim i           As Long
    Dim readTimeout As Long
    Dim readCount   As Long
    Dim maxSeconds  As Long
    Dim started     As Double
    readTimeout = CLng(Val(DbgEnv("RDP_READ_TIMEOUT")))
    If readTimeout <= 0 Then readTimeout = 3000
    readCount = CLng(Val(DbgEnv("RDP_READS")))
    If readCount <= 0 Then readCount = 300
    maxSeconds = CLng(Val(DbgEnv("RDP_MAX_SECONDS")))
    If maxSeconds <= 0 Then maxSeconds = 45
    If Not SessionOpen(target, user, domain, password, report) Then
#If DEBUG_BUILD Then
        WriteProbeLog report
#End If
        Exit Sub
    End If
    started = Timer
    For i = 1 To readCount
        If Timer - started > maxSeconds Then
            report = report & "read: max seconds reached (" & maxSeconds & ")" & vbCrLf
            Exit For
        End If
        If SessionPump(readTimeout, report) <= 0 Then
            ' With a resize request pending, an idle socket is not a reason to
            ' stop: the display control channel may still be opening.
            If Len(DbgEnv("RDP_RESIZE_TO")) = 0 Then Exit For
            If SessionAutoResizeDone() Then Exit For
        End If
#If DEBUG_BUILD Then
        If ProbeLiveOn() Then WriteProbeLog report
#End If
    Next i
    If FrameReady() Then
        report = report & "frame: " & FrameWidth() & "x" & FrameHeight() & _
                 " rects=" & FrameRectCount() & " pixels=" & FramePixelCount() & _
                 " tiles=" & FrameTilesSeen() & "/" & FrameTilesTotal() & _
                 " complete=" & CStr(FrameComplete()) & vbCrLf
        If DbgEnv("RDP_SAVE_FRAME") = "1" Then
            If SaveFrameBmp(ExeDirW() & "\frame.bmp") Then
                report = report & "frame saved: " & ExeDirW() & "\frame.bmp" & vbCrLf
            End If
        End If
    End If
    SessionClose
#If DEBUG_BUILD Then
    WriteProbeLog report
#End If
End Sub
#End If

'================================================
' HandleSlowPointer
'================================================
Private Sub HandleSlowPointer(ByRef pdu() As Byte, ByVal pl As Long, ByRef report As String)
    Dim o       As Long
    Dim n       As Long
    Dim msgType As Long
    Dim sysType As Long
    Dim data()  As Byte
    n = ArrayLen(pdu)
    o = pl + 18
    If o + 4 > n Then Exit Sub
    msgType = U16LE(pdu, o)
    o = o + 4
    Select Case msgType
        Case 1                                  ' PTR_MSG_TYPE_POSITION
            If o + 4 <= n Then
                data = DerBytes(pdu, o, 4)
                PointerHandleUpdate 8, data, 4, report
            End If
        Case 2                                  ' PTR_MSG_TYPE_SYSTEM
            If o + 4 <= n Then
                sysType = U32LE(pdu, o)
                If sysType = 1 Then
                    PointerHandleUpdate 6, NewBytes(0), 0, report
                Else
                    PointerHandleUpdate 5, NewBytes(0), 0, report
                End If
            End If
        Case 3                                  ' PTR_MSG_TYPE_COLOR
            If o + 14 <= n Then
                data = DerBytes(pdu, o, n - o)
                PointerHandleUpdate 9, data, n - o, report
            End If
        Case 4                                  ' PTR_MSG_TYPE_CACHED
            If o + 2 <= n Then
                data = DerBytes(pdu, o, 2)
                PointerHandleUpdate &HA, data, 2, report
            End If
        Case 5                                  ' PTR_MSG_TYPE_POINTER
            If o + 2 <= n Then
                data = DerBytes(pdu, o, n - o)
                PointerHandleUpdate &HB, data, n - o, report
            End If
        Case 6                                  ' PTR_MSG_TYPE_POINTER_LARGE
            If o + 20 <= n Then
                data = DerBytes(pdu, o, n - o)
                PointerHandleUpdate &HC, data, n - o, report
            End If
    End Select
End Sub

' Minimal Demand Active parse: share ids and capability set list, so the
' Confirm Active can echo exactly the sets the server offered.

'================================================
' ParseDemandActive
'================================================
Private Sub ParseDemandActive(ByRef pdu() As Byte, ByVal start As Long, ByRef report As String)
    Dim o          As Long
    Dim shareId    As Long
    Dim srcId      As Long
    Dim lenSD      As Long
    Dim lenCaps    As Long
    Dim nCaps      As Long
    Dim t          As Long
    Dim l          As Long
    ' Share Control Header: totalLength(2) pduType(2) sourceDescriptorId(2);
    ' then shareId (UINT32), lengthSourceDescriptor(2),
    ' lengthCombinedCapabilities(2), sourceDescriptor, numberCapabilities(2),
    ' pad2Octets(2), capabilitySets, sessionId(4).
    o = start
    report = report & "demand active: total=" & U16LE(pdu, o) & " pduType=0x" & Hex$(U16LE(pdu, o + 2)) & vbCrLf
    srcId = U16LE(pdu, o + 4)
    shareId = U32LE(pdu, o + 6)
    lenSD = U16LE(pdu, o + 10)
    lenCaps = U16LE(pdu, o + 12)
    report = report & "  sourceDescriptorId=" & srcId & " shareId=0x" & Hex$(shareId) & _
             " lenSD=" & lenSD & " lenCaps=" & lenCaps & vbCrLf
    o = o + 14 + lenSD
    nCaps = U16LE(pdu, o)
    o = o + 4
    report = report & "  capabilities=" & nCaps & vbCrLf
    ' Keep the server's capability sets; the Confirm Active echoes them, which a
    ' minimal client may do (shareId already matches the server's).
    gShareId = shareId
    gSrcId = srcId
    For t = 1 To nCaps
        If o + 4 > ArrayLen(pdu) Then Exit For
        report = report & "    cap type=" & U16LE(pdu, o) & " len=" & U16LE(pdu, o + 2) & vbCrLf
        If U16LE(pdu, o) = 2 And U16LE(pdu, o + 2) >= 6 Then
            report = report & "      server bitmap preferredBpp=" & U16LE(pdu, o + 4) & vbCrLf
        End If
        If U16LE(pdu, o) = 2 And U16LE(pdu, o + 2) >= 16 Then
            ' The bitmap capability set carries the session's desktop size.  A
            ' reactivation after a display-control request reports the new one:
            ' preferredBpp, receive1/4/8BitPerPixel, then desktopWidth/Height.
            Dim sw As Long
            Dim sh As Long
            sw = U16LE(pdu, o + 12)
            sh = U16LE(pdu, o + 14)
            report = report & "      server desktop " & sw & "x" & sh & vbCrLf
            If sw >= 200 And sh >= 200 Then
                If sw <> FrameWidth() Or sh <> FrameHeight() Then
                    FrameResize sw, sh
                    mSentRefresh2 = False
                    report = report & "      frame resized to " & sw & "x" & sh & vbCrLf
                End If
            End If
        End If
        If U16LE(pdu, o) = 13 And U16LE(pdu, o + 2) >= 8 Then
            report = report & "      server input flags=0x" & Hex$(U16LE(pdu, o + 4)) & vbCrLf
        End If
        l = U16LE(pdu, o + 2)
        If l < 4 Then Exit For
        o = o + l
    Next t
    ' Built after the scan so the Confirm Active advertises the size that was
    ' just adopted from the server's capability set.
    Dim cc()       As Byte
    cc = ClientCapabilitySet()
    gCaps = cc
    gCapsCount = CountCaps(cc)
    report = report & "  sessionId=" & U32LE(pdu, o) & vbCrLf
End Sub

' PDUTYPE2_SET_ERROR_INFO (0x2F): the server announces why the session is
' going away.  Ignoring it is what made a lost session look like a frozen
' desktop - e.g. ERRINFO_DISCONNECTED_BY_OTHERCONNECTION when another client
' takes the session over.

'================================================
' HandleErrorInfo
'================================================
Private Sub HandleErrorInfo(ByRef pdu() As Byte, ByVal pl As Long, ByRef report As String)
    Dim o    As Long
    Dim code As Long
    Dim text As String
    o = pl + 18
    If o + 4 > ArrayLen(pdu) Then Exit Sub
    code = U32LE(pdu, o)
    text = ErrorInfoText(code)
    report = report & "server error info 0x" & Hex$(code) & " (" & text & ")" & vbCrLf
    If code = &H5 And mReconnectVerify Then
        ' Windows can still consider the previous connection active for a
        ' moment after an automatic reconnect starts.  The server rejects this
        ' attempt with ERRINFO_DISCONNECTED_BY_OTHERCONNECTION; keep the cookie
        ' and let the reconnect loop retry after the old session is released.
        mLastError = "reconnect rejected: previous connection still active"
        mOpened = False
        Exit Sub
    End If
    If code <> 0 Then mLastError = "server: " & text
    If code <> 0 Then
        ' Set Error Info is a precursor to a server-side disconnect.  Never
        ' auto-reconnect a logged-off/denied/broken session; a fresh connection
        ' must be started by the user.
        mOpened = False
        mFatalError = True
        ErrReconnectClear
    End If
End Sub

'================================================
' ErrReconnectClear
'================================================
Private Sub ErrReconnectClear()
    Dim none() As Byte
    mReconnectCookie = none
End Sub

'================================================
' ErrorInfoText
'================================================
Private Function ErrorInfoText(ByVal code As Long) As String
    Select Case code
        Case &H1: ErrorInfoText = "disconnected by RPC"
        Case &H2: ErrorInfoText = "logged off by RPC"
        Case &H3: ErrorInfoText = "idle timeout"
        Case &H4: ErrorInfoText = "logon timeout"
        Case &H5: ErrorInfoText = "disconnected by another connection"
        Case &H6: ErrorInfoText = "out of memory"
        Case &H7: ErrorInfoText = "server denied the connection"
        Case &H8: ErrorInfoText = "server denied the connection (FIPS)"
        Case &H9: ErrorInfoText = "insufficient privileges"
        Case &HA: ErrorInfoText = "fresh credentials required"
        Case &HB: ErrorInfoText = "disconnected by the user"
        Case &HC: ErrorInfoText = "logged off by the user"
        Case &H100: ErrorInfoText = "licensing: internal error"
        Case &H101: ErrorInfoText = "licensing: no licence"
        Case &H102: ErrorInfoText = "licensing: protocol error"
        Case &H103: ErrorInfoText = "licensing: no licence available"
        Case &H104: ErrorInfoText = "licensing: invalid client"
        Case &H105: ErrorInfoText = "licensing: invalid scope"
        Case &H106: ErrorInfoText = "licensing: server error"
        Case &H111F: ErrorInfoText = "invalid auto-reconnect cookie length"
        Case Else: ErrorInfoText = "code 0x" & Hex$(code)
    End Select
End Function

'================================================
' CopyBytes
'================================================
Private Sub CopyBytes(ByRef src() As Byte, ByRef dst() As Byte, ByVal off As Long)
    Dim n As Long
    n = ArrayLen(src)
    If n > 0 Then CopyMemory VarPtr(dst(off)), VarPtr(src(LBound(src))), n
End Sub

' Confirm Active PDU (MS-RDPBCGR 2.2.1.13.2).

'================================================
' BuildConfirmActive
'================================================
Private Function BuildConfirmActive(ByVal userId As Long) As Byte()
    Dim desc() As Byte
    Dim caps() As Byte
    Dim body() As Byte
    Dim total  As Long
    desc = AsciiBytes("RDP" & vbNullChar)
    caps = gCaps
    total = 6 + 4 + 2 + 2 + 2 + ArrayLen(desc) + 2 + 2 + ArrayLen(caps) + 4
    body = NewBytes(total)
    PutU16LE body, 0, total
    PutU16LE body, 2, &H13&                  ' version 1, type 2 = Confirm Active
    PutU16LE body, 4, userId                 ' sourceDescriptorId: our MCS user channel
    PutU32LE body, 6, gShareId
    PutU16LE body, 10, gSrcId                ' originatorId: the server channel ID
    PutU16LE body, 12, ArrayLen(desc)
    PutU16LE body, 14, ArrayLen(caps) + 4    ' numberCapabilities + pad2 + sets
    CopyBytes desc, body, 16
    PutU16LE body, 16 + ArrayLen(desc), gCapsCount
    CopyBytes caps, body, 20 + ArrayLen(desc)
    PutU32LE body, 20 + ArrayLen(desc) + ArrayLen(caps), 0    ' sessionId
    BuildConfirmActive = body
End Function

' The capability sets captured from mstsc, decoded on demand.

'================================================
' ClientCapabilitySet
'================================================
Private Function ClientCapabilitySet() As Byte()
    Dim b()      As Byte
    b = HexDecode(ClientCaps1 & ClientCaps2 & ClientCaps3)
    ' General capability set extraFlags at offset 14: keep
    ' FASTPATH_OUTPUT_SUPPORTED (0x1), LONG_CREDENTIALS_SUPPORTED (0x4) and
    ' NO_BITMAP_COMPRESSION_HDR (0x400), plus AUTORECONNECT_SUPPORTED (0x8)
    ' only while auto-reconnect is enabled.  ENC_SALTED_CHECKSUM (0x10) is not
    ' implemented.  RDP_NOFASTPATH=1 additionally clears FASTPATH_OUTPUT.
    b(14) = &H5
    If gAutoReconnect Then b(14) = b(14) Or &H8
    If DbgEnv("RDP_NOFASTPATH") = "1" Then b(14) = b(14) And &HFE
    ' Bitmap capability set starts at offset 24; its preferredBitsPerPixel is
    ' at +4 (offset 28) and follows the requested session depth.
    PutU16LE b, 28, RequestedBpp()
    ' Packed 1/4-bpp and palette-based 8-bpp bitmaps are not decoded yet: do
    ' not advertise those receive flags (the server ignores them, honesty is
    ' still cheaper than a lie).
    PutU16LE b, 30, 0
    PutU16LE b, 32, 0
    PutU16LE b, 34, 0
    ' Its desktopWidth and desktopHeight sit at +12 and +14 inside the set.
    ' They must match the Client Core Data, otherwise the server never paints.
    PutU16LE b, 36, ClientWidth()
    PutU16LE b, 38, ClientHeight()
    ' RDP_NOORDERS=1 zeroes the Order capability's orderFlags and orderSupport,
    ' which asks the server for bitmap updates instead of drawing orders.
    ' The Order set starts at offset 52: orderFlags at +34, orderSupport +36..+67.
    ' Advertise only NEGOTIATEORDERSUPPORT (orderSupport[0] = 0x02) and no
    ' concrete drawing orders. The server then encodes the desktop as BITMAP
    ' updates instead of order streams, which is what this client decodes.
    If DbgEnv("RDP_ORDERS") <> "1" Then
        Dim oj   As Long
        For oj = 0 To 31
            b(52 + 36 + oj) = 0
        Next oj
        b(52 + 36) = 2
    End If
    ' Drop capability sets this client does not implement.  Sending them is a
    ' promise the parser cannot keep: Surface Commands (28) would have the
    ' server send surface updates that are ignored, and the cache/font/sound/
    ' RemoteApp sets have no decoder here either.  Bitmap Codecs (29) and
    ' Frame Acknowledge (30) are already absent from the captured blob.
    Dim dropList As String
    dropList = "10,12,14,15,16,17,19,21,24,28"
#If DEBUG_BUILD Then
    ' RDP_CAP_DROP lets a test run leave extra capability sets out.
    If Len(DbgEnv("RDP_CAP_DROP")) > 0 Then dropList = dropList & "," & DbgEnv("RDP_CAP_DROP")
#End If
    ClientCapabilitySet = DropCaps(b, dropList)
End Function

' Test hook: the Bitmap capability's preferredBitsPerPixel in Confirm Active.

#If DEBUG_BUILD Then
'================================================
' SessionTestClientBitmapBpp
'================================================
Public Function SessionTestClientBitmapBpp() As Long
    Dim b() As Byte
    Dim o   As Long
    Dim l   As Long
    Dim t   As Long
    b = ClientCapabilitySet()
    o = 0
    Do While o + 4 <= ArrayLen(b)
        t = U16LE(b, o)
        l = U16LE(b, o + 2)
        If l < 4 Then Exit Do
        If t = 2 And l >= 6 Then
            SessionTestClientBitmapBpp = U16LE(b, o + 4)
            Exit Function
        End If
        o = o + l
    Loop
End Function
#End If

#If DEBUG_BUILD Then
' Test hook: General capability set extraFlags (16-bit field at offset 14).

'================================================
' SessionTestClientExtraFlags
'================================================
Public Function SessionTestClientExtraFlags() As Long
    Dim b() As Byte
    b = ClientCapabilitySet()
    If ArrayLen(b) < 16 Then Exit Function
    SessionTestClientExtraFlags = U16LE(b, 14)
End Function

#End If

' Test hook: number of capability sets of a given type in Confirm Active.

#If DEBUG_BUILD Then
'================================================
' SessionTestClientCapCount
'================================================
Public Function SessionTestClientCapCount(ByVal wanted As Long) As Long
    Dim b() As Byte
    Dim o   As Long
    Dim l   As Long
    b = ClientCapabilitySet()
    o = 0
    Do While o + 4 <= ArrayLen(b)
        l = U16LE(b, o + 2)
        If l < 4 Then Exit Do
        If U16LE(b, o) = wanted Then SessionTestClientCapCount = SessionTestClientCapCount + 1
        o = o + l
    Loop
End Function
#End If

' Returns the concatenated capability sets with the listed capabilitySetType
' values removed. Types are comma-separated decimal numbers.

'================================================
' DropCaps
'================================================
Private Function DropCaps(ByRef b() As Byte, ByVal dropList As String) As Byte()
    Dim out()   As Byte
    Dim o       As Long
    Dim l       As Long
    Dim t       As Long
    Dim i       As Long
    Dim keep    As Boolean
    Dim dropped As String
    If Len(dropList) = 0 Then
        DropCaps = b
        Exit Function
    End If
    out = NewBytes(0)
    o = 0
    Do While o + 4 <= ArrayLen(b)
        t = U16LE(b, o)
        l = U16LE(b, o + 2)
        If l < 4 Then Exit Do
        keep = (InStr("," & Replace(dropList, " ", "") & ",", "," & CStr(t) & ",") = 0)
        If keep Then
            For i = 0 To l - 1
                out = AppendByte(out, b(o + i))
            Next i
        Else
            dropped = dropped & t & " "
        End If
        o = o + l
    Loop
    DropCaps = out
End Function

'================================================
' CountCaps
'================================================
Private Function CountCaps(ByRef b() As Byte) As Long
    Dim o As Long
    Dim l As Long
    Dim n As Long
    o = 0
    Do While o + 4 <= ArrayLen(b)
        l = U16LE(b, o + 2)
        If l < 4 Then Exit Do
        n = n + 1
        o = o + l
    Loop
    CountCaps = n
End Function

'================================================
' AppendByte
'================================================
Private Function AppendByte(ByRef a() As Byte, ByVal v As Byte) As Byte()
    Dim r() As Byte
    Dim i   As Long
    r = NewBytes(ArrayLen(a) + 1)
    For i = 0 To ArrayLen(a) - 1
        r(i) = a(i)
    Next i
    r(ArrayLen(a)) = v
    AppendByte = r
End Function

' Slow-path Share Data PDU wrapper (MS-RDPBCGR 2.2.8.1.1.1):
'   shareControlHeader (6) + shareDataHeader (12) + body.
' uncompLen is the shareDataHeader uncompressedLength field. mstsc sets it to
' the size of pduType2 + compressedType + compressedLength + body.

'================================================
' BuildSharePdu
'================================================
Private Function BuildSharePdu(ByVal pduType2 As Byte, ByVal uncompLen As Long, ByRef body() As Byte) As Byte()
    Dim total As Long
    Dim p()   As Byte
    total = 6 + 12 + ArrayLen(body)
    p = NewBytes(total)
    PutU16LE p, 0, total
    PutU16LE p, 2, &H17&                 ' version 1, type 7 = Data PDU
    PutU16LE p, 4, McsUserChannel()      ' sourceDescriptorId
    PutU32LE p, 6, gShareId
    p(10) = 0                            ' pad1
    p(11) = 1                            ' streamId
    PutU16LE p, 12, uncompLen
    p(14) = pduType2
    p(15) = 0                            ' compressedType
    PutU16LE p, 16, 0                    ' compressedLength
    CopyBytes body, p, 18
    BuildSharePdu = p
End Function

'================================================
' SendSlowPdu
'================================================
Private Function SendSlowPdu(ByVal s As Long, ByVal tlsActive As Boolean, ByVal stage As String, ByVal pduType2 As Byte, ByVal uncompLen As Long, ByRef body() As Byte, ByRef report As String) As Boolean
    Dim frame() As Byte
    Dim errText As String
    Dim ok      As Boolean
    frame = McsSendData(BuildSharePdu(pduType2, uncompLen, body))
    If tlsActive Then
        ok = TlsSend(s, frame, errText)
    Else
        ok = TcpSendAll(s, frame, errText)
    End If
    If gVerbose Or ProbeLiveOn() Then
        report = report & "sent " & stage & " (" & ArrayLen(frame) & " bytes)" & vbCrLf
    End If
    If Not ok Then
        report = report & "  " & stage & " failed: " & errText & vbCrLf
        Exit Function
    End If
    SendSlowPdu = True
End Function

' Slow-path input PDU (MS-RDPBCGR 2.2.8.1.1.3.1.1).

'================================================
' SendInputEvent
'================================================
Private Function SendInputEvent(ByVal s As Long, ByVal tlsActive As Boolean, ByVal messageType As Long, ByVal flags As Long, ByVal param1 As Long, ByVal param2 As Long, ByRef report As String) As Boolean
    Dim body() As Byte
    body = NewBytes(16)
    PutU16LE body, 0, 1                  ' numberEvents
    PutU32LE body, 4, 0                  ' eventTime
    PutU16LE body, 8, messageType
    PutU16LE body, 10, flags
    PutU16LE body, 12, param1
    PutU16LE body, 14, param2
    SendInputEvent = SendSlowPdu(s, tlsActive, "input", &H1C, 4 + ArrayLen(body), body, report)
End Function

' Client finalization (MS-RDPBCGR 3.2.5.3), shaped exactly like mstsc:
' Synchronize, Control Cooperate, Control Request Control, Font List.

'================================================
' SendClientFinalization
'================================================
Private Function SendClientFinalization(ByVal s As Long, ByVal tlsActive As Boolean, ByRef report As String) As Boolean
    Dim body() As Byte
    body = NewBytes(4)
    PutU16LE body, 0, 1                  ' SYNCMSGTYPE_SYNC
    PutU16LE body, 2, gSrcId             ' targetUser: the server channel ID
    If Not SendSlowPdu(s, tlsActive, "synchronize", &H1F, 4 + ArrayLen(body), body, report) Then Exit Function
    body = NewBytes(8)
    PutU16LE body, 0, 4                  ' CTRLACTION_COOPERATE
    If Not SendSlowPdu(s, tlsActive, "control cooperate", &H14, 4 + ArrayLen(body), body, report) Then Exit Function
    body = NewBytes(8)
    PutU16LE body, 0, 1                  ' CTRLACTION_REQUEST_CONTROL
    If Not SendSlowPdu(s, tlsActive, "control request control", &H14, 4 + ArrayLen(body), body, report) Then Exit Function
    ' mstsc sends numberFonts = 0, pad = 0, flags = FIRST|LAST, entrySize 0x32,
    ' and an uncompressedLength of zero.
    body = NewBytes(8)
    PutU16LE body, 4, 3                  ' FONTLIST_FIRST | FONTLIST_LAST
    PutU16LE body, 6, &H32&              ' entrySize
    If Not SendSlowPdu(s, tlsActive, "font list", &H27, 0, body, report) Then Exit Function
    ' Ask for the whole desktop once; the server only paints on demand in some
    ' session states.
    body = NewBytes(12)
    body(0) = 1                          ' numberRectangles
    PutU16LE body, 4, 0                  ' left
    PutU16LE body, 6, 0                  ' top
    PutU16LE body, 8, ClientWidth() - 1  ' right
    PutU16LE body, 10, ClientHeight() - 1 ' bottom
    If Not SendSlowPdu(s, tlsActive, "refresh rect", &H21, 4 + ArrayLen(body), body, report) Then Exit Function
    SendClientFinalization = True
End Function

'================================================
' MinLong
'================================================
Private Function MinLong(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLong = a Else MinLong = b
End Function

' Handles Server Auto-Detect Request PDUs (MS-RDPBCGR 2.2.14) transported on
' the MCS message channel.  Returns True when the PDU was an auto-detect
' request (even if its message type was unknown).

'================================================
' TryAutoDetectPdu
'================================================
Private Function TryAutoDetectPdu(ByRef pdu() As Byte, ByRef report As String) As Boolean
    Dim n     As Long
    Dim o     As Long
    Dim vlen  As Long
    Dim flags As Long
    Dim data() As Byte
    Dim plain() As Byte
    Dim resp() As Byte
    If Not NetCharActive() Then Exit Function
    If Not McsHasMsgChannel() Then Exit Function
    If McsLastChannel() <> McsMsgChannel() Then Exit Function
    n = ArrayLen(pdu)
    If n < 18 Then Exit Function
    If pdu(7) <> &H64 And pdu(7) <> &H68 Then Exit Function
    o = 13
    vlen = PerReadLength(pdu, o)
    If vlen < 8 Then Exit Function
    If o + vlen > n Then Exit Function
    flags = U32LE(pdu, o)
    If (flags And SEC_AUTODETECT_REQ) = 0 Then Exit Function
    If (flags And SEC_ENCRYPT) <> 0 Then
        ' Standard RDP security encrypts the autodetect body; TLS does not.
        If mTls Then Exit Function
        plain = RdpSecOpen(DerBytes(pdu, o, vlen), report)
        data = plain
    Else
        data = DerBytes(pdu, o + 4, vlen - 4)
    End If
    If Not ProcessAutoDetect(data, resp, report) Then Exit Function
    If ArrayLen(resp) > 0 Then SendAutoDetectResponse resp, report
    TryAutoDetectPdu = True
End Function

' Processes one auto-detect request message and builds the response message
' body when one is required (RTT response or bandwidth results).

'================================================
' ProcessAutoDetect
'================================================
Private Function ProcessAutoDetect(ByRef data() As Byte, ByRef outData() As Byte, ByRef report As String) As Boolean
    Dim n          As Long
    Dim hdrLen     As Long
    Dim seq        As Long
    Dim reqType    As Long
    Dim payloadLen As Long
    n = ArrayLen(data)
    If n < 6 Then Exit Function
    hdrLen = data(0) And &HFF
    If hdrLen < 6 Or hdrLen > n Then Exit Function
    If (data(1) And &HFF) <> 0 Then Exit Function
    seq = U16LE(data, 2) And &HFFFF&
    reqType = U16LE(data, 4) And &HFFFF&
    Select Case reqType
        Case &H1&, &H1001&
            outData = BuildAutoDetectRtt(seq)
            report = report & "autodetect: rtt request seq=" & seq & vbCrLf
        Case &H14&, &H1014&
            mBwTimerActive = True
            mBwStartTick = GetTickCount()
            mBwBytes = 0
            report = report & "autodetect: bw start type=0x" & Hex$(reqType) & vbCrLf
        Case &H2&
            If n >= 8 Then
                payloadLen = U16LE(data, 6) And &HFFFF&
                If mBwTimerActive Then mBwBytes = mBwBytes + payloadLen + 8
            End If
        Case &H2B&
            If n >= 8 Then
                payloadLen = U16LE(data, 6) And &HFFFF&
                If mBwTimerActive Then mBwBytes = mBwBytes + payloadLen + 8
            End If
            outData = BuildAutoDetectBwResults(seq, &H3&)
            report = report & "autodetect: bw stop(connect) bytes=" & mBwBytes & vbCrLf
        Case &H429&
            outData = BuildAutoDetectBwResults(seq, &HB&)
            report = report & "autodetect: bw stop(continuous) bytes=" & mBwBytes & vbCrLf
        Case &H840&, &H880&, &H8C0&
            report = report & "autodetect: netchar result type=0x" & Hex$(reqType) & vbCrLf
        Case Else
            report = report & "autodetect: rx type=0x" & Hex$(reqType) & " len=" & n & vbCrLf
    End Select
    ProcessAutoDetect = True
End Function

'================================================
' BuildAutoDetectRtt
'================================================
Private Function BuildAutoDetectRtt(ByVal seq As Long) As Byte()
    Dim b() As Byte
    b = NewBytes(6)
    b(0) = 6
    b(1) = 1                             ' TYPE_ID_AUTODETECT_RESPONSE
    PutU16LE b, 2, seq
    PutU16LE b, 4, 0                     ' RDP_RTT_RESPONSE_TYPE
    BuildAutoDetectRtt = b
End Function

'================================================
' BuildAutoDetectBwResults
'================================================
Private Function BuildAutoDetectBwResults(ByVal seq As Long, ByVal respType As Long) As Byte()
    Dim b()     As Byte
    Dim delta   As Long
    Dim bytes   As Long
    If mBwTimerActive Then
        delta = GetTickCount() - mBwStartTick
        bytes = mBwBytes
    Else
        delta = 0
        bytes = 0
    End If
    mBwTimerActive = False
    If delta <= 0 Then delta = 1
    b = NewBytes(14)
    b(0) = 14
    b(1) = 1                             ' TYPE_ID_AUTODETECT_RESPONSE
    PutU16LE b, 2, seq
    PutU16LE b, 4, respType
    PutU32LE b, 6, delta
    PutU32LE b, 10, bytes
    BuildAutoDetectBwResults = b
End Function

'================================================
' SendAutoDetectResponse
'================================================
Private Sub SendAutoDetectResponse(ByRef data() As Byte, ByRef report As String)
    Dim pkt()    As Byte
    Dim framed() As Byte
    If mTls Then
        pkt = NewBytes(4)
        PutU32LE pkt, 0, SEC_AUTODETECT_RSP
        pkt = Concat(pkt, data)
    Else
        pkt = RdpSecSeal(data, SEC_AUTODETECT_RSP)
    End If
    framed = McsSendDataTo(McsMsgChannel(), pkt)
    If Not SessionSendRaw(framed) Then
        report = report & "autodetect: response send failed" & vbCrLf
    End If
End Sub

' Decompresses a bulk-compressed slow-path Share Data PDU in place.  The
' compressedLength includes the 18-byte shareControl + shareData header;
' the RDP 6.1 payload starts right after it.

'================================================
' DecompressSharePdu
'================================================
Private Function DecompressSharePdu(ByRef pdu() As Byte, ByVal pl As Long, ByRef report As String) As Boolean
    Dim n       As Long
    Dim ct      As Long
    Dim clen    As Long
    Dim srcLen  As Long
    Dim plainLen As Long
    Dim newLen  As Long
    Dim payload() As Byte
    Dim plain()   As Byte
    Dim outPdu()  As Byte
    n = ArrayLen(pdu)
    If n < pl + 18 Then
        DecompressSharePdu = True
        Exit Function
    End If
    If pdu(pl + 2) <> &H17 Or pdu(pl + 3) <> 0 Then
        DecompressSharePdu = True
        Exit Function
    End If
    ct = pdu(pl + 15) And &HFF
    If (ct And &H20) = 0 Then
        DecompressSharePdu = True
        Exit Function
    End If
    clen = U16LE(pdu, pl + 16) And &HFFFF&
    If clen < 18 Or pl + clen > n Then
        report = report & "  slow-path: bad compressedLength " & clen & vbCrLf
        Exit Function
    End If
    If (ct And &HF) <> 3 Then
        report = report & "  slow-path: unsupported compression type " & (ct And &HF) & vbCrLf
        Exit Function
    End If
    srcLen = clen - 18
    payload = DerBytes(pdu, pl + 18, srcLen)
    If Not Rdp61Decompress(payload, srcLen, plain, plainLen, ct, report) Then Exit Function
    newLen = pl + 18 + plainLen
    outPdu = NewBytes(newLen)
    CopyMemory VarPtr(outPdu(0)), VarPtr(pdu(0)), pl + 18
    PutU16LE outPdu, pl, 18 + plainLen
    PutU16LE outPdu, pl + 12, 4 + plainLen
    outPdu(pl + 15) = 0
    PutU16LE outPdu, pl + 16, 0
    If plainLen > 0 Then
        CopyMemory VarPtr(outPdu(pl + 18)), VarPtr(plain(0)), plainLen
    End If
    pdu = outPdu
    DecompressSharePdu = True
End Function

#If DEBUG_BUILD Then
'================================================
' SessionTestAutoDetect
'================================================
Public Function SessionTestAutoDetect(ByVal hexMsg As String) As String
    Dim data() As Byte
    Dim resp() As Byte
    Dim rep    As String
    data = HexDecode(hexMsg)
    ProcessAutoDetect data, resp, rep
    SessionTestAutoDetect = HexEncode(resp)
End Function

'================================================
' SessionTestTryAutoDetect
'================================================
Public Function SessionTestTryAutoDetect(ByRef pdu() As Byte) As Boolean
    Dim rep As String
    SessionTestTryAutoDetect = TryAutoDetectPdu(pdu, rep)
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' SessionTestDecompressSlow
'================================================
Public Function SessionTestDecompressSlow(ByVal hexPdu As String) As String
    Dim pdu() As Byte
    Dim rep   As String
    pdu = HexDecode(hexPdu)
    If DecompressSharePdu(pdu, 0, rep) Then
        SessionTestDecompressSlow = HexEncode(pdu)
    Else
        SessionTestDecompressSlow = "FAIL:" & rep
    End If
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' WriteProbeLog
'================================================
Private Sub WriteProbeLog(ByVal text As String)
    WriteTextW ExeDirW() & "\probe.log", text
End Sub
#End If
