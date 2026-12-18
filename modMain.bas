Attribute VB_Name = "modMain"
Option Explicit

' Entry point and process-wide session parameters.
' S0: skeleton + self-tests. No network code yet.
Public gHost            As String
Public gPort            As Long
Public gConnectTimeout  As Long
Public gUser            As String
Public gDomain          As String
Public gPassword        As String
Public gWidth           As Long
Public gHeight          As Long
' Desktop size advertised at session start.  Zero means "use gWidth/gHeight";
' BeginSession sets it to the canvas when "Resize remote desktop to window" is
' on, so the session opens at the size it will keep.
Public gClientWidth     As Long
Public gClientHeight    As Long
Public gBpp             As Long
Public gEnableClipboard As Boolean
' What is allowed across the clipboard channel.  Chosen on the connect dialog
' and persisted under [Clipboard] in the INI; all three default to on.
Public gClipText        As Boolean
Public gClipBitmap      As Boolean
Public gClipFiles       As Boolean
' .rdp file settings imported beyond the basic connection fields.
Public gAltHost         As String
Public gAltPort         As Long
Public gPromptCreds     As Boolean
Public gEnableNla       As Boolean
' Validate the server certificate chain/hostname (default on).  Untrusted
' certificates can be trusted explicitly for the GUI, which stores a per-host
' SHA-256 pin; the CLI probes never prompt.
Public gVerifyCert      As Boolean
Public gAllowCertPrompt As Boolean
' Reconnect automatically after an unexpected transport loss (default on).
Public gAutoReconnect   As Boolean
' Set by the GUI while a reconnect attempt is waiting in the connect loop;
' the interruptible connect checks this from its message-pump slices.
Public gConnectCancel   As Boolean
' True while SessionOpen is running an automatic reconnect attempt, so the
' transport waits in modSock/modSspi can pump messages and honor cancellation.
Public gConnectWaiting  As Boolean
' Optional local folder shared with the remote session over RDPDR; empty = off.
Public gSharedFolder    As String
Public gFullScreen      As Boolean
Public gResizeRemote    As Boolean
Public gConnType        As Long
' .rdp network characteristics detection and bulk compression preferences.
Public gNetworkAutoDetect  As Boolean
Public gBandwidthAutoDetect As Boolean
Public gCompression        As Boolean
Public gAltShell        As String
Public gShellDir        As String
Public gRdpWinPos       As String
' Experience effects as the user sees them (True = enabled).  The .rdp keys and
' TS_PERF_* flags are the inverse for the "disable ..." ones.
Public gPerfWallpaper   As Boolean
Public gPerfDrag        As Boolean
Public gPerfAnims       As Boolean
Public gPerfThemes      As Boolean
Public gPerfCursor      As Boolean
Public gPerfSmooth      As Boolean
Public gPerfComposition As Boolean
' Play the remote session's audio on this computer (rdpsnd).
Public gAudioOut        As Boolean
' Maximum size of a remote->local clipboard file pull, in MB (0 = no cap).
Public gClipPullMaxMB   As Long
Public gFromCommandLine As Boolean
' True when the session trace is actually wanted (RDP_PROBE_LIVE, RDP_GUI_DEBUG
' or RDP_LOG).  Building the per-PDU hex dumps costs about 2 bytes of string
' allocation per wire byte, so it is skipped entirely otherwise.
Public gVerbose         As Boolean
' Debug-only environment switches (RDP_*) are compiled out of the release
' build: DbgEnv always returns "" there, matching an unset variable.
#If DEBUG_BUILD Then

'================================================
' DbgEnv
'================================================
Public Function DbgEnv(ByVal name As String) As String
    DbgEnv = EnvW(name)
End Function

#Else

'================================================
' DbgEnv
'================================================
Public Function DbgEnv(ByVal name As String) As String
End Function

#End If

'================================================
' Main
'================================================
Public Sub Main()
#If DEBUG_BUILD Then
    Dim cmd        As String
    Dim target     As String
    Dim envTimeout As Long
#End If
    On Error GoTo fatal
    gClipText = True
    gClipBitmap = True
    gClipFiles = True
    gPromptCreds = True
    gEnableNla = True
    gVerifyCert = True
    gAllowCertPrompt = False
    gAutoReconnect = True
    gSharedFolder = ""
    gResizeRemote = True
    gConnType = 6
    gNetworkAutoDetect = True
    gBandwidthAutoDetect = True
    ' Bulk compression is opt-in: the VB6 decompressor costs CPU on busy
    ' sessions, and default-off keeps screen updates responsive.
    gCompression = False
    gPerfWallpaper = True
    gPerfDrag = True
    gPerfAnims = True
    gPerfThemes = True
    gPerfCursor = True
    gPerfSmooth = True
    gPerfComposition = True
    gAudioOut = True
    gClipPullMaxMB = 512
    gPort = 3389
    gConnectTimeout = 10
#If DEBUG_BUILD Then
    cmd = Trim$(CmdLineW())
    gVerbose = (EnvW("RDP_PROBE_LIVE") = "1") Or (EnvW("RDP_GUI_DEBUG") = "1") Or (EnvW("RDP_LOG") = "1")
    envTimeout = CLng(Val(EnvW("RDP_CONNECT_TIMEOUT")))
    If envTimeout > 0 And envTimeout <= 600 Then gConnectTimeout = envTimeout
    If InStr(1, cmd, "/selftest", vbTextCompare) > 0 Then
        RunSelfTests
        Exit Sub
    End If
    If InStr(1, cmd, "/bench", vbTextCompare) > 0 Then
        RunBench
        Exit Sub
    End If
    If InStr(1, cmd, "/session", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/session")
        If Len(target) = 0 Then target = "127.0.0.1:3390"
        RunSessionProbe target, TokenAfterN(cmd, "/session", 1), TokenAfterN(cmd, "/session", 2), TokenAfterN(cmd, "/session", 3)
        Exit Sub
    End If
    If InStr(1, cmd, "/mcs", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/mcs")
        If Len(target) = 0 Then target = "127.0.0.1:3390"
        RunMcsProbe target
        Exit Sub
    End If
    If InStr(1, cmd, "/ntlmtest", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/ntlmtest")
        If Len(target) = 0 Then target = "127.0.0.1:14400"
        RunNtlmTestProbe target, TokenAfterN(cmd, "/ntlmtest", 1), TokenAfterN(cmd, "/ntlmtest", 2), TokenAfterN(cmd, "/ntlmtest", 3)
        Exit Sub
    End If
    If InStr(1, cmd, "/bigtest", vbTextCompare) > 0 Then
        RunBigProbe
        Exit Sub
    End If
    If InStr(1, cmd, "/rsaenc", vbTextCompare) > 0 Then
        RunRsaProbe
        Exit Sub
    End If
    If InStr(1, cmd, "/proto", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/proto")
        If Len(target) = 0 Then target = "127.0.0.1:3389"
        RunProtocolProbe target
        Exit Sub
    End If
    If InStr(1, cmd, "/https", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/https")
        If Len(target) = 0 Then target = "example.com:443"
        RunHttpsProbe target
        Exit Sub
    End If
    If InStr(1, cmd, "/nla", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/nla")
        If Len(target) = 0 Then target = "127.0.0.1:3389"
        gUser = TokenAfterN(cmd, "/nla", 1)
        gDomain = TokenAfterN(cmd, "/nla", 2)
        gPassword = TokenAfterN(cmd, "/nla", 3)
        If Len(gDomain) = 0 Then gDomain = "."
        RunNlaProbe target
        Exit Sub
    End If
    If InStr(1, cmd, "/tls", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/tls")
        If Len(target) = 0 Then target = "127.0.0.1:3389"
        RunTlsProbe target
        Exit Sub
    End If
    If InStr(1, cmd, "/probe", vbTextCompare) > 0 Then
        target = TokenAfter(cmd, "/probe")
        If Len(target) = 0 Then target = "127.0.0.1:3389"
        RunX224Probe target
        Exit Sub
    End If
    If InStr(1, cmd, "/gui", vbTextCompare) > 0 Then
        gFromCommandLine = True
        gHost = TokenAfter(cmd, "/gui")
        gUser = TokenAfterN(cmd, "/gui", 1)
        gDomain = TokenAfterN(cmd, "/gui", 2)
        gPassword = TokenAfterN(cmd, "/gui", 3)
        ParseEndpoint gHost
        If Len(gDomain) = 0 Then gDomain = "."
        gWidth = 1024
        gHeight = 768
        gBpp = 32
        frmClient.Show
        frmClient.StartSession
        Exit Sub
    End If
#End If
    gWidth = 1024
    gHeight = 768
    gBpp = 16
    frmClient.Show
    Exit Sub
fatal:
    ' Never surface a runtime error dialog: log it and leave quietly.
    LogFatal "Main", Err.Number, Err.Description
End Sub

' Splits "host", "host:port" or "host:" into gHost/gPort.  An invalid port
' keeps the previous value; gPort is always left in 1..65535.

'================================================
' ParseEndpoint
'================================================
Public Sub ParseEndpoint(ByVal text As String)
    Dim p As Long
    Dim v As Long
    gHost = Trim$(text)
    p = InStrRev(gHost, ":")
    If p > 0 Then
        v = CLng(Val(Mid$(gHost, p + 1)))
        If v > 0 And v <= 65535 Then gPort = v
        gHost = Trim$(Left$(gHost, p - 1))
    End If
    If gPort <= 0 Or gPort > 65535 Then gPort = 3389
End Sub

' TS_PERF_* performanceFlags for the Extended Client Info from the Experience
' checkboxes (a set bit disables the effect).

'================================================
' ExperienceFlags
'================================================
Public Function ExperienceFlags() As Long
    Dim f As Long
    ' TS_PERF_* bits: the four "disable" flags are set when the user turns the
    ' effect off; SHADOW is a "disable" flag for pointer shadows; font smoothing
    ' and desktop composition are ENABLE flags, set when the user turns them on.
    If Not gPerfWallpaper Then f = f Or &H1&
    If Not gPerfDrag Then f = f Or &H2&
    If Not gPerfAnims Then f = f Or &H4&
    If Not gPerfThemes Then f = f Or &H8&
    If Not gPerfCursor Then f = f Or &H20&
    If gPerfSmooth Then f = f Or &H80&
    ' Desktop composition is only valid in a 32-bpp session.
    If gPerfComposition And RequestedBpp() = 32 Then f = f Or &H100&
    ExperienceFlags = f
End Function

' Converts a boolean flag to the "1"/"0" text used by config and UI.

'================================================
' Bool01
'================================================
Public Function Bool01(ByVal value As Boolean) As String
    If value Then
        Bool01 = "1"
    Else
        Bool01 = "0"
    End If
End Function

' Converts a boolean flag to the numeric 1/0 value used by UI and protocol
' fields.  Unlike IIf both sides are never evaluated.

'================================================
' BoolBit
'================================================
Public Function BoolBit(ByVal value As Boolean) As Long
    If value Then
        BoolBit = 1
    Else
        BoolBit = 0
    End If
End Function

' host:port, the form used by SessionOpen.

'================================================
' TargetAddress
'================================================
Public Function TargetAddress() As String
    If gPort <= 0 Or gPort > 65535 Then gPort = 3389
    TargetAddress = gHost & ":" & gPort
End Function

' Appends a runtime error to error.log so a failed run leaves a trace instead
' of a modal dialog.

'================================================
' LogFatal
'================================================
Public Sub LogFatal(ByVal where As String, ByVal num As Long, ByVal desc As String)
    On Error Resume Next
    AppendTextW ExeDirW() & "\error.log", Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & where & _
                 "  error " & num & ": " & desc & vbCrLf
End Sub

' Returns the n-th space-separated token after a flag (0 = first token).

#If DEBUG_BUILD Then
'================================================
' TokenAfterN
'================================================
Private Function TokenAfterN(ByVal cmd As String, ByVal flag As String, ByVal index As Long) As String
    Dim p       As Long
    Dim parts() As String
    Dim s       As String
    p = InStr(1, cmd, flag, vbTextCompare)
    If p = 0 Then Exit Function
    s = Trim$(Mid$(cmd, p + Len(flag)))
    If Len(s) = 0 Then Exit Function
    parts = Split(s, " ")
    If index > UBound(parts) Then Exit Function
    TokenAfterN = Trim$(parts(index))
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' TokenAfter
'================================================
Private Function TokenAfter(ByVal cmd As String, ByVal flag As String) As String
    Dim p As Long
    Dim s As String
    Dim i As Long
    p = InStr(1, cmd, flag, vbTextCompare)
    If p = 0 Then Exit Function
    s = Trim$(Mid$(cmd, p + Len(flag)))
    i = InStr(1, s, " ")
    If i > 0 Then s = Left$(s, i - 1)
    TokenAfter = Trim$(s)
End Function
#End If
