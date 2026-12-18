Attribute VB_Name = "modRdpFile"
Option Explicit

' Import/export of .rdp connection files: the mstsc text format of
' "key:type:value" lines, written as UTF-16LE with a BOM (ANSI is accepted on
' import).  Only the settings this client actually uses are mapped; everything
' else in the file is ignored, and only keys present in the file are applied.

' The W entry points write UTF-16 into a VB6 string's buffer, which is exactly
' how VB6 stores strings; the A entry points would write ANSI bytes into a
' Unicode buffer and return mojibake.

' ------------------------------------------------------------------ dialogs

'================================================
' PickRdpOpen
'================================================
Public Function PickRdpOpen(ByVal owner As Long) As String
    Dim ofn  As OPENFILENAMEW
    Dim buf  As String
    Dim filt As String
    buf = String$(1024, vbNullChar)
    filt = "RDP files (*.rdp)" & vbNullChar & "*.rdp" & vbNullChar & _
           "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    With ofn
        .lStructSize = Len(ofn)
        .hwndOwner = owner
        .lpstrFilter = StrPtr(filt)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(buf)
        .nMaxFile = Len(buf)
        .lpstrTitle = StrPtr("Import .rdp")
        .lpstrDefExt = StrPtr("rdp")
        .flags = OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST
    End With
    If GetOpenFileNameW(ofn) = 0 Then Exit Function
    PickRdpOpen = FileFromBuffer(buf)
End Function

'================================================
' PickRdpSave
'================================================
Public Function PickRdpSave(ByVal owner As Long, ByVal defaultName As String) As String
    Dim ofn  As OPENFILENAMEW
    Dim buf  As String
    Dim filt As String
    buf = String$(1024, vbNullChar)
    If Len(defaultName) > 0 Then Mid$(buf, 1, Len(defaultName)) = defaultName
    filt = "RDP files (*.rdp)" & vbNullChar & "*.rdp" & vbNullChar & _
           "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    With ofn
        .lStructSize = Len(ofn)
        .hwndOwner = owner
        .lpstrFilter = StrPtr(filt)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(buf)
        .nMaxFile = Len(buf)
        .lpstrTitle = StrPtr("Export .rdp")
        .lpstrDefExt = StrPtr("rdp")
        .flags = OFN_EXPLORER Or OFN_OVERWRITEPROMPT Or OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST
    End With
    If GetSaveFileNameW(ofn) = 0 Then Exit Function
    PickRdpSave = FileFromBuffer(buf)
End Function

'================================================
' FileFromBuffer
'================================================
Private Function FileFromBuffer(ByVal buf As String) As String
    Dim p As Long
    p = InStr(buf, vbNullChar)
    If p > 1 Then FileFromBuffer = Left$(buf, p - 1)
End Function

' ------------------------------------------------------------------ import

'================================================
' RdpFileLoad
'================================================
Public Function RdpFileLoad(ByVal path As String, ByRef errText As String) As Boolean
    Dim b()         As Byte
    Dim text        As String
    Dim lines()     As String
    Dim i           As Long
    Dim line        As String
    Dim p           As Long
    Dim key         As String
    Dim typ         As String
    Dim value       As String
    Dim s           As String
    Dim n           As Long
    Dim haveAddress As Boolean
    errText = ""
    If Not ReadAllBytes(path, b) Then
        errText = "Cannot read " & path
        Exit Function
    End If
    ' Per-file options start from their defaults so values from a previously
    ' imported file cannot leak into this one.
    gAltHost = ""
    gAltPort = 0
    gPromptCreds = True
    gVerifyCert = True
    gAutoReconnect = True
    gSharedFolder = ""
    gFullScreen = False
    gAltShell = ""
    gShellDir = ""
    gPerfWallpaper = True
    gPerfDrag = True
    gPerfAnims = True
    gPerfThemes = True
    gPerfCursor = True
    gPerfSmooth = True
    gPerfComposition = True
    gConnType = 6
    gNetworkAutoDetect = True
    gBandwidthAutoDetect = True
    gCompression = False
    gRdpWinPos = ""
    If ArrayLen(b) >= 2 Then
        If b(0) = &HFF And b(1) = &HFE Then
            text = FromUtf16Bytes(b, 2, ArrayLen(b) - 2)
        Else
            text = ToAscii(b, 0, ArrayLen(b))
        End If
    End If
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        line = Replace(lines(i), vbCr, "")
        If Len(Trim$(line)) > 0 Then
            p = InStr(line, ":")
            If p > 1 Then
                key = LCase$(Trim$(Left$(line, p - 1)))
                value = Mid$(line, p + 1)
                typ = ""
                p = InStr(value, ":")
                If p > 0 Then
                    typ = LCase$(Trim$(Left$(value, p - 1)))
                    value = Mid$(value, p + 1)
                End If
                Select Case key
                    Case "full address"
                        ParseEndpoint value
                        haveAddress = (Len(gHost) > 0)
                    Case "alternate full address"
                        ParseAltEndpoint value
                    Case "username"
                        gUser = value
                    Case "domain"
                        gDomain = value
                    Case "desktopwidth"
                        n = CLng(Val(value))
                        If n >= 640 Then gWidth = n
                    Case "desktopheight"
                        n = CLng(Val(value))
                        If n >= 480 Then gHeight = n
                    Case "session bpp"
                        n = CLng(Val(value))
                        If n = 16 Or n = 24 Or n = 32 Then gBpp = n
                    Case "screen mode id"
                        gFullScreen = (Val(value) = 2)
                    Case "dynamic resolution"
                        gResizeRemote = (Val(value) <> 0)
                    Case "enablecredsspsupport"
                        gEnableNla = (Val(value) <> 0)
                    Case "authentication level"
                        ' 0 = connect without checking; 1..3 require validation
                        ' (untrusted certificates are shown for explicit trust
                        ' in the GUI, or rejected by non-interactive probes).
                        gVerifyCert = (Val(value) <> 0)
                    Case "autoreconnection enabled"
                        gAutoReconnect = (Val(value) <> 0)
                    Case "drivestoredirect"
                        ' Our shared folder is a single local path; accept the
                        ' standard s:<path> form and ignore list separators.
                        gSharedFolder = Trim$(value)
                        If Right$(gSharedFolder, 1) = ";" Then
                            gSharedFolder = Trim$(Left$(gSharedFolder, Len(gSharedFolder) - 1))
                        End If
                    Case "winposstr"
                        gRdpWinPos = value
                    Case "connection type"
                        n = CLng(Val(value))
                        If n >= 1 And n <= 7 Then gConnType = n
                    Case "networkautodetect"
                        gNetworkAutoDetect = (Val(value) <> 0)
                    Case "bandwidthautodetect"
                        gBandwidthAutoDetect = (Val(value) <> 0)
                    Case "compression"
                        gCompression = (Val(value) <> 0)
                    Case "alternate shell"
                        gAltShell = value
                    Case "shell working directory"
                        gShellDir = value
                    Case "prompt for credentials"
                        gPromptCreds = (Val(value) <> 0)
                    Case "disable wallpaper"
                        gPerfWallpaper = (Val(value) = 0)
                    Case "disable full window drag"
                        gPerfDrag = (Val(value) = 0)
                    Case "disable menu anims"
                        gPerfAnims = (Val(value) = 0)
                    Case "disable themes"
                        gPerfThemes = (Val(value) = 0)
                    Case "disable cursor setting"
                        gPerfCursor = (Val(value) = 0)
                    Case "allow font smoothing"
                        gPerfSmooth = (Val(value) <> 0)
                    Case "allow desktop composition"
                        gPerfComposition = (Val(value) <> 0)
                    Case "audiomode"
                        gAudioOut = (Val(value) = 0)
                    Case "redirectclipboard"
                        ' .rdp cannot express the per-type choices; 0 disables
                        ' the clipboard, 1 leaves the current options alone.
                        If Val(value) = 0 Then
                            gClipText = False
                            gClipBitmap = False
                            gClipFiles = False
                        End If
                    Case "password 51"
                        If typ = "b" Then
                            s = UnprotectText(value)
                            If Len(s) > 0 Then gPassword = s
                        End If
                End Select
            End If
        End If
    Next i
    If Not haveAddress Then
        errText = "No 'full address' in this .rdp file."
        Exit Function
    End If
    RdpFileLoad = True
End Function

' Parses "host" or "host:port" into gAltHost/gAltPort without touching gHost.

'================================================
' ParseAltEndpoint
'================================================
Private Sub ParseAltEndpoint(ByVal text As String)
    Dim p As Long
    Dim v As Long
    gAltHost = Trim$(text)
    p = InStrRev(gAltHost, ":")
    If p > 0 Then
        v = CLng(Val(Mid$(gAltHost, p + 1)))
        If v > 0 And v <= 65535 Then gAltPort = v
        gAltHost = Trim$(Left$(gAltHost, p - 1))
    End If
    If gAltPort <= 0 Or gAltPort > 65535 Then gAltPort = 3389
End Sub

'================================================
' ReadAllBytes
'================================================
Private Function ReadAllBytes(ByVal path As String, ByRef b() As Byte) As Boolean
    Dim lo As Long
    b = ReadAllBytesW(path)
    On Error Resume Next
    lo = UBound(b)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    ReadAllBytes = (lo >= 0)
End Function

' ------------------------------------------------------------------ export

' Writes the globals as a UTF-16LE .rdp file with a BOM, the form mstsc uses.
' The password is deliberately not exported: the blob is machine/user bound and
' writing a secret into a user-chosen file is a different risk from the INI.

'================================================
' RdpFileSave
'================================================
Public Function RdpFileSave(ByVal path As String, ByRef errText As String) As Boolean
    Dim s          As String
    Dim b()        As Byte
    Dim out()      As Byte
    Dim i          As Long
    Dim n          As Long
    Dim screenMode As String
    Dim audioMode  As String
    Dim authLevel  As String
    errText = ""
    s = ""
    s = s & "full address:s:" & TargetAddress() & vbCrLf
    If Len(gAltHost) > 0 Then
        s = s & "alternate full address:s:" & gAltHost & ":" & gAltPort & vbCrLf
    End If
    s = s & "username:s:" & gUser & vbCrLf
    s = s & "domain:s:" & gDomain & vbCrLf
    s = s & "prompt for credentials:i:" & Bool01(gPromptCreds) & vbCrLf
    If gFullScreen Then
        screenMode = "2"
    Else
        screenMode = "1"
    End If
    s = s & "screen mode id:i:" & screenMode & vbCrLf
    s = s & "desktopwidth:i:" & gWidth & vbCrLf
    s = s & "desktopheight:i:" & gHeight & vbCrLf
    s = s & "session bpp:i:" & gBpp & vbCrLf
    s = s & "dynamic resolution:i:" & Bool01(gResizeRemote) & vbCrLf
    s = s & "connection type:i:" & ConnTypeByte() & vbCrLf
    s = s & "networkautodetect:i:" & Bool01(gNetworkAutoDetect) & vbCrLf
    s = s & "bandwidthautodetect:i:" & Bool01(gBandwidthAutoDetect) & vbCrLf
    s = s & "compression:i:" & Bool01(gCompression) & vbCrLf
    If Len(gRdpWinPos) > 0 Then s = s & "winposstr:s:" & gRdpWinPos & vbCrLf
    s = s & "alternate shell:s:" & gAltShell & vbCrLf
    s = s & "shell working directory:s:" & gShellDir & vbCrLf
    s = s & "disable wallpaper:i:" & Bool01(Not gPerfWallpaper) & vbCrLf
    s = s & "disable full window drag:i:" & Bool01(Not gPerfDrag) & vbCrLf
    s = s & "disable menu anims:i:" & Bool01(Not gPerfAnims) & vbCrLf
    s = s & "disable themes:i:" & Bool01(Not gPerfThemes) & vbCrLf
    s = s & "disable cursor setting:i:" & Bool01(Not gPerfCursor) & vbCrLf
    s = s & "allow font smoothing:i:" & Bool01(gPerfSmooth) & vbCrLf
    s = s & "allow desktop composition:i:" & Bool01(gPerfComposition) & vbCrLf
    If gClipText Or gClipBitmap Or gClipFiles Then
        s = s & "redirectclipboard:i:1" & vbCrLf
    Else
        s = s & "redirectclipboard:i:0" & vbCrLf
    End If
    If gAudioOut Then
        audioMode = "0"
    Else
        audioMode = "2"
    End If
    s = s & "audiomode:i:" & audioMode & vbCrLf
    ' Level 2 asks the user before accepting an untrusted certificate; level 0
    ' is the explicit opt-out of verification.
    If gVerifyCert Then
        authLevel = "2"
    Else
        authLevel = "0"
    End If
    s = s & "authentication level:i:" & authLevel & vbCrLf
    s = s & "enablecredsspsupport:i:" & Bool01(gEnableNla) & vbCrLf
    s = s & "autoreconnection enabled:i:" & Bool01(gAutoReconnect) & vbCrLf
    If Len(gSharedFolder) > 0 Then
        s = s & "drivestoredirect:s:" & gSharedFolder & vbCrLf
    End If
    s = s & "redirectprinters:i:0" & vbCrLf
    b = Utf16LeBytes(s)
    n = ArrayLen(b)
    out = NewBytes(n + 2)
    out(0) = &HFF
    out(1) = &HFE
    For i = 0 To n - 1
        out(2 + i) = b(i)
    Next i
    If Not WriteAllBytesW(path, out) Then
        errText = "cannot write " & path
        Exit Function
    End If
    RdpFileSave = True
End Function
