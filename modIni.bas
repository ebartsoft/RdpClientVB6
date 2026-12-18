Attribute VB_Name = "modIni"
Option Explicit

' Small INI wrapper for persisted connection settings.  The file lives next to
' the EXE as RdpClientVB6.ini (already ignored by git).  The password is stored
' encrypted with DPAPI (CryptProtectData), so it can only be read back by the
' same Windows user on the same machine.
Private mIniCheckedPath As String

'================================================
' IniPath
'================================================
Public Function IniPath() As String
    IniPath = ExeDirW() & "\RdpClientVB6.ini"
End Function

' The profile APIs write Unicode only to a file that starts with a BOM.  Older
' builds produced an ANSI INI, so convert it once per process (values such as a
' working directory can contain non-ASCII text).

'================================================
' EnsureIniUnicode
'================================================
Private Sub EnsureIniUnicode(ByVal path As String)
    Dim b() As Byte
    Dim lo  As Long
    If mIniCheckedPath = path Then Exit Sub
    mIniCheckedPath = path
    If Not FsExistsW(path) Or FsSizeW(path) <= 0 Then
        WriteTextW path, ""
        Exit Sub
    End If
    b = ReadAllBytesW(path)
    On Error Resume Next
    lo = UBound(b)
    If Err.Number <> 0 Then
        Err.Clear
        WriteTextW path, ""
        Exit Sub
    End If
    On Error GoTo 0
    If lo >= 1 Then
        If b(0) = &HFF And b(1) = &HFE Then Exit Sub
    End If
    WriteTextW path, AnsiBytesToStrW(b)
End Sub

'================================================
' IniRead
'================================================
Public Function IniRead(ByVal section As String, ByVal key As String, ByVal defaultValue As String) As String
    IniRead = IniReadFile(IniPath(), section, key, defaultValue)
End Function

'================================================
' IniWrite
'================================================
Public Function IniWrite(ByVal section As String, ByVal key As String, ByVal value As String) As Boolean
    IniWrite = IniWriteFile(IniPath(), section, key, value)
End Function

'================================================
' IniReadFile
'================================================
Public Function IniReadFile(ByVal path As String, ByVal section As String, ByVal key As String, ByVal defaultValue As String) As String
    Dim buf As String
    Dim n   As Long
    EnsureIniUnicode path
    buf = String$(1024, vbNullChar)
    n = WinGetPrivateProfileString(section, key, defaultValue, buf, Len(buf), path)
    If n <= 0 Then
        IniReadFile = defaultValue
    Else
        IniReadFile = Left$(buf, n)
    End If
End Function

'================================================
' IniWriteFile
'================================================
Public Function IniWriteFile(ByVal path As String, ByVal section As String, ByVal key As String, ByVal value As String) As Boolean
    EnsureIniUnicode path
    IniWriteFile = (WinWritePrivateProfileString(section, key, value, path) <> 0)
End Function

'================================================
' IniDeleteSection
'================================================
Public Function IniDeleteSection(ByVal section As String) As Boolean
    IniDeleteSection = IniDeleteSectionFile(IniPath(), section)
End Function

'================================================
' IniDeleteSectionFile
'================================================
Public Function IniDeleteSectionFile(ByVal path As String, ByVal section As String) As Boolean
    EnsureIniUnicode path
    IniDeleteSectionFile = (WinWritePrivateProfileString(section, vbNullString, vbNullString, path) <> 0)
End Function

' ------------------------------------------------------------------ settings

'================================================
' ConfigLoad
'================================================
Public Sub ConfigLoad()
    Dim v As String
    Dim n As Long
    ' Scripted /gui runs carry their own host, credentials and geometry.
    If gFromCommandLine Then Exit Sub
    v = IniRead("Connection", "Host", "")
    If Len(v) > 0 Then ParseEndpoint v
    n = CLng(Val(IniRead("Connection", "Port", "0")))
    If n > 0 And n <= 65535 Then gPort = n
    v = IniRead("Connection", "User", "")
    If Len(v) > 0 Then gUser = v
    v = IniRead("Connection", "Domain", "")
    If Len(v) > 0 Then gDomain = v
    gPassword = UnprotectText(IniRead("Connection", "Password", ""))
    n = CLng(Val(IniRead("Connection", "Width", "0")))
    If n >= 640 Then gWidth = n
    n = CLng(Val(IniRead("Connection", "Height", "0")))
    If n >= 480 Then gHeight = n
    n = CLng(Val(IniRead("Connection", "ColourDepth", "0")))
    If n = 16 Or n = 24 Or n = 32 Then gBpp = n
    n = CLng(Val(IniRead("Connection", "Timeout", "0")))
    If n > 0 And n <= 600 Then gConnectTimeout = n
    gClipText = (IniRead("Clipboard", "Text", "1") <> "0")
    gClipBitmap = (IniRead("Clipboard", "Bitmap", "1") <> "0")
    gClipFiles = (IniRead("Clipboard", "Files", "1") <> "0")
    gFullScreen = (IniRead("View", "FullScreen", "0") <> "0")
    gResizeRemote = (IniRead("View", "ResizeRemote", "1") <> "0")
    gPromptCreds = (IniRead("Connection", "PromptCreds", "1") <> "0")
    gEnableNla = (IniRead("Connection", "EnableNla", "1") <> "0")
    gVerifyCert = (IniRead("Connection", "VerifyCert", "1") <> "0")
    gAutoReconnect = (IniRead("Connection", "AutoReconnect", "1") <> "0")
    gSharedFolder = IniRead("Connection", "SharedFolder", "")
    v = IniRead("Connection", "AlternateHost", "")
    If Len(v) > 0 Then
        gAltHost = v
        n = CLng(Val(IniRead("Connection", "AlternatePort", "0")))
        If n > 0 And n <= 65535 Then gAltPort = n
    End If
    n = CLng(Val(IniRead("Connection", "ConnType", "0")))
    If n >= 1 And n <= 7 Then gConnType = n
    gNetworkAutoDetect = (IniRead("Connection", "NetworkAutoDetect", "1") <> "0")
    gBandwidthAutoDetect = (IniRead("Connection", "BandwidthAutoDetect", "1") <> "0")
    gCompression = (IniRead("Connection", "Compression", "0") <> "0")
    gAltShell = IniRead("Connection", "AltShell", "")
    gShellDir = IniRead("Connection", "ShellDir", "")
    gPerfWallpaper = (IniRead("Experience", "Wallpaper", "1") <> "0")
    gPerfDrag = (IniRead("Experience", "Drag", "1") <> "0")
    gPerfAnims = (IniRead("Experience", "Anims", "1") <> "0")
    gPerfThemes = (IniRead("Experience", "Themes", "1") <> "0")
    gPerfCursor = (IniRead("Experience", "Cursor", "1") <> "0")
    gPerfSmooth = (IniRead("Experience", "Smooth", "1") <> "0")
    gPerfComposition = (IniRead("Experience", "Composition", "1") <> "0")
    gAudioOut = (IniRead("Audio", "Output", "1") <> "0")
    gClipPullMaxMB = CLng(Val(IniRead("Clipboard", "PullMaxMB", "512")))
    If Len(DbgEnv("RDP_CLIP_PULL_MAX_MB")) > 0 Then
        gClipPullMaxMB = CLng(Val(DbgEnv("RDP_CLIP_PULL_MAX_MB")))
    End If
    If gClipPullMaxMB < 0 Then gClipPullMaxMB = 512
    If gWidth <= 0 Then gWidth = 1024
    If gHeight <= 0 Then gHeight = 768
    If gBpp <= 0 Then gBpp = 32
    If Len(gDomain) = 0 Then gDomain = "."
End Sub

'================================================
' ConfigSave
'================================================
Public Sub ConfigSave()
    If Len(gHost) = 0 Then Exit Sub
    IniWrite "Connection", "Host", gHost
    IniWrite "Connection", "Port", CStr(gPort)
    IniWrite "Connection", "User", gUser
    IniWrite "Connection", "Domain", gDomain
    IniWrite "Connection", "Width", CStr(gWidth)
    IniWrite "Connection", "Height", CStr(gHeight)
    IniWrite "Connection", "ColourDepth", CStr(gBpp)
    IniWrite "Connection", "Timeout", CStr(gConnectTimeout)
    If Len(gPassword) > 0 Then
        IniWrite "Connection", "Password", ProtectText(gPassword)
    Else
        IniWrite "Connection", "Password", ""
    End If
    IniWrite "Clipboard", "Text", Bool01(gClipText)
    IniWrite "Clipboard", "Bitmap", Bool01(gClipBitmap)
    IniWrite "Clipboard", "Files", Bool01(gClipFiles)
    IniWrite "View", "FullScreen", Bool01(gFullScreen)
    IniWrite "View", "ResizeRemote", Bool01(gResizeRemote)
    IniWrite "Connection", "PromptCreds", Bool01(gPromptCreds)
    IniWrite "Connection", "EnableNla", Bool01(gEnableNla)
    IniWrite "Connection", "VerifyCert", Bool01(gVerifyCert)
    IniWrite "Connection", "AutoReconnect", Bool01(gAutoReconnect)
    IniWrite "Connection", "SharedFolder", gSharedFolder
    IniWrite "Connection", "AlternateHost", gAltHost
    IniWrite "Connection", "AlternatePort", CStr(gAltPort)
    IniWrite "Connection", "ConnType", CStr(gConnType)
    IniWrite "Connection", "NetworkAutoDetect", Bool01(gNetworkAutoDetect)
    IniWrite "Connection", "BandwidthAutoDetect", Bool01(gBandwidthAutoDetect)
    IniWrite "Connection", "Compression", Bool01(gCompression)
    IniWrite "Connection", "AltShell", gAltShell
    IniWrite "Connection", "ShellDir", gShellDir
    IniWrite "Experience", "Wallpaper", Bool01(gPerfWallpaper)
    IniWrite "Experience", "Drag", Bool01(gPerfDrag)
    IniWrite "Experience", "Anims", Bool01(gPerfAnims)
    IniWrite "Experience", "Themes", Bool01(gPerfThemes)
    IniWrite "Experience", "Cursor", Bool01(gPerfCursor)
    IniWrite "Experience", "Smooth", Bool01(gPerfSmooth)
    IniWrite "Experience", "Composition", Bool01(gPerfComposition)
    IniWrite "Audio", "Output", Bool01(gAudioOut)
    IniWrite "Clipboard", "PullMaxMB", CStr(gClipPullMaxMB)
End Sub

' ------------------------------------------------------------------ secrets

' DPAPI round trip for the saved password.  The INI holds hex text; the
' plaintext never leaves the process in a readable form.  Decryption fails
' (returns "") when the INI is copied to another user or machine, in which
' case the connect dialog simply starts with an empty password.

'================================================
' ProtectText
'================================================
Public Function ProtectText(ByVal plain As String) As String
    Dim data()  As Byte
    Dim inBlob  As DATA_BLOB
    Dim outBlob As DATA_BLOB
    Dim entropy As DATA_BLOB
    Dim blob()  As Byte
    If Len(plain) = 0 Then Exit Function
    data = Utf16Bytes(plain)
    inBlob.cbData = ArrayLen(data)
    inBlob.pbData = VarPtr(data(0))
    If WinCryptProtectData(inBlob, vbNullString, entropy, 0&, 0&, CRYPTPROTECT_UI_FORBIDDEN, outBlob) = 0 Then Exit Function
    If outBlob.pbData = 0 Or outBlob.cbData <= 0 Then Exit Function
    blob = BlobBytes(outBlob)
    LocalFree outBlob.pbData
    ProtectText = HexEncode(blob)
End Function

'================================================
' UnprotectText
'================================================
Public Function UnprotectText(ByVal hexText As String) As String
    Dim data()  As Byte
    Dim inBlob  As DATA_BLOB
    Dim outBlob As DATA_BLOB
    Dim entropy As DATA_BLOB
    Dim blob()  As Byte
    If Len(hexText) = 0 Then Exit Function
    data = HexDecode(hexText)
    If ArrayLen(data) = 0 Then Exit Function
    inBlob.cbData = ArrayLen(data)
    inBlob.pbData = VarPtr(data(0))
    If CryptUnprotectData(inBlob, 0&, entropy, 0&, 0&, CRYPTPROTECT_UI_FORBIDDEN, outBlob) = 0 Then Exit Function
    If outBlob.pbData = 0 Or outBlob.cbData <= 0 Then Exit Function
    blob = BlobBytes(outBlob)
    LocalFree outBlob.pbData
    UnprotectText = Utf16String(blob)
End Function

'================================================
' BlobBytes
'================================================
Private Function BlobBytes(ByRef b As DATA_BLOB) As Byte()
    Dim out() As Byte
    If b.cbData <= 0 Or b.pbData = 0 Then Exit Function
    out = NewBytes(b.cbData)
    CopyMemory VarPtr(out(0)), b.pbData, b.cbData
    BlobBytes = out
End Function

' UTF-16LE without a terminator, so the password survives non-ANSI characters.

'================================================
' Utf16Bytes
'================================================
Private Function Utf16Bytes(ByVal s As String) As Byte()
    Dim out() As Byte
    Dim i     As Long
    Dim cp    As Long
    out = NewBytes(Len(s) * 2)
    For i = 1 To Len(s)
        cp = AscW(Mid$(s, i, 1)) And &HFFFF&
        out((i - 1) * 2) = cp And &HFF
        out((i - 1) * 2 + 1) = (cp \ &H100&) And &HFF
    Next i
    Utf16Bytes = out
End Function

'================================================
' Utf16String
'================================================
Private Function Utf16String(ByRef b() As Byte) As String
    Dim i  As Long
    Dim cp As Long
    Dim s  As String
    For i = 0 To (ArrayLen(b) \ 2) - 1
        cp = (b(i * 2) And &HFF) + (b(i * 2 + 1) And &HFF) * &H100&
        s = s & ChrW$(cp)
    Next i
    Utf16String = s
End Function
