Attribute VB_Name = "modWin32"
Option Explicit

' Need at least one constant before the structures section (FdSet's array bound).
Public Const FD_SETSIZE As Long = 64
' ================================================================== constants
' Raster ops / stretch modes.
Public Const SRCCOPY As Long = &HCC0020
Public Const COLORONCOLOR As Long = 3
Public Const DIB_RGB_COLORS As Long = 0
Public Const PW_CLIENTONLY As Long = 1
' File system (W APIs).
Public Const INVALID_HANDLE_VALUE As Long = -1
Public Const INVALID_FILE_ATTRIBUTES As Long = -1
Public Const GENERIC_READ As Long = &H80000000
Public Const GENERIC_WRITE As Long = &H40000000
Public Const FILE_APPEND_DATA As Long = 4
Public Const FILE_SHARE_READ As Long = 1
Public Const FILE_SHARE_WRITE As Long = 2
Public Const FILE_SHARE_DELETE As Long = 4
Public Const OPEN_EXISTING As Long = 3
Public Const OPEN_ALWAYS As Long = 4
Public Const CREATE_ALWAYS As Long = 2
Public Const CREATE_NEW As Long = 1
Public Const TRUNCATE_EXISTING As Long = 5
Public Const FILE_ATTRIBUTE_NORMAL As Long = &H80&
Public Const FILE_DIRECTORY_FILE As Long = &H1&
Public Const FILE_DELETE_ON_CLOSE As Long = &H1000&
Public Const FILE_SUPERSEDE As Long = 0
Public Const FILE_OPEN As Long = 1
Public Const FILE_CREATE As Long = 2
Public Const FILE_OPEN_IF As Long = 3
Public Const FILE_OVERWRITE As Long = 4
Public Const FILE_OVERWRITE_IF As Long = 5
Public Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Public Const FILE_BEGIN As Long = 0
Public Const FILE_CURRENT As Long = 1
Public Const FILE_END As Long = 2
Public Const MOVEFILE_REPLACE_EXISTING As Long = &H1&
Public Const BIF_RETURNONLYFSDIRS As Long = &H1&
Public Const BIF_EDITBOX As Long = &H10&
Public Const BIF_NEWDIALOGSTYLE As Long = &H40&
Public Const CP_ACP As Long = 0
' Window styles and positioning.
Public Const GWL_WNDPROC As Long = -4
Public Const GWL_STYLE As Long = -16
Public Const WS_CAPTION As Long = &HC00000
Public Const WS_THICKFRAME As Long = &H40000
Public Const WS_MINIMIZEBOX As Long = &H20000
Public Const WS_MAXIMIZEBOX As Long = &H10000
Public Const WS_POPUP As Long = &H80000000
Public Const SWP_FRAMECHANGED As Long = &H20&
Public Const SWP_NOZORDER As Long = &H4&
Public Const SWP_SHOWWINDOW As Long = &H40&
' Messages / cursor.
Public Const WM_MOUSEWHEEL As Long = &H20A
Public Const WM_SETCURSOR As Long = &H20
Public Const WM_KEYDOWN As Long = &H100
Public Const WM_KEYUP As Long = &H101
Public Const WM_SYSKEYDOWN As Long = &H104
Public Const WM_SYSKEYUP As Long = &H105
Public Const WH_KEYBOARD_LL As Long = 13
Public Const IDC_ARROW As Long = 32512
' Virtual screens.
Public Const SM_XVIRTUALSCREEN As Long = 76
Public Const SM_YVIRTUALSCREEN As Long = 77
Public Const SM_CXVIRTUALSCREEN As Long = 78
Public Const SM_CYVIRTUALSCREEN As Long = 79
Public Const MONITOR_DEFAULTTONEAREST As Long = 2
' Virtual keys.
Public Const VK_F11 As Long = &H7A
Public Const VK_CANCEL As Long = 3
Public Const VK_LWIN As Long = &H5B
Public Const VK_RWIN As Long = &H5C
' Pointer drawing.
Public Const DI_NORMAL As Long = 3
' ================================================================== crypto / SSPI constants
' CryptoAPI providers and algorithms.
Public Const PROV_RSA_AES As Long = 24
Public Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Public Const CRYPT_SILENT As Long = &H40&
Public Const CALG_SHA_256 As Long = &H800C&
Public Const CALG_SHA_384 As Long = &H800D&
Public Const CALG_RSA_KEYX As Long = &HA400&
Public Const CALG_MD4 As Long = &H8002&
Public Const CALG_MD5 As Long = &H8003&
Public Const CALG_SHA1 As Long = &H8004&
Public Const PUBLICKEYBLOB As Long = 6
Public Const HP_HASHVAL As Long = 2
' DPAPI.
Public Const CRYPTPROTECT_UI_FORBIDDEN As Long = &H1&
' Certificate encoding / chain policy.
Public Const X509_ASN_ENCODING As Long = 1
Public Const PKCS_7_ASN_ENCODING As Long = &H10000
Public Const CERT_CHAIN_POLICY_SSL As Long = 4
Public Const AUTHTYPE_SERVER As Long = 2
' SSPI credential / context flags.
Public Const SECPKG_CRED_OUTBOUND As Long = 2
Public Const SECURITY_NATIVE_DREP As Long = &H10&
Public Const SEC_WINNT_AUTH_IDENTITY_ANSI As Long = 1
Public Const ISC_REQ_REPLAY_DETECT As Long = &H4&
Public Const ISC_REQ_SEQUENCE_DETECT As Long = &H8&
Public Const ISC_REQ_CONFIDENTIALITY As Long = &H10&
Public Const ISC_REQ_INTEGRITY As Long = &H10000
Public Const ISC_REQ_CONNECTION As Long = &H800&
Public Const ISC_REQ_EXTENDED_ERROR As Long = &H4000&
Public Const ISC_REQ_STREAM As Long = &H8000&
Public Const ISC_REQ_ALLOCATE_MEMORY As Long = &H100&
Public Const ISC_REQ_MANUAL_CRED_VALIDATION As Long = &H80000
' SSPI status codes.
Public Const SEC_E_OK As Long = 0
Public Const SEC_I_CONTINUE_NEEDED As Long = &H90312
Public Const SEC_E_INCOMPLETE_MESSAGE As Long = &H80090318
Public Const SEC_E_INVALID_TOKEN As Long = &H80090308
Public Const SEC_I_CONTEXT_EXPIRED As Long = &H90317
' SSPI buffer types / attributes.
Public Const SECBUFFER_EMPTY As Long = 0
Public Const SECBUFFER_DATA As Long = 1
Public Const SECBUFFER_TOKEN As Long = 2
Public Const SECBUFFER_EXTRA As Long = 5
Public Const SECBUFFER_STREAM_HEADER As Long = 7
Public Const SECBUFFER_STREAM_TRAILER As Long = 6
Public Const SECBUFFER_CHANNEL_BINDINGS As Long = 14
Public Const SECPKG_ATTR_SIZES As Long = 0
Public Const SECPKG_ATTR_STREAM_SIZES As Long = 4
Public Const SECPKG_ATTR_SESSION_KEY As Long = 9
Public Const SECPKG_ATTR_REMOTE_CERT_CONTEXT As Long = &H53&
' Schannel credential flags.
Public Const SCH_CRED_MANUAL_CRED_VALIDATION As Long = &H8&
Public Const SCH_CRED_NO_SERVERNAME_CHECK As Long = &H4&
Public Const SCHANNEL_CRED_VERSION As Long = 4&
' ================================================================== winsock constants
Public Const WS_VERSION_REQD As Long = &H202&
Public Const AF_INET As Long = 2
Public Const SOCK_STREAM As Long = 1
Public Const IPPROTO_TCP As Long = 6
Public Const INVALID_SOCKET As Long = -1
Public Const FIONBIO As Long = &H8004667E
Public Const SO_ERROR As Long = &H1007&
Public Const SO_KEEPALIVE As Long = &H8&
Public Const SIO_KEEPALIVE_VALS As Long = &H98000004
Public Const SOL_SOCKET As Long = &HFFFF&
' ================================================================== wave / dialog constants
Public Const WAVE_FORMAT_PCM As Long = 1
Public Const WHDR_DONE As Long = &H1&
Public Const WAVE_MAPPER As Long = -1&
Public Const OFN_OVERWRITEPROMPT As Long = &H2&
Public Const OFN_HIDEREADONLY As Long = &H4&
Public Const OFN_PATHMUSTEXIST As Long = &H800&
Public Const OFN_FILEMUSTEXIST As Long = &H1000&
Public Const OFN_EXPLORER As Long = &H80000
' Clipboard formats / flags.
Public Const CF_TEXT As Long = 1
Public Const CF_UNICODETEXT As Long = 13
Public Const GMEM_MOVEABLE As Long = &H2&
Public Const GMEM_ZEROINIT As Long = &H40&
Public Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10&
' ================================================================== structures
Public Type RECT
    Left   As Long
    Top    As Long
    Right  As Long
    Bottom As Long
End Type
Public Type BITMAPINFOHEADER
    biSize          As Long
    biWidth         As Long
    biHeight        As Long
    biPlanes        As Integer
    biBitCount      As Integer
    biCompression   As Long
    biSizeImage     As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed       As Long
    biClrImportant  As Long
End Type
Public Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
    bmiColors As Long
End Type
Public Type MONITORINFO
    cbSize    As Long
    rcMonitor As RECT
    rcWork    As RECT
    dwFlags   As Long
End Type
Public Type ICONINFO
    fIcon    As Long
    xHotspot As Long
    yHotspot As Long
    hbmMask  As Long
    hbmColor As Long
End Type
' FILETIME (GetSystemTimeAsFileTime).
Public Type FileTimeType
    dwLowDateTime  As Long
    dwHighDateTime As Long
End Type
Public Type BROWSEINFOW
    hwndOwner      As Long
    pidlRoot       As Long
    pszDisplayName As Long
    lpszTitle      As Long
    ulFlags        As Long
    lpfn           As Long
    lParam         As Long
    iImage         As Long
End Type
' 64-bit file offsets/sizes for the W file APIs.
Public Type LARGE_INTEGER
    LowPart  As Long
    HighPart As Long
End Type
' WIN32_FILE_ATTRIBUTE_DATA (GetFileAttributesExW): 36 bytes, all DWORDs.
Public Type WIN32_FILE_ATTRIBUTE_DATA
    dwFileAttributes   As Long
    ftCreationTimeLo   As Long
    ftCreationTimeHi   As Long
    ftLastAccessTimeLo As Long
    ftLastAccessTimeHi As Long
    ftLastWriteTimeLo  As Long
    ftLastWriteTimeHi  As Long
    nFileSizeHigh      As Long
    nFileSizeLow       As Long
End Type
' WIN32_FIND_DATAW (FindFirstFileW): 592 bytes, name at +44 (520 bytes).
Public Type WIN32_FIND_DATAW
    dwFileAttributes            As Long
    ftCreationTimeLo            As Long
    ftCreationTimeHi            As Long
    ftLastAccessTimeLo          As Long
    ftLastAccessTimeHi          As Long
    ftLastWriteTimeLo           As Long
    ftLastWriteTimeHi           As Long
    nFileSizeHigh               As Long
    nFileSizeLow                As Long
    dwReserved0                 As Long
    dwReserved1                 As Long
    cFileName(0 To 519)         As Byte
    cAlternateFileName(0 To 27) As Byte
End Type
' SSPI handles, buffers and context structures.
Public Type SecHandle
    dwLower As Long
    dwUpper As Long
End Type
Public Type TimeStamp
    LowPart  As Long
    HighPart As Long
End Type
Public Type SecBuffer
    cbBuffer   As Long
    BufferType As Long
    pvBuffer   As Long
End Type
Public Type SecBufferDesc
    ulVersion As Long
    cBuffers  As Long
    pBuffers  As Long
End Type
Public Type SecWinntAuthIdentity
    User           As Long
    UserLength     As Long
    Domain         As Long
    DomainLength   As Long
    Password       As Long
    PasswordLength As Long
    Flags          As Long
End Type
Public Type SecPkgContext_Sizes
    cbMaxToken        As Long
    cbSecurityTrailer As Long
    cbBlockSize       As Long
    cbMaxSignature    As Long
End Type
Public Type SecPkgContext_SessionKey
    SessionKeyLength As Integer
    SessionKey       As Long
End Type
Public Type SecPkgContext_StreamSizes
    cbHeader         As Long
    cbTrailer        As Long
    cbMaximumMessage As Long
    cBuffers         As Long
    cbBlockSize      As Long
End Type
Public Type SCHANNEL_CRED
    dwVersion               As Long
    cCreds                  As Long
    paCred                  As Long
    hRootStore              As Long
    cMappers                As Long
    aphMappers              As Long
    cSupportedAlgs          As Long
    palgSupportedAlgs       As Long
    grbitEnabledProtocols   As Long
    dwMinimumCipherStrength As Long
    dwMaximumCipherStrength As Long
    dwSessionLifetime       As Long
    dwFlags                 As Long
    dwCredFormat            As Long
End Type
' Certificate chain / SSL policy structures.
Public Type CERT_USAGE_MATCH
    dwType               As Long
    cUsageIdentifier     As Long
    rgpszUsageIdentifier As Long
End Type
Public Type CERT_CHAIN_PARA
    cbSize         As Long
    RequestedUsage As CERT_USAGE_MATCH
End Type
Public Type CERT_CHAIN_POLICY_PARA
    cbSize            As Long
    dwFlags           As Long
    pvExtraPolicyPara As Long
End Type
Public Type CERT_CHAIN_POLICY_STATUS
    cbSize              As Long
    dwError             As Long
    lChainIndex         As Long
    lElementIndex       As Long
    pvExtraPolicyStatus As Long
End Type
Public Type SSL_EXTRA_CERT_CHAIN_POLICY_PTR
    cbSize         As Long
    dwAuthType     As Long
    fdwChecks      As Long
    pwszServerName As Long
End Type
' DPAPI input/output block.
Public Type DATA_BLOB
    cbData As Long
    pbData As Long
End Type
' Winsock.
Public Type WSADATA
    wVersion       As Integer
    wHighVersion   As Integer
    szDescription  As String * 257
    szSystemStatus As String * 129
    iMaxSockets    As Integer
    iMaxUdpDg      As Integer
    lpVendorInfo   As Long
End Type
Public Type SockAddrIn
    sin_family       As Integer
    sin_port         As Integer
    sin_addr         As Long
    sin_zero(0 To 7) As Byte
End Type
Public Type FdSet
    fd_count                      As Long
    fd_array(0 To FD_SETSIZE - 1) As Long
End Type
Public Type TimeVal
    tv_sec  As Long
    tv_usec As Long
End Type
' Wave output.
Public Type WAVEFORMATEX
    wFormatTag      As Integer
    nChannels       As Integer
    nSamplesPerSec  As Long
    nAvgBytesPerSec As Long
    nBlockAlign     As Integer
    wBitsPerSample  As Integer
    cbSize          As Integer
End Type
Public Type WAVEHDR
    lpData          As Long
    dwBufferLength  As Long
    dwBytesRecorded As Long
    dwUser          As Long
    dwFlags         As Long
    dwLoops         As Long
    lpNext          As Long
    reserved        As Long
End Type
' Common file dialog (Unicode).
Public Type OPENFILENAMEW
    lStructSize       As Long
    hwndOwner         As Long
    hInstance         As Long
    lpstrFilter       As Long
    lpstrCustomFilter As Long
    nMaxCustFilter    As Long
    nFilterIndex      As Long
    lpstrFile         As Long
    nMaxFile          As Long
    lpstrFileTitle    As Long
    nMaxFileTitle     As Long
    lpstrInitialDir   As Long
    lpstrTitle        As Long
    flags             As Long
    nFileOffset       As Integer
    nFileExtension    As Integer
    lpstrDefExt       As Long
    lCustData         As Long
    lpfnHook          As Long
    lpTemplateName    As Long
    pvReserved        As Long
    dwReserved        As Long
    FlagsEx           As Long
End Type
Public Type TCP_KEEPALIVE_VALS
    onoff             As Long
    keepalivetime     As Long
    keepaliveinterval As Long
End Type
Public Type KBDLLHOOKSTRUCT
    vkCode      As Long
    scanCode    As Long
    flags       As Long
    time        As Long
    dwExtraInfo As Long
End Type
' Win32 API surface used by the client: declarations, structures and constants.
'
' Everything here is Public so the modules and forms can call the API by name
' exactly as before.  The project keeps RDP protocol constants in their own
' modules; only Windows API values live here.
'
' Layout: kernel32 (memory, ini, time), user32 (windows, input, clipboard,
' cursor, monitor), gdi32 (bitmaps, DCs), advapi32/secur32/crypt32 (hashing,
' SSPI, DPAPI), ws2_32 (sockets), winmm (wave output), comdlg32 (file dialogs),
' then the structures and constants.
' ================================================================== kernel32
#If NO_TYPELIB Then
Public Declare Function GetTickCount Lib "kernel32.dll" () As Long
Public Declare Function GetLastError Lib "kernel32.dll" () As Long
Public Declare Function QueryPerformanceCounter Lib "kernel32.dll" (ByRef c As Currency) As Long
Public Declare Function QueryPerformanceFrequency Lib "kernel32.dll" (ByRef f As Currency) As Long
' One copy primitive for the whole project (the name every module already uses).
Public Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" (ByVal dest As Long, ByVal src As Long, ByVal count As Long)
Public Declare Sub ZeroMemory Lib "kernel32.dll" Alias "RtlZeroMemory" (ByVal dest As Long, ByVal count As Long)
Public Declare Sub Sleep Lib "kernel32.dll" (ByVal milliseconds As Long)
Public Declare Function GlobalAlloc Lib "kernel32.dll" (ByVal flags As Long, ByVal bytes As Long) As Long
Public Declare Function GlobalLock Lib "kernel32.dll" (ByVal hMem As Long) As Long
Public Declare Function GlobalUnlock Lib "kernel32.dll" (ByVal hMem As Long) As Long
Public Declare Function GlobalSize Lib "kernel32.dll" (ByVal hMem As Long) As Long
Public Declare Function GlobalFree Lib "kernel32.dll" (ByVal hMem As Long) As Long
Public Declare Function LocalFree Lib "kernel32.dll" (ByVal hMem As Long) As Long
' Profile APIs are Unicode.  VB6's ByVal String marshals ANSI, so every string
' parameter is a Long pointer and callers pass StrPtr (same rule as the file
' dialogs below).
Public Declare Function GetPrivateProfileString Lib "kernel32.dll" Alias "GetPrivateProfileStringW" (ByVal lpAppName As Long, ByVal lpKeyName As Long, ByVal lpDefault As Long, ByVal lpReturnedString As Long, ByVal nSize As Long, ByVal lpFileName As Long) As Long
Public Declare Function WritePrivateProfileString Lib "kernel32.dll" Alias "WritePrivateProfileStringW" (ByVal lpAppName As Long, ByVal lpKeyName As Long, ByVal lpString As Long, ByVal lpFileName As Long) As Long
Public Declare Sub GetSystemTimeAsFileTime Lib "kernel32.dll" (ByRef ft As FileTimeType)
' Free space for the staging-directory check.  Currency holds the 64-bit byte
' count (scaled by 10000 as VB sees it).
Public Declare Function GetDiskFreeSpaceEx Lib "kernel32.dll" Alias "GetDiskFreeSpaceExW" (ByVal lpDirectoryName As Long, ByRef lpFreeBytesAvailable As Currency, ByRef lpTotalNumberOfBytes As Currency, ByRef lpTotalNumberOfFreeBytes As Currency) As Long
' ---- Unicode file system / paths / process -------------------------------
' All string parameters are Long pointers (StrPtr); see the marshalling note
' above the profile APIs.
Public Declare Function FindFirstFileW Lib "kernel32.dll" (ByVal lpFileName As Long, ByRef lpFindFileData As WIN32_FIND_DATAW) As Long
Public Declare Function FindNextFileW Lib "kernel32.dll" (ByVal hFindFile As Long, ByRef lpFindFileData As WIN32_FIND_DATAW) As Long
Public Declare Function FindClose Lib "kernel32.dll" (ByVal hFindFile As Long) As Long
Public Declare Function GetFileAttributesW Lib "kernel32.dll" (ByVal lpFileName As Long) As Long
Public Declare Function GetFileAttributesExW Lib "kernel32.dll" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, ByRef lpFileInformation As WIN32_FILE_ATTRIBUTE_DATA) As Long
Public Declare Function CreateFileW Lib "kernel32.dll" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Public Declare Function CloseHandle Lib "kernel32.dll" (ByVal hObject As Long) As Long
Public Declare Function ReadFile Lib "kernel32.dll" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Public Declare Function WriteFile Lib "kernel32.dll" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Public Declare Function GetFileSizeEx Lib "kernel32.dll" (ByVal hFile As Long, ByRef lpFileSize As LARGE_INTEGER) As Long
' SetFilePointerEx takes LARGE_INTEGER by value; VB6 cannot express that with
' a Type, so the 32-bit SetFilePointer is used (files are capped at 2 GB).
Public Declare Function SetFilePointer Lib "kernel32.dll" (ByVal hFile As Long, ByVal lDistanceToMove As Long, ByRef lpDistanceToMoveHigh As Long, ByVal dwMoveMethod As Long) As Long
Public Declare Function CreateDirectoryW Lib "kernel32.dll" (ByVal lpPathName As Long, ByVal lpSecurityAttributes As Long) As Long
Public Declare Function RemoveDirectoryW Lib "kernel32.dll" (ByVal lpPathName As Long) As Long
Public Declare Function DeleteFileW Lib "kernel32.dll" (ByVal lpFileName As Long) As Long
Public Declare Function MoveFileExW Lib "kernel32.dll" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Public Declare Function SetEndOfFile Lib "kernel32.dll" (ByVal hFile As Long) As Long
Public Declare Function SetFileAttributesW Lib "kernel32.dll" (ByVal lpFileName As Long, ByVal dwFileAttributes As Long) As Long
Public Declare Function GetDiskFreeSpaceW Lib "kernel32.dll" (ByVal lpRootPathName As Long, ByRef lpSectorsPerCluster As Long, ByRef lpBytesPerSector As Long, ByRef lpNumberOfFreeClusters As Long, ByRef lpTotalNumberOfClusters As Long) As Long
' Folder picker (used by Advanced's shared-folder Browse button).
Public Declare Function SHBrowseForFolderW Lib "shell32.dll" (ByRef lpbi As BROWSEINFOW) As Long
Public Declare Function SHGetPathFromIDListW Lib "shell32.dll" (ByVal pidl As Long, ByVal pszPath As Long) As Long
Public Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal pv As Long)
Public Declare Function OleInitialize Lib "ole32.dll" (ByVal pvReserved As Long) As Long
Public Declare Sub OleUninitialize Lib "ole32.dll" ()
Public Declare Function OleSetClipboard Lib "ole32.dll" (ByVal pDataObj As Long) As Long
Public Declare Function OleIsCurrentClipboard Lib "ole32.dll" (ByVal pDataObj As Long) As Long
Public Declare Function GetModuleHandleW Lib "kernel32.dll" (ByVal lpModuleName As Long) As Long
Public Declare Function GetModuleFileNameW Lib "kernel32.dll" (ByVal hModule As Long, ByVal lpFilename As Long, ByVal nSize As Long) As Long
Public Declare Function GetTempPathW Lib "kernel32.dll" (ByVal nBufferLength As Long, ByVal lpBuffer As Long) As Long
Public Declare Function GetEnvironmentVariableW Lib "kernel32.dll" (ByVal lpName As Long, ByVal lpBuffer As Long, ByVal nSize As Long) As Long
Public Declare Function GetCommandLineW Lib "kernel32.dll" () As Long
Public Declare Function GetComputerNameW Lib "kernel32.dll" (ByVal lpBuffer As Long, ByRef nSize As Long) As Long
Public Declare Function lstrlenW Lib "kernel32.dll" (ByVal lpString As Long) As Long
Public Declare Function MultiByteToWideChar Lib "kernel32.dll" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
' ================================================================== user32
' Window geometry / styles.
Public Declare Function GetWindowLong Lib "user32.dll" Alias "GetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Public Declare Function SetWindowLong Lib "user32.dll" Alias "SetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function CallWindowProc Lib "user32.dll" Alias "CallWindowProcW" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function SetWindowPos Lib "user32.dll" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As Long
Public Declare Function GetWindowRect Lib "user32.dll" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Public Declare Function GetClientRect Lib "user32.dll" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Public Declare Function GetDC Lib "user32.dll" (ByVal hWnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32.dll" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Public Declare Function SetCapture Lib "user32.dll" (ByVal hWnd As Long) As Long
Public Declare Function ReleaseCapture Lib "user32.dll" () As Long
Public Declare Function GetSystemMetrics Lib "user32.dll" (ByVal nIndex As Long) As Long
Public Declare Function InvalidateRect Lib "user32.dll" (ByVal hWnd As Long, ByRef lpRect As RECT, ByVal bErase As Long) As Long
Public Declare Function UpdateWindow Lib "user32.dll" (ByVal hWnd As Long) As Long
' Menus.
Public Declare Function GetMenu Lib "user32.dll" (ByVal hWnd As Long) As Long
Public Declare Function SetMenu Lib "user32.dll" (ByVal hWnd As Long, ByVal hMenu As Long) As Long
Public Declare Function DrawMenuBar Lib "user32.dll" (ByVal hWnd As Long) As Long
' Monitor geometry.
Public Declare Function MonitorFromWindow Lib "user32.dll" (ByVal hWnd As Long, ByVal dwFlags As Long) As Long
Public Declare Function GetMonitorInfo Lib "user32.dll" Alias "GetMonitorInfoW" (ByVal hMonitor As Long, ByRef lpmi As MONITORINFO) As Long
' Keyboard mapping and cursor.
Public Declare Function MapVirtualKey Lib "user32.dll" Alias "MapVirtualKeyW" (ByVal wCode As Long, ByVal wMapType As Long) As Long
Public Declare Function GetForegroundWindow Lib "user32.dll" () As Long
Public Declare Function SetWindowsHookEx Lib "user32.dll" Alias "SetWindowsHookExW" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hMod As Long, ByVal dwThreadId As Long) As Long
Public Declare Function UnhookWindowsHookEx Lib "user32.dll" (ByVal hhk As Long) As Long
Public Declare Function CallNextHookEx Lib "user32.dll" (ByVal hhk As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function SetCursor Lib "user32.dll" (ByVal hCursor As Long) As Long
Public Declare Function LoadCursor Lib "user32.dll" Alias "LoadCursorW" (ByVal hInstance As Long, ByVal cursorName As Long) As Long
' Screen capture (screenshot / diagnostics).
Public Declare Function PrintWindow Lib "user32.dll" (ByVal hWnd As Long, ByVal hdcBlt As Long, ByVal nFlags As Long) As Long
' Filled rectangles and icon drawing.
Public Declare Function FillRect Lib "user32.dll" (ByVal hdc As Long, ByRef lpRect As RECT, ByVal hbr As Long) As Long
Public Declare Function CreateIconIndirect Lib "user32.dll" (ByRef piconinfo As ICONINFO) As Long
Public Declare Function DestroyIcon Lib "user32.dll" (ByVal hIcon As Long) As Long
Public Declare Function DrawIconEx Lib "user32.dll" (ByVal hdc As Long, ByVal xLeft As Long, ByVal yTop As Long, ByVal hIcon As Long, ByVal cxWidth As Long, ByVal cyWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As Long, ByVal diFlags As Long) As Long
' Clipboard.
Public Declare Function OpenClipboard Lib "user32.dll" (ByVal hWnd As Long) As Long
Public Declare Function CloseClipboard Lib "user32.dll" () As Long
Public Declare Function EmptyClipboard Lib "user32.dll" () As Long
Public Declare Function SetClipboardData Lib "user32.dll" (ByVal wFormat As Long, ByVal hMem As Long) As Long
Public Declare Function GetClipboardData Lib "user32.dll" (ByVal wFormat As Long) As Long
Public Declare Function IsClipboardFormatAvailable Lib "user32.dll" (ByVal wFormat As Long) As Long
Public Declare Function RegisterClipboardFormatW Lib "user32.dll" (ByVal lpszFormat As Long) As Long
Public Declare Function GetClipboardSequenceNumber Lib "user32.dll" () As Long
' ================================================================== gdi32
Public Declare Function StretchDIBits Lib "gdi32.dll" (ByVal hdc As Long, ByVal xDest As Long, ByVal yDest As Long, ByVal dxDest As Long, ByVal dyDest As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dxSrc As Long, ByVal dySrc As Long, ByRef lpBits As Any, ByRef lpBitsInfo As BITMAPINFO, ByVal wUsage As Long, ByVal dwRop As Long) As Long
Public Declare Function SetStretchBltMode Lib "gdi32.dll" (ByVal hdc As Long, ByVal mode As Long) As Long
Public Declare Function StretchBlt Lib "gdi32.dll" (ByVal hdcDest As Long, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, ByVal hDest As Long, ByVal hdcSrc As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal dwRop As Long) As Long
Public Declare Function BitBlt Lib "gdi32.dll" (ByVal hdcDest As Long, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, ByVal hDest As Long, ByVal hdcSrc As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32.dll" (ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleBitmap Lib "gdi32.dll" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Public Declare Function CreateDIBSection Lib "gdi32.dll" (ByVal hdc As Long, ByRef pbmi As BITMAPINFO, ByVal usage As Long, ByRef ppvBits As Long, ByVal hSection As Long, ByVal offset As Long) As Long
Public Declare Function SelectObject Lib "gdi32.dll" (ByVal hdc As Long, ByVal hObject As Long) As Long
Public Declare Function DeleteObject Lib "gdi32.dll" (ByVal hObject As Long) As Long
Public Declare Function DeleteDC Lib "gdi32.dll" (ByVal hdc As Long) As Long
Public Declare Function CreateSolidBrush Lib "gdi32.dll" (ByVal crColor As Long) As Long
Public Declare Function GetDIBits Lib "gdi32.dll" (ByVal hdc As Long, ByVal hbm As Long, ByVal start As Long, ByVal cLines As Long, ByVal lpvBits As Long, ByRef lpbi As BITMAPINFO, ByVal usage As Long) As Long
Public Declare Function CreateBitmap Lib "gdi32.dll" (ByVal width As Long, ByVal height As Long, ByVal planes As Long, ByVal bitsPerPixel As Long, ByRef bits As Any) As Long
' ================================================================== advapi32
Public Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextW" (ByRef phProv As Long, ByVal pszContainer As Long, ByVal pszProvider As Long, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptReleaseContext Lib "advapi32.dll" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptCreateHash Lib "advapi32.dll" (ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, ByVal dwFlags As Long, ByRef phHash As Long) As Long
Public Declare Function CryptHashData Lib "advapi32.dll" (ByVal hHash As Long, ByVal pbData As Long, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptGetHashParam Lib "advapi32.dll" (ByVal hHash As Long, ByVal dwParam As Long, ByVal pbData As Long, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As Long) As Long
Public Declare Function CryptGenRandom Lib "advapi32.dll" (ByVal hProv As Long, ByVal dwLen As Long, ByVal pbBuffer As Long) As Long
Public Declare Function CryptImportKey Lib "advapi32.dll" (ByVal hProv As Long, ByVal pbData As Long, ByVal dwDataLen As Long, ByVal hPubKey As Long, ByVal dwFlags As Long, ByRef phKey As Long) As Long
Public Declare Function CryptEncrypt Lib "advapi32.dll" (ByVal hKey As Long, ByVal hHash As Long, ByVal finalBlock As Long, ByVal dwFlags As Long, ByVal pbData As Long, ByRef pdwDataLen As Long, ByVal dwBufLen As Long) As Long
Public Declare Function CryptDestroyKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
' ================================================================== secur32
Public Declare Function AcquireCredentialsHandle Lib "secur32.dll" Alias "AcquireCredentialsHandleW" (ByVal pszPrincipal As Long, ByVal pszPackage As Long, ByVal fCredentialUse As Long, ByVal pvLogonId As Long, ByVal pAuthData As Long, ByVal pGetKeyFn As Long, ByVal pvGetKeyArgument As Long, ByRef phCredential As SecHandle, ByRef ptsExpiry As TimeStamp) As Long
Public Declare Function FreeCredentialsHandle Lib "secur32.dll" (ByRef phCredential As SecHandle) As Long
Public Declare Function InitializeSecurityContext Lib "secur32.dll" Alias "InitializeSecurityContextW" (ByVal phCredential As Long, ByVal phContext As Long, ByVal pszTargetName As Long, ByVal fContextReq As Long, ByVal Reserved1 As Long, ByVal TargetDataRep As Long, ByVal pInput As Long, ByVal Reserved2 As Long, ByVal phNewContext As Long, ByRef pOutput As SecBufferDesc, ByRef pfContextAttr As Long, ByRef ptsExpiry As TimeStamp) As Long
Public Declare Function DeleteSecurityContext Lib "secur32.dll" (ByVal phContext As Long) As Long
Public Declare Function QueryContextAttributes Lib "secur32.dll" Alias "QueryContextAttributesW" (ByVal phContext As Long, ByVal ulAttribute As Long, ByRef pBuffer As Any) As Long
Public Declare Function FreeContextBuffer Lib "secur32.dll" (ByVal pvContextBuffer As Long) As Long
' One export, two call shapes: modNtlm passes the descriptor ByRef, modSspi
' passes a pointer (it builds the buffers by hand).
Public Declare Function EncryptMessage Lib "secur32.dll" (ByVal phContext As Long, ByVal fQOP As Long, ByRef pMessage As SecBufferDesc, ByVal MessageSeqNo As Long) As Long
Public Declare Function EncryptMessagePtr Lib "secur32.dll" Alias "EncryptMessage" (ByVal phContext As Long, ByVal fQOP As Long, ByVal pMessage As Long, ByVal MessageSeqNo As Long) As Long
Public Declare Function DecryptMessage Lib "secur32.dll" (ByVal phContext As Long, ByRef pMessage As SecBufferDesc, ByVal MessageSeqNo As Long, ByRef pfQOP As Long) As Long
Public Declare Function DecryptMessagePtr Lib "secur32.dll" Alias "DecryptMessage" (ByVal phContext As Long, ByVal pMessage As Long, ByVal MessageSeqNo As Long, ByRef pfQOP As Long) As Long
' ================================================================== crypt32
Public Declare Function CryptProtectData Lib "crypt32.dll" (ByRef pDataIn As DATA_BLOB, ByVal szDataDescr As Long, ByRef pOptionalEntropy As DATA_BLOB, ByVal pvReserved As Long, ByVal pPromptStruct As Long, ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Public Declare Function CryptUnprotectData Lib "crypt32.dll" (ByRef pDataIn As DATA_BLOB, ByVal ppszDataDescr As Long, ByRef pOptionalEntropy As DATA_BLOB, ByVal pvReserved As Long, ByVal pPromptStruct As Long, ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
' Server certificate validation.  Schannel hands the handshake to us with
' manual validation so these CryptoAPI calls decide whether the peer is
' trusted; the SSL policy also checks the hostname (pwszServerName).
Public Declare Function CertCreateCertificateContext Lib "crypt32.dll" (ByVal dwCertEncodingType As Long, ByVal pbCertEncoded As Long, ByVal cbCertEncoded As Long) As Long
Public Declare Function CertFreeCertificateContext Lib "crypt32.dll" (ByVal pCertContext As Long) As Long
Public Declare Function CertGetCertificateChain Lib "crypt32.dll" (ByVal hChainEngine As Long, ByVal pCertContext As Long, ByVal pTime As Long, ByVal hAdditionalStore As Long, ByVal pChainPara As Long, ByVal dwFlags As Long, ByVal pvReserved As Long, ByRef ppChainContext As Long) As Long
Public Declare Function CertFreeCertificateChain Lib "crypt32.dll" (ByVal pChainContext As Long) As Long
Public Declare Function CertVerifyCertificateChainPolicy Lib "crypt32.dll" (ByVal pszPolicyOID As Long, ByVal pChainContext As Long, ByVal pPolicyPara As Long, ByVal pPolicyStatus As Long) As Long
' ================================================================== ws2_32
Public Declare Function WSAStartup Lib "ws2_32.dll" (ByVal wVersionRequested As Long, ByRef lpWSAData As WSADATA) As Long
Public Declare Function WSACleanup Lib "ws2_32.dll" () As Long
Public Declare Function WSAGetLastError Lib "ws2_32.dll" () As Long
Public Declare Function socket Lib "ws2_32.dll" (ByVal af As Long, ByVal s_type As Long, ByVal protocol As Long) As Long
Public Declare Function closesocket Lib "ws2_32.dll" (ByVal s As Long) As Long
Public Declare Function connect Lib "ws2_32.dll" (ByVal s As Long, ByRef name As SockAddrIn, ByVal namelen As Long) As Long
Public Declare Function send Lib "ws2_32.dll" (ByVal s As Long, ByRef buf As Any, ByVal length As Long, ByVal flags As Long) As Long
Public Declare Function recv Lib "ws2_32.dll" (ByVal s As Long, ByRef buf As Any, ByVal length As Long, ByVal flags As Long) As Long
Public Declare Function ws_select Lib "ws2_32.dll" Alias "select" (ByVal nfds As Long, ByRef lpReadfds As Any, ByRef lpWritefds As Any, ByRef lpExceptfds As Any, ByRef lpTimeval As Any) As Long
Public Declare Function inet_addr Lib "ws2_32.dll" (ByVal cp As String) As Long
Public Declare Function ioctlsocket Lib "ws2_32.dll" (ByVal s As Long, ByVal cmd As Long, ByRef argp As Long) As Long
Public Declare Function getsockopt Lib "ws2_32.dll" (ByVal s As Long, ByVal level As Long, ByVal optname As Long, ByRef optval As Long, ByRef optlen As Long) As Long
Public Declare Function setsockopt Lib "ws2_32.dll" (ByVal s As Long, ByVal level As Long, ByVal optname As Long, ByRef optval As Long, ByVal optlen As Long) As Long
Public Declare Function WSAIoctl Lib "ws2_32.dll" (ByVal s As Long, ByVal dwIoControlCode As Long, ByVal lpvInBuffer As Long, ByVal cbInBuffer As Long, ByVal lpvOutBuffer As Long, ByVal cbOutBuffer As Long, ByRef lpcbBytesReturned As Long, ByVal lpOverlapped As Long, ByVal lpCompletionRoutine As Long) As Long
Public Declare Function gethostbyname Lib "ws2_32.dll" (ByVal name As String) As Long
' ================================================================== winmm
Public Declare Function waveOutOpen Lib "winmm.dll" (ByRef phwo As Long, ByVal uDeviceID As Long, ByRef pwfx As WAVEFORMATEX, ByVal dwCallback As Long, ByVal dwInstance As Long, ByVal fdwOpen As Long) As Long
Public Declare Function waveOutPrepareHeader Lib "winmm.dll" (ByVal hwo As Long, ByRef pwh As WAVEHDR, ByVal cbwh As Long) As Long
Public Declare Function waveOutWrite Lib "winmm.dll" (ByVal hwo As Long, ByRef pwh As WAVEHDR, ByVal cbwh As Long) As Long
Public Declare Function waveOutUnprepareHeader Lib "winmm.dll" (ByVal hwo As Long, ByRef pwh As WAVEHDR, ByVal cbwh As Long) As Long
Public Declare Function waveOutReset Lib "winmm.dll" (ByVal hwo As Long) As Long
Public Declare Function waveOutSetVolume Lib "winmm.dll" (ByVal hwo As Long, ByVal dwVolume As Long) As Long
Public Declare Function waveOutClose Lib "winmm.dll" (ByVal hwo As Long) As Long
' ================================================================== comdlg32
Public Declare Function GetOpenFileNameW Lib "comdlg32.dll" Alias "GetOpenFileNameW" (ByRef p As OPENFILENAMEW) As Long
Public Declare Function GetSaveFileNameW Lib "comdlg32.dll" Alias "GetSaveFileNameW" (ByRef p As OPENFILENAMEW) As Long
#End If

' ================================================================== W API wrappers
' The type library exposes W-string parameters as ByRef String.  The
' NO_TYPELIB fallback keeps the Long-pointer Declares, so these wrappers isolate
' the StrPtr difference and give both builds the same call sites.

'================================================
' WinGetPrivateProfileString
'================================================
Public Function WinGetPrivateProfileString(ByVal section As String, ByVal key As String, ByVal defaultValue As String, ByRef buf As String, ByVal nSize As Long, ByVal path As String) As Long
#If NO_TYPELIB Then
    WinGetPrivateProfileString = GetPrivateProfileString(StrPtr(section), StrPtr(key), StrPtr(defaultValue), StrPtr(buf), nSize, StrPtr(path))
#Else
    WinGetPrivateProfileString = GetPrivateProfileString(section, key, defaultValue, buf, nSize, path)
#End If
End Function

'================================================
' WinWritePrivateProfileString
'================================================
Public Function WinWritePrivateProfileString(ByVal section As String, ByVal key As String, ByVal value As String, ByVal path As String) As Long
    Dim k As Long
    Dim v As Long
#If NO_TYPELIB Then
    If Len(key) = 0 Then
        k = 0
        v = 0
    Else
        k = StrPtr(key)
        v = StrPtr(value)
    End If
    WinWritePrivateProfileString = WritePrivateProfileString(StrPtr(section), k, v, StrPtr(path))
#Else
    WinWritePrivateProfileString = WritePrivateProfileString(section, key, value, path)
#End If
End Function

'================================================
' WinGetDiskFreeSpaceEx
'================================================
Public Function WinGetDiskFreeSpaceEx(ByVal path As String, ByRef freeAvail As Currency, ByRef total As Currency, ByRef freeTotal As Currency) As Long
#If NO_TYPELIB Then
    WinGetDiskFreeSpaceEx = GetDiskFreeSpaceEx(StrPtr(path), freeAvail, total, freeTotal)
#Else
    WinGetDiskFreeSpaceEx = GetDiskFreeSpaceEx(path, freeAvail, total, freeTotal)
#End If
End Function

'================================================
' WinFindFirstFileW
'================================================
Public Function WinFindFirstFileW(ByVal path As String, ByRef fd As WIN32_FIND_DATAW) As Long
#If NO_TYPELIB Then
    WinFindFirstFileW = FindFirstFileW(StrPtr(path), fd)
#Else
    WinFindFirstFileW = FindFirstFileW(path, fd)
#End If
End Function

'================================================
' WinCreateFileW
'================================================
Public Function WinCreateFileW(ByVal path As String, ByVal desiredAccess As Long, ByVal shareMode As Long, ByVal security As Long, ByVal disposition As Long, ByVal flags As Long, ByVal hTemplate As Long) As Long
#If NO_TYPELIB Then
    WinCreateFileW = CreateFileW(StrPtr(path), desiredAccess, shareMode, security, disposition, flags, hTemplate)
#Else
    WinCreateFileW = CreateFileW(path, desiredAccess, shareMode, security, disposition, flags, hTemplate)
#End If
End Function

'================================================
' WinRemoveDirectoryW
'================================================
Public Function WinRemoveDirectoryW(ByVal path As String) As Long
#If NO_TYPELIB Then
    WinRemoveDirectoryW = RemoveDirectoryW(StrPtr(path))
#Else
    WinRemoveDirectoryW = RemoveDirectoryW(path)
#End If
End Function

'================================================
' WinDeleteFileW
'================================================
Public Function WinDeleteFileW(ByVal path As String) As Long
#If NO_TYPELIB Then
    WinDeleteFileW = DeleteFileW(StrPtr(path))
#Else
    WinDeleteFileW = DeleteFileW(path)
#End If
End Function

'================================================
' WinGetFileAttributesW
'================================================
Public Function WinGetFileAttributesW(ByVal path As String) As Long
#If NO_TYPELIB Then
    WinGetFileAttributesW = GetFileAttributesW(StrPtr(path))
#Else
    WinGetFileAttributesW = GetFileAttributesW(path)
#End If
End Function

'================================================
' WinGetFileAttributesExW
'================================================
Public Function WinGetFileAttributesExW(ByVal path As String, ByVal level As Long, ByRef info As WIN32_FILE_ATTRIBUTE_DATA) As Long
#If NO_TYPELIB Then
    WinGetFileAttributesExW = GetFileAttributesExW(StrPtr(path), level, info)
#Else
    WinGetFileAttributesExW = GetFileAttributesExW(path, level, info)
#End If
End Function

'================================================
' WinSetFileAttributesW
'================================================
Public Function WinSetFileAttributesW(ByVal path As String, ByVal attrs As Long) As Long
#If NO_TYPELIB Then
    WinSetFileAttributesW = SetFileAttributesW(StrPtr(path), attrs)
#Else
    WinSetFileAttributesW = SetFileAttributesW(path, attrs)
#End If
End Function

'================================================
' WinMoveFileExW
'================================================
Public Function WinMoveFileExW(ByVal oldPath As String, ByVal newPath As String, ByVal flags As Long) As Long
#If NO_TYPELIB Then
    WinMoveFileExW = MoveFileExW(StrPtr(oldPath), StrPtr(newPath), flags)
#Else
    WinMoveFileExW = MoveFileExW(oldPath, newPath, flags)
#End If
End Function

'================================================
' WinCreateDirectoryW
'================================================
Public Function WinCreateDirectoryW(ByVal path As String, ByVal security As Long) As Long
#If NO_TYPELIB Then
    WinCreateDirectoryW = CreateDirectoryW(StrPtr(path), security)
#Else
    WinCreateDirectoryW = CreateDirectoryW(path, security)
#End If
End Function

'================================================
' WinGetDiskFreeSpaceW
'================================================
Public Function WinGetDiskFreeSpaceW(ByVal root As String, ByRef sectors As Long, ByRef bytesPer As Long, ByRef freeClus As Long, ByRef totalClus As Long) As Long
#If NO_TYPELIB Then
    WinGetDiskFreeSpaceW = GetDiskFreeSpaceW(StrPtr(root), sectors, bytesPer, freeClus, totalClus)
#Else
    WinGetDiskFreeSpaceW = GetDiskFreeSpaceW(root, sectors, bytesPer, freeClus, totalClus)
#End If
End Function

'================================================
' WinSHGetPathFromIDListW
'================================================
Public Function WinSHGetPathFromIDListW(ByVal pidl As Long, ByRef buf As String) As Long
#If NO_TYPELIB Then
    WinSHGetPathFromIDListW = SHGetPathFromIDListW(pidl, StrPtr(buf))
#Else
    WinSHGetPathFromIDListW = SHGetPathFromIDListW(pidl, buf)
#End If
End Function

'================================================
' WinGetModuleFileNameW
'================================================
Public Function WinGetModuleFileNameW(ByVal hModule As Long, ByRef buf As String, ByVal nSize As Long) As Long
#If NO_TYPELIB Then
    WinGetModuleFileNameW = GetModuleFileNameW(hModule, StrPtr(buf), nSize)
#Else
    WinGetModuleFileNameW = GetModuleFileNameW(hModule, buf, nSize)
#End If
End Function

'================================================
' WinGetTempPathW
'================================================
Public Function WinGetTempPathW(ByVal nBufferLength As Long, ByRef buf As String) As Long
#If NO_TYPELIB Then
    WinGetTempPathW = GetTempPathW(nBufferLength, StrPtr(buf))
#Else
    WinGetTempPathW = GetTempPathW(nBufferLength, buf)
#End If
End Function

'================================================
' WinGetEnvironmentVariableW
'================================================
Public Function WinGetEnvironmentVariableW(ByVal name As String, ByRef buf As String, ByVal nSize As Long) As Long
#If NO_TYPELIB Then
    WinGetEnvironmentVariableW = GetEnvironmentVariableW(StrPtr(name), StrPtr(buf), nSize)
#Else
    WinGetEnvironmentVariableW = GetEnvironmentVariableW(name, buf, nSize)
#End If
End Function

'================================================
' WinGetComputerNameW
'================================================
Public Function WinGetComputerNameW(ByRef buf As String, ByRef nSize As Long) As Long
#If NO_TYPELIB Then
    WinGetComputerNameW = GetComputerNameW(StrPtr(buf), nSize)
#Else
    WinGetComputerNameW = GetComputerNameW(buf, nSize)
#End If
End Function

'================================================
' WinCryptAcquireContext
'================================================
Public Function WinCryptAcquireContext(ByRef phProv As Long, ByVal container As String, ByVal provider As String, ByVal provType As Long, ByVal flags As Long) As Long
#If NO_TYPELIB Then
    WinCryptAcquireContext = CryptAcquireContext(phProv, StrPtr(container), StrPtr(provider), provType, flags)
#Else
    WinCryptAcquireContext = CryptAcquireContext(phProv, container, provider, provType, flags)
#End If
End Function

'================================================
' WinAcquireCredentialsHandle
'================================================
Public Function WinAcquireCredentialsHandle(ByVal principal As String, ByVal package As String, ByVal credUse As Long, ByVal logonId As Long, ByVal authData As Long, ByVal getKeyFn As Long, ByVal getKeyArg As Long, ByRef phCredential As SecHandle, ByRef ptsExpiry As TimeStamp) As Long
#If NO_TYPELIB Then
    WinAcquireCredentialsHandle = AcquireCredentialsHandle(StrPtr(principal), StrPtr(package), credUse, logonId, authData, getKeyFn, getKeyArg, phCredential, ptsExpiry)
#Else
    WinAcquireCredentialsHandle = AcquireCredentialsHandle(principal, package, credUse, logonId, authData, getKeyFn, getKeyArg, phCredential, ptsExpiry)
#End If
End Function

'================================================
' WinInitializeSecurityContext
'================================================
Public Function WinInitializeSecurityContext(ByVal phCredential As Long, ByVal phContext As Long, ByVal targetName As String, ByVal contextReq As Long, ByVal reserved1 As Long, ByVal targetDataRep As Long, ByVal pInput As Long, ByVal reserved2 As Long, ByVal phNewContext As Long, ByRef pOutput As SecBufferDesc, ByRef pfContextAttr As Long, ByRef ptsExpiry As TimeStamp) As Long
#If NO_TYPELIB Then
    WinInitializeSecurityContext = InitializeSecurityContext(phCredential, phContext, StrPtr(targetName), contextReq, reserved1, targetDataRep, pInput, reserved2, phNewContext, pOutput, pfContextAttr, ptsExpiry)
#Else
    WinInitializeSecurityContext = InitializeSecurityContext(phCredential, phContext, targetName, contextReq, reserved1, targetDataRep, pInput, reserved2, phNewContext, pOutput, pfContextAttr, ptsExpiry)
#End If
End Function

'================================================
' WinCryptProtectData
'================================================
Public Function WinCryptProtectData(ByRef pDataIn As DATA_BLOB, ByVal descr As String, ByRef pOptionalEntropy As DATA_BLOB, ByVal reserved As Long, ByVal promptStruct As Long, ByVal flags As Long, ByRef pDataOut As DATA_BLOB) As Long
#If NO_TYPELIB Then
    WinCryptProtectData = CryptProtectData(pDataIn, StrPtr(descr), pOptionalEntropy, reserved, promptStruct, flags, pDataOut)
#Else
    WinCryptProtectData = CryptProtectData(pDataIn, descr, pOptionalEntropy, reserved, promptStruct, flags, pDataOut)
#End If
End Function

'================================================
' WinMultiByteToWideChar
'================================================
Public Function WinMultiByteToWideChar(ByVal codePage As Long, ByVal dwFlags As Long, ByVal mbPtr As Long, ByVal cbMultiByte As Long, ByRef wide As String, ByVal cchWideChar As Long) As Long
#If NO_TYPELIB Then
    If cchWideChar <= 0 Then
        WinMultiByteToWideChar = MultiByteToWideChar(codePage, dwFlags, mbPtr, cbMultiByte, 0&, cchWideChar)
    Else
        WinMultiByteToWideChar = MultiByteToWideChar(codePage, dwFlags, mbPtr, cbMultiByte, StrPtr(wide), cchWideChar)
    End If
#Else
    If cchWideChar <= 0 Then
        WinMultiByteToWideChar = MultiByteToWideChar(codePage, dwFlags, mbPtr, cbMultiByte, vbNullString, cchWideChar)
    Else
        WinMultiByteToWideChar = MultiByteToWideChar(codePage, dwFlags, mbPtr, cbMultiByte, wide, cchWideChar)
    End If
#End If
End Function

' ================================================================== W helpers
' UTF-16 string at a raw pointer (GetCommandLineW, lstrlenW).

#If DEBUG_BUILD Then
'================================================
' PtrToStrW
'================================================
Public Function PtrToStrW(ByVal p As Long) As String
    Dim n  As Long
    Dim s  As String
    Dim ch As Integer
    If p = 0 Then Exit Function
    Do While n < 32767
        ch = 0
        CopyMemory VarPtr(ch), p + n * 2, 2
        If ch = 0 Then Exit Do
        n = n + 1
    Loop
    If n <= 0 Then Exit Function
    s = String$(n, vbNullChar)
    CopyMemory StrPtr(s), p, n * 2
    PtrToStrW = s
End Function
#End If

' UTF-16 bytes of a VB string, little-endian (logs, INI files).

'================================================
' WideBytes
'================================================
Public Function WideBytes(ByVal s As String) As Byte()
    Dim b() As Byte
    Dim i   As Long
    Dim ch  As Long
    Dim n   As Long
    n = Len(s)
    If n = 0 Then Exit Function
    ReDim b(0 To n * 2 - 1)
    For i = 1 To n
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        b((i - 1) * 2) = ch And &HFF
        b((i - 1) * 2 + 1) = (ch \ &H100) And &HFF
    Next i
    WideBytes = b
End Function

'================================================
' ByteCount
'================================================
Private Function ByteCount(ByRef b() As Byte) As Long
    On Error Resume Next
    ByteCount = UBound(b) - LBound(b) + 1
    If Err.Number <> 0 Then ByteCount = 0
    Err.Clear
End Function

'================================================
' EnvW
'================================================
Public Function EnvW(ByVal name As String) As String
    Dim buf As String
    Dim n   As Long
    buf = String$(512, vbNullChar)
    n = WinGetEnvironmentVariableW(name, buf, 512)
    If n > 512 Then
        buf = String$(n, vbNullChar)
        n = WinGetEnvironmentVariableW(name, buf, n)
    End If
    If n > 0 Then EnvW = Left$(buf, n)
End Function

#If DEBUG_BUILD Then
'================================================
' CmdLineW
'================================================
Public Function CmdLineW() As String
    CmdLineW = PtrToStrW(GetCommandLineW())
End Function
#End If

' Directory of the running EXE, without the trailing separator.

'================================================
' ExeDirW
'================================================
Public Function ExeDirW() As String
    Dim buf As String
    Dim n   As Long
    Dim p   As Long
    buf = String$(1024, vbNullChar)
    n = WinGetModuleFileNameW(0, buf, 1024)
    If n <= 0 Then
        ExeDirW = App.Path
        Exit Function
    End If
    If n > 1024 Then n = 1024
    buf = Left$(buf, n)
    p = InStrRev(buf, "\")
    If p > 0 Then buf = Left$(buf, p - 1)
    If Len(buf) = 2 And Right$(buf, 1) = ":" Then buf = buf & "\"
    ExeDirW = buf
End Function

' Temporary directory without a trailing separator (GetTempPathW includes one).

'================================================
' TempDirW
'================================================
Public Function TempDirW() As String
    Dim buf As String
    Dim n   As Long
    Dim s   As String
    buf = String$(1024, vbNullChar)
    n = WinGetTempPathW(1024, buf)
    If n > 0 Then
        s = Left$(buf, n)
        Do While Len(s) > 3 And Right$(s, 1) = "\"
            s = Left$(s, Len(s) - 1)
        Loop
        TempDirW = s
    Else
        TempDirW = EnvW("TEMP")
    End If
End Function

'================================================
' ComputerNameW
'================================================
Public Function ComputerNameW() As String
    Dim buf As String
    Dim n   As Long
    buf = String$(256, vbNullChar)
    n = 256
    If WinGetComputerNameW(buf, n) <> 0 And n > 0 Then
        ComputerNameW = Left$(buf, n)
    End If
End Function

'================================================
' FsAttrW
'================================================
Public Function FsAttrW(ByVal path As String) As Long
    FsAttrW = WinGetFileAttributesW(path)
End Function

'================================================
' FsExistsW
'================================================
Public Function FsExistsW(ByVal path As String) As Boolean
    FsExistsW = (FsAttrW(path) <> INVALID_FILE_ATTRIBUTES)
End Function

'================================================
' IsDirW
'================================================
Public Function IsDirW(ByVal path As String) As Boolean
    Dim a As Long
    a = FsAttrW(path)
    IsDirW = (a <> INVALID_FILE_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_DIRECTORY) <> 0)
End Function

' Native Unicode folder picker without a CommonDialog OCX.

'================================================
' PickFolderW
'================================================
Public Function PickFolderW(ByVal ownerHwnd As Long, ByVal title As String) As String
    Dim bi   As BROWSEINFOW
    Dim pidl As Long
    Dim buf  As String
    Dim disp As String
    Dim p    As Long
    disp = String$(260, vbNullChar)
    With bi
        .hwndOwner = ownerHwnd
        .pidlRoot = 0
        .pszDisplayName = StrPtr(disp)
        .lpszTitle = StrPtr(title)
        .ulFlags = BIF_RETURNONLYFSDIRS Or BIF_EDITBOX Or BIF_NEWDIALOGSTYLE
        .lpfn = 0
        .lParam = 0
        .iImage = 0
    End With
    pidl = SHBrowseForFolderW(bi)
    If pidl = 0 Then Exit Function
    buf = String$(260, vbNullChar)
    If WinSHGetPathFromIDListW(pidl, buf) <> 0 Then
        p = InStr(1, buf, vbNullChar)
        If p > 1 Then PickFolderW = Left$(buf, p - 1)
    End If
    CoTaskMemFree pidl
End Function

'================================================
' FsInfoW
'================================================
Public Function FsInfoW(ByVal path As String, ByRef info As WIN32_FILE_ATTRIBUTE_DATA) As Boolean
    FsInfoW = (WinGetFileAttributesExW(path, 0, info) <> 0)
End Function

' File size (0 when the path cannot be read; directories report 0).

'================================================
' FsSizeW
'================================================
Public Function FsSizeW(ByVal path As String) As Double
    Dim d As WIN32_FILE_ATTRIBUTE_DATA
    If Not FsInfoW(path, d) Then Exit Function
    FsSizeW = CDbl(d.nFileSizeHigh) * 4294967296# + Unsigned32(d.nFileSizeLow)
End Function

' Last write time as a 64-bit FILETIME (100 ns units since 1601).

'================================================
' FsWriteTimeW
'================================================
Public Function FsWriteTimeW(ByVal path As String, ByRef lo As Long, ByRef hi As Long) As Boolean
    Dim d As WIN32_FILE_ATTRIBUTE_DATA
    If Not FsInfoW(path, d) Then Exit Function
    lo = d.ftLastWriteTimeLo
    hi = d.ftLastWriteTimeHi
    FsWriteTimeW = True
End Function

'================================================
' Unsigned32
'================================================
Public Function Unsigned32(ByVal v As Long) As Double
    If v < 0 Then
        Unsigned32 = CDbl(v) + 4294967296#
    Else
        Unsigned32 = CDbl(v)
    End If
End Function

'================================================
' FindNameW
'================================================
Public Function FindNameW(ByRef fd As WIN32_FIND_DATAW) As String
    Dim i  As Long
    Dim ch As Long
    Dim s  As String
    Do While i + 1 <= 519
        ch = fd.cFileName(i) + fd.cFileName(i + 1) * 256
        If ch = 0 Then Exit Do
        s = s & ChrW$(ch)
        i = i + 2
    Loop
    FindNameW = s
End Function

' Creates a directory; an existing one is not an error for callers.

'================================================
' MakeDirW
'================================================
Public Function MakeDirW(ByVal path As String) As Boolean
    MakeDirW = (WinCreateDirectoryW(path, 0) <> 0)
End Function

'================================================
' DeleteFileAnyW
'================================================
Public Function DeleteFileAnyW(ByVal path As String) As Boolean
    DeleteFileAnyW = (WinDeleteFileW(path) <> 0)
End Function

' Appends UTF-16LE text, writing a BOM when the file is new/empty.

'================================================
' AppendTextW
'================================================
Public Sub AppendTextW(ByVal path As String, ByVal text As String)
    Dim h           As Long
    Dim n           As Long
    Dim b()         As Byte
    Dim bom(0 To 1) As Byte
    Dim sz          As Double
    sz = FsSizeW(path)
    h = WinCreateFileW(path, FILE_APPEND_DATA, FILE_SHARE_READ Or FILE_SHARE_WRITE, 0, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If h = INVALID_HANDLE_VALUE Then Exit Sub
    If sz <= 0 Then
        bom(0) = &HFF
        bom(1) = &HFE
        WriteFile h, VarPtr(bom(0)), 2, n, 0
    End If
    b = WideBytes(text)
    If ByteCount(b) > 0 Then WriteFile h, VarPtr(b(0)), ByteCount(b), n, 0
    CloseHandle h
End Sub

' Replaces a file with UTF-16LE text plus a BOM.

'================================================
' WriteTextW
'================================================
Public Function WriteTextW(ByVal path As String, ByVal text As String) As Boolean
    Dim h           As Long
    Dim n           As Long
    Dim b()         As Byte
    Dim bom(0 To 1) As Byte
    h = WinCreateFileW(path, GENERIC_WRITE, FILE_SHARE_READ, 0, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If h = INVALID_HANDLE_VALUE Then Exit Function
    bom(0) = &HFF
    bom(1) = &HFE
    WriteFile h, VarPtr(bom(0)), 2, n, 0
    b = WideBytes(text)
    If ByteCount(b) > 0 Then WriteFile h, VarPtr(b(0)), ByteCount(b), n, 0
    CloseHandle h
    WriteTextW = True
End Function

'================================================
' ReadAllBytesW
'================================================
Public Function ReadAllBytesW(ByVal path As String) As Byte()
    Dim h   As Long
    Dim li  As LARGE_INTEGER
    Dim sz  As Double
    Dim b() As Byte
    Dim got As Long
    h = WinCreateFileW(path, GENERIC_READ, FILE_SHARE_READ Or FILE_SHARE_WRITE Or FILE_SHARE_DELETE, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
    If h = INVALID_HANDLE_VALUE Then Exit Function
    If GetFileSizeEx(h, li) <> 0 Then
        sz = CDbl(li.HighPart) * 4294967296# + Unsigned32(li.LowPart)
        If sz > 0 And sz <= 67108864# Then
            ReDim b(0 To CLng(sz) - 1)
            If ReadFile(h, VarPtr(b(0)), CLng(sz), got, 0) = 0 Then Erase b
        End If
    End If
    CloseHandle h
    ReadAllBytesW = b
End Function

'================================================
' WriteAllBytesW
'================================================
Public Function WriteAllBytesW(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim h   As Long
    Dim n   As Long
    Dim cnt As Long
    h = WinCreateFileW(path, GENERIC_WRITE, FILE_SHARE_READ, 0, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If h = INVALID_HANDLE_VALUE Then Exit Function
    cnt = ByteCount(data)
    If cnt > 0 Then
        If WriteFile(h, VarPtr(data(0)), cnt, n, 0) = 0 Then
            CloseHandle h
            Exit Function
        End If
    End If
    CloseHandle h
    WriteAllBytesW = True
End Function

' System-codepage bytes to a VB Unicode string (legacy ANSI files).

'================================================
' AnsiBytesToStrW
'================================================
Public Function AnsiBytesToStrW(ByRef b() As Byte) As String
    Dim n   As Long
    Dim cnt As Long
    Dim s   As String
    cnt = ByteCount(b)
    If cnt <= 0 Then Exit Function
    n = WinMultiByteToWideChar(CP_ACP, 0, VarPtr(b(0)), cnt, s, 0)
    If n <= 0 Then Exit Function
    s = String$(n, vbNullChar)
    WinMultiByteToWideChar CP_ACP, 0, VarPtr(b(0)), cnt, s, n
    AnsiBytesToStrW = s
End Function

' Whole text file: honours a UTF-16LE BOM, otherwise decodes as the system code
' page (the old ANSI files and probe fixtures).

#If DEBUG_BUILD Then
'================================================
' ReadAllTextW
'================================================
Public Function ReadAllTextW(ByVal path As String) As String
    Dim b() As Byte
    Dim i   As Long
    Dim s   As String
    Dim n   As Long
    b = ReadAllBytesW(path)
    On Error Resume Next
    n = UBound(b)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    If n >= 1 Then
        If b(0) = &HFF And b(1) = &HFE Then
            For i = 2 To n - 1 Step 2
                s = s & ChrW$(b(i) + b(i + 1) * 256)
            Next i
            ReadAllTextW = s
            Exit Function
        End If
    End If
    ReadAllTextW = AnsiBytesToStrW(b)
End Function
#End If

' Captures a window's client area into a 32-bpp BMP.  Used for screenshots so
' the path can be Unicode (SavePicture would use an ANSI path).

'================================================
' SaveWindowBmpW
'================================================
Public Function SaveWindowBmpW(ByVal hWnd As Long, ByVal path As String) As Boolean
    Dim rc       As RECT
    Dim w        As Long
    Dim h        As Long
    Dim screenDc As Long
    Dim memDc    As Long
    Dim hbm      As Long
    Dim oldBm    As Long
    Dim bi       As BITMAPINFO
    Dim bits()   As Byte
    Dim hdr()    As Byte
    Dim stride   As Long
    Dim imgSize  As Long
    Dim y        As Long
    Dim o        As Long
    If GetClientRect(hWnd, rc) = 0 Then Exit Function
    w = rc.Right - rc.Left
    h = rc.Bottom - rc.Top
    If w <= 0 Or h <= 0 Then Exit Function
    screenDc = GetDC(0)
    If screenDc = 0 Then Exit Function
    memDc = CreateCompatibleDC(screenDc)
    hbm = CreateCompatibleBitmap(screenDc, w, h)
    If memDc = 0 Or hbm = 0 Then
        If hbm <> 0 Then DeleteObject hbm
        If memDc <> 0 Then DeleteDC memDc
        ReleaseDC 0, screenDc
        Exit Function
    End If
    oldBm = SelectObject(memDc, hbm)
    If PrintWindow(hWnd, memDc, PW_CLIENTONLY) <> 0 Then
        bi.bmiHeader.biSize = 40
        bi.bmiHeader.biWidth = w
        bi.bmiHeader.biHeight = h
        bi.bmiHeader.biPlanes = 1
        bi.bmiHeader.biBitCount = 32
        bi.bmiHeader.biCompression = 0
        stride = w * 4
        imgSize = stride * h
        bits = NewBytes(imgSize)
        If GetDIBits(memDc, hbm, 0, h, VarPtr(bits(0)), bi, DIB_RGB_COLORS) <> 0 Then
            hdr = NewBytes(54)
            hdr(0) = &H42
            hdr(1) = &H4D
            PutU32LE hdr, 2, 54 + imgSize
            PutU32LE hdr, 10, 54
            PutU32LE hdr, 14, 40
            PutU32LE hdr, 18, w
            PutU32LE hdr, 22, h
            PutU16LE hdr, 26, 1
            PutU16LE hdr, 28, 32
            PutU32LE hdr, 34, imgSize
            PutU32LE hdr, 38, 2835
            PutU32LE hdr, 42, 2835
            hdr = Concat(hdr, bits)
            SaveWindowBmpW = WriteAllBytesW(path, hdr)
        End If
    End If
    SelectObject memDc, oldBm
    DeleteObject hbm
    DeleteDC memDc
    ReleaseDC 0, screenDc
End Function
