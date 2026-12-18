Attribute VB_Name = "modRdpdr"
Option Explicit

' Device-redirection core (MS-RDPEFS) for the rdpdr channel.
'
' The channel is always required for the Windows audio redirection stack
' (rdpsnd) to come up, so the core handshake always runs.  When Advanced has
' a shared folder configured this module also announces one filesystem device
' ("VB6Share") and serves the synchronous file/directory IRPs the server sends
' for it: browse, open, read, write, rename, delete, mkdir and mkdir-free
' queries.  All paths are resolved inside the configured local root; traversal
' components and drive/stream colons are rejected.
Private Const RDPDR_CTYP_CORE As Long = &H4472
Private Const PAKID_CORE_SERVER_ANNOUNCE As Long = &H496E
Private Const PAKID_CORE_CLIENTID_CONFIRM As Long = &H4343
Private Const PAKID_CORE_CLIENT_NAME As Long = &H434E
Private Const PAKID_CORE_SERVER_CAPABILITY As Long = &H5350
Private Const PAKID_CORE_CLIENT_CAPABILITY As Long = &H4350
Private Const PAKID_CORE_USER_LOGGEDON As Long = &H554C
Private Const PAKID_CORE_DEVICE_REPLY As Long = &H6472
Private Const PAKID_CORE_DEVICELIST_ANNOUNCE As Long = &H4441
Private Const PAKID_CORE_DEVICE_IOREQUEST As Long = &H4952
Private Const PAKID_CORE_DEVICE_IOCOMPLETION As Long = &H4943
Private Const RDPDR_VERSION_MAJOR As Long = 1
Private Const RDPDR_VERSION_MINOR As Long = 13     ' Windows 10/11
Private Const CAP_GENERAL_TYPE As Long = 1
Private Const GENERAL_CAPABILITY_VERSION As Long = 2
Private Const CAP_DRIVE_TYPE As Long = 4
Private Const DRIVE_CAPABILITY_VERSION As Long = 2
Private Const RDPDR_DTYP_FILESYSTEM As Long = &H8&
Private Const RDPDR_DRIVE_ID As Long = 1
Private Const RDPDR_SHARE_NAME As String = "VB6Share"
Private Const RDPDR_MAX_OPEN As Long = 127
Private Const RDPDR_CHUNK As Long = 1592
Private Const CHANNEL_FLAG_FIRST As Long = &H1&
Private Const CHANNEL_FLAG_LAST As Long = &H2&
Private Const CHANNEL_PACKET_COMPRESSED As Long = &H200000
Private Const IRP_MJ_CREATE As Long = &H0&
Private Const IRP_MJ_CLOSE As Long = &H2&
Private Const IRP_MJ_READ As Long = &H3&
Private Const IRP_MJ_WRITE As Long = &H4&
Private Const IRP_MJ_QUERY_INFORMATION As Long = &H5&
Private Const IRP_MJ_SET_INFORMATION As Long = &H6&
Private Const IRP_MJ_QUERY_VOLUME_INFORMATION As Long = &HA&
Private Const IRP_MJ_DIRECTORY_CONTROL As Long = &HC&
Private Const IRP_MJ_DEVICE_CONTROL As Long = &HE&
Private Const IRP_MJ_LOCK_CONTROL As Long = &H11&
Private Const IRP_MN_QUERY_DIRECTORY As Long = &H1&
Private Const IRP_MN_NOTIFY_CHANGE_DIRECTORY As Long = &H2&
' FileInformationClass values from [MS-FSCC].
Private Const FileDirectoryInformation As Long = 1
Private Const FileFullDirectoryInformation As Long = 2
Private Const FileBothDirectoryInformation As Long = 3
Private Const FileBasicInformation As Long = 4
Private Const FileStandardInformation As Long = 5
Private Const FileRenameInformation As Long = 10
Private Const FileNamesInformation As Long = 12
Private Const FileDispositionInformation As Long = 13
Private Const FileAllocationInformation As Long = 19
Private Const FileEndOfFileInformation As Long = 20
Private Const FileAttributeTagInformation As Long = 35
' FileSystemInformationClass values from [MS-FSCC].
Private Const FileFsVolumeInformation As Long = 1
Private Const FileFsSizeInformation As Long = 3
Private Const FileFsDeviceInformation As Long = 4
Private Const FileFsAttributeInformation As Long = 5
Private Const FileFsFullSizeInformation As Long = 7
Private Const STATUS_SUCCESS As Long = 0
Private Const STATUS_NO_MORE_FILES As Long = &H80000006
Private Const STATUS_UNSUCCESSFUL As Long = &HC0000001
Private Const STATUS_INVALID_PARAMETER As Long = &HC000000D
Private Const STATUS_NO_SUCH_FILE As Long = &HC000000F
Private Const STATUS_ACCESS_DENIED As Long = &HC0000022
Private Const STATUS_OBJECT_NAME_NOT_FOUND As Long = &HC0000034
Private Const STATUS_OBJECT_NAME_COLLISION As Long = &HC0000035
Private Const STATUS_OBJECT_PATH_NOT_FOUND As Long = &HC000003A
Private Const STATUS_DISK_FULL As Long = &HC000007F
Private Const STATUS_NOT_SUPPORTED As Long = &HC00000BB
Private Const STATUS_FILE_IS_A_DIRECTORY As Long = &HC00000BA
Private Const STATUS_DIRECTORY_NOT_EMPTY As Long = &HC0000101
Private Const STATUS_NOT_A_DIRECTORY As Long = &HC0000103
Private Const STATUS_TOO_MANY_OPENED_FILES As Long = &HC000011F
Private Type RdpdrOpenFile
    Used          As Boolean
    FileId        As Long
    Handle        As Long
    Path          As String
    IsDir         As Boolean
    DeletePending As Boolean
    DesiredAccess As Long
    SharedAccess  As Long
    PosValid      As Boolean
    Pos           As Double
End Type
Private mRx()                            As Byte
Private mRxLen                           As Long
Private mRxCap                           As Long
Private mRxActive                        As Boolean
' Reusable buffers for redirector I/O and outgoing channel batches.
Private mIoBuf()                         As Byte
Private mIoCap                           As Long
Private mTx()                            As Byte
Private mTxCap                           As Long
Private mClientId                        As Long
Private mMajor                           As Long
Private mMinor                           As Long
Private mNameSent                        As Boolean
Private mCapsSent                        As Boolean
Private mServerHasDriveCap               As Boolean
Private mRoot                            As String
Private mShareActive                     As Boolean
Private mDriveAnnounced                  As Boolean
Private mFiles(0 To RDPDR_MAX_OPEN)      As RdpdrOpenFile
Private mFindHandle(0 To RDPDR_MAX_OPEN) As Long
Private mFindData(0 To RDPDR_MAX_OPEN)   As WIN32_FIND_DATAW
Private mNextFileId                      As Long
#If DEBUG_BUILD Then
Private mTestCapture                     As Boolean
Private mTestSink                        As Boolean
Private mTestCaptureBuf()                As Byte
Private mTestCaptureLen                  As Long
Private mTestCaptureCap                  As Long
#End If

'================================================
' RdpdrReset
'================================================
Public Sub RdpdrReset()
    Dim i As Long
    For i = 0 To RDPDR_MAX_OPEN
        If mFiles(i).Used Then CloseSlot i
        If mFindHandle(i) <> 0 Then
            FindClose mFindHandle(i)
            mFindHandle(i) = 0
        End If
    Next i
    mRxLen = 0
    mRxCap = 0
    mRxActive = False
    mClientId = 0
    mMajor = 0
    mMinor = 0
    mNameSent = False
    mCapsSent = False
    mServerHasDriveCap = False
    mDriveAnnounced = False
    mNextFileId = 0
    mRoot = NormalizeRoot(gSharedFolder)
    mShareActive = (Len(mRoot) > 0) And IsDirW(mRoot)
End Sub

' Entry point for a whole slow-path PDU addressed to the rdpdr channel.

'================================================
' RdpdrHandlePdu
'================================================
Public Sub RdpdrHandlePdu(ByRef pdu() As Byte)
    Dim n       As Long
    Dim o       As Long
    Dim vlen    As Long
    Dim flags   As Long
    Dim chData  As Long
    Dim chLen   As Long
    n = ArrayLen(pdu)
    If n < 7 Then Exit Sub
    o = 7
    If pdu(o) = &H64 Or pdu(o) = &H68 Then o = o + 1
    If o + 5 > n Then Exit Sub
    o = o + 2                     ' initiator
    o = o + 2                     ' MCS channel
    If pdu(o) <> &H70 And pdu(o) <> &HF0 Then Exit Sub
    o = o + 1
    vlen = PerReadLength(pdu, o)
    If vlen < 8 Then Exit Sub
    If o + 8 > n Then Exit Sub
    flags = U32LE(pdu, o + 4)
    chData = o + 8
    chLen = vlen - 8
    If chData + chLen > n Then chLen = n - chData
    If chLen <= 0 Then Exit Sub
    If (flags And CHANNEL_PACKET_COMPRESSED) <> 0 Then
#If DEBUG_BUILD Then
        ClipDiag "rdpdr compressed chunk ignored"
#End If
        Exit Sub
    End If
    If (flags And CHANNEL_FLAG_FIRST) <> 0 Then
        mRxLen = 0
        mRxActive = True
    ElseIf Not mRxActive Then
        Exit Sub
    End If
    RxAppendFrom pdu, chData, chLen
    If (flags And CHANNEL_FLAG_LAST) = 0 Then Exit Sub
    mRxActive = False
    RdpdrProcess mRx, mRxLen
    mRxLen = 0
End Sub

'================================================
' RdpdrProcess
'================================================
Private Sub RdpdrProcess(ByRef b() As Byte, ByVal n As Long)
    Dim comp As Long
    Dim pid  As Long
    If n < 4 Then Exit Sub
    comp = U16LE(b, 0)
    pid = U16LE(b, 2)
    If comp <> RDPDR_CTYP_CORE Then Exit Sub
    Select Case pid
        Case PAKID_CORE_SERVER_ANNOUNCE
            If n < 12 Then Exit Sub
            ' Windows re-announces the channel after user logon; the whole
            ' handshake has to run again, exactly as after the first announce.
            mNameSent = False
            mCapsSent = False
            mMajor = U16LE(b, 4)
            mMinor = U16LE(b, 6)
            mClientId = U32LE(b, 8)
            ' The client uses the lower of the two versions.
            If mMajor > RDPDR_VERSION_MAJOR Then mMajor = RDPDR_VERSION_MAJOR
            If mMinor > RDPDR_VERSION_MINOR Then mMinor = RDPDR_VERSION_MINOR
            If mMajor <= 0 Then mMajor = RDPDR_VERSION_MAJOR
            If mMinor <= 0 Then mMinor = RDPDR_VERSION_MINOR
#If DEBUG_BUILD Then
            ClipDiag "rdpdr announce ver=" & mMajor & "." & mMinor & " id=" & mClientId
#End If
            SendIdConfirm
            SendClientName
        Case PAKID_CORE_SERVER_CAPABILITY
            ParseServerCaps b, n
#If DEBUG_BUILD Then
            ClipDiag "rdpdr server caps (" & (n - 4) & " bytes) driveCap=" & CStr(mServerHasDriveCap)
#End If
            SendCapabilities
        Case PAKID_CORE_USER_LOGGEDON
#If DEBUG_BUILD Then
            ClipDiag "rdpdr user logged on"
#End If
            SendDeviceList True
        Case PAKID_CORE_DEVICE_REPLY
            If n >= 12 Then
#If DEBUG_BUILD Then
                ClipDiag "rdpdr device reply id=" & U32LE(b, 4) & " status=0x" & Hex$(U32LE(b, 8))
#End If
            End If
        Case PAKID_CORE_DEVICE_IOREQUEST
            HandleIrp b, n
        Case Else
#If DEBUG_BUILD Then
            ClipDiag "rdpdr rx pid=0x" & Hex$(pid) & " len=" & n
#End If
    End Select
End Sub

'================================================
' ParseServerCaps
'================================================
Private Sub ParseServerCaps(ByRef b() As Byte, ByVal n As Long)
    Dim count As Long
    Dim off   As Long
    Dim i     As Long
    Dim typ   As Long
    Dim clen  As Long
    mServerHasDriveCap = False
    If n < 8 Then Exit Sub
    count = U16LE(b, 4)
    off = 8
    For i = 0 To count - 1
        If off + 8 > n Then Exit For
        typ = U16LE(b, off)
        clen = U16LE(b, off + 2)
        If typ = CAP_DRIVE_TYPE Then mServerHasDriveCap = True
        If clen < 8 Then Exit For
        off = off + clen
    Next i
End Sub

'================================================
' SendIdConfirm
'================================================
Private Sub SendIdConfirm()
    Dim b() As Byte
    b = NewBytes(12)
    PutU16LE b, 0, RDPDR_CTYP_CORE
    PutU16LE b, 2, PAKID_CORE_CLIENTID_CONFIRM
    PutU16LE b, 4, mMajor
    PutU16LE b, 6, mMinor
    PutU32LE b, 8, mClientId
    SendRdpdr b
#If DEBUG_BUILD Then
    ClipDiag "rdpdr tx id confirm"
#End If
End Sub

' Computer name only; Windows accepts the short form.

'================================================
' SendClientName
'================================================
Private Sub SendClientName()
    Dim name     As String
    Dim i        As Long
    Dim lenBytes As Long
    Dim b()      As Byte
    If mNameSent Then Exit Sub
    mNameSent = True
    name = EnvW("COMPUTERNAME")
    If Len(name) = 0 Then name = "RDPCLIENT"
    If Len(name) > 15 Then name = Left$(name, 15)
    lenBytes = (Len(name) + 1) * 2
    b = NewBytes(16 + lenBytes)
    PutU16LE b, 0, RDPDR_CTYP_CORE
    PutU16LE b, 2, PAKID_CORE_CLIENT_NAME
    PutU32LE b, 4, 1                        ' unicode
    PutU32LE b, 8, 0                        ' code page
    PutU32LE b, 12, lenBytes
    For i = 1 To Len(name)
        b(16 + (i - 1) * 2) = Asc(Mid$(name, i, 1)) And &HFF
        b(17 + (i - 1) * 2) = 0
    Next i
    b(16 + lenBytes - 2) = 0
    b(16 + lenBytes - 1) = 0
    SendRdpdr b
#If DEBUG_BUILD Then
    ClipDiag "rdpdr tx name=" & name
#End If
End Sub

' One general capability set plus a drive capability when a shared folder is
' configured and the server announced drive support.  I/O is synchronous.

'================================================
' SendCapabilities
'================================================
Private Sub SendCapabilities()
    Dim b()      As Byte
    Dim nCaps    As Long
    Dim driveCap As Boolean
    If mCapsSent Then Exit Sub
    mCapsSent = True
    driveCap = mShareActive And mServerHasDriveCap
    nCaps = 1
    If driveCap Then nCaps = 2
    If driveCap Then
        b = NewBytes(8 + 44 + 8)
    Else
        b = NewBytes(8 + 44)
    End If
    PutU16LE b, 0, RDPDR_CTYP_CORE
    PutU16LE b, 2, PAKID_CORE_CLIENT_CAPABILITY
    PutU16LE b, 4, nCaps
    PutU16LE b, 6, 0
    PutU16LE b, 8, CAP_GENERAL_TYPE
    PutU16LE b, 10, 44                      ' capability length (header + 36)
    PutU32LE b, 12, GENERAL_CAPABILITY_VERSION
    PutU32LE b, 16, 0                       ' osType
    PutU32LE b, 20, 0                       ' osVersion
    PutU16LE b, 24, mMajor
    PutU16LE b, 26, mMinor
    PutU32LE b, 28, &H3DFFD&                ' ioCode1
    PutU32LE b, 32, 0                       ' ioCode2
    PutU32LE b, 36, &H7&                    ' extendedPDU: remove/name/logon
    PutU32LE b, 40, 0                       ' extraFlags1: synchronous I/O
    PutU32LE b, 44, 0                       ' extraFlags2
    PutU32LE b, 48, 0                       ' specialTypeDeviceCap
    If driveCap Then
        PutU16LE b, 52, CAP_DRIVE_TYPE
        PutU16LE b, 54, 8
        PutU32LE b, 56, DRIVE_CAPABILITY_VERSION
    End If
    SendRdpdr b
#If DEBUG_BUILD Then
    ClipDiag "rdpdr tx caps driveCap=" & CStr(driveCap)
#End If
    If Not driveCap Then SendDeviceList False
End Sub

' Empty list keeps the channel handshake semantics intact when no folder is
' shared (or when called after capability exchange); withDrive announces the
' configured filesystem device after the server reports user logon.

'================================================
' SendDeviceList
'================================================
Private Sub SendDeviceList(ByVal withDrive As Boolean)
    Dim b()     As Byte
    Dim doDrive As Boolean
    Dim name    As String
    Dim i       As Long
    doDrive = withDrive And mShareActive And mServerHasDriveCap
    If doDrive Then
        b = NewBytes(8 + 20 + 9)
        PutU16LE b, 0, RDPDR_CTYP_CORE
        PutU16LE b, 2, PAKID_CORE_DEVICELIST_ANNOUNCE
        PutU32LE b, 4, 1
        PutU32LE b, 8, RDPDR_DTYP_FILESYSTEM
        PutU32LE b, 12, RDPDR_DRIVE_ID
        name = RDPDR_SHARE_NAME
        For i = 0 To 7
            If i < Len(name) Then
                b(16 + i) = Asc(Mid$(name, i + 1, 1)) And &HFF
            Else
                b(16 + i) = 0
            End If
        Next i
        PutU32LE b, 24, 9
        For i = 0 To Len(name) - 1
            b(28 + i) = Asc(Mid$(name, i + 1, 1)) And &HFF
        Next i
        b(28 + Len(name)) = 0
        mDriveAnnounced = True
    Else
        b = NewBytes(8)
        PutU16LE b, 0, RDPDR_CTYP_CORE
        PutU16LE b, 2, PAKID_CORE_DEVICELIST_ANNOUNCE
        PutU32LE b, 4, 0
    End If
    SendRdpdr b
#If DEBUG_BUILD Then
    ClipDiag "rdpdr tx device list (drive=" & CStr(doDrive) & ")"
#End If
End Sub

' Sends a complete RDPDR message over the channel, splitting it into standard
' 1600-byte static-channel chunks and batching the MCS frames into TLS writes.

'================================================
' SendRdpdr
'================================================
Private Sub SendRdpdr(ByRef body() As Byte)
    Dim none() As Byte
    SendRdpdrParts body, ArrayLen(body), none, 0
End Sub

' Sends a message whose body is split across two buffers.  Read completions use
' this to stream the completion header and file data without copying the file
' contents into a single message array first.

'================================================
' SendRdpdrParts
'================================================
Private Sub SendRdpdrParts(ByRef part1() As Byte, ByVal p1Len As Long, ByRef part2() As Byte, ByVal p2Len As Long)
    Dim totalLen As Long
    Dim off      As Long
    Dim take     As Long
    Dim flags    As Long
    Dim payload  As Long
    Dim perLen   As Long
    Dim frameLen As Long
    Dim batchLen As Long
    Dim pos      As Long
    Dim from1    As Long
    Dim srcOff   As Long
    totalLen = p1Len + p2Len
    If totalLen <= 0 Then Exit Sub
    EnsureTxCap 32768
    batchLen = 0
    off = 0
    Do While off < totalLen
        take = totalLen - off
        If take > RDPDR_CHUNK Then take = RDPDR_CHUNK
        payload = 8 + take
        perLen = PerLenSize(payload)
        frameLen = 13 + perLen + payload
        If batchLen > 0 And batchLen + frameLen > 16000 Then
            If Not FlushTx(batchLen) Then Exit Sub
            batchLen = 0
        End If
        pos = WriteMcsFrameHeader(batchLen, McsRdpdrChannel(), payload)
        flags = 0
        If off = 0 Then flags = flags Or CHANNEL_FLAG_FIRST
        If off + take >= totalLen Then flags = flags Or CHANNEL_FLAG_LAST
        PutU32LE mTx, pos, totalLen
        PutU32LE mTx, pos + 4, flags
        If off < p1Len Then
            from1 = p1Len - off
            If from1 > take Then from1 = take
            CopyMemory VarPtr(mTx(pos + 8)), VarPtr(part1(LBound(part1) + off)), from1
            If from1 < take Then
                CopyMemory VarPtr(mTx(pos + 8 + from1)), VarPtr(part2(LBound(part2))), take - from1
            End If
        Else
            srcOff = off - p1Len
            CopyMemory VarPtr(mTx(pos + 8)), VarPtr(part2(LBound(part2) + srcOff)), take
        End If
        batchLen = batchLen + frameLen
        off = off + take
    Loop
    If batchLen > 0 Then FlushTx batchLen
End Sub

'================================================
' PerLenSize
'================================================
Private Function PerLenSize(ByVal n As Long) As Long
    If n < 128 Then
        PerLenSize = 1
    ElseIf n < 16384 Then
        PerLenSize = 2
    Else
        PerLenSize = 3
    End If
End Function

' Writes the TPKT/X.224/MCS SendData header for one static-channel chunk into
' mTx at pos and returns the payload offset.

'================================================
' WriteMcsFrameHeader
'================================================
Private Function WriteMcsFrameHeader(ByVal pos As Long, ByVal channelId As Long, ByVal payloadLen As Long) As Long
    Dim total As Long
    Dim p     As Long
    total = 13 + PerLenSize(payloadLen) + payloadLen
    mTx(pos) = &H3
    mTx(pos + 1) = &H0
    PutU16BE mTx, pos + 2, total
    mTx(pos + 4) = &H2
    mTx(pos + 5) = &HF0
    mTx(pos + 6) = &H80
    mTx(pos + 7) = &H64
    PutU16BE mTx, pos + 8, McsUserChannel()
    PutU16BE mTx, pos + 10, channelId
    mTx(pos + 12) = &H70
    p = pos + 13
    If payloadLen < 128 Then
        mTx(p) = payloadLen And &HFF
        p = p + 1
    ElseIf payloadLen < 16384 Then
        mTx(p) = &H80 Or ((payloadLen \ &H100) And &H3F)
        mTx(p + 1) = payloadLen And &HFF
        p = p + 2
    Else
        mTx(p) = &HC0 Or ((payloadLen \ &H10000) And &H3F)
        mTx(p + 1) = (payloadLen \ &H100) And &HFF
        mTx(p + 2) = payloadLen And &HFF
        p = p + 3
    End If
    WriteMcsFrameHeader = p
End Function

'================================================
' EnsureTxCap
'================================================
Private Sub EnsureTxCap(ByVal need As Long)
    Dim cap As Long
    If need <= mTxCap Then Exit Sub
    cap = mTxCap
    If cap < 32768 Then cap = 32768
    Do While cap < need
        cap = cap * 2
    Loop
    ReDim mTx(0 To cap - 1)
    mTxCap = cap
End Sub

'================================================
' FlushTx
'================================================
Private Function FlushTx(ByVal count As Long) As Boolean
    Dim out() As Byte
    If count <= 0 Then
        FlushTx = True
        Exit Function
    End If
#If DEBUG_BUILD Then
    If mTestCapture Then
        TestCaptureAppend mTx, count
        FlushTx = True
        Exit Function
    End If
    If mTestSink Then
        out = NewBytes(count)
        CopyMemory VarPtr(out(0)), VarPtr(mTx(0)), count
        FlushTx = True
        Exit Function
    End If
#End If
    out = NewBytes(count)
    CopyMemory VarPtr(out(0)), VarPtr(mTx(0)), count
    FlushTx = SessionSendRaw(out)
End Function

#If DEBUG_BUILD Then
'================================================
' TestCaptureAppend
'================================================
Private Sub TestCaptureAppend(ByRef src() As Byte, ByVal n As Long)
    Dim need As Long
    Dim cap  As Long
    If n <= 0 Then Exit Sub
    need = mTestCaptureLen + n
    If need > mTestCaptureCap Then
        cap = mTestCaptureCap
        If cap < 32768 Then cap = 32768
        Do While cap < need
            cap = cap * 2
        Loop
        ReDim Preserve mTestCaptureBuf(0 To cap - 1)
        mTestCaptureCap = cap
    End If
    CopyMemory VarPtr(mTestCaptureBuf(mTestCaptureLen)), VarPtr(src(0)), n
    mTestCaptureLen = need
End Sub
#End If

'================================================
' RxAppendFrom
'================================================
Private Sub RxAppendFrom(ByRef src() As Byte, ByVal off As Long, ByVal n As Long)
    Dim need As Long
    Dim cap  As Long
    If n <= 0 Then Exit Sub
    need = mRxLen + n
    If need > mRxCap Then
        cap = mRxCap
        If cap < 1024 Then cap = 1024
        Do While cap < need
            cap = cap * 2
        Loop
        ReDim Preserve mRx(0 To cap - 1)
        mRxCap = cap
    End If
    CopyMemory VarPtr(mRx(mRxLen)), VarPtr(src(LBound(src) + off)), n
    mRxLen = need
End Sub

'================================================
' EnsureIoCap
'================================================
Private Sub EnsureIoCap(ByVal need As Long)
    Dim cap As Long
    If need <= mIoCap Then Exit Sub
    cap = mIoCap
    If cap < 65536 Then cap = 65536
    Do While cap < need
        cap = cap * 2
    Loop
    ReDim mIoBuf(0 To cap - 1)
    mIoCap = cap
End Sub

' ------------------------------------------------------------------ IRP file table

'================================================
' FindSlot
'================================================
Private Function FindSlot(ByVal fileId As Long) As Long
    Dim i As Long
    FindSlot = -1
    If fileId = 0 Then Exit Function
    For i = 0 To RDPDR_MAX_OPEN
        If mFiles(i).Used And mFiles(i).FileId = fileId Then
            FindSlot = i
            Exit Function
        End If
    Next i
End Function

'================================================
' AllocSlot
'================================================
Private Function AllocSlot() As Long
    Dim i As Long
    AllocSlot = -1
    For i = 0 To RDPDR_MAX_OPEN
        If Not mFiles(i).Used Then
            mFiles(i).Used = True
            mFiles(i).FileId = 0
            mFiles(i).Handle = 0
            mFiles(i).Path = ""
            mFiles(i).IsDir = False
            mFiles(i).DeletePending = False
            mFiles(i).DesiredAccess = 0
            mFiles(i).SharedAccess = 0
            mFiles(i).PosValid = False
            mFiles(i).Pos = 0
            mFindHandle(i) = 0
            AllocSlot = i
            Exit Function
        End If
    Next i
End Function

'================================================
' CloseSlot
'================================================
Private Sub CloseSlot(ByVal idx As Long)
    If mFindHandle(idx) <> 0 Then
        FindClose mFindHandle(idx)
        mFindHandle(idx) = 0
    End If
    If mFiles(idx).Handle <> 0 And mFiles(idx).Handle <> INVALID_HANDLE_VALUE Then
        CloseHandle mFiles(idx).Handle
    End If
    mFiles(idx).Used = False
    mFiles(idx).FileId = 0
    mFiles(idx).Handle = 0
    mFiles(idx).Path = ""
    mFiles(idx).IsDir = False
    mFiles(idx).DeletePending = False
    mFiles(idx).DesiredAccess = 0
    mFiles(idx).SharedAccess = 0
    mFiles(idx).PosValid = False
    mFiles(idx).Pos = 0
End Sub

'================================================
' DeleteSlotPath
'================================================
Private Function DeleteSlotPath(ByVal idx As Long) As Long
    Dim p  As String
    Dim ok As Long
    p = mFiles(idx).Path
    If Len(p) = 0 Then Exit Function
    If IsRootPath(p) Then
        DeleteSlotPath = STATUS_ACCESS_DENIED
        Exit Function
    End If
    If mFiles(idx).IsDir Then
        ok = WinRemoveDirectoryW(p)
    Else
        ok = WinDeleteFileW(p)
    End If
    If ok = 0 Then DeleteSlotPath = MapWin32Error(Err.LastDllError) Else DeleteSlotPath = STATUS_SUCCESS
End Function

' ------------------------------------------------------------------ paths

'================================================
' TrimTrailSlash
'================================================
Private Function TrimTrailSlash(ByVal p As String) As String
    Do While Len(p) > 3 And Right$(p, 1) = "\"
        p = Left$(p, Len(p) - 1)
    Loop
    TrimTrailSlash = p
End Function

'================================================
' NormalizeRoot
'================================================
Private Function NormalizeRoot(ByVal p As String) As String
    p = Trim$(p)
    If Len(p) = 0 Then Exit Function
    p = Replace(p, "/", "\")
    NormalizeRoot = TrimTrailSlash(p)
End Function

'================================================
' IsRootPath
'================================================
Private Function IsRootPath(ByVal p As String) As Boolean
    IsRootPath = (StrComp(TrimTrailSlash(p), mRoot, vbTextCompare) = 0)
End Function

' Rejects components Windows would reinterpret (trailing dot/space aliases),
' DOS device names, and characters that do not belong in a relative path.

'================================================
' ValidRdpdrComponent
'================================================
Private Function ValidRdpdrComponent(ByVal comp As String, ByVal allowWildcard As Boolean) As Boolean
    Dim i    As Long
    Dim ch   As Long
    Dim up   As String
    Dim base As String
    Dim dot  As Long
    If Len(comp) = 0 Then Exit Function
    If Right$(comp, 1) = " " Or Right$(comp, 1) = "." Then Exit Function
    For i = 1 To Len(comp)
        ch = AscW(Mid$(comp, i, 1)) And &HFFFF&
        If ch < 32 Then Exit Function
    Next i
    If InStr(comp, ":") > 0 Or InStr(comp, "<") > 0 Or InStr(comp, ">") > 0 Or InStr(comp, "|") > 0 Or InStr(comp, Chr$(34)) > 0 Then Exit Function
    If Not allowWildcard Then
        If InStr(comp, "*") > 0 Or InStr(comp, "?") > 0 Then Exit Function
    End If
    up = UCase$(comp)
    dot = InStr(up, ".")
    If dot > 0 Then base = Left$(up, dot - 1) Else base = up
    If base = "CON" Or base = "PRN" Or base = "AUX" Or base = "NUL" Then Exit Function
    If Len(base) = 4 Then
        If (Left$(base, 3) = "COM" Or Left$(base, 3) = "LPT") And Mid$(base, 4, 1) >= "1" And Mid$(base, 4, 1) <= "9" Then Exit Function
    End If
    ValidRdpdrComponent = True
End Function

' Resolves a server-supplied path relative to mRoot.  Returns "" when the
' path tries to escape the root, uses a drive/stream colon, or (unless
' allowWildcard) carries wildcard characters.

'================================================
' ResolveRdpdrPath
'================================================
Private Function ResolveRdpdrPath(ByVal rel As String, ByVal allowWildcard As Boolean, ByRef isRoot As Boolean) As String
    Dim s       As String
    Dim parts() As String
    Dim i       As Long
    Dim comp    As String
    Dim full    As String
    Dim added   As Long
    isRoot = False
    If Len(mRoot) = 0 Then Exit Function
    s = Replace(Trim$(rel), "/", "\")
    Do While Len(s) > 0 And Left$(s, 1) = "\"
        s = Mid$(s, 2)
    Loop
    full = mRoot
    If Right$(full, 1) <> "\" Then full = full & "\"
    If Len(s) > 0 Then
        parts = Split(s, "\")
        For i = 0 To UBound(parts)
            comp = parts(i)
            If Len(comp) = 0 Or comp = "." Then
                ' ignore duplicate/current-directory separators
            ElseIf comp = ".." Then
                Exit Function
            Else
                If Not ValidRdpdrComponent(comp, allowWildcard) Then Exit Function
                If Right$(full, 1) <> "\" Then full = full & "\"
                full = full & comp
                added = added + 1
            End If
        Next i
    End If
    If added = 0 Then
        isRoot = True
        full = mRoot
    End If
    ResolveRdpdrPath = full
End Function

'================================================
' DirIsEmptyW
'================================================
Private Function DirIsEmptyW(ByVal path As String) As Boolean
    Dim pat As String
    Dim h   As Long
    Dim fd  As WIN32_FIND_DATAW
    Dim nm  As String
    If Right$(path, 1) = "\" Then pat = path & "*.*" Else pat = path & "\*.*"
    DirIsEmptyW = True
    h = WinFindFirstFileW(pat, fd)
    If h = INVALID_HANDLE_VALUE Then Exit Function
    Do
        nm = FindNameW(fd)
        If nm <> "." And nm <> ".." Then
            DirIsEmptyW = False
            Exit Do
        End If
    Loop While FindNextFileW(h, fd) <> 0
    FindClose h
End Function

' ------------------------------------------------------------------ IRP handlers

'================================================
' SendIrpResponse
'================================================
Private Sub SendIrpResponse(ByVal devId As Long, ByVal completionId As Long, ByVal sts As Long, ByRef outData() As Byte)
    Dim n     As Long
    Dim msg() As Byte
    n = ArrayLen(outData)
    msg = NewBytes(16 + n)
    PutU16LE msg, 0, RDPDR_CTYP_CORE
    PutU16LE msg, 2, PAKID_CORE_DEVICE_IOCOMPLETION
    PutU32LE msg, 4, devId
    PutU32LE msg, 8, completionId
    PutU32LE msg, 12, sts
    If n > 0 Then CopyMemory VarPtr(msg(16)), VarPtr(outData(LBound(outData))), n
    SendRdpdr msg
#If DEBUG_BUILD Then
    ClipDiag "rdpdr rsp comp=" & completionId & " status=0x" & Hex$(sts) & " len=" & n
#End If
End Sub

'================================================
' SendIrpSmall
'================================================
Private Sub SendIrpSmall(ByVal devId As Long, ByVal completionId As Long, ByVal sts As Long, Optional ByVal bytes As Long = 0)
    Dim out() As Byte
    out = NewBytes(bytes)
    SendIrpResponse devId, completionId, sts, out
End Sub

' Sends a read completion whose payload is the 4-byte byte count followed by
' the already-read data in the reusable I/O buffer.

'================================================
' SendIrpReadResponse
'================================================
Private Sub SendIrpReadResponse(ByVal devId As Long, ByVal completionId As Long, ByVal sts As Long, ByVal got As Long)
    Dim hdr() As Byte
    hdr = NewBytes(20)
    PutU16LE hdr, 0, RDPDR_CTYP_CORE
    PutU16LE hdr, 2, PAKID_CORE_DEVICE_IOCOMPLETION
    PutU32LE hdr, 4, devId
    PutU32LE hdr, 8, completionId
    PutU32LE hdr, 12, sts
    PutU32LE hdr, 16, got
    If got > 0 Then
        SendRdpdrParts hdr, 20, mIoBuf, got
    Else
        SendRdpdr hdr
    End If
#If DEBUG_BUILD Then
    ClipDiag "rdpdr rsp comp=" & completionId & " status=0x" & Hex$(sts) & " len=" & (4 + got)
#End If
End Sub

'================================================
' HandleIrp
'================================================
Private Sub HandleIrp(ByRef b() As Byte, ByVal n As Long)
    Dim devId  As Long
    Dim fileId As Long
    Dim compId As Long
    Dim major  As Long
    Dim minor  As Long
    If n < 24 Then Exit Sub
    devId = U32LE(b, 4)
    fileId = U32LE(b, 8)
    compId = U32LE(b, 12)
    major = U32LE(b, 16)
    minor = U32LE(b, 20)
#If DEBUG_BUILD Then
    ClipDiag "rdpdr irp major=" & major & " minor=" & minor & " dev=" & devId & _
             " file=" & fileId & " comp=" & compId & " len=" & n
#End If
    If devId <> RDPDR_DRIVE_ID Or Not mShareActive Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL
        Exit Sub
    End If
    Select Case major
        Case IRP_MJ_CREATE
            HandleCreate b, n, devId, compId
        Case IRP_MJ_CLOSE
            HandleClose fileId, devId, compId
        Case IRP_MJ_READ
            HandleRead b, n, fileId, devId, compId
        Case IRP_MJ_WRITE
            HandleWrite b, n, fileId, devId, compId
        Case IRP_MJ_QUERY_INFORMATION
            HandleQueryInfo b, n, fileId, devId, compId
        Case IRP_MJ_SET_INFORMATION
            HandleSetInfo b, n, fileId, devId, compId
        Case IRP_MJ_QUERY_VOLUME_INFORMATION
            HandleQueryVolume b, n, devId, compId
        Case IRP_MJ_DIRECTORY_CONTROL
            If minor = IRP_MN_QUERY_DIRECTORY Then
                HandleQueryDirectory b, n, fileId, devId, compId
            Else
                SendIrpSmall devId, compId, STATUS_NOT_SUPPORTED, 4
            End If
        Case IRP_MJ_DEVICE_CONTROL
            SendIrpSmall devId, compId, STATUS_SUCCESS, 4
        Case IRP_MJ_LOCK_CONTROL
            SendIrpSmall devId, compId, STATUS_SUCCESS, 4
        Case Else
            SendIrpSmall devId, compId, STATUS_NOT_SUPPORTED
    End Select
End Sub

'================================================
' SeekHandle
'================================================
Private Function SeekHandle(ByVal h As Long, ByVal lo As Long, ByVal hi As Long) As Boolean
    Dim high As Long
    Dim ret  As Long
    If h = 0 Or h = INVALID_HANDLE_VALUE Then Exit Function
    high = hi
    ret = SetFilePointer(h, lo, high, FILE_BEGIN)
    If ret = -1 And Err.LastDllError <> 0 Then Exit Function
    SeekHandle = True
End Function

' Converts an unsigned 32-bit lo/hi file offset pair into a Double.

'================================================
' OffsetValue
'================================================
Private Function OffsetValue(ByVal lo As Long, ByVal hi As Long) As Double
    Dim dLo As Double
    Dim dHi As Double
    dLo = lo
    If dLo < 0 Then dLo = dLo + 4294967296#
    dHi = hi
    If dHi < 0 Then dHi = dHi + 4294967296#
    OffsetValue = dHi * 4294967296# + dLo
End Function

' Seeks a slot only when the requested offset differs from the cached position.

'================================================
' SeekSlot
'================================================
Private Function SeekSlot(ByVal idx As Long, ByVal lo As Long, ByVal hi As Long) As Boolean
    Dim want As Double
    If idx < 0 Then Exit Function
    want = OffsetValue(lo, hi)
    If mFiles(idx).PosValid And mFiles(idx).Pos = want Then
        SeekSlot = True
        Exit Function
    End If
    If Not SeekHandle(mFiles(idx).Handle, lo, hi) Then Exit Function
    mFiles(idx).PosValid = True
    mFiles(idx).Pos = want
    SeekSlot = True
End Function

'================================================
' HandleCreate
'================================================
Private Sub HandleCreate(ByRef b() As Byte, ByVal n As Long, ByVal devId As Long, ByVal compId As Long)
    Dim desired     As Long
    Dim attrs       As Long
    Dim shareMode   As Long
    Dim disp        As Long
    Dim options     As Long
    Dim plen        As Long
    Dim rel         As String
    Dim full        As String
    Dim isRoot      As Boolean
    Dim isDir       As Boolean
    Dim exists      As Boolean
    Dim existingDir As Boolean
    Dim fattr       As Long
    Dim newFile     As Boolean
    Dim h           As Long
    Dim crDisp      As Long
    Dim flags       As Long
    Dim info        As Long
    Dim idx         As Long
    Dim fileId      As Long
    Dim out()       As Byte
    If n < 56 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 5
        Exit Sub
    End If
    desired = U32LE(b, 24)
    attrs = U32LE(b, 36)
    shareMode = U32LE(b, 40)
    disp = U32LE(b, 44)
    options = U32LE(b, 48)
    plen = U32LE(b, 52)
    If plen < 0 Or 56 + plen > n Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 5
        Exit Sub
    End If
    rel = FromUtf16Bytes(b, 56, plen)
    full = ResolveRdpdrPath(rel, False, isRoot)
    If Len(full) = 0 Then
        SendIrpSmall devId, compId, STATUS_OBJECT_NAME_NOT_FOUND, 5
        Exit Sub
    End If
    isDir = ((options And FILE_DIRECTORY_FILE) <> 0) Or isRoot
    fattr = FsAttrW(full)
    exists = (fattr <> INVALID_FILE_ATTRIBUTES)
    existingDir = False
    If exists Then existingDir = ((fattr And FILE_ATTRIBUTE_DIRECTORY) <> 0)
    newFile = False
    If exists Then
        If existingDir Then isDir = True
        If isDir And Not existingDir Then
            SendIrpSmall devId, compId, STATUS_NOT_A_DIRECTORY, 5
            Exit Sub
        End If
        If Not isDir And existingDir Then isDir = True
        If isDir And disp = FILE_CREATE Then
            SendIrpSmall devId, compId, STATUS_OBJECT_NAME_COLLISION, 5
            Exit Sub
        End If
    Else
        If isDir Then
            If disp = FILE_CREATE Or disp = FILE_OPEN_IF Then
                If WinCreateDirectoryW(full, 0) = 0 Then
                    SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 5
                    Exit Sub
                End If
                newFile = True
                exists = True
            Else
                SendIrpSmall devId, compId, STATUS_OBJECT_NAME_NOT_FOUND, 5
                Exit Sub
            End If
        End If
    End If
    h = 0
    If Not isDir Then
        Select Case disp
            Case FILE_SUPERSEDE: crDisp = CREATE_ALWAYS
            Case FILE_OPEN: crDisp = OPEN_EXISTING
            Case FILE_CREATE: crDisp = CREATE_NEW
            Case FILE_OPEN_IF: crDisp = OPEN_ALWAYS
            Case FILE_OVERWRITE: crDisp = TRUNCATE_EXISTING
            Case FILE_OVERWRITE_IF: crDisp = CREATE_ALWAYS
            Case Else: crDisp = OPEN_EXISTING
        End Select
        flags = attrs
        If flags = 0 Or flags = INVALID_FILE_ATTRIBUTES Then flags = FILE_ATTRIBUTE_NORMAL
        h = WinCreateFileW(full, desired, shareMode, 0, crDisp, flags, 0)
        If h = INVALID_HANDLE_VALUE Then
            SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 5
            Exit Sub
        End If
    End If
    If isDir Then
        If newFile Then info = 2 Else info = 1       ' FILE_CREATED / FILE_OPENED
    ElseIf exists Then
        If disp = FILE_OVERWRITE Or disp = FILE_OVERWRITE_IF Then
            info = 3                                  ' FILE_OVERWRITTEN
        ElseIf disp = FILE_SUPERSEDE Then
            info = 0                                  ' FILE_SUPERSEDED
        Else
            info = 1                                  ' FILE_OPENED
        End If
    Else
        info = 2                                      ' FILE_CREATED
    End If
    idx = AllocSlot()
    If idx < 0 Then
        If h <> 0 And h <> INVALID_HANDLE_VALUE Then CloseHandle h
        SendIrpSmall devId, compId, STATUS_TOO_MANY_OPENED_FILES, 5
        Exit Sub
    End If
    mNextFileId = mNextFileId + 1
    If mNextFileId <= 0 Then mNextFileId = 1
    fileId = mNextFileId
    mFiles(idx).FileId = fileId
    mFiles(idx).Handle = h
    mFiles(idx).Path = full
    mFiles(idx).IsDir = isDir
    mFiles(idx).DeletePending = ((options And FILE_DELETE_ON_CLOSE) <> 0)
    mFiles(idx).DesiredAccess = desired
    mFiles(idx).SharedAccess = shareMode
    mFiles(idx).PosValid = False
    mFiles(idx).Pos = 0
    out = NewBytes(5)
    PutU32LE out, 0, fileId
    out(4) = info And &HFF
    SendIrpResponse devId, compId, STATUS_SUCCESS, out
#If DEBUG_BUILD Then
    ClipDiag "rdpdr create path=" & full & " dir=" & CStr(isDir) & " id=" & fileId
#End If
End Sub

'================================================
' HandleClose
'================================================
Private Sub HandleClose(ByVal fileId As Long, ByVal devId As Long, ByVal compId As Long)
    Dim idx   As Long
    Dim sts   As Long
    Dim out() As Byte
    idx = FindSlot(fileId)
    If idx < 0 Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 4
        Exit Sub
    End If
    sts = STATUS_SUCCESS
    If mFindHandle(idx) <> 0 Then
        FindClose mFindHandle(idx)
        mFindHandle(idx) = 0
    End If
    If mFiles(idx).Handle <> 0 And mFiles(idx).Handle <> INVALID_HANDLE_VALUE Then
        CloseHandle mFiles(idx).Handle
        mFiles(idx).Handle = 0
    End If
    If mFiles(idx).DeletePending Then sts = DeleteSlotPath(idx)
    CloseSlot idx
    out = NewBytes(4)
    SendIrpResponse devId, compId, sts, out
End Sub

'================================================
' HandleRead
'================================================
Private Sub HandleRead(ByRef b() As Byte, ByVal n As Long, ByVal fileId As Long, ByVal devId As Long, ByVal compId As Long)
    Dim idx    As Long
    Dim length As Long
    Dim offLo  As Long
    Dim offHi  As Long
    Dim got    As Long
    If n < 36 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 4
        Exit Sub
    End If
    length = U32LE(b, 24)
    offLo = U32LE(b, 28)
    offHi = U32LE(b, 32)
    idx = FindSlot(fileId)
    If idx < 0 Or mFiles(idx).IsDir Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 4
        Exit Sub
    End If
    If length < 0 Or length > 16777216 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 4
        Exit Sub
    End If
    If length = 0 Then
        SendIrpSmall devId, compId, STATUS_SUCCESS, 4
        Exit Sub
    End If
    If Not SeekSlot(idx, offLo, offHi) Then
        SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 4
        Exit Sub
    End If
    EnsureIoCap length
    got = 0
    If ReadFile(mFiles(idx).Handle, VarPtr(mIoBuf(0)), length, got, 0) = 0 Then
        SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 4
        Exit Sub
    End If
    If got < 0 Or got > length Then got = 0
    If mFiles(idx).PosValid Then mFiles(idx).Pos = mFiles(idx).Pos + got
    SendIrpReadResponse devId, compId, STATUS_SUCCESS, got
End Sub

'================================================
' HandleWrite
'================================================
Private Sub HandleWrite(ByRef b() As Byte, ByVal n As Long, ByVal fileId As Long, ByVal devId As Long, ByVal compId As Long)
    Dim idx    As Long
    Dim length As Long
    Dim offLo  As Long
    Dim offHi  As Long
    Dim total  As Long
    Dim wrote  As Long
    Dim out()  As Byte
    If n < 56 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 5
        Exit Sub
    End If
    length = U32LE(b, 24)
    offLo = U32LE(b, 28)
    offHi = U32LE(b, 32)
    If length < 0 Or 56 + length > n Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 5
        Exit Sub
    End If
    idx = FindSlot(fileId)
    If idx < 0 Or mFiles(idx).IsDir Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 5
        Exit Sub
    End If
    If Not SeekSlot(idx, offLo, offHi) Then
        SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 5
        Exit Sub
    End If
    total = 0
    Do While total < length
        wrote = 0
        If WriteFile(mFiles(idx).Handle, VarPtr(b(56 + total)), length - total, wrote, 0) = 0 Then
            SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 5
            Exit Sub
        End If
        If wrote <= 0 Then Exit Do
        total = total + wrote
        If mFiles(idx).PosValid Then mFiles(idx).Pos = mFiles(idx).Pos + wrote
    Loop
    out = NewBytes(5)
    PutU32LE out, 0, total
    If total < length Then
        SendIrpResponse devId, compId, STATUS_UNSUCCESSFUL, out
    Else
        SendIrpResponse devId, compId, STATUS_SUCCESS, out
    End If
End Sub

'================================================
' HandleQueryInfo
'================================================
Private Sub HandleQueryInfo(ByRef b() As Byte, ByVal n As Long, ByVal fileId As Long, ByVal devId As Long, ByVal compId As Long)
    Dim cls   As Long
    Dim idx   As Long
    Dim attr  As WIN32_FILE_ATTRIBUTE_DATA
    Dim out() As Byte
    If n < 28 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 4
        Exit Sub
    End If
    cls = U32LE(b, 24)
    idx = FindSlot(fileId)
    If idx < 0 Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 4
        Exit Sub
    End If
    If WinGetFileAttributesExW(mFiles(idx).Path, 0, attr) = 0 Then
        SendIrpSmall devId, compId, MapWin32Error(Err.LastDllError), 4
        Exit Sub
    End If
    Select Case cls
        Case FileBasicInformation
            out = NewBytes(40)
            PutU32LE out, 0, 36
            PutU32LE out, 4, attr.ftCreationTimeLo
            PutU32LE out, 8, attr.ftCreationTimeHi
            PutU32LE out, 12, attr.ftLastAccessTimeLo
            PutU32LE out, 16, attr.ftLastAccessTimeHi
            PutU32LE out, 20, attr.ftLastWriteTimeLo
            PutU32LE out, 24, attr.ftLastWriteTimeHi
            PutU32LE out, 28, attr.ftLastWriteTimeLo
            PutU32LE out, 32, attr.ftLastWriteTimeHi
            PutU32LE out, 36, attr.dwFileAttributes
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case FileStandardInformation
            out = NewBytes(26)
            PutU32LE out, 0, 22
            PutU32LE out, 4, attr.nFileSizeLow
            PutU32LE out, 8, attr.nFileSizeHigh
            PutU32LE out, 12, attr.nFileSizeLow
            PutU32LE out, 16, attr.nFileSizeHigh
            PutU32LE out, 20, 1
            out(24) = BoolBit(mFiles(idx).DeletePending)
            out(25) = BoolBit(mFiles(idx).IsDir)
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case FileAttributeTagInformation
            out = NewBytes(12)
            PutU32LE out, 0, 8
            PutU32LE out, 4, attr.dwFileAttributes
            PutU32LE out, 8, 0
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case Else
            SendIrpSmall devId, compId, STATUS_NOT_SUPPORTED, 4
    End Select
End Sub

'================================================
' HandleSetInfo
'================================================
Private Sub HandleSetInfo(ByRef b() As Byte, ByVal n As Long, ByVal fileId As Long, ByVal devId As Long, ByVal compId As Long)
    Dim cls     As Long
    Dim dlen    As Long
    Dim dataOff As Long
    Dim idx     As Long
    Dim sts     As Long
    Dim out()   As Byte
    Dim rel     As String
    Dim newFull As String
    Dim isRoot  As Boolean
    Dim nameLen As Long
    Dim replace As Boolean
    Dim sizeLo  As Long
    Dim sizeHi  As Long
    Dim delByte As Long
    Dim flags   As Long
    Dim newH    As Long
    Dim fattr   As Long
    If n < 32 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 4
        Exit Sub
    End If
    cls = U32LE(b, 24)
    dlen = U32LE(b, 28)
    dataOff = 56
    If dlen < 0 Or dataOff + dlen > n Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 4
        Exit Sub
    End If
    idx = FindSlot(fileId)
    If idx < 0 Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 4
        Exit Sub
    End If
    sts = STATUS_SUCCESS
    Select Case cls
        Case FileBasicInformation
            If dlen < 36 Then
                sts = STATUS_INVALID_PARAMETER
            Else
                fattr = U32LE(b, dataOff + 32)
                If fattr <> 0 And fattr <> INVALID_FILE_ATTRIBUTES Then
                    If WinSetFileAttributesW(mFiles(idx).Path, fattr) = 0 Then
                        sts = MapWin32Error(Err.LastDllError)
                    End If
                End If
            End If
        Case FileAllocationInformation, FileEndOfFileInformation
            If dlen < 8 Then
                sts = STATUS_INVALID_PARAMETER
            ElseIf mFiles(idx).IsDir Then
                sts = STATUS_INVALID_PARAMETER
            Else
                sizeLo = U32LE(b, dataOff)
                sizeHi = U32LE(b, dataOff + 4)
                If Not SeekSlot(idx, sizeLo, sizeHi) Then
                    sts = MapWin32Error(Err.LastDllError)
                ElseIf SetEndOfFile(mFiles(idx).Handle) = 0 Then
                    sts = MapWin32Error(Err.LastDllError)
                Else
                    mFiles(idx).PosValid = False
                End If
            End If
        Case FileDispositionInformation
            If dlen >= 1 Then delByte = b(dataOff) And &HFF Else delByte = 1
            If delByte <> 0 Then
                If IsRootPath(mFiles(idx).Path) Then
                    sts = STATUS_ACCESS_DENIED
                ElseIf mFiles(idx).IsDir And Not DirIsEmptyW(mFiles(idx).Path) Then
                    sts = STATUS_DIRECTORY_NOT_EMPTY
                Else
                    mFiles(idx).DeletePending = True
                End If
            Else
                mFiles(idx).DeletePending = False
            End If
        Case FileRenameInformation
            If dlen < 6 Then
                sts = STATUS_INVALID_PARAMETER
            Else
                replace = ((b(dataOff) And &HFF) <> 0)
                nameLen = U32LE(b, dataOff + 2)
                If nameLen < 0 Or 6 + nameLen > dlen Or (nameLen Mod 2) <> 0 Then
                    sts = STATUS_INVALID_PARAMETER
                Else
                    rel = FromUtf16Bytes(b, dataOff + 6, nameLen)
                    newFull = ResolveRdpdrPath(rel, False, isRoot)
                    If Len(newFull) = 0 Or isRoot Then
                        sts = STATUS_OBJECT_NAME_NOT_FOUND
                    ElseIf IsRootPath(mFiles(idx).Path) Then
                        sts = STATUS_ACCESS_DENIED
                    ElseIf FsExistsW(newFull) And Not replace Then
                        sts = STATUS_OBJECT_NAME_COLLISION
                    Else
                        If mFindHandle(idx) <> 0 Then
                            FindClose mFindHandle(idx)
                            mFindHandle(idx) = 0
                        End If
                        If mFiles(idx).Handle <> 0 And mFiles(idx).Handle <> INVALID_HANDLE_VALUE Then
                            CloseHandle mFiles(idx).Handle
                            mFiles(idx).Handle = 0
                        End If
                        mFiles(idx).PosValid = False
                        flags = 0
                        If replace Then flags = MOVEFILE_REPLACE_EXISTING
                        If WinMoveFileExW(mFiles(idx).Path, newFull, flags) = 0 Then
                            sts = MapWin32Error(Err.LastDllError)
                        Else
                            mFiles(idx).Path = newFull
                            If Not mFiles(idx).IsDir Then
                                newH = WinCreateFileW(newFull, mFiles(idx).DesiredAccess, mFiles(idx).SharedAccess, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
                                If newH <> INVALID_HANDLE_VALUE Then mFiles(idx).Handle = newH
                            End If
                        End If
                    End If
                End If
            End If
        Case Else
            sts = STATUS_NOT_SUPPORTED
    End Select
    out = NewBytes(4)
    PutU32LE out, 0, dlen
    SendIrpResponse devId, compId, sts, out
End Sub

'================================================
' HandleQueryDirectory
'================================================
Private Sub HandleQueryDirectory(ByRef b() As Byte, ByVal n As Long, ByVal fileId As Long, ByVal devId As Long, ByVal compId As Long)
    Dim cls       As Long
    Dim initial   As Boolean
    Dim plen      As Long
    Dim rel       As String
    Dim full      As String
    Dim isRoot    As Boolean
    Dim idx       As Long
    Dim h         As Long
    Dim fd        As WIN32_FIND_DATAW
    Dim nm        As String
    Dim nmBytes() As Byte
    Dim nameLen   As Long
    Dim out()     As Byte
    Dim sts       As Long
    Dim total     As Long
    Dim off       As Long
    Dim errCode   As Long
    If n < 56 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 5
        Exit Sub
    End If
    cls = U32LE(b, 24)
    initial = ((b(28) And &HFF) <> 0)
    plen = U32LE(b, 29)
    If plen < 0 Or 56 + plen > n Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 5
        Exit Sub
    End If
    idx = FindSlot(fileId)
    If idx < 0 Or Not mFiles(idx).IsDir Then
        SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 5
        Exit Sub
    End If
    sts = STATUS_SUCCESS
#If DEBUG_BUILD Then
    ClipDiag "rdpdr dirq file=" & fileId & " cls=" & cls & " init=" & CStr(initial) & _
             " plen=" & plen & " find=" & mFindHandle(idx)
#End If
    If initial Then
        If mFindHandle(idx) <> 0 Then
            FindClose mFindHandle(idx)
            mFindHandle(idx) = 0
        End If
        rel = FromUtf16Bytes(b, 56, plen)
        If Len(rel) = 0 Then rel = "*"
        If Right$(rel, 1) = "\" Or Right$(rel, 1) = "/" Then rel = rel & "*"
        full = ResolveRdpdrPath(rel, True, isRoot)
        If Len(full) = 0 Then
            SendIrpSmall devId, compId, STATUS_OBJECT_NAME_NOT_FOUND, 5
            Exit Sub
        End If
        h = WinFindFirstFileW(full, mFindData(idx))
        If h = INVALID_HANDLE_VALUE Then
            errCode = Err.LastDllError
            sts = MapWin32Error(errCode)
            If sts = STATUS_SUCCESS Then sts = STATUS_UNSUCCESSFUL
#If DEBUG_BUILD Then
            ClipDiag "rdpdr dirq first fail err=" & errCode & " sts=0x" & Hex$(sts) & " full=" & full
#End If
            SendIrpSmall devId, compId, sts, 5
            Exit Sub
        End If
        mFindHandle(idx) = h
    Else
        If mFindHandle(idx) = 0 Then
            SendIrpSmall devId, compId, STATUS_UNSUCCESSFUL, 5
            Exit Sub
        End If
        If FindNextFileW(mFindHandle(idx), mFindData(idx)) = 0 Then
            errCode = Err.LastDllError
            sts = MapWin32Error(errCode)
            If sts = STATUS_SUCCESS Then sts = STATUS_NO_MORE_FILES
#If DEBUG_BUILD Then
            ClipDiag "rdpdr dirq next fail err=" & errCode & " sts=0x" & Hex$(sts)
#End If
            SendIrpSmall devId, compId, sts, 5
            Exit Sub
        End If
    End If
    fd = mFindData(idx)
    nm = FindNameW(fd)
    nmBytes = Utf16LeBytes(nm)
    nameLen = ArrayLen(nmBytes)
    Select Case cls
        Case FileDirectoryInformation
            out = NewBytes(4 + 64 + nameLen)
            PutU32LE out, 0, 64 + nameLen
            off = 4
            PutU32LE out, off, 0: off = off + 4
            PutU32LE out, off, 0: off = off + 4
            PutU32LE out, off, fd.ftCreationTimeLo: off = off + 4
            PutU32LE out, off, fd.ftCreationTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastAccessTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastAccessTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeHi: off = off + 4
            PutU32LE out, off, fd.nFileSizeLow: off = off + 4
            PutU32LE out, off, fd.nFileSizeHigh: off = off + 4
            PutU32LE out, off, fd.nFileSizeLow: off = off + 4
            PutU32LE out, off, fd.nFileSizeHigh: off = off + 4
            PutU32LE out, off, fd.dwFileAttributes: off = off + 4
            PutU32LE out, off, nameLen: off = off + 4
            If nameLen > 0 Then CopyMemory VarPtr(out(off)), VarPtr(nmBytes(0)), nameLen
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case FileFullDirectoryInformation
            out = NewBytes(4 + 68 + nameLen)
            PutU32LE out, 0, 68 + nameLen
            off = 4
            PutU32LE out, off, 0: off = off + 4
            PutU32LE out, off, 0: off = off + 4
            PutU32LE out, off, fd.ftCreationTimeLo: off = off + 4
            PutU32LE out, off, fd.ftCreationTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastAccessTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastAccessTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeHi: off = off + 4
            PutU32LE out, off, fd.nFileSizeLow: off = off + 4
            PutU32LE out, off, fd.nFileSizeHigh: off = off + 4
            PutU32LE out, off, fd.nFileSizeLow: off = off + 4
            PutU32LE out, off, fd.nFileSizeHigh: off = off + 4
            PutU32LE out, off, fd.dwFileAttributes: off = off + 4
            PutU32LE out, off, nameLen: off = off + 4
            PutU32LE out, off, 0: off = off + 4
            If nameLen > 0 Then CopyMemory VarPtr(out(off)), VarPtr(nmBytes(0)), nameLen
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case FileBothDirectoryInformation
            out = NewBytes(4 + 93 + nameLen)
            PutU32LE out, 0, 93 + nameLen
            off = 4
            PutU32LE out, off, 0: off = off + 4
            PutU32LE out, off, 0: off = off + 4
            PutU32LE out, off, fd.ftCreationTimeLo: off = off + 4
            PutU32LE out, off, fd.ftCreationTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastAccessTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastAccessTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeHi: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeLo: off = off + 4
            PutU32LE out, off, fd.ftLastWriteTimeHi: off = off + 4
            PutU32LE out, off, fd.nFileSizeLow: off = off + 4
            PutU32LE out, off, fd.nFileSizeHigh: off = off + 4
            PutU32LE out, off, fd.nFileSizeLow: off = off + 4
            PutU32LE out, off, fd.nFileSizeHigh: off = off + 4
            PutU32LE out, off, fd.dwFileAttributes: off = off + 4
            PutU32LE out, off, nameLen: off = off + 4
            PutU32LE out, off, 0: off = off + 4
            out(off) = 0: off = off + 1
            off = off + 24
            If nameLen > 0 Then CopyMemory VarPtr(out(off)), VarPtr(nmBytes(0)), nameLen
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case FileNamesInformation
            out = NewBytes(4 + 12 + nameLen)
            PutU32LE out, 0, 12 + nameLen
            PutU32LE out, 4, 0
            PutU32LE out, 8, 0
            PutU32LE out, 12, nameLen
            If nameLen > 0 Then CopyMemory VarPtr(out(16)), VarPtr(nmBytes(0)), nameLen
            SendIrpResponse devId, compId, STATUS_SUCCESS, out
        Case Else
            SendIrpSmall devId, compId, STATUS_NOT_SUPPORTED, 5
    End Select
End Sub

'================================================
' HandleQueryVolume
'================================================
Private Sub HandleQueryVolume(ByRef b() As Byte, ByVal n As Long, ByVal devId As Long, ByVal compId As Long)
    Dim cls        As Long
    Dim sectors    As Long
    Dim bytesPer   As Long
    Dim freeClus   As Long
    Dim totalClus  As Long
    Dim label()    As Byte
    Dim diskType() As Byte
    Dim out()      As Byte
    Dim sts        As Long
    If n < 28 Then
        SendIrpSmall devId, compId, STATUS_INVALID_PARAMETER, 4
        Exit Sub
    End If
    cls = U32LE(b, 24)
    sectors = 8
    bytesPer = 512
    freeClus = 500000
    totalClus = 1000000
    If Len(mRoot) > 0 Then
        If WinGetDiskFreeSpaceW(mRoot, sectors, bytesPer, freeClus, totalClus) = 0 Then
            sectors = 8
            bytesPer = 512
            freeClus = 500000
            totalClus = 1000000
        End If
    End If
    Select Case cls
        Case FileFsVolumeInformation
            label = Utf16LeBytes(RDPDR_SHARE_NAME & vbNullChar)
            out = NewBytes(4 + 17 + ArrayLen(label))
            PutU32LE out, 0, 17 + ArrayLen(label)
            PutU32LE out, 4, 0
            PutU32LE out, 8, 0
            PutU32LE out, 12, &H12345678
            PutU32LE out, 16, ArrayLen(label)
            out(20) = 0
            If ArrayLen(label) > 0 Then CopyMemory VarPtr(out(21)), VarPtr(label(0)), ArrayLen(label)
            sts = STATUS_SUCCESS
        Case FileFsSizeInformation
            out = NewBytes(28)
            PutU32LE out, 0, 24
            PutU32LE out, 4, totalClus
            PutU32LE out, 8, 0
            PutU32LE out, 12, freeClus
            PutU32LE out, 16, 0
            PutU32LE out, 20, sectors
            PutU32LE out, 24, bytesPer
            sts = STATUS_SUCCESS
        Case FileFsAttributeInformation
            diskType = Utf16LeBytes("NTFS" & vbNullChar)
            out = NewBytes(4 + 12 + ArrayLen(diskType))
            PutU32LE out, 0, 12 + ArrayLen(diskType)
            PutU32LE out, 4, &H7&
            PutU32LE out, 8, 255
            PutU32LE out, 12, ArrayLen(diskType)
            If ArrayLen(diskType) > 0 Then CopyMemory VarPtr(out(16)), VarPtr(diskType(0)), ArrayLen(diskType)
            sts = STATUS_SUCCESS
        Case FileFsFullSizeInformation
            out = NewBytes(36)
            PutU32LE out, 0, 32
            PutU32LE out, 4, totalClus
            PutU32LE out, 8, 0
            PutU32LE out, 12, freeClus
            PutU32LE out, 16, 0
            PutU32LE out, 20, freeClus
            PutU32LE out, 24, 0
            PutU32LE out, 28, sectors
            PutU32LE out, 32, bytesPer
            sts = STATUS_SUCCESS
        Case FileFsDeviceInformation
            out = NewBytes(12)
            PutU32LE out, 0, 8
            PutU32LE out, 4, 7
            PutU32LE out, 8, 0
            sts = STATUS_SUCCESS
        Case Else
            out = NewBytes(4)
            sts = STATUS_UNSUCCESSFUL
    End Select
    SendIrpResponse devId, compId, sts, out
End Sub

'================================================
' MapWin32Error
'================================================
Private Function MapWin32Error(ByVal errCode As Long) As Long
    Select Case errCode
        Case 2: MapWin32Error = STATUS_NO_SUCH_FILE
        Case 3: MapWin32Error = STATUS_OBJECT_PATH_NOT_FOUND
        Case 5: MapWin32Error = STATUS_ACCESS_DENIED
        Case 6: MapWin32Error = STATUS_UNSUCCESSFUL
        Case 18: MapWin32Error = STATUS_NO_MORE_FILES
        Case 32: MapWin32Error = STATUS_ACCESS_DENIED
        Case 80, 183: MapWin32Error = STATUS_OBJECT_NAME_COLLISION
        Case 112: MapWin32Error = STATUS_DISK_FULL
        Case 145: MapWin32Error = STATUS_DIRECTORY_NOT_EMPTY
        Case 267: MapWin32Error = STATUS_NOT_A_DIRECTORY
        Case Else: MapWin32Error = STATUS_UNSUCCESSFUL
    End Select
End Function

#If DEBUG_BUILD Then
' Test hook: resolve a server path against a temporary root without touching
' device state, so the traversal/colon/wildcard guards can be self-tested.

'================================================
' RdpdrTestPath
'================================================
Public Function RdpdrTestPath(ByVal root As String, ByVal rel As String, ByVal allowWildcard As Boolean, ByRef isRoot As Boolean) As String
    Dim oldRoot As String
    oldRoot = mRoot
    mRoot = NormalizeRoot(root)
    RdpdrTestPath = ResolveRdpdrPath(rel, allowWildcard, isRoot)
    mRoot = oldRoot
End Function

'================================================
' RdpdrTestBeginCapture
'================================================
Public Sub RdpdrTestBeginCapture()
    mTestCapture = True
    mTestCaptureLen = 0
End Sub

'================================================
' RdpdrTestEndCapture
'================================================
Public Function RdpdrTestEndCapture() As String
    mTestCapture = False
    If mTestCaptureLen > 0 Then
        RdpdrTestEndCapture = HexEncode(DerBytes(mTestCaptureBuf, 0, mTestCaptureLen))
    End If
    mTestCaptureLen = 0
End Function

'================================================
' RdpdrTestSend
'================================================
Public Sub RdpdrTestSend(ByRef body() As Byte)
    SendRdpdr body
End Sub

'================================================
' RdpdrTestSendParts
'================================================
Public Sub RdpdrTestSendParts(ByRef p1() As Byte, ByVal n1 As Long, ByRef p2() As Byte, ByVal n2 As Long)
    SendRdpdrParts p1, n1, p2, n2
End Sub

'================================================
' RdpdrTestRx
'================================================
Public Function RdpdrTestRx(ByVal hexData As String, ByVal chunkSize As Long) As String
    Dim src() As Byte
    Dim off As Long
    Dim take As Long
    src = HexDecode(hexData)
    mRxLen = 0
    If chunkSize < 1 Then chunkSize = 1
    off = 0
    Do While off < ArrayLen(src)
        take = ArrayLen(src) - off
        If take > chunkSize Then take = chunkSize
        RxAppendFrom src, off, take
        off = off + take
    Loop
    If mRxLen > 0 Then RdpdrTestRx = HexEncode(DerBytes(mRx, 0, mRxLen))
    mRxLen = 0
End Function

'================================================
' RdpdrTestRxBench
'================================================
Public Function RdpdrTestRxBench(ByVal total As Long, ByVal iters As Long) As Long
    Dim src() As Byte
    Dim i As Long
    Dim done As Long
    Dim take As Long
    ReDim src(0 To RDPDR_CHUNK - 1)
    For i = 0 To RDPDR_CHUNK - 1
        src(i) = (i * 7 + 1) And &HFF
    Next i
    For i = 1 To iters
        mRxLen = 0
        done = 0
        Do While done < total
            take = total - done
            If take > RDPDR_CHUNK Then take = RDPDR_CHUNK
            RxAppendFrom src, 0, take
            done = done + take
        Loop
    Next i
    RdpdrTestRxBench = mRxLen
    mRxLen = 0
End Function

'================================================
' RdpdrTestFrameBench
'================================================
Public Sub RdpdrTestFrameBench(ByRef body() As Byte)
    mTestSink = True
    SendRdpdr body
    mTestSink = False
End Sub

#End If
