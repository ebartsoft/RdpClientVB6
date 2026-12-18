Attribute VB_Name = "modClipboard"
Option Explicit

' RDP clipboard (MS-RDPECLIP) over the cliprdr virtual channel: text, images
' and local files (announced as FileGroupDescriptorW and streamed on paste).
Private Const CB_MONITOR_READY As Long = &H1
Private Const CB_FORMAT_LIST As Long = &H2
Private Const CB_FORMAT_LIST_RESPONSE As Long = &H3
Private Const CB_FORMAT_DATA_REQUEST As Long = &H4
Private Const CB_FORMAT_DATA_RESPONSE As Long = &H5
Private Const CB_TEMP_DIRECTORY As Long = &H6
Private Const CB_CLIP_CAPS As Long = &H7
Private Const CB_FILECONTENTS_REQUEST As Long = &H8
Private Const CB_FILECONTENTS_RESPONSE As Long = &H9
Private Const CB_LOCK_CLIPDATA As Long = &HA
Private Const CB_UNLOCK_CLIPDATA As Long = &HB
Private Const CB_RESPONSE_OK As Long = &H1
Private Const CB_RESPONSE_FAIL As Long = &H2
Private Const CB_USE_LONG_FORMAT_NAMES As Long = &H2
Private Const CB_STREAM_FILECLIP_ENABLED As Long = &H4
Private Const CB_FILECLIP_NO_FILE_PATHS As Long = &H8
Private Const FILECONTENTS_SIZE As Long = &H1
Private Const FILECONTENTS_RANGE As Long = &H2
Private Const CLIP_FMT_TEXT As Long = 1
Private Const CLIP_FMT_UNICODE As Long = 13
' Image formats (MS-RDPECLIP uses the standard clipboard ids for these).
Private Const CLIP_FMT_DIB As Long = 8
Private Const CLIP_FMT_DIBV5 As Long = 17
Private Const CLIP_FMT_HDROP As Long = 15
Private Const CLIP_FMT_FGDW As Long = &HC013&
Private Const CLIP_FMT_FGD As Long = &HC003&
' The two companion formats Windows advertises with FileGroupDescriptorW.
' The ids are local only; the server maps them by name.
Private Const CLIP_FMT_FILECONTENTS As Long = &HC014&
Private Const CLIP_FMT_DROPEFFECT As Long = &HC015&
' CLIPRDR FILEDESCRIPTORW: 592 bytes, cFileName at 72, nFileSizeHigh at 64.
' Unlike the shell version it has no cAlternateFileName field.
Private Const FD_SIZE As Long = 592
Private Const FD_NAME_OFF As Long = 72
Private Const MAX_OUT_FILES As Long = 4096
Private Const MAX_OUT_NAME As Long = 259
Private Const FD_SIZEHIGH_OFF As Long = 64
Private Const FD_FLAGS As Long = &H4&          ' FD_ATTRIBUTES
Private Const FD_FILESIZE As Long = &H40&      ' FD_FILESIZE
Private Const FD_WRITESTIME As Long = &H20&    ' FD_WRITESTIME
Private Const FD_PROGRESSUI As Long = &H4000&  ' FD_PROGRESSUI
Private Const CHANNEL_PACKET_COMPRESSED As Long = &H200000
' One static-virtual-channel chunk carries at most 1600 bytes including the
' 8-byte CHANNEL_PDU_HEADER, so larger cliprdr PDUs (images) are fragmented.
Private Const CLIP_CHUNK As Long = 1592
Private Const CLIP_BATCH As Long = 48000   ' framed bytes per socket write
' The server acknowledges every Format List with CB_FORMAT_LIST_RESPONSE.  A
' lost or ignored list leaves the remote clipboard without our formats (Paste
' greyed), so an unacknowledged list is resent from the same bytes.
Private Const LIST_RETRY_MS As Long = 1500
Private Const LIST_MAX_TRIES As Long = 3
Private mStarted          As Boolean
Private mCapsSent         As Boolean
Private mMonitorSent      As Boolean
Private mMonitorReady     As Boolean
Private mLongNames        As Boolean
Private mPollTick         As Long
Private mLastLocalText    As String
Private mDebug            As Boolean
Private mTempSent         As Boolean
Private mRx()             As Byte
Private mRxActive         As Boolean
Private mRxLen            As Long
Private mMsgTick          As Long
Private mRxCap            As Long
Private mTestMode         As Boolean
Private mTestLocalText    As String
Private mTestSink         As String
Private mTestLastMsg      As Long
Private mTestLastData()   As Byte
Private mTestLastLen      As Long
' Local image currently offered to the server (0 = none).
Private mImageFormat      As Long
Private mImageData()      As Byte
' Counts inbound clipboard messages (format list / data request / data
' response) so the GUI can show that something crossed the channel.
Private mMsgSeq           As Long
Private mNoBatch          As Boolean
' Files copied locally (CF_HDROP), announced as HDROP + FileGroupDescriptor.
Private mFileCount        As Long
Private mFilePaths()      As String
' Descriptor name per entry (relative for a folder tree: "dir\sub\file") and
' size in bytes; directories are size 0 and never served.
Private mFileNames()      As String
Private mFileSizes()      As Double
Private mFileCap          As Long
Private mFgd()            As Byte
' One file stays open while the server streams its contents.
Private mFileHandle       As Long
Private mFileStream       As Long
Private mClipDataId       As Long
' Concatenated paths of the files on the clipboard, so a different copy with the
' same file count is still announced.
Private mFileSig          As String
Private mLastSentFileSig  As String
' Clipboard sequence number, so the poller only acts on real changes.
Private mLastSeq          As Long
' Format of the data request that is in flight.
Private mPendingFormat    As Long
' What we last announced to the server, to avoid duplicate format lists.
Private mLastSentImageFmt As Long
Private mLastSentImageLen As Long
' Inbound format list, parsed once per PDU into id/name pairs.
Private mFmtCount         As Long
Private mFmtIds()         As Long
Private mFmtNames()       As String
' Whether this session has announced its clipboard at least once.  MS-RDPECLIP
' 1.3.2.1 step 5 requires that initial Format List even when it is empty; until
' it arrives the server keeps its own clipboard unmonitored.
Private mListSent         As Boolean
Private mListAck          As Boolean
Private mListTick         As Long
Private mListTries        As Long
Private mLastListData()   As Byte
Private mInFileId         As Long
' Virtual-file remote clipboard offer: metadata (FileGroupDescriptorW) is
' requested on remote copy, but each file is streamed directly to Explorer on
' local paste.  No temp files are staged.
Private mInCount          As Long
Private mInName()         As String
Private mInIsDir()        As Boolean
Private mInSize()         As Double
Private mInStream         As Long
Private mOfferValid       As Boolean
Private mOfferRaw()       As Byte
Private mOfferTotalBytes  As Double
Private mOfferBig         As Boolean
Private mOfferChecked     As Boolean
Private mOfferAllowed     As Boolean
Private mOleReqActive     As Boolean
Private mOleReqDone       As Boolean
Private mOleReqFail       As Boolean
Private mOleReqAbort      As Boolean
Private mOleReqData()     As Byte
Private mNotice           As String

'================================================
' ClipboardStart
'================================================
Public Sub ClipboardStart()
    ' A server-initiated reactivation sends Demand Active again (for example
    ' after a display-control resize).  The cliprdr channel keeps its state
    ' across that, and the server does not repeat its caps / monitor ready.
    ' Restarting the handshake here used to clear mMonitorReady for the rest of
    ' the session - the local poller stopped and nothing was ever announced
    ' again - and re-sending CLIP_CAPS / MONITOR_READY is a protocol violation
    ' that can make the server drop the channel.  ClipboardStop is the only
    ' place that resets this, and it runs when the session really ends.
    If mStarted Then Exit Sub
    mStarted = True
    mCapsSent = False
    mMonitorSent = False
    mMonitorReady = False
    mLongNames = False
    mPollTick = 0
    RxReset
    mImageFormat = 0
    mImageData = NewBytes(0)
    mPendingFormat = 0
    ' Empty, so the first RefreshLocalFormats announces whatever is on the
    ' clipboard when the server is ready to hear about it.
    mLastLocalText = ""
    mLastSentImageFmt = 0
    mLastSentImageLen = 0
    mLastSeq = GetClipboardSequenceNumber()
    mTempSent = False
    mMsgSeq = 0
    mListSent = False
    mListAck = False
    mListTick = 0
    mListTries = 0
    Erase mLastListData
    mInFileId = 0
    mInCount = 0
    Erase mInName
    Erase mInIsDir
    Erase mInSize
    mInStream = 0
    mOfferValid = False
    mOfferRaw = NewBytes(0)
    mOfferTotalBytes = 0
    mOfferBig = False
    mOfferChecked = False
    mOfferAllowed = False
    mOleReqActive = False
    mOleReqDone = False
    mOleReqFail = False
    mOleReqAbort = False
    mOleReqData = NewBytes(0)
    mNoBatch = (DbgEnv("RDP_CLIP_NOBATCH") = "1")
    mDebug = ClipTraceOn()
#If DEBUG_BUILD Then
    ClipTrace "start localLen=" & Len(GetLocalText()) & " chan=" & McsCliprdrChannel() & _
              " snd=" & McsSndChannel()
#End If
    ' The handshake is driven by the server's Monitor Ready (MS-RDPECLIP
    ' 1.3.2.1): client capabilities, temporary directory, then the local format
    ' list.  Sending the caps before the server is ready makes cliprdr ignore
    ' them, and then it never asks for files and mis-handles later lists.
End Sub

'================================================
' ClipboardStop
'================================================
Public Sub ClipboardStop()
    mStarted = False
    mCapsSent = False
    mMonitorSent = False
    mMonitorReady = False
    mTempSent = False
    mLastLocalText = ""
    RxReset
    mImageFormat = 0
    mImageData = NewBytes(0)
    mPendingFormat = 0
    mMsgSeq = 0
    mListSent = False
    mListAck = False
    mListTick = 0
    mListTries = 0
    Erase mLastListData
    mInFileId = 0
    mLastSentFileSig = ""
    mFileSig = ""
    mFileCount = 0
    mFileCap = 0
    Erase mFilePaths
    Erase mFileNames
    Erase mFileSizes
    mFgd = NewBytes(0)
    CloseFileStream
    DropOleOffer
End Sub

'================================================
' ClipboardRenderActive
'================================================
Public Function ClipboardRenderActive() As Boolean
    ClipboardRenderActive = mOleReqActive
End Function

' Drops the virtual-file offer, clears the local clipboard only while our OLE
' data object is still current, and resets the streamed-request state.

'================================================
' DropOleOffer
'================================================
Private Sub DropOleOffer()
    ClipOleDropOffer
    mOfferValid = False
    mOfferRaw = NewBytes(0)
    mOfferTotalBytes = 0
    mOfferBig = False
    mOfferChecked = False
    mOfferAllowed = False
    mInCount = 0
    Erase mInName
    Erase mInIsDir
    Erase mInSize
    mOleReqActive = False
    mOleReqDone = True
    mOleReqAbort = True
    mOleReqData = NewBytes(0)
End Sub

' Stores the server's FileGroupDescriptorW payload and registers the virtual
' file data object on the local clipboard.  No file contents are requested.

'================================================
' StoreFileOffer
'================================================
Private Sub StoreFileOffer(ByRef pdu() As Byte, ByVal off As Long, ByVal dataLen As Long)
    Dim n     As Long
    Dim i     As Long
    Dim o     As Long
    Dim nm    As String
    Dim raw() As Byte
    Dim dirs() As Boolean
    mInFileId = 0
    mPendingFormat = 0
    If dataLen < 4 Then
        mNotice = "clipboard files unavailable: bad file list reply"
        Exit Sub
    End If
    n = U32LE(pdu, off)
    If n <= 0 Or n > 256 Then
        mNotice = "clipboard files unavailable: bad file count"
        Exit Sub
    End If
    If 4 + n * FD_SIZE > dataLen Then
        mNotice = "clipboard files unavailable: truncated file list"
        Exit Sub
    End If
    ReDim dirs(0 To n - 1)
    ReDim mInName(0 To n - 1)
    ReDim mInIsDir(0 To n - 1)
    ReDim mInSize(0 To n - 1)
    mOfferTotalBytes = 0#
    mOfferBig = False
    For i = 0 To n - 1
        o = off + 4 + i * FD_SIZE
        mInSize(i) = U64DescAt(pdu, o + FD_SIZEHIGH_OFF)
        mInIsDir(i) = ((U32LE(pdu, o + 36) And FILE_ATTRIBUTE_DIRECTORY) <> 0)
        nm = SafeRelName(Utf16Fixed(pdu, o + FD_NAME_OFF, 260))
        If Len(nm) = 0 Then
            mNotice = "clipboard files unavailable: bad file name"
            mInCount = 0
            Erase mInName
            Erase mInIsDir
            Erase mInSize
            Exit Sub
        End If
        mInName(i) = nm
        dirs(i) = mInIsDir(i)
        If Not mInIsDir(i) Then
            mOfferTotalBytes = mOfferTotalBytes + mInSize(i)
            If mInSize(i) > 2000000000# Then mOfferBig = True
        End If
    Next i
    raw = NewBytes(dataLen)
    CopyMemory VarPtr(raw(0)), VarPtr(pdu(off)), dataLen
    If Not ClipOleSetOffer(raw, n, dirs) Then
        mNotice = "clipboard files unavailable: cannot register virtual files"
        mInCount = 0
        Erase mInName
        Erase mInIsDir
        Erase mInSize
        Exit Sub
    End If
    mInCount = n
    mOfferValid = True
    mOfferRaw = raw
    mOfferChecked = False
    mOfferAllowed = False
    mLastSeq = ClipOleClipSeq()
    mLastLocalText = ""
    mImageFormat = 0
    mImageData = NewBytes(0)
    mLastSentImageFmt = 0
    mLastSentImageLen = 0
    mFileCount = 0
    mFileCap = 0
    Erase mFilePaths
    Erase mFileNames
    Erase mFileSizes
    mFgd = NewBytes(0)
    mFileSig = ""
    mLastSentFileSig = ""
    mListAck = True
    mNotice = "remote clipboard has files - paste locally to download them"
#If DEBUG_BUILD Then
    ClipTrace "files offered as virtual clipboard n=" & n
#End If
End Sub

' Checks the descriptor guardrails once, when the first file stream starts.

'================================================
' ClipboardOleCheckOffer
'================================================
Private Function ClipboardOleCheckOffer() As Boolean
    Dim chk As Long
    If Not mOfferValid Then Exit Function
    If mOfferChecked Then
        ClipboardOleCheckOffer = mOfferAllowed
        Exit Function
    End If
    mOfferChecked = True
    mOfferAllowed = False
    If mOfferBig Then
        mNotice = "clipboard files refused: a file is larger than 2 GB"
        Exit Function
    End If
    chk = ClipPullCheck(mOfferTotalBytes, 0#, gClipPullMaxMB)
    If chk = 1 Then
        mNotice = "clipboard files refused: " & ClipMB(mOfferTotalBytes) & _
                      " exceeds the " & gClipPullMaxMB & " MB limit"
        Exit Function
    End If
    mOfferAllowed = True
    ClipboardOleCheckOffer = True
End Function

' Called by IDataObject::GetData(FileContents): start a remote file stream.

'================================================
' ClipboardOleBeginStream
'================================================
Public Function ClipboardOleBeginStream(ByVal index As Long, ByRef sizeBytes As Double) As Boolean
    If Not ClipboardOleCheckOffer() Then Exit Function
    If index < 0 Or index >= mInCount Then Exit Function
    If mInIsDir(index) Then Exit Function
    sizeBytes = mInSize(index)
    ClipboardOleBeginStream = True
End Function

' Fetches one range synchronously for IStream::Read.  The GUI timer and direct
' SessionPump calls drive the normal cliprdr request/response exchange while
' Explorer waits for bytes.

'================================================
' ClipboardOleFetchRange
'================================================
Public Function ClipboardOleFetchRange(ByVal index As Long, ByVal pos As Double, ByVal cb As Long, ByRef data() As Byte, ByRef got As Long, ByVal pStream As Long) As Boolean
    Dim report As String
    Dim rc     As Long
    Dim left   As Double
    data = NewBytes(0)
    got = 0
    If Not ClipboardOleCheckOffer() Then Exit Function
    If index < 0 Or index >= mInCount Or mInIsDir(index) Then Exit Function
    left = mInSize(index) - pos
    If left <= 0# Then
        ClipboardOleFetchRange = True
        Exit Function
    End If
    If CDbl(cb) > left Then cb = CLng(left)
    If cb > 262144 Then cb = 262144
    If cb <= 0 Then
        ClipboardOleFetchRange = True
        Exit Function
    End If
    If mOleReqActive Then Exit Function
    mOleReqActive = True
    mOleReqDone = False
    mOleReqFail = False
    mOleReqAbort = False
    mOleReqData = NewBytes(0)
    SendFileContentsReq index, FILECONTENTS_RANGE, CLng(pos), 0, cb
    Do While Not mOleReqDone
        If mOleReqAbort Or ClipOleStreamAborted(pStream) Then
            mOleReqActive = False
            Exit Function
        End If
        If Not mStarted Or Not mMonitorReady Or Not SessionIsOpen() Then
            mNotice = "clipboard file transfer failed: session closed"
            mOleReqActive = False
            Exit Function
        End If
        DoEvents
        If mOleReqDone Then Exit Do
        If mOleReqAbort Or ClipOleStreamAborted(pStream) Then
            mOleReqActive = False
            Exit Function
        End If
        If mStarted And mMonitorReady And SessionIsOpen() Then
            rc = SessionPump(0, report)
            If rc < 0 Then
                mNotice = "clipboard file transfer failed: connection lost"
                mOleReqActive = False
                Exit Function
            End If
        End If
        If Not mOleReqDone Then Sleep 10
    Loop
    mOleReqActive = False
    If mOleReqAbort Or ClipOleStreamAborted(pStream) Then Exit Function
    If mOleReqFail Then
        mNotice = "clipboard file transfer failed: server error"
        Exit Function
    End If
    data = mOleReqData
    got = ArrayLen(data)
    ClipboardOleFetchRange = True
#If DEBUG_BUILD Then
    ClipTrace "ole range idx=" & index & " pos=" & CLng(pos) & " cb=" & cb & " got=" & got
#End If
End Function

' Number of inbound clipboard messages since the session started.  The GUI polls
' it to announce "clipboard activity" without looking at any payload.

'================================================
' ClipboardMessageSeq
'================================================
Public Function ClipboardMessageSeq() As Long
    ClipboardMessageSeq = mMsgSeq
End Function

' ------------------------------------------------------------------ file stream state

'================================================
' ClipboardPullActive
'================================================
Public Function ClipboardPullActive() As Boolean
    ClipboardPullActive = mOleReqActive
End Function

' One-shot user-facing message (refused / cancelled / ready).  Reading clears it.

'================================================
' ClipboardTakeNotice
'================================================
Public Function ClipboardTakeNotice() As String
    ClipboardTakeNotice = mNotice
    mNotice = ""
End Function

' Session menu cancel aborts the range request currently feeding Explorer.

'================================================
' ClipboardCancelPull
'================================================
Public Sub ClipboardCancelPull()
    If Not mOleReqActive Then Exit Sub
    mOleReqAbort = True
    mNotice = "clipboard file transfer cancelled"
#If DEBUG_BUILD Then
    ClipTrace "ole range cancelled by user"
#End If
End Sub

' 0 = fits, 1 = over the configured cap, 2 = not enough free disk space.

'================================================
' ClipPullCheck
'================================================
Public Function ClipPullCheck(ByVal totalBytes As Double, ByVal freeBytes As Double, ByVal capMB As Long) As Long
    Const MARGIN As Double = 67108864#        ' 64 MB headroom
    If capMB > 0 Then
        If totalBytes > CDbl(capMB) * 1048576# Then
            ClipPullCheck = 1
            Exit Function
        End If
    End If
    If freeBytes > 0 Then
        If totalBytes + MARGIN > freeBytes Then
            ClipPullCheck = 2
        End If
    End If
End Function

'================================================
' ClipPullText
'================================================
Public Function ClipPullText(ByVal filesDone As Long, ByVal filesTotal As Long, ByVal doneBytes As Double, ByVal totalBytes As Double) As String
    Dim t As String
    t = "clipboard: receiving " & filesDone & "/" & filesTotal & " file(s)"
    If totalBytes > 0 Then t = t & ", " & ClipMB(doneBytes) & " of " & ClipMB(totalBytes)
    ClipPullText = t
End Function

'================================================
' ClipMB
'================================================
Private Function ClipMB(ByVal bytes As Double) As String
    If bytes >= 1073741824# Then
        ClipMB = Format$(bytes / 1073741824#, "0.00") & " GB"
    Else
        ClipMB = Format$(bytes / 1048576#, "0.0") & " MB"
    End If
End Function

' Called from the GUI timer; polls the local clipboard for changes.  The
' sequence number is cheap, so the text is only read when it really changed.

'================================================
' ClipboardPump
'================================================
Public Sub ClipboardPump()
    Dim seq As Long
    If Not mStarted Or Not mMonitorReady Then Exit Sub
    ' Format List acknowledgement watchdog.  This runs even when the local
    ' clipboard is idle: a list lost on a fresh or taken-over session is the
    ' case where the remote Paste menu ends up greyed with no local change to
    ' trigger another announce.
    If ClipListRetryDue(GetTickCount()) Then
        mListTries = mListTries + 1
        mListTick = GetTickCount()
#If DEBUG_BUILD Then
        ClipTrace "tx list retry " & mListTries
#End If
        SendClipPdu CB_FORMAT_LIST, 0, mLastListData
    End If
    If mOleReqActive Then Exit Sub
    seq = GetClipboardSequenceNumber()
    If ClipOleIsCurrent() Then
        mLastSeq = seq
        Exit Sub
    End If
    mPollTick = mPollTick + 1
    If mPollTick < 30 Then Exit Sub
    mPollTick = 0
    If ClipOleClipSeq() <> 0 Then DropOleOffer
    If seq = mLastSeq Then Exit Sub
    ' The sequence number is only written off once the read actually worked:
    ' otherwise a busy clipboard would silently swallow this copy for good.
    If RefreshLocalFormats() Then
        mLastSeq = seq
    Else
        mLastSeq = -1
    End If
End Sub

'================================================
' ClipListRetryDue
'================================================
Private Function ClipListRetryDue(ByVal nowTicks As Long) As Boolean
    ClipListRetryDue = mListSent And Not mListAck And mListTries < LIST_MAX_TRIES And (nowTicks - mListTick) > LIST_RETRY_MS
End Function

' Reads the local clipboard (text and/or image) and announces what is there.
' Returns False when the clipboard could not be read (another process held it),
' so the caller retries on the next tick instead of treating it as "empty".

'================================================
' RefreshLocalFormats
'================================================
Private Function RefreshLocalFormats() As Boolean
    Dim text    As String
    Dim imgLen  As Long
    Dim changed As Boolean
    If Not ReadLocalClipboard(text) Then Exit Function
    imgLen = ArrayLen(mImageData)
    If mImageFormat <> mLastSentImageFmt Then
        changed = True
    ElseIf imgLen <> mLastSentImageLen Then
        changed = True
    ElseIf text <> mLastLocalText Then
        changed = True
    ElseIf mFileSig <> mLastSentFileSig Then
        changed = True
    End If
    If Not changed Then
        RefreshLocalFormats = True
        Exit Function
    End If
    mLastLocalText = text
    mLastSentImageFmt = mImageFormat
    mLastSentImageLen = imgLen
    mLastSentFileSig = mFileSig
    SendFormatList text
    RefreshLocalFormats = True
End Function

' Parses one channel PDU.  Static virtual channel data carries an 8-byte
' CHANNEL_PDU_HEADER; the payload can be fragmented (FIRST/NEXT/LAST) and may
' be compressed with RDP 6.0/6.1 bulk compression.

'================================================
' ClipboardHandlePdu
'================================================
Public Sub ClipboardHandlePdu(ByRef pdu() As Byte)
    Dim o       As Long
    Dim n       As Long
    Dim vlen    As Long
    Dim chLen   As Long
    Dim flags   As Long
    Dim chData  As Long
    Dim chunk() As Byte
    Dim msg()   As Byte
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
        ' COMPRESS_RDP is not negotiated for cliprdr, so Windows sends plain
        ' PDUs.  If a server compresses anyway, drop it loudly rather than
        ' parsing compressed bytes as a cliprdr header.
        ClipLog "rx compressed channel data (unsupported)"
        Exit Sub
    End If
    chunk = DerBytes(pdu, chData, chLen)
    ' Reassemble fragmented messages before parsing the cliprdr header.  Images
    ' arrive as thousands of chunks, so the buffer grows geometrically instead
    ' of using Concat (which would copy the whole message every time).
    If (flags And 1) <> 0 Then
        RxReset
        mRxActive = True
        mMsgTick = GetTickCount()
    ElseIf Not mRxActive Then
        Exit Sub
    End If
    RxAppend chunk
    If (flags And 2) = 0 Then Exit Sub
    mRxActive = False
    ClipLog "rx " & mRxLen & " bytes in " & (GetTickCount() - mMsgTick) & " ms"
    msg = DerBytes(mRx, 0, mRxLen)
    RxReset
    ProcessClipPdu msg
End Sub

' Grows the reassembly buffer by doubling; mRxLen is the valid byte count.

'================================================
' RxAppend
'================================================
Private Sub RxAppend(ByRef d() As Byte)
    Dim n    As Long
    Dim need As Long
    Dim cap  As Long
    Dim i    As Long
    n = ArrayLen(d)
    If n <= 0 Then Exit Sub
    need = mRxLen + n
    If need > mRxCap Then
        cap = mRxCap
        If cap < 65536 Then cap = 65536
        Do While cap < need
            cap = cap * 2
        Loop
        ReDim Preserve mRx(0 To cap - 1)
        mRxCap = cap
    End If
    For i = 0 To n - 1
        mRx(mRxLen + i) = d(i)
    Next i
    mRxLen = need
End Sub

'================================================
' RxReset
'================================================
Private Sub RxReset()
    mRxLen = 0
    mRxActive = False
    If mRxCap = 0 Then mRx = NewBytes(0)
End Sub

'================================================
' ProcessClipPdu
'================================================
Private Sub ProcessClipPdu(ByRef b() As Byte)
    Dim n        As Long
    Dim msgType  As Long
    Dim msgFlags As Long
    Dim dataLen  As Long
    Dim dataOff  As Long
    Dim imgFmt   As Long
    Dim txtFmt   As Long
    n = ArrayLen(b)
    If n < 8 Then Exit Sub
    msgType = U16LE(b, 0)
    msgFlags = U16LE(b, 2)
    dataLen = U32LE(b, 4)
    dataOff = 8
    If dataLen < 0 Or dataOff + dataLen > n Then
        ClipLog "rx bad length " & dataLen & "/" & n
        Exit Sub
    End If
    Select Case msgType
        Case CB_CLIP_CAPS
            ClipLog "rx caps len=" & dataLen
            HandleCaps b, dataOff, dataLen
        Case CB_MONITOR_READY
#If DEBUG_BUILD Then
            ClipTrace "rx monitor ready"
#End If
            mMonitorReady = True
            If Not mCapsSent Then SendClientCaps
            If Not mTempSent Then SendTempDirectory
            SendMonitorReady
            If Not RefreshLocalFormats() Then mLastSeq = -1
            If Not mListSent Then
                ' Initial clipboard sync: an empty list is valid and tells the
                ' server that this endpoint's clipboard is now being monitored.
                SendFormatList GetLocalText()
            End If
            If DbgEnv("RDP_CLIP_PROBE") = "1" Then
                ClipLog "probe data request"
                SendDataRequest CLIP_FMT_UNICODE
            End If
        Case CB_FORMAT_LIST
            mMsgSeq = mMsgSeq + 1
            If mOleReqActive Then
                ' An Explorer paste read is waiting on a range reply; abort it
                ' cleanly rather than interleaving a new clipboard offer.
                mOleReqAbort = True
                mOleReqDone = True
                mPendingFormat = 0
                mInFileId = 0
                mNotice = "clipboard file transfer cancelled: remote clipboard changed"
                SendFormatListResponse
                Exit Sub
            End If
            If mOfferValid Or ClipOleIsCurrent() Then
                DropOleOffer
                mLastSeq = GetClipboardSequenceNumber()
            End If
            ParseFormatList b, dataOff, dataLen
#If DEBUG_BUILD Then
            ClipTrace "rx list n=" & mFmtCount & FormatListSummary()
#End If
            If mDebug Then ClipLog "rx flist " & HexEncode(DerBytes(b, dataOff, dataLen))
            SendFormatListResponse
            mInFileId = 0
            txtFmt = FirstTextFormat()
            If txtFmt <> 0 Then
                SendDataRequest txtFmt
            Else
                imgFmt = FirstImageFormat()
                If imgFmt <> 0 Then
                    SendDataRequest imgFmt
                Else
                    ' File copy: fetch only the small descriptor blob now.  The
                    ' virtual-file clipboard object requests no file contents
                    ' until a local paste asks for FileContents.
                    If gClipFiles Then mInFileId = FindFormatByName("FileGroupDescriptorW")
                    If mInFileId <> 0 Then SendDataRequest mInFileId
                End If
            End If
        Case CB_FORMAT_DATA_REQUEST
            mMsgSeq = mMsgSeq + 1
            If dataLen >= 4 Then
#If DEBUG_BUILD Then
                ClipTrace "rx data request fmt=" & Hex$(U32LE(b, dataOff))
#End If
            Else
#If DEBUG_BUILD Then
                ClipTrace "rx data request len=" & dataLen
#End If
            End If
            If dataLen >= 4 Then HandleDataRequest U32LE(b, dataOff)
        Case CB_FORMAT_DATA_RESPONSE
            mMsgSeq = mMsgSeq + 1
#If DEBUG_BUILD Then
            ClipTrace "rx data response len=" & dataLen & " flags=" & msgFlags
#End If
            If (msgFlags And CB_RESPONSE_FAIL) = 0 Then
                HandleDataResponse b, dataOff, dataLen
            ElseIf mInFileId <> 0 And mPendingFormat = mInFileId Then
                mPendingFormat = 0
                mInFileId = 0
                mNotice = "clipboard files unavailable: file list refused"
            End If
        Case CB_FILECONTENTS_REQUEST
            HandleFileContentsRequest b, dataOff, dataLen
        Case CB_FILECONTENTS_RESPONSE
            HandleInboundContents b, dataOff, dataLen, msgFlags
        Case CB_LOCK_CLIPDATA
            If dataLen >= 4 Then mClipDataId = U32LE(b, dataOff)
            ClipLog "rx lock clipdata " & mClipDataId
        Case CB_UNLOCK_CLIPDATA
            CloseFileStream
            ClipLog "rx unlock clipdata"
        Case CB_FORMAT_LIST_RESPONSE
            If (msgFlags And CB_RESPONSE_FAIL) = 0 Then mListAck = True
            ClipLog "rx format list response flags=" & msgFlags
        Case Else
            ClipLog "rx msg=" & msgType & " len=" & dataLen
    End Select
End Sub

' ------------------------------------------------------------------ inbound

'================================================
' HandleCaps
'================================================
Private Sub HandleCaps(ByRef pdu() As Byte, ByVal off As Long, ByVal dataLen As Long)
    Dim nSets   As Long
    Dim flags   As Long
    Dim p       As Long
    Dim setType As Long
    Dim setLen  As Long
    If dataLen < 4 Then Exit Sub
    nSets = U16LE(pdu, off)
    p = off + 4
    Do While nSets > 0 And p + 4 <= off + dataLen
        setType = U16LE(pdu, p)
        setLen = U16LE(pdu, p + 2)
        If setLen < 4 Then Exit Do
        If setType = 1 And setLen >= 12 Then
            flags = U32LE(pdu, p + 8)
            mLongNames = (flags And CB_USE_LONG_FORMAT_NAMES) <> 0
#If DEBUG_BUILD Then
            ClipTrace "rx caps flags=" & Hex$(flags)
#End If
        End If
        p = p + setLen
        nSets = nSets - 1
    Loop
End Sub

' Parses one inbound Format List into id/name pairs.  The negotiated layout is
' tried first; when it does not consume the payload exactly, the other layout is
' tried too, because a sender that missed the capability negotiation still may
' use the other form.

'================================================
' ParseFormatList
'================================================
Private Sub ParseFormatList(ByRef pdu() As Byte, ByVal off As Long, ByVal dataLen As Long)
    Dim ids()   As Long
    Dim names() As String
    Dim n       As Long
    Dim endPos  As Long
    mFmtCount = 0
    If dataLen <= 0 Then Exit Sub
    endPos = off + dataLen
    If mLongNames Then
        If ParseLongNames(pdu, off, endPos, ids, names, n) Then
            StoreFmtList ids, names, n
            Exit Sub
        End If
        If ParseShortNames(pdu, off, endPos, ids, names, n) Then StoreFmtList ids, names, n
    Else
        If ParseShortNames(pdu, off, endPos, ids, names, n) Then
            StoreFmtList ids, names, n
            Exit Sub
        End If
        If ParseLongNames(pdu, off, endPos, ids, names, n) Then StoreFmtList ids, names, n
    End If
End Sub

'================================================
' StoreFmtList
'================================================
Private Sub StoreFmtList(ByRef ids() As Long, ByRef names() As String, ByVal n As Long)
    Dim i As Long
    If n <= 0 Then Exit Sub
    ReDim mFmtIds(0 To n - 1)
    ReDim mFmtNames(0 To n - 1)
    For i = 0 To n - 1
        mFmtIds(i) = ids(i)
        mFmtNames(i) = names(i)
    Next i
    mFmtCount = n
End Sub

' formatId(4) + UTF-16 NUL-terminated name, no alignment padding (the spec's
' own annotated dump is 4 + 42 bytes for FileGroupDescriptorW).

'================================================
' ParseLongNames
'================================================
Private Function ParseLongNames(ByRef pdu() As Byte, ByVal off As Long, ByVal endPos As Long, ByRef ids() As Long, ByRef names() As String, ByRef n As Long) As Boolean
    Dim p    As Long
    Dim i    As Long
    Dim cap  As Long
    Dim ch   As Long
    Dim s    As String
    Dim term As Boolean
    cap = (endPos - off) \ 6
    If cap <= 0 Then Exit Function
    ReDim ids(0 To cap - 1)
    ReDim names(0 To cap - 1)
    p = off
    i = 0
    Do While p + 4 <= endPos
        If i > cap - 1 Then Exit Function
        ids(i) = U32LE(pdu, p)
        p = p + 4
        s = ""
        term = False
        Do While p + 1 < endPos
            ch = (pdu(p) And &HFF) Or ((pdu(p + 1) And &HFF) * &H100&)
            p = p + 2
            If ch = 0 Then
                term = True
                Exit Do
            End If
            s = s & ChrW$(ch)
            If Len(s) > 1024 Then Exit Function
        Loop
        If Not term Then Exit Function
        names(i) = s
        i = i + 1
    Loop
    If p <> endPos Or i = 0 Then Exit Function
    n = i
    ParseLongNames = True
End Function

' formatId(4) + fixed 32-byte name block.

'================================================
' ParseShortNames
'================================================
Private Function ParseShortNames(ByRef pdu() As Byte, ByVal off As Long, ByVal endPos As Long, ByRef ids() As Long, ByRef names() As String, ByRef n As Long) As Boolean
    Dim count As Long
    Dim i     As Long
    Dim j     As Long
    Dim base  As Long
    Dim ch    As Long
    Dim s     As String
    If endPos - off < 36 Then Exit Function
    If (endPos - off) Mod 36 <> 0 Then Exit Function
    count = (endPos - off) \ 36
    ReDim ids(0 To count - 1)
    ReDim names(0 To count - 1)
    For i = 0 To count - 1
        base = off + i * 36
        ids(i) = U32LE(pdu, base)
        s = ""
        For j = 0 To 15
            ch = (pdu(base + 4 + j * 2) And &HFF) Or ((pdu(base + 5 + j * 2) And &HFF) * &H100&)
            If ch = 0 Then Exit For
            s = s & ChrW$(ch)
        Next j
        names(i) = s
    Next i
    n = count
    ParseShortNames = True
End Function

' CF_UNICODETEXT when offered, otherwise CF_TEXT.

'================================================
' FirstTextFormat
'================================================
Private Function FirstTextFormat() As Long
    Dim i        As Long
    Dim haveAnsi As Boolean
    If Not gClipText Then Exit Function
    For i = 0 To mFmtCount - 1
        If mFmtIds(i) = CLIP_FMT_UNICODE Then
            FirstTextFormat = CLIP_FMT_UNICODE
            Exit Function
        End If
        If mFmtIds(i) = CLIP_FMT_TEXT Then haveAnsi = True
    Next i
    If haveAnsi Then FirstTextFormat = CLIP_FMT_TEXT
End Function

' CF_DIB is preferred over CF_DIBV5: Paint and most CF_DIB readers draw nothing
' from a 124-byte V5 header, while CF_DIB is accepted everywhere.

'================================================
' FirstImageFormat
'================================================
Private Function FirstImageFormat() As Long
    Dim i      As Long
    Dim haveV5 As Boolean
    If Not gClipBitmap Then Exit Function
    For i = 0 To mFmtCount - 1
        If mFmtIds(i) = CLIP_FMT_DIB Then
            FirstImageFormat = CLIP_FMT_DIB
            Exit Function
        End If
        If mFmtIds(i) = CLIP_FMT_DIBV5 Then haveV5 = True
    Next i
    If haveV5 Then FirstImageFormat = CLIP_FMT_DIBV5
End Function

#If DEBUG_BUILD Then
'================================================
' FormatListSummary
'================================================
Private Function FormatListSummary() As String
    Dim i As Long
    Dim s As String
    For i = 0 To mFmtCount - 1
        s = s & " " & Hex$(mFmtIds(i))
        If Len(mFmtNames(i)) > 0 Then s = s & "=" & mFmtNames(i)
    Next i
    FormatListSummary = s
End Function
#End If

'================================================
' HandleDataRequest
'================================================
Private Sub HandleDataRequest(ByVal formatId As Long)
    Dim text   As String
    Dim data() As Byte
    ' Respect the connect-dialog choices: a format we are not sharing gets an
    ' explicit failure instead of a payload or a silent fall-through.
    If (formatId = CLIP_FMT_DIB Or formatId = CLIP_FMT_DIBV5) And Not gClipBitmap Then
        SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Exit Sub
    End If
    If (formatId = CLIP_FMT_HDROP Or formatId = CLIP_FMT_FGDW Or formatId = CLIP_FMT_FGD Or formatId = CLIP_FMT_FILECONTENTS Or formatId = CLIP_FMT_DROPEFFECT) And Not gClipFiles Then
        SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Exit Sub
    End If
    If formatId = CLIP_FMT_DIB Or formatId = CLIP_FMT_DIBV5 Then
        ' Ask Windows for exactly the requested variant: it synthesises CF_DIB
        ' from a CF_DIBV5 entry (and back), so the header matches what the
        ' server asked for.  Fall back to the cached bytes when the clipboard
        ' no longer holds the image.
        data = ReadLocalDib(formatId)
        If ArrayLen(data) = 0 Then
            If mImageFormat <> 0 Then data = mImageData
        End If
        If ArrayLen(data) > 0 Then
            If formatId = CLIP_FMT_DIB Then
                ' A CF_DIB reader parses a 40-byte BITMAPINFOHEADER; a V5 header
                ' (or BI_BITFIELDS with an alpha mask) makes Paint draw nothing.
                data = DibToV3(data)
            ElseIf ArrayLen(data) >= 4 Then
                ' A V3 blob in a DIBV5 slot leaves the remote request pending.
                ' Refuse rather than send a mislabelled header.
                If U32LE(data, 0) < 108 Then data = NewBytes(0)
            End If
        End If
        If ArrayLen(data) > 0 Then
            ' GlobalSize() is an allocation size; send exactly the bytes the
            ' header describes.
            data = DibSized(data)
            If ArrayLen(data) >= 20 Then
                ClipLog "tx image fmt=" & formatId & " len=" & ArrayLen(data) & _
                        " need=" & DibNeed(data) & " hdr=" & U32LE(data, 0) & _
                        " comp=" & U32LE(data, 16) & " w=" & U32LE(data, 4) & _
                        " h=" & U32LE(data, 8) & " bpp=" & U16LE(data, 14)
            Else
                ClipLog "tx image fmt=" & formatId & " len=" & ArrayLen(data) & " (short)"
            End If
            SendDataResponse CB_RESPONSE_OK, data
        Else
            ClipLog "tx image FAIL fmt=" & formatId
            SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        End If
        Exit Sub
    End If
    If formatId = CLIP_FMT_HDROP Then
        If mFileCount = 0 Then
            SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Else
            SendDataResponse CB_RESPONSE_OK, BuildDropFiles()
        End If
        Exit Sub
    End If
    If formatId = CLIP_FMT_FGDW Or formatId = CLIP_FMT_FGD Then
        If mFileCount = 0 Or ArrayLen(mFgd) = 0 Then
            SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Else
            SendDataResponse CB_RESPONSE_OK, mFgd
        End If
        Exit Sub
    End If
    If formatId = CLIP_FMT_DROPEFFECT Then
        ' DROPEFFECT_COPY: Explorer uses it for a normal (not cut) paste.
        data = NewBytes(4)
        PutU32LE data, 0, 1
        SendDataResponse CB_RESPONSE_OK, data
        Exit Sub
    End If
    If formatId = CLIP_FMT_FILECONTENTS Then
        ' Per-file streams are served through CB_FILECONTENTS_REQUEST, not as
        ' one blob; a data request for the container format has no answer.
        SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Exit Sub
    End If
    If Not gClipText Then
        SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Exit Sub
    End If
    If formatId = 16 Then
        ' CF_LOCALE is a 4-byte LCID; harmless for text-only transfers.
        data = NewBytes(4)
        PutU32LE data, 0, &H409&
        SendDataResponse CB_RESPONSE_OK, data
        Exit Sub
    End If
    If formatId <> CLIP_FMT_UNICODE And formatId <> CLIP_FMT_TEXT And formatId <> 7 Then
        SendDataResponse CB_RESPONSE_FAIL, NewBytes(0)
        Exit Sub
    End If
    text = GetLocalText()
    If formatId = CLIP_FMT_UNICODE Then
        data = Concat(Utf16LeBytes(text), NewBytes(2))
    Else
        data = Concat(AsciiBytes(text), NewBytes(1))
    End If
    SendDataResponse CB_RESPONSE_OK, data
End Sub

'================================================
' HandleDataResponse
'================================================
Private Sub HandleDataResponse(ByRef pdu() As Byte, ByVal off As Long, ByVal dataLen As Long)
    Dim text  As String
    Dim img() As Byte
    If mInFileId <> 0 And mPendingFormat = mInFileId Then
        mPendingFormat = 0
        StoreFileOffer pdu, off, dataLen
        Exit Sub
    End If
    If mPendingFormat = CLIP_FMT_DIB Or mPendingFormat = CLIP_FMT_DIBV5 Then
        If dataLen < 40 Then Exit Sub
        img = DerBytes(pdu, off, dataLen)
        ClipLog "rx image format=" & mPendingFormat & " len=" & dataLen & _
                " header=" & U32LE(img, 0)
        If mTestMode Then
            mTestSink = "image:" & dataLen
            Exit Sub
        End If
        SetLocalImage img, mPendingFormat
        Exit Sub
    End If
    If dataLen < 2 Then Exit Sub
    If Not gClipText Then Exit Sub
    If mPendingFormat = CLIP_FMT_TEXT Then
        text = FromAnsi(pdu, off, dataLen)
    Else
        text = FromUtf16Le(pdu, off, dataLen)
    End If
    If Len(text) = 0 Then Exit Sub
    If mTestMode Then
        mTestSink = text
        Exit Sub
    End If
    If SetLocalText(text) Then
        ' Remember exactly what we put on the clipboard so the poller does not
        ' bounce it straight back to the server.
        mLastLocalText = text
    End If
End Sub

' ------------------------------------------------------------------ outbound

'================================================
' SendClientCaps
'================================================
Private Sub SendClientCaps()
    Dim data() As Byte
    data = NewBytes(16)
    PutU16LE data, 0, 1                  ' cCapabilitiesSets
    PutU16LE data, 2, 0                  ' pad
    PutU16LE data, 4, 1                  ' CB_CAPSTYPE_GENERAL
    PutU16LE data, 6, 12                 ' lengthCapability
    PutU32LE data, 8, 2                  ' CB_CAPS_VERSION_2
    ' MS-RDPECLIP's annotated client capability set is 0x0E: long names, stream
    ' file clipboard, and no source paths in file descriptions.  Matching it
    ' exactly is what makes the server request the file list on a paste.
    PutU32LE data, 12, CB_USE_LONG_FORMAT_NAMES Or CB_STREAM_FILECLIP_ENABLED Or CB_FILECLIP_NO_FILE_PATHS
    SendClipPdu CB_CLIP_CAPS, 0, data
#If DEBUG_BUILD Then
    ClipTrace "tx caps flags=" & Hex$(CB_USE_LONG_FORMAT_NAMES Or CB_STREAM_FILECLIP_ENABLED Or CB_FILECLIP_NO_FILE_PATHS)
#End If
    mCapsSent = True
End Sub

' The client must announce that it is ready to monitor the clipboard; the
' server does not start sending Format List PDUs until it receives this.

'================================================
' SendMonitorReady
'================================================
Private Sub SendMonitorReady()
    If mMonitorSent Then Exit Sub
    mMonitorSent = True
    SendClipPdu CB_MONITOR_READY, 0, NewBytes(0)
#If DEBUG_BUILD Then
    ClipTrace "tx monitor ready"
#End If
End Sub

'================================================
' SendTempDirectory
'================================================
Private Sub SendTempDirectory()
    Dim path   As String
    Dim data() As Byte
    path = TempDirW()
    If Len(path) = 0 Then path = "C:\Windows\Temp"
    If Right$(path, 1) <> "\" Then path = path & "\"
    ' MS-RDPECLIP 2.2.2.3: wszTempDir is a fixed 520-byte block, the rest zero.
    If Len(path) > 259 Then path = Left$(path, 259)
    data = NewBytes(520)
    WriteUtf16 data, 0, path
    SendClipPdu CB_TEMP_DIRECTORY, 0, data
#If DEBUG_BUILD Then
    ClipTrace "tx temp dir"
#End If
    mTempSent = True
End Sub

'================================================
' SendFormatList
'================================================
Private Sub SendFormatList(ByVal text As String)
    Dim data() As Byte
    data = NewBytes(0)
    ' Announce only layouts we can serve.  A V3 blob cannot be turned into a
    ' real V5 header, so offering 17 here would invite a request we could only
    ' answer with a mislabelled payload - which leaves the remote clipboard
    ' request pending (spinner, nothing arrives).
    If gClipBitmap Then
        If mImageFormat = CLIP_FMT_DIBV5 Then
            data = Concat(FormatEntry(CLIP_FMT_DIBV5, ""), FormatEntry(CLIP_FMT_DIB, ""))
        ElseIf mImageFormat = CLIP_FMT_DIB Then
            data = FormatEntry(CLIP_FMT_DIB, "")
        End If
    End If
    If gClipFiles And mFileCount > 0 Then
        ' Windows RDP clients announce the file list, the streamed contents
        ' format, and Preferred DropEffect for a file copy.  CF_HDROP is
        ' deliberately absent: its paths are client-side and unusable remotely.
        ' Preferred DropEffect is what makes Explorer use its shell copy UI
        ' (with the native progress dialog) on the remote paste.
        data = Concat(data, FormatEntry(CLIP_FMT_FGDW, "FileGroupDescriptorW"))
        data = Concat(data, FormatEntry(CLIP_FMT_FILECONTENTS, "FileContents"))
        data = Concat(data, FormatEntry(CLIP_FMT_DROPEFFECT, "Preferred DropEffect"))
    End If
    If gClipText And Len(text) > 0 Then
        ' Windows cliprdr uses fixed 36-byte entries (ID + 32-byte name block)
        ' regardless of the long-names capability, and expects the common text
        ' formats to be present.
        data = Concat(data, Concat(FormatEntry(CLIP_FMT_UNICODE, ""), FormatEntry(16, "")))
        data = Concat(data, Concat(FormatEntry(CLIP_FMT_TEXT, ""), FormatEntry(7, "")))
    End If
    SendClipPdu CB_FORMAT_LIST, 0, data
    mListSent = True
    mLastListData = data
    mListAck = False
    mListTick = GetTickCount()
    mListTries = 0
#If DEBUG_BUILD Then
    ClipTrace "tx list img=" & mImageFormat & " files=" & mFileCount & " text=" & Len(text)
#End If
End Sub

' With CB_USE_LONG_FORMAT_NAMES each entry is formatId(4) followed by a
' UTF-16LE name and a 16-bit terminator.  There is no alignment padding:
' MS-RDPECLIP's own annotated Format List dump is 4 + 42 bytes for
' "FileGroupDescriptorW", and padding would shift the next entry's id.
' Without the flag, MS-RDPECLIP still uses a 36-byte entry: formatId(4)
' plus a fixed 32-byte name block.

'================================================
' FormatEntry
'================================================
Private Function FormatEntry(ByVal formatId As Long, ByVal name As String) As Byte()
    Dim id()    As Byte
    Dim block() As Byte
    Dim nb()    As Byte
    Dim i       As Long
    id = NewBytes(4)
    PutU32LE id, 0, formatId
    If mLongNames Then
        FormatEntry = Concat(id, Concat(Utf16LeBytes(name), NewBytes(2)))
    Else
        block = NewBytes(32)
        nb = Utf16LeBytes(name)
        For i = 0 To ArrayLen(nb) - 1
            If i >= 32 Then Exit For
            block(i) = nb(i)
        Next i
        FormatEntry = Concat(id, block)
    End If
End Function

'================================================
' SendFormatListResponse
'================================================
Private Sub SendFormatListResponse()
    SendClipPdu CB_FORMAT_LIST_RESPONSE, CB_RESPONSE_OK, NewBytes(0)
End Sub

'================================================
' SendDataRequest
'================================================
Private Sub SendDataRequest(ByVal formatId As Long)
    Dim data() As Byte
    mPendingFormat = formatId
    data = NewBytes(4)
    PutU32LE data, 0, formatId
    SendClipPdu CB_FORMAT_DATA_REQUEST, 0, data
#If DEBUG_BUILD Then
    ClipTrace "tx data request fmt=" & Hex$(formatId)
#End If
End Sub

'================================================
' SendDataResponse
'================================================
Private Sub SendDataResponse(ByVal flags As Long, ByRef data() As Byte)
    SendClipPdu CB_FORMAT_DATA_RESPONSE, flags, data
End Sub

'================================================
' SendClipPdu
'================================================
Private Sub SendClipPdu(ByVal msgType As Long, ByVal msgFlags As Long, ByRef data() As Byte)
    Dim nData         As Long
    Dim clipLen       As Long
    Dim pdu()         As Byte
    Dim i             As Long
    Dim chan          As Long
    Dim off           As Long
    Dim take          As Long
    Dim flags         As Long
    Dim chunk()       As Byte
    Dim head          As Long
    Dim batch()       As Byte
    Dim t0            As Long
    Dim nChunks       As Long
    Dim wire          As Long
    Dim firstFlags    As Long
    Dim lastFlags     As Long
    Dim framed()      As Byte
    Dim firstFramed() As Byte
    Dim batchNote     As String
    nData = ArrayLen(data)
    clipLen = 8 + nData
    ' Whole cliprdr PDU: msgType, msgFlags, dataLen, payload.
    pdu = NewBytes(clipLen)
    PutU16LE pdu, 0, msgType
    PutU16LE pdu, 2, msgFlags
    PutU32LE pdu, 4, nData
    For i = 0 To nData - 1
        pdu(8 + i) = data(i)
    Next i
    head = clipLen
    If head > 24 Then head = 24
    ClipLog "tx msg=" & msgType & " flags=" & msgFlags & " len=" & nData & _
            " head=" & HexEncode(DerBytes(pdu, 0, head))
    If mTestMode Then
        mTestLastMsg = msgType
        mTestLastData = data
        mTestLastLen = nData
        Exit Sub
    End If
    chan = McsCliprdrChannel()
    If Len(DbgEnv("RDP_CLIP_CHAN")) > 0 Then chan = CLng("&H" & DbgEnv("RDP_CLIP_CHAN"))
    ' A static channel chunk carries at most 1600 bytes (header included), so
    ' images go out as FIRST .. NEXT .. LAST series.  Several framed chunks are
    ' concatenated and written at once: one TLS record / syscall per batch
    ' instead of one per 1.6 KB.  RDP_CLIP_NOBATCH=1 writes one MCS PDU per
    ' call, which is the diagnostic for multi-chunk reassembly failures.
    t0 = GetTickCount()
    batch = NewBytes(0)
    off = 0
    nChunks = 0
    wire = 0
    Do While off < clipLen
        take = clipLen - off
        If take > CLIP_CHUNK Then take = CLIP_CHUNK
        flags = &H10&                        ' CHANNEL_FLAG_SHOW_PROTOCOL
        If off = 0 Then flags = flags Or 1   ' FIRST
        If off + take >= clipLen Then flags = flags Or 2   ' LAST
        chunk = NewBytes(8 + take)
        ' CHANNEL_PDU_HEADER.length is the size of the whole message, repeated on
        ' every chunk: the receiver allocates that much on FIRST and appends
        ' until LAST.  Writing the chunk size here makes multi-chunk messages
        ' unassemblable (a single chunk works by coincidence, take = clipLen).
        PutU32LE chunk, 0, clipLen
        PutU32LE chunk, 4, flags
        For i = 0 To take - 1
            chunk(8 + i) = pdu(off + i)
        Next i
        framed = McsSendDataTo(chan, chunk)
        nChunks = nChunks + 1
        If nChunks = 1 Then
            firstFlags = flags
            firstFramed = framed
        End If
        lastFlags = flags
        wire = wire + ArrayLen(framed)
        batch = Concat(batch, framed)
        If mNoBatch Or ArrayLen(batch) >= CLIP_BATCH Then
            If Not SessionSendRaw(batch) Then
                ClipLog "tx FAILED msg=" & msgType & " at " & off
                Exit Sub
            End If
            batch = NewBytes(0)
        End If
        off = off + take
    Loop
    If ArrayLen(batch) > 0 Then
        If Not SessionSendRaw(batch) Then
            ClipLog "tx FAILED msg=" & msgType & " at " & off
            Exit Sub
        End If
    End If
    If mNoBatch Then batchNote = " nobatch"
    ClipLog "tx " & clipLen & " bytes in " & (GetTickCount() - t0) & " ms" & _
            " chunks=" & nChunks & " flags=" & Hex$(firstFlags) & "/" & Hex$(lastFlags) & _
            " wire=" & wire & batchNote
    If mDebug And nChunks > 1 Then
        ClipLog "tx first frame " & HexEncode(DerBytes(firstFramed, 0, 24))
    End If
End Sub

' Clipboard logging is opt-in: clipboard.log is only created/written when
' RDP_CLIP_DEBUG=1.  The cached flag also covers ClipDiag calls that arrive
' before ClipboardStart (Client Info, DVC and RDPDR lines).

'================================================
' ClipTraceOn
'================================================
Private Function ClipTraceOn() As Boolean
    Static done As Boolean
    Static v    As Boolean
    If Not done Then
        v = (DbgEnv("RDP_CLIP_DEBUG") = "1")
        done = True
    End If
    ClipTraceOn = v
End Function

'================================================
' ClipLog
'================================================
Private Sub ClipLog(ByVal text As String)
    If mTestMode Then Exit Sub
    If Not ClipTraceOn() Then Exit Sub
    AppendTextW ExeDirW() & "\clipboard.log", Format$(Now, "hh:nn:ss") & " " & text & vbCrLf
End Sub

' Handshake, format-list and file-pull lines use the same RDP_CLIP_DEBUG gate
' as payload dumps, so no clipboard.log appears in a normal run.

#If DEBUG_BUILD Then
'================================================
' ClipTrace
'================================================
Private Sub ClipTrace(ByVal text As String)
    If mTestMode Then Exit Sub
    If Not ClipTraceOn() Then Exit Sub
    AppendTextW ExeDirW() & "\clipboard.log", Format$(Now, "hh:nn:ss") & " " & text & vbCrLf
End Sub
#End If

'================================================
' ClipboardTrace
'================================================
Public Sub ClipboardTrace(ByVal text As String)
    ClipLog text
End Sub

' Diagnostics for other modules (handshake, file ranges, DVC/RDPDR events,
' Client Info options); written to clipboard.log only with RDP_CLIP_DEBUG=1.

'================================================
' ClipDiag
'================================================
Public Sub ClipDiag(ByVal text As String)
#If DEBUG_BUILD Then
    ClipTrace text
#End If
End Sub

' ------------------------------------------------------------------ helpers

' Windows allows one process to hold the clipboard at a time, and browsers,
' Explorer or a screenshot tool can hold it exactly when we read or write it.
' Retry briefly instead of dropping the transfer silently.

'================================================
' ClipOpen
'================================================
Private Function ClipOpen() As Boolean
    Dim i As Long
    For i = 1 To 5
        If OpenClipboard(0) <> 0 Then
            ClipOpen = True
            Exit Function
        End If
        Sleep 30
    Next i
    ClipLog "clipboard busy, gave up after 5 tries"
End Function

' Reads one clipboard format as text.  The clipboard must already be open:
' a single open covers text and image together, which is the only way the two
' describe the same clipboard state.

'================================================
' ClipReadText
'================================================
Private Function ClipReadText(ByVal fmt As Long) As String
    Dim h   As Long
    Dim p   As Long
    Dim n   As Long
    Dim i   As Long
    Dim b() As Byte
    h = GetClipboardData(fmt)
    If h <> 0 Then
        p = GlobalLock(h)
        If p <> 0 Then
            n = GlobalSize(h)
            If n > 262144 Then n = 262144
            If n > 1 Then
                b = NewBytes(n)
                CopyMemory VarPtr(b(0)), p, n
                If fmt = CLIP_FMT_UNICODE Then
                    For i = 0 To n - 2 Step 2
                        If b(i) = 0 And b(i + 1) = 0 Then
                            n = i
                            Exit For
                        End If
                    Next i
                    If n >= 2 Then ClipReadText = FromUtf16Le(b, 0, n)
                Else
                    For i = 0 To n - 1
                        If b(i) = 0 Then
                            n = i
                            Exit For
                        End If
                    Next i
                    If n >= 1 Then ClipReadText = FromAnsi(b, 0, n)
                End If
            End If
            GlobalUnlock h
        End If
    End If
End Function

'================================================
' GetLocalText
'================================================
Private Function GetLocalText() As String
    Dim text As String
    If mTestMode Then
        GetLocalText = mTestLocalText
        Exit Function
    End If
    If Not ClipOpen() Then Exit Function
    text = ClipReadText(CLIP_FMT_UNICODE)
    If Len(text) = 0 Then text = ClipReadText(CLIP_FMT_TEXT)
    CloseClipboard
    GetLocalText = text
End Function

' Reads the local clipboard: the text plus a packed DIB when an image is
' present.  Everything happens inside one OpenClipboard so text and image
' describe the same clipboard, and the format probe uses GetClipboardData
' (which synthesises CF_DIB from CF_BITMAP) instead of IsClipboardFormatAvailable,
' which reported "no image" while the clipboard was contended.

'================================================
' ReadLocalClipboard
'================================================
Private Function ReadLocalClipboard(ByRef text As String) As Boolean
    Dim h    As Long
    Dim p    As Long
    Dim size As Long
    Dim b()  As Byte
    Dim fmt  As Long
    text = ""
    mImageFormat = 0
    mImageData = NewBytes(0)
    If mTestMode Then
        text = mTestLocalText
        ReadLocalClipboard = True
        Exit Function
    End If
    On Error GoTo failed
    If Not ClipOpen() Then GoTo failed
    If gClipText Then
        text = ClipReadText(CLIP_FMT_UNICODE)
        If Len(text) = 0 Then text = ClipReadText(CLIP_FMT_TEXT)
    End If
    If gClipBitmap Then
        fmt = CLIP_FMT_DIBV5
        h = GetClipboardData(fmt)
        If h = 0 Then
            fmt = CLIP_FMT_DIB
            h = GetClipboardData(fmt)
        End If
    Else
        h = 0
    End If
    If h <> 0 Then
        size = GlobalSize(h)
        If size > 0 And size <= 67108864 Then
            p = GlobalLock(h)
            If p <> 0 Then
                b = NewBytes(size)
                CopyMemory VarPtr(b(0)), p, size
                mImageData = b
                mImageFormat = fmt
                GlobalUnlock h
            End If
        End If
    End If
    ReadLocalFiles
    CloseClipboard
    ReadLocalClipboard = True
    Exit Function
failed:
    On Error Resume Next
    CloseClipboard
    mImageFormat = 0
    mImageData = NewBytes(0)
    mFileCount = 0
    mFgd = NewBytes(0)
    ReadLocalClipboard = False
End Function

' Reads CF_HDROP from the already-open clipboard and builds the file group
' descriptor the server asks for.  The list is a DROPFILES block: pFiles at 0,
' fWide at 16, then NUL-separated paths (wide in practice).

'================================================
' ReadLocalFiles
'================================================
Private Sub ReadLocalFiles()
    Dim h               As Long
    Dim p               As Long
    Dim size            As Long
    Dim b()             As Byte
    Dim off             As Long
    Dim wide            As Long
    Dim i               As Long
    Dim ch              As Long
    Dim s               As String
    Dim paths(0 To 255) As String
    Dim n               As Long
    mFileCount = 0
    mFgd = NewBytes(0)
    mFileSig = ""
    If Not gClipFiles Then Exit Sub
    If mTestMode Then Exit Sub
    If IsClipboardFormatAvailable(CLIP_FMT_HDROP) = 0 Then Exit Sub
    h = GetClipboardData(CLIP_FMT_HDROP)
    If h = 0 Then Exit Sub
    size = GlobalSize(h)
    If size < 20 Or size > 1048576 Then Exit Sub
    p = GlobalLock(h)
    If p = 0 Then Exit Sub
    b = NewBytes(size)
    CopyMemory VarPtr(b(0)), p, size
    GlobalUnlock h
    off = U32LE(b, 0)
    wide = U32LE(b, 16)
    If off < 20 Or off >= size Then Exit Sub
    If wide <> 0 Then
        i = off
        Do While i + 1 < size And n <= 255
            s = ""
            Do While i + 1 < size
                ch = (b(i) And &HFF) Or ((b(i + 1) And &HFF) * &H100&)
                i = i + 2
                If ch = 0 Then Exit Do
                s = s & ChrW$(ch)
            Loop
            If Len(s) = 0 Then Exit Do
            paths(n) = s
            n = n + 1
        Loop
    Else
        i = off
        Do While i < size And n <= 255
            s = ""
            Do While i < size
                If b(i) = 0 Then
                    i = i + 1
                    Exit Do
                End If
                s = s & Chr$(b(i))
                i = i + 1
            Loop
            If Len(s) = 0 Then Exit Do
            paths(n) = s
            n = n + 1
        Loop
    End If
    If n = 0 Then Exit Sub
    mNotice = ""
    If Not CollectOutPaths(paths, n) Then
        ' A partial tree must not be announced: the server would create folders
        ' and then have nothing to ask for, leaving empty directories behind.
        mFileCount = 0
        mFgd = NewBytes(0)
        mFileSig = ""
        CloseFileStream
#If DEBUG_BUILD Then
        ClipTrace "files local refused: " & mNotice
#End If
        Exit Sub
    End If
    mFileSig = Join(mFilePaths, "|")
    BuildFgd
    CloseFileStream
#If DEBUG_BUILD Then
    ClipTrace "files local entries=" & mFileCount
#End If
End Sub

' Expands CF_HDROP paths into descriptor entries: files stay one entry, folders
' are walked into "folder\sub\file" relative names (empty folders included).

'================================================
' CollectOutPaths
'================================================
Private Function CollectOutPaths(ByRef src() As String, ByVal n As Long) As Boolean
    Dim i    As Long
    Dim p    As String
    Dim nm   As String
    Dim attr As Long
    mFileCount = 0
    mFgd = NewBytes(0)
    mFileSig = ""
    For i = 0 To n - 1
        p = TrimSlash(src(i))
        If Len(p) = 0 Then
            mNotice = "clipboard files: empty path"
            Exit Function
        End If
        attr = FsAttrW(p)
        If attr = INVALID_FILE_ATTRIBUTES Then
            mNotice = "clipboard files: cannot read " & p
            Exit Function
        End If
        nm = BaseName(p)
        If Len(nm) = 0 Then
            mNotice = "clipboard files: invalid path " & p
            Exit Function
        End If
        If (attr And vbDirectory) <> 0 Then
            If Not AddOutEntry(p, nm, True) Then Exit Function
            If Not WalkOutTree(p, nm) Then Exit Function
        Else
            If Not AddOutEntry(p, nm, False) Then Exit Function
        End If
    Next i
    CollectOutPaths = (mFileCount > 0)
End Function

'================================================
' AddOutEntry
'================================================
Private Function AddOutEntry(ByVal absPath As String, ByVal relName As String, ByVal isDir As Boolean) As Boolean
    Dim sz  As Double
    Dim cap As Long
    Dim fi  As WIN32_FILE_ATTRIBUTE_DATA
    If mFileCount >= MAX_OUT_FILES Then
        mNotice = "clipboard files: more than " & MAX_OUT_FILES & " entries"
        Exit Function
    End If
    If Len(relName) > MAX_OUT_NAME Then
        mNotice = "clipboard files: path too long: " & relName
        Exit Function
    End If
    sz = 0
    If Not isDir Then
        If Not FsInfoW(absPath, fi) Then
            mNotice = "clipboard files: cannot read " & absPath
            Exit Function
        End If
        sz = CDbl(fi.nFileSizeHigh) * 4294967296# + Unsigned32(fi.nFileSizeLow)
    End If
    If mFileCount >= mFileCap Then
        cap = mFileCap + 64
        ReDim Preserve mFilePaths(0 To cap - 1)
        ReDim Preserve mFileNames(0 To cap - 1)
        ReDim Preserve mFileSizes(0 To cap - 1)
        mFileCap = cap
    End If
    mFilePaths(mFileCount) = absPath
    mFileNames(mFileCount) = relName
    mFileSizes(mFileCount) = sz
    mFileCount = mFileCount + 1
    AddOutEntry = True
End Function

' Names are collected first because FindFirstFileW's handle cannot stay open
' across the recursive calls.

'================================================
' WalkOutTree
'================================================
Private Function WalkOutTree(ByVal dirPath As String, ByVal relRoot As String) As Boolean
    Dim names()  As String
    Dim namesCap As Long
    Dim n        As Long
    Dim nm       As String
    Dim i        As Long
    Dim child    As String
    Dim childRel As String
    Dim attr     As Long
    Dim fd       As WIN32_FIND_DATAW
    Dim h        As Long
    Dim lastErr  As Long
    h = WinFindFirstFileW(dirPath & "\*.*", fd)
    If h = INVALID_HANDLE_VALUE Then
        lastErr = GetLastError()
        If lastErr <> 2 And lastErr <> 18 Then       ' not found / no more files
            mNotice = "clipboard files: cannot list " & dirPath
            Exit Function
        End If
    Else
        Do
            nm = FindNameW(fd)
            If nm <> "." And nm <> ".." Then
                If n >= namesCap Then
                    namesCap = namesCap + 64
                    ReDim Preserve names(0 To namesCap - 1)
                End If
                names(n) = nm
                n = n + 1
            End If
            If FindNextFileW(h, fd) = 0 Then Exit Do
        Loop
        FindClose h
    End If
    For i = 0 To n - 1
        child = dirPath & "\" & names(i)
        childRel = relRoot & "\" & names(i)
        attr = FsAttrW(child)
        If attr = INVALID_FILE_ATTRIBUTES Then
            mNotice = "clipboard files: cannot read " & child
            Exit Function
        End If
        If (attr And vbDirectory) <> 0 Then
            If Not AddOutEntry(child, childRel, True) Then Exit Function
            If Not WalkOutTree(child, childRel) Then Exit Function
        Else
            If Not AddOutEntry(child, childRel, False) Then Exit Function
        End If
    Next i
    WalkOutTree = True
End Function

'================================================
' TrimSlash
'================================================
Private Function TrimSlash(ByVal p As String) As String
    Do While Len(p) > 3 And Right$(p, 1) = "\"
        p = Left$(p, Len(p) - 1)
    Loop
    TrimSlash = p
End Function

'================================================
' BaseName
'================================================
Private Function BaseName(ByVal p As String) As String
    Dim i As Long
    i = InStrRev(p, "\")
    If i > 0 Then BaseName = Mid$(p, i + 1) Else BaseName = p
End Function

' FileGroupDescriptorW as Windows lays it out: count then 592-byte entries.

'================================================
' BuildFgd
'================================================
Private Sub BuildFgd()
    Dim i    As Long
    Dim b()  As Byte
    Dim o    As Long
    Dim nm   As String
    Dim sz   As Double
    Dim attr As Long
    Dim tLo  As Long
    Dim tHi  As Long
    If mFileCount = 0 Then
        mFgd = NewBytes(0)
        Exit Sub
    End If
    b = NewBytes(4 + mFileCount * FD_SIZE)
    PutU32LE b, 0, mFileCount
    For i = 0 To mFileCount - 1
        o = 4 + i * FD_SIZE
        nm = mFileNames(i)
        attr = FsAttrW(mFilePaths(i))
        If attr = INVALID_FILE_ATTRIBUTES Then attr = 0
        If (attr And vbDirectory) <> 0 Then attr = attr Or FILE_ATTRIBUTE_DIRECTORY
        sz = mFileSizes(i)
        If (attr And (vbDirectory Or vbReadOnly Or vbHidden Or vbSystem Or vbArchive)) = 0 Then
            attr = attr Or &H80&            ' FILE_ATTRIBUTE_NORMAL
        Else
            attr = attr And Not vbNormal
        End If
        PutU32LE b, o, FD_FLAGS Or FD_WRITESTIME Or FD_PROGRESSUI
        If (attr And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
            ' Directories carry no size.  Announcing FD_FILESIZE for them makes
            ' some receivers build a zero-byte file placeholder, after which the
            ' child paths ("dir\file") cannot be created.
            PutU32LE b, o, FD_FLAGS Or FD_FILESIZE Or FD_WRITESTIME Or FD_PROGRESSUI
        End If
        PutU32LE b, o + 36, attr
        ' FILEDESCRIPTORW stores nFileSizeHigh at +64 and nFileSizeLow at +68;
        ' swapping them announces size << 32 and Explorer reports "insufficient
        ' disk space" instead of copying (PutU64LE is little-endian for streams,
        ' which is the opposite field order here).
        PutU32LE b, o + FD_SIZEHIGH_OFF, CLng(Int(sz / 4294967296#))
        PutU32LE b, o + FD_SIZEHIGH_OFF + 4, CLng(sz - Int(sz / 4294967296#) * 4294967296#)
        PutU16LE b, o + FD_NAME_OFF, 0
        WriteUtf16 b, o + FD_NAME_OFF, nm
        ' ftLastWriteTime, so Explorer does not show 1601.
        If FsWriteTimeW(mFilePaths(i), tLo, tHi) Then
            PutU32LE b, o + 56, tLo
            PutU32LE b, o + 60, tHi
        End If
    Next i
    mFgd = b
End Sub

' Writes a string into a fixed wide field (NUL terminated).

'================================================
' WriteUtf16
'================================================
Private Sub WriteUtf16(ByRef b() As Byte, ByVal off As Long, ByVal s As String)
    Dim i  As Long
    Dim ch As Long
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        If off + (i - 1) * 2 + 1 >= ArrayLen(b) Then Exit Sub
        b(off + (i - 1) * 2) = ch And &HFF
        b(off + (i - 1) * 2 + 1) = (ch \ &H100) And &HFF
    Next i
End Sub

' CF_HDROP payload for the local file list: DROPFILES header then wide paths.

'================================================
' BuildDropFiles
'================================================
Private Function BuildDropFiles() As Byte()
    Dim i     As Long
    Dim total As Long
    Dim b()   As Byte
    Dim o     As Long
    total = 20 + 2
    For i = 0 To mFileCount - 1
        total = total + (Len(mFilePaths(i)) + 1) * 2
    Next i
    b = NewBytes(total)
    PutU32LE b, 0, 20                       ' pFiles
    PutU32LE b, 16, 1                       ' fWide
    o = 20
    For i = 0 To mFileCount - 1
        WriteUtf16 b, o, mFilePaths(i)
        o = o + (Len(mFilePaths(i)) + 1) * 2
    Next i
    BuildDropFiles = b
End Function

' CB_FILECONTENTS_REQUEST: streamId, index, flags, position (64-bit), bytes wanted.
' FILECONTENTS_SIZE asks for the 64-bit size; FILECONTENTS_RANGE asks for data.

'================================================
' HandleFileContentsRequest
'================================================
Private Sub HandleFileContentsRequest(ByRef b() As Byte, ByVal off As Long, ByVal dataLen As Long)
    Dim streamId As Long
    Dim index    As Long
    Dim reqFlags As Long
    Dim posLow   As Long
    Dim posHigh  As Long
    Dim cb       As Long
    Dim pos      As Double
    Dim posHiD   As Double
    Dim data()   As Byte
    Dim out()    As Byte
    Dim n        As Long
    Dim sz       As Double
    If dataLen < 24 Then Exit Sub
    streamId = U32LE(b, off)
    index = U32LE(b, off + 4)
    reqFlags = U32LE(b, off + 8)
    posLow = U32LE(b, off + 12)
    posHigh = U32LE(b, off + 16)
    cb = U32LE(b, off + 20)
    If index < 0 Or index >= mFileCount Then
        ClipLog "file contents: refused index=" & index
        SendFileContentsFail streamId
        Exit Sub
    End If
    If (reqFlags And FILECONTENTS_SIZE) <> 0 Then
        sz = FileSizeOf(index)
        out = NewBytes(12)
        PutU32LE out, 0, streamId
        PutU64LE out, 4, sz
#If DEBUG_BUILD Then
        ClipTrace "file contents idx=" & index & " size=" & CLng(sz) & " sid=" & streamId & " " & FileNameOf(index)
#End If
        SendClipPdu CB_FILECONTENTS_RESPONSE, CB_RESPONSE_OK, out
        Exit Sub
    End If
    ' nPositionHigh/Low are unsigned on the wire; map them back before the
    ' 2 GB check so an over-large offset is refused instead of wrapping.
    pos = CDbl(posLow)
    If pos < 0 Then pos = pos + 4294967296#
    posHiD = CDbl(posHigh)
    If posHiD < 0 Then posHiD = posHiD + 4294967296#
    pos = posHiD * 4294967296# + pos
    If pos > 2147483647# Then
#If DEBUG_BUILD Then
        ClipTrace "file contents: refused idx=" & index & " pos=" & CLng(pos)
#End If
        SendFileContentsFail streamId
        Exit Sub
    End If
    sz = FileSizeOf(index)
    If pos >= sz Then
        ' A read at or past the end is a failure, not an empty success: an empty
        ' answer here makes the copier treat the file as finished early.
#If DEBUG_BUILD Then
        ClipTrace "file contents: eof idx=" & index & " pos=" & CLng(pos) & " size=" & CLng(sz)
#End If
        SendFileContentsFail streamId
        Exit Sub
    End If
    data = ReadFileRange(index, CLng(pos), cb)
    n = ArrayLen(data)
    out = NewBytes(4 + n)
    PutU32LE out, 0, streamId
    If n > 0 Then CopyMemory VarPtr(out(4)), VarPtr(data(0)), n
#If DEBUG_BUILD Then
    ClipTrace "file contents idx=" & index & " pos=" & CLng(pos) & " cb=" & cb & _
              " sent=" & n & " flags=" & Hex$(reqFlags) & " sid=" & streamId & " " & FileNameOf(index)
#End If
    SendClipPdu CB_FILECONTENTS_RESPONSE, CB_RESPONSE_OK, out
End Sub

#If DEBUG_BUILD Then
'================================================
' FileNameOf
'================================================
Private Function FileNameOf(ByVal index As Long) As String
    Dim nm As String
    If index < 0 Or index >= mFileCount Then Exit Function
    nm = mFilePaths(index)
    If InStrRev(nm, "\") > 0 Then nm = Mid$(nm, InStrRev(nm, "\") + 1)
    FileNameOf = nm
End Function
#End If

' Size of one clipboard file as a Double (0 for a directory).

'================================================
' FileSizeOf
'================================================
Private Function FileSizeOf(ByVal index As Long) As Double
    If index < 0 Or index >= mFileCount Then Exit Function
    FileSizeOf = mFileSizes(index)
End Function

' 64-bit little-endian writer (VB6 has no unsigned 64-bit type).

'================================================
' PutU64LE
'================================================
Private Sub PutU64LE(ByRef b() As Byte, ByVal off As Long, ByVal v As Double)
    Dim hi As Double
    Dim lo As Double
    If v < 0 Then v = 0
    hi = Int(v / 4294967296#)
    lo = v - hi * 4294967296#
    PutU32LE b, off, CLng(lo)
    PutU32LE b, off + 4, CLng(hi)
End Sub

'================================================
' SendFileContentsFail
'================================================
Private Sub SendFileContentsFail(ByVal streamId As Long)
    Dim out() As Byte
    out = NewBytes(4)
    PutU32LE out, 0, streamId
    SendClipPdu CB_FILECONTENTS_RESPONSE, CB_RESPONSE_FAIL, out
End Sub

' Serves one range.  One file stays open between ranges.  cb is what the server
' asked for (Windows asks up to 256 KB for a stream read); clamp only the
' pathological case so one response cannot stall the pump for long.

'================================================
' ReadFileRange
'================================================
Private Function ReadFileRange(ByVal index As Long, ByVal pos As Long, ByVal cb As Long) As Byte()
    Dim n   As Long
    Dim got As Long
    Dim b() As Byte
    Dim sz  As Double
    Dim hi  As Long
    If index < 0 Or index >= mFileCount Then Exit Function
    If mFileHandle = 0 Or mFileStream <> index Then
        CloseFileStream
        mFileHandle = WinCreateFileW(mFilePaths(index), GENERIC_READ, FILE_SHARE_READ Or FILE_SHARE_WRITE Or FILE_SHARE_DELETE, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
        If mFileHandle = INVALID_HANDLE_VALUE Then
            mFileHandle = 0
            Exit Function
        End If
        mFileStream = index
    End If
    sz = FileSizeOf(index)
    If pos < 0 Or CDbl(pos) >= sz Then Exit Function
    If cb <= 0 Or cb > 1048576 Then cb = 1048576
    n = CLng(sz - CDbl(pos))
    If n > cb Then n = cb
    If n <= 0 Then Exit Function
    hi = 0
    If SetFilePointer(mFileHandle, pos, hi, FILE_BEGIN) = -1 Then Exit Function
    b = NewBytes(n)
    If ReadFile(mFileHandle, VarPtr(b(0)), n, got, 0) = 0 Then Exit Function
    If got <= 0 Then Exit Function
    If got < n Then ReDim Preserve b(0 To got - 1)
    ReadFileRange = b
End Function

'================================================
' CloseFileStream
'================================================
Private Sub CloseFileStream()
    On Error Resume Next
    If mFileHandle <> 0 Then CloseHandle mFileHandle
    mFileHandle = 0
    mFileStream = -1
End Sub

' ------------------------------------------------------------------ inbound files

'================================================
' FindFormatByName
'================================================
Private Function FindFormatByName(ByVal nm As String) As Long
    Dim i As Long
    For i = 0 To mFmtCount - 1
        If StrComp(mFmtNames(i), nm, vbTextCompare) = 0 Then
            FindFormatByName = mFmtIds(i)
            Exit Function
        End If
    Next i
End Function

'================================================
' SendFileContentsReq
'================================================
Private Sub SendFileContentsReq(ByVal index As Long, ByVal reqFlags As Long, ByVal posLo As Long, ByVal posHi As Long, ByVal cb As Long)
    Dim d() As Byte
    mInStream = mInStream + 1
    If mInStream <= 0 Then mInStream = 1
    d = NewBytes(24)
    PutU32LE d, 0, mInStream
    PutU32LE d, 4, index
    PutU32LE d, 8, reqFlags
    PutU32LE d, 12, posLo
    PutU32LE d, 16, posHi
    PutU32LE d, 20, cb
    SendClipPdu CB_FILECONTENTS_REQUEST, 0, d
#If DEBUG_BUILD Then
    ClipTrace "file range request id=" & mInStream & " idx=" & index & " flags=" & reqFlags & " pos=" & posLo & " cb=" & cb
#End If
End Sub

'================================================
' HandleInboundContents
'================================================
Private Sub HandleInboundContents(ByRef pdu() As Byte, ByVal off As Long, ByVal dataLen As Long, ByVal msgFlags As Long)
    Dim sid As Long
    Dim n   As Long
    If Not mOleReqActive Then Exit Sub
    If dataLen < 4 Then
        mOleReqFail = True
        mOleReqDone = True
        Exit Sub
    End If
    sid = U32LE(pdu, off)
    If sid <> mInStream Then Exit Sub
    If (msgFlags And CB_RESPONSE_FAIL) <> 0 Then
#If DEBUG_BUILD Then
        ClipTrace "file range request failed sid=" & sid
#End If
        mOleReqFail = True
        mOleReqDone = True
        Exit Sub
    End If
    n = dataLen - 4
    If n <= 0 Then
        mOleReqData = NewBytes(0)
    Else
        mOleReqData = NewBytes(n)
        CopyMemory VarPtr(mOleReqData(0)), VarPtr(pdu(off + 4)), n
    End If
    mOleReqDone = True
#If DEBUG_BUILD Then
    ClipTrace "file range reply sid=" & sid & " bytes=" & n
#End If
End Sub

' Rejects absolute paths, drive letters, ".." and empty components: the name
' comes from the remote endpoint and is only ever used under our own temp dir.

'================================================
' SafeRelName
'================================================
Private Function SafeRelName(ByVal nm As String) As String
    Dim parts() As String
    Dim i       As Long
    Dim out     As String
    nm = Replace(nm, "/", "\")
    If InStr(nm, ":") > 0 Then Exit Function
    If Left$(nm, 2) = "\\" Then Exit Function
    parts = Split(nm, "\")
    For i = 0 To UBound(parts)
        If Len(parts(i)) = 0 Then Exit Function
        If parts(i) = "." Or parts(i) = ".." Then Exit Function
        If InStr(parts(i), "*") > 0 Or InStr(parts(i), "?") > 0 Then Exit Function
        If Len(out) > 0 Then out = out & "\"
        out = out & parts(i)
    Next i
    If Len(out) > 240 Then Exit Function
    SafeRelName = out
End Function

'================================================
' Utf16Fixed
'================================================
Private Function Utf16Fixed(ByRef pdu() As Byte, ByVal off As Long, ByVal maxChars As Long) As String
    Dim i  As Long
    Dim ch As Long
    Dim s  As String
    For i = 0 To maxChars - 1
        ch = (pdu(off + i * 2) And &HFF) Or ((pdu(off + i * 2 + 1) And &HFF) * &H100&)
        If ch = 0 Then Exit For
        s = s & ChrW$(ch)
    Next i
    Utf16Fixed = s
End Function

' Little-endian unsigned 64-bit read (VB6 has no unsigned 64-bit type).

'================================================
' U64At
'================================================
Private Function U64At(ByRef b() As Byte, ByVal off As Long) As Double
    Dim lo As Double
    Dim hi As Double
    lo = CDbl(U32LE(b, off))
    If lo < 0 Then lo = lo + 4294967296#
    hi = CDbl(U32LE(b, off + 4))
    If hi < 0 Then hi = hi + 4294967296#
    U64At = hi * 4294967296# + lo
End Function

' FILEDESCRIPTORW puts nFileSizeHigh first (offset +64) and nFileSizeLow second
' (+68); U64At above is little-endian low-first (used by the SIZE reply).

'================================================
' U64DescAt
'================================================
Private Function U64DescAt(ByRef b() As Byte, ByVal off As Long) As Double
    Dim hi As Double
    Dim lo As Double
    hi = CDbl(U32LE(b, off))
    If hi < 0 Then hi = hi + 4294967296#
    lo = CDbl(U32LE(b, off + 4))
    If lo < 0 Then lo = lo + 4294967296#
    U64DescAt = hi * 4294967296# + lo
End Function

' Reads one clipboard format as a packed DIB.  Windows converts between
' CF_DIB and CF_DIBV5, so asking for the requested id yields the matching
' header layout.

'================================================
' ReadLocalDib
'================================================
Private Function ReadLocalDib(ByVal fmt As Long) As Byte()
    Dim h    As Long
    Dim p    As Long
    Dim size As Long
    Dim b()  As Byte
    If mTestMode Then Exit Function
    On Error GoTo failed
    If Not ClipOpen() Then Exit Function
    h = GetClipboardData(fmt)
    If h <> 0 Then
        size = GlobalSize(h)
        If size > 0 And size <= 67108864 Then
            p = GlobalLock(h)
            If p <> 0 Then
                b = NewBytes(size)
                CopyMemory VarPtr(b(0)), p, size
                GlobalUnlock h
                ReadLocalDib = b
            End If
        End If
    End If
    CloseClipboard
    Exit Function
failed:
    On Error Resume Next
    CloseClipboard
End Function

' Normalises a packed DIB to a 40-byte BITMAPINFOHEADER with BI_RGB plus the
' pixel bytes.  CF_DIBV5 entries carry a 124-byte header and often BI_BITFIELDS
' with an alpha mask; consumers that asked for CF_DIB (Paint, Word) mis-parse
' that and draw nothing.

'================================================
' DibToV3
'================================================
Private Function DibToV3(ByRef dib() As Byte) As Byte()
    Dim n       As Long
    Dim hdr     As Long
    Dim w       As Long
    Dim h       As Long
    Dim bpp     As Long
    Dim comp    As Long
    Dim off     As Long
    Dim stride  As Long
    Dim nPixels As Long
    Dim out()   As Byte
    n = ArrayLen(dib)
    If n < 40 Then
        DibToV3 = dib
        Exit Function
    End If
    hdr = U32LE(dib, 0)
    w = U32LE(dib, 4)
    h = U32LE(dib, 8)
    bpp = U16LE(dib, 14)
    comp = U32LE(dib, 16)
    ' Already what a CF_DIB reader expects.
    If hdr = 40 And comp = 0 Then
        DibToV3 = dib
        Exit Function
    End If
    If bpp <> 24 And bpp <> 32 Then
        DibToV3 = dib
        Exit Function
    End If
    If w <= 0 Or h = 0 Then
        DibToV3 = dib
        Exit Function
    End If
    If hdr >= 108 Then
        off = hdr                           ' BITMAPV4/V5HEADER, no palette
    ElseIf comp = 3 Then
        off = 40 + 12                       ' BI_BITFIELDS masks
    Else
        off = 40
    End If
    If off >= n Then
        DibToV3 = dib
        Exit Function
    End If
    If bpp = 32 Then
        stride = w * 4
    Else
        stride = ((w * 3 + 3) \ 4) * 4
    End If
    ' Copy exactly the pixels the header describes: the clipboard handle can be
    ' larger than the DIB (GlobalSize is an allocation size), and rdpclip
    ' validates the payload against the header.
    nPixels = stride * Abs(h)
    If off + nPixels > n Then nPixels = n - off
    If nPixels <= 0 Then
        DibToV3 = dib
        Exit Function
    End If
    out = NewBytes(40 + nPixels)
    PutU32LE out, 0, 40
    PutU32LE out, 4, w
    PutU32LE out, 8, h                     ' negative height = top-down, kept
    PutU16LE out, 12, 1
    PutU16LE out, 14, bpp
    PutU32LE out, 16, 0                    ' BI_RGB: no masks, no alpha
    PutU32LE out, 20, stride * Abs(h)
    PutU32LE out, 24, U32LE(dib, 24)
    PutU32LE out, 28, U32LE(dib, 28)
    PutU32LE out, 32, 0
    PutU32LE out, 36, 0
    CopyMemory VarPtr(out(40)), VarPtr(dib(off)), nPixels
    DibToV3 = out
End Function

' Size in bytes of the DIB the header describes, or 0 when it cannot be
' computed.  GlobalSize() is the allocation size and can exceed it; rdpclip
' validates the payload against BITMAPINFOHEADER, and a mismatch leaves the
' remote paste pending.

'================================================
' DibNeed
'================================================
Private Function DibNeed(ByRef dib() As Byte) As Long
    Dim hdr     As Long
    Dim w       As Long
    Dim h       As Long
    Dim bpp     As Long
    Dim comp    As Long
    Dim clrUsed As Long
    Dim stride  As Long
    Dim pal     As Long
    Dim need    As Long
    If ArrayLen(dib) < 40 Then Exit Function
    hdr = U32LE(dib, 0)
    w = U32LE(dib, 4)
    h = U32LE(dib, 8)
    bpp = U16LE(dib, 14)
    comp = U32LE(dib, 16)
    clrUsed = U32LE(dib, 32)
    If w <= 0 Or h = 0 Then Exit Function
    Select Case hdr
        Case 40, 52, 56, 108, 124
        Case Else
            Exit Function
    End Select
    Select Case bpp
        Case 1, 4, 8, 16, 24, 32
        Case Else
            Exit Function
    End Select
    stride = ((w * bpp + 31) \ 32) * 4
    If bpp <= 8 Then
        If clrUsed = 0 Or clrUsed > 256 Then
            pal = 4 * CLng(2 ^ bpp)
        Else
            pal = 4 * clrUsed
        End If
    End If
    need = hdr
    If hdr = 40 And comp = 3 Then need = need + 12      ' BI_BITFIELDS masks
    need = need + pal + stride * Abs(h)
    DibNeed = need
End Function

'================================================
' DibSized
'================================================
Private Function DibSized(ByRef dib() As Byte) As Byte()
    Dim n     As Long
    Dim need  As Long
    Dim out() As Byte
    n = ArrayLen(dib)
    need = DibNeed(dib)
    If need <= 0 Or need >= n Then
        DibSized = dib
        Exit Function
    End If
    out = NewBytes(need)
    CopyMemory VarPtr(out(0)), VarPtr(dib(0)), need
    DibSized = out
End Function

' Picks the payload stored under the received format: CF_DIB always gets a
' 40-byte BI_RGB header even if the remote sent V5/BITFIELDS bytes in that
' slot, while CF_DIBV5 keeps the original bytes and also yields a plain DIB.

'================================================
' PrepareLocalImage
'================================================
Private Function PrepareLocalImage(ByRef data() As Byte, ByVal fmt As Long, ByRef extraDib() As Byte) As Byte()
    Dim v3() As Byte
    v3 = DibToV3(data)
    extraDib = NewBytes(0)
    If fmt = CLIP_FMT_DIBV5 Then
        If ArrayLen(v3) >= 4 Then
            If U32LE(v3, 0) = 40 And ArrayLen(v3) < ArrayLen(data) Then extraDib = v3
        End If
        PrepareLocalImage = data
    Else
        If ArrayLen(v3) >= 4 Then
            PrepareLocalImage = v3
        Else
            PrepareLocalImage = data
        End If
    End If
End Function

' Publishes a DIB received from the server and remembers it, so neither the
' poller nor the next format request bounces it back.  A CF_DIBV5 entry also
' gets a plain CF_DIB copy: Paint and most CF_DIB consumers draw nothing from a
' 124-byte V5 header.

'================================================
' SetLocalImage
'================================================
Private Function SetLocalImage(ByRef data() As Byte, ByVal fmt As Long) As Boolean
    Dim hMem   As Long
    Dim hDib   As Long
    Dim dib()  As Byte
    Dim img()  As Byte
    Dim placed As Boolean
    img = PrepareLocalImage(data, fmt, dib)
    hMem = AllocGlobal(img)
    If hMem = 0 Then Exit Function
    If ArrayLen(dib) > 0 Then
        hDib = AllocGlobal(dib)
        If hDib = 0 Then
            GlobalFree hMem
            Exit Function
        End If
    End If
    If Not ClipOpen() Then
        If hMem <> 0 Then GlobalFree hMem
        If hDib <> 0 Then GlobalFree hDib
        Exit Function
    End If
    EmptyClipboard
    If SetClipboardData(fmt, hMem) <> 0 Then
        hMem = 0
        placed = True
    End If
    If hDib <> 0 Then
        If SetClipboardData(CLIP_FMT_DIB, hDib) <> 0 Then
            hDib = 0
            placed = True
        End If
    End If
    CloseClipboard
    If hMem <> 0 Then GlobalFree hMem
    If hDib <> 0 Then GlobalFree hDib
    If Not placed Then
#If DEBUG_BUILD Then
        ClipTrace "clipboard image write failed"
#End If
        Exit Function
    End If
    mImageFormat = fmt
    mImageData = img
    mLastSeq = GetClipboardSequenceNumber()
    mLastLocalText = GetLocalText()
    mLastSentImageFmt = fmt
    mLastSentImageLen = ArrayLen(img)
    SetLocalImage = True
End Function

' Replaces the local clipboard with CF_UNICODETEXT plus CF_TEXT.  VB6's
' Clipboard.SetText only understands the ANSI format, so the Unicode copy is
' written directly with the Win32 API.

'================================================
' SetLocalText
'================================================
Private Function SetLocalText(ByVal text As String) As Boolean
    Dim uni()  As Byte
    Dim ansi() As Byte
    Dim hUni   As Long
    Dim hAnsi  As Long
    Dim placed As Boolean
    uni = Concat(Utf16LeBytes(text), NewBytes(2))
    ansi = Concat(StrConv(text, vbFromUnicode), NewBytes(1))
    hUni = AllocGlobal(uni)
    hAnsi = AllocGlobal(ansi)
    If Not ClipOpen() Then
        If hUni <> 0 Then GlobalFree hUni
        If hAnsi <> 0 Then GlobalFree hAnsi
        ClipLog "clipboard text write: busy"
        Exit Function
    End If
    EmptyClipboard
    If hUni <> 0 Then
        If SetClipboardData(CF_UNICODETEXT, hUni) <> 0 Then
            hUni = 0
            placed = True
        End If
    End If
    If hAnsi <> 0 Then
        If SetClipboardData(CF_TEXT, hAnsi) <> 0 Then
            hAnsi = 0
            placed = True
        End If
    End If
    CloseClipboard
    If hUni <> 0 Then GlobalFree hUni
    If hAnsi <> 0 Then GlobalFree hAnsi
    If Not placed Then
        ClipLog "clipboard text write failed"
        Exit Function
    End If
    mImageFormat = 0
    mImageData = NewBytes(0)
    mLastSentImageFmt = 0
    mLastSentImageLen = 0
    mLastSeq = GetClipboardSequenceNumber()
    SetLocalText = True
End Function

'================================================
' AllocGlobal
'================================================
Private Function AllocGlobal(ByRef data() As Byte) As Long
    Dim hMem As Long
    Dim p    As Long
    If ArrayLen(data) = 0 Then Exit Function
    hMem = GlobalAlloc(GMEM_MOVEABLE Or GMEM_ZEROINIT, ArrayLen(data))
    If hMem = 0 Then Exit Function
    p = GlobalLock(hMem)
    If p = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    CopyMemory ByVal p, VarPtr(data(0)), ArrayLen(data)
    GlobalUnlock hMem
    AllocGlobal = hMem
End Function

' ANSI text response (CF_TEXT): strip trailing NULs and widen the bytes.

'================================================
' FromAnsi
'================================================
Private Function FromAnsi(ByRef b() As Byte, ByVal off As Long, ByVal count As Long) As String
    Dim n     As Long
    Dim tmp() As Byte
    n = count
    Do While n > 0
        If b(off + n - 1) = 0 Then n = n - 1 Else Exit Do
    Loop
    If n <= 0 Then Exit Function
    tmp = DerBytes(b, off, n)
    FromAnsi = StrConv(tmp, vbUnicode)
End Function

'================================================
' FromUtf16Le
'================================================
Private Function FromUtf16Le(ByRef b() As Byte, ByVal off As Long, ByVal count As Long) As String
    Dim n    As Long
    Dim i    As Long
    Dim m    As Long
    Dim s    As String
    Dim code As Long
    ' Stop at the first NUL code unit.  The characters are written into a
    ' pre-sized string with Mid$ so the cost stays linear: appending with
    ' "s = s & ChrW(...)" was O(n^2) and made large text pastes crawl.
    n = count - (count Mod 2)
    For i = 0 To n - 2 Step 2
        If b(off + i) = 0 And b(off + i + 1) = 0 Then
            n = i
            Exit For
        End If
    Next i
    If n <= 0 Then Exit Function
    m = n \ 2
    s = String$(m, vbNullChar)
    For i = 0 To m - 1
        code = b(off + i * 2) + b(off + i * 2 + 1) * &H100&
        Mid$(s, i + 1, 1) = ChrW(code)
    Next i
    FromUtf16Le = s
End Function

#If DEBUG_BUILD Then
' ------------------------------------------------------------------ tests

' Headless test hooks: no socket, no real Windows clipboard.

' Test hook: expands a local path (file or folder) exactly like a clipboard
' copy would and returns "count|name<TAB>size<LF>..." (or "ERR:notice").

'================================================
' ClipboardTestExpandTree
'================================================
Public Function ClipboardTestExpandTree(ByVal rootPath As String) As String
    Dim src(0 To 0) As String
    Dim s           As String
    Dim i           As Long
    src(0) = rootPath
    mNotice = ""
    If Not CollectOutPaths(src, 1) Then
        ClipboardTestExpandTree = "ERR:" & mNotice
    Else
        s = CStr(mFileCount) & "|"
        For i = 0 To mFileCount - 1
            s = s & mFileNames(i) & vbTab & CStr(CLng(mFileSizes(i))) & vbLf
        Next i
        ClipboardTestExpandTree = s
    End If
    mFileCount = 0
    Erase mFilePaths
    Erase mFileNames
    Erase mFileSizes
    mFileCap = 0
    mFgd = NewBytes(0)
    mFileSig = ""
End Function

' Test hook: two consecutive copies in one session (small then large).  The
' arrays keep their allocation between copies, like a real clipboard change.

'================================================
' ClipboardTestExpandTreeSeq
'================================================
Public Function ClipboardTestExpandTreeSeq(ByVal firstPath As String, ByVal secondPath As String) As String
    Dim src(0 To 0) As String
    Dim s           As String
    Dim i           As Long
    src(0) = firstPath
    mNotice = ""
    If Not CollectOutPaths(src, 1) Then
        ClipboardTestExpandTreeSeq = "ERR1:" & mNotice
    Else
        src(0) = secondPath
        If Not CollectOutPaths(src, 1) Then
            ClipboardTestExpandTreeSeq = "ERR2:" & mNotice
        Else
            s = CStr(mFileCount) & "|"
            For i = 0 To mFileCount - 1
                s = s & mFileNames(i) & vbTab & CStr(CLng(mFileSizes(i))) & vbLf
            Next i
            ClipboardTestExpandTreeSeq = s
        End If
    End If
    mFileCount = 0
    Erase mFilePaths
    Erase mFileNames
    Erase mFileSizes
    mFileCap = 0
    mFgd = NewBytes(0)
    mFileSig = ""
End Function

'================================================
' ClipboardTestFgdHex
'================================================
Public Function ClipboardTestFgdHex() As String
    ClipboardTestFgdHex = HexEncode(mFgd)
End Function

' Test hook: exercises the format-list acknowledgement watchdog gate.

'================================================
' ClipboardTestRetryDue
'================================================
Public Function ClipboardTestRetryDue(ByVal tries As Long, ByVal acked As Boolean, ByVal ageMs As Long) As Boolean
    mListSent = True
    mListAck = acked
    mListTries = tries
    mListTick = GetTickCount() - ageMs
    ClipboardTestRetryDue = ClipListRetryDue(GetTickCount())
    mListSent = False
    mListAck = False
    mListTries = 0
    mListTick = 0
End Function

'================================================
' ClipboardTestBegin
'================================================
Public Sub ClipboardTestBegin(ByVal localText As String)
    mTestMode = True
    mTestLocalText = localText
    mTestSink = ""
    mTestLastMsg = 0
    mTestLastData = NewBytes(0)
    mTestLastLen = 0
    mStarted = True
    mCapsSent = False
    mMonitorSent = False
    mMonitorReady = False
    mLongNames = False
    mTempSent = False
    RxReset
    mImageFormat = 0
    mImageData = NewBytes(0)
    mPendingFormat = 0
    mLastSentImageFmt = 0
    mLastSentImageLen = 0
    mMsgSeq = 0
End Sub

' Pretends the local clipboard holds a packed DIB of the given format.

'================================================
' ClipboardTestImage
'================================================
Public Sub ClipboardTestImage(ByRef data() As Byte, ByVal fmt As Long)
    mImageFormat = fmt
    mImageData = data
End Sub

' Test hook: force long format names (as negotiated with a real server).

'================================================
' ClipboardTestLongNames
'================================================
Public Sub ClipboardTestLongNames(ByVal on_ As Boolean)
    mLongNames = on_
End Sub

' Test hook: fake file list (pipe separated) so the descriptor path is testable.

'================================================
' ClipboardTestFiles
'================================================
Public Sub ClipboardTestFiles(ByVal paths As String)
    Dim parts() As String
    Dim i       As Long
    If Len(paths) = 0 Then
        mFileCount = 0
        mFileCap = 0
        mFgd = NewBytes(0)
        mFileSig = ""
        Exit Sub
    End If
    parts = Split(paths, "|")
    mFileCount = UBound(parts) + 1
    ReDim mFilePaths(0 To mFileCount - 1)
    ReDim mFileNames(0 To mFileCount - 1)
    ReDim mFileSizes(0 To mFileCount - 1)
    mFileCap = mFileCount
    For i = 0 To mFileCount - 1
        mFilePaths(i) = parts(i)
        mFileNames(i) = BaseName(parts(i))
        mFileSizes(i) = 0
        On Error Resume Next
        mFileSizes(i) = FsSizeW(parts(i))
        If Err.Number <> 0 Then
            Err.Clear
            mFileSizes(i) = 0
        End If
        On Error GoTo 0
    Next i
    BuildFgd
End Sub

' Test hook: announces the fake clipboard so modTest can inspect the format
' list (which formats we advertise) without a session.

'================================================
' ClipboardTestAnnounce
'================================================
Public Sub ClipboardTestAnnounce()
    SendFormatList mTestLocalText
End Sub

'================================================
' ClipboardTestImageFormat
'================================================
Public Function ClipboardTestImageFormat() As Long
    ClipboardTestImageFormat = mImageFormat
End Function

'================================================
' ClipboardTestEnd
'================================================
Public Sub ClipboardTestEnd()
    mTestMode = False
    mTestLocalText = ""
    mTestSink = ""
End Sub

'================================================
' ClipboardTestText
'================================================
Public Function ClipboardTestText() As String
    ClipboardTestText = mTestSink
End Function

'================================================
' ClipboardTestLastMsg
'================================================
Public Function ClipboardTestLastMsg() As Long
    ClipboardTestLastMsg = mTestLastMsg
End Function

'================================================
' ClipboardTestLastDataHex
'================================================
Public Function ClipboardTestLastDataHex() As String
    ClipboardTestLastDataHex = HexEncode(mTestLastData)
End Function

'================================================
' ClipboardTestPrepareImageHex
'================================================
Public Function ClipboardTestPrepareImageHex(ByRef data() As Byte, ByVal fmt As Long) As String
    Dim extra() As Byte
    Dim out()  As Byte
    out = PrepareLocalImage(data, fmt, extra)
    ClipboardTestPrepareImageHex = HexEncode(out)
End Function
#End If
