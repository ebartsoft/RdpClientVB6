Attribute VB_Name = "modDvc"
Option Explicit

' Dynamic virtual channel manager (MS-RDPEDYC).
'
' drdynvc is a static virtual channel: DVC PDUs travel inside its
' CHANNEL_PDU_HEADER chunks.  The manager answers the version negotiation,
' opens the channels the server asks for and routes their data.  This client
' only needs one of them - Microsoft::Windows::RDS::DisplayControl, which
' requests desktop size changes (modDisp).
Private Const DVC_CMD_CREATE As Long = &H1
Private Const DVC_CMD_DATA_FIRST As Long = &H2
Private Const DVC_CMD_DATA As Long = &H3
Private Const DVC_CMD_CLOSE As Long = &H4
Private Const DVC_CMD_CAPS As Long = &H5
Private Const DISPLAY_CHANNEL As String = "Microsoft::Windows::RDS::DisplayControl"
' Static virtual channel chunk flags.
Private Const CHANNEL_FLAG_FIRST As Long = &H1
Private Const CHANNEL_FLAG_LAST As Long = &H2
Private Const CHANNEL_PACKET_COMPRESSED As Long = &H200000
' Largest DYNVC_DATA payload before the message must be fragmented.
Private Const DVC_CHUNK As Long = 1590
Private mLog                As String
Private mCapsSeen           As Boolean
Private mCapsVersion        As Long
' Reassembly of CHANNEL_PDU_HEADER chunks (one DVC PDU may span several).
Private mChunk()            As Byte
Private mChunkActive        As Boolean
' Reassembly of a fragmented DVC message (DYNVC_DATA_FIRST + DYNVC_DATA).
Private mMsg()              As Byte
Private mMsgActive          As Boolean
Private mMsgId              As Long
Private mMsgNeed            As Long
Private mDispId             As Long
Private mEchoId             As Long
' Diagnostics for channels this client does not implement (audio etc.).
Private mDataSeen(0 To 255) As Long
Private mDataTick           As Long

#If DEBUG_BUILD Then
'================================================
' DvcLog
'================================================
Public Sub DvcLog(ByVal text As String)
    mLog = mLog & "dvc: " & text & vbCrLf
End Sub
#End If

' Returns and clears the pending log lines so the caller can fold them into
' the session report.

'================================================
' DvcTakeLog
'================================================
Public Function DvcTakeLog() As String
    DvcTakeLog = mLog
    mLog = ""
End Function

'================================================
' DvcReset
'================================================
Public Sub DvcReset()
    Dim i As Long
    mCapsSeen = False
    mCapsVersion = 0
    mChunk = NewBytes(0)
    mChunkActive = False
    mMsg = NewBytes(0)
    mMsgActive = False
    mMsgId = 0
    mMsgNeed = 0
    mDispId = 0
    mEchoId = 0
    mDataTick = 0
    For i = 0 To 255
        mDataSeen(i) = 0
    Next i
    mLog = ""
End Sub

'================================================
' DvcDisplayChannel
'================================================
Public Function DvcDisplayChannel() As Long
    DvcDisplayChannel = mDispId
End Function

' Entry point for a whole slow-path PDU addressed to the drdynvc channel.

'================================================
' DvcHandlePdu
'================================================
Public Sub DvcHandlePdu(ByRef pdu() As Byte)
    Dim n       As Long
    Dim o       As Long
    Dim vlen    As Long
    Dim flags   As Long
    Dim chLen   As Long
    Dim chunk() As Byte
    n = ArrayLen(pdu)
    If n < 7 Then Exit Sub
    o = 7
    If pdu(o) = &H64 Or pdu(o) = &H68 Then o = o + 1
    If o + 5 > n Then Exit Sub
    o = o + 2                                  ' initiator
    o = o + 2                                  ' MCS channel
    If pdu(o) <> &H70 And pdu(o) <> &HF0 Then Exit Sub
    o = o + 1
    vlen = PerReadLength(pdu, o)
    If vlen < 8 Then Exit Sub
    If o + 8 > n Then Exit Sub
    flags = U32LE(pdu, o + 4)
    chLen = vlen - 8
    If o + 8 + chLen > n Then chLen = n - (o + 8)
    If chLen <= 0 Then Exit Sub
    If (flags And CHANNEL_PACKET_COMPRESSED) <> 0 Then
        ' drdynvc is advertised without CHANNEL_OPTION_COMPRESS_RDP, so the
        ' server sends plain chunks.  Report anything else instead of feeding
        ' compressed bytes to the parser.
#If DEBUG_BUILD Then
        DvcLog "compressed channel chunk ignored"
#End If
        Exit Sub
    End If
    chunk = DerBytes(pdu, o + 8, chLen)
    If (flags And CHANNEL_FLAG_FIRST) <> 0 Then
        mChunk = chunk
        mChunkActive = True
    ElseIf mChunkActive Then
        mChunk = Concat(mChunk, chunk)
    Else
        Exit Sub
    End If
    If (flags And CHANNEL_FLAG_LAST) = 0 Then Exit Sub
    mChunkActive = False
    DvcProcessPdu mChunk
End Sub

'================================================
' DvcProcessPdu
'================================================
Private Sub DvcProcessPdu(ByRef b() As Byte)
    Dim n       As Long
    Dim cmd     As Long
    Dim cbId    As Long
    Dim lenBits As Long
    Dim o       As Long
    Dim id      As Long
    Dim total   As Long
    Dim namelen As Long
    Dim name    As String
    Dim part()  As Byte
    n = ArrayLen(b)
    If n < 1 Then Exit Sub
    ' Header byte: cbId in bits 0-1, Sp/Pri in 2-3, Cmd in 4-7 (the field
    ' diagrams list the least significant field first).
    cmd = b(0) \ &H10
    cbId = b(0) And &H3
    lenBits = (b(0) \ &H4) And &H3
    o = 1
    Select Case cmd
        Case DVC_CMD_CAPS
            If n < 4 Then Exit Sub
            mCapsVersion = U16LE(b, 2)
            mCapsSeen = True
#If DEBUG_BUILD Then
            DvcLog "server caps version=" & mCapsVersion
#End If
            ' Version 2 is the highest level implemented here: version 3 adds
            ' compressed DVC data, which this client does not decompress.
            If mCapsVersion > 2 Then
                DvcSendCapsRsp 2
            Else
                DvcSendCapsRsp mCapsVersion
            End If
        Case DVC_CMD_CREATE
            id = DvcReadInt(b, o, cbId)
            If id < 0 Then Exit Sub
            namelen = 0
            Do While o + namelen < n
                If b(o + namelen) = 0 Then Exit Do
                namelen = namelen + 1
            Loop
            name = ToAscii(b, o, namelen)
#If DEBUG_BUILD Then
            DvcLog "create id=" & id & " name=" & name
#End If
            ClipDiag "dvc create id=" & id & " name=" & name
            ' Audio has a working static-channel path; accepting the DVC makes
            ' Windows switch audio to it and stop using rdpsnd.  Decline it so
            ' the server keeps the static channel.
            If StrComp(name, DISPLAY_CHANNEL, vbTextCompare) = 0 Then
                DvcSendCreateRsp id, 0
                mDispId = id
#If DEBUG_BUILD Then
                DvcLog "display control channel open (id=" & id & ")"
#End If
            ElseIf StrComp(name, "ECHO", vbTextCompare) = 0 Then
                DvcSendCreateRsp id, 0
                mEchoId = id
#If DEBUG_BUILD Then
                DvcLog "echo channel open (id=" & id & ")"
#End If
            Else
                ' Audio has a working static-channel path; the other dynamic
                ' channels are not implemented.  Decline instead of claiming
                ' the channel and silently dropping its data.
                DvcSendCreateRsp id, &HC0000001&
#If DEBUG_BUILD Then
                DvcLog "dvc declined id=" & id & " name=" & name
#End If
            End If
        Case DVC_CMD_DATA
            id = DvcReadInt(b, o, cbId)
            If id < 0 Then Exit Sub
            If o >= n Then Exit Sub
            part = DerBytes(b, o, n - o)
            If mMsgActive And id = mMsgId Then
                mMsg = Concat(mMsg, part)
                If ArrayLen(mMsg) >= mMsgNeed Then
                    mMsgActive = False
                    DvcDispatch mMsgId, mMsg
                End If
            Else
                mMsgActive = False
                DvcDispatch id, part
            End If
        Case DVC_CMD_DATA_FIRST
            id = DvcReadInt(b, o, cbId)
            If id < 0 Then Exit Sub
            total = DvcReadInt(b, o, lenBits)
            If total <= 0 Then Exit Sub
            mMsgActive = True
            mMsgId = id
            mMsgNeed = total
            If o < n Then
                mMsg = DerBytes(b, o, n - o)
            Else
                mMsg = NewBytes(0)
            End If
        Case DVC_CMD_CLOSE
            id = DvcReadInt(b, o, cbId)
            If id < 0 Then Exit Sub
#If DEBUG_BUILD Then
            DvcLog "close id=" & id
#End If
            ClipDiag "dvc close id=" & id
            If id = mDispId Then mDispId = 0
            If mMsgActive And id = mMsgId Then mMsgActive = False
        Case Else
#If DEBUG_BUILD Then
            DvcLog "cmd 0x" & Hex$(cmd) & " len=" & n
#End If
    End Select
End Sub

'================================================
' DvcDispatch
'================================================
Private Sub DvcDispatch(ByVal id As Long, ByRef data() As Byte)
    Dim headLen As Long
    If id <> 0 And id = mDispId Then
        DispHandleMessage data
    ElseIf id <> 0 And id = mEchoId Then
        ' Windows opens an ECHO DVC and expects the payload back; when the
        ' client stays silent the session's updates stop arriving.
#If DEBUG_BUILD Then
        DvcLog "echo " & ArrayLen(data) & " bytes"
#End If
        DvcSendData mEchoId, data
    Else
#If DEBUG_BUILD Then
        DvcLog "data for id " & id & " (" & ArrayLen(data) & " bytes) ignored"
#End If
        If id >= 0 And id <= 255 Then
            If mDataSeen(id) < 5 Then
                mDataSeen(id) = mDataSeen(id) + 1
#If DEBUG_BUILD Then
                headLen = ArrayLen(data)
                If headLen > 12 Then headLen = 12
                ClipDiag "dvc data id=" & id & " len=" & ArrayLen(data) & " " & _
                         HexEncode(DerBytes(data, 0, headLen))
#End If
            End If
        End If
    End If
End Sub

' Little-endian integer of 1, 2 or 4 bytes at o; advances o.  -1 on bad size.

'================================================
' DvcReadInt
'================================================
Private Function DvcReadInt(ByRef b() As Byte, ByRef o As Long, ByVal sizeCode As Long) As Long
    Dim bytes As Long
    Dim v     As Long
    Select Case sizeCode
        Case 0: bytes = 1
        Case 1: bytes = 2
        Case 2: bytes = 4
        Case Else: Exit Function
    End Select
    If o + bytes > ArrayLen(b) Then Exit Function
    v = 0
    If bytes >= 1 Then v = b(o) And &HFF
    If bytes >= 2 Then v = v + (b(o + 1) And &HFF) * &H100&
    If bytes = 4 Then v = v + (b(o + 2) And &HFF) * &H10000 + (b(o + 3) And &HFF) * &H1000000
    o = o + bytes
    DvcReadInt = v
End Function

'================================================
' DvcIdBytes
'================================================
Private Function DvcIdBytes(ByVal id As Long) As Long
    If id > &HFFFF& Then
        DvcIdBytes = 4
    ElseIf id > &HFF& Then
        DvcIdBytes = 2
    Else
        DvcIdBytes = 1
    End If
End Function

'================================================
' DvcPutInt
'================================================
Private Sub DvcPutInt(ByRef b() As Byte, ByVal off As Long, ByVal v As Long, ByVal bytes As Long)
    b(off) = v And &HFF
    If bytes >= 2 Then b(off + 1) = (v \ &H100&) And &HFF
    If bytes = 4 Then
        b(off + 2) = (v \ &H10000) And &HFF
        b(off + 3) = (v \ &H1000000) And &HFF
    End If
End Sub

'================================================
' DvcSendCapsRsp
'================================================
Private Sub DvcSendCapsRsp(ByVal version As Long)
    Dim b() As Byte
    b = NewBytes(4)
    b(0) = DVC_CMD_CAPS * &H10             ' cbId 0, Sp 0, Cmd 5
    b(1) = 0                                ' pad
    PutU16LE b, 2, version
    DvcSendStatic b
End Sub

'================================================
' DvcSendCreateRsp
'================================================
Private Sub DvcSendCreateRsp(ByVal id As Long, ByVal status As Long)
    Dim b() As Byte
    Dim idb As Long
    idb = DvcIdBytes(id)
    b = NewBytes(1 + idb + 4)
    b(0) = (idb - 1) Or (DVC_CMD_CREATE * &H10)
    DvcPutInt b, 1, id, idb
    PutU32LE b, 1 + idb, status             ' S_OK
    DvcSendStatic b
End Sub

' Sends one display-control payload to the server.

'================================================
' DvcSendToDisplay
'================================================
Public Function DvcSendToDisplay(ByRef data() As Byte) As Boolean
    If mDispId = 0 Then Exit Function
    DvcSendToDisplay = DvcSendData(mDispId, data)
End Function

'================================================
' DvcSendData
'================================================
Private Function DvcSendData(ByVal id As Long, ByRef data() As Byte) As Boolean
    Dim b()      As Byte
    Dim part()   As Byte
    Dim n        As Long
    Dim idb      As Long
    Dim lenBytes As Long
    Dim off      As Long
    Dim take     As Long
    n = ArrayLen(data)
    idb = DvcIdBytes(id)
    If n <= DVC_CHUNK Then
        b = NewBytes(1 + idb + n)
        b(0) = (idb - 1) Or (DVC_CMD_DATA * &H10)
        DvcPutInt b, 1, id, idb
        If n > 0 Then CopyPart data, b, 1 + idb
        DvcSendData = DvcSendStatic(b)
        Exit Function
    End If
    lenBytes = 1
    If n > 255 Then lenBytes = 2
    take = DVC_CHUNK
    b = NewBytes(1 + idb + lenBytes + take)
    b(0) = (idb - 1) Or ((lenBytes - 1) * &H4) Or (DVC_CMD_DATA_FIRST * &H10)
    DvcPutInt b, 1, id, idb
    DvcPutInt b, 1 + idb, n, lenBytes
    part = DerBytes(data, 0, take)
    CopyPart part, b, 1 + idb + lenBytes
    If Not DvcSendStatic(b) Then Exit Function
    off = take
    Do While off < n
        take = n - off
        If take > DVC_CHUNK Then take = DVC_CHUNK
        b = NewBytes(1 + idb + take)
        b(0) = (idb - 1) Or (DVC_CMD_DATA * &H10)
        DvcPutInt b, 1, id, idb
        part = DerBytes(data, off, take)
        CopyPart part, b, 1 + idb
        If Not DvcSendStatic(b) Then Exit Function
        off = off + take
    Loop
    DvcSendData = True
End Function

'================================================
' CopyPart
'================================================
Private Sub CopyPart(ByRef src() As Byte, ByRef dst() As Byte, ByVal off As Long)
    Dim i As Long
    Dim n As Long
    n = ArrayLen(src)
    For i = 0 To n - 1
        dst(off + i) = src(LBound(src) + i)
    Next i
End Sub

' Wraps a DVC PDU in a CHANNEL_PDU_HEADER chunk on the drdynvc channel.

'================================================
' DvcSendStatic
'================================================
Private Function DvcSendStatic(ByRef payload() As Byte) As Boolean
    Dim chan As Long
    Dim n    As Long
    Dim vc() As Byte
    chan = McsDrdynvcChannel()
    If chan = 0 Then Exit Function
    n = ArrayLen(payload)
    vc = NewBytes(8 + n)
    PutU32LE vc, 0, n
    PutU32LE vc, 4, CHANNEL_FLAG_FIRST Or CHANNEL_FLAG_LAST
    CopyPart payload, vc, 8
    DvcSendStatic = SessionSendChannel(chan, vc)
End Function
