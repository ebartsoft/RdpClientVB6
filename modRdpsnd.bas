Attribute VB_Name = "modRdpsnd"
Option Explicit

' Audio output (MS-RDPEA) over the statically joined rdpsnd channel.
' The server sends its audio formats after the channel joins; we answer with the
' one PCM format we can play, confirm training PDUs, and feed incoming waves to
' winmm's waveOut through a small ring of buffers.  PCM only: every Windows
' server offers it, and compressed formats would need a decoder.
Private Const SNDC_CLOSE As Long = &H1
Private Const SNDC_WAVE As Long = &H2
Private Const SNDC_WAVECONFIRM As Long = &H5
Private Const SNDC_TRAINING As Long = &H6
Private Const SNDC_FORMATS As Long = &H7
Private Const SNDC_SETVOLUME As Long = &H3
Private Const SNDC_SETPITCH As Long = &H4
Private Const SNDC_QUALITYMODE As Long = &HC
Private Const SNDC_WAVE2 As Long = &HD
Private Const TSSNDCAPS_ALIVE As Long = &H1&
Private Const TSSNDCAPS_VOLUME As Long = &H2&
Private Const SND_VOLUME_FULL As Long = -1
Private Const SND_VERSION As Long = 8          ' Windows 8/10/11 client version
Private Const CHANNEL_PACKET_COMPRESSED As Long = &H200000
' Playback ring.
Private Const SND_SLOTS As Long = 8
Private Const SND_SLOT_SIZE As Long = 65536
' waveOut
' Chosen output format and the single entry we advertise back.
Private mWf                           As WAVEFORMATEX
Private mHaveFmt                      As Boolean
Private mCliFmt()                     As Byte
Private mDevOpen                      As Boolean
Private mHwo                          As Long
Private mVolume                       As Long
Private mVolumeReady                  As Boolean
' Channel reassembly (CHANNEL_PDU_HEADER payload may be fragmented).
Private mRx()                         As Byte
Private mRxLen                        As Long
Private mRxCap                        As Long
Private mRxActive                     As Boolean
' WaveInfo state: the Wave PDU that must arrive next.
Private mExpectWave                   As Boolean
Private mWaveTs                       As Long
Private mWaveBlock                    As Long
Private mWaveFirst4(0 To 3)           As Byte
Private mWaveCount                    As Long
Private mSlot(0 To SND_SLOTS - 1)     As WAVEHDR
Private mSlotUsed(0 To SND_SLOTS - 1) As Boolean
Private mSlotData()                   As Byte
Private mLog                          As String
Private mTestMode                     As Boolean
' ------------------------------------------------------------------ entry points

'================================================
' SndStop
'================================================
Public Sub SndStop()
    CloseDevice
    mHaveFmt = False
    mWaveCount = 0
    mExpectWave = False
    mRxActive = False
    mRxLen = 0
    mVolume = SND_VOLUME_FULL
    mVolumeReady = True
    mLog = ""
End Sub

'================================================
' SndTakeLog
'================================================
Public Function SndTakeLog() As String
    SndTakeLog = mLog
    mLog = ""
End Function

' Receives a whole slow-path PDU addressed to the rdpsnd channel.

'================================================
' SndHandlePdu
'================================================
Public Sub SndHandlePdu(ByRef pdu() As Byte)
    Dim o       As Long
    Dim n       As Long
    Dim vlen    As Long
    Dim flags   As Long
    Dim chData  As Long
    Dim chLen   As Long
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
        SndTrace "compressed channel data ignored"
        Exit Sub
    End If
    chunk = DerBytes(pdu, chData, chLen)
    If (flags And 1) <> 0 Then
        RxReset
        mRxActive = True
    ElseIf Not mRxActive Then
        Exit Sub
    End If
    RxAppend chunk
    If (flags And 2) = 0 Then Exit Sub
    mRxActive = False
    msg = DerBytes(mRx, 0, mRxLen)
    RxReset
    SndProcess msg
    SndPump
End Sub

' Recycles finished waveOut buffers; call from the GUI timer too.

'================================================
' SndPump
'================================================
Public Sub SndPump()
    Dim i As Long
    If Not mDevOpen Then Exit Sub
    For i = 0 To SND_SLOTS - 1
        If mSlotUsed(i) Then
            If (mSlot(i).dwFlags And WHDR_DONE) <> 0 Then
                On Error Resume Next
                waveOutUnprepareHeader mHwo, mSlot(i), Len(mSlot(i))
                mSlotUsed(i) = False
            End If
        End If
    Next i
End Sub

' ------------------------------------------------------------------ protocol

'================================================
' SndProcess
'================================================
Private Sub SndProcess(ByRef msg() As Byte)
    Dim n        As Long
    Dim typ      As Long
    Dim bodySize As Long
    Dim body()   As Byte
    n = ArrayLen(msg)
    If n < 1 Then Exit Sub
    ' A Wave PDU has no type byte: it follows the WaveInfo immediately and its
    ' first four bytes are padding replaced by the stored audio prefix.
    If mExpectWave Then
        mExpectWave = False
        PlayWave msg
        Exit Sub
    End If
    If n < 4 Then Exit Sub
    typ = msg(0) And &HFF
    bodySize = U16LE(msg, 2) And &HFFFF&
    If 4 + bodySize > n Then
        SndTrace "bad body size " & bodySize & "/" & n
        Exit Sub
    End If
    body = DerBytes(msg, 4, bodySize)
    Select Case typ
        Case SNDC_FORMATS
            SndServerFormats body
        Case SNDC_TRAINING
            If ArrayLen(body) >= 4 Then
                SndSendPdu SNDC_TRAINING, SndTrainingBody(U16LE(body, 0) And &HFFFF&, U16LE(body, 2) And &HFFFF&)
            End If
        Case SNDC_WAVE
            WaveInfo body
        Case SNDC_WAVE2
            Wave2 body
        Case SNDC_SETVOLUME
            If ArrayLen(body) >= 4 Then
                mVolume = U32LE(body, 0)
                mVolumeReady = True
                ApplyVolume
                SndTrace "volume=0x" & Hex$(mVolume)
            End If
        Case SNDC_SETPITCH
            ' Pitch is not advertised and the spec requires clients to ignore it.
        Case SNDC_CLOSE
            SndStop
        Case Else
            SndTrace "rx type=" & typ & " len=" & bodySize
    End Select
End Sub

' Server Audio Formats and Version body: flags, volume, pitch, port, count,
' last block, version, pad, then AUDIO_FORMAT entries (18 + cbSize bytes).

'================================================
' SndServerFormats
'================================================
Private Sub SndServerFormats(ByRef body() As Byte)
    Dim cnt    As Long
    Dim i      As Long
    Dim p      As Long
    Dim cb     As Long
    Dim tag    As Long
    Dim ch     As Long
    Dim rate   As Long
    Dim bits   As Long
    Dim entLen As Long
    If ArrayLen(body) < 20 Then Exit Sub
    cnt = U16LE(body, 14)
    SndTrace "server formats n=" & cnt & " ver=" & U16LE(body, 17)
    If cnt <= 0 Then Exit Sub
    p = 20
    ' A format (re)negotiation invalidates any open device; the next wave
    ' reopens it with the newly selected format.
    If mDevOpen Then CloseDevice
    mHaveFmt = False
    For i = 0 To cnt - 1
        If p + 18 > ArrayLen(body) Then Exit For
        tag = U16LE(body, p) And &HFFFF&
        ch = U16LE(body, p + 2)
        rate = U32LE(body, p + 4)
        bits = U16LE(body, p + 14)
        cb = U16LE(body, p + 16)
        If p + 18 + cb > ArrayLen(body) Then Exit For
        entLen = 18 + cb
        SndTrace "  fmt tag=" & tag & " ch=" & ch & " rate=" & rate & " bits=" & bits
        If Not mHaveFmt Then
            If tag = WAVE_FORMAT_PCM And (ch = 1 Or ch = 2) And (bits = 8 Or bits = 16) And rate >= 8000 And rate <= 48000 Then
                SelectFormat body, p, ch, rate, bits
                mCliFmt = DerBytes(body, p, entLen)
                SndTrace "selected pcm ch=" & ch & " rate=" & rate & " bits=" & bits
            End If
        End If
        p = p + entLen
    Next i
    If Not mHaveFmt Then
        SndTrace "no usable pcm format offered"
        Exit Sub
    End If
    SndSendPdu SNDC_FORMATS, SndFormatsBody()
    SndSendQuality
End Sub

'================================================
' SelectFormat
'================================================
Private Sub SelectFormat(ByRef body() As Byte, ByVal p As Long, ByVal ch As Long, ByVal rate As Long, ByVal bits As Long)
    SndSetFormat ch, rate, bits
End Sub

'================================================
' SndSetFormat
'================================================
Private Sub SndSetFormat(ByVal ch As Long, ByVal rate As Long, ByVal bits As Long)
    mWf.wFormatTag = WAVE_FORMAT_PCM
    mWf.nChannels = ch
    mWf.nSamplesPerSec = rate
    mWf.wBitsPerSample = bits
    mWf.nBlockAlign = ch * (bits \ 8)
    mWf.nAvgBytesPerSec = rate * mWf.nBlockAlign
    mWf.cbSize = 0
    mHaveFmt = True
End Sub

' 18-byte AUDIO_FORMAT entry for the current mWf (cbSize = 0).

' Client Audio Formats body: our single PCM entry.

'================================================
' SndFormatsBody
'================================================
Private Function SndFormatsBody() As Byte()
    Dim n      As Long
    Dim body() As Byte
    Dim i      As Long
    n = ArrayLen(mCliFmt)
    body = NewBytes(20 + n)
    If Not mVolumeReady Then
        mVolume = SND_VOLUME_FULL
        mVolumeReady = True
    End If
    PutU32LE body, 0, TSSNDCAPS_ALIVE Or TSSNDCAPS_VOLUME
    PutU32LE body, 4, mVolume
    PutU32LE body, 8, 0
    PutU16LE body, 12, 0
    PutU16LE body, 14, 1
    body(16) = 0
    PutU16LE body, 17, SND_VERSION
    body(19) = 0
    For i = 0 To n - 1
        body(20 + i) = mCliFmt(i)
    Next i
    SndFormatsBody = body
End Function

'================================================
' SndTrainingBody
'================================================
Private Function SndTrainingBody(ByVal ts As Long, ByVal pack As Long) As Byte()
    Dim b() As Byte
    b = NewBytes(4)
    PutU16LE b, 0, ts
    PutU16LE b, 2, pack
    SndTrainingBody = b
End Function

' Version 6+ clients must follow the formats PDU with a Quality Mode PDU.

'================================================
' SndSendQuality
'================================================
Private Sub SndSendQuality()
    Dim b() As Byte
    b = NewBytes(4)
    PutU16LE b, 0, 0                      ' DYNAMIC_QUALITY
    PutU16LE b, 2, 0
    SndSendPdu SNDC_QUALITYMODE, b
End Sub

' WaveInfo: ts, format, block, 3 pad then the first four audio bytes.  The next
' channel PDU is the Wave PDU whose four pad bytes are those four bytes.

'================================================
' WaveInfo
'================================================
Private Sub WaveInfo(ByRef body() As Byte)
    Dim fmtNo As Long
    If ArrayLen(body) < 12 Then Exit Sub
    mWaveTs = U16LE(body, 0) And &HFFFF&
    fmtNo = U16LE(body, 2) And &HFFFF&
    mWaveBlock = body(4) And &HFF
    mWaveFirst4(0) = body(8)
    mWaveFirst4(1) = body(9)
    mWaveFirst4(2) = body(10)
    mWaveFirst4(3) = body(11)
    If fmtNo <> 0 Then
        SndTrace "wave fmt=" & fmtNo & " ignored"
        Exit Sub
    End If
    mExpectWave = True
End Sub

' Wave2 carries the whole sample; its 32-bit audio timestamp replaces the
' prefix trick.

'================================================
' Wave2
'================================================
Private Sub Wave2(ByRef body() As Byte)
    Dim n       As Long
    Dim audio() As Byte
    n = ArrayLen(body)
    If n < 12 Then Exit Sub
    mWaveTs = U16LE(body, 0) And &HFFFF&
    mWaveBlock = body(4) And &HFF
    audio = DerBytes(body, 12, n - 12)
    PlayAudio audio
    SndConfirm
End Sub

' Wave PDU: 4 pad bytes (replaced by the WaveInfo prefix) then the rest.

'================================================
' PlayWave
'================================================
Private Sub PlayWave(ByRef msg() As Byte)
    Dim n       As Long
    Dim audio() As Byte
    Dim i       As Long
    n = ArrayLen(msg)
    If n < 4 Then
        SndConfirm
        Exit Sub
    End If
    audio = NewBytes(n)
    audio(0) = mWaveFirst4(0)
    audio(1) = mWaveFirst4(1)
    audio(2) = mWaveFirst4(2)
    audio(3) = mWaveFirst4(3)
    For i = 4 To n - 1
        audio(i) = msg(i)
    Next i
    PlayAudio audio
    SndConfirm
End Sub

'================================================
' SndConfirm
'================================================
Private Sub SndConfirm()
    Dim b() As Byte
    b = NewBytes(4)
    PutU16LE b, 0, mWaveTs
    b(2) = mWaveBlock And &HFF
    b(3) = 0
    SndSendPdu SNDC_WAVECONFIRM, b
End Sub

'================================================
' PlayAudio
'================================================
Private Sub PlayAudio(ByRef data() As Byte)
    Dim n As Long
    n = ArrayLen(data)
    If n <= 0 Then Exit Sub
    If Not mHaveFmt Then Exit Sub
    mWaveCount = mWaveCount + 1
    If mWaveCount <= 3 Or (mWaveCount Mod 200) = 0 Then
        SndTrace "wave #" & mWaveCount & " bytes=" & n
    End If
    If mTestMode Then Exit Sub
    If Not EnsureDevice() Then
        ' No sound card: keep confirming so the server does not stall.
        SndTrace "no audio device, wave dropped"
        Exit Sub
    End If
    QueueBuffer data
End Sub

' ------------------------------------------------------------------ playback

'================================================
' EnsureDevice
'================================================
Private Function EnsureDevice() As Boolean
    If mDevOpen Then
        EnsureDevice = True
        Exit Function
    End If
    If Not mHaveFmt Then Exit Function
    If waveOutOpen(mHwo, WAVE_MAPPER, mWf, 0, 0, 0) <> 0 Then
        mHwo = 0
        Exit Function
    End If
    mDevOpen = True
    ApplyVolume
    EnsureDevice = True
End Function

' Applies the last server-set volume to the open waveOut device.  The
' 32-bit value uses the same left-low / right-high layout as
' waveOutSetVolume, so it is passed through unchanged.

'================================================
' ApplyVolume
'================================================
Private Sub ApplyVolume()
    If mTestMode Then Exit Sub
    If Not mDevOpen Then Exit Sub
    On Error Resume Next
    waveOutSetVolume mHwo, mVolume
    On Error GoTo 0
End Sub

' Closes the output device and releases the ring slots.  Called on stop, on a
' format change and when waveOut fails, so the next wave reopens cleanly
' instead of being dropped for the rest of the session.

'================================================
' CloseDevice
'================================================
Private Sub CloseDevice()
    Dim i As Long
    If mDevOpen Then
        On Error Resume Next
        waveOutReset mHwo
        For i = 0 To SND_SLOTS - 1
            If mSlotUsed(i) Then
                waveOutUnprepareHeader mHwo, mSlot(i), Len(mSlot(i))
                mSlotUsed(i) = False
            End If
        Next i
        waveOutClose mHwo
        On Error GoTo 0
    End If
    mDevOpen = False
    mHwo = 0
End Sub

'================================================
' QueueBuffer
'================================================
Private Sub QueueBuffer(ByRef data() As Byte)
    Dim i    As Long
    Dim slot As Long
    Dim n    As Long
    n = ArrayLen(data)
    If n > SND_SLOT_SIZE Then n = SND_SLOT_SIZE
    If n <= 0 Then Exit Sub
    If ArrayLen(mSlotData) = 0 Then
        mSlotData = NewBytes(SND_SLOTS * SND_SLOT_SIZE)
    End If
    SndPump
    slot = -1
    For i = 0 To SND_SLOTS - 1
        If Not mSlotUsed(i) Then
            slot = i
            Exit For
        End If
    Next i
    If slot < 0 Then
        SndTrace "ring full, wave dropped"
        Exit Sub
    End If
    CopyMemory VarPtr(mSlotData(slot * SND_SLOT_SIZE)), VarPtr(data(0)), n
    mSlot(slot).lpData = VarPtr(mSlotData(slot * SND_SLOT_SIZE))
    mSlot(slot).dwBufferLength = n
    mSlot(slot).dwBytesRecorded = 0
    mSlot(slot).dwUser = 0
    mSlot(slot).dwFlags = 0
    mSlot(slot).dwLoops = 1
    mSlot(slot).lpNext = 0
    mSlot(slot).reserved = 0
    If waveOutPrepareHeader(mHwo, mSlot(slot), Len(mSlot(slot))) <> 0 Then
        CloseDevice
        Exit Sub
    End If
    If waveOutWrite(mHwo, mSlot(slot), Len(mSlot(slot))) <> 0 Then
        On Error Resume Next
        waveOutUnprepareHeader mHwo, mSlot(slot), Len(mSlot(slot))
        On Error GoTo 0
        CloseDevice
        Exit Sub
    End If
    mSlotUsed(slot) = True
End Sub

' ------------------------------------------------------------------ transport

'================================================
' SndSendPdu
'================================================
Private Sub SndSendPdu(ByVal msgType As Long, ByRef body() As Byte)
    Dim n        As Long
    Dim pdu()    As Byte
    Dim chunk()  As Byte
    Dim framed() As Byte
    Dim i        As Long
    If mTestMode Then Exit Sub
    n = 4 + ArrayLen(body)
    pdu = NewBytes(n)
    pdu(0) = msgType And &HFF
    pdu(1) = 0
    PutU16LE pdu, 2, ArrayLen(body)
    For i = 0 To ArrayLen(body) - 1
        pdu(4 + i) = body(i)
    Next i
    ' One static-channel chunk: the header length is the channel payload size.
    chunk = NewBytes(8 + n)
    PutU32LE chunk, 0, n
    PutU32LE chunk, 4, &H13&          ' SHOW_PROTOCOL | FIRST | LAST
    For i = 0 To n - 1
        chunk(8 + i) = pdu(i)
    Next i
    framed = McsSendDataTo(McsSndChannel(), chunk)
    If ArrayLen(framed) > 0 Then
        If Not SessionSendRaw(framed) Then SndTrace "send failed type=" & msgType
    Else
        SndTrace "no channel for type=" & msgType
    End If
    SndTrace "tx type=" & msgType & " len=" & n
End Sub

'================================================
' RxReset
'================================================
Private Sub RxReset()
    mRxLen = 0
    mRxActive = False
End Sub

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
        If cap < 8192 Then cap = 8192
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
' SndTrace
'================================================
Private Sub SndTrace(ByVal text As String)
    mLog = mLog & "snd: " & text & vbCrLf
End Sub

' ------------------------------------------------------------------ test hooks

' Parses a Server Audio Formats body and returns the selected format as
' "pcm ch rate bits", or "" when nothing usable is offered.

#If DEBUG_BUILD Then
'================================================
' SndTestSelectBody
'================================================
Public Function SndTestSelectBody(ByVal hexBody As String) As String
    Dim b() As Byte
    SndStop
    mTestMode = True
    b = HexDecode(hexBody)
    SndServerFormats b
    If mHaveFmt Then
        SndTestSelectBody = "pcm " & mWf.nChannels & " " & mWf.nSamplesPerSec & " " & _
                            mWf.wBitsPerSample
    End If
    SndStop
    mTestMode = False
End Function
#End If

' Runs one complete RDPSND PDU through the parser without touching the sound
' device or the network; returns the trace it produced.

#If DEBUG_BUILD Then
'================================================
' SndTestProcess
'================================================
Public Function SndTestProcess(ByVal hexMsg As String) As String
    Dim msg() As Byte
    Dim s     As String
    SndStop
    mTestMode = True
    SndSetFormat 2, 44100, 16
    msg = HexDecode(hexMsg)
    SndProcess msg
    s = SndTakeLog()
    SndStop
    mTestMode = False
    SndTestProcess = s
End Function
#End If

' Length of the Client Audio Formats PDU (4-byte header + 20 + one entry).

#If DEBUG_BUILD Then
'================================================
' SndTestClientFormatsLen
'================================================
Public Function SndTestClientFormatsLen() As Long
    SndTestClientFormatsLen = 4 + 20 + ArrayLen(mCliFmt)
End Function
#End If

' WaveInfo prefix + Wave PDU payload -> the audio bytes that get queued.

#If DEBUG_BUILD Then
'================================================
' SndTestAssembleWave
'================================================
Public Function SndTestAssembleWave(ByVal hexWaveInfo As String, ByVal hexWave As String) As String
    Dim info()  As Byte
    Dim wave()  As Byte
    Dim audio() As Byte
    Dim n       As Long
    Dim i       As Long
    info = HexDecode(hexWaveInfo)
    wave = HexDecode(hexWave)
    mExpectWave = False
    If ArrayLen(info) >= 12 Then
        mWaveFirst4(0) = info(8)
        mWaveFirst4(1) = info(9)
        mWaveFirst4(2) = info(10)
        mWaveFirst4(3) = info(11)
    End If
    n = ArrayLen(wave)
    If n < 4 Then Exit Function
    audio = NewBytes(n)
    audio(0) = mWaveFirst4(0)
    audio(1) = mWaveFirst4(1)
    audio(2) = mWaveFirst4(2)
    audio(3) = mWaveFirst4(3)
    For i = 4 To n - 1
        audio(i) = wave(i)
    Next i
    SndTestAssembleWave = HexEncode(audio)
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' SndTestClientFormatsFlags
'================================================
Public Function SndTestClientFormatsFlags() As Long
    Dim b() As Byte
    b = SndFormatsBody()
    SndTestClientFormatsFlags = U32LE(b, 0)
End Function
#End If

#If DEBUG_BUILD Then
'================================================
' SndTestVolumeAfter
'================================================
Public Function SndTestVolumeAfter(ByVal hexMsg As String) As Long
    Dim msg() As Byte
    SndStop
    mTestMode = True
    msg = HexDecode(hexMsg)
    SndProcess msg
    SndTestVolumeAfter = mVolume
    SndStop
    mTestMode = False
End Function
#End If
