Attribute VB_Name = "modTpkt"
Option Explicit

' TPKT (RFC 1006) and X.224 connection setup, plus the RDP negotiation blob
' (MS-RDPBCGR 2.2.1.1 / 2.2.1.2).
Public Const NEG_RDP As Long = 0
Public Const NEG_SSL As Long = 1
Public Const NEG_HYBRID As Long = 2
Public Const NEG_HYBRID_EX As Long = 8
' Flags from the most recent RDP Negotiation Response.
Private mLastNegFlags As Long
' Connection Request: TPKT(4) + X.224 CR(7) + RDP Negotiation Request(8) = 19 bytes.

'================================================
' BuildX224Cr
'================================================
Public Function BuildX224Cr(ByVal requestedProtocols As Long) As Byte()
    Dim out() As Byte
    ReDim out(0 To 18)
    ' TPKT
    out(0) = &H3
    out(1) = &H0
    out(2) = &H0
    out(3) = &H13              ' length 19
    ' X.224 Connection Request
    out(4) = &HE               ' LI = 14
    out(5) = &HE0              ' CR
    out(6) = &H0               ' dst-ref
    out(7) = &H0
    out(8) = &H0               ' src-ref
    out(9) = &H0
    out(10) = &H0              ' class 0
    ' RDP Negotiation Request
    out(11) = &H1              ' type = negotiation request
    out(12) = &H0              ' flags
    out(13) = &H8              ' length = 8, little-endian
    out(14) = &H0
    PutU32LE out, 15, requestedProtocols
    BuildX224Cr = out
End Function

' Connection Request with the optional routing cookie a real client sends:
'   Cookie: mstshash=<user>\r\n

'================================================
' BuildX224CrCookie
'================================================
Public Function BuildX224CrCookie(ByVal requestedProtocols As Long, ByVal user As String) As Byte()
    Dim out() As Byte
    Dim cb()  As Byte
    Dim n     As Long
    Dim i     As Long
    cb = AsciiBytes("Cookie: mstshash=" & user & vbCrLf)
    n = 11 + ArrayLen(cb) + 8
    ReDim out(0 To n - 1)
    out(0) = &H3
    out(1) = &H0
    PutU16BE out, 2, n
    out(4) = CByte((n - 5) And &HFF)   ' LI
    out(5) = &HE0                      ' CR
    For i = 0 To ArrayLen(cb) - 1
        out(11 + i) = cb(i)
    Next i
    out(11 + ArrayLen(cb)) = &H1       ' negotiation request
    out(12 + ArrayLen(cb)) = &H0
    PutU16LE out, 13 + ArrayLen(cb), 8
    PutU32LE out, 15 + ArrayLen(cb), requestedProtocols
    BuildX224CrCookie = out
End Function

' Parses a Connection Confirm (or a negotiation failure) and reports the selected
' protocol. Returns True when the server answered with a well-formed CC.

'================================================
' ParseX224Cc
'================================================
Public Function ParseX224Cc(ByRef buf() As Byte, ByRef selectedProtocol As Long, ByRef detail As String) As Boolean
    Dim n       As Long
    Dim i       As Long
    Dim pduType As Long
    Dim pduLen  As Long
    selectedProtocol = -1
    mLastNegFlags = 0
    n = ArrayLen(buf)
    If n < 11 Then
        detail = "short response (" & n & " bytes)"
        Exit Function
    End If
    If buf(0) <> &H3 Then
        detail = "not TPKT"
        Exit Function
    End If
    If buf(5) <> &HD0 Then
        detail = "X.224 code 0x" & Hex$(buf(5)) & " (expected 0xD0 = Connection Confirm)"
        Exit Function
    End If
    ' Negotiation data starts at offset 11 when present.
    If n >= 19 Then
        pduType = buf(11)
        pduLen = U16LE(buf, 13)
        If pduLen < 8 Or 11 + pduLen > n Then
            detail = "bad negotiation length " & pduLen
            Exit Function
        End If
        Select Case pduType
            Case &H2
                selectedProtocol = U32LE(buf, 15)
                mLastNegFlags = buf(12) And &HFF
                detail = "negotiation response, selected=" & ProtocolName(selectedProtocol)
                ParseX224Cc = True
            Case &H3
                detail = "negotiation failure, code=" & U32LE(buf, 15)
            Case Else
                detail = "unexpected negotiation pdu type " & pduType
        End Select
    Else
        ' No negotiation blob: server chose plain RDP security.
        selectedProtocol = NEG_RDP
        detail = "connection confirm without negotiation (assume RDP)"
        ParseX224Cc = True
        Exit Function
    End If
    ' tolerate servers that omit the negotiation blob
    For i = 11 To n - 8
        If buf(i) = &H2 And U16LE(buf, i + 2) = 8 Then
            selectedProtocol = U32LE(buf, i + 4)
            mLastNegFlags = buf(i + 1) And &HFF
            detail = "negotiation response at offset " & i & ", selected=" & ProtocolName(selectedProtocol)
            ParseX224Cc = True
            Exit Function
        End If
    Next i
End Function

' True when the server's Negotiation Response advertised support for
' Extended Client Data Blocks (EXTENDED_CLIENT_DATA_SUPPORTED, 0x01).

'================================================
' X224ExtendedDataSupported
'================================================
Public Function X224ExtendedDataSupported() As Boolean
    X224ExtendedDataSupported = ((mLastNegFlags And &H1) <> 0)
End Function

'================================================
' ProtocolName
'================================================
Public Function ProtocolName(ByVal p As Long) As String
    If p = NEG_RDP Then
        ProtocolName = "RDP (standard security)"
    ElseIf p = NEG_SSL Then
        ProtocolName = "TLS"
    ElseIf p = NEG_HYBRID Then
        ProtocolName = "TLS + CredSSP (NLA)"
    ElseIf p = NEG_HYBRID_EX Then
        ProtocolName = "TLS + CredSSP (NLA, extended)"
    Else
        ProtocolName = "unknown (" & p & ")"
    End If
End Function
