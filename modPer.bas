Attribute VB_Name = "modPer"
Option Explicit

' Packed-Encoding-Rules helpers for the MCS layer.
' RDP uses unaligned PER with the simple length forms:
'   < 128      : one octet, 0nnnnnnn
'   < 16384    : two octets, 10nnnnnn nnnnnnnn
' The longer fragmented forms never appear in the RDP connection sequence.

' BER/DER definite length. 0x81 carries one length byte (values 128-255),
' 0x82 two bytes (256-65535), 0x83 three. Encoding 256..16383 as 0x81 was
' wrong: it truncated every record larger than 255 bytes, which is exactly
' how the SPNEGO authenticate (375 bytes) got cut and rejected.

'================================================
' PerLength
'================================================
Public Function PerLength(ByVal n As Long) As Byte()
    Dim b() As Byte
    If n < 0 Then Exit Function
    If n < 128 Then
        ReDim b(0 To 0)
        b(0) = n And &H7F
    ElseIf n < 256 Then
        ReDim b(0 To 1)
        b(0) = &H81
        b(1) = n And &HFF
    ElseIf n < 65536 Then
        ReDim b(0 To 2)
        b(0) = &H82
        b(1) = (n \ 256) And &HFF
        b(2) = n And &HFF
    Else
        ReDim b(0 To 3)
        b(0) = &H83
        b(1) = (n \ 65536) And &HFF
        b(2) = (n \ 256) And &HFF
        b(3) = n And &HFF
    End If
    PerLength = b
End Function

' X.690 long form (0x80|count + big-endian octets) used by the T.125
' Connect Initial envelope: 439 -> 82 01 B7.

'================================================
' BerLength
'================================================
Public Function BerLength(ByVal n As Long) As Byte()
    Dim b()   As Byte
    Dim count As Long
    Dim i     As Long
    Dim v     As Long
    If n < 0 Then Exit Function
    If n < 128 Then
        ReDim b(0 To 0)
        b(0) = n
        BerLength = b
        Exit Function
    End If
    v = n
    count = 0
    Do While v > 0
        count = count + 1
        v = v \ 256
    Loop
    ReDim b(0 To count)
    b(0) = &H80 Or count
    v = n
    For i = count To 1 Step -1
        b(i) = v And &HFF
        v = v \ 256
    Next i
    BerLength = b
End Function

' Reads a PER length determinant at pos; returns the value and advances pos.

'================================================
' PerReadLength
'================================================
Public Function PerReadLength(ByRef buf() As Byte, ByRef pos As Long) As Long
    Dim b0 As Long
    PerReadLength = -1
    If pos >= ArrayLen(buf) Then Exit Function
    b0 = buf(pos) And &HFF
    If (b0 And &H80) = 0 Then
        pos = pos + 1
        PerReadLength = b0
    ElseIf (b0 And &HC0) = &H80 Then
        If pos + 1 >= ArrayLen(buf) Then Exit Function
        PerReadLength = ((b0 And &H3F) * 256) + (buf(pos + 1) And &HFF)
        pos = pos + 2
    Else
        Exit Function
    End If
End Function

' TPKT + X.224 Data wrapper used by every MCS PDU.

'================================================
' TpktX224
'================================================
Public Function TpktX224(ByRef payload() As Byte) As Byte()
    Dim hdr() As Byte
    Dim total As Long
    total = 4 + 3 + ArrayLen(payload)
    hdr = NewBytes(7)
    hdr(0) = &H3
    hdr(1) = &H0
    PutU16BE hdr, 2, total
    hdr(4) = &H2
    hdr(5) = &HF0
    hdr(6) = &H80
    TpktX224 = Concat(hdr, payload)
End Function
