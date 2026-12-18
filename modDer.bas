Attribute VB_Name = "modDer"
Option Explicit

' Minimal ASN.1 DER writer/reader, enough for CredSSP TSRequest
' (MS-CSSP 2.2.1): SEQUENCE with context-specific [0]..[5] fields.

'================================================
' DerLenBytes
'================================================
Public Function DerLenBytes(ByVal n As Long) As Byte()
    Dim b()         As Byte
    Dim tmp(0 To 3) As Byte
    Dim count       As Long
    Dim i           As Long
    If n < &H80 Then
        ReDim b(0 To 0)
        b(0) = n
        DerLenBytes = b
        Exit Function
    End If
    count = 0
    Do While n > 0
        tmp(count) = n And &HFF
        n = n \ 256
        count = count + 1
    Loop
    ReDim b(0 To count)
    b(0) = &H80 Or count
    For i = 0 To count - 1
        b(i + 1) = tmp(count - 1 - i)
    Next i
    DerLenBytes = b
End Function

'================================================
' DerTLV
'================================================
Public Function DerTLV(ByVal tag As Long, ByRef content() As Byte) As Byte()
    Dim out() As Byte
    Dim n     As Long
    Dim i     As Long
    n = ArrayLen(content)
    out = Concat(NewByteArray(tag And &HFF), DerLenBytes(n))
    For i = 0 To n - 1
        out = Concat(out, NewByteArray(content(LBound(content) + i)))
    Next i
    DerTLV = out
End Function

'================================================
' NewByteArray
'================================================
Private Function NewByteArray(ByVal v As Long) As Byte()
    Dim b(0 To 0) As Byte
    b(0) = v And &HFF
    NewByteArray = b
End Function

'================================================
' DerInt
'================================================
Public Function DerInt(ByVal v As Long) As Byte()
    Dim content() As Byte
    Dim b(0 To 3) As Byte
    Dim n         As Long
    Dim i         As Long
    If v >= 0 Then
        n = 1
        b(0) = v And &HFF
        If v > &HFF Then
            n = 2
            b(0) = (v \ 256) And &HFF
            b(1) = v And &HFF
        End If
        If v > &HFFFF& Then
            n = 3
            b(0) = (v \ 65536) And &HFF
            b(1) = (v \ 256) And &HFF
            b(2) = v And &HFF
        End If
        If v > &HFFFFFF Then
            n = 4
            b(0) = (v \ 16777216) And &HFF
            b(1) = (v \ 65536) And &HFF
            b(2) = (v \ 256) And &HFF
            b(3) = v And &HFF
        End If
        If (b(0) And &H80) <> 0 Then
            ' keep the integer positive
            ReDim content(0 To n)
            content(0) = 0
            For i = 0 To n - 1
                content(i + 1) = b(i)
            Next i
        Else
            ReDim content(0 To n - 1)
            For i = 0 To n - 1
                content(i) = b(i)
            Next i
        End If
    Else
        ReDim content(0 To 3)
        content(0) = &HFF
        content(1) = &HFF
        content(2) = &HFF
        content(3) = &HFF
    End If
    DerInt = DerTLV(&H2, content)
End Function

'================================================
' DerOctet
'================================================
Public Function DerOctet(ByRef b() As Byte) As Byte()
    DerOctet = DerTLV(&H4, b)
End Function

'================================================
' DerSeq
'================================================
Public Function DerSeq(ByRef items() As Byte) As Byte()
    DerSeq = DerTLV(&H30, items)
End Function

' Context-specific constructed field, e.g. DerExplicit(&HA0, DerInt(5)).

'================================================
' DerExplicit
'================================================
Public Function DerExplicit(ByVal tag As Long, ByRef inner() As Byte) As Byte()
    DerExplicit = DerTLV((tag And &H1F) Or &HA0, inner)
End Function

' Reads a TLV header at pos. contentStart points at the first content byte.

'================================================
' DerRead
'================================================
Public Function DerRead(ByRef buf() As Byte, ByVal pos As Long, ByRef tag As Long, ByRef contentStart As Long, ByRef contentLen As Long) As Boolean
    Dim n     As Long
    Dim b0    As Long
    Dim i     As Long
    Dim blen  As Long
    Dim count As Long
    n = ArrayLen(buf)
    If pos < LBound(buf) Or pos + 1 >= n Then Exit Function
    tag = buf(pos) And &HFF
    b0 = buf(pos + 1) And &HFF
    If (b0 And &H80) = 0 Then
        contentStart = pos + 2
        contentLen = b0
    Else
        count = b0 And &H7F
        If count = 0 Or count > 3 Then Exit Function
        If pos + 2 + count >= n Then Exit Function
        blen = 0
        For i = 0 To count - 1
            blen = blen * 256 + (buf(pos + 2 + i) And &HFF)
        Next i
        contentStart = pos + 2 + count
        contentLen = blen
    End If
    If contentStart + contentLen > n Then Exit Function
    DerRead = True
End Function

' Finds the first child with the given tag inside [start, start+len).

'================================================
' DerFind
'================================================
Public Function DerFind(ByRef buf() As Byte, ByVal start As Long, ByVal length As Long, ByVal wantTag As Long, ByRef contentStart As Long, ByRef contentLen As Long) As Boolean
    Dim pos    As Long
    Dim endPos As Long
    Dim t      As Long
    Dim cs     As Long
    Dim cl     As Long
    pos = start
    endPos = start + length
    Do While pos < endPos
        If Not DerRead(buf, pos, t, cs, cl) Then Exit Function
        If t = wantTag Then
            contentStart = cs
            contentLen = cl
            DerFind = True
            Exit Function
        End If
        pos = cs + cl
    Loop
End Function

'================================================
' DerBytes
'================================================
Public Function DerBytes(ByRef buf() As Byte, ByVal start As Long, ByVal length As Long) As Byte()
    Dim out() As Byte
    Dim lb    As Long
    Dim ub    As Long
    If length <= 0 Then
        DerBytes = out
        Exit Function
    End If
    On Error GoTo invalid
    lb = LBound(buf)
    ub = UBound(buf)
    If start < lb Or start > ub Then GoTo invalid
    If length > ub - start + 1 Then GoTo invalid
    ReDim out(0 To length - 1)
    CopyMemory VarPtr(out(0)), VarPtr(buf(start)), length
    DerBytes = out
    Exit Function
invalid:
    DerBytes = out
End Function
