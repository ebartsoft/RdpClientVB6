Attribute VB_Name = "modBytes"
Option Explicit

' Byte-buffer helpers for the RDP stack: endian-safe readers/writers, hex,
' ASCII and UTF-16LE conversion, and a hex dump for /log.
' No external components; Byte arrays and CopyMemory only.

'================================================
' ArrayLen
'================================================
Public Function ArrayLen(ByRef b() As Byte) As Long
    On Error Resume Next
    ArrayLen = UBound(b) - LBound(b) + 1
    If Err.Number <> 0 Then ArrayLen = 0
    Err.Clear
End Function

'================================================
' NewBytes
'================================================
Public Function NewBytes(ByVal count As Long) As Byte()
    Dim b() As Byte
    If count <= 0 Then
        NewBytes = b
        Exit Function
    End If
    ReDim b(0 To count - 1)
    NewBytes = b
End Function

'================================================
' Concat
'================================================
Public Function Concat(ByRef a() As Byte, ByRef b() As Byte) As Byte()
    Dim out() As Byte
    Dim la    As Long
    Dim lb    As Long
    la = ArrayLen(a)
    lb = ArrayLen(b)
    If la + lb = 0 Then
        Concat = out
        Exit Function
    End If
    ReDim out(0 To la + lb - 1)
    If la > 0 Then CopyMemory VarPtr(out(0)), VarPtr(a(LBound(a))), la
    If lb > 0 Then CopyMemory VarPtr(out(la)), VarPtr(b(LBound(b))), lb
    Concat = out
End Function

'================================================
' U8
'================================================
Public Function U8(ByRef b() As Byte, ByVal pos As Long) As Long
    U8 = b(pos) And &HFF
End Function

'================================================
' U16LE
'================================================
Public Function U16LE(ByRef b() As Byte, ByVal pos As Long) As Long
    U16LE = (b(pos) And &HFF) Or ((b(pos + 1) And &HFF) * &H100)
End Function

'================================================
' U16BE
'================================================
Public Function U16BE(ByRef b() As Byte, ByVal pos As Long) As Long
    U16BE = ((b(pos) And &HFF) * &H100) Or (b(pos + 1) And &HFF)
End Function

'================================================
' U32LE
'================================================
Public Function U32LE(ByRef b() As Byte, ByVal pos As Long) As Long
    Dim v As Double
    v = (b(pos) And &HFF) + (b(pos + 1) And &HFF) * 256# + (b(pos + 2) And &HFF) * 65536# + (b(pos + 3) And &HFF) * 16777216#
    ' map to signed Long without overflow
    If v > 2147483647# Then v = v - 4294967296#
    U32LE = CLng(v)
End Function

#If DEBUG_BUILD Then
'================================================
' U32BE
'================================================
Public Function U32BE(ByRef b() As Byte, ByVal pos As Long) As Long
    Dim v As Double
    v = (b(pos) And &HFF) * 16777216# + (b(pos + 1) And &HFF) * 65536# + (b(pos + 2) And &HFF) * 256# + (b(pos + 3) And &HFF)
    If v > 2147483647# Then v = v - 4294967296#
    U32BE = CLng(v)
End Function
#End If

'================================================
' PutU8
'================================================
Public Sub PutU8(ByRef b() As Byte, ByVal pos As Long, ByVal v As Long)
    b(pos) = v And &HFF
End Sub

'================================================
' PutU16LE
'================================================
Public Sub PutU16LE(ByRef b() As Byte, ByVal pos As Long, ByVal v As Long)
    b(pos) = v And &HFF
    b(pos + 1) = (v \ &H100) And &HFF
End Sub

'================================================
' PutU16BE
'================================================
Public Sub PutU16BE(ByRef b() As Byte, ByVal pos As Long, ByVal v As Long)
    b(pos) = (v \ &H100) And &HFF
    b(pos + 1) = v And &HFF
End Sub

' Keep every intermediate <= 255 before narrowing to Byte: converting a
' >2^31 Double with And overflows in VB6 (run-time error 6).

'================================================
' PutU32LE
'================================================
Public Sub PutU32LE(ByRef b() As Byte, ByVal pos As Long, ByVal v As Long)
    Dim d  As Double
    Dim hi As Double
    d = v
    If d < 0 Then d = d + 4294967296#
    hi = Int(d / 256#)
    b(pos) = CByte(d - hi * 256#)
    d = hi
    hi = Int(d / 256#)
    b(pos + 1) = CByte(d - hi * 256#)
    d = hi
    hi = Int(d / 256#)
    b(pos + 2) = CByte(d - hi * 256#)
    b(pos + 3) = CByte(hi)
End Sub

'================================================
' PutU32BE
'================================================
Public Sub PutU32BE(ByRef b() As Byte, ByVal pos As Long, ByVal v As Long)
    Dim d  As Double
    Dim hi As Double
    Dim b0 As Byte
    Dim b1 As Byte
    Dim b2 As Byte
    Dim b3 As Byte
    d = v
    If d < 0 Then d = d + 4294967296#
    hi = Int(d / 256#)
    b0 = CByte(d - hi * 256#)
    d = hi
    hi = Int(d / 256#)
    b1 = CByte(d - hi * 256#)
    d = hi
    hi = Int(d / 256#)
    b2 = CByte(d - hi * 256#)
    b3 = CByte(hi)
    b(pos) = b3
    b(pos + 1) = b2
    b(pos + 2) = b1
    b(pos + 3) = b0
End Sub

'================================================
' HexEncode
'================================================
Public Function HexEncode(ByRef b() As Byte) As String
    Dim i As Long
    Dim n As Long
    Dim s As String
    n = ArrayLen(b)
    If n <= 0 Then Exit Function
    s = String$(n * 2, "0")
    For i = 0 To n - 1
        Mid$(s, i * 2 + 1, 2) = Right$("0" & Hex$(b(LBound(b) + i)), 2)
    Next i
    HexEncode = s
End Function

'================================================
' HexDecode
'================================================
Public Function HexDecode(ByVal s As String) As Byte()
    Dim out() As Byte
    Dim i     As Long
    Dim n     As Long
    s = Replace(s, " ", "")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, vbTab, "")
    n = Len(s) \ 2
    If n = 0 Then
        HexDecode = out
        Exit Function
    End If
    ReDim out(0 To n - 1)
    For i = 1 To n
        out(i - 1) = CByte("&H" & Mid$(s, i * 2 - 1, 2))
    Next i
    HexDecode = out
End Function

'================================================
' AsciiBytes
'================================================
Public Function AsciiBytes(ByVal s As String) As Byte()
    Dim b() As Byte
    b = StrConv(s, vbFromUnicode)
    AsciiBytes = b
End Function

'================================================
' Utf16LeBytes
'================================================
Public Function Utf16LeBytes(ByVal s As String) As Byte()
    Dim b()  As Byte
    Dim i    As Long
    Dim code As Long
    If Len(s) = 0 Then
        Utf16LeBytes = b
        Exit Function
    End If
    ReDim b(0 To Len(s) * 2 - 1)
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1))
        If code < 0 Then code = code + 65536
        b((i - 1) * 2) = code And &HFF
        b((i - 1) * 2 + 1) = (code \ &H100) And &HFF
    Next i
    Utf16LeBytes = b
End Function

'================================================
' ToAscii
'================================================
Public Function ToAscii(ByRef b() As Byte, ByVal start As Long, ByVal count As Long) As String
    Dim i As Long
    Dim s As String
    If count <= 0 Then Exit Function
    s = String$(count, vbNullChar)
    For i = 0 To count - 1
        Mid$(s, i + 1, 1) = Chr$(b(start + i) And &HFF)
    Next i
    ToAscii = s
End Function

' Decodes a UTF-16LE byte range to a String (used by the .rdp reader, whose
' files are UTF-16LE with a BOM).  Embedded NULs are dropped.

'================================================
' FromUtf16Bytes
'================================================
Public Function FromUtf16Bytes(ByRef b() As Byte, ByVal start As Long, ByVal count As Long) As String
    Dim i  As Long
    Dim ch As Long
    Dim s  As String
    If count < 2 Then Exit Function
    For i = 0 To (count \ 2) - 1
        ch = (b(start + i * 2) And &HFF) Or ((b(start + i * 2 + 1) And &HFF) * &H100&)
        If ch <> 0 Then s = s & ChrW$(ch)
    Next i
    FromUtf16Bytes = s
End Function

'================================================
' HexDump
'================================================
Public Function HexDump(ByRef b() As Byte, Optional ByVal maxBytes As Long = 64) As String
    Dim i     As Long
    Dim n     As Long
    Dim line  As String
    Dim s     As String
    Dim chunk As Long
    n = ArrayLen(b)
    If n <= 0 Then
        HexDump = "(empty)"
        Exit Function
    End If
    If maxBytes > 0 And n > maxBytes Then n = maxBytes
    For i = 0 To n - 1
        If i Mod 16 = 0 Then
            If Len(line) > 0 Then s = s & line & vbCrLf
            line = Right$("0000" & Hex$(i), 4) & "  "
        End If
        line = line & Right$("0" & Hex$(b(LBound(b) + i)), 2) & " "
    Next i
    If Len(line) > 0 Then s = s & line
    HexDump = s
End Function
