Attribute VB_Name = "modAesGcm"
Option Explicit

' AES-256-GCM in pure VB6.
'
' Only the forward AES cipher is needed: GCM runs AES in CTR mode for both
' sealing and opening, so file/record decryption never needs InvMixColumns.
' GHASH is the straightforward GF(2^128) shifter; messages here are small
' (TLS records), so clarity beats table tricks.
'
' Known-answer test in modTest: NIST-style vector produced by CNG.
Private gReady          As Boolean
Private gSbox(0 To 255) As Byte
Private gRk(0 To 239)   As Byte              ' 15 round keys x 16 bytes
' ------------------------------------------------------------------ public
' Seals plain() into cipherOut(), writing the 16-byte tag into tag().

'================================================
' AesGcmSeal
'================================================
Public Function AesGcmSeal(ByRef key() As Byte, ByRef nonce() As Byte, ByRef aad() As Byte, ByRef plain() As Byte, ByRef tag() As Byte, ByRef cipherOut() As Byte) As Boolean
    Dim h()    As Byte
    Dim j0()   As Byte
    Dim ctr()  As Byte
    Dim ks()   As Byte
    Dim n      As Long
    Dim i      As Long
    Dim blocks As Long
    Dim off    As Long
    Dim take   As Long
    AesGcmSeal = False
    If ArrayLen(key) <> 32 Or ArrayLen(nonce) <> 12 Then Exit Function
    EnsureTables
    ExpandKey key
    ' H = E(K, 0^128)
    h = NewBytes(16)
    EncryptBlock h
    ' J0 = nonce || 00 00 00 01
    j0 = NewBytes(16)
    For i = 0 To 11
        j0(i) = nonce(LBound(nonce) + i)
    Next i
    j0(15) = 1
    n = ArrayLen(plain)
    If n > 0 Then ReDim cipherOut(0 To n - 1) Else cipherOut = SplitNothing()
    ctr = j0
    ks = NewBytes(16)
    off = 0
    blocks = (n + 15) \ 16
    Do While off < n
        IncCounter ctr
        CopyBytes ctr, ks
        EncryptBlock ks
        take = n - off
        If take > 16 Then take = 16
        For i = 0 To take - 1
            cipherOut(off + i) = (plain(LBound(plain) + off + i) And &HFF) Xor (ks(i) And &HFF)
        Next i
        off = off + take
    Loop
    tag = GcmTag(h, j0, aad, cipherOut)
    AesGcmSeal = True
End Function

' Opens cipher() into plainOut(); fails when the tag does not verify.

'================================================
' AesGcmUnseal
'================================================
Public Function AesGcmUnseal(ByRef key() As Byte, ByRef nonce() As Byte, ByRef aad() As Byte, ByRef cipher() As Byte, ByRef tag() As Byte, ByRef plainOut() As Byte) As Boolean
    Dim h()    As Byte
    Dim j0()   As Byte
    Dim ctr()  As Byte
    Dim ks()   As Byte
    Dim want() As Byte
    Dim n      As Long
    Dim i      As Long
    Dim off    As Long
    Dim take   As Long
    AesGcmUnseal = False
    If ArrayLen(key) <> 32 Or ArrayLen(nonce) <> 12 Then Exit Function
    If ArrayLen(tag) <> 16 Then Exit Function
    EnsureTables
    ExpandKey key
    h = NewBytes(16)
    EncryptBlock h
    j0 = NewBytes(16)
    For i = 0 To 11
        j0(i) = nonce(LBound(nonce) + i)
    Next i
    j0(15) = 1
    want = GcmTag(h, j0, aad, cipher)
    For i = 0 To 15
        If want(i) <> tag(LBound(tag) + i) Then Exit Function
    Next i
    n = ArrayLen(cipher)
    If n > 0 Then ReDim plainOut(0 To n - 1) Else plainOut = SplitNothing()
    ctr = j0
    ks = NewBytes(16)
    off = 0
    Do While off < n
        IncCounter ctr
        CopyBytes ctr, ks
        EncryptBlock ks
        take = n - off
        If take > 16 Then take = 16
        For i = 0 To take - 1
            plainOut(off + i) = (cipher(LBound(cipher) + off + i) And &HFF) Xor (ks(i) And &HFF)
        Next i
        off = off + take
    Loop
    AesGcmUnseal = True
End Function

' Exposed for the AES self-test: encrypts one 16-byte block in place.

#If DEBUG_BUILD Then
'================================================
' AesEncryptBlockForTest
'================================================
Public Sub AesEncryptBlockForTest(ByRef block() As Byte, ByRef key() As Byte)
    EnsureTables
    ExpandKey key
    EncryptBlock block
End Sub
#End If

' ------------------------------------------------------------------ GCM

'================================================
' GcmTag
'================================================
Private Function GcmTag(ByRef h() As Byte, ByRef j0() As Byte, ByRef aad() As Byte, ByRef cipher() As Byte) As Byte()
    Dim s()      As Byte
    Dim ek()     As Byte
    Dim lens()   As Byte
    Dim i        As Long
    Dim aadLen   As Long
    Dim ctLen    As Long
    Dim padded() As Byte
    s = NewBytes(16)
    aadLen = ArrayLen(aad)
    If aadLen > 0 Then
        padded = Pad16(aad)
        GhashBlocks s, h, padded
    End If
    ctLen = ArrayLen(cipher)
    If ctLen > 0 Then
        padded = Pad16(cipher)
        GhashBlocks s, h, padded
    End If
    lens = NewBytes(16)
    PutLen64 lens, 0, aadLen * 8
    PutLen64 lens, 8, ctLen * 8
    XorBytes s, lens
    GhashMul s, h
    ek = j0
    EncryptBlock ek
    For i = 0 To 15
        s(i) = s(i) Xor ek(i)
    Next i
    GcmTag = s
End Function

' S = S xor (each 16-byte block, then multiplied by H)

'================================================
' GhashBlocks
'================================================
Private Sub GhashBlocks(ByRef s() As Byte, ByRef h() As Byte, ByRef padded() As Byte)
    Dim off          As Long
    Dim n            As Long
    Dim blk(0 To 15) As Byte
    Dim i            As Long
    n = ArrayLen(padded)
    off = 0
    Do While off < n
        For i = 0 To 15
            blk(i) = padded(off + i)
        Next i
        XorBytes s, blk
        GhashMul s, h
        off = off + 16
    Loop
End Sub

' Z = X * H in GF(2^128), big-endian bit order, reduction x^128+x^7+x^2+x+1.

'================================================
' GhashMul
'================================================
Private Sub GhashMul(ByRef x() As Byte, ByRef h() As Byte)
    Dim z(0 To 15) As Byte
    Dim v(0 To 15) As Byte
    Dim i          As Long
    Dim j          As Long
    Dim b          As Long
    Dim carry      As Long
    For i = 0 To 15
        v(i) = h(i)
    Next i
    For i = 0 To 127
        b = (x(i \ 8) And &HFF)
        If (b And (128 \ (2 ^ (i Mod 8)))) <> 0 Then
            For j = 0 To 15
                z(j) = z(j) Xor v(j)
            Next j
        End If
        ' V = V >> 1, and fold the bit shifted out of the bottom
        carry = 0
        For j = 0 To 15
            b = v(j) And &HFF
            v(j) = ((b \ 2) Or (carry * 128)) And &HFF
            carry = b And 1
        Next j
        If carry <> 0 Then v(0) = v(0) Xor &HE1
    Next i
    For i = 0 To 15
        x(i) = z(i)
    Next i
End Sub

'================================================
' IncCounter
'================================================
Private Sub IncCounter(ByRef ctr() As Byte)
    Dim i As Long
    Dim v As Long
    For i = 15 To 12 Step -1
        v = (ctr(i) And &HFF) + 1
        ctr(i) = v And &HFF
        If v <= 255 Then Exit Sub
    Next i
End Sub

' ------------------------------------------------------------------ AES

'================================================
' EncryptBlock
'================================================
Private Sub EncryptBlock(ByRef s() As Byte)
    Dim r As Long
    AddRoundKey s, 0
    For r = 1 To 13
        SubBytes s
        ShiftRows s
        MixColumns s
        AddRoundKey s, r
    Next r
    SubBytes s
    ShiftRows s
    AddRoundKey s, 14
End Sub

'================================================
' AddRoundKey
'================================================
Private Sub AddRoundKey(ByRef s() As Byte, ByVal round As Long)
    Dim i    As Long
    Dim base As Long
    base = round * 16
    For i = 0 To 15
        s(i) = s(i) Xor gRk(base + i)
    Next i
End Sub

'================================================
' SubBytes
'================================================
Private Sub SubBytes(ByRef s() As Byte)
    Dim i As Long
    For i = 0 To 15
        s(i) = gSbox(s(i) And &HFF)
    Next i
End Sub

' State is column-major: s(r + 4c).

'================================================
' ShiftRows
'================================================
Private Sub ShiftRows(ByRef s() As Byte)
    Dim t(0 To 15) As Byte
    Dim r          As Long
    Dim c          As Long
    For r = 0 To 3
        For c = 0 To 3
            t(r + 4 * c) = s(r + 4 * ((c + r) Mod 4))
        Next c
    Next r
    For r = 0 To 15
        s(r) = t(r)
    Next r
End Sub

'================================================
' MixColumns
'================================================
Private Sub MixColumns(ByRef s() As Byte)
    Dim c  As Long
    Dim i  As Long
    Dim a0 As Long
    Dim a1 As Long
    Dim a2 As Long
    Dim a3 As Long
    Dim t  As Long
    Dim u  As Long
    For c = 0 To 3
        i = 4 * c
        a0 = s(i) And &HFF
        a1 = s(i + 1) And &HFF
        a2 = s(i + 2) And &HFF
        a3 = s(i + 3) And &HFF
        t = a0 Xor a1 Xor a2 Xor a3
        u = a0 Xor a1
        s(i) = a0 Xor t Xor Xtime(u)
        u = a1 Xor a2
        s(i + 1) = a1 Xor t Xor Xtime(u)
        u = a2 Xor a3
        s(i + 2) = a2 Xor t Xor Xtime(u)
        u = a3 Xor a0
        s(i + 3) = a3 Xor t Xor Xtime(u)
    Next c
End Sub

'================================================
' Xtime
'================================================
Private Function Xtime(ByVal b As Long) As Long
    b = b And &HFF
    If (b And &H80) <> 0 Then
        Xtime = ((b * 2) And &HFF) Xor &H1B
    Else
        Xtime = (b * 2) And &HFF
    End If
End Function

'================================================
' ExpandKey
'================================================
Private Sub ExpandKey(ByRef key() As Byte)
    Dim i         As Long
    Dim k         As Long
    Dim t(0 To 3) As Byte
    Dim rcon      As Long
    Dim base      As Long
    Dim prev      As Long
    For i = 0 To 31
        gRk(i) = key(LBound(key) + i)
    Next i
    rcon = 1
    For i = 8 To 59
        base = 4 * i
        prev = 4 * (i - 1)
        For k = 0 To 3
            t(k) = gRk(prev + k)
        Next k
        If (i Mod 8) = 0 Then
            RotWord t
            SubWord t
            t(0) = (t(0) And &HFF) Xor rcon
            rcon = Xtime(rcon)
        ElseIf (i Mod 8) = 4 Then
            SubWord t
        End If
        For k = 0 To 3
            gRk(base + k) = gRk(4 * (i - 8) + k) Xor t(k)
        Next k
    Next i
End Sub

'================================================
' RotWord
'================================================
Private Sub RotWord(ByRef t() As Byte)
    Dim b As Byte
    b = t(0)
    t(0) = t(1)
    t(1) = t(2)
    t(2) = t(3)
    t(3) = b
End Sub

'================================================
' SubWord
'================================================
Private Sub SubWord(ByRef t() As Byte)
    Dim i As Long
    For i = 0 To 3
        t(i) = gSbox(t(i) And &HFF)
    Next i
End Sub

' ------------------------------------------------------------------ tables

'================================================
' EnsureTables
'================================================
Private Sub EnsureTables()
    Dim i   As Long
    Dim j   As Long
    Dim inv As Long
    Dim b   As Long
    Dim v   As Long
    If gReady Then Exit Sub
    For i = 0 To 255
        If i = 0 Then
            inv = 0
        Else
            inv = GfPow(i, 254)
        End If
        b = inv
        v = b
        For j = 1 To 4
            b = Rotl8(b)
            v = v Xor b
        Next j
        gSbox(i) = (v Xor &H63) And &HFF
    Next i
    gReady = True
End Sub

'================================================
' Rotl8
'================================================
Private Function Rotl8(ByVal b As Long) As Long
    b = b And &HFF
    Rotl8 = ((b * 2) And &HFF) Or (b \ 128)
End Function

'================================================
' GfMul
'================================================
Private Function GfMul(ByVal a As Long, ByVal b As Long) As Long
    Dim p As Long
    Dim i As Long
    a = a And &HFF
    b = b And &HFF
    For i = 0 To 7
        If (b And 1) <> 0 Then p = p Xor a
        If (a And &H80) <> 0 Then
            a = ((a * 2) And &HFF) Xor &H1B
        Else
            a = (a * 2) And &HFF
        End If
        b = b \ 2
    Next i
    GfMul = p
End Function

'================================================
' GfPow
'================================================
Private Function GfPow(ByVal a As Long, ByVal e As Long) As Long
    Dim r As Long
    r = 1
    Do While e > 0
        If (e And 1) <> 0 Then r = GfMul(r, a)
        a = GfMul(a, a)
        e = e \ 2
    Loop
    GfPow = r
End Function

' ------------------------------------------------------------------ helpers

'================================================
' SplitNothing
'================================================
Public Function SplitNothing() As Byte()
    Dim b() As Byte
    SplitNothing = b
End Function

'================================================
' NewBytes
'================================================
Private Function NewBytes(ByVal n As Long) As Byte()
    Dim b() As Byte
    If n > 0 Then ReDim b(0 To n - 1)
    NewBytes = b
End Function

'================================================
' Pad16
'================================================
Private Function Pad16(ByRef b() As Byte) As Byte()
    Dim out() As Byte
    Dim n     As Long
    Dim i     As Long
    n = ArrayLen(b)
    If n = 0 Then
        Pad16 = SplitNothing()
        Exit Function
    End If
    ReDim out(0 To ((n + 15) \ 16) * 16 - 1)
    For i = 0 To n - 1
        out(i) = b(LBound(b) + i)
    Next i
    Pad16 = out
End Function

'================================================
' XorBytes
'================================================
Private Sub XorBytes(ByRef dst() As Byte, ByRef src() As Byte)
    Dim i As Long
    Dim n As Long
    n = ArrayLen(src)
    For i = 0 To n - 1
        dst(i) = dst(i) Xor src(LBound(src) + i)
    Next i
End Sub

'================================================
' CopyBytes
'================================================
Private Sub CopyBytes(ByRef src() As Byte, ByRef dst() As Byte)
    Dim i As Long
    For i = 0 To 15
        dst(i) = src(LBound(src) + i)
    Next i
End Sub

' Big-endian 64-bit bit length into lens(off..off+7), for small messages.

'================================================
' PutLen64
'================================================
Private Sub PutLen64(ByRef lens() As Byte, ByVal off As Long, ByVal bits As Long)
    Dim d As Double
    Dim i As Long
    d = bits
    For i = 7 To 0 Step -1
        lens(off + i) = CByte(Int(d) - Int(d / 256#) * 256#)
        d = Int(d / 256#)
    Next i
End Sub
