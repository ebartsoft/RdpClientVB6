Attribute VB_Name = "modBignum"
Option Explicit

' Fixed-size modular exponentiation for raw RSA (RDP standard security).
'
' CNG's RSA path cannot be trusted in this 32-bit process (the same call in a
' 64-bit process returns a different result, just like the GCM path), so the
' client random is exponentiated here: Montgomery multiplication (CIOS) with
' 16-bit limbs and Double accumulators, which stay exact below 2^53.
'
' Numbers are LIMBS+1 limbs of 16 bits (the top limb is normally zero and only
' exists so doubling and the final conditional subtraction cannot overflow).
Private Const LIMBS As Long = 128          ' 128 * 16 = 2048 bits (+1 carry limb)
Private Const LIMB_BASE As Double = 65536#
Private Const LIMB_MASK As Long = &HFFFF&
' Returns the little-endian bytes of (baseLE ^ exp) mod modulusBE.

'================================================
' RawRsaLe
'================================================
Public Function RawRsaLe(ByRef modulusBE() As Byte, ByVal expValue As Long, ByRef baseLE() As Byte) As Byte()
    Dim n()   As Long
    Dim n0inv As Long
    Dim r2()  As Long
    Dim x()   As Long
    Dim xr()  As Long
    Dim acc() As Long
    RawRsaLe = SplitNothing4()
    n = LimbsFromBE(modulusBE)
    If (n(0) And 1) = 0 Then Exit Function        ' Montgomery needs an odd modulus
    n0inv = MontN0Inv(n(0))
    r2 = MontR2(n)
    x = LimbsFromLE(baseLE)
    xr = MontMul(x, r2, n, n0inv)                 ' x * R mod n
    acc = ExpModMont(xr, expValue, n, n0inv)
    RawRsaLe = LimbsToLE(MontMul(acc, OneLimbs(), n, n0inv))
End Function

' Square-and-multiply over the Montgomery representation.

'================================================
' ExpModMont
'================================================
Private Function ExpModMont(ByRef baseM() As Long, ByVal e As Long, ByRef n() As Long, ByVal n0inv As Long) As Long()
    Dim r()  As Long
    Dim bit  As Long
    Dim seen As Boolean
    r = MontMul(baseM, OneLimbs(), n, n0inv)      ' 1 in Montgomery form
    For bit = 30 To 0 Step -1
        If seen Then r = MontMul(r, r, n, n0inv)
        If ((e \ CLng(2 ^ bit)) And 1) <> 0 Then
            If seen Then
                r = MontMul(r, baseM, n, n0inv)
            Else
                r = baseM
                seen = True
            End If
        End If
    Next bit
    ExpModMont = r
End Function

' ------------------------------------------------------------------ Montgomery

' t = a * b * R^-1 mod n (CIOS).

'================================================
' MontMul
'================================================
Private Function MontMul(ByRef a() As Long, ByRef b() As Long, ByRef n() As Long, ByVal n0inv As Long) As Long()
    Dim t(0 To LIMBS + 1) As Long
    Dim i                 As Long
    Dim j                 As Long
    Dim sum               As Double
    Dim carry             As Double
    Dim m                 As Long
    Dim r()               As Long
    For i = 0 To LIMBS - 1
        carry = 0
        For j = 0 To LIMBS - 1
            sum = CDbl(t(j)) + CDbl(a(j)) * CDbl(b(i)) + carry
            t(j) = Mod16(sum)
            carry = Int(sum / LIMB_BASE)
        Next j
        sum = CDbl(t(LIMBS)) + carry
        t(LIMBS) = Mod16(sum)
        t(LIMBS + 1) = t(LIMBS + 1) + Int(sum / LIMB_BASE)
        m = Mod16(CDbl(t(0)) * CDbl(n0inv))
        carry = 0
        For j = 0 To LIMBS - 1
            sum = CDbl(t(j)) + CDbl(m) * CDbl(n(j)) + carry
            If j > 0 Then t(j - 1) = Mod16(sum)
            carry = Int(sum / LIMB_BASE)
        Next j
        sum = CDbl(t(LIMBS)) + carry
        t(LIMBS - 1) = Mod16(sum)
        t(LIMBS) = t(LIMBS + 1) + Int(sum / LIMB_BASE)
        t(LIMBS + 1) = 0
    Next i
    r = CopyLimbs(t)
    If CmpLimbs(r, n) >= 0 Then r = SubLimbs(r, n)
    MontMul = r
End Function

'================================================
' MontN0Inv
'================================================
Private Function MontN0Inv(ByVal n0 As Long) As Long
    Dim inv As Double
    Dim i   As Long
    inv = n0
    For i = 1 To 5
        inv = Mod16(inv * (2# - Mod16(CDbl(n0) * inv)))
    Next i
    MontN0Inv = Mod16(-inv)
End Function

' R^2 mod n by doubling 1 for 2*LIMBS*16 bits.

'================================================
' MontR2
'================================================
Private Function MontR2(ByRef n() As Long) As Long()
    Dim r() As Long
    Dim i   As Long
    r = OneLimbs()
    For i = 1 To 2 * LIMBS * 16
        r = DoubleMod(r, n)
    Next i
    MontR2 = r
End Function

' 2*a mod n with a carry limb.

'================================================
' DoubleMod
'================================================
Private Function DoubleMod(ByRef a() As Long, ByRef n() As Long) As Long()
    Dim r()   As Long
    Dim j     As Long
    Dim v     As Long
    Dim carry As Long
    ReDim r(0 To LIMBS)
    For j = 0 To LIMBS - 1
        v = a(j) * 2 + carry
        r(j) = v And LIMB_MASK
        carry = v \ &H10000
    Next j
    r(LIMBS) = carry
    Do While CmpLimbs(r, n) >= 0
        r = SubLimbs(r, n)
    Loop
    DoubleMod = r
End Function

' ------------------------------------------------------------------ limbs

'================================================
' OneLimbs
'================================================
Private Function OneLimbs() As Long()
    Dim r(0 To LIMBS) As Long
    r(0) = 1
    OneLimbs = r
End Function

'================================================
' CopyLimbs
'================================================
Private Function CopyLimbs(ByRef src() As Long) As Long()
    Dim r(0 To LIMBS) As Long
    Dim i             As Long
    For i = 0 To LIMBS
        r(i) = src(i)
    Next i
    CopyLimbs = r
End Function

'================================================
' LimbsFromBE
'================================================
Private Function LimbsFromBE(ByRef b() As Byte) As Long()
    Dim r(0 To LIMBS) As Long
    Dim n             As Long
    Dim i             As Long
    Dim value         As Long
    n = ArrayLen(b)
    For i = 0 To n - 1
        value = b(LBound(b) + n - 1 - i) And &HFF     ' byte i counted from the little end
        r(i \ 2) = r(i \ 2) Or (value * (256 ^ (i Mod 2)))
    Next i
    LimbsFromBE = r
End Function

'================================================
' LimbsFromLE
'================================================
Private Function LimbsFromLE(ByRef b() As Byte) As Long()
    Dim r(0 To LIMBS) As Long
    Dim n             As Long
    Dim i             As Long
    Dim value         As Long
    n = ArrayLen(b)
    For i = 0 To n - 1
        value = b(LBound(b) + i) And &HFF
        r(i \ 2) = r(i \ 2) Or (value * (256 ^ (i Mod 2)))
    Next i
    LimbsFromLE = r
End Function

'================================================
' LimbsToLE
'================================================
Private Function LimbsToLE(ByRef a() As Long) As Byte()
    Dim out() As Byte
    Dim i     As Long
    Dim v     As Long
    ReDim out(0 To LIMBS * 2 - 1)
    For i = 0 To LIMBS - 1
        v = a(i) And LIMB_MASK
        out(i * 2) = v And &HFF
        out(i * 2 + 1) = (v \ 256) And &HFF
    Next i
    LimbsToLE = out
End Function

'================================================
' CmpLimbs
'================================================
Private Function CmpLimbs(ByRef a() As Long, ByRef b() As Long) As Long
    Dim i As Long
    For i = LIMBS To 0 Step -1
        If a(i) <> b(i) Then
            If a(i) > b(i) Then CmpLimbs = 1 Else CmpLimbs = -1
            Exit Function
        End If
    Next i
    CmpLimbs = 0
End Function

'================================================
' SubLimbs
'================================================
Private Function SubLimbs(ByRef a() As Long, ByRef b() As Long) As Long()
    Dim r(0 To LIMBS) As Long
    Dim i             As Long
    Dim v             As Long
    Dim borrow        As Long
    borrow = 0
    For i = 0 To LIMBS
        v = a(i) - b(i) - borrow
        If v < 0 Then
            v = v + LIMB_BASE
            borrow = 1
        Else
            borrow = 0
        End If
        r(i) = v And LIMB_MASK
    Next i
    SubLimbs = r
End Function

'================================================
' Mod16
'================================================
Private Function Mod16(ByVal s As Double) As Long
    Mod16 = CLng(s - Int(s / LIMB_BASE) * LIMB_BASE) And LIMB_MASK
End Function

'================================================
' SplitNothing4
'================================================
Private Function SplitNothing4() As Byte()
    Dim b() As Byte
    SplitNothing4 = b
End Function

#If DEBUG_BUILD Then
'================================================
' RawRsaSelfTest
'================================================
Public Function RawRsaSelfTest() As Boolean
    Dim m()   As Byte
    Dim b()   As Byte
    Dim out() As Byte
    ' 3^65537 mod 199 = 0x85, little-endian
    m = HexDecode("C7")
    b = HexDecode("03")
    out = RawRsaLe(m, 65537, b)
    RawRsaSelfTest = (ArrayLen(out) = 256 And HexEncode(DerBytes(out, 0, 2)) = "8500")
End Function
#End If
