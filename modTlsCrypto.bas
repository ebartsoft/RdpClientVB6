Attribute VB_Name = "modTlsCrypto"
Option Explicit

' TLS 1.2 crypto primitives, Windows APIs only:
'   SHA-384 and HMAC-SHA-384 (advapi32/CryptoAPI)
'   the TLS 1.2 PRF (P_SHA384)
'   AES-256-GCM (modAesGcm, pure VB6: the 32-bit CNG GCM path is unusable
'   on this machine and Schannel's record layer cannot be relied on either)
'   RSA PKCS#1 v1.5 public-key encryption (advapi32/CryptoAPI)
'
' Validated by known-answer tests in modTest.
Private Const MAGIC_RSA1 As Long = &H31415352
' ---------------------------------------------------------------- hashing

'================================================
' Sha384
'================================================
Public Function Sha384(ByRef data() As Byte) As Byte()
    Dim hProv  As Long
    Dim hHash  As Long
    Dim out()  As Byte
    Dim n      As Long
    Dim outLen As Long
    If Not AcquireProvider(hProv) Then Exit Function
    If CryptCreateHash(hProv, CALG_SHA_384, 0&, 0&, hHash) = 0 Then
        CryptReleaseContext hProv, 0&
        Exit Function
    End If
    n = ArrayLen(data)
    If n > 0 Then
        If CryptHashData(hHash, VarPtr(data(LBound(data))), n, 0&) = 0 Then
            CryptDestroyHash hHash
            CryptReleaseContext hProv, 0&
            Exit Function
        End If
    End If
    outLen = 48
    ReDim out(0 To 47)
    If CryptGetHashParam(hHash, HP_HASHVAL, VarPtr(out(0)), outLen, 0&) <> 0 Then
        Sha384 = out
    End If
    CryptDestroyHash hHash
    CryptReleaseContext hProv, 0&
End Function

' HMAC built on Sha384 directly: three hash calls, no CryptoAPI HMAC key
' handling to get wrong.

'================================================
' HmacSha384
'================================================
Public Function HmacSha384(ByRef key() As Byte, ByRef data() As Byte) As Byte()
    Dim k()     As Byte
    Dim ipad()  As Byte
    Dim opad()  As Byte
    Dim inner() As Byte
    Dim i       As Long
    Dim n       As Long
    k = key()
    n = ArrayLen(k)
    If n > 128 Then
        k = Sha384(k)
        n = ArrayLen(k)
    End If
    ReDim ipad(0 To 127)
    ReDim opad(0 To 127)
    For i = 0 To 127
        If i < n Then
            ipad(i) = (k(LBound(k) + i) And &HFF) Xor &H36
            opad(i) = (k(LBound(k) + i) And &HFF) Xor &H5C
        Else
            ipad(i) = &H36
            opad(i) = &H5C
        End If
    Next i
    inner = Sha384(Concat(ipad, data))
    HmacSha384 = Sha384(Concat(opad, inner))
End Function

' TLS 1.2 PRF with SHA-384 (RFC 5246 section 5).

'================================================
' TlsPrf12
'================================================
Public Function TlsPrf12(ByRef secret() As Byte, ByVal label As String, ByRef seed() As Byte, ByVal outLen As Long) As Byte()
    Dim seedPrime() As Byte
    Dim a()         As Byte
    Dim block()     As Byte
    Dim out()       As Byte
    Dim have        As Long
    If outLen <= 0 Then Exit Function
    seedPrime = Concat(AsciiBytes(label), seed)
    a = HmacSha384(secret, seedPrime)
    ReDim out(0 To outLen - 1)
    Do While have < outLen
        block = HmacSha384(secret, Concat(a, seedPrime))
        CopyBlock out, have, block, outLen - have
        have = have + ArrayLen(block)
        a = HmacSha384(secret, a)
    Loop
    TlsPrf12 = out
End Function

' ---------------------------------------------------------------- AES-GCM

' Returns ciphertext; tag(0)..tag(15) receives the authentication tag.

'================================================
' AesGcmEncrypt
'================================================
Public Function AesGcmEncrypt(ByRef key() As Byte, ByRef nonce() As Byte, ByRef aad() As Byte, ByRef plain() As Byte, ByRef tag() As Byte) As Byte()
    Dim out() As Byte
    If ArrayLen(tag()) < 16 Then ReDim tag(0 To 15)
    If AesGcmSeal(key, nonce, aad, plain, tag, out) Then
        AesGcmEncrypt = out
    End If
End Function

' Returns True when the tag verifies; plain() receives the plaintext.

'================================================
' AesGcmDecrypt
'================================================
Public Function AesGcmDecrypt(ByRef key() As Byte, ByRef nonce() As Byte, ByRef aad() As Byte, ByRef cipher() As Byte, ByRef tag() As Byte, ByRef plain() As Byte) As Boolean
    AesGcmDecrypt = AesGcmUnseal(key, nonce, aad, cipher, tag, plain)
End Function

' Diagnostics used by the self-test.

#If DEBUG_BUILD Then
'================================================
' GcmTrace
'================================================
Public Function GcmTrace(ByRef key() As Byte, ByRef nonce() As Byte, ByRef aad() As Byte, ByRef plain() As Byte) As String
    Dim tag() As Byte
    Dim ct()  As Byte
    ct = AesGcmEncrypt(key, nonce, aad, plain, tag)
    GcmTrace = "keylen=" & ArrayLen(key) & " noncelen=" & ArrayLen(nonce) & _
               " aadlen=" & ArrayLen(aad) & " ctlen=" & ArrayLen(ct) & _
               " tag=" & HexEncode(tag)
End Function
#End If

' ---------------------------------------------------------------- RSA

' RSAES-PKCS1-v1_5 encryption with a raw big-endian modulus/exponent pair.
' CryptoAPI blobs are little-endian, so the premaster and the result are
' byte-reversed around CryptEncrypt.

'================================================
' RsaPkcs1Encrypt
'================================================
Public Function RsaPkcs1Encrypt(ByRef modulus() As Byte, ByRef exponent() As Byte, ByRef data() As Byte) As Byte()
    Dim hProv  As Long
    Dim hKey   As Long
    Dim blob() As Byte
    Dim modLen As Long
    Dim expLen As Long
    Dim bitLen As Long
    Dim off    As Long
    Dim i      As Long
    Dim buf()  As Byte
    Dim bufLen As Long
    Dim st     As Long
    Dim out()  As Byte
    ' strip DER sign padding from the modulus
    off = 0
    modLen = ArrayLen(modulus)
    Do While off < modLen - 1 And modulus(LBound(modulus) + off) = 0
        off = off + 1
    Loop
    modLen = modLen - off
    expLen = ArrayLen(exponent)
    If modLen < 64 Or expLen < 1 Or expLen > 8 Then Exit Function
    bitLen = ModulusBits(modulus, off, modLen)
    ReDim blob(0 To 19 + modLen)
    PutU8 blob, 0, PUBLICKEYBLOB
    PutU8 blob, 1, 2
    PutU16LE blob, 2, 0
    PutU32LE blob, 4, CALG_RSA_KEYX
    PutU32LE blob, 8, MAGIC_RSA1
    PutU32LE blob, 12, bitLen
    PutU32LE blob, 16, 0
    ' public exponent as a DWORD, little-endian
    For i = 0 To expLen - 1
        blob(16 + i) = exponent(LBound(exponent) + expLen - 1 - i)
    Next i
    ' modulus, little-endian
    For i = 0 To modLen - 1
        blob(20 + i) = modulus(LBound(modulus) + off + modLen - 1 - i)
    Next i
    If Not AcquireProvider(hProv) Then Exit Function
    If CryptImportKey(hProv, VarPtr(blob(0)), ArrayLen(blob), 0&, 0&, hKey) = 0 Then
        CryptReleaseContext hProv, 0&
        Exit Function
    End If
    ' CryptoAPI encrypts the byte string as given (big-endian, as TLS needs),
    ' so no reversal is applied on either side.
    bufLen = modLen
    ReDim buf(0 To bufLen - 1)
    For i = 0 To ArrayLen(data) - 1
        buf(i) = data(LBound(data) + i)
    Next i
    st = CryptEncrypt(hKey, 0&, 1&, 0&, VarPtr(buf(0)), ArrayLen(data), bufLen)
    CryptDestroyKey hKey
    CryptReleaseContext hProv, 0&
    If st = 0 Then Exit Function
    ' the CSP hands the ciphertext back little-endian
    ReDim out(0 To modLen - 1)
    For i = 0 To modLen - 1
        out(i) = buf(modLen - 1 - i)
    Next i
    RsaPkcs1Encrypt = out
End Function

'================================================
' ModulusBits
'================================================
Private Function ModulusBits(ByRef modulus() As Byte, ByVal off As Long, ByVal modLen As Long) As Long
    Dim i   As Long
    Dim v   As Long
    Dim top As Long
    ModulusBits = modLen * 8
    For i = 0 To modLen - 1
        v = modulus(LBound(modulus) + off + i) And &HFF
        If v <> 0 Then
            top = 0
            Do While v > 1
                v = v \ 2
                top = top + 1
            Loop
            ModulusBits = (modLen - i - 1) * 8 + top + 1
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------- helpers

'================================================
' CopyBlock
'================================================
Private Sub CopyBlock(ByRef dst() As Byte, ByVal at As Long, ByRef src() As Byte, ByVal room As Long)
    Dim i As Long
    Dim n As Long
    n = ArrayLen(src)
    If n > room Then n = room
    For i = 0 To n - 1
        dst(at + i) = src(LBound(src) + i)
    Next i
End Sub

'================================================
' AcquireProvider
'================================================
Private Function AcquireProvider(ByRef hProv As Long) As Boolean
    hProv = 0
    If WinCryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT Or CRYPT_SILENT) <> 0 Then
        AcquireProvider = True
    End If
End Function
