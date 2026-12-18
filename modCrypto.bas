Attribute VB_Name = "modCrypto"
Option Explicit

' SHA-256 and random bytes via CryptoAPI (advapi32). No external libraries.

'================================================
' Sha256
'================================================
Public Function Sha256(ByRef data() As Byte) As Byte()
    Dim hProv  As Long
    Dim hHash  As Long
    Dim out()  As Byte
    Dim n      As Long
    Dim outLen As Long
    If Not AcquireProvider(hProv) Then Exit Function
    If CryptCreateHash(hProv, CALG_SHA_256, 0&, 0&, hHash) = 0 Then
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
    outLen = 32
    ReDim out(0 To 31)
    If CryptGetHashParam(hHash, HP_HASHVAL, VarPtr(out(0)), outLen, 0&) <> 0 Then
        Sha256 = out
    End If
    CryptDestroyHash hHash
    CryptReleaseContext hProv, 0&
End Function

'================================================
' RandomBytes
'================================================
Public Function RandomBytes(ByVal count As Long) As Byte()
    Dim hProv As Long
    Dim b()   As Byte
    If count <= 0 Then Exit Function
    ReDim b(0 To count - 1)
    If Not AcquireProvider(hProv) Then Exit Function
    If CryptGenRandom(hProv, count, VarPtr(b(0))) <> 0 Then
        RandomBytes = b
    End If
    CryptReleaseContext hProv, 0&
End Function

'================================================
' AcquireProvider
'================================================
Private Function AcquireProvider(ByRef hProv As Long) As Boolean
    hProv = 0
    If WinCryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT Or CRYPT_SILENT) <> 0 Then
        AcquireProvider = True
    End If
End Function
