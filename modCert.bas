Attribute VB_Name = "modCert"
Option Explicit

' Certificate helpers: SubjectPublicKeyInfo DER for CredSSP and server
' certificate verification (CryptoAPI chain/hostname validation plus explicit
' per-host SHA-256 pinning for self-signed or test servers).
' Certificate errors returned in CERT_CHAIN_POLICY_STATUS.dwError.
Private Const CERT_E_EXPIRED As Long = -2146762495
Private Const CERT_E_UNTRUSTEDROOT As Long = -2146762487
Private Const CERT_E_CHAINING As Long = -2146762486
Private Const CERT_E_REVOKED As Long = -2146762484
Private Const CERT_E_CN_NO_MATCH As Long = -2146762481
Private Const CERT_E_WRONG_USAGE As Long = -2146762480
Private Const TRUST_E_EXPLICIT_DISTRUST As Long = -2146762479
Private Const CERT_E_UNTRUSTEDCA As Long = -2146762478
Private Const CERT_E_INVALID_NAME As Long = -2146762476

'================================================
' CertFingerprintSha256
'================================================
Public Function CertFingerprintSha256(ByRef der() As Byte) As String
    CertFingerprintSha256 = HexEncode(Sha256(der))
End Function

'================================================
' CertPinKey
'================================================
Public Function CertPinKey(ByVal host As String, ByVal port As Long) As String
    CertPinKey = LCase$(Trim$(host)) & "_" & CStr(port)
End Function

' Clears every pinned certificate (the Advanced dialog's Forget button).

'================================================
' CertClearPins
'================================================
Public Sub CertClearPins()
    IniDeleteSection "CertPin"
End Sub

' Validates the peer certificate for host:port.  Returns True when:
'   - verification is disabled in Advanced (gVerifyCert = False),
'   - the certificate matches the stored SHA-256 pin for this host:port, or
'   - Windows trusts the chain and the SSL policy accepts the hostname,
'   - or the user explicitly trusts the shown fingerprint (GUI only), which
'     is then stored as a pin.
' reason is filled when validation fails; logText receives the details.

'================================================
' CertValidateServer
'================================================
Public Function CertValidateServer(ByVal host As String, ByVal port As Long, ByRef logText As String, ByRef reason As String) As Boolean
    Dim der()  As Byte
    Dim fp     As String
    Dim pin    As String
    Dim why    As String
    Dim prompt As String
    Dim fpLine As String
    reason = ""
    If Not gVerifyCert Then
        logText = logText & "certificate: verification disabled by option" & vbCrLf
        CertValidateServer = True
        Exit Function
    End If
    der = TlsServerCertDer()
    If ArrayLen(der) = 0 Then
        reason = "no server certificate"
        logText = logText & "certificate: no server certificate" & vbCrLf
        Exit Function
    End If
    fp = CertFingerprintSha256(der)
    logText = logText & "certificate sha256=" & fp & vbCrLf
    pin = Trim$(IniRead("CertPin", CertPinKey(host, port), ""))
    If Len(pin) > 0 Then
        If StrComp(pin, fp, vbTextCompare) = 0 Then
            logText = logText & "certificate: matches pinned SHA-256" & vbCrLf
            CertValidateServer = True
            Exit Function
        End If
        reason = "pinned certificate mismatch; use Forget pinned certificates in Advanced to trust a new one"
        logText = logText & "certificate: pinned SHA-256 mismatch (expected " & pin & ")" & vbCrLf
        Exit Function
    End If
    If CertChainValid(der, host, why, logText) Then
        logText = logText & "certificate: chain and hostname verified" & vbCrLf
        CertValidateServer = True
        Exit Function
    End If
    reason = why
    logText = logText & "certificate: validation failed: " & why & vbCrLf
    If Not gAllowCertPrompt Then Exit Function
    fpLine = Left$(fp, 32) & vbCrLf & Mid$(fp, 33)
    prompt = "The server certificate for " & host & ":" & CStr(port) & _
             " could not be verified." & vbCrLf & vbCrLf & _
             "Reason: " & why & vbCrLf & vbCrLf & _
             "SHA-256 fingerprint:" & vbCrLf & fpLine & vbCrLf & vbCrLf & _
             "Trust this certificate and remember it for this server?"
    If MsgBox(prompt, vbYesNo Or vbExclamation, "Server certificate") = vbYes Then
        If IniWrite("CertPin", CertPinKey(host, port), fp) Then
            logText = logText & "certificate: trusted by user and pinned" & vbCrLf
        Else
            logText = logText & "certificate: trusted by user; pin could not be saved" & vbCrLf
        End If
        reason = ""
        CertValidateServer = True
    Else
        reason = "not trusted by user (" & why & ")"
        logText = logText & "certificate: rejected by user" & vbCrLf
    End If
End Function

'================================================
' CertChainValid
'================================================
Private Function CertChainValid(ByRef der() As Byte, ByVal host As String, ByRef reason As String, ByRef logText As String) As Boolean
    Dim certCtx      As Long
    Dim chainCtx     As Long
    Dim chainPara    As CERT_CHAIN_PARA
    Dim sslExtra     As SSL_EXTRA_CERT_CHAIN_POLICY_PTR
    Dim policyPara   As CERT_CHAIN_POLICY_PARA
    Dim policyStatus As CERT_CHAIN_POLICY_STATUS
    Dim ok           As Long
    Dim rc           As Long
    CertChainValid = False
    If ArrayLen(der) = 0 Then
        reason = "no server certificate"
        Exit Function
    End If
    certCtx = CertCreateCertificateContext(X509_ASN_ENCODING Or PKCS_7_ASN_ENCODING, VarPtr(der(0)), ArrayLen(der))
    If certCtx = 0 Then
        reason = "cannot decode server certificate"
        Exit Function
    End If
    chainPara.cbSize = Len(chainPara)
    ok = CertGetCertificateChain(0&, certCtx, 0&, 0&, VarPtr(chainPara), 0&, 0&, chainCtx)
    If ok = 0 Or chainCtx = 0 Then
        reason = "cannot build certificate chain (0x" & Hex$(GetLastError()) & ")"
        CertFreeCertificateContext certCtx
        Exit Function
    End If
    sslExtra.cbSize = Len(sslExtra)
    sslExtra.dwAuthType = AUTHTYPE_SERVER
    sslExtra.fdwChecks = 0
    sslExtra.pwszServerName = StrPtr(host)
    policyPara.cbSize = Len(policyPara)
    policyPara.dwFlags = 0
    policyPara.pvExtraPolicyPara = VarPtr(sslExtra)
    policyStatus.cbSize = Len(policyStatus)
    rc = CertVerifyCertificateChainPolicy(CERT_CHAIN_POLICY_SSL, chainCtx, VarPtr(policyPara), VarPtr(policyStatus))
    If rc = 0 Then
        reason = "certificate policy call failed (0x" & Hex$(GetLastError()) & ")"
    ElseIf policyStatus.dwError <> 0 Then
        reason = CertErrorText(policyStatus.dwError)
        logText = logText & "certificate chain status 0x" & Hex$(policyStatus.dwError) & _
                  " (" & reason & ")" & vbCrLf
    Else
        CertChainValid = True
    End If
    CertFreeCertificateChain chainCtx
    CertFreeCertificateContext certCtx
End Function

'================================================
' CertErrorText
'================================================
Private Function CertErrorText(ByVal code As Long) As String
    Select Case code
        Case CERT_E_EXPIRED
            CertErrorText = "certificate has expired or is not yet valid"
        Case CERT_E_UNTRUSTEDROOT
            CertErrorText = "certificate issuer is not trusted (self-signed or unknown root)"
        Case CERT_E_CHAINING
            CertErrorText = "certificate chain could not be built"
        Case CERT_E_REVOKED
            CertErrorText = "certificate has been revoked"
        Case CERT_E_CN_NO_MATCH
            CertErrorText = "certificate name does not match the server hostname"
        Case CERT_E_WRONG_USAGE
            CertErrorText = "certificate is not valid for server authentication"
        Case TRUST_E_EXPLICIT_DISTRUST
            CertErrorText = "certificate is explicitly distrusted"
        Case CERT_E_UNTRUSTEDCA
            CertErrorText = "certificate authority is not trusted"
        Case CERT_E_INVALID_NAME
            CertErrorText = "certificate name is invalid"
        Case Else
            CertErrorText = "certificate validation error 0x" & Hex$(code)
    End Select
End Function

' Extracts the SubjectPublicKeyInfo DER from a certificate context
' (PCCERT_CONTEXT from SChannel). CredSSP hashes exactly these bytes.

' Same DER walk starting from the DER bytes we received in the
' TLS Certificate message, so no Schannel certificate context is needed.

'================================================
' SpkiFromCertDer
'================================================
Public Function SpkiFromCertDer(ByRef der() As Byte) As Byte()
    Dim tag   As Long
    Dim cs    As Long
    Dim cl    As Long
    Dim tbsCs As Long
    Dim tbsCl As Long
    Dim pos   As Long
    Dim i     As Long
    Dim total As Long
    If ArrayLen(der) = 0 Then Exit Function
    If Not DerRead(der, 0, tag, cs, cl) Then Exit Function
    If tag <> &H30 Then Exit Function
    If Not DerRead(der, cs, tag, tbsCs, tbsCl) Then Exit Function
    If tag <> &H30 Then Exit Function
    pos = tbsCs
    If DerRead(der, pos, tag, cs, cl) Then
        If tag = &HA0 Then pos = cs + cl
    End If
    For i = 1 To 5
        If Not DerRead(der, pos, tag, cs, cl) Then Exit Function
        pos = cs + cl
    Next i
    If Not DerRead(der, pos, tag, cs, cl) Then Exit Function
    If tag <> &H30 Then Exit Function
    total = cs + cl - pos
    SpkiFromCertDer = DerBytes(der, pos, total)
End Function

' CredSSP versions 5 and later bind the tunnel to the SubjectPublicKey BIT
' STRING contents (the DER RSAPublicKey), not to the whole SubjectPublicKeyInfo.

'================================================
' SubjectPublicKeyFromCertDer
'================================================
Public Function SubjectPublicKeyFromCertDer(ByRef der() As Byte) As Byte()
    Dim spki() As Byte
    Dim tag    As Long
    Dim cs     As Long
    Dim cl     As Long
    spki = SpkiFromCertDer(der)
    If ArrayLen(spki) = 0 Then Exit Function
    If Not DerRead(spki, 0, tag, cs, cl) Then Exit Function
    If tag <> &H30 Then Exit Function
    ' skip the AlgorithmIdentifier
    If Not DerRead(spki, cs, tag, cs, cl) Then Exit Function
    If tag <> &H30 Then Exit Function
    ' BIT STRING: first content byte counts unused bits
    If Not DerRead(spki, cs + cl, tag, cs, cl) Then Exit Function
    If tag <> &H03 Then Exit Function
    If cl < 2 Then Exit Function
    SubjectPublicKeyFromCertDer = DerBytes(spki, cs + 1, cl - 1)
End Function

' Pulls modulus and exponent out of an RSAPublicKey inside a certificate.

'================================================
' RsaKeyFromCertDer
'================================================
Public Function RsaKeyFromCertDer(ByRef der() As Byte, ByRef modulus() As Byte, ByRef exponent() As Byte) As Boolean
    Dim spki() As Byte
    Dim tag    As Long
    Dim cs     As Long
    Dim cl     As Long
    Dim algCs  As Long
    Dim algCl  As Long
    Dim bitCs  As Long
    Dim bitCl  As Long
    Dim seqCs  As Long
    Dim seqCl  As Long
    Dim nCs    As Long
    Dim nCl    As Long
    Dim eCs    As Long
    Dim eCl    As Long
    RsaKeyFromCertDer = False
    spki = SpkiFromCertDer(der)
    If ArrayLen(spki) = 0 Then Exit Function
    ' SubjectPublicKeyInfo ::= SEQUENCE { AlgorithmIdentifier, BIT STRING }
    If Not DerRead(spki, 0, tag, cs, cl) Then Exit Function
    If tag <> &H30 Then Exit Function
    If Not DerRead(spki, cs, tag, algCs, algCl) Then Exit Function
    If Not DerRead(spki, algCs + algCl, tag, bitCs, bitCl) Then Exit Function
    If tag <> &H3 Then Exit Function
    If bitCl < 3 Then Exit Function
    ' BIT STRING content starts with the unused-bit count
    If Not DerRead(spki, bitCs + 1, tag, seqCs, seqCl) Then Exit Function
    If tag <> &H30 Then Exit Function
    ' RSAPublicKey ::= SEQUENCE { INTEGER modulus, INTEGER exponent }
    If Not DerRead(spki, seqCs, tag, nCs, nCl) Then Exit Function
    If tag <> &H2 Then Exit Function
    If Not DerRead(spki, nCs + nCl, tag, eCs, eCl) Then Exit Function
    If tag <> &H2 Then Exit Function
    modulus = DerBytes(spki, nCs, nCl)
    exponent = DerBytes(spki, eCs, eCl)
    RsaKeyFromCertDer = True
End Function

' Returns the raw DER of a PCCERT_CONTEXT (SChannel).

'================================================
' CertDerFromContext
'================================================
Public Function CertDerFromContext(ByVal certCtx As Long) As Byte()
    Dim pb    As Long
    Dim cb    As Long
    Dim der() As Byte
    If certCtx = 0 Then Exit Function
    CopyMemory VarPtr(pb), certCtx + 4, 4
    CopyMemory VarPtr(cb), certCtx + 8, 4
    If pb = 0 Or cb <= 0 Or cb > 65535 Then Exit Function
    ReDim der(0 To cb - 1)
    CopyMemory VarPtr(der(0)), pb, cb
    CertDerFromContext = der
End Function
