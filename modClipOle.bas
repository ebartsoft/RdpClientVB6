Attribute VB_Name = "modClipOle"
Option Explicit

' Low-level OLE virtual-file clipboard data object for lazy remote -> local
' file copies.  The object is built in global memory with hand-written COM
' vtables (AddressOf callbacks), so the client needs no ActiveX controls, OCX
' or VB6 class modules.
'
' Formats exposed to the local shell:
'   FileGroupDescriptorW  - metadata blob (never downloads file contents)
'   FileContents          - per-file read-only IStream streaming ranges on demand
'   Preferred DropEffect  - DROPEFFECT_COPY
Private Const TYMED_HGLOBAL As Long = 1
Private Const TYMED_ISTREAM As Long = 4
Private Const DVASPECT_CONTENT As Long = 1
Private Const DATADIR_GET As Long = 1
Private Const STGTY_STREAM As Long = 2
Private Const S_OK As Long = 0
Private Const S_FALSE As Long = 1
Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_FAIL As Long = &H80004005
Private Const E_INVALIDARG As Long = &H80070057
Private Const E_OUTOFMEMORY As Long = &H8007000E
Private Const DV_E_FORMATETC As Long = &H80040064
Private Const DV_E_LINDEX As Long = &H80040068
Private Const DV_E_TYMED As Long = &H80040069
Private Const DV_E_DVASPECT As Long = &H8004006B
Private Const OLE_E_ADVISENOTSUPPORTED As Long = &H80040003
Private Const DATA_S_SAMEFORMATETC As Long = &H40130
Private Const IID_L0_UNKNOWN As Long = 0
Private Const IID_L0_DATAOBJ As Long = &H10E
Private Const IID_L0_ENUMFE As Long = &H103
Private Const IID_L0_STREAM As Long = &HC
Private Const IID_L2_COM As Long = &H000000C0
Private Const IID_L3_COM As Long = &H46000000

Private mOleReady        As Boolean
Private mOleInited       As Boolean
Private mFmtFgdw         As Long
Private mFmtFileContents As Long
Private mFmtDropEffect   As Long
Private mDataVtbl        As Long
Private mEnumVtbl        As Long
Private mStreamVtbl      As Long
Private mDataObj         As Long
Private mOleSeq          As Long
Private mOleActive       As Boolean
Private mOfferFgd()      As Byte
Private mOfferIsDir()    As Boolean
Private mOfferCount      As Long
Private mStreamCount     As Long

'================================================
' ClipOleInit
'================================================
Public Function ClipOleInit() As Boolean
    Dim hr As Long
    Dim p  As Long
    If mOleReady Then ClipOleInit = True: Exit Function
    hr = OleInitialize(0)
    If hr = 0 Then mOleInited = True
    mFmtFgdw = RegisterClipboardFormatW(StrPtr("FileGroupDescriptorW"))
    mFmtFileContents = RegisterClipboardFormatW(StrPtr("FileContents"))
    mFmtDropEffect = RegisterClipboardFormatW(StrPtr("Preferred DropEffect"))
    If mFmtFgdw = 0 Or mFmtFileContents = 0 Or mFmtDropEffect = 0 Then GoTo Failed
    mDataVtbl = GlobalAlloc(GMEM_ZEROINIT, 12 * 4)
    mEnumVtbl = GlobalAlloc(GMEM_ZEROINIT, 7 * 4)
    mStreamVtbl = GlobalAlloc(GMEM_ZEROINIT, 14 * 4)
    mDataObj = GlobalAlloc(GMEM_ZEROINIT, 8)
    If mDataVtbl = 0 Or mEnumVtbl = 0 Or mStreamVtbl = 0 Or mDataObj = 0 Then GoTo Failed
    ' IDataObject vtable.
    p = mDataVtbl
    PutMem32 p + 0, AddressOf ClipOleData_QueryInterface
    PutMem32 p + 4, AddressOf ClipOleData_AddRef
    PutMem32 p + 8, AddressOf ClipOleData_Release
    PutMem32 p + 12, AddressOf ClipOleData_GetData
    PutMem32 p + 16, AddressOf ClipOleData_GetDataHere
    PutMem32 p + 20, AddressOf ClipOleData_QueryGetData
    PutMem32 p + 24, AddressOf ClipOleData_GetCanonicalFormatEtc
    PutMem32 p + 28, AddressOf ClipOleData_SetData
    PutMem32 p + 32, AddressOf ClipOleData_EnumFormatEtc
    PutMem32 p + 36, AddressOf ClipOleData_DAdvise
    PutMem32 p + 40, AddressOf ClipOleData_DUnadvise
    PutMem32 p + 44, AddressOf ClipOleData_EnumDAdvise
    ' IEnumFORMATETC vtable.
    p = mEnumVtbl
    PutMem32 p + 0, AddressOf ClipOleEnum_QueryInterface
    PutMem32 p + 4, AddressOf ClipOleEnum_AddRef
    PutMem32 p + 8, AddressOf ClipOleEnum_Release
    PutMem32 p + 12, AddressOf ClipOleEnum_Next
    PutMem32 p + 16, AddressOf ClipOleEnum_Skip
    PutMem32 p + 20, AddressOf ClipOleEnum_Reset
    PutMem32 p + 24, AddressOf ClipOleEnum_Clone
    ' IStream vtable (read-only file stream).
    p = mStreamVtbl
    PutMem32 p + 0, AddressOf ClipOleStream_QueryInterface
    PutMem32 p + 4, AddressOf ClipOleStream_AddRef
    PutMem32 p + 8, AddressOf ClipOleStream_Release
    PutMem32 p + 12, AddressOf ClipOleStream_Read
    PutMem32 p + 16, AddressOf ClipOleStream_Write
    PutMem32 p + 20, AddressOf ClipOleStream_Seek
    PutMem32 p + 24, AddressOf ClipOleStream_SetSize
    PutMem32 p + 28, AddressOf ClipOleStream_CopyTo
    PutMem32 p + 32, AddressOf ClipOleStream_Commit
    PutMem32 p + 36, AddressOf ClipOleStream_Revert
    PutMem32 p + 40, AddressOf ClipOleStream_LockRegion
    PutMem32 p + 44, AddressOf ClipOleStream_UnlockRegion
    PutMem32 p + 48, AddressOf ClipOleStream_Stat
    PutMem32 p + 52, AddressOf ClipOleStream_Clone
    PutMem32 mDataObj + 0, mDataVtbl
    PutMem32 mDataObj + 4, 1
    mOleReady = True
    ClipOleInit = True
    Exit Function
Failed:
    ClipOleFreeAll
End Function

'================================================
' ClipOleShutdown
'================================================
Public Sub ClipOleShutdown()
    ClipOleDropOffer
    If mStreamCount = 0 Then ClipOleFreeAll
    mOleReady = False
    If mOleInited Then
        OleUninitialize
        mOleInited = False
    End If
End Sub

'================================================
' ClipOleFreeAll
'================================================
Private Sub ClipOleFreeAll()
    If mDataObj <> 0 Then GlobalFree mDataObj
    If mDataVtbl <> 0 Then GlobalFree mDataVtbl
    If mEnumVtbl <> 0 Then GlobalFree mEnumVtbl
    If mStreamVtbl <> 0 Then GlobalFree mStreamVtbl
    mDataObj = 0
    mDataVtbl = 0
    mEnumVtbl = 0
    mStreamVtbl = 0
End Sub

'================================================
' ClipOleSetOffer
'================================================
Public Function ClipOleSetOffer(ByRef fgd() As Byte, ByVal count As Long, ByRef isDir() As Boolean) As Boolean
    Dim i  As Long
    Dim n  As Long
    Dim hr As Long
    If Not ClipOleInit() Then Exit Function
    If count <= 0 Then Exit Function
    n = ArrayLen(fgd)
    If n < 4 Then Exit Function
    mOfferFgd = NewBytes(n)
    CopyMemory VarPtr(mOfferFgd(0)), VarPtr(fgd(0)), n
    ReDim mOfferIsDir(0 To count - 1)
    For i = 0 To count - 1
        If i <= UBound(isDir) Then mOfferIsDir(i) = isDir(i)
    Next i
    mOfferCount = count
    hr = OleSetClipboard(mDataObj)
    If hr <> 0 Then
        mOfferCount = 0
        mOfferFgd = NewBytes(0)
        Erase mOfferIsDir
        Exit Function
    End If
    mOleActive = True
    mOleSeq = GetClipboardSequenceNumber()
    ClipOleSetOffer = True
End Function

' Empties the clipboard only while our virtual-file object is still the
' current clipboard, then forgets the offer.

'================================================
' ClipOleDropOffer
'================================================
Public Sub ClipOleDropOffer()
    If mOleActive Then
        ' OleIsCurrentClipboard stays true even when Windows renders one of
        ' our delayed clipboard formats (which bumps the clipboard sequence).
        If OleIsCurrentClipboard(mDataObj) = 0 Then OleSetClipboard 0
        mOleActive = False
    End If
    mOleSeq = 0
    mOfferCount = 0
    mOfferFgd = NewBytes(0)
    Erase mOfferIsDir
End Sub

'================================================
' ClipOleIsCurrent
'================================================
Public Function ClipOleIsCurrent() As Boolean
    If Not mOleActive Then Exit Function
    ClipOleIsCurrent = (OleIsCurrentClipboard(mDataObj) = 0)
End Function

'================================================
' ClipOleClipSeq
'================================================
Public Function ClipOleClipSeq() As Long
    ClipOleClipSeq = mOleSeq
End Function

' ------------------------------------------------------------------ helpers

'================================================
' PutMem32
'================================================
Private Sub PutMem32(ByVal addr As Long, ByVal v As Long)
    Dim tmp As Long
    tmp = v
    CopyMemory addr, VarPtr(tmp), 4
End Sub

'================================================
' PutMem16
'================================================
Private Sub PutMem16(ByVal addr As Long, ByVal v As Long)
    Dim tmp As Long
    tmp = v And &HFFFF&
    CopyMemory addr, VarPtr(tmp), 2
End Sub

'================================================
' GetMem32
'================================================
Private Function GetMem32(ByVal addr As Long) As Long
    Dim tmp As Long
    CopyMemory VarPtr(tmp), addr, 4
    GetMem32 = tmp
End Function

'================================================
' GetMem16
'================================================
Private Function GetMem16(ByVal addr As Long) As Long
    Dim tmp As Long
    tmp = 0
    CopyMemory VarPtr(tmp), addr, 2
    GetMem16 = tmp And &HFFFF&
End Function

'================================================
' IidIs
'================================================
Private Function IidIs(ByVal pIid As Long, ByVal l0 As Long, ByVal l1 As Long, ByVal l2 As Long, ByVal l3 As Long) As Boolean
    Dim g(0 To 3) As Long
    If pIid = 0 Then Exit Function
    CopyMemory VarPtr(g(0)), pIid, 16
    IidIs = (g(0) = l0 And g(1) = l1 And g(2) = l2 And g(3) = l3)
End Function

'================================================
' GlobalFromBytes
'================================================
Private Function GlobalFromBytes(ByRef b() As Byte) As Long
    Dim n As Long
    Dim h As Long
    Dim p As Long
    n = ArrayLen(b)
    If n <= 0 Then Exit Function
    h = GlobalAlloc(GMEM_MOVEABLE, n)
    If h = 0 Then Exit Function
    p = GlobalLock(h)
    If p = 0 Then
        GlobalFree h
        Exit Function
    End If
    CopyMemory p, VarPtr(b(0)), n
    GlobalUnlock h
    GlobalFromBytes = h
End Function

'================================================
' WriteFormatEtc
'================================================
Private Sub WriteFormatEtc(ByVal addr As Long, ByVal pos As Long)
    Dim cf   As Long
    Dim idx  As Long
    Dim tym  As Long
    If pos = 0 Then
        cf = mFmtFgdw
        idx = -1
        tym = TYMED_HGLOBAL
    ElseIf pos >= 1 And pos <= mOfferCount Then
        cf = mFmtFileContents
        idx = pos - 1
        tym = TYMED_ISTREAM
    Else
        cf = mFmtDropEffect
        idx = -1
        tym = TYMED_HGLOBAL
    End If
    ZeroMemory addr, 20
    PutMem16 addr + 0, cf
    PutMem32 addr + 8, DVASPECT_CONTENT
    PutMem32 addr + 12, idx
    PutMem32 addr + 16, tym
End Sub

' Validates a FORMATETC pointer for one of our formats.

'================================================
' CheckFormat
'================================================
Private Function CheckFormat(ByVal pFE As Long, ByRef lindex As Long, ByRef tymed As Long) As Long
    Dim cf     As Long
    Dim aspect As Long
    If pFE = 0 Then
        CheckFormat = E_POINTER
        Exit Function
    End If
    cf = GetMem16(pFE)
    aspect = GetMem32(pFE + 8)
    lindex = GetMem32(pFE + 12)
    tymed = GetMem32(pFE + 16)
    If aspect <> DVASPECT_CONTENT Then
        CheckFormat = DV_E_DVASPECT
        Exit Function
    End If
    If cf = mFmtFgdw Or cf = mFmtDropEffect Then
        If (tymed And TYMED_HGLOBAL) = 0 Then
            CheckFormat = DV_E_TYMED
        Else
            CheckFormat = S_OK
        End If
    ElseIf cf = mFmtFileContents Then
        If lindex < 0 Or lindex >= mOfferCount Then
            CheckFormat = DV_E_LINDEX
        ElseIf mOfferIsDir(lindex) Then
            CheckFormat = DV_E_LINDEX
        ElseIf (tymed And TYMED_ISTREAM) = 0 Then
            CheckFormat = DV_E_TYMED
        Else
            CheckFormat = S_OK
        End If
    Else
        CheckFormat = DV_E_FORMATETC
    End If
End Function

' ------------------------------------------------------------------ IDataObject

'================================================
' ClipOleData_QueryInterface
'================================================
Public Function ClipOleData_QueryInterface(ByVal pThis As Long, ByVal riid As Long, ByVal ppv As Long) As Long
    If ppv = 0 Then
        ClipOleData_QueryInterface = E_POINTER
        Exit Function
    End If
    PutMem32 ppv, 0
    If IidIs(riid, IID_L0_UNKNOWN, 0, IID_L2_COM, IID_L3_COM) Or _
       IidIs(riid, IID_L0_DATAOBJ, 0, IID_L2_COM, IID_L3_COM) Then
        PutMem32 ppv, pThis
        ClipOleData_AddRef pThis
        ClipOleData_QueryInterface = S_OK
    Else
        ClipOleData_QueryInterface = E_NOINTERFACE
    End If
End Function

'================================================
' ClipOleData_AddRef
'================================================
Public Function ClipOleData_AddRef(ByVal pThis As Long) As Long
    Dim rc As Long
    rc = GetMem32(pThis + 4) + 1
    PutMem32 pThis + 4, rc
    ClipOleData_AddRef = rc
End Function

' The data object is a persistent singleton, so clipboard AddRef/Release never
' frees it; only ClipOleShutdown does.

'================================================
' ClipOleData_Release
'================================================
Public Function ClipOleData_Release(ByVal pThis As Long) As Long
    Dim rc As Long
    rc = GetMem32(pThis + 4)
    If rc > 1 Then rc = rc - 1
    PutMem32 pThis + 4, rc
    ClipOleData_Release = rc
End Function

'================================================
' ClipOleData_GetData
'================================================
Public Function ClipOleData_GetData(ByVal pThis As Long, ByVal pFmtEtc As Long, ByVal pMedium As Long) As Long
    Dim cf     As Long
    Dim hr     As Long
    Dim lindex As Long
    Dim tymed  As Long
    Dim h      As Long
    Dim b()    As Byte
    Dim pStm      As Long
    Dim sizeBytes As Double
    If pMedium = 0 Then
        ClipOleData_GetData = E_POINTER
        Exit Function
    End If
    ZeroMemory pMedium, 12
    hr = CheckFormat(pFmtEtc, lindex, tymed)
    If hr <> S_OK Then
        ClipOleData_GetData = hr
        Exit Function
    End If
    cf = GetMem16(pFmtEtc)
    If cf = mFmtFgdw Then
        h = GlobalFromBytes(mOfferFgd)
        If h = 0 Then
            ClipOleData_GetData = E_OUTOFMEMORY
            Exit Function
        End If
        PutMem32 pMedium + 0, TYMED_HGLOBAL
        PutMem32 pMedium + 4, h
        PutMem32 pMedium + 8, 0
    ElseIf cf = mFmtDropEffect Then
        b = NewBytes(4)
        PutU32LE b, 0, 1
        h = GlobalFromBytes(b)
        If h = 0 Then
            ClipOleData_GetData = E_OUTOFMEMORY
            Exit Function
        End If
        PutMem32 pMedium + 0, TYMED_HGLOBAL
        PutMem32 pMedium + 4, h
        PutMem32 pMedium + 8, 0
    ElseIf cf = mFmtFileContents Then
        If Not ClipboardOleBeginStream(lindex, sizeBytes) Then
            ClipOleData_GetData = E_FAIL
            Exit Function
        End If
        pStm = NewStream(lindex, sizeBytes)
        If pStm = 0 Then
            ClipOleData_GetData = E_OUTOFMEMORY
            Exit Function
        End If
        PutMem32 pMedium + 0, TYMED_ISTREAM
        PutMem32 pMedium + 4, pStm
        PutMem32 pMedium + 8, 0
    Else
        ClipOleData_GetData = DV_E_FORMATETC
        Exit Function
    End If
    ClipOleData_GetData = S_OK
End Function

'================================================
' ClipOleData_GetDataHere
'================================================
Public Function ClipOleData_GetDataHere(ByVal pThis As Long, ByVal pFmtEtc As Long, ByVal pMedium As Long) As Long
    ClipOleData_GetDataHere = E_NOTIMPL
End Function

'================================================
' ClipOleData_QueryGetData
'================================================
Public Function ClipOleData_QueryGetData(ByVal pThis As Long, ByVal pFmtEtc As Long) As Long
    Dim lindex As Long
    Dim tymed  As Long
    ClipOleData_QueryGetData = CheckFormat(pFmtEtc, lindex, tymed)
End Function

'================================================
' ClipOleData_GetCanonicalFormatEtc
'================================================
Public Function ClipOleData_GetCanonicalFormatEtc(ByVal pThis As Long, ByVal pFmtEtcIn As Long, ByVal pFmtEtcOut As Long) As Long
    If pFmtEtcOut = 0 Then
        ClipOleData_GetCanonicalFormatEtc = S_OK
        Exit Function
    End If
    If pFmtEtcIn = 0 Then
        ClipOleData_GetCanonicalFormatEtc = E_POINTER
        Exit Function
    End If
    CopyMemory pFmtEtcOut, pFmtEtcIn, 20
    PutMem32 pFmtEtcOut + 4, 0
    ClipOleData_GetCanonicalFormatEtc = DATA_S_SAMEFORMATETC
End Function

'================================================
' ClipOleData_SetData
'================================================
Public Function ClipOleData_SetData(ByVal pThis As Long, ByVal pFmtEtc As Long, ByVal pMedium As Long, ByVal fRelease As Long) As Long
    ClipOleData_SetData = E_NOTIMPL
End Function

'================================================
' ClipOleData_EnumFormatEtc
'================================================
Public Function ClipOleData_EnumFormatEtc(ByVal pThis As Long, ByVal dwDirection As Long, ByVal ppEnum As Long) As Long
    Dim pEnum As Long
    If ppEnum = 0 Then
        ClipOleData_EnumFormatEtc = E_POINTER
        Exit Function
    End If
    PutMem32 ppEnum, 0
    If dwDirection <> DATADIR_GET Then
        ClipOleData_EnumFormatEtc = E_NOTIMPL
        Exit Function
    End If
    pEnum = GlobalAlloc(GMEM_ZEROINIT, 16)
    If pEnum = 0 Then
        ClipOleData_EnumFormatEtc = E_OUTOFMEMORY
        Exit Function
    End If
    PutMem32 pEnum + 0, mEnumVtbl
    PutMem32 pEnum + 4, 1
    PutMem32 pEnum + 8, 0
    PutMem32 pEnum + 12, mOfferCount + 2
    PutMem32 ppEnum, pEnum
    ClipOleData_EnumFormatEtc = S_OK
End Function

'================================================
' ClipOleData_DAdvise
'================================================
Public Function ClipOleData_DAdvise(ByVal pThis As Long, ByVal pFmtEtc As Long, ByVal advf As Long, ByVal pAdvSink As Long, ByVal pdwConnection As Long) As Long
    ClipOleData_DAdvise = OLE_E_ADVISENOTSUPPORTED
End Function

'================================================
' ClipOleData_DUnadvise
'================================================
Public Function ClipOleData_DUnadvise(ByVal pThis As Long, ByVal dwConnection As Long) As Long
    ClipOleData_DUnadvise = OLE_E_ADVISENOTSUPPORTED
End Function

'================================================
' ClipOleData_EnumDAdvise
'================================================
Public Function ClipOleData_EnumDAdvise(ByVal pThis As Long, ByVal ppEnumAdvise As Long) As Long
    If ppEnumAdvise <> 0 Then PutMem32 ppEnumAdvise, 0
    ClipOleData_EnumDAdvise = OLE_E_ADVISENOTSUPPORTED
End Function

' ------------------------------------------------------------------ IEnumFORMATETC

'================================================
' ClipOleEnum_QueryInterface
'================================================
Public Function ClipOleEnum_QueryInterface(ByVal pThis As Long, ByVal riid As Long, ByVal ppv As Long) As Long
    If ppv = 0 Then
        ClipOleEnum_QueryInterface = E_POINTER
        Exit Function
    End If
    PutMem32 ppv, 0
    If IidIs(riid, IID_L0_UNKNOWN, 0, IID_L2_COM, IID_L3_COM) Or _
       IidIs(riid, IID_L0_ENUMFE, 0, IID_L2_COM, IID_L3_COM) Then
        PutMem32 ppv, pThis
        ClipOleEnum_AddRef pThis
        ClipOleEnum_QueryInterface = S_OK
    Else
        ClipOleEnum_QueryInterface = E_NOINTERFACE
    End If
End Function

'================================================
' ClipOleEnum_AddRef
'================================================
Public Function ClipOleEnum_AddRef(ByVal pThis As Long) As Long
    Dim rc As Long
    rc = GetMem32(pThis + 4) + 1
    PutMem32 pThis + 4, rc
    ClipOleEnum_AddRef = rc
End Function

'================================================
' ClipOleEnum_Release
'================================================
Public Function ClipOleEnum_Release(ByVal pThis As Long) As Long
    Dim rc As Long
    rc = GetMem32(pThis + 4) - 1
    If rc <= 0 Then
        GlobalFree pThis
        ClipOleEnum_Release = 0
    Else
        PutMem32 pThis + 4, rc
        ClipOleEnum_Release = rc
    End If
End Function

'================================================
' ClipOleEnum_Next
'================================================
Public Function ClipOleEnum_Next(ByVal pThis As Long, ByVal celt As Long, ByVal rgelt As Long, ByVal pceltFetched As Long) As Long
    Dim idx   As Long
    Dim total As Long
    Dim got   As Long
    If celt < 0 Then
        ClipOleEnum_Next = E_INVALIDARG
        Exit Function
    End If
    If celt > 0 And rgelt = 0 Then
        ClipOleEnum_Next = E_POINTER
        Exit Function
    End If
    idx = GetMem32(pThis + 8)
    total = GetMem32(pThis + 12)
    got = 0
    Do While got < celt And idx < total
        WriteFormatEtc rgelt + got * 20, idx
        got = got + 1
        idx = idx + 1
    Loop
    PutMem32 pThis + 8, idx
    If pceltFetched <> 0 Then PutMem32 pceltFetched, got
    If got = celt Then ClipOleEnum_Next = S_OK Else ClipOleEnum_Next = S_FALSE
End Function

'================================================
' ClipOleEnum_Skip
'================================================
Public Function ClipOleEnum_Skip(ByVal pThis As Long, ByVal celt As Long) As Long
    Dim idx   As Long
    Dim total As Long
    If celt < 0 Then
        ClipOleEnum_Skip = E_INVALIDARG
        Exit Function
    End If
    idx = GetMem32(pThis + 8)
    total = GetMem32(pThis + 12)
    If idx + celt > total Then
        PutMem32 pThis + 8, total
        ClipOleEnum_Skip = S_FALSE
    Else
        PutMem32 pThis + 8, idx + celt
        ClipOleEnum_Skip = S_OK
    End If
End Function

'================================================
' ClipOleEnum_Reset
'================================================
Public Function ClipOleEnum_Reset(ByVal pThis As Long) As Long
    PutMem32 pThis + 8, 0
    ClipOleEnum_Reset = S_OK
End Function

'================================================
' ClipOleEnum_Clone
'================================================
Public Function ClipOleEnum_Clone(ByVal pThis As Long, ByVal ppEnum As Long) As Long
    Dim pEnum As Long
    If ppEnum = 0 Then
        ClipOleEnum_Clone = E_POINTER
        Exit Function
    End If
    PutMem32 ppEnum, 0
    pEnum = GlobalAlloc(GMEM_ZEROINIT, 16)
    If pEnum = 0 Then
        ClipOleEnum_Clone = E_OUTOFMEMORY
        Exit Function
    End If
    PutMem32 pEnum + 0, mEnumVtbl
    PutMem32 pEnum + 4, 1
    PutMem32 pEnum + 8, GetMem32(pThis + 8)
    PutMem32 pEnum + 12, GetMem32(pThis + 12)
    PutMem32 ppEnum, pEnum
    ClipOleEnum_Clone = S_OK
End Function

' ------------------------------------------------------------------ IStream

'================================================
' ClipOleStream_QueryInterface
'================================================
Public Function ClipOleStream_QueryInterface(ByVal pThis As Long, ByVal riid As Long, ByVal ppv As Long) As Long
    If ppv = 0 Then
        ClipOleStream_QueryInterface = E_POINTER
        Exit Function
    End If
    PutMem32 ppv, 0
    If IidIs(riid, IID_L0_UNKNOWN, 0, IID_L2_COM, IID_L3_COM) Or _
       IidIs(riid, IID_L0_STREAM, 0, IID_L2_COM, IID_L3_COM) Then
        PutMem32 ppv, pThis
        ClipOleStream_AddRef pThis
        ClipOleStream_QueryInterface = S_OK
    Else
        ClipOleStream_QueryInterface = E_NOINTERFACE
    End If
End Function

'================================================
' ClipOleStream_AddRef
'================================================
Public Function ClipOleStream_AddRef(ByVal pThis As Long) As Long
    Dim rc As Long
    rc = GetMem32(pThis + 4) + 1
    PutMem32 pThis + 4, rc
    ClipOleStream_AddRef = rc
End Function

'================================================
' ClipOleStream_Release
'================================================
Public Function ClipOleStream_Release(ByVal pThis As Long) As Long
    Dim rc As Long
    rc = GetMem32(pThis + 4) - 1
    If rc <= 0 Then
        GlobalFree pThis
        If mStreamCount > 0 Then mStreamCount = mStreamCount - 1
        ClipOleStream_Release = 0
    Else
        PutMem32 pThis + 4, rc
        If rc = 1 And GetMem32(pThis + 28) <> 0 Then PutMem32 pThis + 24, 1
        ClipOleStream_Release = rc
    End If
End Function

'================================================
' ClipOleStreamAborted
'================================================
Public Function ClipOleStreamAborted(ByVal pThis As Long) As Boolean
    If pThis = 0 Then Exit Function
    ClipOleStreamAborted = (GetMem32(pThis + 24) <> 0)
End Function

'================================================
' ClipOleStream_Read
'================================================
Public Function ClipOleStream_Read(ByVal pThis As Long, ByVal pv As Long, ByVal cb As Long, ByVal pcbRead As Long) As Long
    Dim idx     As Long
    Dim pos     As Double
    Dim sz      As Double
    Dim total   As Long
    Dim want    As Long
    Dim gotLen  As Long
    Dim remLeft As Double
    Dim chunk() As Byte
    If cb < 0 Then
        ClipOleStream_Read = E_INVALIDARG
        Exit Function
    End If
    If pcbRead <> 0 Then PutMem32 pcbRead, 0
    If cb = 0 Then
        ClipOleStream_Read = S_OK
        Exit Function
    End If
    If pv = 0 Then
        ClipOleStream_Read = E_POINTER
        Exit Function
    End If
    ClipOleStream_AddRef pThis
    PutMem32 pThis + 28, 1
    idx = GetMem32(pThis + 8)
    pos = CDbl(GetMem32(pThis + 12))
    sz = CDbl(GetMem32(pThis + 16)) + CDbl(GetMem32(pThis + 20)) * 4294967296#
    total = 0
    Do While total < cb
        If GetMem32(pThis + 24) <> 0 Then Exit Do
        If pos >= sz Then Exit Do
        want = cb - total
        If want > 262144 Then want = 262144
        remLeft = sz - pos
        If CDbl(want) > remLeft Then want = CLng(remLeft)
        If want <= 0 Then Exit Do
        If Not ClipboardOleFetchRange(idx, pos, want, chunk, gotLen, pThis) Then
            If pcbRead <> 0 Then PutMem32 pcbRead, total
            PutMem32 pThis + 28, 0
            ClipOleStream_Release pThis
            ClipOleStream_Read = E_FAIL
            Exit Function
        End If
        If gotLen <= 0 Then Exit Do
        CopyMemory pv + total, VarPtr(chunk(0)), gotLen
        total = total + gotLen
        pos = pos + CDbl(gotLen)
        PutMem32 pThis + 12, CLng(pos)
    Loop
    If pcbRead <> 0 Then PutMem32 pcbRead, total
    PutMem32 pThis + 28, 0
    ClipOleStream_Release pThis
    If total = cb Then ClipOleStream_Read = S_OK Else ClipOleStream_Read = S_FALSE
End Function

'================================================
' ClipOleStream_Write
'================================================
Public Function ClipOleStream_Write(ByVal pThis As Long, ByVal pv As Long, ByVal cb As Long, ByVal pcbWritten As Long) As Long
    ClipOleStream_Write = E_NOTIMPL
End Function

'================================================
' ClipOleStream_Seek
'================================================
Public Function ClipOleStream_Seek(ByVal pThis As Long, ByVal moveLow As Long, ByVal moveHigh As Long, ByVal origin As Long, ByVal pNewPos As Long) As Long
    Dim cur    As Long
    Dim sz     As Double
    Dim target As Double
    sz = CDbl(GetMem32(pThis + 16)) + CDbl(GetMem32(pThis + 20)) * 4294967296#
    cur = GetMem32(pThis + 12)
    If moveHigh <> 0 And moveHigh <> -1 Then
        ClipOleStream_Seek = E_INVALIDARG
        Exit Function
    End If
    Select Case origin
        Case 0
            target = CDbl(moveLow)
        Case 1
            target = CDbl(cur) + CDbl(moveLow)
        Case 2
            target = sz + CDbl(moveLow)
        Case Else
            ClipOleStream_Seek = E_INVALIDARG
            Exit Function
    End Select
    If target < 0# Or target > 2147483647# Then
        ClipOleStream_Seek = E_FAIL
        Exit Function
    End If
    PutMem32 pThis + 12, CLng(target)
    If pNewPos <> 0 Then
        PutMem32 pNewPos + 0, CLng(target)
        PutMem32 pNewPos + 4, 0
    End If
    ClipOleStream_Seek = S_OK
End Function

'================================================
' ClipOleStream_SetSize
'================================================
Public Function ClipOleStream_SetSize(ByVal pThis As Long, ByVal sizeLow As Long, ByVal sizeHigh As Long) As Long
    ClipOleStream_SetSize = E_NOTIMPL
End Function

'================================================
' ClipOleStream_CopyTo
'================================================
Public Function ClipOleStream_CopyTo(ByVal pThis As Long, ByVal pstm As Long, ByVal cbLow As Long, ByVal cbHigh As Long, ByVal pcbRead As Long, ByVal pcbWritten As Long) As Long
    ClipOleStream_CopyTo = E_NOTIMPL
End Function

'================================================
' ClipOleStream_Commit
'================================================
Public Function ClipOleStream_Commit(ByVal pThis As Long, ByVal grfCommitFlags As Long) As Long
    ClipOleStream_Commit = E_NOTIMPL
End Function

'================================================
' ClipOleStream_Revert
'================================================
Public Function ClipOleStream_Revert(ByVal pThis As Long) As Long
    ClipOleStream_Revert = E_NOTIMPL
End Function

'================================================
' ClipOleStream_LockRegion
'================================================
Public Function ClipOleStream_LockRegion(ByVal pThis As Long, ByVal offLow As Long, ByVal offHigh As Long, ByVal cbLow As Long, ByVal cbHigh As Long, ByVal lockType As Long) As Long
    ClipOleStream_LockRegion = E_NOTIMPL
End Function

'================================================
' ClipOleStream_UnlockRegion
'================================================
Public Function ClipOleStream_UnlockRegion(ByVal pThis As Long, ByVal offLow As Long, ByVal offHigh As Long, ByVal cbLow As Long, ByVal cbHigh As Long, ByVal lockType As Long) As Long
    ClipOleStream_UnlockRegion = E_NOTIMPL
End Function

'================================================
' ClipOleStream_Stat
'================================================
Public Function ClipOleStream_Stat(ByVal pThis As Long, ByVal pStatStg As Long, ByVal grfStatFlag As Long) As Long
    If pStatStg = 0 Then
        ClipOleStream_Stat = E_POINTER
        Exit Function
    End If
    ZeroMemory pStatStg, 72
    PutMem32 pStatStg + 4, STGTY_STREAM
    PutMem32 pStatStg + 8, GetMem32(pThis + 16)
    PutMem32 pStatStg + 12, GetMem32(pThis + 20)
    ClipOleStream_Stat = S_OK
End Function

'================================================
' ClipOleStream_Clone
'================================================
Public Function ClipOleStream_Clone(ByVal pThis As Long, ByVal ppstm As Long) As Long
    ClipOleStream_Clone = E_NOTIMPL
End Function

' Creates a read-only IStream object over a remote file descriptor.

'================================================
' NewStream
'================================================
Private Function NewStream(ByVal index As Long, ByVal sizeBytes As Double) As Long
    Dim p  As Long
    Dim hi As Double
    Dim lo As Double
    If sizeBytes < 0# Then Exit Function
    p = GlobalAlloc(GMEM_ZEROINIT, 32)
    If p = 0 Then Exit Function
    hi = Int(sizeBytes / 4294967296#)
    lo = sizeBytes - hi * 4294967296#
    If lo > 2147483647# Then lo = lo - 4294967296#
    PutMem32 p + 0, mStreamVtbl
    PutMem32 p + 4, 1
    PutMem32 p + 8, index
    PutMem32 p + 12, 0
    PutMem32 p + 16, CLng(lo)
    PutMem32 p + 20, CLng(hi)
    PutMem32 p + 24, 0
    PutMem32 p + 28, 0
    mStreamCount = mStreamCount + 1
    NewStream = p
End Function
