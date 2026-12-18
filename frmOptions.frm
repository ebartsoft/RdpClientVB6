VERSION 5.00
Begin VB.Form frmOptions 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Advanced"
   ClientHeight    =   5490
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   9930
   Icon            =   "frmOptions.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   9930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdBrowseShare 
      Caption         =   "..."
      Height          =   300
      Left            =   5160
      TabIndex        =   38
      Top             =   1720
      Width           =   315
   End
   Begin VB.TextBox txtSharedFolder 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   2100
      TabIndex        =   36
      Top             =   1720
      Width           =   3045
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5160
      TabIndex        =   15
      Top             =   4920
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3600
      TabIndex        =   14
      Top             =   4920
      Width           =   1200
   End
   Begin VB.Frame fraSpeed 
      Caption         =   "Connection"
      Height          =   1125
      Left            =   5760
      TabIndex        =   18
      Top             =   120
      Width           =   4020
      Begin VB.CheckBox chkCompression 
         Caption         =   "Bulk compression (RDP 6.1)"
         Height          =   255
         Left            =   1200
         TabIndex        =   35
         Top             =   720
         Width           =   2535
      End
      Begin VB.ComboBox cboSpeed 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   280
         Width           =   2600
      End
      Begin VB.Label lblSpeed 
         Caption         =   "Speed"
         Height          =   255
         Left            =   240
         TabIndex        =   20
         Top             =   315
         Width           =   795
      End
   End
   Begin VB.Frame fraClipboard 
      Caption         =   "Clipboard"
      Height          =   720
      Left            =   120
      TabIndex        =   19
      Top             =   2160
      Width           =   5460
      Begin VB.CheckBox chkClipText 
         Caption         =   "Text"
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   300
         Width           =   1200
      End
      Begin VB.CheckBox chkClipBitmap 
         Caption         =   "Images (bitmap)"
         Height          =   255
         Left            =   1700
         TabIndex        =   1
         Top             =   300
         Width           =   1800
      End
      Begin VB.CheckBox chkClipFiles 
         Caption         =   "Files"
         Height          =   255
         Left            =   3700
         TabIndex        =   2
         Top             =   300
         Width           =   1600
      End
   End
   Begin VB.Frame fraExp 
      Caption         =   "Experience"
      Height          =   1695
      Left            =   120
      TabIndex        =   9
      Top             =   3000
      Width           =   5460
      Begin VB.CheckBox chkComposition 
         Caption         =   "Desktop composition"
         Height          =   255
         Left            =   3000
         TabIndex        =   6
         Top             =   620
         Width           =   2300
      End
      Begin VB.CheckBox chkAudio 
         Caption         =   "Play remote audio here"
         Height          =   255
         Left            =   3000
         TabIndex        =   17
         Top             =   920
         Width           =   2300
      End
      Begin VB.CheckBox chkSmooth 
         Caption         =   "Font smoothing"
         Height          =   255
         Left            =   3000
         TabIndex        =   5
         Top             =   320
         Width           =   2300
      End
      Begin VB.CheckBox chkCursor 
         Caption         =   "Pointer shadow"
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   1200
         Width           =   1635
      End
      Begin VB.CheckBox chkThemes 
         Caption         =   "Visual styles (themes)"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   1220
         Width           =   2600
      End
      Begin VB.CheckBox chkAnims 
         Caption         =   "Menu and window animation"
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   920
         Width           =   3300
      End
      Begin VB.CheckBox chkDrag 
         Caption         =   "Window contents while dragging"
         Height          =   255
         Left            =   240
         TabIndex        =   23
         Top             =   620
         Width           =   3400
      End
      Begin VB.CheckBox chkWallpaper 
         Caption         =   "Desktop background"
         Height          =   255
         Left            =   240
         TabIndex        =   24
         Top             =   320
         Width           =   2600
      End
   End
   Begin VB.TextBox txtShellDir 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   2100
      TabIndex        =   8
      Top             =   1220
      Width           =   3400
   End
   Begin VB.TextBox txtAltShell 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   2100
      TabIndex        =   7
      Top             =   720
      Width           =   3400
   End
   Begin VB.TextBox txtAltPort 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   4800
      TabIndex        =   12
      Top             =   240
      Width           =   700
   End
   Begin VB.TextBox txtAltHost 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   2100
      TabIndex        =   11
      Top             =   220
      Width           =   1980
   End
   Begin VB.Frame fraLimits 
      Caption         =   "Security and limits"
      Height          =   2535
      Left            =   5760
      TabIndex        =   32
      Top             =   1440
      Width           =   4035
      Begin VB.CheckBox chkEnableNla 
         Caption         =   "Use NLA (CredSSP)"
         Height          =   255
         Left            =   180
         TabIndex        =   27
         Top             =   300
         Width           =   3400
      End
      Begin VB.CheckBox chkVerifyCert 
         Caption         =   "Verify server certificate"
         Height          =   255
         Left            =   180
         TabIndex        =   28
         Top             =   560
         Width           =   3500
      End
      Begin VB.CheckBox chkAutoReconnect 
         Caption         =   "Reconnect automatically"
         Height          =   255
         Left            =   180
         TabIndex        =   34
         Top             =   820
         Width           =   3500
      End
      Begin VB.CheckBox chkPromptCreds 
         Caption         =   "Prompt for credentials on .rdp import"
         Height          =   255
         Left            =   180
         TabIndex        =   29
         Top             =   1080
         Width           =   3500
      End
      Begin VB.TextBox txtPullMax 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   1560
         TabIndex        =   31
         Top             =   1440
         Width           =   885
      End
      Begin VB.CommandButton cmdForgetPins 
         Caption         =   "Forget pinned certificates"
         Height          =   360
         Left            =   180
         TabIndex        =   33
         Top             =   1920
         Width           =   3615
      End
      Begin VB.Label Label1 
         Caption         =   "MB, 0 = unlimited"
         Height          =   255
         Left            =   2520
         TabIndex        =   39
         Top             =   1480
         Width           =   1335
      End
      Begin VB.Label lblPullMax 
         Caption         =   "Max clipboard pull"
         Height          =   255
         Left            =   180
         TabIndex        =   30
         Top             =   1480
         Width           =   1455
      End
   End
   Begin VB.Label lblSharedFolder 
      Caption         =   "Shared folder"
      Height          =   255
      Left            =   120
      TabIndex        =   37
      Top             =   1755
      Width           =   1875
   End
   Begin VB.Label lblShellDir 
      Caption         =   "Working directory"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   1250
      Width           =   1900
   End
   Begin VB.Label lblAltShell 
      Caption         =   "Program to start"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   750
      Width           =   1900
   End
   Begin VB.Label lblAltPort 
      Caption         =   "Port"
      Height          =   255
      Left            =   4200
      TabIndex        =   25
      Top             =   255
      Width           =   495
   End
   Begin VB.Label lblAltHost 
      Caption         =   "Fallback server"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   250
      Width           =   1900
   End
   Begin VB.Label lblNote 
      Caption         =   "The remote session applies these effects. An already running session may keep its current look."
      Height          =   525
      Left            =   5760
      TabIndex        =   16
      Top             =   4080
      Width           =   4080
   End
End
Attribute VB_Name = "frmOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' The settings the connect dialog does not show inline: the .rdp fallback
' server, the program to start, the seven experience effects, the connection
' speed and the clipboard choices.  Experience/fallback values are committed
' here on OK (they only affect the next session); speed and clipboard are
' returned as pending values so the connect dialog can keep Cancel inert for a
' live session's clipboard.
Public Accepted          As Boolean
Public PrefSet           As Boolean
Public PrefSpeed         As Long
Public PrefClipText      As Boolean
Public PrefClipBitmap    As Boolean
Public PrefClipFiles     As Boolean
Public PendingSpeed      As Long
Public PendingClipText   As Boolean
Public PendingClipBitmap As Boolean
Public PendingClipFiles  As Boolean

'================================================
' Form_Load
'================================================
Private Sub Form_Load()
    On Error GoTo Failed
    ' Connection speed -> .rdp "connection type" (7 autodetect .. 1 modem).
    cboSpeed.AddItem "Detect (auto)"
    cboSpeed.ItemData(0) = 7
    cboSpeed.AddItem "LAN"
    cboSpeed.ItemData(1) = 6
    cboSpeed.AddItem "WAN"
    cboSpeed.ItemData(2) = 5
    cboSpeed.AddItem "Broadband (high)"
    cboSpeed.ItemData(3) = 4
    cboSpeed.AddItem "Satellite"
    cboSpeed.ItemData(4) = 3
    cboSpeed.AddItem "Broadband (low)"
    cboSpeed.ItemData(5) = 2
    cboSpeed.AddItem "Modem"
    cboSpeed.ItemData(6) = 1
    cboSpeed.ListIndex = 0
    RefreshFields
    Exit Sub
Failed:
    LogFatal "frmOptions.Form_Load", Err.Number, Err.Description
End Sub

' Hidden forms are reused: every Show must re-apply the pending/global values.

'================================================
' RefreshFields
'================================================
Public Sub RefreshFields()
    On Error Resume Next
    Accepted = False
    If Not PrefSet Then
        PrefSpeed = gConnType
        PrefClipText = gClipText
        PrefClipBitmap = gClipBitmap
        PrefClipFiles = gClipFiles
    End If
    SelectSpeed PrefSpeed
    chkClipText.value = BoolBit(PrefClipText)
    chkClipBitmap.value = BoolBit(PrefClipBitmap)
    chkClipFiles.value = BoolBit(PrefClipFiles)
    txtAltHost.text = gAltHost
    If gAltPort > 0 Then txtAltPort.text = CStr(gAltPort) Else txtAltPort.text = ""
    txtAltShell.text = gAltShell
    txtShellDir.text = gShellDir
    txtSharedFolder.text = gSharedFolder
    chkWallpaper.value = BoolBit(gPerfWallpaper)
    chkDrag.value = BoolBit(gPerfDrag)
    chkAnims.value = BoolBit(gPerfAnims)
    chkThemes.value = BoolBit(gPerfThemes)
    chkCursor.value = BoolBit(gPerfCursor)
    chkSmooth.value = BoolBit(gPerfSmooth)
    chkComposition.value = BoolBit(gPerfComposition)
    chkAudio.value = BoolBit(gAudioOut)
    chkEnableNla.value = BoolBit(gEnableNla)
    chkVerifyCert.value = BoolBit(gVerifyCert)
    chkAutoReconnect.value = BoolBit(gAutoReconnect)
    chkPromptCreds.value = BoolBit(gPromptCreds)
    chkCompression.value = BoolBit(gCompression)
    txtPullMax.text = CStr(gClipPullMaxMB)
End Sub

'================================================
' SelectSpeed
'================================================
Private Sub SelectSpeed(ByVal value As Long)
    Dim i As Long
    For i = 0 To cboSpeed.ListCount - 1
        If cboSpeed.ItemData(i) = value Then
            cboSpeed.ListIndex = i
            Exit Sub
        End If
    Next i
    If cboSpeed.ListCount > 0 Then cboSpeed.ListIndex = 0
End Sub

'================================================
' cmdOk_Click
'================================================
Private Sub cmdOk_Click()
    Dim p As Long
    On Error GoTo Failed
    Accepted = False
    gAltHost = Trim$(txtAltHost.text)
    p = 0
    If Len(Trim$(txtAltPort.text)) > 0 Then
        If Not IsNumeric(txtAltPort.text) Then
            MsgBox "Port must be a number.", vbExclamation, "Advanced"
            txtAltPort.SetFocus
            Exit Sub
        End If
        p = CLng(Val(txtAltPort.text))
        If p < 1 Or p > 65535 Then
            MsgBox "Port must be between 1 and 65535.", vbExclamation, "Advanced"
            txtAltPort.SetFocus
            Exit Sub
        End If
    End If
    If Len(gAltHost) > 0 And p = 0 Then p = 3389
    gAltPort = p
    gAltShell = Trim$(txtAltShell.text)
    gShellDir = Trim$(txtShellDir.text)
    gSharedFolder = Trim$(txtSharedFolder.text)
    If Len(gSharedFolder) > 0 Then
        If Not IsDirW(gSharedFolder) Then
            MsgBox "Shared folder must be an existing folder (leave empty to disable).", vbExclamation, "Advanced"
            txtSharedFolder.SetFocus
            Exit Sub
        End If
        If Len(gSharedFolder) > 3 Then
            Do While right$(gSharedFolder, 1) = "\"
                gSharedFolder = left$(gSharedFolder, Len(gSharedFolder) - 1)
            Loop
        End If
    End If
    If Len(Trim$(txtPullMax.text)) = 0 Or Not IsNumeric(txtPullMax.text) Then
        MsgBox "Max clipboard pull must be a number (MB; 0 = unlimited).", vbExclamation, "Advanced"
        txtPullMax.SetFocus
        Exit Sub
    End If
    If Val(txtPullMax.text) < 0 Or Val(txtPullMax.text) > 1048576 Then
        MsgBox "Max clipboard pull must be between 0 and 1048576 MB.", vbExclamation, "Advanced"
        txtPullMax.SetFocus
        Exit Sub
    End If
    gClipPullMaxMB = CLng(Val(txtPullMax.text))
    gEnableNla = (chkEnableNla.value = 1)
    gVerifyCert = (chkVerifyCert.value = 1)
    gAutoReconnect = (chkAutoReconnect.value = 1)
    gPromptCreds = (chkPromptCreds.value = 1)
    gPerfWallpaper = (chkWallpaper.value = 1)
    gPerfDrag = (chkDrag.value = 1)
    gPerfAnims = (chkAnims.value = 1)
    gPerfThemes = (chkThemes.value = 1)
    gPerfCursor = (chkCursor.value = 1)
    gPerfSmooth = (chkSmooth.value = 1)
    gPerfComposition = (chkComposition.value = 1)
    gAudioOut = (chkAudio.value = 1)
    gCompression = (chkCompression.value = 1)
    ' Speed and clipboard stay pending until the Connect dialog is accepted.
    PendingSpeed = 6
    If cboSpeed.ListIndex >= 0 Then PendingSpeed = cboSpeed.ItemData(cboSpeed.ListIndex)
    PendingClipText = (chkClipText.value = 1)
    PendingClipBitmap = (chkClipBitmap.value = 1)
    PendingClipFiles = (chkClipFiles.value = 1)
    Accepted = True
    Hide
    Exit Sub
Failed:
    LogFatal "frmOptions.cmdOk_Click", Err.Number, Err.Description
End Sub

'================================================
' cmdCancel_Click
'================================================
Private Sub cmdCancel_Click()
    Accepted = False
    Hide
End Sub

'================================================
' cmdForgetPins_Click
'================================================
Private Sub cmdForgetPins_Click()
    On Error GoTo Failed
    CertClearPins
    MsgBox "Pinned server certificates cleared.", vbInformation, "Advanced"
    Exit Sub
Failed:
    LogFatal "frmOptions.cmdForgetPins_Click", Err.Number, Err.Description
End Sub

'================================================
' cmdBrowseShare_Click
'================================================
Private Sub cmdBrowseShare_Click()
    Dim folder As String
    On Error GoTo Failed
    folder = PickFolderW(Me.hwnd, "Select a folder to share with the remote session")
    If Len(folder) > 0 Then txtSharedFolder.text = folder
    Exit Sub
Failed:
    LogFatal "frmOptions.cmdBrowseShare_Click", Err.Number, Err.Description
End Sub

' Test hook for /selftest: runs the same OK path without a visible window.

#If DEBUG_BUILD Then
'================================================
' TestOk
'================================================
Public Sub TestOk()
    cmdOk_Click
End Sub
#End If
