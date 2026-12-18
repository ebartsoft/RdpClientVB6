VERSION 5.00
Begin VB.Form frmConnect 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Connect"
   ClientHeight    =   4020
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   5925
   Icon            =   "frmConnect.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4020
   ScaleWidth      =   5925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4200
      TabIndex        =   13
      Top             =   3360
      Width           =   1350
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2640
      TabIndex        =   12
      Top             =   3360
      Width           =   1350
   End
   Begin VB.CommandButton cmdAdvanced 
      Caption         =   "Advanced..."
      Height          =   375
      Left            =   240
      TabIndex        =   11
      Top             =   3360
      Width           =   1500
   End
   Begin VB.CheckBox chkDynResize 
      Caption         =   "Resize remote desktop to window"
      Height          =   255
      Left            =   1200
      TabIndex        =   9
      Top             =   2640
      Width           =   3060
   End
   Begin VB.CheckBox chkFullScreen 
      Caption         =   "Full screen"
      Height          =   255
      Left            =   4560
      TabIndex        =   10
      Top             =   2640
      Width           =   1365
   End
   Begin VB.ComboBox cboBpp 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4550
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2100
      Width           =   1050
   End
   Begin VB.TextBox txtHeight 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   2520
      TabIndex        =   7
      Text            =   "768"
      Top             =   2100
      Width           =   1000
   End
   Begin VB.TextBox txtWidth 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   1200
      TabIndex        =   6
      Text            =   "1024"
      Top             =   2100
      Width           =   1000
   End
   Begin VB.TextBox txtPassword 
      Appearance      =   0  'Flat
      Height          =   300
      IMEMode         =   3  'DISABLE
      Left            =   1200
      PasswordChar    =   "*"
      TabIndex        =   5
      Top             =   1600
      Width           =   4400
   End
   Begin VB.TextBox txtDomain 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   1200
      TabIndex        =   4
      Top             =   1100
      Width           =   4400
   End
   Begin VB.TextBox txtUser 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   1200
      TabIndex        =   2
      Top             =   650
      Width           =   2175
   End
   Begin VB.TextBox txtTimeout 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   4550
      TabIndex        =   3
      Text            =   "10"
      Top             =   650
      Width           =   1050
   End
   Begin VB.TextBox txtHost 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   1200
      TabIndex        =   0
      Top             =   200
      Width           =   2580
   End
   Begin VB.TextBox txtPort 
      Appearance      =   0  'Flat
      Height          =   300
      Left            =   4550
      TabIndex        =   1
      Text            =   "3389"
      Top             =   200
      Width           =   1050
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000014&
      X1              =   360
      X2              =   5640
      Y1              =   3135
      Y2              =   3135
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   240
      X2              =   5640
      Y1              =   3120
      Y2              =   3120
   End
End
Attribute VB_Name = "frmConnect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Accepted     As Boolean
Private lblHost     As label
Private lblPort     As label
Private lblTimeout  As label
Private lblUser     As label
Private lblDomain   As label
Private lblPassword As label
Private lblSize     As label
Private lblX        As label
Private lblBpp      As label
' Speed and clipboard live on the Advanced form.  They are applied only when
' this dialog is accepted, so opening/cancelling Connect never changes the
' live session's clipboard behaviour.
Private mSpeed      As Long
Private mClipText   As Boolean
Private mClipBitmap As Boolean
Private mClipFiles  As Boolean

'================================================
' Form_Load
'================================================
Private Sub Form_Load()
    On Error GoTo Failed
    Accepted = False
    MakeLabel lblHost, "Host", 120, 250
    MakeLabel lblPort, "Port", 3950, 250, 550
    MakeLabel lblTimeout, "Timeout (s)", 3550, 700, 1000
    MakeLabel lblUser, "User", 120, 700
    MakeLabel lblDomain, "Domain", 120, 1150
    MakeLabel lblPassword, "Password", 120, 1650
    MakeLabel lblSize, "Size (px)", 120, 2150, 900
    MakeLabel lblX, "x", 2280, 2150, 200
    MakeLabel lblBpp, "Bit depth", 3700, 2150, 750
    cboBpp.AddItem "16"
    cboBpp.AddItem "24"
    cboBpp.AddItem "32"
    cboBpp.ListIndex = 0
    RefreshFields
    Exit Sub
Failed:
    LogFatal "frmConnect.Form_Load", Err.Number, Err.Description
End Sub

' Hidden forms are reused: every Show must mirror the current globals (an .rdp
' import can change them between two openings).

'================================================
' RefreshFields
'================================================
Public Sub RefreshFields()
    On Error Resume Next
    Accepted = False
    mSpeed = gConnType
    mClipText = gClipText
    mClipBitmap = gClipBitmap
    mClipFiles = gClipFiles
    If gPort <= 0 Or gPort > 65535 Then gPort = 3389
    If gConnectTimeout <= 0 Or gConnectTimeout > 600 Then gConnectTimeout = 10
    txtHost.text = gHost
    txtPort.text = CStr(gPort)
    txtTimeout.text = CStr(gConnectTimeout)
    txtUser.text = gUser
    txtDomain.text = gDomain
    txtPassword.text = gPassword
    txtWidth.text = CStr(gWidth)
    txtHeight.text = CStr(gHeight)
    SelectBpp gBpp
    chkFullScreen.value = BoolBit(gFullScreen)
    chkDynResize.value = BoolBit(gResizeRemote)
End Sub

'================================================
' MakeLabel
'================================================
Private Sub MakeLabel(ByRef target As label, ByVal text As String, ByVal x As Long, ByVal y As Long, Optional ByVal width As Long = 1000)
    Set target = Controls.Add("VB.Label", LabelControlName(text), Me)
    target.Caption = text
    target.left = x
    target.top = y
    target.width = width
    target.height = 255
    target.visible = True
End Sub

' A control name must be alphanumeric: deriving it from the caption directly
' turned "Timeout (s)" into "lblTimeout(s)", which raises 50132 "Not a legal
' object name" while the form loads - and then every label after that one, the
' bit-depth list and the saved values were skipped too.

'================================================
' LabelControlName
'================================================
Private Function LabelControlName(ByVal text As String) As String
    Dim i   As Long
    Dim ch  As String
    Dim out As String
    For i = 1 To Len(text)
        ch = mid$(text, i, 1)
        If (ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Then
            out = out & ch
        End If
    Next i
    LabelControlName = "lbl" & out
End Function

'================================================
' SelectBpp
'================================================
Private Sub SelectBpp(ByVal value As Long)
    Dim i As Long
    For i = 0 To cboBpp.ListCount - 1
        If Val(cboBpp.List(i)) = value Then
            cboBpp.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

'================================================
' cmdAdvanced_Click
'================================================
Private Sub cmdAdvanced_Click()
    On Error GoTo Failed
    frmOptions.PrefSet = True
    frmOptions.PrefSpeed = mSpeed
    frmOptions.PrefClipText = mClipText
    frmOptions.PrefClipBitmap = mClipBitmap
    frmOptions.PrefClipFiles = mClipFiles
    frmOptions.RefreshFields
    frmOptions.Show vbModal, Me
    If frmOptions.Accepted Then
        mSpeed = frmOptions.PendingSpeed
        mClipText = frmOptions.PendingClipText
        mClipBitmap = frmOptions.PendingClipBitmap
        mClipFiles = frmOptions.PendingClipFiles
    End If
    Exit Sub
Failed:
    LogFatal "frmConnect.cmdAdvanced_Click", Err.Number, Err.Description
End Sub

'================================================
' cmdOk_Click
'================================================
Private Sub cmdOk_Click()
    Dim portValue  As Long
    Dim inlinePort As Boolean
    On Error GoTo Failed
    If Len(Trim$(txtHost.text)) = 0 Then
        MsgBox "Host is required.", vbExclamation, "Connect"
        txtHost.SetFocus
        Exit Sub
    End If
    ' "host:port" typed in the host box wins; otherwise the Port field does.
    inlinePort = (InStr(txtHost.text, ":") > 0)
    ParseEndpoint txtHost.text
    If Len(gHost) = 0 Then
        MsgBox "Host is required.", vbExclamation, "Connect"
        txtHost.SetFocus
        Exit Sub
    End If
    If Not inlinePort Then
        If Not IsNumeric(txtPort.text) Then
            MsgBox "Port must be a number.", vbExclamation, "Connect"
            txtPort.SetFocus
            Exit Sub
        End If
        portValue = CLng(Val(txtPort.text))
        If portValue < 1 Or portValue > 65535 Then
            MsgBox "Port must be between 1 and 65535.", vbExclamation, "Connect"
            txtPort.SetFocus
            Exit Sub
        End If
        gPort = portValue
    End If
    If Not IsNumeric(txtTimeout.text) Then
        MsgBox "Timeout must be a number of seconds.", vbExclamation, "Connect"
        txtTimeout.SetFocus
        Exit Sub
    End If
    gConnectTimeout = CLng(Val(txtTimeout.text))
    If gConnectTimeout < 1 Or gConnectTimeout > 600 Then
        MsgBox "Timeout must be between 1 and 600 seconds.", vbExclamation, "Connect"
        txtTimeout.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(txtWidth.text) Or Not IsNumeric(txtHeight.text) Then
        MsgBox "Width and height must be numbers.", vbExclamation, "Connect"
        Exit Sub
    End If
    gUser = Trim$(txtUser.text)
    gDomain = Trim$(txtDomain.text)
    gPassword = txtPassword.text
    gWidth = CLng(txtWidth.text)
    gHeight = CLng(txtHeight.text)
    If gWidth < 640 Then gWidth = 640
    If gHeight < 480 Then gHeight = 480
    gBpp = CLng(Val(cboBpp.text))
    If gBpp <> 16 And gBpp <> 24 And gBpp <> 32 Then gBpp = 32
    gClipText = mClipText
    gClipBitmap = mClipBitmap
    gClipFiles = mClipFiles
    gConnType = mSpeed
    gFullScreen = (chkFullScreen.value = 1)
    gResizeRemote = (chkDynResize.value = 1)
    Accepted = True
    txtHost.text = gHost
    txtPort.text = CStr(gPort)
    txtTimeout.text = CStr(gConnectTimeout)
    Hide
    Exit Sub
Failed:
    LogFatal "frmConnect.cmdOK_Click", Err.Number, Err.Description
End Sub

'================================================
' cmdCancel_Click
'================================================
Private Sub cmdCancel_Click()
    Accepted = False
    Hide
End Sub
