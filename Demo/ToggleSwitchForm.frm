VERSION 5.00
Begin VB.Form ToggleSwitchForm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ToggleSwitch Demo"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8880
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   7320
      TabIndex        =   17
      Top             =   6060
      Width           =   1335
   End
   Begin VB.CommandButton cmdProgrammaticToggle 
      Caption         =   "Toggle()"
      Height          =   375
      Left            =   5760
      TabIndex        =   16
      Top             =   6060
      Width           =   1455
   End
   Begin VB.TextBox txtEvents 
      Height          =   1815
      Left            =   240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   15
      Top             =   4080
      Width           =   4095
   End
   Begin VB.Frame fraOptions 
      Caption         =   "Interactive Preview Options"
      Height          =   3615
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4095
      Begin VB.CheckBox chkCancelNext 
         Caption         =   "Cancel next toggle (BeforeToggle)"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   3180
         Width           =   3495
      End
      Begin VB.ComboBox cboAccent 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1740
         Width           =   2295
      End
      Begin VB.CheckBox chkRightToLeft 
         Caption         =   "RightToLeft"
         Height          =   255
         Left            =   2040
         TabIndex        =   11
         Top             =   2820
         Width           =   1695
      End
      Begin VB.CheckBox chkAutoSize 
         Caption         =   "AutoSize"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   2820
         Width           =   1695
      End
      Begin VB.CheckBox chkEnabled 
         Caption         =   "Enabled"
         Height          =   255
         Left            =   2040
         TabIndex        =   9
         Top             =   2520
         Value           =   1  'Checked
         Width           =   1695
      End
      Begin VB.CheckBox chkLocked 
         Caption         =   "Locked"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   2520
         Width           =   1695
      End
      Begin VB.CheckBox chkTransparent 
         Caption         =   "Transparent"
         Height          =   255
         Left            =   2040
         TabIndex        =   7
         Top             =   2220
         Width           =   1695
      End
      Begin VB.CheckBox chkAnimated 
         Caption         =   "Animated"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   2220
         Value           =   1  'Checked
         Width           =   1695
      End
      Begin VB.ComboBox cboStyle 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1320
         Width           =   2295
      End
      Begin VB.ComboBox cboPlacement 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   900
         Width           =   2295
      End
      Begin ComCtlsDemo.ToggleSwitch tglPreview 
         Height          =   435
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "&Preview Toggle Feature (Alt+P)"
      End
      Begin VB.Label lblAccent 
         Caption         =   "OnColor Preset:"
         Height          =   240
         Left            =   240
         TabIndex        =   13
         Top             =   1785
         Width           =   1260
      End
      Begin VB.Label lblStyle 
         Caption         =   "Style:"
         Height          =   240
         Left            =   240
         TabIndex        =   5
         Top             =   1365
         Width           =   1260
      End
      Begin VB.Label lblPlacement 
         Caption         =   "TextPlacement:"
         Height          =   240
         Left            =   240
         TabIndex        =   3
         Top             =   945
         Width           =   1260
      End
   End
   Begin ComCtlsDemo.FrameW fraSettings 
      Height          =   5655
      Left            =   4560
      TabIndex        =   18
      Top             =   240
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   9975
      BackColor       =   15921906
      Caption         =   "Modern Settings Panel (All 4 Placements)"
      Begin ComCtlsDemo.ToggleSwitch tglWifi 
         Height          =   435
         Left            =   240
         TabIndex        =   19
         Top             =   480
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "Wi-Fi"
         OffCaption      =   "Wi-Fi (Disconnected)"
         OnCaption       =   "Wi-Fi (Connected)"
         TextPlacement   =   2
         Transparent     =   -1  'True
         Value           =   -1  'True
      End
      Begin ComCtlsDemo.ToggleSwitch tglBluetooth 
         Height          =   435
         Left            =   240
         TabIndex        =   20
         Top             =   1080
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "Bluetooth (TextBeforeSplit)"
         TextPlacement   =   2
         Transparent     =   -1  'True
      End
      Begin ComCtlsDemo.ToggleSwitch tglDarkMode 
         Height          =   435
         Left            =   240
         TabIndex        =   21
         Top             =   1680
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "Filled iOS Style (TextBeforeSplit)"
         OnColor         =   5617710
         Style           =   1
         TextPlacement   =   2
         Transparent     =   -1  'True
         Value           =   -1  'True
      End
      Begin ComCtlsDemo.ToggleSwitch tglAfterSplit 
         Height          =   435
         Left            =   240
         TabIndex        =   22
         Top             =   2400
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "TextAfterSplit (Right-Aligned)"
         TextPlacement   =   3
         Transparent     =   -1  'True
         Value           =   -1  'True
      End
      Begin ComCtlsDemo.ToggleSwitch tglBefore 
         Height          =   435
         Left            =   240
         TabIndex        =   23
         Top             =   3120
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "TextBefore (Inline):"
         TextPlacement   =   1
         Transparent     =   -1  'True
      End
      Begin ComCtlsDemo.ToggleSwitch tglAfter 
         Height          =   435
         Left            =   240
         TabIndex        =   24
         Top             =   3840
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   767
         Caption         =   "&Standard TextAfter (Alt+S)"
         TextPlacement   =   0
         Transparent     =   -1  'True
         Value           =   -1  'True
      End
      Begin VB.Label lblPanelStatus 
         BackStyle       =   0  'Transparent
         Caption         =   "Try Space, Left/Right arrows, or Alt+P / Alt+S mnemonics."
         Height          =   615
         Left            =   240
         TabIndex        =   25
         Top             =   4680
         Width           =   3615
      End
   End
End
Attribute VB_Name = "ToggleSwitchForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Init As Boolean

Private Sub Form_Load()
Call SetupVisualStylesFixes(Me)
m_Init = True
With cboPlacement
    .AddItem "0 - TextAfter (Switch Left)": .ItemData(.NewIndex) = TglTextAfter
    .AddItem "1 - TextBefore (Inline)": .ItemData(.NewIndex) = TglTextBefore
    .AddItem "2 - TextBeforeSplit (Row Split)": .ItemData(.NewIndex) = TglTextBeforeSplit
    .AddItem "3 - TextAfterSplit (Switch Left, Text Right)": .ItemData(.NewIndex) = TglTextAfterSplit
    .ListIndex = 0
End With
With cboStyle
    .AddItem "0 - Modern (Fluent)": .ItemData(.NewIndex) = TglStyleModern
    .AddItem "1 - Filled (iOS/Material)": .ItemData(.NewIndex) = TglStyleFilled
    .ListIndex = 0
End With
With cboAccent
    .AddItem "Fluent Blue": .ItemData(.NewIndex) = &HC06700
    .AddItem "Emerald Green": .ItemData(.NewIndex) = &H559E10
    .AddItem "Violet Purple": .ItemData(.NewIndex) = &HB4387A
    .AddItem "Crimson Red": .ItemData(.NewIndex) = &H2E2ED6
    .ListIndex = 0
End With
m_Init = False
Call LogEvent("Ready. Toggle tglPreview or click rows on the right.")
End Sub

Private Sub LogEvent(ByVal Msg As String)
txtEvents.Text = Msg & vbCrLf & txtEvents.Text
If Len(txtEvents.Text) > 4000 Then
    txtEvents.Text = Left$(txtEvents.Text, 4000)
End If
End Sub

Private Sub tglPreview_BeforeToggle(ByRef Cancel As Boolean)
If chkCancelNext.Value = vbChecked Then
    Cancel = True
    chkCancelNext.Value = vbUnchecked
    Call LogEvent("BeforeToggle -> CANCELED (Value stays " & CStr(tglPreview.Value) & ")")
Else
    Call LogEvent("BeforeToggle (current Value=" & CStr(tglPreview.Value) & ")")
End If
End Sub

Private Sub tglPreview_Change()
Call LogEvent("Change -> Value=" & CStr(tglPreview.Value))
End Sub

Private Sub tglPreview_Click()
Call LogEvent("Click -> Value=" & CStr(tglPreview.Value))
End Sub

Private Sub cboPlacement_Click()
If m_Init Then Exit Sub
If cboPlacement.ListIndex > -1 Then
    tglPreview.TextPlacement = cboPlacement.ItemData(cboPlacement.ListIndex)
End If
End Sub

Private Sub cboStyle_Click()
If m_Init Then Exit Sub
If cboStyle.ListIndex > -1 Then
    tglPreview.Style = cboStyle.ItemData(cboStyle.ListIndex)
End If
End Sub

Private Sub cboAccent_Click()
If m_Init Then Exit Sub
If cboAccent.ListIndex > -1 Then
    tglPreview.OnColor = cboAccent.ItemData(cboAccent.ListIndex)
End If
End Sub

Private Sub chkAnimated_Click()
tglPreview.Animated = CBool(chkAnimated.Value = vbChecked)
End Sub

Private Sub chkTransparent_Click()
tglPreview.Transparent = CBool(chkTransparent.Value = vbChecked)
End Sub

Private Sub chkLocked_Click()
tglPreview.Locked = CBool(chkLocked.Value = vbChecked)
End Sub

Private Sub chkEnabled_Click()
tglPreview.Enabled = CBool(chkEnabled.Value = vbChecked)
End Sub

Private Sub chkAutoSize_Click()
If chkAutoSize.Value = vbChecked Then
    tglPreview.AutoSize = True
Else
    tglPreview.AutoSize = False
    tglPreview.Move 240, 360, 3615, 435
End If
End Sub

Private Sub chkRightToLeft_Click()
tglPreview.RightToLeft = CBool(chkRightToLeft.Value = vbChecked)
End Sub

Private Sub cmdProgrammaticToggle_Click()
tglPreview.Toggle
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub
