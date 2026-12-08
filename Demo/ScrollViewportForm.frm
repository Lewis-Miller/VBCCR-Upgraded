VERSION 5.00
Begin VB.Form ScrollViewportForm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ScrollViewport Demo (32-Bit Container)"
   ClientHeight    =   5220
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7440
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5220
   ScaleWidth      =   7440
   StartUpPosition =   1  'CenterOwner
   Begin ComCtlsDemo.ScrollViewport svpDemo 
      Height          =   3855
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   6800
      AutoSizeContent =   -1  'True
      PaddingBottom   =   12
      PaddingLeft     =   12
      PaddingRight    =   12
      PaddingTop      =   12
      Begin ComCtlsDemo.CommandButtonW cmdBottomAction 
         Height          =   420
         Left            =   180
         TabIndex        =   7
         Top             =   6960
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   741
         Caption         =   "Bottom Reveal Button"
      End
      Begin ComCtlsDemo.CommandButtonW cmdRightAction 
         Height          =   375
         Left            =   6120
         TabIndex        =   6
         Top             =   540
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         Caption         =   "Far Right Button"
      End
      Begin ComCtlsDemo.FrameW fraOptions 
         Height          =   1815
         Left            =   180
         TabIndex        =   3
         Top             =   4680
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   3201
         Caption         =   "Nested Option Group"
         Begin ComCtlsDemo.OptionButtonW optModeB 
            Height          =   315
            Left            =   240
            TabIndex        =   5
            Top             =   960
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   556
            Caption         =   "Option B (Compact Mode)"
         End
         Begin ComCtlsDemo.OptionButtonW optModeA 
            Height          =   315
            Left            =   240
            TabIndex        =   4
            Top             =   480
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   556
            Caption         =   "Option A (Standard Mode)"
            Value           =   -1  'True
         End
      End
      Begin ComCtlsDemo.CheckBoxW chkSample2 
         Height          =   315
         Left            =   180
         TabIndex        =   2
         Top             =   4080
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   556
         Caption         =   "Include extended content section"
         Value           =   1
      End
      Begin ComCtlsDemo.TextBoxW txtNotes 
         Height          =   1335
         Left            =   180
         TabIndex        =   1
         Top             =   2400
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   2355
         MultiLine       =   -1  'True
         ScrollBars      =   2
         Text            =   "ScrollViewport hosts VBCCR and intrinsic controls with 32-bit pixel range, wheel scrolling, and AutoScrollIntoView."
      End
      Begin ComCtlsDemo.TextBoxW txtName 
         Height          =   315
         Left            =   180
         TabIndex        =   0
         Top             =   540
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         Text            =   "Viewport Item #1"
      End
      Begin ComCtlsDemo.LabelW lblField1 
         Height          =   255
         Left            =   180
         Top             =   180
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   450
         Caption         =   "Primary Input (Horizontal + Vertical):"
      End
      Begin ComCtlsDemo.LabelW lblField2 
         Height          =   255
         Left            =   180
         Top             =   2040
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   450
         Caption         =   "Notes (Windowless LabelW):"
      End
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   5040
      TabIndex        =   17
      Top             =   4620
      Width           =   2175
   End
   Begin VB.CommandButton cmdRevealBottom 
      Caption         =   "Reveal Bottom Button"
      Height          =   345
      Left            =   5040
      TabIndex        =   16
      Top             =   4080
      Width           =   2175
   End
   Begin VB.CommandButton cmdScrollBottom 
      Caption         =   "Bottom"
      Height          =   345
      Left            =   6180
      TabIndex        =   15
      Top             =   3600
      Width           =   1035
   End
   Begin VB.CommandButton cmdScrollTop 
      Caption         =   "Top"
      Height          =   345
      Left            =   5040
      TabIndex        =   14
      Top             =   3600
      Width           =   1035
   End
   Begin VB.CheckBox chkVisualStyles 
      Caption         =   "VisualStyles"
      Height          =   255
      Left            =   5040
      TabIndex        =   13
      Top             =   3180
      Value           =   1  'Checked
      Width           =   2175
   End
   Begin VB.CheckBox chkAutoScrollIntoView 
      Caption         =   "AutoScrollIntoView"
      Height          =   255
      Left            =   5040
      TabIndex        =   12
      Top             =   2820
      Value           =   1  'Checked
      Width           =   2175
   End
   Begin VB.CheckBox chkMouseWheel 
      Caption         =   "MouseWheel"
      Height          =   255
      Left            =   5040
      TabIndex        =   11
      Top             =   2460
      Value           =   1  'Checked
      Width           =   2175
   End
   Begin VB.CheckBox chkLiveScroll 
      Caption         =   "LiveScroll"
      Height          =   255
      Left            =   5040
      TabIndex        =   10
      Top             =   2100
      Value           =   1  'Checked
      Width           =   2175
   End
   Begin VB.CheckBox chkAutoSizeContent 
      Caption         =   "AutoSizeContent"
      Height          =   255
      Left            =   5040
      TabIndex        =   9
      Top             =   1740
      Value           =   1  'Checked
      Width           =   2175
   End
   Begin VB.ComboBox cboBorderStyle 
      Height          =   315
      Left            =   5040
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1260
      Width           =   2175
   End
   Begin VB.ComboBox cboScrollBars 
      Height          =   315
      Left            =   5040
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   540
      Width           =   2175
   End
   Begin VB.Label lblStatus 
      Caption         =   "Scroll: 0, 0 | Max: 0, 0"
      Height          =   795
      Left            =   180
      TabIndex        =   19
      Top             =   4200
      Width           =   4575
   End
   Begin VB.Label lblBorderStyle 
      Caption         =   "BorderStyle:"
      Height          =   225
      Left            =   5040
      TabIndex        =   18
      Top             =   1020
      Width           =   2175
   End
   Begin VB.Label lblScrollBars 
      Caption         =   "ScrollBars:"
      Height          =   225
      Left            =   5040
      TabIndex        =   16
      Top             =   300
      Width           =   2175
   End
End
Attribute VB_Name = "ScrollViewportForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_ScrollEvents As Long
Private m_ChangeEvents As Long
Private m_Loading As Boolean

Private Sub UpdateStatus()
    lblStatus.Caption = "Scroll: (" & CStr(svpDemo.ScrollX) & ", " & CStr(svpDemo.ScrollY) & _
        ") | Max: (" & CStr(svpDemo.MaxScrollX) & ", " & CStr(svpDemo.MaxScrollY) & ")" & vbCrLf & _
        "Virtual: " & CStr(svpDemo.VirtualWidth) & " x " & CStr(svpDemo.VirtualHeight) & _
        " | Client: " & CStr(svpDemo.ClientWidth) & " x " & CStr(svpDemo.ClientHeight) & _
        " | Events S/C: " & CStr(m_ScrollEvents) & "/" & CStr(m_ChangeEvents)
End Sub

Private Sub Form_Load()
    Call SetupVisualStylesFixes(Me)
    m_Loading = True
    With cboScrollBars
        .AddItem "0 - None": .ItemData(.NewIndex) = 0
        .AddItem "1 - Horizontal": .ItemData(.NewIndex) = 1
        .AddItem "2 - Vertical": .ItemData(.NewIndex) = 2
        .AddItem "3 - Both": .ItemData(.NewIndex) = 3
        .AddItem "4 - Auto": .ItemData(.NewIndex) = 4
        .ListIndex = 4
    End With
    With cboBorderStyle
        .AddItem "0 - None": .ItemData(.NewIndex) = 0
        .AddItem "1 - Single": .ItemData(.NewIndex) = 1
        .AddItem "2 - Thin": .ItemData(.NewIndex) = 2
        .AddItem "3 - Sunken": .ItemData(.NewIndex) = 3
        .AddItem "4 - Raised": .ItemData(.NewIndex) = 4
        .ListIndex = 3
    End With
    m_Loading = False
    Call UpdateStatus
End Sub

Private Sub svpDemo_Scroll()
    m_ScrollEvents = m_ScrollEvents + 1
    Call UpdateStatus
End Sub

Private Sub svpDemo_Change()
    m_ChangeEvents = m_ChangeEvents + 1
    Call UpdateStatus
End Sub

Private Sub cboScrollBars_Click()
    If Not m_Loading And cboScrollBars.ListIndex > -1 Then
        svpDemo.ScrollBars = cboScrollBars.ItemData(cboScrollBars.ListIndex)
        Call UpdateStatus
    End If
End Sub

Private Sub cboBorderStyle_Click()
    If Not m_Loading And cboBorderStyle.ListIndex > -1 Then
        svpDemo.BorderStyle = cboBorderStyle.ItemData(cboBorderStyle.ListIndex)
        Call UpdateStatus
    End If
End Sub

Private Sub chkAutoSizeContent_Click()
    svpDemo.AutoSizeContent = CBool(chkAutoSizeContent.Value = vbChecked)
    Call UpdateStatus
End Sub

Private Sub chkLiveScroll_Click()
    svpDemo.LiveScroll = CBool(chkLiveScroll.Value = vbChecked)
End Sub

Private Sub chkMouseWheel_Click()
    svpDemo.MouseWheel = CBool(chkMouseWheel.Value = vbChecked)
End Sub

Private Sub chkAutoScrollIntoView_Click()
    svpDemo.AutoScrollIntoView = CBool(chkAutoScrollIntoView.Value = vbChecked)
End Sub

Private Sub chkVisualStyles_Click()
    svpDemo.VisualStyles = CBool(chkVisualStyles.Value = vbChecked)
    Call UpdateStatus
End Sub

Private Sub cmdScrollTop_Click()
    svpDemo.ScrollToTop
    Call UpdateStatus
End Sub

Private Sub cmdScrollBottom_Click()
    svpDemo.ScrollToBottom
    Call UpdateStatus
End Sub

Private Sub cmdRevealBottom_Click()
    svpDemo.ScrollControlIntoView cmdBottomAction, 12&
    Call UpdateStatus
End Sub

Private Sub cmdBottomAction_Click()
    MsgBox "Clicked Bottom Reveal Button at ScrollY=" & CStr(svpDemo.ScrollY), vbInformation + vbOKOnly, "ScrollViewport"
End Sub

Private Sub cmdRightAction_Click()
    MsgBox "Clicked Far Right Button at ScrollX=" & CStr(svpDemo.ScrollX), vbInformation + vbOKOnly, "ScrollViewport"
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
