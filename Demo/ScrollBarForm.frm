VERSION 5.00
Begin VB.Form ScrollBarForm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ScrollBar Demo (32-Bit Long)"
   ClientHeight    =   3465
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6315
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3465
   ScaleWidth      =   6315
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkVisualStyles 
      Caption         =   "VisualStyles"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   2400
      Value           =   1  'Checked
      Width           =   1575
   End
   Begin VB.CheckBox chkEnabled 
      Caption         =   "Enabled"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   2040
      Value           =   1  'Checked
      Width           =   1575
   End
   Begin VB.CheckBox chkMouseWheel 
      Caption         =   "MouseWheel"
      Height          =   255
      Left            =   2160
      TabIndex        =   5
      Top             =   2400
      Value           =   1  'Checked
      Width           =   1695
   End
   Begin VB.CheckBox chkDisableNoScroll 
      Caption         =   "DisableNoScroll"
      Height          =   255
      Left            =   2160
      TabIndex        =   4
      Top             =   2040
      Width           =   1695
   End
   Begin VB.CheckBox chkLiveScroll 
      Caption         =   "LiveScroll"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Value           =   1  'Checked
      Width           =   1575
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   4440
      TabIndex        =   2
      Top             =   2880
      Width           =   1575
   End
   Begin ComCtlsDemo.ScrollBar ScrollBarH 
      Height          =   315
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   556
   End
   Begin ComCtlsDemo.ScrollBar ScrollBarV 
      Height          =   2415
      Left            =   5640
      TabIndex        =   1
      Top             =   240
      Width           =   315
      _ExtentX        =   556
      _ExtentY        =   4260
      Orientation     =   1
   End
   Begin VB.Label lblVertInfo 
      Caption         =   "Vertical Value: 0"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   1200
      Width           =   5175
   End
   Begin VB.Label lblHorzInfo 
      Caption         =   "Horizontal Value: 0"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   900
      Width           =   5175
   End
   Begin VB.Label lblTitle 
      Caption         =   "32-Bit Range Demo (Horizontal: 0..1,000,000 | Vertical: -500,000..500,000)"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   180
      Width           =   5295
   End
End
Attribute VB_Name = "ScrollBarForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_HorzScrolls As Long
Private m_HorzChanges As Long
Private m_VertScrolls As Long
Private m_VertChanges As Long

Private Sub Form_Load()
Call SetupVisualStylesFixes(Me)
ScrollBarH.SetRange 0&, 1000000&, 50000&
ScrollBarH.SmallChange = 1000&
ScrollBarH.LargeChange = 50000&
ScrollBarH.Value = 250000&
ScrollBarV.SetRange -500000&, 500000&, 25000&
ScrollBarV.SmallChange = 500&
ScrollBarV.LargeChange = 25000&
ScrollBarV.Value = 0&
m_HorzScrolls = 0
m_HorzChanges = 0
m_VertScrolls = 0
m_VertChanges = 0
Call UpdateStatus
End Sub

Private Sub UpdateStatus()
lblHorzInfo.Caption = "Horizontal Value: " & Format$(ScrollBarH.Value, "#,##0") & _
    " / " & Format$(ScrollBarH.MaxScrollValue, "#,##0") & _
    "  (Scroll=" & m_HorzScrolls & ", Change=" & m_HorzChanges & ")"
lblVertInfo.Caption = "Vertical Value: " & Format$(ScrollBarV.Value, "#,##0") & _
    " / " & Format$(ScrollBarV.MaxScrollValue, "#,##0") & _
    "  (Scroll=" & m_VertScrolls & ", Change=" & m_VertChanges & ")"
End Sub

Private Sub ScrollBarH_Scroll()
m_HorzScrolls = m_HorzScrolls + 1
Call UpdateStatus
End Sub

Private Sub ScrollBarH_Change()
m_HorzChanges = m_HorzChanges + 1
Call UpdateStatus
End Sub

Private Sub ScrollBarV_Scroll()
m_VertScrolls = m_VertScrolls + 1
Call UpdateStatus
End Sub

Private Sub ScrollBarV_Change()
m_VertChanges = m_VertChanges + 1
Call UpdateStatus
End Sub

Private Sub chkLiveScroll_Click()
Dim EnabledVal As Boolean
EnabledVal = CBool(chkLiveScroll.Value = vbChecked)
ScrollBarH.LiveScroll = EnabledVal
ScrollBarV.LiveScroll = EnabledVal
End Sub

Private Sub chkDisableNoScroll_Click()
Dim ValBool As Boolean
ValBool = CBool(chkDisableNoScroll.Value = vbChecked)
ScrollBarH.DisableNoScroll = ValBool
ScrollBarV.DisableNoScroll = ValBool
End Sub

Private Sub chkMouseWheel_Click()
Dim ValBool As Boolean
ValBool = CBool(chkMouseWheel.Value = vbChecked)
ScrollBarH.MouseWheel = ValBool
ScrollBarV.MouseWheel = ValBool
End Sub

Private Sub chkEnabled_Click()
Dim ValBool As Boolean
ValBool = CBool(chkEnabled.Value = vbChecked)
ScrollBarH.Enabled = ValBool
ScrollBarV.Enabled = ValBool
End Sub

Private Sub chkVisualStyles_Click()
Dim ValBool As Boolean
ValBool = CBool(chkVisualStyles.Value = vbChecked)
ScrollBarH.VisualStyles = ValBool
ScrollBarV.VisualStyles = ValBool
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub
