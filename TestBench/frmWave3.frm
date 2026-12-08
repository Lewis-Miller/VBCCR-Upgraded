VERSION 5.00
Begin VB.Form frmWave3 
   Caption         =   "Wave 3 Controls Test Form"
   ClientHeight    =   6480
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8280
   LinkTopic       =   "Form1"
   ScaleHeight     =   6480
   ScaleWidth      =   8280
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtBuddy 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   1935
   End
   Begin TestBench.UpDown UpDown1 
      Height          =   375
      Left            =   2160
      Top             =   120
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   661
   End
   Begin TestBench.IPAddress IPAddress1 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   661
   End
   Begin TestBench.SpinBox SpinBox1 
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   661
   End
   Begin TestBench.TextBoxW TextBoxW1 
      Height          =   1215
      Left            =   120
      TabIndex        =   3
      Top             =   1920
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   2143
   End
   Begin TestBench.LinkLabel LinkLabel1 
      Height          =   735
      Left            =   120
      TabIndex        =   4
      Top             =   3360
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   1296
      Caption         =   "<A>LinkLabel1</A>"
   End
End
Attribute VB_Name = "frmWave3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public UdnChanges As Long
Public UdnBeforeChanges As Long
Public UdnUpClicks As Long
Public UdnDownClicks As Long
Public UdnDeltaMode As Long
Public IpaChanges As Long
Public IpaSelChanges As Long
Public SpbChanges As Long
Public SpbTextChanges As Long
Public TxtChanges As Long
Public LlbLinkActivates As Long
Public LlbLastLinkURL As String

Private Sub UpDown1_BeforeChange(ByVal Value As Long, ByRef Delta As Long)
    UdnBeforeChanges = UdnBeforeChanges + 1
    If UdnDeltaMode = 1 Then
        Delta = 2
    ElseIf UdnDeltaMode = 2 Then
        Delta = 0
    End If
End Sub

Private Sub UpDown1_Change()
    UdnChanges = UdnChanges + 1
End Sub

Private Sub UpDown1_UpClick()
    UdnUpClicks = UdnUpClicks + 1
End Sub

Private Sub UpDown1_DownClick()
    UdnDownClicks = UdnDownClicks + 1
End Sub

Private Sub IPAddress1_Change()
    IpaChanges = IpaChanges + 1
End Sub

Private Sub IPAddress1_SelChange()
    IpaSelChanges = IpaSelChanges + 1
End Sub

Private Sub SpinBox1_Change()
    SpbChanges = SpbChanges + 1
End Sub

Private Sub SpinBox1_TextChange()
    SpbTextChanges = SpbTextChanges + 1
End Sub

Private Sub TextBoxW1_Change()
    TxtChanges = TxtChanges + 1
End Sub

Private Sub LinkLabel1_LinkActivate(ByVal Link As LlbLink, ByVal Reason As LlbLinkActivateReasonConstants)
    LlbLinkActivates = LlbLinkActivates + 1
    If Not Link Is Nothing Then LlbLastLinkURL = Link.URL
End Sub
