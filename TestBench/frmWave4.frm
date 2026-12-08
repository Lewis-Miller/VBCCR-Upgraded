VERSION 5.00
Begin VB.Form frmWave4 
   Caption         =   "Wave 4 Controls Test Form"
   ClientHeight    =   6840
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8640
   LinkTopic       =   "Form1"
   ScaleHeight     =   6840
   ScaleWidth      =   8640
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.MCIWnd MCIWnd1 
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   3201
   End
   Begin TestBench.Slider Slider1 
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   2160
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   1085
   End
   Begin TestBench.MonthView MonthView1 
      Height          =   2895
      Left            =   4440
      TabIndex        =   2
      Top             =   120
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   5106
   End
   Begin TestBench.DTPicker DTPicker1 
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   3000
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   661
   End
End
Attribute VB_Name = "frmWave4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SldChanges As Long
Public SldScrolls As Long
Public SldLongTip As Boolean
Public MvwSelChanges As Long
Public MvwGetDayBoldCount As Long
Public DtpChanges As Long
Public DtpFormatStringCount As Long
Public DtpFormatSizeCount As Long

Private Sub Slider1_Change()
    SldChanges = SldChanges + 1
End Sub

Private Sub Slider1_Scroll()
    SldScrolls = SldScrolls + 1
End Sub

Private Sub Slider1_ModifyTipText(ByRef Text As String)
    If SldLongTip Then
        Text = String$(110, "T")
    End If
End Sub

Private Sub MonthView1_SelChange(ByVal StartDate As Date, ByVal EndDate As Date)
    MvwSelChanges = MvwSelChanges + 1
End Sub

Private Sub MonthView1_GetDayBold(ByVal StartDate As Date, ByVal Count As Long, ByRef State() As Boolean)
    MvwGetDayBoldCount = MvwGetDayBoldCount + 1
    If Count >= 1 Then State(1) = True
End Sub

Private Sub DTPicker1_Change()
    DtpChanges = DtpChanges + 1
End Sub

Private Sub DTPicker1_FormatString(ByVal CallbackField As String, ByRef FormattedString As String)
    DtpFormatStringCount = DtpFormatStringCount + 1
    FormattedString = "CB"
End Sub

Private Sub DTPicker1_FormatSize(ByVal CallbackField As String, ByRef Size As Integer)
    DtpFormatSizeCount = DtpFormatSizeCount + 1
    Size = 4
End Sub
