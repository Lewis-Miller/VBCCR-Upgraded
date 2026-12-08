VERSION 5.00
Begin VB.Form frmWave2 
   Caption         =   "Wave 2 Controls Test Form"
   ClientHeight    =   6120
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7860
   LinkTopic       =   "Form1"
   ScaleHeight     =   6120
   ScaleWidth      =   7860
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ImageList ImageList1 
      Left            =   6960
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
   End
   Begin TestBench.CommandLink CommandLink1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   1720
      Caption         =   "CommandLink1"
      Hint            =   "Sample Hint"
   End
   Begin TestBench.ProgressBar ProgressBar1 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   1200
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   661
   End
   Begin TestBench.CommandButtonW CommandButtonW1 
      Height          =   615
      Left            =   120
      TabIndex        =   2
      Top             =   1800
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   1085
      Caption         =   "CommandButtonW1"
   End
   Begin TestBench.CheckBoxW CheckBoxW1 
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   2640
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   873
      Caption         =   "CheckBoxW1"
   End
   Begin TestBench.OptionButtonW OptionButtonW1 
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   3360
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   873
      Caption         =   "OptionButtonW1"
   End
   Begin TestBench.OptionButtonW OptionButtonW2 
      Height          =   495
      Left            =   2760
      TabIndex        =   5
      Top             =   3360
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   873
      Caption         =   "OptionButtonW2"
   End
End
Attribute VB_Name = "frmWave2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CmdLinkClicks As Long
Public CmdBtnClicks As Long
Public ChkClicks As Long
Public Opt1Clicks As Long
Public Opt2Clicks As Long
Public PrbChanges As Long

Private Sub CommandLink1_Click()
    CmdLinkClicks = CmdLinkClicks + 1
End Sub

Private Sub CommandButtonW1_Click()
    CmdBtnClicks = CmdBtnClicks + 1
End Sub

Private Sub CheckBoxW1_Click()
    ChkClicks = ChkClicks + 1
End Sub

Private Sub OptionButtonW1_Click()
    Opt1Clicks = Opt1Clicks + 1
End Sub

Private Sub OptionButtonW2_Click()
    Opt2Clicks = Opt2Clicks + 1
End Sub

Private Sub ProgressBar1_Change()
    PrbChanges = PrbChanges + 1
End Sub
