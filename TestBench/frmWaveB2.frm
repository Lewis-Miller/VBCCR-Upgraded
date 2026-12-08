VERSION 5.00
Begin VB.Form frmWaveB2 
   Caption         =   "Wave B2 ScrollViewport Test Form"
   ClientHeight    =   4320
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   9000
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ScrollViewport svpMain 
      Height          =   3600
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   6350
      AutoSizeContent =   -1  'True
      PaddingBottom   =   16
      PaddingRight    =   16
      Begin TestBench.ScrollBar scbInner 
         Height          =   315
         Left            =   240
         TabIndex        =   6
         Top             =   2400
         Width           =   2400
         _ExtentX        =   4233
         _ExtentY        =   556
      End
      Begin TestBench.CommandButtonW cmdFarBottom 
         Height          =   450
         Left            =   360
         TabIndex        =   5
         Top             =   7500
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   794
         Caption         =   "Far Bottom Button"
      End
      Begin TestBench.CommandButtonW cmdFarRight 
         Height          =   450
         Left            =   7500
         TabIndex        =   4
         Top             =   360
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   794
         Caption         =   "Far Right"
      End
      Begin TestBench.FrameW fraNested 
         Height          =   1200
         Left            =   360
         TabIndex        =   2
         Top             =   4800
         Width           =   3000
         _ExtentX        =   5292
         _ExtentY        =   2117
         Caption         =   "Nested Frame"
         Begin TestBench.TextBoxW txtNested 
            Height          =   315
            Left            =   240
            TabIndex        =   3
            Top             =   420
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            Text            =   "Nested Box"
         End
      End
      Begin TestBench.TextBoxW txtTopLeft 
         Height          =   315
         Left            =   180
         TabIndex        =   1
         Top             =   180
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Text            =   "Top Left"
      End
      Begin VB.Shape shpMarker 
         FillColor       =   &H00FF8000&
         FillStyle       =   0  'Solid
         Height          =   450
         Left            =   240
         Top             =   1200
         Width           =   450
      End
      Begin VB.Line linMarker 
         X1              =   240
         X2              =   1440
         Y1              =   1800
         Y2              =   2100
      End
      Begin TestBench.LabelW lblInside 
         Height          =   300
         Left            =   180
         Top             =   660
         Width           =   2400
         _ExtentX        =   4233
         _ExtentY        =   529
         Caption         =   "Windowless LabelW"
      End
   End
   Begin TestBench.ScrollViewport svpVirtual 
      Height          =   3600
      Left            =   5040
      TabIndex        =   7
      Top             =   240
      Width           =   3600
      _ExtentX        =   6350
      _ExtentY        =   6350
      ScrollBars      =   3
   End
   Begin TestBench.CommandButtonW cmdOutside 
      Height          =   300
      Left            =   5040
      TabIndex        =   8
      Top             =   3960
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   529
      Caption         =   "Outside"
   End
End
Attribute VB_Name = "frmWaveB2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public ScrollCount As Long
Public ChangeCount As Long
Public LastScrollX As Long
Public LastScrollY As Long
Public VirtScrollCount As Long
Public VirtChangeCount As Long
Public InnerChangeCount As Long
Public KeyDownCount As Long

Public Sub ResetCounters()
    ScrollCount = 0
    ChangeCount = 0
    LastScrollX = svpMain.ScrollX
    LastScrollY = svpMain.ScrollY
    VirtScrollCount = 0
    VirtChangeCount = 0
    InnerChangeCount = 0
    KeyDownCount = 0
End Sub

Private Sub svpMain_Scroll()
    ScrollCount = ScrollCount + 1
    LastScrollX = svpMain.ScrollX
    LastScrollY = svpMain.ScrollY
End Sub

Private Sub svpMain_Change()
    ChangeCount = ChangeCount + 1
    LastScrollX = svpMain.ScrollX
    LastScrollY = svpMain.ScrollY
End Sub

Private Sub svpMain_KeyDown(KeyCode As Integer, Shift As Integer)
    KeyDownCount = KeyDownCount + 1
End Sub

Private Sub svpVirtual_Scroll()
    VirtScrollCount = VirtScrollCount + 1
End Sub

Private Sub svpVirtual_Change()
    VirtChangeCount = VirtChangeCount + 1
End Sub

Private Sub scbInner_Change()
    InnerChangeCount = InnerChangeCount + 1
End Sub
