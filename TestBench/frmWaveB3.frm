VERSION 5.00
Begin VB.Form frmWaveB3 
   Caption         =   "Wave B3 GDIPicture Test Form"
   ClientHeight    =   3480
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   3480
   ScaleWidth      =   7800
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.GDIPictureBox picMain 
      Height          =   2700
      Left            =   180
      Top             =   180
      Width           =   3600
      _ExtentX        =   6350
      _ExtentY        =   4763
      MouseTrack      =   -1  'True
   End
   Begin TestBench.FrameW fraHost 
      Height          =   2700
      Left            =   3960
      Top             =   180
      Width           =   3600
      _ExtentX        =   6350
      _ExtentY        =   4763
      BackColor       =   14733504
      Caption         =   "Tinted Host Frame"
      Begin TestBench.GDIPictureBox picTransparent 
         Height          =   1800
         Left            =   300
         Top             =   480
         Width           =   2850
         _ExtentX        =   5027
         _ExtentY        =   3175
         Transparent     =   -1  'True
      End
   End
End
Attribute VB_Name = "frmWaveB3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public PictureChangedCount As Long

Private Sub picMain_PictureChanged()
    PictureChangedCount = PictureChangedCount + 1
End Sub
