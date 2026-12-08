VERSION 5.00
Begin VB.Form frmWave1 
   Caption         =   "Wave 1 Controls Test Form"
   ClientHeight    =   5820
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7860
   LinkTopic       =   "Form1"
   ScaleHeight     =   5820
   ScaleWidth      =   7860
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ImageList ImageList1 
      Left            =   6960
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
   End
   Begin TestBench.SysInfo SysInfo1 
      Left            =   6240
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
   End
   Begin TestBench.LabelW LabelW1 
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   873
      Caption         =   "LabelW Unicode"
   End
   Begin TestBench.Animation Animation1 
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1296
   End
   Begin TestBench.HotKey HotKey1 
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1560
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   661
   End
   Begin TestBench.FrameW FrameW1 
      Height          =   1455
      Left            =   120
      TabIndex        =   3
      Top             =   2040
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   2566
      Caption         =   "FrameW Unicode"
   End
   Begin TestBench.Pager Pager1 
      Height          =   1815
      Left            =   120
      TabIndex        =   4
      Top             =   3600
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   3201
   End
   Begin VB.PictureBox picBuddy 
      Height          =   4200
      Left            =   4080
      ScaleHeight     =   4140
      ScaleWidth      =   5940
      TabIndex        =   5
      Top             =   1200
      Width           =   6000
      Begin VB.CommandButton cmdBuddyInner 
         Caption         =   "Buddy Button"
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmWave1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LabelChangeCount As Long

Private Sub LabelW1_Change()
    LabelChangeCount = LabelChangeCount + 1
End Sub
