VERSION 5.00
Begin VB.Form frmWaveB1 
   Caption         =   "Wave B1 ScrollBar Test Form"
   ClientHeight    =   3405
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6600
   LinkTopic       =   "Form1"
   ScaleHeight     =   3405
   ScaleWidth      =   6600
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ScrollBar ScrollBar1 
      Height          =   315
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   556
   End
   Begin TestBench.ScrollBar ScrollBar2 
      Height          =   2415
      Left            =   5520
      TabIndex        =   1
      Top             =   240
      Width           =   315
      _ExtentX        =   556
      _ExtentY        =   4260
      Orientation     =   1
   End
End
Attribute VB_Name = "frmWaveB1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Scb1ScrollCount As Long
Public Scb1ChangeCount As Long
Public Scb1LastValue As Long
Public Scb1KeyDownCount As Long
Public Scb1MouseEnterCount As Long
Public Scb1MouseLeaveCount As Long
Public Scb2ScrollCount As Long
Public Scb2ChangeCount As Long
Public Scb2LastValue As Long

Private Sub ScrollBar1_Scroll()
    Scb1ScrollCount = Scb1ScrollCount + 1
    Scb1LastValue = ScrollBar1.Value
End Sub

Private Sub ScrollBar1_Change()
    Scb1ChangeCount = Scb1ChangeCount + 1
    Scb1LastValue = ScrollBar1.Value
End Sub

Private Sub ScrollBar1_KeyDown(KeyCode As Integer, Shift As Integer)
    Scb1KeyDownCount = Scb1KeyDownCount + 1
End Sub

Private Sub ScrollBar1_MouseEnter()
    Scb1MouseEnterCount = Scb1MouseEnterCount + 1
End Sub

Private Sub ScrollBar1_MouseLeave()
    Scb1MouseLeaveCount = Scb1MouseLeaveCount + 1
End Sub

Private Sub ScrollBar2_Scroll()
    Scb2ScrollCount = Scb2ScrollCount + 1
    Scb2LastValue = ScrollBar2.Value
End Sub

Private Sub ScrollBar2_Change()
    Scb2ChangeCount = Scb2ChangeCount + 1
    Scb2LastValue = ScrollBar2.Value
End Sub
