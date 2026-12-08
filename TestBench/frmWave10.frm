VERSION 5.00
Begin VB.Form frmWave10 
   Caption         =   "Wave 10 Control Test Form (ToolBar)"
   ClientHeight    =   5600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   5600
   ScaleWidth      =   9600
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ImageList ImageList1 
      Left            =   8640
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   16
      ImageHeight     =   16
   End
   Begin TestBench.ImageList ImageList2 
      Left            =   8640
      Top             =   840
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   16
      ImageHeight     =   16
   End
   Begin TestBench.ImageList ImageListBig 
      Left            =   8640
      Top             =   1560
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   32
      ImageHeight     =   32
   End
   Begin TestBench.ToolBar ToolBar1 
      Align           =   0  'None
      Height          =   540
      Left            =   120
      Top             =   120
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   953
      MouseTrack      =   -1  'True
      ShowTips        =   -1  'True
      Style           =   1
   End
   Begin TestBench.ToolBar ToolBarVert 
      Align           =   0  'None
      Height          =   3600
      Left            =   120
      Top             =   1200
      Width           =   540
      _ExtentX        =   953
      _ExtentY        =   6350
      Orientation     =   1
      Wrappable       =   0   'False
   End
End
Attribute VB_Name = "frmWave10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public TbrButtonClickCount As Long
Public TbrLastButtonKey As String
Public TbrButtonHotCount As Long
Public TbrLastHotButtonKey As String
Public TbrLastHotState As Boolean
Public TbrButtonDragCount As Long
Public TbrLastDragButtonKey As String
Public TbrBeginCustCount As Long
Public TbrEndCustCount As Long
Public TbrMouseEnterCount As Long
Public TbrMouseLeaveCount As Long

Private Sub ToolBar1_ButtonClick(ByVal Button As TbrButton)
    TbrButtonClickCount = TbrButtonClickCount + 1
    If Not Button Is Nothing Then TbrLastButtonKey = Button.Key
End Sub

Private Sub ToolBar1_ButtonHotChanged(ByVal Button As TbrButton, ByVal Hot As Boolean)
    TbrButtonHotCount = TbrButtonHotCount + 1
    If Not Button Is Nothing Then TbrLastHotButtonKey = Button.Key
    TbrLastHotState = Hot
End Sub

Private Sub ToolBar1_ButtonDrag(ByVal Button As TbrButton, ByVal MouseButton As Integer)
    TbrButtonDragCount = TbrButtonDragCount + 1
    If Not Button Is Nothing Then TbrLastDragButtonKey = Button.Key
End Sub

Private Sub ToolBar1_BeginCustomization()
    TbrBeginCustCount = TbrBeginCustCount + 1
End Sub

Private Sub ToolBar1_EndCustomization()
    TbrEndCustCount = TbrEndCustCount + 1
End Sub

Private Sub ToolBar1_MouseEnter()
    TbrMouseEnterCount = TbrMouseEnterCount + 1
End Sub

Private Sub ToolBar1_MouseLeave()
    TbrMouseLeaveCount = TbrMouseLeaveCount + 1
End Sub
