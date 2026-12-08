VERSION 5.00
Begin VB.Form frmWave9 
   Caption         =   "Wave 9 Controls Test Form"
   ClientHeight    =   5600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   5600
   ScaleWidth      =   9600
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOutside 
      Caption         =   "Outside"
      Height          =   315
      Left            =   7920
      TabIndex        =   6
      Top             =   4920
      Width           =   1455
   End
   Begin TestBench.ImageList ImageList1 
      Left            =   8640
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   16
      ImageHeight     =   16
   End
   Begin TestBench.CoolBar CoolBar1 
      Height          =   975
      Left            =   120
      Top             =   120
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   1720
      MouseTrack      =   -1  'True
      ShowTips        =   -1  'True
      Begin VB.CommandButton cmdChild1 
         Caption         =   "Band Child 1"
         Height          =   315
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtChild2 
         Height          =   315
         Left            =   1800
         TabIndex        =   2
         Text            =   "Band Child 2"
         Top             =   240
         Width           =   1815
      End
      Begin VB.ComboBox cboChild3 
         Height          =   315
         Left            =   3720
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   240
         Width           =   1695
      End
   End
   Begin TestBench.CoolBar CoolBarVert 
      Height          =   3495
      Left            =   120
      Top             =   1320
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   6165
      Orientation     =   1
      Begin VB.CommandButton cmdVertChild1 
         Caption         =   "Vert1"
         Height          =   315
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmWave9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CbrResizeCount As Long
Public CbrHeightChangedCount As Long
Public CbrLastNewHeight As Single
Public CbrVertHeightChangedCount As Long
Public CbrVertLastNewHeight As Single
Public CbrMinMaxCount As Long
Public CbrCancelMinMax As Boolean
Public CbrChevronCount As Long
Public CbrLastChevronKey As String
Public CbrLayoutChangedCount As Long

Private Sub CoolBar1_Resize()
    CbrResizeCount = CbrResizeCount + 1
End Sub

Private Sub CoolBar1_HeightChanged(ByVal NewHeight As Single)
    CbrHeightChangedCount = CbrHeightChangedCount + 1
    CbrLastNewHeight = NewHeight
End Sub

Private Sub CoolBarVert_HeightChanged(ByVal NewHeight As Single)
    CbrVertHeightChangedCount = CbrVertHeightChangedCount + 1
    CbrVertLastNewHeight = NewHeight
End Sub

Private Sub CoolBar1_MinMax(Cancel As Boolean)
    CbrMinMaxCount = CbrMinMaxCount + 1
    If CbrCancelMinMax Then Cancel = True
End Sub

Private Sub CoolBar1_BandChevronPushed(ByVal Band As CbrBand, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single)
    CbrChevronCount = CbrChevronCount + 1
    If Not Band Is Nothing Then CbrLastChevronKey = Band.Key
End Sub

Private Sub CoolBar1_LayoutChanged()
    CbrLayoutChangedCount = CbrLayoutChangedCount + 1
End Sub
