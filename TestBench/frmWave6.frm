VERSION 5.00
Begin VB.Form frmWave6 
   Caption         =   "Wave 6 Controls Test Form"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9200
   LinkTopic       =   "Form1"
   ScaleHeight     =   6600
   ScaleWidth      =   9200
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ImageList ImageList1 
      Left            =   8400
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   16
      ImageHeight     =   16
   End
   Begin TestBench.ImageCombo ImageCombo1 
      Height          =   330
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Text            =   "ImageCombo1"
   End
   Begin TestBench.ImageCombo ImageComboSimple 
      Height          =   1695
      Left            =   3000
      TabIndex        =   1
      Top             =   120
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   2990
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Style           =   1
      Text            =   "ImageComboSimple"
   End
   Begin TestBench.ImageCombo ImageComboList 
      Height          =   330
      Left            =   5880
      TabIndex        =   2
      Top             =   120
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Style           =   2
   End
   Begin TestBench.TabStrip TabStrip1 
      Height          =   2055
      Left            =   120
      TabIndex        =   3
      Top             =   2160
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   3625
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin TestBench.TabStrip TabStripBtn 
      Height          =   2055
      Left            =   4680
      TabIndex        =   4
      Top             =   2160
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   3625
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Style           =   1
      MultiSelect     =   -1  'True
      ShowTips        =   -1  'True
   End
End
Attribute VB_Name = "frmWave6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public ImcClickCount As Long
Public ImcChangeCount As Long
Public TbsBeforeClickCount As Long
Public TbsClickCount As Long
Public TbsCancelNext As Boolean
Public TbsLastTabKey As String
Public TbsDrawCount As Long

Private Sub ImageCombo1_Click()
    ImcClickCount = ImcClickCount + 1
End Sub

Private Sub ImageCombo1_Change()
    ImcChangeCount = ImcChangeCount + 1
End Sub

Private Sub TabStrip1_TabBeforeClick(ByVal TabItem As TbsTab, ByRef Cancel As Boolean)
    TbsBeforeClickCount = TbsBeforeClickCount + 1
    If TbsCancelNext Then Cancel = True
End Sub

Private Sub TabStrip1_TabClick(ByVal TabItem As TbsTab)
    TbsClickCount = TbsClickCount + 1
    TbsLastTabKey = TabItem.Key
End Sub

Private Sub TabStrip1_ItemDraw(ByVal TabItem As TbsTab, ByVal ItemAction As Long, ByVal ItemState As Long, ByVal hDC As Long, ByVal Left As Long, ByVal Top As Long, ByVal Right As Long, ByVal Bottom As Long)
    TbsDrawCount = TbsDrawCount + 1
End Sub
