VERSION 5.00
Begin VB.Form frmWave7 
   Caption         =   "Wave 7 Controls Test Form"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9200
   LinkTopic       =   "Form1"
   ScaleHeight     =   6600
   ScaleWidth      =   9200
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.RichTextBox RichTextBox1 
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   5106
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      HideSelection   =   0   'False
      MultiLine       =   -1  'True
      ScrollBars      =   3
      Text            =   ""
      TextRTF         =   ""
   End
   Begin TestBench.RichTextBox RichTextBoxPlain 
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   3120
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   3836
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MultiLine       =   -1  'True
      ScrollBars      =   2
      TextMode        =   1
      Text            =   ""
      TextRTF         =   ""
   End
   Begin TestBench.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      Top             =   6225
      Width           =   9200
      _ExtentX        =   16228
      _ExtentY        =   661
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowTips        =   -1  'True
      DoubleBuffer    =   -1  'True
   End
End
Attribute VB_Name = "frmWave7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SbrStyleChangeCount As Long
Public RtbChangeCount As Long
Public RtbSelChangeCount As Long
Public RtbKeyDownCount As Long
Public RtbKeyUpCount As Long
Public RtbReenterMode As Boolean
Public RtbReenterTextLen As Long
Public RtbReenterRtfLen As Long
Public RtbAllowProtected As Boolean
Public RtbProtectedEventCount As Long

Private Sub StatusBar1_StyleChange()
    SbrStyleChangeCount = SbrStyleChangeCount + 1
End Sub

Private Sub RichTextBox1_Change()
    RtbChangeCount = RtbChangeCount + 1
    If RtbReenterMode = True Then
        RtbReenterTextLen = Len(RichTextBox1.Text)
        RtbReenterRtfLen = Len(RichTextBox1.TextRTF)
        RichTextBox1.SelStart = Len(RichTextBox1.Text)
    End If
End Sub

Private Sub RichTextBox1_SelChange(ByVal SelType As Integer, ByVal SelStart As Long, ByVal SelEnd As Long)
    RtbSelChangeCount = RtbSelChangeCount + 1
End Sub

Private Sub RichTextBox1_KeyDown(KeyCode As Integer, Shift As Integer)
    RtbKeyDownCount = RtbKeyDownCount + 1
End Sub

Private Sub RichTextBox1_KeyUp(KeyCode As Integer, Shift As Integer)
    RtbKeyUpCount = RtbKeyUpCount + 1
End Sub

Private Sub RichTextBox1_ModifyProtected(Allow As Boolean, ByVal SelStart As Long, ByVal SelEnd As Long)
    RtbProtectedEventCount = RtbProtectedEventCount + 1
    Allow = RtbAllowProtected
End Sub
