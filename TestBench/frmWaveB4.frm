VERSION 5.00
Begin VB.Form frmWaveB4 
   Caption         =   "Wave B4 ToggleSwitch Test Form"
   ClientHeight    =   4320
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   7800
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ToggleSwitch tglMain 
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3360
      _ExtentX        =   5927
      _ExtentY        =   661
      Caption         =   "&Enable Feature"
   End
   Begin TestBench.ToggleSwitch tglBefore 
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   780
      Width           =   3360
      _ExtentX        =   5927
      _ExtentY        =   661
      Caption         =   "Label First"
      TextPlacement   =   1
   End
   Begin TestBench.ToggleSwitch tglBeforeSplit 
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   1320
      Width           =   3360
      _ExtentX        =   5927
      _ExtentY        =   661
      Caption         =   "Settings Row"
      TextPlacement   =   2
   End
   Begin TestBench.ToggleSwitch tglAfterSplit 
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   1860
      Width           =   3360
      _ExtentX        =   5927
      _ExtentY        =   661
      Caption         =   "Right Label"
      TextPlacement   =   3
   End
   Begin TestBench.FrameW fraHost 
      Height          =   1680
      Left            =   240
      Top             =   2400
      Width           =   4200
      _ExtentX        =   7408
      _ExtentY        =   2963
      BackColor       =   14733504
      Caption         =   "Tinted Host Frame"
      Begin TestBench.ToggleSwitch tglTransparent 
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   480
         Width           =   3600
         _ExtentX        =   6350
         _ExtentY        =   661
         BackColor       =   255
         Caption         =   "Transparent Toggle"
         TextPlacement   =   2
         Transparent     =   -1  'True
      End
   End
End
Attribute VB_Name = "frmWaveB4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public BeforeToggleCount As Long
Public ChangeCount As Long
Public ClickCount As Long
Public KeyDownCount As Long
Public KeyUpCount As Long
Public KeyPressCount As Long
Public LastKeyChar As Integer
Public CancelNextToggle As Boolean
Public SuppressNextKeyDown As Boolean
Public EventLog As String

Private Sub tglMain_BeforeToggle(ByRef Cancel As Boolean)
    BeforeToggleCount = BeforeToggleCount + 1
    EventLog = EventLog & "BeforeToggle|"
    If CancelNextToggle = True Then
        Cancel = True
        CancelNextToggle = False
    End If
End Sub

Private Sub tglMain_Change()
    ChangeCount = ChangeCount + 1
    EventLog = EventLog & "Change|"
End Sub

Private Sub tglMain_Click()
    ClickCount = ClickCount + 1
    EventLog = EventLog & "Click|"
End Sub

Private Sub tglMain_KeyDown(KeyCode As Integer, Shift As Integer)
    KeyDownCount = KeyDownCount + 1
    If SuppressNextKeyDown = True Then
        KeyCode = 0
        SuppressNextKeyDown = False
    End If
End Sub

Private Sub tglMain_KeyUp(KeyCode As Integer, Shift As Integer)
    KeyUpCount = KeyUpCount + 1
End Sub

Private Sub tglMain_KeyPress(KeyChar As Integer)
    KeyPressCount = KeyPressCount + 1
    LastKeyChar = KeyChar
End Sub
