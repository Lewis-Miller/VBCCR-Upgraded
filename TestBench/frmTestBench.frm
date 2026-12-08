VERSION 5.00
Begin VB.Form frmTestBench 
   Caption         =   "VBCCR-Upgraded Test Bench"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   LinkTopic       =   "Form1"
   ScaleHeight     =   6600
   ScaleWidth      =   15840
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdTestFileDialog 
      Caption         =   "Test Open File Dialog"
      Height          =   375
      Left            =   1920
      TabIndex        =   2
      Top             =   120
      Width           =   2055
   End
   Begin VB.CommandButton cmdRunTests 
      Caption         =   "Run All Tests"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
   Begin VB.TextBox txtLog 
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5460
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   3
      Top             =   1020
      Width           =   15600
   End
   Begin VB.CommandButton cmdWave1 
      Caption         =   "Show Wave 1"
      Height          =   375
      Left            =   4080
      TabIndex        =   4
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave2 
      Caption         =   "Show Wave 2"
      Height          =   375
      Left            =   5340
      TabIndex        =   5
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave3 
      Caption         =   "Show Wave 3"
      Height          =   375
      Left            =   6600
      TabIndex        =   6
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave4 
      Caption         =   "Show Wave 4"
      Height          =   375
      Left            =   7860
      TabIndex        =   7
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave5 
      Caption         =   "Show Wave 5"
      Height          =   375
      Left            =   9120
      TabIndex        =   8
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave6 
      Caption         =   "Show Wave 6"
      Height          =   375
      Left            =   10380
      TabIndex        =   9
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave7 
      Caption         =   "Show Wave 7"
      Height          =   375
      Left            =   11640
      TabIndex        =   10
      Top             =   120
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave8 
      Caption         =   "Show Wave 8"
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave9 
      Caption         =   "Show Wave 9"
      Height          =   375
      Left            =   1380
      TabIndex        =   12
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave10 
      Caption         =   "Show Wave 10"
      Height          =   375
      Left            =   2640
      TabIndex        =   13
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWave11 
      Caption         =   "Show Wave 11"
      Height          =   375
      Left            =   3900
      TabIndex        =   14
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWaveB1 
      Caption         =   "Show Wave B1"
      Height          =   375
      Left            =   5160
      TabIndex        =   15
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWaveB2 
      Caption         =   "Show Wave B2"
      Height          =   375
      Left            =   6420
      TabIndex        =   16
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWaveB3 
      Caption         =   "Show Wave B3"
      Height          =   375
      Left            =   7680
      TabIndex        =   17
      Top             =   555
      Width           =   1155
   End
   Begin VB.CommandButton cmdWaveB4 
      Caption         =   "Show Wave B4"
      Height          =   375
      Left            =   8940
      TabIndex        =   18
      Top             =   555
      Width           =   1155
   End
   Begin VB.Label lblStatus 
      Caption         =   "Ready"
      Height          =   255
      Left            =   12900
      TabIndex        =   1
      Top             =   180
      Width           =   2820
   End
End
Attribute VB_Name = "frmTestBench"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_AutoDisplayed As Boolean

Public Sub DisplayTestResults()
    Dim blnOK As Boolean
    blnOK = RunAllTests(Me.hWnd)
    txtLog.Text = LogOutput
    If blnOK Then
        lblStatus.Caption = "Passed: " & CStr(PassedCount) & " | Failed: 0 (ALL PASSED)"
    Else
        lblStatus.Caption = "Passed: " & CStr(PassedCount) & " | Failed: " & CStr(FailedCount)
    End If
End Sub

Private Sub cmdRunTests_Click()
    Call DisplayTestResults
End Sub

Private Sub cmdTestFileDialog_Click()
    Dim strFile As String
    If ComCtlsShowOpenFileDialog(Me.hWnd, "All Files (*.*)|*.*|VB6 Projects (*.vbp)|*.vbp", "Test Open File Dialog", strFile) Then
        txtLog.Text = txtLog.Text & vbCrLf & "[DIALOG] Selected: " & strFile & vbCrLf
    Else
        txtLog.Text = txtLog.Text & vbCrLf & "[DIALOG] Cancelled" & vbCrLf
    End If
End Sub

Private Sub cmdWave1_Click()
    frmWave1.Show
End Sub

Private Sub cmdWave2_Click()
    frmWave2.Show
End Sub

Private Sub cmdWave3_Click()
    frmWave3.Show
End Sub

Private Sub cmdWave4_Click()
    frmWave4.Show
End Sub

Private Sub cmdWave5_Click()
    frmWave5.Show
End Sub

Private Sub cmdWave6_Click()
    frmWave6.Show
End Sub

Private Sub cmdWave7_Click()
    frmWave7.Show
End Sub

Private Sub cmdWave8_Click()
    frmWave8.Show
End Sub

Private Sub cmdWave9_Click()
    frmWave9.Show
End Sub

Private Sub cmdWave10_Click()
    frmWave10.Show
End Sub

Private Sub cmdWave11_Click()
    frmWave11.Show
End Sub

Private Sub cmdWaveB1_Click()
    frmWaveB1.Show
End Sub

Private Sub cmdWaveB2_Click()
    frmWaveB2.Show
End Sub

Private Sub cmdWaveB3_Click()
    frmWaveB3.Show
End Sub

Private Sub cmdWaveB4_Click()
    frmWaveB4.Show
End Sub

Private Sub Form_Activate()
    If Not m_AutoDisplayed Then
        m_AutoDisplayed = True
        Call DisplayTestResults
    End If
End Sub

Private Sub Form_Resize()
    If Me.WindowState = vbMinimized Then Exit Sub
    Dim sngW As Single
    Dim sngH As Single
    sngW = Me.ScaleWidth - 240
    sngH = Me.ScaleHeight - 1140
    If sngW > 1200 Then txtLog.Width = sngW
    If sngH > 1200 Then txtLog.Height = sngH
End Sub
