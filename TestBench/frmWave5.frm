VERSION 5.00
Begin VB.Form frmWave5 
   Caption         =   "Wave 5 Controls Test Form"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6600
   ScaleWidth      =   9000
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ListBoxW ListBoxW1 
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2775
      _ExtentX        =   4895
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
   End
   Begin TestBench.ListBoxW ListBoxWCheck 
      Height          =   1695
      Left            =   3120
      TabIndex        =   1
      Top             =   120
      Width           =   2775
      _ExtentX        =   4895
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
   End
   Begin TestBench.ListBoxW ListBoxWOpt 
      Height          =   1695
      Left            =   6120
      TabIndex        =   2
      Top             =   120
      Width           =   2775
      _ExtentX        =   4895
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
      Style           =   2
   End
   Begin TestBench.ComboBoxW ComboBoxW1 
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Top             =   2040
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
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
   Begin TestBench.ComboBoxW ComboBoxWList 
      Height          =   315
      Left            =   3120
      TabIndex        =   4
      Top             =   2040
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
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
   Begin TestBench.VirtualCombo VirtualCombo1 
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   2640
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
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
   Begin TestBench.FontCombo FontCombo1 
      Height          =   315
      Left            =   120
      TabIndex        =   6
      Top             =   3240
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Style           =   0
      RecentMax       =   3
   End
   Begin TestBench.FontCombo FontCombo2 
      Height          =   315
      Left            =   3120
      TabIndex        =   7
      Top             =   3240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Style           =   0
   End
End
Attribute VB_Name = "frmWave5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LstClicks As Long
Public LstChecks As Long
Public LstScrolls As Long
Public LstCancelCheck As Boolean
Public CboClicks As Long
Public CboChanges As Long
Public CboScrolls As Long
Public VcbClicks As Long
Public VcbChanges As Long
Public VcbGetItemCount As Long
Public VcbFindCount As Long
Public FtcClicks As Long
Public FtcChanges As Long

Private Sub ListBoxW1_Click()
    LstClicks = LstClicks + 1
End Sub

Private Sub ListBoxW1_Scroll()
    LstScrolls = LstScrolls + 1
End Sub

Private Sub ListBoxWCheck_ItemBeforeCheck(ByVal Item As Long, ByRef Cancel As Boolean)
    If LstCancelCheck Then Cancel = True
End Sub

Private Sub ListBoxWCheck_ItemCheck(ByVal Item As Long)
    LstChecks = LstChecks + 1
End Sub

Private Sub ComboBoxW1_Click()
    CboClicks = CboClicks + 1
End Sub

Private Sub ComboBoxW1_Change()
    CboChanges = CboChanges + 1
End Sub

Private Sub ComboBoxW1_Scroll()
    CboScrolls = CboScrolls + 1
End Sub

Private Sub VirtualCombo1_Click()
    VcbClicks = VcbClicks + 1
End Sub

Private Sub VirtualCombo1_Change()
    VcbChanges = VcbChanges + 1
End Sub

Private Sub VirtualCombo1_GetVirtualItem(ByVal Index As Long, ByRef Text As String)
    VcbGetItemCount = VcbGetItemCount + 1
    If Index = 5 Then
        Text = vbNullString
    ElseIf Index = 10 Then
        Text = "Uni-" & ChrW$(&H3B1) & "-" & CStr(Index)
    Else
        Text = "VItem " & CStr(Index)
    End If
End Sub

Private Sub VirtualCombo1_FindVirtualItem(ByVal StartIndex As Long, ByVal SearchText As String, ByVal Partial As Boolean, ByRef FoundIndex As Long)
    VcbFindCount = VcbFindCount + 1
    Dim i As Long, Count As Long, ItemText As String, cmpLen As Long
    Count = VirtualCombo1.ListCount
    cmpLen = Len(SearchText)
    For i = (StartIndex + 1) To (Count - 1)
        If i = 5 Then
            ItemText = vbNullString
        ElseIf i = 10 Then
            ItemText = "Uni-" & ChrW$(&H3B1) & "-" & CStr(i)
        Else
            ItemText = "VItem " & CStr(i)
        End If
        If Partial Then
            If cmpLen = 0 Or StrComp(Left$(ItemText, cmpLen), SearchText, vbTextCompare) = 0 Then
                FoundIndex = i
                Exit Sub
            End If
        Else
            If StrComp(ItemText, SearchText, vbTextCompare) = 0 Then
                FoundIndex = i
                Exit Sub
            End If
        End If
    Next i
    FoundIndex = -1
End Sub

Private Sub FontCombo1_Click()
    FtcClicks = FtcClicks + 1
End Sub

Private Sub FontCombo1_Change()
    FtcChanges = FtcChanges + 1
End Sub
