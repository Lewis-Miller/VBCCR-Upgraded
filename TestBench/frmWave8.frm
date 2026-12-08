VERSION 5.00
Begin VB.Form frmWave8 
   Caption         =   "Wave 8 Controls Test Form"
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
   Begin TestBench.TreeView TreeView1 
      Height          =   6360
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   11218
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
      ShowTips        =   -1  'True
   End
   Begin TestBench.TreeView TreeViewCheck 
      Height          =   6360
      Left            =   4680
      TabIndex        =   1
      Top             =   120
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   11218
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Checkboxes      =   -1  'True
      LineStyle       =   1
   End
End
Attribute VB_Name = "frmWave8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public TvwBeforeSelectCount As Long
Public TvwSelectCount As Long
Public TvwCancelSelect As Boolean
Public TvwLastSelectedKey As String
Public TvwBeforeExpandCount As Long
Public TvwExpandCount As Long
Public TvwBeforeCollapseCount As Long
Public TvwCollapseCount As Long
Public TvwCancelExpand As Boolean
Public TvwBeforeCheckCount As Long
Public TvwCheckCount As Long
Public TvwCancelCheck As Boolean
Public TvwBeforeLabelEditCount As Long
Public TvwAfterLabelEditCount As Long
Public TvwCancelLabelEdit As Boolean
Public TvwAfterEditOverride As String
Public TvwSelectRemoveTest As Boolean
Public TvwSelectRemovedKey As String
Public TvwSelectSawRemovedExists As Boolean
Public TvwSelectIterCount As Long
Public TvwSelectNestedRemoveFirst As Boolean
Public TvwBeforeCheckRemoveTarget As Boolean

Private Sub TreeView1_NodeBeforeSelect(ByVal Node As TvwNode, Cancel As Boolean)
    TvwBeforeSelectCount = TvwBeforeSelectCount + 1
    If TvwCancelSelect Then Cancel = True
End Sub

Private Sub TreeView1_NodeSelect(ByVal Node As TvwNode)
    TvwSelectCount = TvwSelectCount + 1
    If Not Node Is Nothing Then TvwLastSelectedKey = Node.Key
    If TvwSelectRemoveTest = True Then
        TvwSelectRemoveTest = False
        TvwSelectSawRemovedExists = TreeView1.Nodes.Exists(TvwSelectRemovedKey)
        Dim iterNode As TvwNode, sDummy As String
        TvwSelectIterCount = 0
        For Each iterNode In TreeView1.Nodes
            TvwSelectIterCount = TvwSelectIterCount + 1
            sDummy = iterNode.Text
        Next iterNode
        If TvwSelectNestedRemoveFirst = True And TreeView1.Nodes.Count > 1 Then
            TvwSelectNestedRemoveFirst = False
            TreeView1.Nodes.Remove 1
        End If
    End If
End Sub

Private Sub TreeView1_BeforeExpand(ByVal Node As TvwNode, Cancel As Boolean)
    TvwBeforeExpandCount = TvwBeforeExpandCount + 1
    If TvwCancelExpand Then Cancel = True
End Sub

Private Sub TreeView1_Expand(ByVal Node As TvwNode)
    TvwExpandCount = TvwExpandCount + 1
End Sub

Private Sub TreeView1_BeforeCollapse(ByVal Node As TvwNode, Cancel As Boolean)
    TvwBeforeCollapseCount = TvwBeforeCollapseCount + 1
    If TvwCancelExpand Then Cancel = True
End Sub

Private Sub TreeView1_Collapse(ByVal Node As TvwNode)
    TvwCollapseCount = TvwCollapseCount + 1
End Sub

Private Sub TreeView1_BeforeLabelEdit(Cancel As Boolean)
    TvwBeforeLabelEditCount = TvwBeforeLabelEditCount + 1
    If TvwCancelLabelEdit Then Cancel = True
End Sub

Private Sub TreeView1_AfterLabelEdit(Cancel As Boolean, NewString As String)
    TvwAfterLabelEditCount = TvwAfterLabelEditCount + 1
    Wave8AfterEditCount = Wave8AfterEditCount + 1
    If TvwAfterEditOverride <> vbNullString Then NewString = TvwAfterEditOverride
End Sub

Private Sub TreeViewCheck_NodeBeforeCheck(ByVal Node As TvwNode, Cancel As Boolean)
    TvwBeforeCheckCount = TvwBeforeCheckCount + 1
    If TvwCancelCheck Then Cancel = True
    If TvwBeforeCheckRemoveTarget = True And Not Node Is Nothing Then
        TvwBeforeCheckRemoveTarget = False
        TreeViewCheck.Nodes.Remove Node.Index
    End If
End Sub

Private Sub TreeViewCheck_NodeCheck(ByVal Node As TvwNode)
    TvwCheckCount = TvwCheckCount + 1
End Sub
