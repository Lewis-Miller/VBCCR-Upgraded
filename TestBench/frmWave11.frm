VERSION 5.00
Begin VB.Form frmWave11 
   Caption         =   "Wave 11 Control Test Form (ListView)"
   ClientHeight    =   5880
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9840
   LinkTopic       =   "Form1"
   ScaleHeight     =   5880
   ScaleWidth      =   9840
   StartUpPosition =   2  'CenterScreen
   Begin TestBench.ImageList ImageList1 
      Left            =   9000
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   32
      ImageHeight     =   32
   End
   Begin TestBench.ImageList ImageList2 
      Left            =   9000
      Top             =   840
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   16
      ImageHeight     =   16
   End
   Begin TestBench.ListView ListView1 
      Height          =   2775
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   4895
      AllowColumnReorder=   -1  'True
      AllowColumnCheckboxes=   -1  'True
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      GroupView       =   -1  'True
      HideSelection   =   0   'False
      MultiSelect     =   -1  'True
      ShowColumnTips  =   -1  'True
      ShowInfoTips    =   -1  'True
   End
   Begin TestBench.ListView ListViewVirtual 
      Height          =   2655
      Left            =   120
      TabIndex        =   1
      Top             =   3060
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   4683
      Checkboxes      =   -1  'True
      ShowInfoTips    =   -1  'True
      View            =   3
      VirtualMode     =   -1  'True
   End
   Begin TestBench.ListView ListView2 
      Height          =   975
      Left            =   8880
      TabIndex        =   2
      Top             =   1680
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   1720
   End
End
Attribute VB_Name = "frmWave11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public LvwItemSelectCount As Long
Public LvwItemCheckCount As Long
Public LvwLastCheckState As Boolean
Public LvwItemFocusCount As Long
Public LvwVirtualGetTextCount As Long
Public LvwVirtualFindCalls As Long
Public LvwVirtualCheckCount As Long

Private Sub ListView1_GetEmptyMarkup(Text As String, Centered As Boolean)
    Text = "Empty ListView"
    Centered = True
End Sub

Private Sub ListView1_ItemCheck(ByVal Item As LvwListItem, ByVal Checked As Boolean)
    LvwItemCheckCount = LvwItemCheckCount + 1
    LvwLastCheckState = Checked
End Sub

Private Sub ListView1_ItemFocus(ByVal Item As LvwListItem)
    LvwItemFocusCount = LvwItemFocusCount + 1
End Sub

Private Sub ListView1_ItemSelect(ByVal Item As LvwListItem, ByVal Selected As Boolean)
    LvwItemSelectCount = LvwItemSelectCount + 1
End Sub

Private Sub ListViewVirtual_FindVirtualItem(ByVal StartIndex As Long, ByVal SearchText As String, ByVal Partial As Boolean, ByVal Wrap As Boolean, FoundIndex As Long)
    LvwVirtualFindCalls = LvwVirtualFindCalls + 1
    Dim i As Long, sText As String
    For i = StartIndex To ListViewVirtual.VirtualItemCount
        sText = "VItem-" & CStr(i)
        If Partial Then
            If InStr(1, sText, SearchText, vbTextCompare) > 0 Then
                FoundIndex = i
                Exit Sub
            End If
        Else
            If StrComp(sText, SearchText, vbTextCompare) = 0 Then
                FoundIndex = i
                Exit Sub
            End If
        End If
    Next i
    If Wrap And StartIndex > 1 Then
        For i = 1 To StartIndex - 1
            sText = "VItem-" & CStr(i)
            If Partial Then
                If InStr(1, sText, SearchText, vbTextCompare) > 0 Then
                    FoundIndex = i
                    Exit Sub
                End If
            Else
                If StrComp(sText, SearchText, vbTextCompare) = 0 Then
                    FoundIndex = i
                    Exit Sub
                End If
            End If
        Next i
    End If
End Sub

Private Sub ListViewVirtual_ItemCheck(ByVal Item As LvwListItem, ByVal Checked As Boolean)
    LvwVirtualCheckCount = LvwVirtualCheckCount + 1
End Sub

Private Sub ListViewVirtual_GetVirtualItem(ByVal Index As Long, ByVal SubItemIndex As Long, ByVal VirtualProperty As LvwVirtualPropertyConstants, Value As Variant)
    Select Case VirtualProperty
        Case LvwVirtualPropertyText
            LvwVirtualGetTextCount = LvwVirtualGetTextCount + 1
            If SubItemIndex = 0 Then
                Value = "VItem-" & CStr(Index)
            Else
                Value = "VSub-" & CStr(Index) & "-" & CStr(SubItemIndex)
            End If
        Case LvwVirtualPropertyIndentation
            Value = (Index Mod 3)
        Case LvwVirtualPropertyChecked
            Value = ((Index Mod 2) = 0)
        Case LvwVirtualPropertyToolTipText
            Value = "VTip-" & CStr(Index)
        Case LvwVirtualPropertyBold
            Value = (Index = 1)
        Case LvwVirtualPropertyForeColor
            Value = vbBlue
    End Select
End Sub
