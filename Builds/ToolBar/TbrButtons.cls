VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TbrButtons"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropButton As Collection

Private Function ShadowToolBar() As ToolBar
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowToolBar, ShadowObjectPointer
End Function

Private Sub Class_Initialize()
Set PropButton = New Collection
End Sub

Private Sub Class_Terminate()
If Not PropButton Is Nothing Then
    Dim i As Long
    For i = 1 To PropButton.Count
        Me.Item(i).FDetach
    Next i
End If
Set PropButton = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = PropButton.[_NewEnum]
End Function

Friend Sub FInit(ByVal Object As ToolBar)
If Not Object Is Nothing Then ShadowObjectPointer = ObjPtr(Object) Else ShadowObjectPointer = 0
End Sub

Friend Sub FDetachAll()
If Not PropButton Is Nothing Then
    Dim i As Long
    For i = 1 To PropButton.Count
        Me.Item(i).FDetach
    Next i
End If
Set PropButton = New Collection
ShadowObjectPointer = 0
End Sub

Friend Sub FChangeKey(ByVal Button As TbrButton, ByVal NewKey As String)
If Button Is Nothing Or PropButton Is Nothing Then Exit Sub
Dim TargetIndex As Long, i As Long
For i = 1 To PropButton.Count
    If Me.Item(i) Is Button Then
        TargetIndex = i
        Exit For
    End If
Next i
If TargetIndex = 0 Then Exit Sub
If StrComp(Button.Key, NewKey, vbBinaryCompare) = 0 Then Exit Sub
If NewKey <> vbNullString And StrComp(Button.Key, NewKey, vbTextCompare) <> 0 Then
    Dim Duplicate As Boolean
    On Error Resume Next
    PropButton.Item NewKey
    Duplicate = CBool(Err.Number = 0)
    On Error GoTo 0
    If Duplicate = True Then Err.Raise Number:=457, Description:="This key is already associated with an element of this collection"
End If
Dim TempCol As New Collection
Dim ItemObj As TbrButton, ItemKey As String
For i = 1 To PropButton.Count
    Set ItemObj = Me.Item(i)
    If i = TargetIndex Then ItemKey = NewKey Else ItemKey = ItemObj.Key
    If ItemKey = vbNullString Then
        TempCol.Add ItemObj
    Else
        TempCol.Add ItemObj, ItemKey
    End If
Next i
Set PropButton = TempCol
Button.FKey = NewKey
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Caption As String, Optional ByVal Style As TbrButtonStyleConstants, Optional ByVal Image As Variant) As TbrButton
Attribute Add.VB_Description = "Adds a button to the buttons collection."
If ShadowObjectPointer = 0 Then Err.Raise 91
If Index > (PropButton.Count + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
Dim ImageIndex As Long
If IsMissing(Image) Then
    Image = Empty
Else
    Call ComCtlsImlListImageIndex(ShadowToolBar, ShadowToolBar.ImageList, Image, ImageIndex)
End If
Dim NewButton As New TbrButton
NewButton.FInit ShadowToolBar, Key, Caption, Image, ImageIndex
If Key = vbNullString Then
    If Index > 0 And Index <= PropButton.Count Then
        PropButton.Add NewButton, , Index
    Else
        PropButton.Add NewButton
    End If
Else
    If Index > 0 And Index <= PropButton.Count Then
        PropButton.Add NewButton, Key, Index
    Else
        PropButton.Add NewButton, Key
    End If
End If
On Error GoTo AddRollback
ShadowToolBar.FButtonsAdd Index, NewButton, Caption, Style, ImageIndex
On Error GoTo 0
If Index = 0 Then
    NewButton.Index = PropButton.Count
Else
    Dim i As Long
    For i = Index To PropButton.Count
        Me.Item(i).Index = i
    Next i
End If
Set Add = NewButton
Exit Function
AddRollback:
Dim ErrNum As Long, ErrDesc As String
ErrNum = Err.Number
ErrDesc = Err.Description
On Error Resume Next
Dim k As Long
For k = 1 To PropButton.Count
    If Me.Item(k) Is NewButton Then
        PropButton.Remove k
        Exit For
    End If
Next k
For k = 1 To PropButton.Count
    Me.Item(k).Index = k
Next k
NewButton.FDetach
On Error GoTo 0
Err.Raise Number:=ErrNum, Description:=ErrDesc
End Function

Public Property Get Item(ByVal Index As Variant) As TbrButton
Attribute Item.VB_Description = "Returns a button given its index or key."
Attribute Item.VB_UserMemId = 0
Set Item = PropButton(Index)
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the buttons collection exists."
On Error Resume Next
PropButton.Item Index
Exists = CBool(Err.Number = 0)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of buttons in the collection."
Count = PropButton.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all buttons from the collection."
If ShadowObjectPointer <> 0 Then ShadowToolBar.FButtonsClear
Dim i As Long
For i = 1 To PropButton.Count
    Me.Item(i).FDetach
Next i
Set PropButton = New Collection
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a button from the collection."
Dim Btn As TbrButton
Set Btn = PropButton(Index)
If ShadowObjectPointer <> 0 Then ShadowToolBar.FButtonsRemove Btn.ID
PropButton.Remove Index
Btn.FDetach
Dim i As Long
For i = 1 To PropButton.Count
    Me.Item(i).Index = i
Next i
End Sub
