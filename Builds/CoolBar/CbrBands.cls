VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CbrBands"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropUserMode As Boolean
Private PropBand As Collection

Private Function ShadowCoolBar() As CoolBar
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowCoolBar, ShadowObjectPointer
End Function

Friend Sub FDetachAll()
Dim i As Long
For i = 1 To PropBand.Count
    Me.Item(i).FDetach
Next i
Set PropBand = New Collection
ShadowObjectPointer = 0
End Sub

Friend Sub FChangeKey(ByVal Index As Long, ByRef OldKey As String, ByVal NewKey As String)
If ShadowObjectPointer = 0 Then Exit Sub
If Index < 1 Or Index > PropBand.Count Then Err.Raise 9
If StrComp(OldKey, NewKey, vbBinaryCompare) = 0 Then Exit Sub
If NewKey <> vbNullString And StrComp(OldKey, NewKey, vbTextCompare) <> 0 Then
    If Me.Exists(NewKey) Then Err.Raise 457
End If
Dim BandObj As CbrBand
Set BandObj = PropBand(Index)
PropBand.Remove Index
If NewKey = vbNullString Then
    If Index <= PropBand.Count Then
        PropBand.Add BandObj, , Index
    Else
        PropBand.Add BandObj
    End If
Else
    If Index <= PropBand.Count Then
        PropBand.Add BandObj, NewKey, Index
    Else
        PropBand.Add BandObj, NewKey
    End If
End If
OldKey = NewKey
End Sub

Private Sub Class_Initialize()
Set PropBand = New Collection
End Sub

Private Sub Class_Terminate()
Set PropBand = Nothing
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
Set NewEnum = PropBand.[_NewEnum]
End Function

Friend Sub FInit(ByVal Object As CoolBar, UserMode As Boolean)
ShadowObjectPointer = ObjPtr(Object)
PropUserMode = UserMode
End Sub

Public Function Add(Optional ByVal Index As Long, Optional ByVal Key As String, Optional ByVal Caption As String, Optional ByVal Image As Variant, Optional ByVal NewRow As Boolean, Optional ByVal Child As Variant, Optional ByVal Visible As Boolean = True) As CbrBand
Attribute Add.VB_Description = "Adds a band to the bands collection."
If ShadowObjectPointer = 0 Then Exit Function
If Index > (PropBand.Count + 1) Or Index < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
Dim ImageIndex As Long
If IsMissing(Image) Then
    Image = Empty
Else
    Call ComCtlsImlListImageIndex(ShadowCoolBar, ShadowCoolBar.ImageList, Image, ImageIndex)
End If
If NewRow = True And (Index = 1 Or PropBand.Count = 0) Then Err.Raise Number:=35801, Description:="Property is read-only if the style property is set to fixed size or the position property is 1"
Dim ChildObj As Object
If Not IsMissing(Child) Then
    If PropUserMode = True Then
        If IsObject(Child) Then
            Set ChildObj = Child
        Else
            Err.Raise 380
        End If
    End If
End If
Dim NewBand As New CbrBand
NewBand.FInit ShadowCoolBar, Key, Child, Image, ImageIndex
Dim OldCount As Long, InsertedIndex As Long, i As Long
OldCount = PropBand.Count
If Key = vbNullString Then
    If Index > 0 And Index <= OldCount Then
        PropBand.Add NewBand, , Index
        InsertedIndex = Index
    Else
        PropBand.Add NewBand
        InsertedIndex = PropBand.Count
    End If
Else
    If Index > 0 And Index <= OldCount Then
        PropBand.Add NewBand, Key, Index
        InsertedIndex = Index
    Else
        PropBand.Add NewBand, Key
        InsertedIndex = PropBand.Count
    End If
End If
For i = InsertedIndex To PropBand.Count
    Me.Item(i).Index = i
Next i
On Error GoTo AddRollback
Dim Added As Boolean
Added = ShadowCoolBar.FBandsAdd(Index, NewBand, Caption, ImageIndex, NewRow, ChildObj, Visible)
If Not Added Then Err.Raise 380
On Error GoTo 0
Set Add = NewBand
Exit Function
AddRollback:
Dim ErrNum As Long, ErrDesc As String
ErrNum = Err.Number
ErrDesc = Err.Description
On Error Resume Next
PropBand.Remove InsertedIndex
NewBand.FDetach
For i = InsertedIndex To PropBand.Count
    Me.Item(i).Index = i
Next i
On Error GoTo 0
Err.Raise ErrNum, , ErrDesc
End Function

Public Property Get Item(ByVal Index As Variant) As CbrBand
Attribute Item.VB_Description = "Returns a band given its index or key."
Attribute Item.VB_UserMemId = 0
Set Item = PropBand(Index)
End Property

Public Property Get ItemFromPosition(ByVal Position As Long) As CbrBand
Attribute ItemFromPosition.VB_Description = "Returns a band given its position."
If ShadowObjectPointer = 0 Then Err.Raise 9
Set ItemFromPosition = PropBand(ShadowCoolBar.FBandsPositionToIndex(Position))
End Property

Public Function Exists(ByVal Index As Variant) As Boolean
Attribute Exists.VB_Description = "Returns a value indicating if a given index or key in the bands collection exists."
On Error Resume Next
PropBand.Item Index
Exists = CBool(Err.Number = 0)
On Error GoTo 0
End Function

Public Property Get Count() As Long
Attribute Count.VB_Description = "Returns the number of bands in the collection."
Count = PropBand.Count
End Property

Public Sub Clear()
Attribute Clear.VB_Description = "Removes all bands from the collection."
If ShadowObjectPointer <> 0 Then ShadowCoolBar.FBandsClear
Dim i As Long
For i = 1 To PropBand.Count
    Me.Item(i).FDetach
Next i
Set PropBand = New Collection
End Sub

Public Sub Remove(ByVal Index As Variant)
Attribute Remove.VB_Description = "Removes a band from the collection."
If ShadowObjectPointer = 0 Then Exit Sub
Dim BandObj As CbrBand
Set BandObj = PropBand(Index)
ShadowCoolBar.FBandsRemove BandObj.ID
PropBand.Remove Index
BandObj.FDetach
Dim i As Long
For i = 1 To PropBand.Count
    Me.Item(i).Index = i
Next i
End Sub
