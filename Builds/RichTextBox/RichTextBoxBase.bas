Attribute VB_Name = "RichTextBoxBase"
Option Explicit

' Required:

' OLEGuids.tlb (in IDE only)

Private Type VTableIRichEditOleCallbackDataStruct
    VTable As Long
    RefCount As Long
    ShadowObjPtr As Long
End Type
Private Type RtfStreamOutSlotStruct
    InUse As Boolean
    Buffer() As Byte
    UBoundPos As Long
    BufferSize As Long
End Type
Private Type RtfStreamInSlotStruct
    InUse As Boolean
    Buffer() As Byte
    Length As Long
    Pos As Long
End Type
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal hMem As Long)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function CoTaskMemAlloc Lib "ole32" (ByVal cBytes As Long) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal lpLibFileName As Long) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal NumberOfBytesToWrite As Long, ByRef NumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal NumberOfBytesToRead As Long, ByRef NumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Const E_INVALIDARG As Long = &H80070057
Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const S_OK As Long = &H0
Private RichedModHandle As Long, RichedModCount As Long, RichedClassName As String
Private StreamOutSlots() As RtfStreamOutSlotStruct, StreamOutSlotsInit As Boolean
Private StreamInSlots() As RtfStreamInSlotStruct, StreamInSlotsInit As Boolean
Private VTableIRichEditOleCallback(0 To 12) As Long

Public Sub RtfLoadRichedMod()
    If (RichedModHandle Or RichedModCount) = 0 Then
        RichedModHandle = LoadLibrary(StrPtr("Msftedit.dll"))
        If RichedModHandle <> 0 Then
            RichedClassName = "RichEdit50W"
        Else
            RichedModHandle = LoadLibrary(StrPtr("Riched20.dll"))
            If RichedModHandle <> 0 Then
                RichedClassName = "RichEdit20W"
            Else
                RichedClassName = vbNullString
            End If
        End If
    End If
    RichedModCount = RichedModCount + 1
End Sub

Public Sub RtfReleaseRichedMod()
    If RichedModCount > 0 Then
        RichedModCount = RichedModCount - 1
        If RichedModCount = 0 And RichedModHandle <> 0 Then
            FreeLibrary RichedModHandle
            RichedModHandle = 0
            RichedClassName = vbNullString
        End If
    End If
End Sub

Public Function RtfGetClassName() As String
    RtfGetClassName = RichedClassName
End Function

Public Function RtfStreamOutAlloc() As Long
    Dim i As Long, Upper As Long
    If StreamOutSlotsInit = False Then
        ReDim StreamOutSlots(0 To 0) As RtfStreamOutSlotStruct
        StreamOutSlotsInit = True
    End If
    Upper = UBound(StreamOutSlots())
    For i = 1 To Upper
        If StreamOutSlots(i).InUse = False Then
            StreamOutSlots(i).InUse = True
            Erase StreamOutSlots(i).Buffer()
            StreamOutSlots(i).UBoundPos = 0
            StreamOutSlots(i).BufferSize = 0
            RtfStreamOutAlloc = i
            Exit Function
        End If
    Next i
    Upper = Upper + 1
    ReDim Preserve StreamOutSlots(0 To Upper) As RtfStreamOutSlotStruct
    StreamOutSlots(Upper).InUse = True
    RtfStreamOutAlloc = Upper
End Function

Public Function RtfStreamOutFinish(ByVal Cookie As Long) As String
    If StreamOutSlotsInit = False Then Exit Function
    If Cookie < 0 Or Cookie > UBound(StreamOutSlots()) Then Exit Function
    With StreamOutSlots(Cookie)
        If .UBoundPos > 0 Then
            ReDim Preserve .Buffer(0 To (.UBoundPos - 1)) As Byte
            RtfStreamOutFinish = .Buffer()
        End If
        Erase .Buffer()
        .UBoundPos = 0
        .BufferSize = 0
        .InUse = False
    End With
End Function

Public Function RtfStreamStringOut() As String
    RtfStreamStringOut = RtfStreamOutFinish(0)
End Function

Public Function RtfStreamCallbackStringOut(ByVal dwCookie As Long, ByVal ByteBufferPtr As Long, ByVal BytesRequested As Long, ByRef BytesProcessed As Long) As Long
    If BytesRequested <= 0 Or ByteBufferPtr = 0 Then
        BytesProcessed = 0
        RtfStreamCallbackStringOut = 0
        Exit Function
    End If
    If StreamOutSlotsInit = False Then
        ReDim StreamOutSlots(0 To 0) As RtfStreamOutSlotStruct
        StreamOutSlotsInit = True
    End If
    If dwCookie < 0 Or dwCookie > UBound(StreamOutSlots()) Then
        BytesProcessed = 0
        RtfStreamCallbackStringOut = E_INVALIDARG
        Exit Function
    End If
    With StreamOutSlots(dwCookie)
        If .BufferSize < (.UBoundPos + BytesRequested) Then
            Dim BufferBump As Long
            If .BufferSize = 0 Then
                BufferBump = 16384 ' Initialize at 16 KB
            Else
                BufferBump = .BufferSize
                If BufferBump > 524288 Then BufferBump = 524288 ' Cap at 512 KB
            End If
            If BufferBump < BytesRequested Then BufferBump = BytesRequested
            .BufferSize = .BufferSize + BufferBump
            ReDim Preserve .Buffer(0 To (.BufferSize - 1)) As Byte
        End If
        CopyMemory .Buffer(.UBoundPos), ByVal ByteBufferPtr, BytesRequested
        .UBoundPos = .UBoundPos + BytesRequested
        BytesProcessed = BytesRequested
    End With
    RtfStreamCallbackStringOut = 0
End Function

Public Function RtfStreamInAlloc(ByVal Value As String) As Long
    Dim i As Long, Upper As Long
    If StreamInSlotsInit = False Then
        ReDim StreamInSlots(0 To 0) As RtfStreamInSlotStruct
        StreamInSlotsInit = True
    End If
    Upper = UBound(StreamInSlots())
    For i = 1 To Upper
        If StreamInSlots(i).InUse = False Then
            Exit For
        End If
    Next i
    If i > Upper Then
        Upper = Upper + 1
        ReDim Preserve StreamInSlots(0 To Upper) As RtfStreamInSlotStruct
        i = Upper
    End If
    With StreamInSlots(i)
        .InUse = True
        .Length = LenB(Value)
        Erase .Buffer()
        If .Length > 0 Then
            ReDim .Buffer(0 To (.Length - 1)) As Byte
            CopyMemory .Buffer(0), ByVal StrPtr(Value), .Length
        End If
        .Pos = 0
    End With
    RtfStreamInAlloc = i
End Function

Public Sub RtfStreamInRelease(ByVal Cookie As Long)
    If StreamInSlotsInit = False Then Exit Sub
    If Cookie < 0 Or Cookie > UBound(StreamInSlots()) Then Exit Sub
    With StreamInSlots(Cookie)
        Erase .Buffer()
        .Length = 0
        .Pos = 0
        .InUse = False
    End With
End Sub

Public Sub RtfStreamStringIn(ByVal Value As String)
    If StreamInSlotsInit = False Then
        ReDim StreamInSlots(0 To 0) As RtfStreamInSlotStruct
        StreamInSlotsInit = True
    End If
    With StreamInSlots(0)
        .InUse = True
        .Length = LenB(Value)
        Erase .Buffer()
        If .Length > 0 Then
            ReDim .Buffer(0 To (.Length - 1)) As Byte
            CopyMemory .Buffer(0), ByVal StrPtr(Value), .Length
        End If
        .Pos = 0
    End With
End Sub

Public Sub RtfStreamStringInCleanUp()
    Call RtfStreamInRelease(0)
End Sub

Public Function RtfStreamCallbackStringIn(ByVal dwCookie As Long, ByVal ByteBufferPtr As Long, ByVal BytesRequested As Long, ByRef BytesProcessed As Long) As Long
    If BytesRequested <= 0 Or ByteBufferPtr = 0 Or StreamInSlotsInit = False Then
        BytesProcessed = 0
        RtfStreamCallbackStringIn = 0
        Exit Function
    End If
    If dwCookie < 0 Or dwCookie > UBound(StreamInSlots()) Then
        BytesProcessed = 0
        RtfStreamCallbackStringIn = E_INVALIDARG
        Exit Function
    End If
    With StreamInSlots(dwCookie)
        If BytesRequested > (.Length - .Pos) Then BytesRequested = (.Length - .Pos)
        If BytesRequested > 0 Then
            CopyMemory ByVal ByteBufferPtr, .Buffer(.Pos), BytesRequested
            .Pos = .Pos + BytesRequested
        Else
            BytesRequested = 0
        End If
    End With
    BytesProcessed = BytesRequested
    RtfStreamCallbackStringIn = 0
End Function

Public Function RtfStreamCallbackFileOut(ByVal dwCookie As Long, ByVal ByteBufferPtr As Long, ByVal BytesRequested As Long, ByRef BytesProcessed As Long) As Long
    If BytesRequested <= 0 Or ByteBufferPtr = 0 Then
        BytesProcessed = 0
        RtfStreamCallbackFileOut = 0
        Exit Function
    End If
    RtfStreamCallbackFileOut = IIf(WriteFile(dwCookie, ByteBufferPtr, BytesRequested, BytesProcessed, 0) <> 0, 0, 1)
End Function

Public Function RtfStreamCallbackFileIn(ByVal dwCookie As Long, ByVal ByteBufferPtr As Long, ByVal BytesRequested As Long, ByRef BytesProcessed As Long) As Long
    If BytesRequested <= 0 Or ByteBufferPtr = 0 Then
        BytesProcessed = 0
        RtfStreamCallbackFileIn = 0
        Exit Function
    End If
    RtfStreamCallbackFileIn = IIf(ReadFile(dwCookie, ByteBufferPtr, BytesRequested, BytesProcessed, 0) <> 0, 0, 1)
End Function

Public Function RtfOleCallback(ByVal This As RichTextBox) As OLEGuids.IRichEditOleCallback
    Dim VTableIRichEditOleCallbackData As VTableIRichEditOleCallbackDataStruct
    With VTableIRichEditOleCallbackData
        .VTable = GetVTableIRichEditOleCallback()
        .RefCount = 1
        .ShadowObjPtr = ObjPtr(This)
        Dim hMem As Long
        hMem = CoTaskMemAlloc(LenB(VTableIRichEditOleCallbackData))
        If hMem <> 0 Then
            CopyMemory ByVal hMem, VTableIRichEditOleCallbackData, LenB(VTableIRichEditOleCallbackData)
            CopyMemory ByVal VarPtr(RtfOleCallback), hMem, 4
        End If
    End With
End Function

Public Sub RtfOleCallbackDetach(ByVal Callback As OLEGuids.IRichEditOleCallback)
    If Callback Is Nothing Then Exit Sub
    Dim pObj As Long
    pObj = ObjPtr(Callback)
    If pObj <> 0 Then CopyMemory ByVal UnsignedAdd(pObj, 8), 0&, 4
End Sub

Private Function GetVTableIRichEditOleCallback() As Long
    If VTableIRichEditOleCallback(0) = 0 Then
        VTableIRichEditOleCallback(0) = ProcPtr(AddressOf IRichEditOleCallback_QueryInterface)
        VTableIRichEditOleCallback(1) = ProcPtr(AddressOf IRichEditOleCallback_AddRef)
        VTableIRichEditOleCallback(2) = ProcPtr(AddressOf IRichEditOleCallback_Release)
        VTableIRichEditOleCallback(3) = ProcPtr(AddressOf IRichEditOleCallback_GetNewStorage)
        VTableIRichEditOleCallback(4) = ProcPtr(AddressOf IRichEditOleCallback_GetInPlaceContext)
        VTableIRichEditOleCallback(5) = ProcPtr(AddressOf IRichEditOleCallback_ShowContainerUI)
        VTableIRichEditOleCallback(6) = ProcPtr(AddressOf IRichEditOleCallback_QueryInsertObject)
        VTableIRichEditOleCallback(7) = ProcPtr(AddressOf IRichEditOleCallback_DeleteObject)
        VTableIRichEditOleCallback(8) = ProcPtr(AddressOf IRichEditOleCallback_QueryAcceptData)
        VTableIRichEditOleCallback(9) = ProcPtr(AddressOf IRichEditOleCallback_ContextSensitiveHelp)
        VTableIRichEditOleCallback(10) = ProcPtr(AddressOf IRichEditOleCallback_GetClipboardData)
        VTableIRichEditOleCallback(11) = ProcPtr(AddressOf IRichEditOleCallback_GetDragDropEffect)
        VTableIRichEditOleCallback(12) = ProcPtr(AddressOf IRichEditOleCallback_GetContextMenu)
    End If
    GetVTableIRichEditOleCallback = VarPtr(VTableIRichEditOleCallback(0))
End Function

Private Function IRichEditOleCallback_QueryInterface(ByRef This As VTableIRichEditOleCallbackDataStruct, ByRef IID As OLEGuids.OLECLSID, ByRef pvObj As Long) As Long
    If VarPtr(pvObj) = 0 Then
        IRichEditOleCallback_QueryInterface = E_POINTER
        Exit Function
    End If
    pvObj = 0
    ' IID_IRichEditOleCallback = {00020D03-0000-0000-C000-000000000046}
    ' IID_IUnknown             = {00000000-0000-0000-C000-000000000046}
    If (IID.Data1 = &H20D03 Or IID.Data1 = &H0) And IID.Data2 = &H0 And IID.Data3 = &H0 Then
        If IID.Data4(0) = &HC0 And IID.Data4(1) = &H0 And IID.Data4(2) = &H0 And IID.Data4(3) = &H0 _
           And IID.Data4(4) = &H0 And IID.Data4(5) = &H0 And IID.Data4(6) = &H0 And IID.Data4(7) = &H46 Then
            pvObj = VarPtr(This)
            IRichEditOleCallback_AddRef This
            IRichEditOleCallback_QueryInterface = S_OK
        Else
            IRichEditOleCallback_QueryInterface = E_NOINTERFACE
        End If
    Else
        IRichEditOleCallback_QueryInterface = E_NOINTERFACE
    End If
End Function

Private Function IRichEditOleCallback_AddRef(ByRef This As VTableIRichEditOleCallbackDataStruct) As Long
    This.RefCount = This.RefCount + 1
    IRichEditOleCallback_AddRef = This.RefCount
End Function

Private Function IRichEditOleCallback_Release(ByRef This As VTableIRichEditOleCallbackDataStruct) As Long
    This.RefCount = This.RefCount - 1
    IRichEditOleCallback_Release = This.RefCount
    If IRichEditOleCallback_Release = 0 Then CoTaskMemFree VarPtr(This)
End Function

Private Function IRichEditOleCallback_GetNewStorage(ByRef This As VTableIRichEditOleCallbackDataStruct, ByRef ppStorage As OLEGuids.IStorage) As Long
    On Error GoTo CATCH_EXCEPTION
    If This.ShadowObjPtr = 0 Then
        IRichEditOleCallback_GetNewStorage = E_NOTIMPL
        Exit Function
    End If
    Dim ShadowRichTextBox As RichTextBox
    ComCtlsPtrToShadowObj ShadowRichTextBox, This.ShadowObjPtr
    ShadowRichTextBox.FIRichEditOleCallback_GetNewStorage IRichEditOleCallback_GetNewStorage, ppStorage
    Exit Function
CATCH_EXCEPTION:
    IRichEditOleCallback_GetNewStorage = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_GetInPlaceContext(ByRef This As VTableIRichEditOleCallbackDataStruct, ByRef ppFrame As OLEGuids.IOleInPlaceFrame, ByRef ppDoc As OLEGuids.IOleInPlaceUIWindow, ByRef pFrameInfo As OLEGuids.OLEINPLACEFRAMEINFO) As Long
    IRichEditOleCallback_GetInPlaceContext = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_ShowContainerUI(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal fShow As Long) As Long
    IRichEditOleCallback_ShowContainerUI = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_QueryInsertObject(ByRef This As VTableIRichEditOleCallbackDataStruct, ByRef pCLSID As OLEGuids.OLECLSID, ByVal pStorage As OLEGuids.IStorage, ByVal CharPos As Long) As Long
    IRichEditOleCallback_QueryInsertObject = S_OK
End Function

Private Function IRichEditOleCallback_DeleteObject(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal LpOleObject As Long) As Long
    On Error GoTo CATCH_EXCEPTION
    If This.ShadowObjPtr = 0 Then
        IRichEditOleCallback_DeleteObject = E_NOTIMPL
        Exit Function
    End If
    Dim ShadowRichTextBox As RichTextBox
    ComCtlsPtrToShadowObj ShadowRichTextBox, This.ShadowObjPtr
    ShadowRichTextBox.FIRichEditOleCallback_DeleteObject LpOleObject
    IRichEditOleCallback_DeleteObject = S_OK
    Exit Function
CATCH_EXCEPTION:
    IRichEditOleCallback_DeleteObject = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_QueryAcceptData(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal pDataObject As OLEGuids.IDataObject, ByRef CF As Integer, ByVal RECO As Long, ByVal fReally As Long, ByVal hMetaPict As Long) As Long
    IRichEditOleCallback_QueryAcceptData = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_ContextSensitiveHelp(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal fEnterMode As Long) As Long
    IRichEditOleCallback_ContextSensitiveHelp = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_GetClipboardData(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal lpCharRange As Long, ByVal RECO As Long, ByRef ppDataObject As OLEGuids.IDataObject) As Long
    IRichEditOleCallback_GetClipboardData = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_GetDragDropEffect(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal fDrag As Long, ByVal KeyState As Long, ByRef dwEffect As Long) As Long
    On Error GoTo CATCH_EXCEPTION
    If This.ShadowObjPtr = 0 Then
        IRichEditOleCallback_GetDragDropEffect = E_NOTIMPL
        Exit Function
    End If
    Dim ShadowRichTextBox As RichTextBox
    ComCtlsPtrToShadowObj ShadowRichTextBox, This.ShadowObjPtr
    ShadowRichTextBox.FIRichEditOleCallback_GetDragDropEffect CBool(fDrag <> 0), KeyState, dwEffect
    IRichEditOleCallback_GetDragDropEffect = S_OK
    Exit Function
CATCH_EXCEPTION:
    IRichEditOleCallback_GetDragDropEffect = E_NOTIMPL
End Function

Private Function IRichEditOleCallback_GetContextMenu(ByRef This As VTableIRichEditOleCallbackDataStruct, ByVal SelType As Integer, ByVal LpOleObject As Long, ByVal lpCharRange As Long, ByRef hMenu As Long) As Long
    On Error GoTo CATCH_EXCEPTION
    If VarPtr(hMenu) = 0 Then
        IRichEditOleCallback_GetContextMenu = E_POINTER
        Exit Function
    End If
    hMenu = 0
    If This.ShadowObjPtr = 0 Then
        IRichEditOleCallback_GetContextMenu = E_NOTIMPL
        Exit Function
    End If
    Dim ShadowRichTextBox As RichTextBox
    ComCtlsPtrToShadowObj ShadowRichTextBox, This.ShadowObjPtr
    ShadowRichTextBox.FIRichEditOleCallback_GetContextMenu SelType, LpOleObject, lpCharRange, hMenu
    If hMenu = 0 Then
        IRichEditOleCallback_GetContextMenu = E_INVALIDARG
    Else
        IRichEditOleCallback_GetContextMenu = S_OK
    End If
    Exit Function
CATCH_EXCEPTION:
    IRichEditOleCallback_GetContextMenu = E_NOTIMPL
End Function
