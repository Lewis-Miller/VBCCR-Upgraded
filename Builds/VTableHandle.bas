Attribute VB_Name = "VTableHandle"
Option Explicit

' Standalone COM vtable helper module.
' Required: OLEGuids.tlb (in IDE only)

#If False Then
Private VTableInterfaceInPlaceActiveObject, VTableInterfaceControl, VTableInterfacePerPropertyBrowsing
#End If
Public Enum VTableInterfaceConstants
    VTableInterfaceInPlaceActiveObject = 1
    VTableInterfaceControl = 2
    VTableInterfacePerPropertyBrowsing = 3
End Enum

Private Type VTableIPAODataStruct
    VTable As Long
    RefCount As Long
    OriginalIOleIPAO As OLEGuids.IOleInPlaceActiveObject
    IOleIPAO As OLEGuids.IOleInPlaceActiveObjectVB
End Type

Private Type VTableEnumVARIANTDataStruct
    VTable As Long
    RefCount As Long
    Enumerable As Object
    Lower As Long
    Index As Long
    Count As Long
End Type

Public Const CTRLINFO_EATS_RETURN As Long = 1
Public Const CTRLINFO_EATS_ESCAPE As Long = 2

Private Declare Function PtrToObj Lib "msvbvm60.dll" Alias "__vbaObjSetAddref" (ByRef Destination As Any, ByVal lpObject As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal hMem As Long)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Sub SetLastError Lib "kernel32" (ByVal dwErrCode As Long)
Private Declare Function CoTaskMemAlloc Lib "ole32" (ByVal cBytes As Long) As Long
Private Declare Function SysAllocString Lib "oleaut32" (ByVal lpString As Long) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal lpvInstance As Long, ByVal oVft As Long, ByVal CallConv As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As Long, ByVal prgpvarg As Long, ByRef pvargResult As Variant) As Long
Private Declare Function VariantCopyToPtr Lib "oleaut32" Alias "VariantCopy" (ByVal pvargDest As Long, ByRef pvargSrc As Variant) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpszProgID As Long, ByRef pCLSID As Any) As Long

Private Const CC_STDCALL As Long = 4
Private Const E_OUTOFMEMORY As Long = &H8007000E
Private Const E_INVALIDARG As Long = &H80070057
Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_UNEXPECTED As Long = &H8000FFFF
Private Const S_FALSE As Long = &H1
Private Const S_OK As Long = &H0

Private VTableIPAO(0 To 9) As Long, VTableIPAOData As VTableIPAODataStruct, VTableInPlaceObject(0 To 8) As Long, OriginalVTableInPlaceObject As Long
Private VTableControl(0 To 6) As Long, OriginalVTableControl As Long
Private VTablePPB(0 To 6) As Long, OriginalVTablePPB As Long
Private VTableEnumVARIANT(0 To 6) As Long

Public Sub SetVTableHandling(ByVal This As Object, ByVal OLEInterface As VTableInterfaceConstants)
    If This Is Nothing Then Exit Sub
    Select Case OLEInterface
        Case VTableInterfaceInPlaceActiveObject
            If VTableHandlingSupported(This, VTableInterfaceInPlaceActiveObject) = True Then
                VTableIPAOData.RefCount = VTableIPAOData.RefCount + 1
                Call ReplaceInPlaceObject(This)
            End If
        Case VTableInterfaceControl
            If VTableHandlingSupported(This, VTableInterfaceControl) = True Then Call ReplaceIOleControl(This)
        Case VTableInterfacePerPropertyBrowsing
            If VTableHandlingSupported(This, VTableInterfacePerPropertyBrowsing) = True Then Call ReplaceIPPB(This)
    End Select
End Sub

Public Sub RemoveVTableHandling(ByVal This As Object, ByVal OLEInterface As VTableInterfaceConstants)
    If This Is Nothing Then Exit Sub
    Select Case OLEInterface
        Case VTableInterfaceInPlaceActiveObject
            If VTableHandlingSupported(This, VTableInterfaceInPlaceActiveObject) = True Then
                If VTableIPAOData.RefCount > 0 Then VTableIPAOData.RefCount = VTableIPAOData.RefCount - 1
                Call RestoreInPlaceObject(This)
                If VTableIPAOData.RefCount = 0 Then Call DeActivateIPAO
            End If
        Case VTableInterfaceControl
            If VTableHandlingSupported(This, VTableInterfaceControl) = True Then Call RestoreIOleControl(This)
        Case VTableInterfacePerPropertyBrowsing
            If VTableHandlingSupported(This, VTableInterfacePerPropertyBrowsing) = True Then Call RestoreIPPB(This)
    End Select
End Sub

Public Sub StopVTableHandling(ByVal OLEInterface As VTableInterfaceConstants)
    Select Case OLEInterface
        Case VTableInterfaceInPlaceActiveObject
            VTableIPAOData.RefCount = 0
            If Not VTableIPAOData.OriginalIOleIPAO Is Nothing Then
                Call ActivateIPAO(VTableIPAOData.OriginalIOleIPAO)
            End If
            Set VTableIPAOData.OriginalIOleIPAO = Nothing
            Set VTableIPAOData.IOleIPAO = Nothing
            OriginalVTableInPlaceObject = 0
            VTableInPlaceObject(0) = 0
        Case VTableInterfaceControl
            OriginalVTableControl = 0
            VTableControl(0) = 0
        Case VTableInterfacePerPropertyBrowsing
            OriginalVTablePPB = 0
            VTablePPB(0) = 0
    End Select
End Sub

Private Function VTableHandlingSupported(ByRef This As Object, ByVal OLEInterface As VTableInterfaceConstants) As Boolean
    If This Is Nothing Then Exit Function
    On Error GoTo CATCH_EXCEPTION
    Select Case OLEInterface
        Case VTableInterfaceInPlaceActiveObject
            Dim ShadowIOleIPAO As OLEGuids.IOleInPlaceActiveObject
            Dim ShadowIOleInPlaceActiveObjectVB As OLEGuids.IOleInPlaceActiveObjectVB
            Dim ShadowIOleInPlaceObject As OLEGuids.IOleInPlaceObject
            Set ShadowIOleIPAO = This
            Set ShadowIOleInPlaceActiveObjectVB = This
            Set ShadowIOleInPlaceObject = This
            VTableHandlingSupported = Not CBool(ShadowIOleIPAO Is Nothing Or ShadowIOleInPlaceActiveObjectVB Is Nothing Or ShadowIOleInPlaceObject Is Nothing)
        Case VTableInterfaceControl
            Dim ShadowIOleControl As OLEGuids.IOleControl
            Dim ShadowIOleControlVB As OLEGuids.IOleControlVB
            Set ShadowIOleControl = This
            Set ShadowIOleControlVB = This
            VTableHandlingSupported = Not CBool(ShadowIOleControl Is Nothing Or ShadowIOleControlVB Is Nothing)
        Case VTableInterfacePerPropertyBrowsing
            Dim ShadowIPPB As OLEGuids.IPerPropertyBrowsing
            Dim ShadowIPerPropertyBrowsingVB As OLEGuids.IPerPropertyBrowsingVB
            Set ShadowIPPB = This
            Set ShadowIPerPropertyBrowsingVB = This
            VTableHandlingSupported = Not CBool(ShadowIPPB Is Nothing Or ShadowIPerPropertyBrowsingVB Is Nothing)
    End Select
CATCH_EXCEPTION:
End Function

Public Function VTableCall(ByVal RetType As VbVarType, ByVal InterfacePointer As Long, ByVal Entry As Long, ParamArray ArgList() As Variant) As Variant
    If Entry < 1 Or InterfacePointer = 0 Then
        SetLastError E_INVALIDARG
        Exit Function
    End If
    Dim VarArgList As Variant, hResult As Long
    VarArgList = ArgList
    If UBound(VarArgList) >= LBound(VarArgList) Then
        Dim i As Long, cArgs As Long, ArrVarType() As Integer, ArrVarPtr() As Long
        cArgs = UBound(VarArgList) - LBound(VarArgList) + 1
        ReDim ArrVarType(LBound(VarArgList) To UBound(VarArgList)) As Integer
        ReDim ArrVarPtr(LBound(VarArgList) To UBound(VarArgList)) As Long
        For i = LBound(VarArgList) To UBound(VarArgList)
            ArrVarType(i) = VarType(VarArgList(i))
            ArrVarPtr(i) = VarPtr(VarArgList(i))
        Next i
        hResult = DispCallFunc(InterfacePointer, (Entry - 1) * 4, CC_STDCALL, RetType, cArgs, VarPtr(ArrVarType(LBound(VarArgList))), VarPtr(ArrVarPtr(LBound(VarArgList))), VTableCall)
    Else
        hResult = DispCallFunc(InterfacePointer, (Entry - 1) * 4, CC_STDCALL, RetType, 0, 0, 0, VTableCall)
    End If
    SetLastError hResult    ' S_OK will clear the last error code, if any.
End Function

Public Function VTableInterfaceSupported(ByVal This As OLEGuids.IUnknownUnrestricted, ByVal IIDString As String) As Boolean
    If This Is Nothing Or Len(IIDString) = 0 Then Exit Function
    Dim hResult As Long, IID As OLEGuids.OLECLSID, ObjectPointer As Long
    If CLSIDFromString(StrPtr(IIDString), IID) <> S_OK Then Exit Function
    hResult = This.QueryInterface(VarPtr(IID), ObjectPointer)
    If ObjectPointer <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        CopyMemory IUnk, ObjectPointer, 4
        IUnk.Release
        CopyMemory IUnk, 0&, 4
    End If
    VTableInterfaceSupported = CBool(hResult = S_OK)
End Function

Public Sub SyncObjectRectsToContainer(ByVal This As Object)
    If This Is Nothing Then Exit Sub
    On Error GoTo CATCH_EXCEPTION
    Dim PropOleObject As OLEGuids.IOleObject
    Dim PropOleInPlaceObject As OLEGuids.IOleInPlaceObject
    Dim PropOleInPlaceSite As OLEGuids.IOleInPlaceSite
    Dim PosRect As OLEGuids.OLERECT
    Dim ClipRect As OLEGuids.OLERECT
    Dim FrameInfo As OLEGuids.OLEINPLACEFRAMEINFO
    Set PropOleObject = This
    Set PropOleInPlaceObject = This
    Set PropOleInPlaceSite = PropOleObject.GetClientSite
    If PropOleInPlaceSite Is Nothing Then Exit Sub
    PropOleInPlaceSite.GetWindowContext Nothing, Nothing, VarPtr(PosRect), VarPtr(ClipRect), VarPtr(FrameInfo)
    PropOleInPlaceObject.SetObjectRects VarPtr(PosRect), VarPtr(ClipRect)
CATCH_EXCEPTION:
End Sub

Public Sub ActivateIPAO(ByVal This As Object)
    If This Is Nothing Then Exit Sub
    On Error GoTo CATCH_EXCEPTION
    Dim PropOleObject As OLEGuids.IOleObject
    Dim PropOleInPlaceSite As OLEGuids.IOleInPlaceSite
    Dim PropOleInPlaceFrame As OLEGuids.IOleInPlaceFrame
    Dim PropOleInPlaceUIWindow As OLEGuids.IOleInPlaceUIWindow
    Dim PropOleInPlaceActiveObject As OLEGuids.IOleInPlaceActiveObject
    Dim PosRect As OLEGuids.OLERECT
    Dim ClipRect As OLEGuids.OLERECT
    Dim FrameInfo As OLEGuids.OLEINPLACEFRAMEINFO
    Set PropOleObject = This
    Set PropOleInPlaceSite = PropOleObject.GetClientSite
    If PropOleInPlaceSite Is Nothing Then Exit Sub
    PropOleInPlaceSite.GetWindowContext PropOleInPlaceFrame, PropOleInPlaceUIWindow, VarPtr(PosRect), VarPtr(ClipRect), VarPtr(FrameInfo)
    If PropOleInPlaceFrame Is Nothing Then Exit Sub
    If VTableIPAOData.RefCount > 0 And VTableIsInIDE() = False Then
        With VTableIPAOData
            .VTable = GetVTableIPAO()
            Set .OriginalIOleIPAO = This
            Set .IOleIPAO = This
        End With
        CopyMemory ByVal VarPtr(PropOleInPlaceActiveObject), VarPtr(VTableIPAOData), 4
        PropOleInPlaceActiveObject.AddRef
    Else
        Set PropOleInPlaceActiveObject = This
    End If
    CallSetActiveObject ObjPtr(PropOleInPlaceFrame), PropOleInPlaceActiveObject
    If Not PropOleInPlaceUIWindow Is Nothing Then CallSetActiveObject ObjPtr(PropOleInPlaceUIWindow), PropOleInPlaceActiveObject
CATCH_EXCEPTION:
End Sub

Public Sub DeActivateIPAO(Optional ByVal This As Object = Nothing)
    On Error GoTo CATCH_EXCEPTION
    If VTableIPAOData.OriginalIOleIPAO Is Nothing Then Exit Sub
    If Not This Is Nothing Then
        If Not (VTableIPAOData.OriginalIOleIPAO Is This) Then Exit Sub
    End If
    Dim PropOleObject As OLEGuids.IOleObject
    Dim PropOleInPlaceSite As OLEGuids.IOleInPlaceSite
    Dim PropOleInPlaceFrame As OLEGuids.IOleInPlaceFrame
    Dim PropOleInPlaceUIWindow As OLEGuids.IOleInPlaceUIWindow
    Dim PosRect As OLEGuids.OLERECT
    Dim ClipRect As OLEGuids.OLERECT
    Dim FrameInfo As OLEGuids.OLEINPLACEFRAMEINFO
    Set PropOleObject = VTableIPAOData.OriginalIOleIPAO
    Set PropOleInPlaceSite = PropOleObject.GetClientSite
    If Not PropOleInPlaceSite Is Nothing Then
        PropOleInPlaceSite.GetWindowContext PropOleInPlaceFrame, PropOleInPlaceUIWindow, VarPtr(PosRect), VarPtr(ClipRect), VarPtr(FrameInfo)
        If Not PropOleInPlaceFrame Is Nothing Then CallSetActiveObject ObjPtr(PropOleInPlaceFrame), Nothing
        If Not PropOleInPlaceUIWindow Is Nothing Then CallSetActiveObject ObjPtr(PropOleInPlaceUIWindow), Nothing
    End If
CATCH_EXCEPTION:
    Set VTableIPAOData.OriginalIOleIPAO = Nothing
    Set VTableIPAOData.IOleIPAO = Nothing
End Sub

Private Sub CallSetActiveObject(ByVal pUIWindow As Long, ByVal ActiveObj As OLEGuids.IOleInPlaceActiveObject)
    If pUIWindow = 0 Then Exit Sub
    Dim vParam(0 To 1) As Variant
    Dim vType(0 To 1) As Integer
    Dim vPtr(0 To 1) As Long
    Dim RetVal As Variant
    If ActiveObj Is Nothing Then
        vParam(0) = CLng(0)
    Else
        vParam(0) = CLng(ObjPtr(ActiveObj))
    End If
    vParam(1) = CLng(0)
    vType(0) = vbLong
    vType(1) = vbLong
    vPtr(0) = VarPtr(vParam(0))
    vPtr(1) = VarPtr(vParam(1))
    DispCallFunc pUIWindow, 8 * 4, CC_STDCALL, vbLong, 2, VarPtr(vType(0)), VarPtr(vPtr(0)), RetVal
End Sub

Private Function GetVTableIPAO() As Long
    If VTableIPAO(0) = 0 Then
        VTableIPAO(0) = ProcPtr(AddressOf IOleIPAO_QueryInterface)
        VTableIPAO(1) = ProcPtr(AddressOf IOleIPAO_AddRef)
        VTableIPAO(2) = ProcPtr(AddressOf IOleIPAO_Release)
        VTableIPAO(3) = ProcPtr(AddressOf IOleIPAO_GetWindow)
        VTableIPAO(4) = ProcPtr(AddressOf IOleIPAO_ContextSensitiveHelp)
        VTableIPAO(5) = ProcPtr(AddressOf IOleIPAO_TranslateAccelerator)
        VTableIPAO(6) = ProcPtr(AddressOf IOleIPAO_OnFrameWindowActivate)
        VTableIPAO(7) = ProcPtr(AddressOf IOleIPAO_OnDocWindowActivate)
        VTableIPAO(8) = ProcPtr(AddressOf IOleIPAO_ResizeBorder)
        VTableIPAO(9) = ProcPtr(AddressOf IOleIPAO_EnableModeless)
    End If
    GetVTableIPAO = VarPtr(VTableIPAO(0))
End Function

Private Function IOleIPAO_QueryInterface(ByRef This As VTableIPAODataStruct, ByRef IID As OLEGuids.OLECLSID, ByRef pvObj As Long) As Long
    If VarPtr(pvObj) = 0 Then
        IOleIPAO_QueryInterface = E_POINTER
        Exit Function
    End If
    pvObj = 0
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_QueryInterface = E_UNEXPECTED
        Exit Function
    End If
    ' IID_IOleInPlaceActiveObject = {00000117-0000-0000-C000-000000000046}
    If IID.Data1 = &H117 And IID.Data2 = &H0 And IID.Data3 = &H0 Then
        If IID.Data4(0) = &HC0 And IID.Data4(1) = &H0 And IID.Data4(2) = &H0 And IID.Data4(3) = &H0 _
            And IID.Data4(4) = &H0 And IID.Data4(5) = &H0 And IID.Data4(6) = &H0 And IID.Data4(7) = &H46 Then
            pvObj = VarPtr(This)
            IOleIPAO_AddRef This
            IOleIPAO_QueryInterface = S_OK
        Else
            IOleIPAO_QueryInterface = This.OriginalIOleIPAO.QueryInterface(VarPtr(IID), pvObj)
        End If
    Else
        IOleIPAO_QueryInterface = This.OriginalIOleIPAO.QueryInterface(VarPtr(IID), pvObj)
    End If
End Function

Private Function IOleIPAO_AddRef(ByRef This As VTableIPAODataStruct) As Long
    If This.OriginalIOleIPAO Is Nothing Then Exit Function
    IOleIPAO_AddRef = This.OriginalIOleIPAO.AddRef
End Function

Private Function IOleIPAO_Release(ByRef This As VTableIPAODataStruct) As Long
    If This.OriginalIOleIPAO Is Nothing Then Exit Function
    IOleIPAO_Release = This.OriginalIOleIPAO.Release
End Function

Private Function IOleIPAO_GetWindow(ByRef This As VTableIPAODataStruct, ByRef hWnd As Long) As Long
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_GetWindow = E_UNEXPECTED
        Exit Function
    End If
    IOleIPAO_GetWindow = This.OriginalIOleIPAO.GetWindow(hWnd)
End Function

Private Function IOleIPAO_ContextSensitiveHelp(ByRef This As VTableIPAODataStruct, ByVal EnterMode As Long) As Long
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_ContextSensitiveHelp = E_UNEXPECTED
        Exit Function
    End If
    IOleIPAO_ContextSensitiveHelp = This.OriginalIOleIPAO.ContextSensitiveHelp(EnterMode)
End Function

Private Function IOleIPAO_TranslateAccelerator(ByRef This As VTableIPAODataStruct, ByRef Msg As OLEGuids.OLEACCELMSG) As Long
    If VarPtr(Msg) = 0 Then
        IOleIPAO_TranslateAccelerator = E_INVALIDARG
        Exit Function
    End If
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_TranslateAccelerator = E_UNEXPECTED
        Exit Function
    End If
    If This.IOleIPAO Is Nothing Then
        IOleIPAO_TranslateAccelerator = This.OriginalIOleIPAO.TranslateAccelerator(VarPtr(Msg))
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Dim Handled As Boolean
    IOleIPAO_TranslateAccelerator = S_OK
    This.IOleIPAO.TranslateAccelerator Handled, IOleIPAO_TranslateAccelerator, Msg.hWnd, Msg.Message, Msg.wParam, Msg.lParam, GetShiftStateFromMsg()
    If Handled = False Then IOleIPAO_TranslateAccelerator = This.OriginalIOleIPAO.TranslateAccelerator(VarPtr(Msg))
    Exit Function
CATCH_EXCEPTION:
    IOleIPAO_TranslateAccelerator = This.OriginalIOleIPAO.TranslateAccelerator(VarPtr(Msg))
End Function

Private Function IOleIPAO_OnFrameWindowActivate(ByRef This As VTableIPAODataStruct, ByVal Activate As Long) As Long
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_OnFrameWindowActivate = E_UNEXPECTED
        Exit Function
    End If
    IOleIPAO_OnFrameWindowActivate = This.OriginalIOleIPAO.OnFrameWindowActivate(Activate)
End Function

Private Function IOleIPAO_OnDocWindowActivate(ByRef This As VTableIPAODataStruct, ByVal Activate As Long) As Long
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_OnDocWindowActivate = E_UNEXPECTED
        Exit Function
    End If
    IOleIPAO_OnDocWindowActivate = This.OriginalIOleIPAO.OnDocWindowActivate(Activate)
End Function

Private Function IOleIPAO_ResizeBorder(ByRef This As VTableIPAODataStruct, ByRef RC As OLEGuids.OLERECT, ByVal UIWindow As OLEGuids.IOleInPlaceUIWindow, ByVal FrameWindow As Long) As Long
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_ResizeBorder = E_UNEXPECTED
        Exit Function
    End If
    IOleIPAO_ResizeBorder = This.OriginalIOleIPAO.ResizeBorder(VarPtr(RC), UIWindow, FrameWindow)
End Function

Private Function IOleIPAO_EnableModeless(ByRef This As VTableIPAODataStruct, ByVal Enable As Long) As Long
    If This.OriginalIOleIPAO Is Nothing Then
        IOleIPAO_EnableModeless = E_UNEXPECTED
        Exit Function
    End If
    IOleIPAO_EnableModeless = This.OriginalIOleIPAO.EnableModeless(Enable)
End Function

Private Sub ReplaceInPlaceObject(ByVal This As OLEGuids.IOleInPlaceObject)
    Dim pCur As Long
    Dim pNew As Long
    If VTableIsInIDE() Then Exit Sub
    If This Is Nothing Then Exit Sub
    CopyMemory pCur, ByVal ObjPtr(This), 4
    If VTableInPlaceObject(0) <> 0 And pCur = VarPtr(VTableInPlaceObject(0)) Then Exit Sub
    If OriginalVTableInPlaceObject = 0 Then OriginalVTableInPlaceObject = pCur
    pNew = GetVTableInPlaceObject()
    CopyMemory ByVal ObjPtr(This), pNew, 4
End Sub

Private Sub RestoreInPlaceObject(ByVal This As OLEGuids.IOleInPlaceObject)
    Dim pCur As Long
    If VTableIsInIDE() Then Exit Sub
    If This Is Nothing Or OriginalVTableInPlaceObject = 0 Then Exit Sub
    CopyMemory pCur, ByVal ObjPtr(This), 4
    If VTableInPlaceObject(0) <> 0 And pCur = VarPtr(VTableInPlaceObject(0)) Then
        CopyMemory ByVal ObjPtr(This), OriginalVTableInPlaceObject, 4
    End If
End Sub

Private Function GetVTableInPlaceObject() As Long
    If VTableInPlaceObject(0) = 0 Then
        If OriginalVTableInPlaceObject <> 0 Then CopyMemory VTableInPlaceObject(0), ByVal OriginalVTableInPlaceObject, 9 * 4
        VTableInPlaceObject(6) = ProcPtr(AddressOf InPlaceObject_UIDeactivate)
    End If
    GetVTableInPlaceObject = VarPtr(VTableInPlaceObject(0))
End Function

Private Function InPlaceObject_UIDeactivate(ByRef This As Long) As Long
    If OriginalVTableInPlaceObject = 0 Then
        InPlaceObject_UIDeactivate = E_UNEXPECTED
        Exit Function
    End If
    InPlaceObject_UIDeactivate = Original_InPlaceObject_UIDeactivate(This)
    If InPlaceObject_UIDeactivate = S_OK Then Call DeActivateIPAO
End Function

Private Function Original_InPlaceObject_UIDeactivate(ByRef This As Long) As Long
    If OriginalVTableInPlaceObject <> 0 Then
        Dim RetVal As Variant, hResult As Long
        This = OriginalVTableInPlaceObject
        hResult = DispCallFunc(VarPtr(This), 6 * 4, CC_STDCALL, vbLong, 0, 0, 0, RetVal)
        This = GetVTableInPlaceObject()
        If hResult = S_OK Then
            Original_InPlaceObject_UIDeactivate = CLng(RetVal)
        Else
            Original_InPlaceObject_UIDeactivate = hResult
        End If
    Else
        Original_InPlaceObject_UIDeactivate = E_UNEXPECTED
    End If
End Function

Private Sub ReplaceIOleControl(ByVal This As OLEGuids.IOleControl)
    Dim pCur As Long
    Dim pNew As Long
    If VTableIsInIDE() Then Exit Sub
    If This Is Nothing Then Exit Sub
    CopyMemory pCur, ByVal ObjPtr(This), 4
    If VTableControl(0) <> 0 And pCur = VarPtr(VTableControl(0)) Then Exit Sub
    If OriginalVTableControl = 0 Then OriginalVTableControl = pCur
    pNew = GetVTableControl()
    CopyMemory ByVal ObjPtr(This), pNew, 4
End Sub

Private Sub RestoreIOleControl(ByVal This As OLEGuids.IOleControl)
    Dim pCur As Long
    If VTableIsInIDE() Then Exit Sub
    If This Is Nothing Or OriginalVTableControl = 0 Then Exit Sub
    CopyMemory pCur, ByVal ObjPtr(This), 4
    If VTableControl(0) <> 0 And pCur = VarPtr(VTableControl(0)) Then
        CopyMemory ByVal ObjPtr(This), OriginalVTableControl, 4
    End If
End Sub

Public Sub OnControlInfoChanged(ByVal This As Object, Optional ByVal OnFocus As Boolean)
    If This Is Nothing Then Exit Sub
    On Error GoTo CATCH_EXCEPTION
    Dim PropOleObject As OLEGuids.IOleObject
    Dim PropOleControlSite As OLEGuids.IOleControlSite
    Set PropOleObject = This
    Set PropOleControlSite = PropOleObject.GetClientSite
    If PropOleControlSite Is Nothing Then Exit Sub
    PropOleControlSite.OnControlInfoChanged
    If OnFocus = True Then PropOleControlSite.OnFocus 1
CATCH_EXCEPTION:
End Sub

Private Function GetVTableControl() As Long
    If VTableControl(0) = 0 Then
        If OriginalVTableControl <> 0 Then
            CopyMemory VTableControl(0), ByVal OriginalVTableControl, 12
        Else
            VTableControl(0) = ProcPtr(AddressOf IOleControl_QueryInterface)
            VTableControl(1) = ProcPtr(AddressOf IOleControl_AddRef)
            VTableControl(2) = ProcPtr(AddressOf IOleControl_Release)
        End If
        VTableControl(3) = ProcPtr(AddressOf IOleControl_GetControlInfo)
        VTableControl(4) = ProcPtr(AddressOf IOleControl_OnMnemonic)
        VTableControl(5) = ProcPtr(AddressOf IOleControl_OnAmbientPropertyChange)
        If OriginalVTableControl <> 0 Then
            CopyMemory VTableControl(6), ByVal UnsignedAdd(OriginalVTableControl, 24), 4
        Else
            VTableControl(6) = ProcPtr(AddressOf IOleControl_FreezeEvents)
        End If
    End If
    GetVTableControl = VarPtr(VTableControl(0))
End Function

Private Function IOleControl_QueryInterface(ByRef This As Long, ByRef IID As OLEGuids.OLECLSID, ByRef pvObj As Long) As Long
    If VarPtr(pvObj) = 0 Then
        IOleControl_QueryInterface = E_POINTER
        Exit Function
    End If
    pvObj = 0
    If OriginalVTableControl <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        This = OriginalVTableControl
        CopyMemory IUnk, VarPtr(This), 4
        IOleControl_QueryInterface = IUnk.QueryInterface(VarPtr(IID), pvObj)
        CopyMemory IUnk, 0&, 4
        This = GetVTableControl()
    Else
        IOleControl_QueryInterface = E_UNEXPECTED
    End If
End Function

Private Function IOleControl_AddRef(ByRef This As Long) As Long
    If OriginalVTableControl <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        This = OriginalVTableControl
        CopyMemory IUnk, VarPtr(This), 4
        IOleControl_AddRef = IUnk.AddRef()
        CopyMemory IUnk, 0&, 4
        This = GetVTableControl()
    End If
End Function

Private Function IOleControl_Release(ByRef This As Long) As Long
    If OriginalVTableControl <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        This = OriginalVTableControl
        CopyMemory IUnk, VarPtr(This), 4
        IOleControl_Release = IUnk.Release()
        CopyMemory IUnk, 0&, 4
        This = GetVTableControl()
    End If
End Function

Private Function IOleControl_GetControlInfo(ByRef This As Long, ByRef CI As OLEGuids.OLECONTROLINFO) As Long
    If VarPtr(CI) = 0 Then
        IOleControl_GetControlInfo = E_POINTER
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Dim ShadowIOleControlVB As OLEGuids.IOleControlVB, Handled As Boolean
    Set ShadowIOleControlVB = ObjFromPtr(VarPtr(This))
    If ShadowIOleControlVB Is Nothing Then
        IOleControl_GetControlInfo = Original_IOleControl_GetControlInfo(This, CI)
        Exit Function
    End If
    CI.cb = LenB(CI)
    ShadowIOleControlVB.GetControlInfo Handled, CI.cAccel, CI.hAccel, CI.dwFlags
    If Handled = False Then
        IOleControl_GetControlInfo = Original_IOleControl_GetControlInfo(This, CI)
    Else
        If CI.cAccel > 0 And CI.hAccel = 0 Then
            IOleControl_GetControlInfo = E_OUTOFMEMORY
        Else
            IOleControl_GetControlInfo = S_OK
        End If
    End If
    Exit Function
CATCH_EXCEPTION:
    IOleControl_GetControlInfo = Original_IOleControl_GetControlInfo(This, CI)
End Function

Private Function IOleControl_OnMnemonic(ByRef This As Long, ByRef Msg As OLEGuids.OLEACCELMSG) As Long
    If VarPtr(Msg) = 0 Then
        IOleControl_OnMnemonic = E_INVALIDARG
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Dim ShadowIOleControlVB As OLEGuids.IOleControlVB, Handled As Boolean
    Set ShadowIOleControlVB = ObjFromPtr(VarPtr(This))
    If ShadowIOleControlVB Is Nothing Then
        IOleControl_OnMnemonic = Original_IOleControl_OnMnemonic(This, Msg)
        Exit Function
    End If
    ShadowIOleControlVB.OnMnemonic Handled, Msg.hWnd, Msg.Message, Msg.wParam, Msg.lParam, GetShiftStateFromMsg()
    If Handled = False Then
        IOleControl_OnMnemonic = Original_IOleControl_OnMnemonic(This, Msg)
    Else
        IOleControl_OnMnemonic = S_OK
    End If
    Exit Function
CATCH_EXCEPTION:
    IOleControl_OnMnemonic = Original_IOleControl_OnMnemonic(This, Msg)
End Function

Private Function IOleControl_OnAmbientPropertyChange(ByRef This As Long, ByVal DispID As Long) As Long
    IOleControl_OnAmbientPropertyChange = Original_IOleControl_OnAmbientPropertyChange(This, DispID)
End Function

Private Function IOleControl_FreezeEvents(ByRef This As Long, ByVal bFreeze As Long) As Long
    IOleControl_FreezeEvents = Original_IOleControl_FreezeEvents(This, bFreeze)
End Function

Private Function Original_IOleControl_GetControlInfo(ByRef This As Long, ByRef CI As OLEGuids.OLECONTROLINFO) As Long
    If OriginalVTableControl <> 0 Then
        Dim ShadowIOleControl As OLEGuids.IOleControl
        This = OriginalVTableControl
        CopyMemory ShadowIOleControl, VarPtr(This), 4
        Original_IOleControl_GetControlInfo = ShadowIOleControl.GetControlInfo(CI)
        CopyMemory ShadowIOleControl, 0&, 4
        This = GetVTableControl()
    Else
        Original_IOleControl_GetControlInfo = E_NOTIMPL
    End If
End Function

Private Function Original_IOleControl_OnMnemonic(ByRef This As Long, ByRef Msg As OLEGuids.OLEACCELMSG) As Long
    If OriginalVTableControl <> 0 Then
        Dim ShadowIOleControl As OLEGuids.IOleControl
        This = OriginalVTableControl
        CopyMemory ShadowIOleControl, VarPtr(This), 4
        Original_IOleControl_OnMnemonic = ShadowIOleControl.OnMnemonic(Msg)
        CopyMemory ShadowIOleControl, 0&, 4
        This = GetVTableControl()
    Else
        Original_IOleControl_OnMnemonic = E_NOTIMPL
    End If
End Function

Private Function Original_IOleControl_OnAmbientPropertyChange(ByRef This As Long, ByVal DispID As Long) As Long
    If OriginalVTableControl <> 0 Then
        Dim ShadowIOleControl As OLEGuids.IOleControl
        This = OriginalVTableControl
        CopyMemory ShadowIOleControl, VarPtr(This), 4
        ShadowIOleControl.OnAmbientPropertyChange DispID
        CopyMemory ShadowIOleControl, 0&, 4
        This = GetVTableControl()
    End If
    ' This function returns S_OK in all cases.
    Original_IOleControl_OnAmbientPropertyChange = S_OK
End Function

Private Function Original_IOleControl_FreezeEvents(ByRef This As Long, ByVal bFreeze As Long) As Long
    If OriginalVTableControl <> 0 Then
        Dim ShadowIOleControl As OLEGuids.IOleControl
        This = OriginalVTableControl
        CopyMemory ShadowIOleControl, VarPtr(This), 4
        ShadowIOleControl.FreezeEvents bFreeze
        CopyMemory ShadowIOleControl, 0&, 4
        This = GetVTableControl()
    End If
    ' This function returns S_OK in all cases.
    Original_IOleControl_FreezeEvents = S_OK
End Function

Private Sub ReplaceIPPB(ByVal This As OLEGuids.IPerPropertyBrowsing)
    Dim pCur As Long
    Dim pNew As Long
    If VTableIsInIDE() Then Exit Sub
    If This Is Nothing Then Exit Sub
    CopyMemory pCur, ByVal ObjPtr(This), 4
    If VTablePPB(0) <> 0 And pCur = VarPtr(VTablePPB(0)) Then Exit Sub
    If OriginalVTablePPB = 0 Then OriginalVTablePPB = pCur
    pNew = GetVTablePPB()
    CopyMemory ByVal ObjPtr(This), pNew, 4
End Sub

Private Sub RestoreIPPB(ByVal This As OLEGuids.IPerPropertyBrowsing)
    Dim pCur As Long
    If VTableIsInIDE() Then Exit Sub
    If This Is Nothing Or OriginalVTablePPB = 0 Then Exit Sub
    CopyMemory pCur, ByVal ObjPtr(This), 4
    If VTablePPB(0) <> 0 And pCur = VarPtr(VTablePPB(0)) Then
        CopyMemory ByVal ObjPtr(This), OriginalVTablePPB, 4
    End If
End Sub

Public Function GetDispID(ByVal This As Object, ByRef MethodName As String) As Long
    If This Is Nothing Then Exit Function
    Dim IID_NULL As OLEGuids.OLECLSID
    Dim lpName As Long
    Dim DispID As Long
    Dim vParam(0 To 4) As Variant
    Dim vType(0 To 4) As Integer
    Dim vPtr(0 To 4) As Long
    Dim RetVal As Variant
    Dim hResult As Long
    Dim i As Long
    lpName = StrPtr(MethodName)
    vParam(0) = CLng(VarPtr(IID_NULL))
    vParam(1) = CLng(VarPtr(lpName))
    vParam(2) = CLng(1)
    vParam(3) = CLng(0)
    vParam(4) = CLng(VarPtr(DispID))
    For i = 0 To 4
        vType(i) = vbLong
        vPtr(i) = VarPtr(vParam(i))
    Next i
    hResult = DispCallFunc(ObjPtr(This), 5 * 4, CC_STDCALL, vbLong, 5, VarPtr(vType(0)), VarPtr(vPtr(0)), RetVal)
    If hResult = S_OK Then
        If CLng(RetVal) = S_OK Then GetDispID = DispID
    End If
End Function

Private Function GetVTablePPB() As Long
    If VTablePPB(0) = 0 Then
        If OriginalVTablePPB <> 0 Then
            CopyMemory VTablePPB(0), ByVal OriginalVTablePPB, 12
        Else
            VTablePPB(0) = ProcPtr(AddressOf IPPB_QueryInterface)
            VTablePPB(1) = ProcPtr(AddressOf IPPB_AddRef)
            VTablePPB(2) = ProcPtr(AddressOf IPPB_Release)
        End If
        VTablePPB(3) = ProcPtr(AddressOf IPPB_GetDisplayString)
        If OriginalVTablePPB <> 0 Then
            CopyMemory VTablePPB(4), ByVal UnsignedAdd(OriginalVTablePPB, 16), 4
        Else
            VTablePPB(4) = ProcPtr(AddressOf IPPB_MapPropertyToPage)
        End If
        VTablePPB(5) = ProcPtr(AddressOf IPPB_GetPredefinedStrings)
        VTablePPB(6) = ProcPtr(AddressOf IPPB_GetPredefinedValue)
    End If
    GetVTablePPB = VarPtr(VTablePPB(0))
End Function

Private Function IPPB_QueryInterface(ByRef This As Long, ByRef IID As OLEGuids.OLECLSID, ByRef pvObj As Long) As Long
    If VarPtr(pvObj) = 0 Then
        IPPB_QueryInterface = E_POINTER
        Exit Function
    End If
    pvObj = 0
    If OriginalVTablePPB <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        This = OriginalVTablePPB
        CopyMemory IUnk, VarPtr(This), 4
        IPPB_QueryInterface = IUnk.QueryInterface(VarPtr(IID), pvObj)
        CopyMemory IUnk, 0&, 4
        This = GetVTablePPB()
    Else
        IPPB_QueryInterface = E_UNEXPECTED
    End If
End Function

Private Function IPPB_AddRef(ByRef This As Long) As Long
    If OriginalVTablePPB <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        This = OriginalVTablePPB
        CopyMemory IUnk, VarPtr(This), 4
        IPPB_AddRef = IUnk.AddRef()
        CopyMemory IUnk, 0&, 4
        This = GetVTablePPB()
    End If
End Function

Private Function IPPB_Release(ByRef This As Long) As Long
    If OriginalVTablePPB <> 0 Then
        Dim IUnk As OLEGuids.IUnknownUnrestricted
        This = OriginalVTablePPB
        CopyMemory IUnk, VarPtr(This), 4
        IPPB_Release = IUnk.Release()
        CopyMemory IUnk, 0&, 4
        This = GetVTablePPB()
    End If
End Function

Private Function IPPB_GetDisplayString(ByRef This As Long, ByVal DispID As Long, ByRef pDisplayName As Long) As Long
    If VarPtr(pDisplayName) = 0 Then
        IPPB_GetDisplayString = E_POINTER
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Dim ShadowIPerPropertyBrowsingVB As OLEGuids.IPerPropertyBrowsingVB, Handled As Boolean, DisplayName As String
    Set ShadowIPerPropertyBrowsingVB = ObjFromPtr(VarPtr(This))
    If ShadowIPerPropertyBrowsingVB Is Nothing Then
        IPPB_GetDisplayString = Original_IPPB_GetDisplayString(This, DispID, pDisplayName)
        Exit Function
    End If
    ShadowIPerPropertyBrowsingVB.GetDisplayString Handled, DispID, DisplayName
    If Handled = False Then
        IPPB_GetDisplayString = Original_IPPB_GetDisplayString(This, DispID, pDisplayName)
    Else
        pDisplayName = SysAllocString(StrPtr(DisplayName))
        If pDisplayName = 0 Then
            IPPB_GetDisplayString = E_OUTOFMEMORY
        Else
            IPPB_GetDisplayString = S_OK
        End If
    End If
    Exit Function
CATCH_EXCEPTION:
    IPPB_GetDisplayString = Original_IPPB_GetDisplayString(This, DispID, pDisplayName)
End Function

Private Function IPPB_MapPropertyToPage(ByRef This As Long, ByVal DispID As Long, ByRef pCLSID As OLEGuids.OLECLSID) As Long
    IPPB_MapPropertyToPage = Original_IPPB_MapPropertyToPage(This, DispID, pCLSID)
End Function

Private Function IPPB_GetPredefinedStrings(ByRef This As Long, ByVal DispID As Long, ByRef pCaStringsOut As OLEGuids.OLECALPOLESTR, ByRef pCaCookiesOut As OLEGuids.OLECADWORD) As Long
    If VarPtr(pCaStringsOut) = 0 Or VarPtr(pCaCookiesOut) = 0 Then
        IPPB_GetPredefinedStrings = E_POINTER
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Dim StringsOutArray() As String, CookiesOutArray() As Long
    Dim ShadowIPerPropertyBrowsingVB As OLEGuids.IPerPropertyBrowsingVB, Handled As Boolean
    ReDim StringsOutArray(0) As String
    ReDim CookiesOutArray(0) As Long
    Set ShadowIPerPropertyBrowsingVB = ObjFromPtr(VarPtr(This))
    If ShadowIPerPropertyBrowsingVB Is Nothing Then
        IPPB_GetPredefinedStrings = Original_IPPB_GetPredefinedStrings(This, DispID, pCaStringsOut, pCaCookiesOut)
        Exit Function
    End If
    ShadowIPerPropertyBrowsingVB.GetPredefinedStrings Handled, DispID, StringsOutArray(), CookiesOutArray()
    If Handled = False Or UBound(StringsOutArray()) <= 0 Then
        IPPB_GetPredefinedStrings = Original_IPPB_GetPredefinedStrings(This, DispID, pCaStringsOut, pCaCookiesOut)
    Else
        Dim cElems As Long, pStrings As Long, pCookies As Long
        Dim nElemCount As Long, i As Long
        Dim cbStr As Long, lpString As Long, ZeroChar As Integer
        cElems = UBound(StringsOutArray())
        If UBound(CookiesOutArray()) <> cElems Then ReDim Preserve CookiesOutArray(cElems) As Long
        pStrings = CoTaskMemAlloc(cElems * 4)
        pCookies = CoTaskMemAlloc(cElems * 4)
        If pStrings = 0 Or pCookies = 0 Then
            If pStrings <> 0 Then CoTaskMemFree pStrings
            If pCookies <> 0 Then CoTaskMemFree pCookies
            pCaStringsOut.cElems = 0
            pCaStringsOut.pElems = 0
            pCaCookiesOut.cElems = 0
            pCaCookiesOut.pElems = 0
            IPPB_GetPredefinedStrings = E_OUTOFMEMORY
            Exit Function
        End If
        For nElemCount = 0 To cElems - 1
            cbStr = (Len(StringsOutArray(nElemCount)) + 1) * 2
            lpString = CoTaskMemAlloc(cbStr)
            If lpString = 0 Then
                For i = 0 To nElemCount - 1
                    CopyMemory lpString, ByVal UnsignedAdd(pStrings, i * 4), 4
                    If lpString <> 0 Then CoTaskMemFree lpString
                Next i
                CoTaskMemFree pStrings
                CoTaskMemFree pCookies
                pCaStringsOut.cElems = 0
                pCaStringsOut.pElems = 0
                pCaCookiesOut.cElems = 0
                pCaCookiesOut.pElems = 0
                IPPB_GetPredefinedStrings = E_OUTOFMEMORY
                Exit Function
            End If
            If StrPtr(StringsOutArray(nElemCount)) <> 0 Then
                CopyMemory ByVal lpString, ByVal StrPtr(StringsOutArray(nElemCount)), cbStr
            Else
                CopyMemory ByVal lpString, ZeroChar, 2
            End If
            CopyMemory ByVal UnsignedAdd(pStrings, nElemCount * 4), lpString, 4
            CopyMemory ByVal UnsignedAdd(pCookies, nElemCount * 4), CookiesOutArray(nElemCount), 4
        Next nElemCount
        pCaStringsOut.cElems = cElems
        pCaStringsOut.pElems = pStrings
        pCaCookiesOut.cElems = cElems
        pCaCookiesOut.pElems = pCookies
        IPPB_GetPredefinedStrings = S_OK
    End If
    Exit Function
CATCH_EXCEPTION:
    IPPB_GetPredefinedStrings = Original_IPPB_GetPredefinedStrings(This, DispID, pCaStringsOut, pCaCookiesOut)
End Function

Private Function IPPB_GetPredefinedValue(ByRef This As Long, ByVal DispID As Long, ByVal dwCookie As Long, ByRef pVarOut As Variant) As Long
    If VarPtr(pVarOut) = 0 Then
        IPPB_GetPredefinedValue = E_POINTER
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Dim ShadowIPerPropertyBrowsingVB As OLEGuids.IPerPropertyBrowsingVB, Handled As Boolean
    Set ShadowIPerPropertyBrowsingVB = ObjFromPtr(VarPtr(This))
    If ShadowIPerPropertyBrowsingVB Is Nothing Then
        IPPB_GetPredefinedValue = Original_IPPB_GetPredefinedValue(This, DispID, dwCookie, pVarOut)
        Exit Function
    End If
    ShadowIPerPropertyBrowsingVB.GetPredefinedValue Handled, DispID, dwCookie, pVarOut
    If Handled = False Then
        IPPB_GetPredefinedValue = Original_IPPB_GetPredefinedValue(This, DispID, dwCookie, pVarOut)
    Else
        IPPB_GetPredefinedValue = S_OK
    End If
    Exit Function
CATCH_EXCEPTION:
    IPPB_GetPredefinedValue = Original_IPPB_GetPredefinedValue(This, DispID, dwCookie, pVarOut)
End Function

Private Function Original_IPPB_GetDisplayString(ByRef This As Long, ByVal DispID As Long, ByRef pDisplayName As Long) As Long
    If OriginalVTablePPB <> 0 Then
        Dim ShadowIPPB As OLEGuids.IPerPropertyBrowsing
        This = OriginalVTablePPB
        CopyMemory ShadowIPPB, VarPtr(This), 4
        Original_IPPB_GetDisplayString = ShadowIPPB.GetDisplayString(DispID, pDisplayName)
        CopyMemory ShadowIPPB, 0&, 4
        This = GetVTablePPB()
    Else
        Original_IPPB_GetDisplayString = E_NOTIMPL
    End If
End Function

Private Function Original_IPPB_MapPropertyToPage(ByRef This As Long, ByVal DispID As Long, ByRef pCLSID As OLEGuids.OLECLSID) As Long
    If OriginalVTablePPB <> 0 Then
        Dim ShadowIPPB As OLEGuids.IPerPropertyBrowsing
        This = OriginalVTablePPB
        CopyMemory ShadowIPPB, VarPtr(This), 4
        Original_IPPB_MapPropertyToPage = ShadowIPPB.MapPropertyToPage(DispID, pCLSID)
        CopyMemory ShadowIPPB, 0&, 4
        This = GetVTablePPB()
    Else
        Original_IPPB_MapPropertyToPage = E_NOTIMPL
    End If
End Function

Private Function Original_IPPB_GetPredefinedStrings(ByRef This As Long, ByVal DispID As Long, ByRef pCaStringsOut As OLEGuids.OLECALPOLESTR, ByRef pCaCookiesOut As OLEGuids.OLECADWORD) As Long
    If OriginalVTablePPB <> 0 Then
        Dim ShadowIPPB As OLEGuids.IPerPropertyBrowsing
        This = OriginalVTablePPB
        CopyMemory ShadowIPPB, VarPtr(This), 4
        Original_IPPB_GetPredefinedStrings = ShadowIPPB.GetPredefinedStrings(DispID, pCaStringsOut, pCaCookiesOut)
        CopyMemory ShadowIPPB, 0&, 4
        This = GetVTablePPB()
    Else
        Original_IPPB_GetPredefinedStrings = E_NOTIMPL
    End If
End Function

Private Function Original_IPPB_GetPredefinedValue(ByRef This As Long, ByVal DispID As Long, ByVal dwCookie As Long, ByRef pVarOut As Variant) As Long
    If OriginalVTablePPB <> 0 Then
        Dim ShadowIPPB As OLEGuids.IPerPropertyBrowsing
        This = OriginalVTablePPB
        CopyMemory ShadowIPPB, VarPtr(This), 4
        Original_IPPB_GetPredefinedValue = ShadowIPPB.GetPredefinedValue(DispID, dwCookie, pVarOut)
        CopyMemory ShadowIPPB, 0&, 4
        This = GetVTablePPB()
    Else
        Original_IPPB_GetPredefinedValue = E_NOTIMPL
    End If
End Function

Public Function GetNewEnum(ByVal This As Object, ByVal Upper As Long, ByVal Lower As Long) As IEnumVARIANT
    If This Is Nothing Then Exit Function
    Dim VTableEnumVARIANTData As VTableEnumVARIANTDataStruct
    With VTableEnumVARIANTData
        .VTable = GetVTableEnumVARIANT()
        .RefCount = 1
        Set .Enumerable = This
        .Lower = Lower
        .Index = Lower
        .Count = Upper
        Dim hMem As Long
        hMem = CoTaskMemAlloc(LenB(VTableEnumVARIANTData))
        If hMem <> 0 Then
            CopyMemory ByVal hMem, VTableEnumVARIANTData, LenB(VTableEnumVARIANTData)
            CopyMemory ByVal VarPtr(GetNewEnum), hMem, 4
            CopyMemory ByVal VarPtr(.Enumerable), 0&, 4
        End If
    End With
End Function

Private Function GetVTableEnumVARIANT() As Long
    If VTableEnumVARIANT(0) = 0 Then
        VTableEnumVARIANT(0) = ProcPtr(AddressOf IEnumVARIANT_QueryInterface)
        VTableEnumVARIANT(1) = ProcPtr(AddressOf IEnumVARIANT_AddRef)
        VTableEnumVARIANT(2) = ProcPtr(AddressOf IEnumVARIANT_Release)
        VTableEnumVARIANT(3) = ProcPtr(AddressOf IEnumVARIANT_Next)
        VTableEnumVARIANT(4) = ProcPtr(AddressOf IEnumVARIANT_Skip)
        VTableEnumVARIANT(5) = ProcPtr(AddressOf IEnumVARIANT_Reset)
        VTableEnumVARIANT(6) = ProcPtr(AddressOf IEnumVARIANT_Clone)
    End If
    GetVTableEnumVARIANT = VarPtr(VTableEnumVARIANT(0))
End Function

Private Function IEnumVARIANT_QueryInterface(ByRef This As VTableEnumVARIANTDataStruct, ByRef IID As OLEGuids.OLECLSID, ByRef pvObj As Long) As Long
    If VarPtr(pvObj) = 0 Then
        IEnumVARIANT_QueryInterface = E_POINTER
        Exit Function
    End If
    pvObj = 0
    ' IID_IUnknown    = {00000000-0000-0000-C000-000000000046}
    ' IID_IEnumVARIANT = {00020404-0000-0000-C000-000000000046}
    If (IID.Data1 = &H20404 Or IID.Data1 = &H0) And IID.Data2 = &H0 And IID.Data3 = &H0 Then
        If IID.Data4(0) = &HC0 And IID.Data4(1) = &H0 And IID.Data4(2) = &H0 And IID.Data4(3) = &H0 _
            And IID.Data4(4) = &H0 And IID.Data4(5) = &H0 And IID.Data4(6) = &H0 And IID.Data4(7) = &H46 Then
            pvObj = VarPtr(This)
            IEnumVARIANT_AddRef This
            IEnumVARIANT_QueryInterface = S_OK
        Else
            IEnumVARIANT_QueryInterface = E_NOINTERFACE
        End If
    Else
        IEnumVARIANT_QueryInterface = E_NOINTERFACE
    End If
End Function

Private Function IEnumVARIANT_AddRef(ByRef This As VTableEnumVARIANTDataStruct) As Long
    This.RefCount = This.RefCount + 1
    IEnumVARIANT_AddRef = This.RefCount
End Function

Private Function IEnumVARIANT_Release(ByRef This As VTableEnumVARIANTDataStruct) As Long
    This.RefCount = This.RefCount - 1
    IEnumVARIANT_Release = This.RefCount
    If IEnumVARIANT_Release <= 0 Then
        Set This.Enumerable = Nothing
        CoTaskMemFree VarPtr(This)
    End If
End Function

Private Function IEnumVARIANT_Next(ByRef This As VTableEnumVARIANTDataStruct, ByVal VntCount As Long, ByVal VntArrPtr As Long, ByRef pcvFetched As Long) As Long
    If VntCount <= 0 Then
        If VarPtr(pcvFetched) <> 0 Then pcvFetched = 0
        IEnumVARIANT_Next = S_OK
        Exit Function
    End If
    If VntArrPtr = 0 Then
        If VarPtr(pcvFetched) <> 0 Then pcvFetched = 0
        IEnumVARIANT_Next = E_INVALIDARG
        Exit Function
    End If
    If This.Enumerable Is Nothing Then
        If VarPtr(pcvFetched) <> 0 Then pcvFetched = 0
        IEnumVARIANT_Next = S_FALSE
        Exit Function
    End If
    On Error GoTo CATCH_EXCEPTION
    Const VARIANT_CB As Long = 16
    Dim Fetched As Long
    With This
        Do Until .Index > .Count
            VariantCopyToPtr VntArrPtr, .Enumerable(.Index)
            .Index = .Index + 1
            Fetched = Fetched + 1
            If Fetched = VntCount Then Exit Do
            VntArrPtr = UnsignedAdd(VntArrPtr, VARIANT_CB)
        Loop
    End With
    If Fetched = VntCount Then
        IEnumVARIANT_Next = S_OK
    Else
        IEnumVARIANT_Next = S_FALSE
    End If
    If VarPtr(pcvFetched) <> 0 Then pcvFetched = Fetched
    Exit Function
CATCH_EXCEPTION:
    If VarPtr(pcvFetched) <> 0 Then pcvFetched = 0
    IEnumVARIANT_Next = E_NOTIMPL
End Function

Private Function IEnumVARIANT_Skip(ByRef This As VTableEnumVARIANTDataStruct, ByVal VntCount As Long) As Long
    Dim Remaining As Long
    If VntCount <= 0 Then
        IEnumVARIANT_Skip = S_OK
        Exit Function
    End If
    If This.Index > This.Count Then
        IEnumVARIANT_Skip = S_FALSE
        Exit Function
    End If
    Remaining = (This.Count - This.Index) + 1
    If VntCount <= Remaining Then
        This.Index = This.Index + VntCount
        IEnumVARIANT_Skip = S_OK
    Else
        This.Index = This.Count + 1
        IEnumVARIANT_Skip = S_FALSE
    End If
End Function

Private Function IEnumVARIANT_Reset(ByRef This As VTableEnumVARIANTDataStruct) As Long
    This.Index = This.Lower
    IEnumVARIANT_Reset = S_OK
End Function

Private Function IEnumVARIANT_Clone(ByRef This As VTableEnumVARIANTDataStruct, ByRef ppEnum As IEnumVARIANT) As Long
    If VarPtr(ppEnum) = 0 Then
        IEnumVARIANT_Clone = E_POINTER
        Exit Function
    End If
    Set ppEnum = Nothing
    Dim CloneData As VTableEnumVARIANTDataStruct
    Dim hMem As Long
    With CloneData
        .VTable = GetVTableEnumVARIANT()
        .RefCount = 1
        Set .Enumerable = This.Enumerable
        .Lower = This.Lower
        .Index = This.Index
        .Count = This.Count
        hMem = CoTaskMemAlloc(LenB(CloneData))
        If hMem = 0 Then
            Set .Enumerable = Nothing
            IEnumVARIANT_Clone = E_OUTOFMEMORY
            Exit Function
        End If
        CopyMemory ByVal hMem, CloneData, LenB(CloneData)
        CopyMemory ByVal VarPtr(ppEnum), hMem, 4
        CopyMemory ByVal VarPtr(.Enumerable), 0&, 4
    End With
    IEnumVARIANT_Clone = S_OK
End Function

Private Function ObjFromPtr(ByVal ObjectPointer As Long) As OLEGuids.IUnknownUnrestricted
    If ObjectPointer <> 0 Then PtrToObj ObjFromPtr, ObjectPointer
End Function

Private Function ProcPtr(ByVal Address As Long) As Long
    ProcPtr = Address
End Function

Private Function UnsignedAdd(ByVal Start As Long, ByVal Incr As Long) As Long
    UnsignedAdd = ((Start Xor &H80000000) + Incr) Xor &H80000000
End Function

Private Function GetShiftStateFromMsg() As ShiftConstants
    If GetKeyState(vbKeyShift) < 0 Then GetShiftStateFromMsg = vbShiftMask
    If GetKeyState(vbKeyControl) < 0 Then GetShiftStateFromMsg = GetShiftStateFromMsg Or vbCtrlMask
    If GetKeyState(vbKeyMenu) < 0 Then GetShiftStateFromMsg = GetShiftStateFromMsg Or vbAltMask
End Function

Private Function VTableSetInIDE(ByRef bValue As Boolean) As Boolean
    bValue = True
    VTableSetInIDE = True
End Function

Private Function VTableIsInIDE() As Boolean
    Static bInit As Boolean
    Static bInIDE As Boolean
    If Not bInit Then
        bInit = True
        Debug.Assert VTableSetInIDE(bInIDE)
    End If
    VTableIsInIDE = bInIDE
End Function
