Attribute VB_Name = "ListViewBase"
Option Explicit

Public Function ComCtlsLvwSortingFunctionBinary(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionBinary = This.WndProc(0, 0, lParam1, lParam2, 10, bHandled)
End Function

Public Function ComCtlsLvwSortingFunctionText(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionText = This.WndProc(0, 0, lParam1, lParam2, 11, bHandled)
End Function

Public Function ComCtlsLvwSortingFunctionNumeric(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionNumeric = This.WndProc(0, 0, lParam1, lParam2, 12, bHandled)
End Function

Public Function ComCtlsLvwSortingFunctionCurrency(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionCurrency = This.WndProc(0, 0, lParam1, lParam2, 13, bHandled)
End Function

Public Function ComCtlsLvwSortingFunctionDate(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionDate = This.WndProc(0, 0, lParam1, lParam2, 14, bHandled)
End Function

Public Function ComCtlsLvwSortingFunctionLogical(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionLogical = This.WndProc(0, 0, lParam1, lParam2, 15, bHandled)
End Function

Public Function ComCtlsLvwSortingFunctionGroups(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsLvwSortingFunctionGroups = This.WndProc(0, 0, lParam1, lParam2, 0, bHandled)
End Function
