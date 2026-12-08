Attribute VB_Name = "TreeViewBase"
Option Explicit

Public Function ComCtlsTvwSortingFunctionBinary(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsTvwSortingFunctionBinary = This.WndProc(0, 0, lParam1, lParam2, 10, bHandled)
End Function

Public Function ComCtlsTvwSortingFunctionText(ByVal lParam1 As Long, ByVal lParam2 As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsTvwSortingFunctionText = This.WndProc(0, 0, lParam1, lParam2, 11, bHandled)
End Function
