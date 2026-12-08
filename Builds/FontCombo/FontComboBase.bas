Attribute VB_Name = "FontComboBase"
Option Explicit

Public Function ComCtlsFtcEnumFontFunction(ByVal lpELF As Long, ByVal lpTM As Long, ByVal FontType As Long, ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim bHandled As Boolean
    ComCtlsFtcEnumFontFunction = This.WndProc(0, lpELF, lpTM, FontType, 10, bHandled)
End Function
