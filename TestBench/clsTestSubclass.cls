VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTestSubclass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IWinSubclass

Private Const WM_NCDESTROY As Long = &H82

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Public MessageCount As Long
Public LastMsg As Long
Public LastWParam As Long
Public LastRefData As Long
Public SawNcDestroy As Boolean
Public InterceptMsg As Long
Public ReenterMsg As Long

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      ByVal lParam As Long, _
                                      ByVal dwRefData As Long, _
                                      ByRef Handled As Boolean) As Long

    Dim lngNested As Long

    MessageCount = MessageCount + 1
    LastMsg = wMsg
    LastWParam = wParam
    LastRefData = dwRefData

    If wMsg = WM_NCDESTROY Then
        SawNcDestroy = True
        Handled = False
        Exit Function
    End If

    If ReenterMsg <> 0 And wMsg = ReenterMsg Then
        lngNested = SendMessageW(hWnd, InterceptMsg, wParam, 0&)
        Handled = True
        IWinSubclass_WndProc = 100 + lngNested
        Exit Function
    End If

    If InterceptMsg <> 0 And wMsg = InterceptMsg Then
        Handled = True
        IWinSubclass_WndProc = wParam * 2
        Exit Function
    End If

End Function
