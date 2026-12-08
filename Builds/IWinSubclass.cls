VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IWinSubclass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Implement this interface on any Form, UserControl, PropertyPage, or Class to receive subclassed window messages.
' Return your message result; leave Handled = False to let DefSubclassProc run automatically afterwards,
' or set Handled = True if you handled the message (or already called SubclassDefault yourself).
Public Function WndProc(ByVal hWnd As Long, _
                        ByVal wMsg As Long, _
                        ByVal wParam As Long, _
                        ByVal lParam As Long, _
                        ByVal dwRefData As Long, _
                        ByRef Handled As Boolean) As Long
End Function
