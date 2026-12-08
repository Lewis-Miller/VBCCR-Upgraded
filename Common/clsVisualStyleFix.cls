VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsVisualStyleFix"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IWinSubclass

Private Const WM_PRINTCLIENT As Long = &H318
Private Const WM_MOUSELEAVE As Long = &H2A3

Private Declare Function DefWindowProc Lib "user32" Alias "DefWindowProcW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private m_Button As Object
Private m_IsButton As Boolean

Friend Sub InitFrame()
    Set m_Button = Nothing
    m_IsButton = False
End Sub

Friend Sub InitButton(ByVal Button As Object)
    Set m_Button = Button
    m_IsButton = True
End Sub

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      ByVal lParam As Long, _
                                      ByVal dwRefData As Long, _
                                      ByRef Handled As Boolean) As Long
    If m_IsButton = False Then
        Select Case wMsg
            Case WM_PRINTCLIENT, WM_MOUSELEAVE
                IWinSubclass_WndProc = DefWindowProc(hWnd, wMsg, wParam, lParam)
                Handled = True
            Case Else
                Handled = False
        End Select
    Else
        IWinSubclass_WndProc = VisualStyles.HandleButtonMessage(hWnd, wMsg, wParam, lParam, m_Button, Handled)
    End If
End Function
