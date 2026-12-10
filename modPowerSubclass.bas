Attribute VB_Name = "modPowerSubclass"
Option Explicit

'The main window listens for Windows suspending and resuming, and stops the children's page touching
'while Windows suspends (modChildren.PauseChildren).

Private Const GWL_WNDPROC = -4
Private Const WM_POWERBROADCAST = &H218 'Power state is changing
Private Const PBT_APMSUSPEND As Long = &H4 'Windows is hibernating
Private Const PBT_APMRESUMEAUTOMATIC = &H12 'Windows has resumed from suspended state.

Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Dim OldWndProc As Long

Public Sub HookPowerMessages(hWnd As Long)
  If OldWndProc <> 0 Then Exit Sub
  OldWndProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf PowerWndProc)
End Sub

Public Sub UnhookPowerMessages(hWnd As Long)
  If OldWndProc <> 0 Then
    Call SetWindowLong(hWnd, GWL_WNDPROC, OldWndProc)
    OldWndProc = 0
  End If
End Sub

Public Function PowerWndProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  If uMsg = WM_POWERBROADCAST Then
    If wParam = PBT_APMSUSPEND Then
      PauseChildren True
    ElseIf wParam = PBT_APMRESUMEAUTOMATIC Then
      PauseChildren False
    End If
  End If
  PowerWndProc = CallWindowProc(OldWndProc, hWnd, uMsg, wParam, lParam)
End Function
