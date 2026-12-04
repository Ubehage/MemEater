VERSION 5.00
Begin VB.UserControl SeperatorLine 
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   EditAtDesignTime=   -1  'True
   ScaleHeight     =   3600
   ScaleWidth      =   4800
End
Attribute VB_Name = "SeperatorLine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim m_Buffer As DRAW_BUFFER 'Everything is drawn on this memory bitmap (modDraw) and then copied to the window.

Public Sub Refresh()
  Call DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.BackColor)
  DrawClear m_Buffer, UserControl.BackColor
  DrawLine
  DrawPresent m_Buffer
End Sub

Private Sub DrawLine()
  Dim LineRect As RECT
  With LineRect
    .Left = 0
    .Top = 0
    .Right = (UserControl.ScaleWidth - Screen.TwipsPerPixelX)
    modDraw.DrawLine m_Buffer, .Left, .Top, .Right, .Top, COLOR_OUTLINE_LIGHT
    .Top = (.Top + Screen.TwipsPerPixelY)
    modDraw.DrawLine m_Buffer, .Left, .Top, .Right, .Top, COLOR_OUTLINE
  End With
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then DrawPresent m_Buffer Else Refresh
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buffer
End Sub

Private Sub UserControl_Resize()
  Dim h As Long
  h = ((UserControl.Height - UserControl.ScaleHeight) + (Screen.TwipsPerPixelY * 2))
  If UserControl.Height <> h Then UserControl.Height = h: Exit Sub
  Refresh
End Sub
