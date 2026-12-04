VERSION 5.00
Begin VB.UserControl FloodBar 
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   2190
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5415
   EditAtDesignTime=   -1  'True
   ScaleHeight     =   2190
   ScaleWidth      =   5415
End
Attribute VB_Name = "FloodBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const FLOOD_HEIGHT As Long = 13

Dim m_Max As Currency
Dim m_Value As Currency
Dim m_AutoRefresh As Boolean
Dim m_ShowRamNumbers As Boolean

Dim m_Buffer As DRAW_BUFFER 'Everything is drawn on this memory bitmap (modDraw) and then copied to the window.
Dim lbl0 As DRAW_LABEL      '"0%" above the left end of the bar.
Dim lbl100 As DRAW_LABEL    '"100%" above the right end of the bar.
Dim lblRamText As DRAW_LABEL 'Used/total memory to the right of the bar.
Dim m_ScaleLabelsDue As Boolean 'The bitmap was cleared: lbl0 and lbl100 must be drawn again (once: text drawn twice gets bolder).

Dim BarRect As RECT
Dim FloodRect As RECT

Dim NeedFullRedraw As Boolean

Public Property Get Max() As Currency
  Max = m_Max
End Property
Public Property Get Value() As Currency
  Value = m_Value
End Property
Public Property Get AutoRefresh() As Boolean
  AutoRefresh = m_AutoRefresh
End Property
Public Property Get ShowRamNumbers() As Boolean
  ShowRamNumbers = m_ShowRamNumbers
End Property
Public Property Let Max(New_Max As Currency)
  m_Max = New_Max
  DoAutoRefresh
End Property
Public Property Let Value(New_Value As Currency)
  m_Value = New_Value
  DoAutoRefresh
End Property
Public Property Let AutoRefresh(New_AutoRefresh As Boolean)
  m_AutoRefresh = New_AutoRefresh
  DoAutoRefresh
End Property
Public Property Let ShowRamNumbers(New_ShowRamNumbers As Boolean)
  m_ShowRamNumbers = New_ShowRamNumbers
  lblRamText.Visible = m_ShowRamNumbers
  MoveObjects
  DoAutoRefresh
End Property

Public Sub Refresh(Optional FullRedraw As Boolean = False)
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = False Then NeedFullRedraw = True
  Call DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.BackColor)
  If FullRedrawNeeded(FullRedraw) Then
    SetRects
    DrawClear m_Buffer, UserControl.BackColor
    m_ScaleLabelsDue = True
  End If
  Redraw
  lblRamText.Visible = m_ShowRamNumbers
  DrawPresent m_Buffer
End Sub

Private Function FullRedrawNeeded(FullRedrawArg As Boolean) As Boolean
  If NeedFullRedraw Then
    FullRedrawNeeded = True
    NeedFullRedraw = False
  Else
    FullRedrawNeeded = FullRedrawArg
  End If
End Function

Private Sub DoAutoRefresh()
  If m_AutoRefresh = True Then Refresh
End Sub

Private Sub Redraw()
  If m_ShowRamNumbers Then
    UpdateRamLabel
    If NeedFullRedraw Then Refresh: Exit Sub
  End If
  DrawFlood
  DrawBar
  DrawLabels
End Sub

Private Sub DrawLabels()
  If m_ScaleLabelsDue = True Then
    DrawLabel m_Buffer, lbl0
    DrawLabel m_Buffer, lbl100
    m_ScaleLabelsDue = False
  End If
  If m_ShowRamNumbers = False Then Exit Sub
  'The old text is still on the bitmap: erase it first.
  With lblRamText
    If .Width > 0 Then DrawFill m_Buffer, .Left, .Top, ((.Left + .Width) - Screen.TwipsPerPixelX), ((.Top + .Height) - Screen.TwipsPerPixelY), UserControl.BackColor
  End With
  DrawLabel m_Buffer, lblRamText, True
End Sub

Private Sub DrawBar()
  With BarRect
    DrawFrame m_Buffer, .Left, .Top, .Right, .Bottom, COLOR_OUTLINE_LIGHT
  End With
End Sub

Private Sub DrawFlood()
  Dim fWidth As Long, fLeft As Long
  fWidth = CalculateFloodWidth()
  With FloodRect
    If (.Left + fWidth) > .Right Then
      fWidth = (.Right - .Left)
    End If
    If fWidth >= 15 Then
      DrawFill m_Buffer, .Left, .Top, (.Left + fWidth), .Bottom, GetFloodColor()
    Else
      fWidth = 0
    End If
    fLeft = (.Left + fWidth)
    fWidth = (.Right - fLeft)
    If fWidth >= 15 Then DrawFill m_Buffer, fLeft, .Top, .Right, .Bottom, COLOR_CONTROLS
  End With
End Sub

Private Function CalculateFloodWidth() As Long
  If m_Max <= 0 Then CalculateFloodWidth = 0: Exit Function
  With FloodRect
    CalculateFloodWidth = ((.Right - .Left) * (m_Value / m_Max))
  End With
End Function

Private Sub UpdateRamLabel()
  Dim w As Long
  w = lblRamText.Width
  DrawLabelCaption lblRamText, GetByteSizeString(m_Value, False) & "/" & GetByteSizeString(m_Max, True)
  With lblRamText
    If .Width <> w Then NeedFullRedraw = True
    .Left = (UserControl.ScaleWidth - (.Width + Screen.TwipsPerPixelX))
    .ForeColor = GetFloodColor()
  End With
End Sub

Private Function GetFloodColor() As Long
  If m_Max <= 0 Then GetFloodColor = COLOR_GREEN: Exit Function
  Select Case (m_Value / m_Max)
    Case Is < 0.5
      GetFloodColor = COLOR_GREEN
    Case Is < 0.8
      GetFloodColor = COLOR_YELLOW
    Case Else
      GetFloodColor = COLOR_RED
  End Select
End Function

Private Sub SetRects()
  SetBarRect
  SetFloodRect
  BarRect.Bottom = (FloodRect.Bottom + Screen.TwipsPerPixelY)
  lbl100.Left = (BarRect.Right - lbl100.Width)
End Sub

Private Sub SetBarRect()
  With BarRect
    .Left = lbl0.Left
    .Top = ((lbl0.Top + lbl0.Height) + Screen.TwipsPerPixelY)
    If m_ShowRamNumbers Then
      .Right = (lblRamText.Left - (Screen.TwipsPerPixelX * 5))
    Else
      .Right = (UserControl.ScaleWidth - Screen.TwipsPerPixelX)
    End If
  End With
End Sub

Private Sub SetFloodRect()
  With FloodRect
    .Left = (BarRect.Left + Screen.TwipsPerPixelX)
    .Top = (BarRect.Top + Screen.TwipsPerPixelY)
    .Right = (BarRect.Right - Screen.TwipsPerPixelX)
    .Bottom = (.Top + (FLOOD_HEIGHT * Screen.TwipsPerPixelY))
  End With
End Sub

Private Sub MoveObjects()
  lbl0.Left = 0
  lbl0.Top = 0
  UpdateRamLabel
  lblRamText.Left = (UserControl.ScaleWidth - (lblRamText.Width + Screen.TwipsPerPixelX))
  lblRamText.Top = (UserControl.ScaleHeight - lblRamText.Height)
  lbl100.Top = lbl0.Top
  SetRects
End Sub

Private Sub UserControl_Initialize()
  DrawLabelInit lbl0, "Consolas", 8.25, False, &HE0E0E0, "0%"
  DrawLabelInit lbl100, "Consolas", 8.25, False, &HE0E0E0, "100%"
  DrawLabelInit lblRamText, "Consolas", 11.25, True, &HE0E0E0, ""
  lblRamText.Visible = False
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then DrawPresent m_Buffer Else Refresh True
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buffer
End Sub

Private Sub UserControl_InitProperties()
  m_Max = 100
  m_Value = 0
  m_ShowRamNumbers = True
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  Dim v As String
  On Error GoTo PropReadError
  v = ""
  v = PropBag.ReadProperty("Max")
  If v = "" Then v = "100"
  m_Max = CCur(v)
  v = ""
  v = PropBag.ReadProperty("Value")
  If v = "" Then v = "0"
  m_Value = CCur(v)
  v = ""
  v = PropBag.ReadProperty("ShowRamText")
  If v = "" Then v = "True"
  m_ShowRamNumbers = GetBooleanValueFromString(v)
  On Error GoTo 0
  Exit Sub
PropReadError:
  Resume Next
End Sub

Private Sub UserControl_Resize()
  MoveObjects
  UserControl.Height = (BarRect.Bottom + Screen.TwipsPerPixelY)
  Refresh True
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  On Error GoTo PropWriteError
  PropBag.WriteProperty "Max", CStr(m_Max)
  PropBag.WriteProperty "Value", CStr(m_Value)
  PropBag.WriteProperty "ShowRamText", GetStringFromBoolean(m_ShowRamNumbers)
  On Error GoTo 0
  Exit Sub
PropWriteError:
  Resume Next
End Sub
