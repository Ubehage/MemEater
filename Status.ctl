VERSION 5.00
Begin VB.UserControl Status 
   AutoRedraw      =   0   'False
   BackColor       =   &H002A2A2A&
   ClientHeight    =   3195
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6720
   EditAtDesignTime=   -1  'True
   BeginProperty Font 
      Name            =   "Consolas"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00E0E0E0&
   ScaleHeight     =   3195
   ScaleWidth      =   6720
End
Attribute VB_Name = "Status"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim m_Line1 As String
Dim m_Line2 As String
Dim m_Line3 As String

Dim m_Buffer As DRAW_BUFFER 'Everything is drawn on this memory bitmap (modDraw) and then copied to the window.
Dim lblTitle As DRAW_LABEL
Dim lStatus1 As DRAW_LABEL
Dim lStatus2 As DRAW_LABEL
Dim lStatus3 As DRAW_LABEL

Dim BorderRect As RECT
Dim StatusRect As RECT

Public Property Get Line1() As String
  Line1 = m_Line1
End Property
Public Property Get Line2() As String
  Line2 = m_Line2
End Property
Public Property Get Line3() As String
  Line3 = m_Line3
End Property
Public Property Let Line1(New_Line1 As String)
  If m_Line1 = New_Line1 Then Exit Property
  m_Line1 = New_Line1
  Refresh True
End Property
Public Property Let Line2(New_Line2 As String)
  If m_Line2 = New_Line2 Then Exit Property
  m_Line2 = New_Line2
  Refresh True
End Property
Public Property Let Line3(New_Line3 As String)
  If m_Line3 = New_Line3 Then Exit Property
  m_Line3 = New_Line3
  Refresh True
End Property

Public Sub Refresh(Optional FullRefresh As Boolean = False)
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = False Then FullRefresh = True
  Call DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.BackColor)
  If FullRefresh Then ClearBackground Else ClearTextRect
  'The title is drawn only on a cleared background: text drawn twice gets bolder.
  If FullRefresh Then DrawLabel m_Buffer, lblTitle
  DrawText
  DrawBorder
  DrawPresent m_Buffer
End Sub

Private Sub ClearBackground()
  DrawClear m_Buffer, UserControl.BackColor
  With BorderRect
    DrawFill m_Buffer, .Left, .Top, .Right, .Bottom, COLOR_BACKGROUND
  End With
End Sub

Private Sub ClearTextRect()
  With StatusRect
    DrawFill m_Buffer, .Left, .Top, .Right, .Bottom, COLOR_CONTROLS
  End With
End Sub

Private Sub DrawText()
  DrawLabelCaption lStatus1, m_Line1
  DrawLabel m_Buffer, lStatus1, True
  DrawLabelCaption lStatus2, m_Line2
  DrawLabel m_Buffer, lStatus2, True
  DrawLabelCaption lStatus3, m_Line3
  DrawLabel m_Buffer, lStatus3, True
End Sub

Private Sub DrawBorder()
  With BorderRect
    DrawFrame m_Buffer, .Left, .Top, .Right, .Bottom, COLOR_OUTLINE
    DrawFrame m_Buffer, (.Left + Screen.TwipsPerPixelX), (.Top + Screen.TwipsPerPixelY), (.Right - Screen.TwipsPerPixelX), (.Bottom - Screen.TwipsPerPixelY), COLOR_BACKGROUND
    DrawFrame m_Buffer, (.Left + (Screen.TwipsPerPixelX * 2)), (.Top + (Screen.TwipsPerPixelY * 2)), (.Right - (Screen.TwipsPerPixelX * 2)), (.Bottom - (Screen.TwipsPerPixelY * 2)), COLOR_BACKGROUND
  End With
End Sub

Private Sub SetRects()
  SetBorderRect
  SetStatusRect
  BorderRect.Bottom = (StatusRect.Bottom + (Screen.TwipsPerPixelY * 3))
End Sub

Private Sub SetBorderRect()
  With BorderRect
    .Left = 0
    .Top = 0
    .Right = (UserControl.ScaleWidth - Screen.TwipsPerPixelX)
  End With
End Sub

Private Sub SetStatusRect()
  With StatusRect
    .Left = (BorderRect.Left + (Screen.TwipsPerPixelX * 10))
    .Top = ((lblTitle.Top + lblTitle.Height) + (Screen.TwipsPerPixelY * 5))
    .Right = (BorderRect.Right - (.Left - BorderRect.Left))
    lStatus1.Left = .Left
    lStatus1.Top = .Top
    lStatus2.Left = lStatus1.Left
    lStatus2.Top = ((lStatus1.Top + lStatus1.Height) + (Screen.TwipsPerPixelY * 3))
    lStatus3.Left = lStatus2.Left
    lStatus3.Top = ((lStatus2.Top + lStatus2.Height) + (Screen.TwipsPerPixelY * 3))
    .Bottom = ((lStatus3.Top + lStatus3.Height) + (Screen.TwipsPerPixelY * 1))
  End With
End Sub

Private Function GetSampleText() As String
  GetSampleText = "|ABCDEFG" & vbCrLf & "|gbuydb"
End Function

Private Sub MoveObjects()
  SetBorderRect
  With BorderRect
    lblTitle.Left = (.Left + (Screen.TwipsPerPixelX * 4))
    lblTitle.Top = (.Top + (Screen.TwipsPerPixelY * 4))
  End With
  SetStatusRect
  BorderRect.Bottom = (StatusRect.Bottom + (Screen.TwipsPerPixelY * 3))
End Sub

Private Sub UserControl_Initialize()
  'p.BackColor = COLOR_BACKGROUND
  DrawLabelInit lblTitle, "Segoe UI", 9, True, &HE0E0E0, "Status"
  DrawLabelInit lStatus1, "Consolas", 9.75, False, &HE0E0E0, ""
  DrawLabelInit lStatus2, "Consolas", 9.75, False, &HE0E0E0, ""
  DrawLabelInit lStatus3, "Consolas", 9.75, False, &HE0E0E0, ""
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then DrawPresent m_Buffer Else Refresh True
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buffer
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  Dim v As String
  On Error GoTo PropReadError
  v = ""
  v = PropBag.ReadProperty("Line1")
  m_Line1 = v
  v = ""
  v = PropBag.ReadProperty("Line2")
  m_Line2 = v
  v = ""
  v = PropBag.ReadProperty("Line3")
  m_Line3 = v
  On Error GoTo 0
  Exit Sub
PropReadError:
  Resume Next
End Sub

Private Sub UserControl_Resize()
  MoveObjects
  UserControl.Height = ((UserControl.Height - UserControl.ScaleHeight) + (BorderRect.Bottom + Screen.TwipsPerPixelY))
  Refresh True
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  On Error GoTo PropWriteError
  PropBag.WriteProperty "Line1", m_Line1
  PropBag.WriteProperty "Line2", m_Line2
  PropBag.WriteProperty "Line3", m_Line3
  On Error GoTo 0
  Exit Sub
PropWriteError:
  Resume Next
End Sub
