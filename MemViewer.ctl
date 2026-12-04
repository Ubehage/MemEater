VERSION 5.00
Begin VB.UserControl MemViewer 
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   4875
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8985
   ScaleHeight     =   4875
   ScaleWidth      =   8985
   Begin MemEater2.MemFlood flVirtual 
      Height          =   810
      Left            =   555
      TabIndex        =   1
      Top             =   2400
      Width           =   4065
      _ExtentX        =   7170
      _ExtentY        =   1429
      Value           =   "0"
      Max             =   "100"
      Title           =   "Committed (RAM and Pagefile)"
      AutoRefresh     =   "True"
   End
   Begin MemEater2.MemFlood flRam 
      Height          =   810
      Left            =   480
      TabIndex        =   0
      Top             =   1125
      Width           =   4890
      _ExtentX        =   8625
      _ExtentY        =   1429
      Value           =   "0"
      Max             =   "100"
      Title           =   "Physical RAM"
      AutoRefresh     =   "True"
   End
End
Attribute VB_Name = "MemViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim m_Title As String

Dim m_Buffer As DRAW_BUFFER 'Everything is drawn on this memory bitmap (modDraw) and then copied to the window.
Dim lblTitle As DRAW_LABEL

Dim BorderRect As RECT

Public Property Get Title() As String
  Title = m_Title
End Property
Public Property Let Title(New_Title As String)
  m_Title = New_Title
  DrawLabelCaption lblTitle, m_Title
  Redraw
End Property

Public Sub Refresh()
  Redraw
  UpdateMemoryBars
End Sub

Public Sub UpdateMemoryBars()
  Dim mInfo As INTERNAL_MEM_STATUS
  Call GetMemoryInfo(mInfo)
  With mInfo
    With .PhysicalMemory
      flRam.Max = .Max
      flRam.Value = .Used
    End With
    With .VirtualMemory
      flVirtual.Max = .Max
      flVirtual.Value = .Used
    End With
  End With
  flRam.Refresh
  flVirtual.Refresh
End Sub

Private Sub Redraw()
  Call DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.BackColor)
  DrawClear m_Buffer, UserControl.BackColor
  DrawBorder
  DrawLabel m_Buffer, lblTitle
  DrawPresent m_Buffer
End Sub

Private Sub DrawBorder()
  With BorderRect
    DrawFrame m_Buffer, .Left, .Top, .Right, .Bottom, COLOR_OUTLINE
  End With
End Sub

Private Sub SetBorderRect()
  With BorderRect
    .Left = 0
    .Top = 0
    .Right = (UserControl.ScaleWidth - (Screen.TwipsPerPixelX + (.Left * 2)))
  End With
End Sub

Private Sub MoveObjects()
  SetBorderRect
  lblTitle.Left = (BorderRect.Left + (Screen.TwipsPerPixelX * 3))
  lblTitle.Top = (BorderRect.Top + (Screen.TwipsPerPixelY * 3))
  flRam.Move lblTitle.Left, ((lblTitle.Top + lblTitle.Height) + (Screen.TwipsPerPixelX * 2)), (BorderRect.Right - (lblTitle.Left * 2))
  flVirtual.Move flRam.Left, ((flRam.Top + flRam.Height) + (Screen.TwipsPerPixelY * 2)), flRam.Width
  BorderRect.Bottom = ((flVirtual.Top + flVirtual.Height) + (Screen.TwipsPerPixelY * 3))
End Sub

Private Sub UserControl_Initialize()
  DrawLabelInit lblTitle, "Segoe UI", 9.75, False, &HE0E0E0, "Memory Load"
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then DrawPresent m_Buffer Else Redraw
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buffer
End Sub

Private Sub UserControl_Resize()
  MoveObjects
  UserControl.Height = ((UserControl.Height - UserControl.ScaleHeight) + (BorderRect.Bottom + Screen.TwipsPerPixelY))
  Refresh
End Sub
