VERSION 5.00
Begin VB.Form frmMain
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Form1"
   ClientHeight    =   6090
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10335
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6090
   ScaleWidth      =   10335
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin MemEater2.CheckBox chkLock
      Height          =   300
      Left            =   180
      TabIndex        =   6
      Top             =   4320
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   529
      Caption         =   "Lock the eaten memory in RAM"
   End
   Begin MemEater2.SeperatorLine sepLineCmd
      Height          =   30
      Left            =   375
      TabIndex        =   7
      Top             =   4860
      Width           =   8265
      _ExtentX        =   2990
      _ExtentY        =   212
   End
   Begin MemEater2.Button cmdReleaseGB
      Height          =   420
      Left            =   3855
      TabIndex        =   5
      Top             =   4170
      Width           =   1890
      _ExtentX        =   3334
      _ExtentY        =   741
      Caption         =   "Release 1GB"
      Enabled         =   "True"
   End
   Begin MemEater2.Button cmdReleaseAll
      Height          =   420
      Left            =   105
      TabIndex        =   4
      Top             =   4200
      Width           =   3345
      _ExtentX        =   5900
      _ExtentY        =   741
      Caption         =   "Release all consumed memory"
      Enabled         =   "True"
   End
   Begin MemEater2.Status Status1
      Height          =   870
      Left            =   585
      TabIndex        =   3
      Top             =   240
      Width           =   7080
      _ExtentX        =   12488
      _ExtentY        =   2117
      Line1           =   ""
      Line2           =   ""
      Line3           =   ""
   End
   Begin MemEater2.Button cmdGB
      Height          =   420
      Left            =   3600
      TabIndex        =   2
      Top             =   5280
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   741
      Caption         =   "Consume 1GB"
      Enabled         =   "True"
   End
   Begin MemEater2.Button cmdConsume
      Height          =   420
      Left            =   180
      TabIndex        =   1
      Top             =   5190
      Width           =   2910
      _ExtentX        =   5133
      _ExtentY        =   741
      Caption         =   "Fill RAM"
      Enabled         =   "True"
   End
   Begin MemEater2.MemViewer MemViewer1
      Height          =   2040
      Left            =   135
      TabIndex        =   0
      Top             =   1875
      Width           =   8805
      _ExtentX        =   15531
      _ExtentY        =   3598
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const BUTTON_HEIGHT As Integer = (15 * 28) '28 pixels
Private Const BUTTON_SPACING As Integer = (15 * 10) '10 pixels
Private Const STEP_MB As Long = 1024 'What "Consume 1GB" and "Release 1GB" change the target by.

Dim MinimumFormSize As POINTAPI

Dim WithEvents DisplayTimer As MemTimer
Attribute DisplayTimer.VB_VarHelpID = -1

Friend Sub SetForm()
  WindowOnTop Me.hWnd, True
  Me.BackColor = COLOR_BACKGROUND
  Me.Caption = GetAppName
  ResizeButtons
  Me.Show
  MoveObjects
  If IsRunningInIDE = False Then HookPowerMessages Me.hWnd
  ShowState
End Sub

Friend Sub SetDisplayTimer()
  Set DisplayTimer = New MemTimer
  DisplayTimer.Interval = TIMER_INTERVAL_DISPLAY
  DisplayTimer.Enabled = True
End Sub

Private Sub KillDisplayTimer()
  If Not DisplayTimer Is Nothing Then
    DisplayTimer.Enabled = False
    Set DisplayTimer = Nothing
  End If
End Sub

Private Sub MoveObjects()
  Status1.Move (Screen.TwipsPerPixelX * 3), (Screen.TwipsPerPixelY * 3)
  Status1.Width = (Me.ScaleWidth - (Status1.Left * 2))
  MemViewer1.Move Status1.Left, ((Status1.Top + Status1.Height) + (Screen.TwipsPerPixelY * 3)), Status1.Width
  MoveButtons
End Sub

Private Sub MoveButtons()
  chkLock.Move (Status1.Left + (Screen.TwipsPerPixelX * 3)), ((MemViewer1.Top + MemViewer1.Height) + (Screen.TwipsPerPixelY * 8))
  cmdConsume.Left = Status1.Left
  cmdConsume.Top = ((chkLock.Top + chkLock.Height) + (Screen.TwipsPerPixelY * 10))
  sepLineCmd.Width = (Me.ScaleWidth \ 2)
  sepLineCmd.Move (Me.ScaleWidth - sepLineCmd.Width) \ 2, ((cmdConsume.Top + cmdConsume.Height) + (BUTTON_SPACING / 2))
  cmdReleaseAll.Left = cmdConsume.Left
  cmdReleaseAll.Top = ((sepLineCmd.Top + sepLineCmd.Height) + (BUTTON_SPACING / 2))
  With MinimumFormSize
    If .y = 0 Then .y = ((cmdReleaseAll.Top + cmdReleaseAll.Height) + Status1.Top)
    If .x = 0 Then .x = GetMinimumFormWidth
  End With
  cmdGB.Top = cmdConsume.Top
  cmdReleaseGB.Top = cmdReleaseAll.Top
  cmdGB.Left = (Me.ScaleWidth - (cmdGB.Width + cmdConsume.Left))
  cmdReleaseGB.Left = cmdGB.Left
End Sub

Private Sub ResizeButtons()
  Dim w As Long
  w = GetWidestButtonWidth()
  With cmdReleaseAll
    .Width = w
    .Height = BUTTON_HEIGHT
  End With
  With cmdReleaseGB
    .Width = w
    .Height = BUTTON_HEIGHT
  End With
  With cmdConsume
    .Width = w
    .Height = BUTTON_HEIGHT
  End With
  With cmdGB
    .Width = w
    .Height = BUTTON_HEIGHT
  End With
End Sub

Private Function GetWidestButtonWidth() As Long
  Dim r As Long
  r = ReturnLargestValue(cmdReleaseAll.Width, r)
  r = ReturnLargestValue(cmdReleaseGB.Width, r)
  r = ReturnLargestValue(cmdConsume.Width, r)
  r = ReturnLargestValue(cmdGB.Width, r)
  GetWidestButtonWidth = r
End Function

Private Function ReturnLargestValue(Value1 As Long, Value2 As Long) As Long
  ReturnLargestValue = IIf(Value1 > Value2, Value1, Value2)
End Function

Private Function GetMinimumFormWidth() As Long
  'Two buttons side by side, and the check box, each with the margins.
  Dim r As Long
  r = ((cmdConsume.Width + BUTTON_SPACING) + cmdGB.Width)
  r = ReturnLargestValue((chkLock.Left - Status1.Left) + chkLock.Width, r)
  GetMinimumFormWidth = (r + (Status1.Left * 2))
End Function

Private Sub CheckButtons()
  cmdConsume.Enabled = (TargetMB < GetFillTargetMB())
  cmdGB.Enabled = (TargetMB < GetTargetLimitMB())
  cmdReleaseGB.Enabled = (TargetMB > 0)
  cmdReleaseAll.Enabled = cmdReleaseGB.Enabled
  If (chkLock.Value = vbChecked) <> LockPages Then chkLock.Value = IIf(LockPages, vbChecked, vbUnchecked)
End Sub

Private Sub ShowState()
  Dim c As Currency, r As Currency
  GetEatenMemory c, r
  Status1.Line1 = "Target: " & GetByteSizeString(CCur(TargetMB) * SIZE_MEGA) & "   Eaten: " & GetByteSizeString(c) & " (in RAM: " & GetByteSizeString(r) & ")"
  Status1.Line2 = "Child processes: " & CStr(ChildProcessCount()) & IIf(LockedMB() > 0, "   Locked in RAM: " & GetByteSizeString(CCur(LockedMB()) * SIZE_MEGA), "") & IIf(HasKillJob(), "", "   No job object")
  Status1.Line3 = ChildMessage
  CheckButtons
End Sub

Private Sub chkLock_Click()
  Dim v As Boolean
  v = (chkLock.Value = vbChecked)
  If v = LockPages Then Exit Sub
  ApplyLockOption v
  ShowState
End Sub

Private Sub cmdConsume_Click()
  SetTarget GetFillTargetMB()
  ShowState
End Sub

Private Sub cmdGB_Click()
  SetTarget (TargetMB + STEP_MB)
  ShowState
End Sub

Private Sub cmdReleaseAll_Click()
  SetTarget 0
  ShowState
End Sub

Private Sub cmdReleaseGB_Click()
  SetTarget (TargetMB - STEP_MB)
  ShowState
End Sub

Private Sub DisplayTimer_Timer()
  DisplayTimer.Enabled = False
  UpdateChildren
  MemViewer1.Refresh
  ShowState
  DisplayTimer.Enabled = True
End Sub

Private Sub Form_Click()
  sepLineCmd.Refresh
End Sub

Private Sub Form_Resize()
  MoveObjects
  With MinimumFormSize
    If Me.ScaleWidth < .x Then Me.Width = ((Me.Width - Me.ScaleWidth) + .x): Exit Sub
    If Me.ScaleHeight <> .y Then Me.Height = ((Me.Height - Me.ScaleHeight) + .y): Exit Sub
  End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
  KillDisplayTimer
  UnhookPowerMessages Me.hWnd
  WindowOnTop Me.hWnd, False
  UnloadAll
End Sub
