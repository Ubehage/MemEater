Attribute VB_Name = "modMain"
Option Explicit

Private Const VERSION_MAJOR As String = "vma"
Private Const VERSION_MINOR As String = "vmi"
Private Const VERSION_REVISION As String = "vre"
Global Const APP_NAME As String = "Ubehage's MemEater v2 (" & VERSION_MAJOR & "." & VERSION_MINOR & "." & VERSION_REVISION & ")"

Private Const INSTANCE_MUTEX_NAME As String = "Local\UbeMemEater2.Instance"
Private Const SWITCH_NO_JOB As String = "/nojob" 'Test switch: no job object, so only the children's own watch ends them.

Global Const TIMER_INTERVAL_DISPLAY As Long = 300

Global Const FONT_MAIN As String = "Segoe UI"
Global Const FONT_SECONDARY As String = "Consolas"
Global Const FONTSIZE_MAIN As Integer = 11
Global Const FONTSIZE_SECONDARY As Integer = 9

Global Const COLOR_BACKGROUND As Long = 2105376
Global Const COLOR_CONTROLS As Long = 2763306
Global Const COLOR_BUTTON_HOVER As Long = 3684408
Global Const COLOR_BUTTON_PRESSED As Long = 3289650
Global Const COLOR_BACKGROUND_DISABLED As Long = 5263440
Global Const COLOR_TEXT_DISABLED As Long = 7895160
Global Const COLOR_TEXT As Long = 14737632
Global Const COLOR_TEXT_HOVER As Long = 15790320
Global Const COLOR_OUTLINE As Long = 3815994
Global Const COLOR_OUTLINE_LIGHT As Long = 7368816
Global Const COLOR_GREEN As Long = 5023791
Global Const COLOR_GREEN_HOVER As Long = 6339651
Global Const COLOR_GREEN_PRESSED As Long = 4033061
Global Const COLOR_GREEN_DISABLED As Long = 6455130
Global Const COLOR_YELLOW As Long = 4965861
Global Const COLOR_RED As Long = 4539862

Global Const SIZE_KILO As Long = 1024
Global Const SIZE_MEGA As Long = SIZE_KILO * SIZE_KILO
Global Const SIZE_GIGA As Long = SIZE_MEGA * SIZE_KILO

Global IsRunningInIDE As Boolean

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare Function CreateMutex Lib "kernel32" Alias "CreateMutexA" (ByVal lpMutexAttributes As Long, ByVal bInitialOwner As Long, ByVal lpName As String) As Long

Dim hInstanceMutex As Long

Sub Main()
  IsRunningInIDE = IsInIDE()
  If IsChildCommandLine(Command$) = True Then
    RunChild Command$
    Exit Sub
  End If
  If ClaimInstance() = False Then
    Call MsgBox("You can only run one instance of this program!", vbOKOnly Or vbInformation, APP_NAME)
    Exit Sub
  End If
  If InitChildren(InStr(1, Command$, SWITCH_NO_JOB, vbTextCompare) = 0) = False Then
    Call MsgBox("Windows refused the handles that the child processes need." & vbCrLf & "This program cannot continue.", vbOKOnly Or vbCritical, APP_NAME)
    UnloadAll
    Exit Sub
  End If
  'With the common-controls 6 manifest (MemEater2.RES), a program with UserControls crashes on closing under
  'Windows XP unless shell32.dll is loaded before the common controls. It stays loaded until the process ends.
  Call LoadLibrary("shell32.dll")
  'The common-controls standard of every PowerTool (VB6.md): the VB6 runtime frees the DLLs of Declare statements
  'while the program ends, comctl32.dll included. If nothing else holds comctl32.dll, it unloads while windows
  'still use its window procedures, and the program crashes on closing (proven in a Windows 10 VM, 2026-12-23).
  'This reference is never freed, so comctl32.dll stays loaded until the process ends. ICC_STANDARD_CLASSES is
  'never registered: the VB6 controls don't need it, and it is what leaves comctl32.dll held by nothing else.
  Call LoadLibrary("comctl32.dll")
  Call InitCommonControls(ccAll_Classes And Not ccStandard_Classes)
  Load frmMain
  frmMain.SetForm
  frmMain.SetDisplayTimer
End Sub

Private Function ClaimInstance() As Boolean
  hInstanceMutex = CreateMutex(0, 0, INSTANCE_MUTEX_NAME)
  If hInstanceMutex = 0 Then
    ClaimInstance = True 'No mutex: run anyway, as before.
  ElseIf Err.LastDllError() = ERROR_ALREADY_EXISTS Then
    Call CloseHandle(hInstanceMutex)
    hInstanceMutex = 0
  Else
    ClaimInstance = True
  End If
End Function

Public Sub UnloadAll()
  CloseChildren
  If hInstanceMutex <> 0 Then
    Call CloseHandle(hInstanceMutex)
    hInstanceMutex = 0
  End If
End Sub

Public Function GetAppName() As String
  With App
    GetAppName = Replace$(Replace$(Replace$(APP_NAME, VERSION_MAJOR, CStr(.Major)), VERSION_MINOR, CStr(.Minor)), VERSION_REVISION, CStr(.Revision))
  End With
End Function

Public Function GetByteSizeString(Bytes As Currency, Optional IncludePostfix As Boolean = True) As String
  Dim bV As Currency, bN As String, r As String
  bV = Bytes
  If bV >= 1024 Then
    bV = (bV / 1024)
    If bV >= 1024 Then
      bV = (bV / 1024)
      If bV >= 1024 Then
        bV = (bV / 1024)
        If bV >= 1024 Then
          bV = (bV / 1024)
          bN = "TB"
        Else
          bN = "GB"
        End If
      Else
        bN = "MB"
      End If
    Else
      bN = "KB"
    End If
  Else
    bN = "B"
  End If
  r = RoundByteSizeToString(bV)
  If IncludePostfix = True Then r = r & bN
  GetByteSizeString = r
End Function

Private Function RoundByteSizeToString(ByteValue As Currency) As String
  Dim i As Long
  Dim bV As String
  bV = CStr(ByteValue)
  i = InStr(bV, GetDecimalSeparator())
  If i > 0 Then
    RoundByteSizeToString = Left$(bV, (i + 1))
  Else
    RoundByteSizeToString = bV
  End If
End Function

Private Function GetDecimalSeparator() As String
  'CStr uses the user's decimal separator ("," in Danish, "." in English).
  GetDecimalSeparator = Mid$(CStr(1.5), 2, 1)
End Function

Public Function GetBooleanValueFromString(BoolString As String) As Boolean
  Select Case LCase$(Trim$(BoolString))
    Case "true"
      GetBooleanValueFromString = True
    Case Else
      GetBooleanValueFromString = False
  End Select
End Function

Public Function GetStringFromBoolean(BoolValue As Boolean) As String
  Select Case BoolValue
    Case True
      GetStringFromBoolean = "True"
    Case Else
      GetStringFromBoolean = "False"
  End Select
End Function

Public Function IsInIDE() As Boolean
  Dim inIDE As Boolean
  inIDE = False
  On Error Resume Next
  Debug.Assert MakeIDECheck(inIDE)
  On Error GoTo 0
  IsInIDE = inIDE
End Function

Private Function MakeIDECheck(bSet As Boolean) As Boolean
  bSet = True
  MakeIDECheck = True
End Function
