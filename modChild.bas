Attribute VB_Name = "modChild"
Option Explicit

'The code of a child process. A child eats the memory it is told to on its command line and holds it
'until the main window ends it. It has no window of its own. It ends by itself as soon as the main
'window's process has gone (crashed or not): the handle it waits on is signaled then. The job object of
'the main window (modChildren) ends it as well; either one is enough.
'
'Command line: /eat <MB> <handle of the main process> <run event> <1 = lock in RAM, 0 = keep touching>

Global Const CHILD_SWITCH As String = "/eat"
Global Const CHILD_MAX_MB As Long = 1024

'Exit codes: why a child ended. The main window reads them (modChildren).
Global Const CHILD_EXIT_PARENT_GONE As Long = 0
Global Const CHILD_EXIT_BAD_COMMAND As Long = 101
Global Const CHILD_EXIT_NO_MEMORY As Long = 102
Global Const CHILD_EXIT_LOCK_FAILED As Long = 103
Global Const CHILD_EXIT_RELEASED As Long = 104 'Given by the main window when it ends a child.

Private Const CHUNK_SIZE As Long = SIZE_MEGA * 32
Private Const PAGE_STEP As Long = 4096
Private Const TOUCH_INTERVAL As Long = 3000 'Milliseconds between two passes over the eaten pages.
Private Const LOCK_EXTRA_MIN_MB As Long = 32 'Working set beyond the locked memory (the child's own code and data).
Private Const LOCK_EXTRA_MAX_MB As Long = 96

Private Const WAIT_OBJECT_0 As Long = 0&
Private Const WAIT_TIMEOUT As Long = &H102&
Private Const QS_ALLINPUT As Long = &H4FF&

Private Const TOKEN_ADJUST_PRIVILEGES As Long = &H20&
Private Const TOKEN_QUERY As Long = &H8&
Private Const SE_PRIVILEGE_ENABLED As Long = &H2&
Private Const SE_INC_WORKING_SET_NAME As String = "SeIncreaseWorkingSetPrivilege"

Private Type CHUNK_DATA
  Size As Long
  Data() As Byte
End Type

Private Type LUID
  LowPart As Long
  HighPart As Long
End Type

Private Type TOKEN_PRIVILEGES
  PrivilegeCount As Long
  PrivilegeLuid As LUID
  Attributes As Long
End Type

Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, pHandles As Long, ByVal fWaitAll As Long, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function SetProcessWorkingSetSize Lib "kernel32" (ByVal hProcess As Long, ByVal dwMinimumWorkingSetSize As Long, ByVal dwMaximumWorkingSetSize As Long) As Long
Private Declare Function VirtualLock Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long) As Long
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long
Private Declare Function LookupPrivilegeValue Lib "advapi32" Alias "LookupPrivilegeValueA" (ByVal lpSystemName As String, ByVal lpName As String, lpLuid As LUID) As Long
Private Declare Function AdjustTokenPrivileges Lib "advapi32" (ByVal TokenHandle As Long, ByVal DisableAllPrivileges As Long, NewState As TOKEN_PRIVILEGES, ByVal BufferLength As Long, ByVal PreviousState As Long, ByVal ReturnLength As Long) As Long

Dim Chunks() As CHUNK_DATA
Dim ChunkCount As Long
Dim TouchOffset As Long

Public Function IsChildCommandLine(CommandLine As String) As Boolean
  IsChildCommandLine = (LCase$(Left$(Trim$(CommandLine), Len(CHILD_SWITCH))) = CHILD_SWITCH)
End Function

Public Sub RunChild(CommandLine As String)
  Dim a() As String, mb As Long, hParent As Long, hRun As Long, LockIt As Boolean
  a = Split(Trim$(CommandLine), " ")
  If UBound(a) <> 4 Then EndChild CHILD_EXIT_BAD_COMMAND
  On Error GoTo BadCommand
  mb = CLng(a(1))
  hParent = CLng(a(2))
  hRun = CLng(a(3))
  LockIt = (a(4) = "1")
  On Error GoTo 0
  If (mb < 1 Or mb > CHILD_MAX_MB Or hParent = 0) Then EndChild CHILD_EXIT_BAD_COMMAND
  If WaitForSingleObject(hParent, 0) <> WAIT_TIMEOUT Then EndChild CHILD_EXIT_PARENT_GONE
  If LockIt = True Then
    If PrepareLock(mb) = False Then EndChild CHILD_EXIT_LOCK_FAILED
  End If
  If EatMemory(mb) = False Then EndChild CHILD_EXIT_NO_MEMORY
  If LockIt = True Then
    If LockChunks() = False Then EndChild CHILD_EXIT_LOCK_FAILED
  End If
  HoldMemory hParent, hRun, LockIt
  EndChild CHILD_EXIT_PARENT_GONE
  Exit Sub
BadCommand:
  EndChild CHILD_EXIT_BAD_COMMAND
End Sub

Private Sub EndChild(ExitCode As Long)
  'Windows frees all the eaten memory when the process ends.
  If IsRunningInIDE = True Then End
  ExitProcess ExitCode
End Sub

Private Function EatMemory(ByVal SizeMB As Long) As Boolean
  Dim r As Long, n As Long, i As Long
  r = (SizeMB * SIZE_MEGA)
  n = ((r + (CHUNK_SIZE - 1)) \ CHUNK_SIZE)
  ReDim Chunks(1 To n) As CHUNK_DATA
  On Error GoTo NoMemory
  For i = 1 To n
    With Chunks(i)
      .Size = IIf(r > CHUNK_SIZE, CHUNK_SIZE, r)
      ReDim .Data(0 To (.Size - 1)) As Byte
      r = (r - .Size)
    End With
    ChunkCount = i
    TouchChunk i
  Next
  EatMemory = True
NoMemory:
End Function

Private Sub TouchChunk(Index As Long)
  Dim j As Long
  With Chunks(Index)
    For j = TouchOffset To (.Size - 1) Step PAGE_STEP
      .Data(j) = (.Data(j) Xor &HFF)
    Next
  End With
End Sub

Private Sub TouchAll()
  Dim i As Long
  TouchOffset = ((TouchOffset + 1) Mod PAGE_STEP)
  For i = 1 To ChunkCount
    TouchChunk i
  Next
End Sub

Private Sub HoldMemory(ByVal hParent As Long, ByVal hRun As Long, ByVal Locked As Boolean)
  Dim tStart As Currency, wLeft As Long, r As Long
  Do
    tStart = GetTicks()
    wLeft = TOUCH_INTERVAL
    Do
      r = MsgWaitForMultipleObjects(1, hParent, 0, wLeft, QS_ALLINPUT)
      If r = (WAIT_OBJECT_0 + 1) Then
        'A message for the runtime's hidden window: answer it, or programs that broadcast messages wait for us.
        DoEvents
        wLeft = (TOUCH_INTERVAL - CLng(GetTicks() - tStart))
        If wLeft < 0 Then wLeft = 0
      ElseIf r = WAIT_TIMEOUT Then
        Exit Do
      Else
        'The main process has ended (or the wait failed): end now.
        Exit Sub
      End If
    Loop
    If Locked = False Then
      'Windows suspends: the main window resets the run event, and the pages are left alone.
      If WaitForSingleObject(hRun, 0) = WAIT_OBJECT_0 Then TouchAll
    End If
  Loop
End Sub

Private Function GetTicks() As Currency
  Dim t As Long
  t = GetTickCount()
  GetTicks = CCur(t)
  If t < 0 Then GetTicks = (GetTicks + 4294967296@)
End Function

Private Function PrepareLock(ByVal SizeMB As Long) As Boolean
  Call EnablePrivilege(SE_INC_WORKING_SET_NAME)
  PrepareLock = (SetProcessWorkingSetSize(GetCurrentProcess(), ((SizeMB + LOCK_EXTRA_MIN_MB) * SIZE_MEGA), ((SizeMB + LOCK_EXTRA_MAX_MB) * SIZE_MEGA)) <> 0)
End Function

Private Function LockChunks() As Boolean
  Dim i As Long
  For i = 1 To ChunkCount
    With Chunks(i)
      If VirtualLock(VarPtr(.Data(0)), .Size) = 0 Then Exit Function
    End With
  Next
  LockChunks = True
End Function

Private Function EnablePrivilege(PrivilegeName As String) As Boolean
  Dim hToken As Long, tp As TOKEN_PRIVILEGES
  If OpenProcessToken(GetCurrentProcess(), (TOKEN_ADJUST_PRIVILEGES Or TOKEN_QUERY), hToken) = 0 Then Exit Function
  If LookupPrivilegeValue(vbNullString, PrivilegeName, tp.PrivilegeLuid) <> 0 Then
    tp.PrivilegeCount = 1
    tp.Attributes = SE_PRIVILEGE_ENABLED
    EnablePrivilege = (AdjustTokenPrivileges(hToken, 0, tp, Len(tp), 0, 0) <> 0)
  End If
  Call CloseHandle(hToken)
End Function
