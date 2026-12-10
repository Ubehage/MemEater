Attribute VB_Name = "modChildren"
Option Explicit

'The main window's side of the child processes (modChild is the child's side). The window sets a target
'amount (TargetMB); UpdateChildren starts and ends children until they eat that much, at most
'CHILD_MAX_MB each.
'
'The safety switch: the eaten memory must go away whenever this process goes away, crashed or not.
'1. Every child is in a job object that Windows closes when this process ends; closing it ends the children.
'2. Every child waits on a handle of this process and ends by itself when it is signaled.
'3. Closing the window ends every child at once (CloseChildren).

Global Const FILL_RESERVE_MB As Long = 1024 'Fill RAM leaves this much physical RAM to Windows.

Global TargetMB As Long
Global LockPages As Boolean 'The user's option (the check box). It stays on when Windows refuses to lock.
Global ChildMessage As String 'The last problem, for the status display.

Dim LockRefused As Boolean 'Windows refused to lock: new children eat without locking until memory is released.

Private Type CHILD_ITEM
  hProcess As Long
  SizeMB As Long
  Locked As Boolean
End Type

Private Type SECURITY_ATTRIBUTES
  nLength As Long
  lpSecurityDescriptor As Long
  bInheritHandle As Long
End Type

Private Type STARTUPINFO
  cb As Long
  lpReserved As Long
  lpDesktop As Long
  lpTitle As Long
  dwX As Long
  dwY As Long
  dwXSize As Long
  dwYSize As Long
  dwXCountChars As Long
  dwYCountChars As Long
  dwFillAttribute As Long
  dwFlags As Long
  wShowWindow As Integer
  cbReserved2 As Integer
  lpReserved2 As Long
  hStdInput As Long
  hStdOutput As Long
  hStdError As Long
End Type

Private Type PROCESS_INFORMATION
  hProcess As Long
  hThread As Long
  dwProcessId As Long
  dwThreadId As Long
End Type

Private Type PROCESS_MEMORY_COUNTERS
  cb As Long
  PageFaultCount As Long
  PeakWorkingSetSize As Long
  WorkingSetSize As Long
  QuotaPeakPagedPoolUsage As Long
  QuotaPagedPoolUsage As Long
  QuotaPeakNonPagedPoolUsage As Long
  QuotaNonPagedPoolUsage As Long
  PagefileUsage As Long
  PeakPagefileUsage As Long
End Type

Private Const JOB_OBJECT_EXTENDED_LIMIT_INFORMATION As Long = 9
Private Const JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE As Long = &H2000&
Private Const JOB_INFO_LONGS As Long = 28 'JOBOBJECT_EXTENDED_LIMIT_INFORMATION is 112 bytes in a 32-bit process.
Private Const JOB_INFO_LIMITFLAGS As Long = 4 'LimitFlags is at byte 16, after two 64-bit time limits.

Private Const STARTF_FORCEOFFFEEDBACK As Long = &H80&
Private Const STILL_ACTIVE As Long = &H103&
Private Const SYNCHRONIZE As Long = &H100000

Private Declare Function CreateJobObject Lib "kernel32" Alias "CreateJobObjectA" (ByVal lpJobAttributes As Long, ByVal lpName As String) As Long
Private Declare Function SetInformationJobObject Lib "kernel32" (ByVal hJob As Long, ByVal JobObjectInfoClass As Long, lpJobObjectInfo As Any, ByVal cbJobObjectInfoLength As Long) As Long
Private Declare Function AssignProcessToJobObject Lib "kernel32" (ByVal hJob As Long, ByVal hProcess As Long) As Long
Private Declare Function CreateEvent Lib "kernel32" Alias "CreateEventA" (lpEventAttributes As SECURITY_ATTRIBUTES, ByVal bManualReset As Long, ByVal bInitialState As Long, ByVal lpName As String) As Long
Private Declare Function SetEvent Lib "kernel32" (ByVal hEvent As Long) As Long
Private Declare Function ResetEvent Lib "kernel32" (ByVal hEvent As Long) As Long
Private Declare Function DuplicateHandle Lib "kernel32" (ByVal hSourceProcessHandle As Long, ByVal hSourceHandle As Long, ByVal hTargetProcessHandle As Long, lpTargetHandle As Long, ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwOptions As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessA" (ByVal lpApplicationName As String, ByVal lpCommandLine As String, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As String, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long
Private Declare Function GetProcessMemoryInfo Lib "psapi.dll" (ByVal hProcess As Long, ppsmemCounters As PROCESS_MEMORY_COUNTERS, ByVal cb As Long) As Long

Dim Children() As CHILD_ITEM
Dim ChildCount As Long
Dim hJob As Long
Dim hSelf As Long 'This process, inheritable: the children wait on it.
Dim hRunEvent As Long 'Set: children touch their pages. Reset while Windows suspends.

Public Function InitChildren(UseJobObject As Boolean) As Boolean
  Dim sa As SECURITY_ATTRIBUTES
  sa.nLength = Len(sa)
  sa.bInheritHandle = 1
  hRunEvent = CreateEvent(sa, 1, 1, vbNullString)
  If hRunEvent = 0 Then Exit Function
  If DuplicateHandle(GetCurrentProcess(), GetCurrentProcess(), GetCurrentProcess(), hSelf, SYNCHRONIZE, 1, 0) = 0 Then Exit Function
  If UseJobObject = True Then CreateKillJob
  InitChildren = True
End Function

Private Sub CreateKillJob()
  Dim info(0 To (JOB_INFO_LONGS - 1)) As Long
  hJob = CreateJobObject(0, vbNullString)
  If hJob = 0 Then Exit Sub
  info(JOB_INFO_LIMITFLAGS) = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
  If SetInformationJobObject(hJob, JOB_OBJECT_EXTENDED_LIMIT_INFORMATION, info(0), (JOB_INFO_LONGS * 4)) = 0 Then
    Call CloseHandle(hJob)
    hJob = 0
  End If
End Sub

Public Sub CloseChildren()
  TargetMB = 0
  Do While ChildCount > 0
    EndChildProcess ChildCount
  Loop
  If hJob <> 0 Then
    Call CloseHandle(hJob)
    hJob = 0
  End If
  If hSelf <> 0 Then
    Call CloseHandle(hSelf)
    hSelf = 0
  End If
  If hRunEvent <> 0 Then
    Call CloseHandle(hRunEvent)
    hRunEvent = 0
  End If
End Sub

Public Sub PauseChildren(DoPause As Boolean)
  If hRunEvent = 0 Then Exit Sub
  If DoPause = True Then Call ResetEvent(hRunEvent) Else Call SetEvent(hRunEvent)
End Sub

Public Function ChildProcessCount() As Long
  ChildProcessCount = ChildCount
End Function

Public Function HasKillJob() As Boolean
  HasKillJob = (hJob <> 0)
End Function

Public Function PlannedMB() As Long
  Dim i As Long, r As Long
  For i = 1 To ChildCount
    r = (r + Children(i).SizeMB)
  Next
  PlannedMB = r
End Function

Public Sub GetEatenMemory(Committed As Currency, InRam As Currency)
  Dim i As Long, pmc As PROCESS_MEMORY_COUNTERS
  Committed = 0
  InRam = 0
  For i = 1 To ChildCount
    pmc.cb = Len(pmc)
    If GetProcessMemoryInfo(Children(i).hProcess, pmc, pmc.cb) <> 0 Then
      Committed = (Committed + pmc.PagefileUsage)
      InRam = (InRam + pmc.WorkingSetSize)
    End If
  Next
End Sub

Public Function GetFillTargetMB() As Long
  Dim m As INTERNAL_MEM_STATUS, r As Long
  Call GetMemoryInfo(m)
  r = (Int(m.PhysicalMemory.Max / SIZE_MEGA) - FILL_RESERVE_MB)
  If r < 0 Then r = 0
  GetFillTargetMB = r
End Function

Public Function GetTargetLimitMB() As Long
  'More than the commit limit (RAM and pagefile) can never be eaten.
  Dim m As INTERNAL_MEM_STATUS
  Call GetMemoryInfo(m)
  GetTargetLimitMB = Int(m.VirtualMemory.Max / SIZE_MEGA)
End Function

Public Sub SetTarget(ByVal NewTargetMB As Long)
  Dim l As Long
  l = GetTargetLimitMB()
  If NewTargetMB > l Then NewTargetMB = l
  If NewTargetMB < 0 Then NewTargetMB = 0
  If NewTargetMB < TargetMB Then LockRefused = False 'Memory is released: try to lock again.
  TargetMB = NewTargetMB
  ChildMessage = ""
  UpdateChildren
End Sub

Public Sub ApplyLockOption(NewLockPages As Boolean)
  'The user changed the option: the children of the other mode are replaced (by UpdateChildren).
  Dim i As Long
  LockPages = NewLockPages
  LockRefused = False
  ChildMessage = ""
  For i = ChildCount To 1 Step -1
    If Children(i).Locked <> LockPages Then EndChildProcess i
  Next
  UpdateChildren
End Sub

Private Function WantLock() As Boolean
  WantLock = (LockPages = True And LockRefused = False)
End Function

Public Function LockedMB() As Long
  Dim i As Long, r As Long
  For i = 1 To ChildCount
    If Children(i).Locked = True Then r = (r + Children(i).SizeMB)
  Next
  LockedMB = r
End Function

Public Sub UpdateChildren()
  Dim m As Long
  ReapChildren
  Do While (ChildCount > 0 And PlannedMB() > TargetMB)
    EndChildProcess ChildCount
  Loop
  m = (TargetMB - PlannedMB())
  If m > 0 Then
    If m > CHILD_MAX_MB Then m = CHILD_MAX_MB
    If StartChild(m) = False Then
      TargetMB = PlannedMB()
      ChildMessage = "Could not start a child process (error " & CStr(Err.LastDllError) & ")."
    End If
  End If
End Sub

Private Sub ReapChildren()
  Dim i As Long, c As Long
  For i = ChildCount To 1 Step -1
    If GetExitCodeProcess(Children(i).hProcess, c) <> 0 Then
      If c <> STILL_ACTIVE Then ChildEnded i, c
    End If
  Next
End Sub

Private Sub ChildEnded(Index As Long, ExitCode As Long)
  Dim s As Long
  s = Children(Index).SizeMB
  RemoveChild Index
  Select Case ExitCode
    Case CHILD_EXIT_NO_MEMORY
      TargetMB = PlannedMB()
      ChildMessage = "Windows refused more memory: stopped at " & GetByteSizeString(CCur(TargetMB) * SIZE_MEGA) & "."
    Case CHILD_EXIT_LOCK_FAILED
      'The children that did lock keep their memory; the rest is eaten without locking. The option stays on.
      If LockRefused = False Then
        LockRefused = True
        If LockedMB() > 0 Then
          ChildMessage = "Windows refused to lock more: the rest is eaten without locking."
        Else
          ChildMessage = "Windows refused to lock the memory: eating without locking."
        End If
      End If
    Case Else
      TargetMB = (TargetMB - s)
      If TargetMB < 0 Then TargetMB = 0
      ChildMessage = "A child process ended unexpectedly (exit code " & CStr(ExitCode) & ")."
  End Select
End Sub

Private Function StartChild(ByVal SizeMB As Long) As Boolean
  Dim si As STARTUPINFO, pi As PROCESS_INFORMATION, f As String, c As String
  f = GetAppFile()
  c = """" & f & """ " & CHILD_SWITCH & " " & CStr(SizeMB) & " " & CStr(hSelf) & " " & CStr(hRunEvent) & " " & IIf(WantLock(), "1", "0")
  si.cb = Len(si)
  si.dwFlags = STARTF_FORCEOFFFEEDBACK
  If CreateProcess(f, c, 0, 0, 1, 0, 0, vbNullString, si, pi) = 0 Then Exit Function
  Call CloseHandle(pi.hThread)
  If hJob <> 0 Then Call AssignProcessToJobObject(hJob, pi.hProcess)
  ChildCount = (ChildCount + 1)
  ReDim Preserve Children(1 To ChildCount) As CHILD_ITEM
  With Children(ChildCount)
    .hProcess = pi.hProcess
    .SizeMB = SizeMB
    .Locked = WantLock()
  End With
  StartChild = True
End Function

Private Sub EndChildProcess(Index As Long)
  Call TerminateProcess(Children(Index).hProcess, CHILD_EXIT_RELEASED)
  RemoveChild Index
End Sub

Private Sub RemoveChild(Index As Long)
  Dim i As Long
  Call CloseHandle(Children(Index).hProcess)
  For i = Index To (ChildCount - 1)
    Children(i) = Children(i + 1)
  Next
  ChildCount = (ChildCount - 1)
  If ChildCount = 0 Then
    Erase Children
  Else
    ReDim Preserve Children(1 To ChildCount) As CHILD_ITEM
  End If
End Sub

Private Function GetAppFile() As String
  GetAppFile = FixPath(App.Path) & "\" & App.EXEName & ".exe"
End Function

Private Function FixPath(Path As String) As String
  Dim i As Long
  i = Len(Path)
  While Mid$(Path, i, 1) = "\"
    i = (i - 1)
  Wend
  FixPath = Left$(Path, i)
End Function
