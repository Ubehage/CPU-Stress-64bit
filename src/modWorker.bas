Attribute VB_Name = "modWorker"
Option Explicit

'A worker: a process without a window that stresses the one logical processor of its slot. It looks for a command of the main
'window after every run of the stress code, or every IDLE_MS while it has nothing to do, and ends when the main window is gone.

Private Const IDLE_MS As Long = 500

Dim InStressLoop As Boolean
Dim ExitStressLoop As Boolean
Dim IsAsleep As Boolean         'The PC is about to sleep: nothing starts until the main window says so.
Dim DoStartStress As Boolean
Dim ExitWorker As Boolean
Dim LastCommand As Long         'The command this worker obeyed last (ReadSharedCommand).
Dim MainProcessID As Long       'The main window this worker belongs to.

Public Sub RunWorker()
  Dim pinned As Boolean
  FillCPUInfo
  Call ReadFromSharedMemory(False, 0)
  MainProcessID = SharedMemory.Instances(0).mProcessID
  Call WriteSharedField(SharedMemOffset, SHAREDFIELD_PROCESSID, GetMyPId())
  'A worker that cannot be pinned to its processor ends instead of stressing another one. It keeps its slot (process ID and
  'MEMSTATUS_PINFAILED), so the main window sees why it ended, and clears the slot.
  pinned = LockProcessToCPU(SharedMemOffset)
  If pinned = False Then
    Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_PINFAILED)
    CloseSharedMemory
    Exit Sub
  End If
  Do
    CheckAppMessage
    CheckMainWindow
    If (ExitWorker = False) And (IsAsleep = False) And (DoStartStress = True) Then
      DoStartStress = False
      RunStress
    End If
    If ExitWorker = False Then Sleep IDLE_MS
  Loop Until ExitWorker = True
  ReleaseSharedSlot SharedMemOffset
  CloseSharedMemory
End Sub

Private Sub RunStress()
  Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_RUNNING)
  InStressLoop = True
  Do
    StressLoop
    Sleep 0
    CheckAppMessage
    CheckMainWindow
  Loop Until (ExitStressLoop = True) Or (ExitWorker = True)
  InStressLoop = False
  ExitStressLoop = False
End Sub

'Another process ID: the main window was killed and started again. The new one starts its own workers.
Private Sub CheckMainWindow()
  Call ReadFromSharedMemory(False, 0)
  If SharedMemory.Instances(0).mProcessID <> MainProcessID Then
    ExitWorker = True
  ElseIf IsProcessAlive(MainProcessID) = False Then
    ExitWorker = True
  End If
End Sub

Private Sub CheckAppMessage()
  Dim c As Long
  c = ReadSharedCommand(SharedMemOffset)
  If c = LastCommand Then Exit Sub
  LastCommand = c
  Select Case c
    Case MEMMSG_RUNSTRESS
      If InStressLoop = False Then DoStartStress = True
    Case MEMMSG_STOPSTRESS
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_IDLE)
      If InStressLoop = True Then ExitStressLoop = True
    Case MEMMSG_EXIT
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_EXITING)
      ExitWorker = True
    Case MEMMSG_HIBERNATE
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_HIBERNATING)
      SleepOrResume True
    Case MEMMSG_RESUME
      Call WriteSharedField(SharedMemOffset, SHAREDFIELD_STATUS, MEMSTATUS_IDLE)
      SleepOrResume False
  End Select
End Sub

Private Sub SleepOrResume(ByVal GoesToSleep As Boolean)
  Static wasInStress As Boolean
  If GoesToSleep = True Then
    If InStressLoop = True Then
      wasInStress = True
      ExitStressLoop = True
    End If
  ElseIf wasInStress = True Then
    wasInStress = False
    DoStartStress = True
  End If
  IsAsleep = GoesToSleep
End Sub
