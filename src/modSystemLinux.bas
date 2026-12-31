Attribute VB_Name = "modSystemLinux"
Option Explicit

'Processes, memory and time on Linux; the same public procedures as modSystem.bas (Windows).
'
'  - A worker is started in a session of its own with nothing on its standard input and output. One that has ended is
'    reaped when somebody asks whether it is alive.
'  - The shared memory is a file in the user's own folder for running programs. Everybody who uses it holds a lock on it; a
'    main window that finds no lock empties it, so nothing old is ever read.

Global Const PATH_SEP As String = "/"
Global Const FILENAMES_IGNORE_CASE As Boolean = False

Private Const EINTR As Long = 4
Private Const EPERM As Long = 1
Private Const O_CREAT As Long = &H40
Private Const O_USUAL As Long = &HA0002         'O_RDWR, O_CLOEXEC, O_NOFOLLOW
Private Const O_READ As Long = &H80000          'O_RDONLY, O_CLOEXEC
Private Const LOCK_SH As Long = 1
Private Const LOCK_EX As Long = 2
Private Const LOCK_NB As Long = 4
Private Const WNOHANG As Long = 1
Private Const SPAWN_SETSID As Long = &H80
Private Const MODE_PRIVATE As Long = &H180      'rw-------
Private Const MODE_PRIVATE_FOLDER As Long = &H1C0
Private Const PROT_READ_WRITE As Long = 3
Private Const PROT_READ_EXEC As Long = 5
Private Const MAP_SHARED As Long = 1
Private Const MAP_PRIVATE_ANONYMOUS As Long = &H22
Private Const CLOCK_MONOTONIC As Long = 1
Private Const RUN_FOLDER As String = "UbeCPUStress64-"

Public Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Public Type POINTAPI
  X As Long
  Y As Long
End Type

Private Type TIMESPEC
  Seconds As LongLong
  Nanoseconds As LongLong
End Type

Public Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (Destination As Any, Source As Any, ByVal Length As LongPtr)
Public Declare Sub ZeroMemory Lib "libc.so.6" Alias "bzero" (Destination As Any, ByVal Length As LongPtr)
Public Declare Function GetMyPId Lib "libc.so.6" Alias "getpid" () As Long

Private Declare Function c_clock_gettime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, Time As TIMESPEC) As Long
Private Declare Function c_nanosleep Lib "libc.so.6" Alias "nanosleep" (Time As TIMESPEC, ByVal Remaining As LongPtr) As Long
Private Declare Function c_open Lib "libc.so.6" Alias "open" (ByVal Path As String, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function c_close Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function c_read Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function c_lseek Lib "libc.so.6" Alias "lseek" (ByVal Fd As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongLong
Private Declare Function c_ftruncate Lib "libc.so.6" Alias "ftruncate" (ByVal Fd As Long, ByVal Length As LongLong) As Long
Private Declare Function c_flock Lib "libc.so.6" Alias "flock" (ByVal Fd As Long, ByVal Operation As Long) As Long
Private Declare Function c_mmap Lib "libc.so.6" Alias "mmap" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long, ByVal Flags As Long, ByVal Fd As Long, ByVal Offset As LongLong) As LongPtr
Private Declare Function c_munmap Lib "libc.so.6" Alias "munmap" (ByVal Address As LongPtr, ByVal Length As LongPtr) As Long
Private Declare Function c_mprotect Lib "libc.so.6" Alias "mprotect" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long) As Long
Private Declare Function c_mkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As String, ByVal Mode As Long) As Long
Private Declare Function c_statx Lib "libc.so.6" Alias "statx" (ByVal DirFd As Long, ByVal Path As String, ByVal Flags As Long, ByVal Mask As Long, ByVal Buffer As LongPtr) As Long
Private Declare Function c_geteuid Lib "libc.so.6" Alias "geteuid" () As Long
Private Declare Function c_readlink Lib "libc.so.6" Alias "readlink" (ByVal Path As String, ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function c_kill Lib "libc.so.6" Alias "kill" (ByVal ProcessID As Long, ByVal Signal As Long) As Long
Private Declare Function c_waitpid Lib "libc.so.6" Alias "waitpid" (ByVal ProcessID As Long, Status As Long, ByVal Options As Long) As Long
Private Declare Function c_dlsym Lib "libc.so.6" Alias "dlsym" (ByVal Library As LongPtr, ByVal Name As String) As LongPtr
Private Declare Function c_posix_spawn Lib "libc.so.6" Alias "posix_spawn" (ProcessID As Long, ByVal File As LongPtr, ByVal Actions As LongPtr, ByVal Attributes As LongPtr, ByVal Args As LongPtr, ByVal Environment As LongPtr) As Long
Private Declare Function c_attr_init Lib "libc.so.6" Alias "posix_spawnattr_init" (ByVal Attributes As LongPtr) As Long
Private Declare Function c_attr_setflags Lib "libc.so.6" Alias "posix_spawnattr_setflags" (ByVal Attributes As LongPtr, ByVal Flags As Integer) As Long
Private Declare Function c_attr_destroy Lib "libc.so.6" Alias "posix_spawnattr_destroy" (ByVal Attributes As LongPtr) As Long
Private Declare Function c_actions_init Lib "libc.so.6" Alias "posix_spawn_file_actions_init" (ByVal Actions As LongPtr) As Long
Private Declare Function c_actions_addopen Lib "libc.so.6" Alias "posix_spawn_file_actions_addopen" (ByVal Actions As LongPtr, ByVal Fd As Long, ByVal Path As String, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function c_actions_destroy Lib "libc.so.6" Alias "posix_spawn_file_actions_destroy" (ByVal Actions As LongPtr) As Long

Dim m_BlockFd As Long
Dim m_BlockSize As Long

'Milliseconds since some moment in the past, with fractions: only for differences.
Public Function PreciseMs() As Double
  Dim t As TIMESPEC
  Call c_clock_gettime(CLOCK_MONOTONIC, t)
  PreciseMs = ((CDbl(t.Seconds) * 1000#) + (CDbl(t.Nanoseconds) / 1000000#))
End Function

Public Sub Sleep(ByVal Milliseconds As Long)
  Dim t As TIMESPEC
  t.Seconds = (Milliseconds \ 1000)
  t.Nanoseconds = (CLngLng(Milliseconds Mod 1000) * 1000000)
  Call c_nanosleep(t, 0)
End Sub

'A small text file of the system (/proc, /sys), "" when it can't be read. Only for plain ASCII.
Public Function ReadSystemFile(Path As String) As String
  Dim fd As Long, b() As Byte, n As Long, r As LongPtr, i As Long, s As String
  fd = c_open(Path, O_READ, 0)
  If fd = -1 Then Exit Function
  ReDim b(0 To 8191)
  Do
    If (UBound(b) - n) < 4096 Then ReDim Preserve b(0 To ((UBound(b) * 2) + 1))
    r = c_read(fd, VarPtr(b(n)), (UBound(b) - n))
    If r > 0 Then n = (n + CLng(r))
  Loop While r > 0
  Call c_close(fd)
  s = Space$(n)
  For i = 1 To n
    Mid$(s, i, 1) = ChrW$(b(i - 1))
  Next
  ReadSystemFile = s
End Function

'HiddenCounts: a process of another user, which may be hidden in /proc, counts as running.
Public Function IsProcessAlive(ByVal ProcessId As Long, Optional ByVal HiddenCounts As Boolean = False) As Boolean
  Dim s As String, k As Long
  If ProcessId <= 0 Then Exit Function
  s = ReadSystemFile("/proc/" & ProcessId & "/stat")
  k = InStrRev(s, ")")
  If k = 0 Then
    If c_kill(ProcessId, 0) = 0 Then
      IsProcessAlive = True
    ElseIf HiddenCounts = True Then
      IsProcessAlive = (Err.LastDllError = EPERM)
    End If
    Exit Function
  End If
  Select Case Mid$(s, (k + 2), 1)
    Case "Z", "X"      'Ended, but the one who started it has not asked yet.
      Call c_waitpid(ProcessId, k, WNOHANG)
    Case Else
      IsProcessAlive = True
  End Select
End Function

'Starts this program once more with Parameters (one argument, no spaces). Returns its process ID, or 0 and the system's
'error number.
Public Function StartOwnProgram(Parameters As String, LastError As Long) As Long
  Dim exe(0 To 4096) As Byte, param() As Byte, args(0 To 2) As LongPtr, i As Long, n As LongPtr, pid As Long
  Dim attr(0 To 511) As Byte, act(0 To 255) As Byte, env As LongPtr
  n = c_readlink("/proc/self/exe", VarPtr(exe(0)), 4096)
  If n < 1 Then
    LastError = Err.LastDllError
    Exit Function
  End If
  ReDim param(0 To Len(Parameters))
  For i = 1 To Len(Parameters)
    param(i - 1) = (Asc(Mid$(Parameters, i, 1)) And &HFF)
  Next
  args(0) = VarPtr(exe(0))
  args(1) = VarPtr(param(0))
  env = c_dlsym(0, "environ")
  If env <> 0 Then CopyMemory env, ByVal env, LenB(env)
  Call c_attr_init(VarPtr(attr(0)))
  Call c_attr_setflags(VarPtr(attr(0)), SPAWN_SETSID)
  Call c_actions_init(VarPtr(act(0)))
  For i = 0 To 2
    Call c_actions_addopen(VarPtr(act(0)), i, "/dev/null", 2, 0)
  Next
  LastError = c_posix_spawn(pid, VarPtr(exe(0)), VarPtr(act(0)), VarPtr(attr(0)), VarPtr(args(0)), env)
  Call c_actions_destroy(VarPtr(act(0)))
  Call c_attr_destroy(VarPtr(attr(0)))
  If LastError = 0 Then StartOwnProgram = pid
End Function

'--- Shared memory ---

'A folder for this program's file while it runs, that only this user can open; ends with "/". "" if there is none.
Private Function RunFolder() As String
  Dim s As String
  s = Environ$("XDG_RUNTIME_DIR")
  If IsOwnFolder(s) = False Then
    s = ("/tmp/" & RUN_FOLDER & c_geteuid())
    Call c_mkdir(s, MODE_PRIVATE_FOLDER)
    If IsOwnFolder(s) = False Then Exit Function
  End If
  RunFolder = (s & "/")
End Function

'A real folder (no link) that belongs to this user, and nobody else may use.
Private Function IsOwnFolder(Path As String) As Boolean
  Dim s(0 To 255) As Byte, uid As Long, m As Integer
  If Left$(Path, 1) <> "/" Then Exit Function
  If c_statx(-100, Path, &H100, &H7FF, VarPtr(s(0))) <> 0 Then Exit Function
  CopyMemory uid, s(20), 4
  CopyMemory m, s(28), 2
  IsOwnFolder = ((uid = c_geteuid()) And ((m And &HF000&) = &H4000&) And ((m And &H3F) = 0))
End Function

'Opens the shared memory Name of Size bytes and returns its address, 0 = failed. Create: makes it when there is none; new
'memory is all zero. One block per process.
Public Function OpenSharedBlock(Name As String, ByVal Size As Long, ByVal Create As Boolean) As LongPtr
  Dim f As String, fd As Long, a As LongPtr
  f = RunFolder()
  If (Len(f) = 0) Or (m_BlockFd <> 0) Then Exit Function
  fd = c_open((f & Name & ".shared"), IIf(Create, (O_USUAL Or O_CREAT), O_USUAL), MODE_PRIVATE)
  If fd = -1 Then Exit Function
  If Create = True Then
    If c_flock(fd, (LOCK_EX Or LOCK_NB)) = 0 Then
      'Nobody uses it: start with an empty one.
      Call c_ftruncate(fd, 0)
      Call c_ftruncate(fd, Size)
    End If
  End If
  Do While c_flock(fd, LOCK_SH) <> 0
    If Err.LastDllError <> EINTR Then Exit Do
  Loop
  If c_lseek(fd, 0, 2) >= Size Then
    a = c_mmap(0, Size, PROT_READ_WRITE, MAP_SHARED, fd, 0)
    If a <> -1 Then
      m_BlockFd = fd
      m_BlockSize = Size
      OpenSharedBlock = a
      Exit Function
    End If
  End If
  Call c_close(fd)
End Function

Public Sub CloseSharedBlock(ByVal Address As LongPtr)
  If Address <> 0 Then Call c_munmap(Address, m_BlockSize)
  If m_BlockFd <> 0 Then Call c_close(m_BlockFd)
  m_BlockFd = 0
End Sub

'--- Memory for machine code ---

'Copies the first Size bytes of Code to memory that can be executed (and no longer written). Returns its address, 0 = failed.
Public Function MakeExecutable(Code() As Byte, ByVal Size As Long) As LongPtr
  Dim a As LongPtr
  a = c_mmap(0, Size, PROT_READ_WRITE, MAP_PRIVATE_ANONYMOUS, -1, 0)
  If a = -1 Then Exit Function
  CopyMemory ByVal a, Code(0), Size
  If c_mprotect(a, Size, PROT_READ_EXEC) <> 0 Then
    Call c_munmap(a, Size)
    Exit Function
  End If
  MakeExecutable = a
End Function

Public Sub FreeExecutable(ByVal Address As LongPtr, ByVal Size As Long)
  If Address <> 0 Then Call c_munmap(Address, Size)
End Sub
