Attribute VB_Name = "modSystem"
Option Explicit

'Processes, memory and time on Windows. The Linux version has a module with the same public procedures
'(modSystemLinux.bas); everything else in the program calls only these.

Global Const PATH_SEP As String = "\"
Global Const FILENAMES_IGNORE_CASE As Boolean = True

Private Const SYNCHRONIZE As Long = &H100000
Private Const WAIT_TIMEOUT As Long = 258
Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const PAGE_READWRITE As Long = &H4
Private Const PAGE_EXECUTE_READ As Long = &H20
Private Const FILE_MAP_ALL_ACCESS As Long = &HF001F
Private Const MEM_COMMIT_RESERVE As Long = &H3000
Private Const MEM_RELEASE As Long = &H8000&
Private Const STARTF_FORCEOFFFEEDBACK As Long = &H80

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

Private Type STARTUPINFO
  cb As Long
  lpReserved As LongPtr
  lpDesktop As LongPtr
  lpTitle As LongPtr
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
  lpReserved2 As LongPtr
  hStdInput As LongPtr
  hStdOutput As LongPtr
  hStdError As LongPtr
End Type

Private Type PROCESS_INFORMATION
  hProcess As LongPtr
  hThread As LongPtr
  dwProcessId As Long
  dwThreadId As Long
End Type

Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As LongPtr)
Public Declare Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (Destination As Any, ByVal Length As LongPtr)
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function GetMyPId Lib "kernel32" Alias "GetCurrentProcessId" () As Long

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function CreateFileMappingW Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpAttributes As LongPtr, ByVal flProtect As Long, ByVal dwMaximumSizeHigh As Long, ByVal dwMaximumSizeLow As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function OpenFileMappingW Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As LongPtr) As LongPtr
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As LongPtr) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare Function VirtualProtect Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flNewProtect As Long, lpflOldProtect As Long) As Long
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal dwFreeType As Long) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As LongLong) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As LongLong) As Long

Dim m_hBlock As LongPtr
Dim m_Frequency As LongLong

'Milliseconds since some moment in the past, with fractions: only for differences.
Public Function PreciseMs() As Double
  Dim t As LongLong
  If m_Frequency = 0 Then Call QueryPerformanceFrequency(m_Frequency)
  Call QueryPerformanceCounter(t)
  PreciseMs = ((CDbl(t) * 1000#) / CDbl(m_Frequency))
End Function

'HiddenCounts: a process that this one may not open (started as administrator) counts as running.
Public Function IsProcessAlive(ByVal ProcessId As Long, Optional ByVal HiddenCounts As Boolean = False) As Boolean
  Dim h As LongPtr
  If (ProcessId = 0) Or (ProcessId = -1) Then Exit Function
  h = OpenProcess(SYNCHRONIZE, 0, ProcessId)
  If h = 0 Then
    If HiddenCounts = True Then IsProcessAlive = (Err.LastDllError = ERROR_ACCESS_DENIED)
  Else
    IsProcessAlive = (WaitForSingleObject(h, 0) = WAIT_TIMEOUT)
    Call CloseHandle(h)
  End If
End Function

'Starts this program once more with Parameters (no spaces to protect). Returns its process ID, or 0 and the system's error number.
Public Function StartOwnProgram(Parameters As String, LastError As Long) As Long
  Dim si As STARTUPINFO, pi As PROCESS_INFORMATION, exe As String, cmd As String
  LastError = 0
  exe = String$(32768, vbNullChar)
  exe = Left$(exe, GetModuleFileNameW(0, StrPtr(exe), 32768))
  cmd = (Chr$(34) & exe & Chr$(34) & " " & Parameters)
  si.cb = LenB(si)
  si.dwFlags = STARTF_FORCEOFFFEEDBACK   'A worker has no window: without this the cursor shows "starting" for some seconds.
  If CreateProcessW(StrPtr(exe), StrPtr(cmd), 0, 0, 0, 0, 0, 0, si, pi) <> 0 Then
    Call CloseHandle(pi.hThread)
    Call CloseHandle(pi.hProcess)
    StartOwnProgram = pi.dwProcessId
  Else
    LastError = Err.LastDllError
  End If
End Function

'--- Shared memory ---

'Opens the shared memory Name of Size bytes and returns its address, 0 = failed. Create: makes it when there is none; new
'memory is all zero. One block per process.
Public Function OpenSharedBlock(Name As String, ByVal Size As Long, ByVal Create As Boolean) As LongPtr
  Dim n As String
  If m_hBlock <> 0 Then Exit Function
  n = ("Local\" & Name)
  If Create = True Then
    m_hBlock = CreateFileMappingW(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, Size, StrPtr(n))
  Else
    m_hBlock = OpenFileMappingW(FILE_MAP_ALL_ACCESS, 0, StrPtr(n))
  End If
  If m_hBlock = 0 Then Exit Function
  OpenSharedBlock = MapViewOfFile(m_hBlock, FILE_MAP_ALL_ACCESS, 0, 0, Size)   'Fails if it is smaller.
  If OpenSharedBlock = 0 Then CloseSharedBlock 0
End Function

Public Sub CloseSharedBlock(ByVal Address As LongPtr)
  If Address <> 0 Then Call UnmapViewOfFile(Address)
  If m_hBlock <> 0 Then Call CloseHandle(m_hBlock)
  m_hBlock = 0
End Sub

'--- Memory for machine code ---

'Copies the first Size bytes of Code to memory that can be executed (and no longer written). Returns its address, 0 = failed.
Public Function MakeExecutable(Code() As Byte, ByVal Size As Long) As LongPtr
  Dim a As LongPtr, old As Long
  a = VirtualAlloc(0, Size, MEM_COMMIT_RESERVE, PAGE_READWRITE)
  If a = 0 Then Exit Function
  CopyMemory ByVal a, Code(0), Size
  If VirtualProtect(a, Size, PAGE_EXECUTE_READ, old) = 0 Then
    Call VirtualFree(a, 0, MEM_RELEASE)
    Exit Function
  End If
  MakeExecutable = a
End Function

Public Sub FreeExecutable(ByVal Address As LongPtr, ByVal Size As Long)
  If Address <> 0 Then Call VirtualFree(Address, 0, MEM_RELEASE)
End Sub
