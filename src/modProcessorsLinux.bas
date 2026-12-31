Attribute VB_Name = "modProcessorsLinux"
Option Explicit

'The processors of the PC on Linux: how they are arranged (/sys), pinning this process to one, and their load (/proc/stat);
'the same public procedures as modProcessors.bas (Windows).

Private Const CPU_FOLDER As String = "/sys/devices/system/cpu/"
Private Const MASK_LONGS As Long = 128     'processors 0 to 8191

Private Declare Function c_sched_setaffinity Lib "libc.so.6" Alias "sched_setaffinity" (ByVal ProcessID As Long, ByVal Size As LongPtr, ByVal Mask As LongPtr) As Long
Private Declare Function c_sched_getaffinity Lib "libc.so.6" Alias "sched_getaffinity" (ByVal ProcessID As Long, ByVal Size As LongPtr, ByVal Mask As LongPtr) As Long

Dim m_Busy() As Double      'per slot: the counts of the last reading
Dim m_Total() As Double
Dim m_HasCounts As Boolean

'A list as in "0-3,8,10-11": its numbers.
Private Function NumbersOf(List As String) As Collection
  Dim c As New Collection, p() As String, q() As String, i As Long, n As Long, t As String
  t = Trim$(Replace$(List, vbLf, ""))
  If Len(t) > 0 Then
    p = Split(t, ",")
    For i = 0 To UBound(p)
      q = Split(p(i), "-")
      For n = CLng(Val(q(0))) To CLng(Val(q(UBound(q))))
        c.Add n
      Next
    Next
  End If
  Set NumbersOf = c
End Function

'The position of Key in Keys (1 to Count); a new one is added.
Private Function KeyIndex(Keys() As String, Count As Long, Key As String) As Long
  Dim i As Long
  For i = 1 To Count
    If Keys(i) = Key Then
      KeyIndex = i
      Exit Function
    End If
  Next
  Count = (Count + 1)
  Keys(Count) = Key
  KeyIndex = Count
End Function

'Fills the arrangement of Info: every processor that is switched on gets a slot, by number.
Public Sub LoadCPUMap(Info As CPU_Info)
  Dim cpus As Collection, v As Variant, s As Long, n As Long, f As String, k As String, cores() As String, packages() As String, c As Long
  Info.PhysicalCores = 0
  Info.Packages = 0
  Set cpus = NumbersOf(ReadSystemFile(CPU_FOLDER & "online"))
  If cpus.Count = 0 Then cpus.Add 0
  n = cpus.Count
  ReDim Info.KernelsPerCore(1 To n)
  ReDim Info.CorePackage(1 To n)
  ReDim Info.SlotCore(1 To n)
  ReDim Info.SlotGroup(1 To n)
  ReDim Info.SlotNumber(1 To n)
  ReDim Info.SlotNode(1 To n)
  ReDim Info.SlotNodeIndex(1 To n)
  ReDim cores(1 To n)
  ReDim packages(1 To n)
  For Each v In cpus
    s = (s + 1)
    Info.SlotNumber(s) = v
    f = (CPU_FOLDER & "cpu" & v & "/topology/")
    k = ReadSystemFile(f & "thread_siblings_list")   'The processors of its core: names the core.
    If Len(k) = 0 Then k = CStr(v)
    c = KeyIndex(cores, Info.PhysicalCores, k)
    Info.SlotCore(s) = c
    Info.KernelsPerCore(c) = (Info.KernelsPerCore(c) + 1)
    Info.CorePackage(c) = KeyIndex(packages, Info.Packages, ReadSystemFile(f & "physical_package_id"))
  Next
  Info.Groups = 1
End Sub

'Pins this process to the logical processor of a worker slot. Returns False when it could not be pinned: the worker must then
'not run at all. The result is checked afterwards: a control group can take processors away.
Public Function PinToProcessor(Info As CPU_Info, ByVal Slot As Long) As Boolean
  Dim want(0 To (MASK_LONGS - 1)) As LongLong, got(0 To (MASK_LONGS - 1)) As LongLong, n As Long, i As Long
  n = Info.SlotNumber(Slot)
  If (n \ 64) >= MASK_LONGS Then Exit Function
  If (n Mod 64) = 63 Then want(n \ 64) = &H8000000000000000^ Else want(n \ 64) = CLngLng(2 ^ (n Mod 64))
  If c_sched_setaffinity(0, (MASK_LONGS * 8), VarPtr(want(0))) <> 0 Then Exit Function
  If c_sched_getaffinity(0, (MASK_LONGS * 8), VarPtr(got(0))) <> 0 Then Exit Function
  For i = 0 To (MASK_LONGS - 1)
    If got(i) <> want(i) Then Exit Function
  Next
  PinToProcessor = True
End Function

'The load of every processor since the last call, in percent: Loads(0) is slot 1. After Restart it only starts to count and
'leaves Loads alone.
Public Sub ReadCPULoads(Info As CPU_Info, ByVal Slots As Long, ByVal Restart As Boolean, Loads() As Double)
  Dim lines() As String, p() As String, i As Long, j As Long, s As Long, n As Long, busy As Double, total As Double, v As Double
  If m_HasCounts = False Then
    ReDim m_Busy(1 To Slots)
    ReDim m_Total(1 To Slots)
    m_HasCounts = True
  End If
  'cpuN user nice system idle iowait irq softirq steal guest guest_nice (guest time is in user and nice already)
  lines = Split(ReadSystemFile("/proc/stat"), vbLf)
  s = 1
  For i = 0 To UBound(lines)
    If lines(i) Like "cpu#*" Then
      p = Split(lines(i), " ")
      n = CLng(Val(Mid$(p(0), 4)))
      Do While (s < Slots) And (Info.SlotNumber(s) < n)    'Both go up by number.
        s = (s + 1)
      Loop
      If Info.SlotNumber(s) = n Then
        busy = 0
        total = 0
        For j = 1 To UBound(p)
          If j > 8 Then Exit For
          v = Val(p(j))
          total = (total + v)
          If (j <> 4) And (j <> 5) Then busy = (busy + v)
        Next
        If (Restart = False) And (total > m_Total(s)) Then
          v = ((100# * (busy - m_Busy(s))) / (total - m_Total(s)))
          If v < 0 Then v = 0
          If v > 100 Then v = 100
          Loads(s - 1) = v
        End If
        m_Busy(s) = busy
        m_Total(s) = total
      End If
    End If
  Next
End Sub

Public Sub EndCPULoads()
End Sub
