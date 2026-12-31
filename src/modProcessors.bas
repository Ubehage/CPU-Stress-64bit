Attribute VB_Name = "modProcessors"
Option Explicit

'The processors of the PC on Windows: how they are arranged, pinning this process to one, and their load. The Linux version
'has a module with the same public procedures (modProcessorsLinux.bas).

Private Const RELATION_CORE As Long = 0
Private Const RELATION_NODE As Long = 1
Private Const RELATION_PACKAGE As Long = 3
Private Const RELATION_ALL As Long = &HFFFF&
Private Const PDH_FMT_DOUBLE As Long = &H200

Private Type GROUP_AFFINITY
  Mask As LongLong
  Group As Integer
  Reserved(0 To 2) As Integer
End Type

Private Type PDH_FMT_COUNTERVALUE
  CStatus As Long
  Padding As Long
  DoubleValue As Double
End Type

Private Declare Function GetLogicalProcessorInformationEx Lib "kernel32" (ByVal RelationshipType As Long, ByVal Buffer As LongPtr, ReturnedLength As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetCurrentThread Lib "kernel32" () As LongPtr
Private Declare Function SetProcessAffinityMask Lib "kernel32" (ByVal hProcess As LongPtr, ByVal dwProcessAffinityMask As LongLong) As Long
Private Declare Function GetProcessAffinityMask Lib "kernel32" (ByVal hProcess As LongPtr, lpProcessAffinityMask As LongLong, lpSystemAffinityMask As LongLong) As Long
Private Declare Function SetThreadGroupAffinity Lib "kernel32" (ByVal hThread As LongPtr, GroupAffinity As GROUP_AFFINITY, PreviousGroupAffinity As GROUP_AFFINITY) As Long
Private Declare Function GetThreadGroupAffinity Lib "kernel32" (ByVal hThread As LongPtr, GroupAffinity As GROUP_AFFINITY) As Long

Private Declare Function PdhOpenQueryW Lib "pdh.dll" (ByVal DataSource As LongPtr, ByVal UserData As LongPtr, Query As LongPtr) As Long
Private Declare Function PdhAddEnglishCounterW Lib "pdh.dll" (ByVal Query As LongPtr, ByVal CounterPath As LongPtr, ByVal UserData As LongPtr, Counter As LongPtr) As Long
Private Declare Function PdhCollectQueryData Lib "pdh.dll" (ByVal Query As LongPtr) As Long
Private Declare Function PdhGetFormattedCounterValue Lib "pdh.dll" (ByVal Counter As LongPtr, ByVal Format As Long, ByVal CounterType As LongPtr, Value As PDH_FMT_COUNTERVALUE) As Long
Private Declare Function PdhCloseQuery Lib "pdh.dll" (ByVal Query As LongPtr) As Long

Dim m_Query As LongPtr
Dim m_Counters() As LongPtr
Dim m_CounterCount As Long

'The bit of processor Number (0 to 63) in a mask.
Private Function MaskBit(ByVal Number As Long) As LongLong
  If Number = 63 Then MaskBit = &H8000000000000000^ Else MaskBit = CLngLng(2 ^ Number)
End Function

'Fills the arrangement of Info: every logical processor Windows can give to a thread gets a slot, by group and number.
Public Sub LoadCPUMap(Info As CPU_Info)
  Dim b() As Byte, size As Long, o As Long, n As Long, kind As Long, entry As Long, g As Long, groups As Integer, k As Long
  Dim mask As LongLong, gr As Integer, i As Long, s As Long, nodeNo As Long, last As Long, group As Long
  Dim mKind() As Long, mOwner() As Long, mGroup() As Long, mMask() As LongLong, mCount As Long
  Dim cores As Long, packages As Long, inNode() As Long, maxNode As Long
  Info.PhysicalCores = 0
  Call GetLogicalProcessorInformationEx(RELATION_ALL, 0, size)
  If size < 1 Then Exit Sub
  ReDim b(0 To (size - 1))
  If GetLogicalProcessorInformationEx(RELATION_ALL, VarPtr(b(0)), size) = 0 Then Exit Sub
  ReDim mKind(1 To size)
  ReDim mOwner(1 To size)
  ReDim mGroup(1 To size)
  ReDim mMask(1 To size)
  'SYSTEM_LOGICAL_PROCESSOR_INFORMATION_EX: Relationship 0, Size 4, then PROCESSOR_RELATIONSHIP (cores, packages) or
  'NUMA_NODE_RELATIONSHIP (NodeNumber 8); both have GroupCount at 30 (0 in a node = one) and GROUP_AFFINITYs of 16 bytes
  'from 32: Mask 0, Group 8.
  Do While (o + 48) <= size
    CopyMemory kind, b(o), 4
    CopyMemory entry, b(o + 4), 4
    If entry < 8 Then Exit Do
    If (kind = RELATION_CORE) Or (kind = RELATION_NODE) Or (kind = RELATION_PACKAGE) Then
      Select Case kind
        Case RELATION_CORE
          cores = (cores + 1)
          k = cores
        Case RELATION_PACKAGE
          packages = (packages + 1)
          k = packages
        Case Else
          CopyMemory k, b(o + 8), 4
          If k > maxNode Then maxNode = k
      End Select
      CopyMemory groups, b(o + 30), 2
      If groups < 1 Then groups = 1
      For g = 0 To (groups - 1)
        If (32 + ((g + 1) * 16)) > entry Then Exit For
        mCount = (mCount + 1)
        CopyMemory mMask(mCount), b(o + 32 + (g * 16)), 8
        CopyMemory gr, b(o + 40 + (g * 16)), 2
        mGroup(mCount) = gr
        mKind(mCount) = kind
        mOwner(mCount) = k
      Next
    End If
    o = (o + entry)
  Loop
  If cores < 1 Then Exit Sub
  last = -1
  For i = 1 To mCount
    If mGroup(i) > last Then last = mGroup(i)
  Next
  ReDim Info.KernelsPerCore(1 To cores)
  ReDim Info.CorePackage(1 To cores)
  ReDim Info.SlotCore(1 To ((last + 1) * 64))
  ReDim Info.SlotGroup(1 To ((last + 1) * 64))
  ReDim Info.SlotNumber(1 To ((last + 1) * 64))
  ReDim Info.SlotNode(1 To ((last + 1) * 64))
  ReDim Info.SlotNodeIndex(1 To ((last + 1) * 64))
  ReDim inNode(0 To maxNode)
  Info.Groups = 0
  For group = 0 To last
    k = s
    For n = 0 To 63
      mask = MaskBit(n)
      For i = 1 To mCount
        If (mKind(i) = RELATION_CORE) And (mGroup(i) = group) Then
          If (mMask(i) And mask) <> 0 Then Exit For
        End If
      Next
      If i <= mCount Then
        s = (s + 1)
        Info.SlotCore(s) = mOwner(i)
        Info.SlotGroup(s) = group
        Info.SlotNumber(s) = n
        Info.KernelsPerCore(mOwner(i)) = (Info.KernelsPerCore(mOwner(i)) + 1)
        If Info.CorePackage(mOwner(i)) = 0 Then Info.CorePackage(mOwner(i)) = 1
        nodeNo = 0
        For i = 1 To mCount
          If (mGroup(i) = group) And ((mMask(i) And mask) <> 0) Then
            If mKind(i) = RELATION_PACKAGE Then Info.CorePackage(Info.SlotCore(s)) = mOwner(i)
            If mKind(i) = RELATION_NODE Then nodeNo = mOwner(i)
          End If
        Next
        Info.SlotNode(s) = nodeNo
        Info.SlotNodeIndex(s) = inNode(nodeNo)
        inNode(nodeNo) = (inNode(nodeNo) + 1)
      End If
    Next
    If s > k Then Info.Groups = (Info.Groups + 1)
  Next
  If packages < 1 Then packages = 1
  Info.Packages = packages
  Info.PhysicalCores = cores
End Sub

'Pins this process to the logical processor of a worker slot. Returns False when it could not be pinned: the worker must then
'not run at all. The result is checked afterwards, because inside a job object that limits the affinity Windows reports
'success and keeps the job's processors (measured, CPU-Stress WORKPLAN T10.1).
Public Function PinToProcessor(Info As CPU_Info, ByVal Slot As Long) As Boolean
  Dim ga As GROUP_AFFINITY, old As GROUP_AFFINITY, m As LongLong, p As LongLong, s As LongLong
  m = MaskBit(Info.SlotNumber(Slot))
  If Info.Groups > 1 Then
    ga.Mask = m
    ga.Group = Info.SlotGroup(Slot)
    If SetThreadGroupAffinity(GetCurrentThread(), ga, old) <> 0 Then
      If GetThreadGroupAffinity(GetCurrentThread(), old) <> 0 Then PinToProcessor = ((old.Group = ga.Group) And (old.Mask = m))
    End If
  ElseIf SetProcessAffinityMask(GetCurrentProcess(), m) <> 0 Then
    If GetProcessAffinityMask(GetCurrentProcess(), p, s) <> 0 Then PinToProcessor = (p = m)
  End If
End Function

'The performance counter of a slot's processor. "\Processor(n)" knows one group; the instances of "\Processor Information" are
'named by NUMA node and the index within that node, not by group and number (measured, CPU-Stress WORKPLAN T11.1).
Private Function CounterPath(Info As CPU_Info, ByVal Slot As Long) As String
  If Info.Groups > 1 Then
    CounterPath = ("\Processor Information(" & Info.SlotNode(Slot) & "," & Info.SlotNodeIndex(Slot) & ")\% Processor Time")
  Else
    CounterPath = ("\Processor(" & Info.SlotNumber(Slot) & ")\% Processor Time")
  End If
End Function

'The load of every processor since the last call, in percent: Loads(0) is slot 1. After Restart it only starts to count and
'leaves Loads alone.
Public Sub ReadCPULoads(Info As CPU_Info, ByVal Slots As Long, ByVal Restart As Boolean, Loads() As Double)
  Dim i As Long, v As PDH_FMT_COUNTERVALUE
  If m_Query = 0 Then
    If PdhOpenQueryW(0, 0, m_Query) <> 0 Then
      m_Query = 0
      Exit Sub
    End If
    m_CounterCount = Slots
    ReDim m_Counters(0 To (Slots - 1))
    For i = 0 To (Slots - 1)
      Call PdhAddEnglishCounterW(m_Query, StrPtr(CounterPath(Info, (i + 1))), 0, m_Counters(i))
    Next
  End If
  Call PdhCollectQueryData(m_Query)
  If Restart = True Then Exit Sub
  For i = 0 To (m_CounterCount - 1)
    If m_Counters(i) <> 0 Then
      If PdhGetFormattedCounterValue(m_Counters(i), PDH_FMT_DOUBLE, 0, v) = 0 Then
        If v.CStatus = 0 Then Loads(i) = v.DoubleValue
      End If
    End If
  Next
End Sub

Public Sub EndCPULoads()
  If m_Query <> 0 Then Call PdhCloseQuery(m_Query)
  m_Query = 0
End Sub
