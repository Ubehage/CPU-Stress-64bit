Attribute VB_Name = "modCPU"
Option Explicit

'What the processor is and can do. How the processors are arranged, pinning and load are in modProcessors (Windows) and
'modProcessorsLinux.

Public Enum CPU_Capabilities
  ccAVX = &H1
  ccAVX_YMM = &H2
  ccSSE2 = &H3    'every x86-64 processor has it
  ccFMA = &H5     'AVX on YMM registers plus FMA3.
End Enum

Public Type CPU_Info
  Name As String
  PhysicalCores As Long
  KernelsPerCore() As Long  'Per physical core (1-based): number of logical processors.
  CorePackage() As Long     'Per physical core: the package (physical CPU) it belongs to, 1-based.
  Packages As Long          'Number of packages (physical CPUs).
  SlotCore() As Long        'Per worker slot (1 To TotalCores): the physical core of its logical processor.
  SlotGroup() As Long       'Per worker slot: the processor group of its logical processor (Windows).
  SlotNumber() As Long      'Per worker slot: the number of its logical processor (Windows: within the group).
  SlotNode() As Long        'Per worker slot: the NUMA node of its logical processor (Windows).
  SlotNodeIndex() As Long   'Per worker slot: its zero-based index within that NUMA node (Windows).
  Groups As Long            'Processor groups in use; more than 1 = workers are pinned by group affinity.
End Type

Global CPUInfo As CPU_Info
Global TotalCores As Long

Public Sub FillCPUInfo()
  Dim i As Long
  LoadCPUMap CPUInfo
  CPUInfo.Name = GetCPUName()
  TotalCores = 0
  For i = 1 To CPUInfo.PhysicalCores
    TotalCores = (TotalCores + CPUInfo.KernelsPerCore(i))
  Next
  If TotalCores > SHAREDMEM_LAST_SLOT Then TotalCores = SHAREDMEM_LAST_SLOT
End Sub

'Pins this process to the logical processor of a worker slot (1 To TotalCores). False = it must not run at all.
Public Function LockProcessToCPU(ByVal Slot As Long) As Boolean
  If (Slot < 1) Or (Slot > TotalCores) Then Exit Function
  LockProcessToCPU = PinToProcessor(CPUInfo, Slot)
End Function

'The name the processor gives itself: 48 characters from CPUID leaves 80000002h to 80000004h.
Private Function GetCPUName() As String
  Dim r As CPUID_RESULT, i As Long, s As String
  AskCPU &H80000000, 0, r
  If (r.EAX >= 0) Or (r.EAX < &H80000004) Then
    GetCPUName = "Unknown Processor"
    Exit Function
  End If
  For i = &H80000002 To &H80000004
    AskCPU i, 0, r
    s = (s & TextOfLong(r.EAX) & TextOfLong(r.EBX) & TextOfLong(r.ECX) & TextOfLong(r.EDX))
  Next
  GetCPUName = Trim$(s)
  If Len(GetCPUName) = 0 Then GetCPUName = "Unknown Processor"
End Function

Private Function TextOfLong(ByVal Value As Long) As String
  Dim b(0 To 3) As Byte, i As Long
  CopyMemory b(0), Value, 4
  For i = 0 To 3
    If b(i) <> 0 Then TextOfLong = (TextOfLong & Chr$(b(i)))
  Next
End Function

Public Function GetCPUCapabilities() As CPU_Capabilities
  Dim r As CPUID_RESULT
  AskCPU 1, 0, r
  If (r.ECX And &H10000000) = 0 Then
    GetCPUCapabilities = ccSSE2
  ElseIf IsYMMEnabled(r.ECX) = False Then
    GetCPUCapabilities = ccAVX
  ElseIf (r.ECX And &H1000&) <> 0 Then
    GetCPUCapabilities = ccFMA    'FMA3: ECX bit 12
  Else
    GetCPUCapabilities = ccAVX_YMM
  End If
End Function

'XGETBV raises #UD unless the system has enabled XSAVE (OSXSAVE, bit 27 of leaf 1's ECX), so that is checked first.
Private Function IsYMMEnabled(ByVal Leaf1ECX As Long) As Boolean
  If (Leaf1ECX And &H8000000) <> 0 Then IsYMMEnabled = ((ReadXCR0() And &H6) = &H6)
End Function

'What this CPU and the system can run, as the ASMF_* bits of modAsm: a user script may run only if all its
'ASM_RESULT.Features bits are set here. AVX, AVX2 and FMA also need the system to save the YMM state.
Public Function GetCPUScriptFeatures() As Long
  Dim r As CPUID_RESULT, f As Long, maxLeaf As Long, avxOK As Boolean
  AskCPU 0, 0, r
  maxLeaf = r.EAX
  AskCPU 1, 0, r
  If (r.EDX And &H1&) <> 0 Then f = (f Or ASMF_X87)             'EDX bit 0
  If (r.EDX And &H8000&) <> 0 Then f = (f Or ASMF_CMOV)         'bit 15
  If (r.EDX And &H2000000) <> 0 Then f = (f Or ASMF_SSE)        'bit 25
  If (r.EDX And &H4000000) <> 0 Then f = (f Or ASMF_SSE2)       'bit 26
  If (r.ECX And &H1&) <> 0 Then f = (f Or ASMF_SSE3)            'ECX bit 0
  If (r.ECX And &H2&) <> 0 Then f = (f Or ASMF_PCLMUL)          'bit 1
  If (r.ECX And &H200&) <> 0 Then f = (f Or ASMF_SSSE3)         'bit 9
  If (r.ECX And &H80000) <> 0 Then f = (f Or ASMF_SSE41)        'bit 19
  If (r.ECX And &H100000) <> 0 Then f = (f Or ASMF_SSE42)       'bit 20
  If (r.ECX And &H800000) <> 0 Then f = (f Or ASMF_POPCNT)      'bit 23
  If (r.ECX And &H2000000) <> 0 Then f = (f Or ASMF_AES)        'bit 25
  If (r.ECX And &H40000000) <> 0 Then f = (f Or ASMF_RDRAND)    'bit 30
  If (r.ECX And &H10000000) <> 0 Then avxOK = IsYMMEnabled(r.ECX) 'bit 28
  If avxOK = True Then
    f = (f Or ASMF_AVX)
    If (r.ECX And &H1000&) <> 0 Then f = (f Or ASMF_FMA)        'bit 12
  End If
  If maxLeaf >= 7 Then
    AskCPU 7, 0, r
    If (r.EBX And &H8&) <> 0 Then f = (f Or ASMF_BMI1)          'EBX bit 3
    If (r.EBX And &H100&) <> 0 Then f = (f Or ASMF_BMI2)        'bit 8
    If (r.EBX And &H40000) <> 0 Then f = (f Or ASMF_RDSEED)     'bit 18
    If (r.EBX And &H80000) <> 0 Then f = (f Or ASMF_ADX)        'bit 19
    If (avxOK = True) And ((r.EBX And &H20&) <> 0) Then f = (f Or ASMF_AVX2) 'bit 5
  End If
  'Extended leaves: both numbers have the top bit set, so the signed comparison is right.
  AskCPU &H80000000, 0, r
  If (r.EAX < 0) And (r.EAX >= &H80000001) Then
    AskCPU &H80000001, 0, r
    If (r.ECX And &H1&) <> 0 Then f = (f Or ASMF_LAHF)          'ECX bit 0
    If (r.ECX And &H20&) <> 0 Then f = (f Or ASMF_LZCNT)        'bit 5
  End If
  GetCPUScriptFeatures = f
End Function
