Attribute VB_Name = "modStress"
Option Explicit

'The stress code a worker runs: one of the two built-in kernels at the bottom, or the user script its slot was given.
'
'The kernels work on a table of 27 vectors of 32 bytes (8 Singles each), 64-byte aligned:
'     0  6 vectors: start values, in [1, 2)
'   192  1 vector:  chain addend K, in [1, 2)
'   224  6 vectors: chain multipliers, in [0.5, 0.95)
'   416  4 vectors: filler multipliers, in [0.5, 2)
'   544  4 vectors: filler addends, in [1, 2)
'   672  6 vectors: the kernel stores its final values here
'A chain computes x = x*A + K, which goes to K/(1-A): operands with many different bits, never zero, infinite or denormal.

Private Const STRESS_TABLE_SIZE As Long = 864
Private Const STRESS_TABLE_ALIGN As Long = 64

Private Const STRESS_CALL_MS As Double = 150    'Target duration of one StressLoop call.
Private Const CALIBRATE_MIN_MS As Double = 20   'Shortest timing run that is trusted for calibration.

Dim m_Ready As Boolean
Dim m_UseAVX As Boolean
Dim m_Table() As Byte
Dim m_TableAddr As LongPtr
Dim m_Iterations As LongLong

'User script the main window assigned to this worker (modSharedMemory, script area). m_ScriptAddr = 0: the built-in kernel.
Dim m_ScriptAddr As LongPtr
Dim m_ScriptSize As Long
Dim m_ScriptIterations As LongLong
Dim m_ScriptEntry As Long    'Library entry and change number that were looked at last.
Dim m_ScriptChange As Long

'Runs the stress code once, for about STRESS_CALL_MS (a script: its own ms).
Public Sub StressLoop()
  Dim wantEntry As Long, wantChange As Long
  If m_Ready = False Then
    Select Case GetCPUCapabilities()
      Case CPU_Capabilities.ccFMA, CPU_Capabilities.ccAVX_YMM
        m_UseAVX = True
    End Select
    m_TableAddr = PrepareStressTable(m_Table)
    m_Iterations = CalibrateIterations(0, STRESS_CALL_MS)
    m_Ready = True
    WriteSharedScriptReport SharedMemOffset, 0, 0
  End If
  ReadSharedScriptState SharedMemOffset, wantEntry, wantChange
  If (wantEntry <> m_ScriptEntry) Or (wantChange <> m_ScriptChange) Then LoadSharedScript wantEntry
  If m_ScriptAddr <> 0 Then
    RunCode m_ScriptAddr, m_ScriptIterations
  Else
    RunCode 0, m_Iterations
  End If
End Sub

'Runs the code at Address, 0 = the built-in kernel for this processor.
Private Sub RunCode(ByVal Address As LongPtr, ByVal Iterations As LongLong)
  If Address <> 0 Then
    CallCode Address, Iterations, 0
  ElseIf m_UseAVX = True Then
    KernelAVX Iterations, m_TableAddr
  Else
    KernelSSE Iterations, m_TableAddr
  End If
End Sub

'Takes over library entry Entry, or goes back to the built-in kernel when Entry is 0, the entry is
'empty or this CPU cannot run it. Reports the outcome in the slot's fields of the script area.
Private Sub LoadSharedScript(ByVal Entry As Long)
  Dim change As Long, code() As Byte, size As Long, feat As Long, ms As Long
  If ReadSharedScript(Entry, change, code, size, feat, ms) = False Then Exit Sub  'Being written: look again next time.
  m_ScriptEntry = Entry
  m_ScriptChange = change
  FreeExecutable m_ScriptAddr, m_ScriptSize
  m_ScriptAddr = 0
  If size > 0 Then
    If ((feat And (Not GetCPUScriptFeatures())) = 0) And (ms >= ASM_MIN_MS) And (ms <= ASM_MAX_MS) Then
      m_ScriptAddr = MakeExecutable(code, size)
      m_ScriptSize = size
      If m_ScriptAddr <> 0 Then m_ScriptIterations = CalibrateIterations(m_ScriptAddr, CDbl(ms))
    End If
  End If
  If m_ScriptAddr <> 0 Then
    WriteSharedScriptReport SharedMemOffset, Entry, change
  Else
    WriteSharedScriptReport SharedMemOffset, 0, 0
  End If
End Sub

'Allocates and fills the kernels' table. Returns its aligned address inside Table(), which must stay as it is for as long as
'the address is used.
Private Function PrepareStressTable(Table() As Byte) As LongPtr
  Dim a As LongPtr, slot As Long, lane As Long, v As Single
  ReDim Table(0 To (STRESS_TABLE_SIZE + STRESS_TABLE_ALIGN - 1)) As Byte
  a = VarPtr(Table(0))
  Do While (a Mod STRESS_TABLE_ALIGN) <> 0
    a = (a + 1)
  Loop
  Call Rnd(-1)        'Same "random" values in every run.
  Randomize 1234
  For slot = 0 To 20  'Slots 21 to 26 stay zero; the kernel writes them.
    For lane = 0 To 7
      Select Case slot
        Case 7 To 12  'chain multipliers
          v = (0.5! + (0.45! * Rnd))
        Case 13 To 16 'filler multipliers
          v = (0.5! + (1.5! * Rnd))
        Case Else
          v = (1! + Rnd)
      End Select
      CopyMemory ByVal (a + (slot * 32) + (lane * 4)), v, 4
    Next
  Next
  PrepareStressTable = a
End Function

'Finds the iteration count that makes one run of the code at Address (0 = the built-in kernel) last about TargetMs.
Private Function CalibrateIterations(ByVal Address As LongPtr, ByVal TargetMs As Double) As LongLong
  Dim t0 As Double, n As Double, ms As Double, tries As Long
  RunCode Address, 1000  'Warm up (wide vector units power up on first use).
  n = 1000
  Do
    t0 = PreciseMs()
    RunCode Address, CLngLng(n)
    ms = (PreciseMs() - t0)
    If ms >= CALIBRATE_MIN_MS Then Exit Do
    n = (n * 4)
    tries = (tries + 1)
  Loop Until (tries >= 12) Or (n > 500000000#)
  If ms > 0 Then n = ((n * TargetMs) / ms)
  If n < 1000 Then n = 1000
  If n > 2000000000# Then n = 2000000000#
  CalibrateIterations = CLngLng(n)
End Function

'--- The built-in kernels ---

'Independent YMM MUL and ADD operations: each writes a scratch register without reading it, so nothing waits and the
'multipliers and adders stay busy. It drew more power than any FMA kernel (measured with the 32-bit version on a Ryzen 9
'3950X). ymm0-5 are the sources, ymm6 and ymm7 the scratch registers. The same instructions as tools/kernels/ind_muladd.asm
'of CPU-Stress.
Private Sub KernelAVX(ByVal Iterations As LongLong, ByVal Table As LongPtr)
  Asm
    mov rcx, Iterations
    mov rdx, Table
    test rcx, rcx
    jz done
    vmovaps ymm0, [rdx + 0]
    vmovaps ymm1, [rdx + 32]
    vmovaps ymm2, [rdx + 64]
    vmovaps ymm3, [rdx + 96]
    vmovaps ymm4, [rdx + 128]
    vmovaps ymm5, [rdx + 160]
again:
    vmulps ymm6, ymm0, ymm1
    vaddps ymm7, ymm2, ymm3
    vmulps ymm6, ymm4, ymm2
    vaddps ymm7, ymm1, ymm5
    vmulps ymm6, ymm1, ymm2
    vaddps ymm7, ymm3, ymm4
    vmulps ymm6, ymm5, ymm3
    vaddps ymm7, ymm2, ymm0
    vmulps ymm6, ymm2, ymm3
    vaddps ymm7, ymm4, ymm5
    vmulps ymm6, ymm0, ymm4
    vaddps ymm7, ymm3, ymm1
    vmulps ymm6, ymm3, ymm4
    vaddps ymm7, ymm5, ymm0
    vmulps ymm6, ymm1, ymm5
    vaddps ymm7, ymm4, ymm2
    vmulps ymm6, ymm4, ymm5
    vaddps ymm7, ymm0, ymm1
    vmulps ymm6, ymm2, ymm0
    vaddps ymm7, ymm5, ymm3
    vmulps ymm6, ymm5, ymm0
    vaddps ymm7, ymm1, ymm2
    vmulps ymm6, ymm3, ymm1
    vaddps ymm7, ymm0, ymm4
    vmulps ymm6, ymm0, ymm1
    vaddps ymm7, ymm2, ymm3
    vmulps ymm6, ymm4, ymm2
    vaddps ymm7, ymm1, ymm5
    vmulps ymm6, ymm1, ymm2
    vaddps ymm7, ymm3, ymm4
    vmulps ymm6, ymm5, ymm3
    vaddps ymm7, ymm2, ymm0
    vmulps ymm6, ymm2, ymm3
    vaddps ymm7, ymm4, ymm5
    vmulps ymm6, ymm0, ymm4
    vaddps ymm7, ymm3, ymm1
    vmulps ymm6, ymm3, ymm4
    vaddps ymm7, ymm5, ymm0
    vmulps ymm6, ymm1, ymm5
    vaddps ymm7, ymm4, ymm2
    vmulps ymm6, ymm4, ymm5
    vaddps ymm7, ymm0, ymm1
    vmulps ymm6, ymm2, ymm0
    vaddps ymm7, ymm5, ymm3
    vmulps ymm6, ymm5, ymm0
    vaddps ymm7, ymm1, ymm2
    vmulps ymm6, ymm3, ymm1
    vaddps ymm7, ymm0, ymm4
    dec rcx
    jnz again
    vmovaps [rdx + 672], ymm0
    vmovaps [rdx + 704], ymm1
    vmovaps [rdx + 736], ymm2
    vmovaps [rdx + 768], ymm3
    vmovaps [rdx + 800], ymm4
    vmovaps [rdx + 832], ymm5
    vzeroupper
done:
  End Asm
End Sub

'Six chains of MUL and ADD (xmm0-5; xmm6 = K) with filler operations in xmm7. SSE1 instructions only. The same instructions
'as tools/kernels/sse_mix.asm of CPU-Stress.
Private Sub KernelSSE(ByVal Iterations As LongLong, ByVal Table As LongPtr)
  Asm
    mov rcx, Iterations
    mov rdx, Table
    test rcx, rcx
    jz done
    movaps xmm0, [rdx + 0]
    movaps xmm1, [rdx + 32]
    movaps xmm2, [rdx + 64]
    movaps xmm3, [rdx + 96]
    movaps xmm4, [rdx + 128]
    movaps xmm5, [rdx + 160]
    movaps xmm6, [rdx + 192]
again:
    mulps xmm0, [rdx + 224]
    addps xmm0, xmm6
    movaps xmm7, xmm1
    mulps xmm7, [rdx + 416]
    movaps xmm7, xmm2
    addps xmm7, [rdx + 544]
    mulps xmm1, [rdx + 256]
    addps xmm1, xmm6
    movaps xmm7, xmm2
    mulps xmm7, [rdx + 448]
    movaps xmm7, xmm3
    addps xmm7, [rdx + 576]
    mulps xmm2, [rdx + 288]
    addps xmm2, xmm6
    movaps xmm7, xmm3
    mulps xmm7, [rdx + 480]
    movaps xmm7, xmm4
    addps xmm7, [rdx + 608]
    mulps xmm3, [rdx + 320]
    addps xmm3, xmm6
    movaps xmm7, xmm4
    mulps xmm7, [rdx + 512]
    movaps xmm7, xmm5
    addps xmm7, [rdx + 640]
    mulps xmm4, [rdx + 352]
    addps xmm4, xmm6
    movaps xmm7, xmm5
    mulps xmm7, [rdx + 416]
    movaps xmm7, xmm0
    addps xmm7, [rdx + 544]
    mulps xmm5, [rdx + 384]
    addps xmm5, xmm6
    movaps xmm7, xmm0
    mulps xmm7, [rdx + 448]
    movaps xmm7, xmm1
    addps xmm7, [rdx + 576]
    mulps xmm0, [rdx + 224]
    addps xmm0, xmm6
    movaps xmm7, xmm1
    mulps xmm7, [rdx + 416]
    movaps xmm7, xmm2
    addps xmm7, [rdx + 544]
    mulps xmm1, [rdx + 256]
    addps xmm1, xmm6
    movaps xmm7, xmm2
    mulps xmm7, [rdx + 448]
    movaps xmm7, xmm3
    addps xmm7, [rdx + 576]
    mulps xmm2, [rdx + 288]
    addps xmm2, xmm6
    movaps xmm7, xmm3
    mulps xmm7, [rdx + 480]
    movaps xmm7, xmm4
    addps xmm7, [rdx + 608]
    mulps xmm3, [rdx + 320]
    addps xmm3, xmm6
    movaps xmm7, xmm4
    mulps xmm7, [rdx + 512]
    movaps xmm7, xmm5
    addps xmm7, [rdx + 640]
    mulps xmm4, [rdx + 352]
    addps xmm4, xmm6
    movaps xmm7, xmm5
    mulps xmm7, [rdx + 416]
    movaps xmm7, xmm0
    addps xmm7, [rdx + 544]
    mulps xmm5, [rdx + 384]
    addps xmm5, xmm6
    movaps xmm7, xmm0
    mulps xmm7, [rdx + 448]
    movaps xmm7, xmm1
    addps xmm7, [rdx + 576]
    dec rcx
    jnz again
    movaps [rdx + 672], xmm0
    movaps [rdx + 704], xmm1
    movaps [rdx + 736], xmm2
    movaps [rdx + 768], xmm3
    movaps [rdx + 800], xmm4
    movaps [rdx + 832], xmm5
done:
  End Asm
End Sub
