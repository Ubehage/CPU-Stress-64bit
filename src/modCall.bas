Attribute VB_Name = "modCall"
Option Explicit

'Everything that needs instructions of its own: calling machine code, and asking the processor what it can do. The same on
'Windows and Linux. The stress kernels are in modStress.

Public Type CPUID_RESULT
  EAX As Long
  EBX As Long
  ECX As Long
  EDX As Long
End Type

'Calls the machine code at Address (a kernel of modAsm.AsmBuildKernel) with rcx = Iterations and rdx = Table. The code may
'change every register except rsp and rbp. All that Windows or Linux want kept are named here: SaveAll does not save r12 to
'r15 and, on Windows, xmm6 to xmm15 (UBE-Basic b2c6ea3d, reported).
Public Sub CallCode(ByVal Address As LongPtr, ByVal Iterations As LongLong, ByVal Table As LongPtr)
  Asm Uses rbx, rsi, rdi, r12, r13, r14, r15, xmm6, xmm7, xmm8, xmm9, xmm10, xmm11, xmm12, xmm13, xmm14, xmm15
    mov rax, Address
    mov rcx, Iterations
    mov rdx, Table
    call rax
  End Asm
End Sub

'Writes NewValue at Address if the Long there is Expected, in one step for every process and thread. Returns what was there.
Public Function CompareExchange(ByVal Address As LongPtr, ByVal NewValue As Long, ByVal Expected As Long) As Long
  Dim r As Long
  Asm
    mov rdx, Address
    mov ecx, NewValue
    mov eax, Expected
    lock cmpxchg [rdx], ecx
    mov r, eax
  End Asm
  CompareExchange = r
End Function

'The CPUID instruction.
Public Sub AskCPU(ByVal Leaf As Long, ByVal SubLeaf As Long, Result As CPUID_RESULT)
  Dim a As Long, b As Long, c As Long, d As Long
  Asm Uses rbx
    mov eax, Leaf
    mov ecx, SubLeaf
    cpuid
    mov a, eax
    mov b, ebx
    mov c, ecx
    mov d, edx
  End Asm
  Result.EAX = a
  Result.EBX = b
  Result.ECX = c
  Result.EDX = d
End Sub

'XCR0: which register states the operating system saves. Only when CPUID reports OSXSAVE (leaf 1, ECX bit 27).
Public Function ReadXCR0() As Long
  Dim v As Long
  Asm
    xor ecx, ecx
    xgetbv
    mov v, eax
  End Asm
  ReadXCR0 = v
End Function
