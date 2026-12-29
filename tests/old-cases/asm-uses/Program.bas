Function Main() As Long
  If (Work(True) <> Work(False)) Then Main = 1: Exit Function
  If (Work(True) <> Work(True)) Then Main = 2: Exit Function
  If (MaxLeaf() < 1) Then Main = 3: Exit Function
  If (Twice(21) <> 42) Then Main = 4: Exit Function
  Main = 42
End Function

'The same sums twice: with the blocks (UseAsm) and without; equal when the blocks changed nothing the procedure
'and its callers keep.
Private Function Work(ByVal UseAsm As Boolean) As Double
  Dim I As Long, K As Long, Total As LongLong
  Dim A As Long, B As Long, C As Long, D As Long, E As Long, F As Long
  Dim X As Double, Y As Double
  X = 1: Y = 0.5
  For I = 1 To 1000
    K = (I * 3)
    A = (A + I): B = (B + K): C = (C Xor I): D = (D + 1): E = (E + 2): F = (F + (I Mod 7))
    If UseAsm Then
      Total = (Total + Spoil(I))
      Asm Uses rbx, rsi, rdi, r12, r13, r14, r15, xmm6, xmm7, xmm8, xmm9, xmm10, xmm11, xmm12, xmm13, xmm14, xmm15
        mov rax, -1
        mov rcx, rax
        mov rdx, rax
        mov r8, rax
        mov r9, rax
        mov r10, rax
        mov r11, rax
        pcmpeqd xmm0, xmm0
        pcmpeqd xmm1, xmm1
        pcmpeqd xmm2, xmm2
        pcmpeqd xmm3, xmm3
        pcmpeqd xmm4, xmm4
        pcmpeqd xmm5, xmm5
        std
        cld
        mov rbx, -1
        mov rsi, rbx
        mov rdi, rbx
        mov r12, rbx
        mov r13, rbx
        mov r14, rbx
        mov r15, rbx
        pcmpeqd xmm6, xmm6
        pcmpeqd xmm7, xmm7
        pcmpeqd xmm8, xmm8
        pcmpeqd xmm9, xmm9
        pcmpeqd xmm10, xmm10
        pcmpeqd xmm11, xmm11
        pcmpeqd xmm12, xmm12
        pcmpeqd xmm13, xmm13
        pcmpeqd xmm14, xmm14
        pcmpeqd xmm15, xmm15
      End Asm
    Else
      Total = (Total + (I + 1))
    End If
    X = (X * 1.5): Y = (Y + X)
    If (X > 1E+100) Then X = 1
  Next I
  Work = (CDbl(A) + B + C + D + E + F + X + Y + Total)
End Function

'N + 1, from a block that then spoils the same registers as Work's.
Private Function Spoil(ByVal N As Long) As Long
  Dim R As Long
  Asm Uses rbx, rsi, rdi, r12, r13, r14, r15, xmm6, xmm7, xmm8, xmm9, xmm10, xmm11, xmm12, xmm13, xmm14, xmm15
    mov eax, N
    add eax, 1
    mov R, eax
    mov rax, -1
    mov rcx, rax
    mov rdx, rax
    mov r8, rax
    mov r9, rax
    mov r10, rax
    mov r11, rax
    pcmpeqd xmm0, xmm0
    pcmpeqd xmm1, xmm1
    pcmpeqd xmm2, xmm2
    pcmpeqd xmm3, xmm3
    pcmpeqd xmm4, xmm4
    pcmpeqd xmm5, xmm5
    std
    cld
    mov rbx, -1
    mov rsi, rbx
    mov rdi, rbx
    mov r12, rbx
    mov r13, rbx
    mov r14, rbx
    mov r15, rbx
    pcmpeqd xmm6, xmm6
    pcmpeqd xmm7, xmm7
    pcmpeqd xmm8, xmm8
    pcmpeqd xmm9, xmm9
    pcmpeqd xmm10, xmm10
    pcmpeqd xmm11, xmm11
    pcmpeqd xmm12, xmm12
    pcmpeqd xmm13, xmm13
    pcmpeqd xmm14, xmm14
    pcmpeqd xmm15, xmm15
  End Asm
  Spoil = R
End Function

'cpuid changes rbx, which the system keeps: Uses names it (written in any case). Leaf 0 gives the highest leaf, at
'least 1 on every x86-64.
Private Function MaxLeaf() As Long
  Dim R As Long
  ASM uses RBX ' cpuid writes eax, ebx, ecx and edx
    xor eax, eax
    cpuid
    mov R, eax
  End Asm
  MaxLeaf = R
End Function

'A volatile register and one named twice are allowed after Uses; they change nothing.
Private Function Twice(ByVal N As Long) As Long
  Dim R As Long
  Asm Uses rax, rbx, rbx
    mov ebx, N
    add ebx, ebx
    mov R, ebx
  End Asm
  Twice = R
End Function
