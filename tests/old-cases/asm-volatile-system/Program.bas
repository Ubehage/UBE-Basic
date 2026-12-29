Function Main() As Long
  If (Work(True) <> Work(False)) Then Main = 1: Exit Function
  If (Work(True) <> Work(True)) Then Main = 2: Exit Function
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
      Asm Uses rsi, rdi, xmm6, xmm7, xmm8, xmm9, xmm10, xmm11, xmm12, xmm13, xmm14, xmm15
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
        mov rsi, -1
        mov rdi, -1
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
  Asm Uses rsi, rdi, xmm6, xmm7, xmm8, xmm9, xmm10, xmm11, xmm12, xmm13, xmm14, xmm15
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
    mov rsi, -1
    mov rdi, -1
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
