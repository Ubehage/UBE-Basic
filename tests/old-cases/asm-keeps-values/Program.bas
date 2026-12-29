Function Main() As Long
  Dim I As Long, K As Long
  Dim Sum As LongLong
  Dim D As Double
  D = 1
  For I = 1 To 100
    K = (I * 3)
    Asm SaveAll
      mov rax, -1
      mov rbx, rax
      mov rcx, rax
      mov rdx, rax
      mov rsi, rax
      mov rdi, rax
      mov r8, rax
      mov r9, rax
      mov r10, rax
      mov r11, rax
      mov r12, rax
      mov r13, rax
      mov r14, rax
      mov r15, rax
      pcmpeqd xmm0, xmm0
      pcmpeqd xmm1, xmm1
      pcmpeqd xmm2, xmm2
      pcmpeqd xmm3, xmm3
      pcmpeqd xmm4, xmm4
      pcmpeqd xmm5, xmm5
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
      std
      cld
      push rax
      push rbx
      pop rbx
      pop rax
    End Asm
    Sum = (Sum + K + I)
    D = (D * 2)
  Next I
  If (Sum <> 20200) Then Main = 1: Exit Function
  If (D <> 2 ^ 100) Then Main = 2: Exit Function
  If (I <> 101) Then Main = 3: Exit Function
  Main = 42
End Function
