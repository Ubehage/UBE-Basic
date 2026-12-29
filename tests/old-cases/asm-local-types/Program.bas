Function Main() As Long
  Dim B As Byte, I As Integer, L As Long, Q As LongLong, F As Boolean
  Dim S As Single, D As Double, C As Currency, P As LongPtr
  B = 200
  I = 1000
  L = 100000
  Q = 5000000000#
  D = 1.5
  S = 2.5
  C = 1
  P = 7
  Asm
    add B, 50
    add I, 234
    shl L, 1
    mov rax, Q
    add rax, rax
    mov Q, rax
    not F
    movsd xmm0, D
    addsd xmm0, xmm0
    movsd D, xmm0
    movss xmm1, S
    mulss xmm1, xmm1
    movss S, xmm1
    add C, 20000
    inc P
  End Asm
  If (B <> 250) Then Main = 1: Exit Function
  If (I <> 1234) Then Main = 2: Exit Function
  If (L <> 200000) Then Main = 3: Exit Function
  If (Q <> 10000000000#) Then Main = 4: Exit Function
  If (F <> True) Then Main = 5: Exit Function
  If (D <> 3) Then Main = 6: Exit Function
  If (S <> 6.25) Then Main = 7: Exit Function
  If (C <> 3) Then Main = 8: Exit Function
  If (P <> 8) Then Main = 9: Exit Function
  Main = 42
End Function
