Private Type Big
  A(20000) As Long
  Last As Long
End Type

Private Type Pair
  A As Long
  B As Long
End Type

Private Sub AddTwice(R As Pair)
  Asm
    mov eax, R.A
    add R.B, eax
    add R.B, eax
  End Asm
End Sub

Private Sub Swap(X As Long, Y As Long)
  Asm
    mov eax, X
    mov ecx, Y
    mov X, ecx
    mov Y, eax
  End Asm
End Sub

Private Sub Same(X As Long, Y As Long)
  Asm
    add X, 1
    add Y, 10
  End Asm
End Sub

Function Main() As Long
  Dim B As Big
  Dim P As Pair
  Dim X As Long, Y As Long
  B.A(20000) = 1
  B.Last = 5
  Asm
    add B.Last, 2
    lea rax, B
    mov ecx, dword ptr [rax + 80000]
    add B.Last, ecx
  End Asm
  If (B.Last <> 8) Then Main = 1: Exit Function
  P.A = 3
  P.B = 1
  AddTwice P
  If (P.B <> 7) Then Main = 2: Exit Function
  X = 1
  Y = 2
  Swap X, Y
  If ((X <> 2) Or (Y <> 1)) Then Main = 3: Exit Function
  Same X, X
  If (X <> 12) And (X <> 3) And (X <> 13) Then Main = 4: Exit Function
  Main = 42
End Function
