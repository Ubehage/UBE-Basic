Private Const Rounds As Long = 10

Private Sub AddTwo(ByRef N As Long)
  ASM
    mov ecx, 2
  again:
    inc N
    dec ecx
    jnz again
  end asm
End Sub

Function Main() As Long
  Dim N As Long
  Dim I As Long
  Asm  ' the first block
    xor eax, eax
    mov ecx, Rounds
  again:
    add eax, 3 ; three each round
    dec ecx
    jnz again
    mov N, eax
  End Asm
  Asm
  again:   ' the same label again
    add N, 1
    cmp N, 35
    jb again
  End Asm
  For I = 1 To 3
    AddTwo N
  Next I
  If (N <> 41) Then Main = 1: Exit Function
  Asm
  End Asm
  Main = (N + 1)
End Function
