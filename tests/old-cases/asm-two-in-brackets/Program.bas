Function Main() As Long
  Dim A As Long
  Dim B As Long
  Asm
    mov eax, [A + B]
  End Asm
End Function
