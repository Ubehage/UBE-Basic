Function Main() As Long
  Dim A As Long
  Asm
    mov eax, [rcx - A]
  End Asm
End Function
