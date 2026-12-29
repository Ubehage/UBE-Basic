Private Function Five() As Long
  Five = 5
End Function

Function Main() As Long
  Asm
    mov eax, Five
  End Asm
End Function
