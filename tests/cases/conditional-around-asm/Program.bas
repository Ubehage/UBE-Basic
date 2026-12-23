Function Main() As Long
  Dim N As Long
  N = 41
#If UBE Then
  Asm
    inc N
  End Asm
#Else
  Asm
    garbage that is never read
  End Asm
#End If
  Main = N
End Function
