Private Type Pair
  A As Long
  B As Long
  C As LongLong
End Type

Function Main() As Long
  Dim R As Pair
  Dim T As LongLong
  R.A = 3
  R.B = 4
  Asm
    mov eax, [R]
    add eax, dword ptr [R + 4]
    lea rcx, [R]
    mov qword ptr [rcx + 8], rax
    mov rdx, 1
    mov eax, [R + rdx*4]
    mov T, rax
    add R.B, 10
  End Asm
  If (R.C <> 7) Then Main = 1: Exit Function
  If (T <> 4) Then Main = 2: Exit Function
  If (R.B <> 14) Then Main = 3: Exit Function
  If (R.A <> 3) Then Main = 4: Exit Function
  Main = 42
End Function
