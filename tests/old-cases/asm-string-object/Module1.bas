Attribute VB_Name = "Module1"
Option Explicit

Function Main() As Long
  Dim S As String
  Dim P As LongPtr, Q As LongPtr, O As LongPtr
  Dim H As Holder
  S = "hello"
  Asm
    mov rax, S
    mov P, rax
    movzx ecx, word ptr [rax]
    mov Q, rcx
  End Asm
  If (P <> StrPtr(S)) Then Main = 1: Exit Function
  If (Q <> 104) Then Main = 2: Exit Function
  Set H = New Holder
  H.Add 5
  H.Add 6
  If (H.Count <> 11) Then Main = 3: Exit Function
  Asm
    mov rax, H
    mov O, rax
  End Asm
  If (O = 0) Then Main = 4: Exit Function
  Main = 42
End Function
