Attribute VB_Name = "Module1"
Option Explicit

Function Main() As Long
  Dim H As Holder
  Set H = New Holder
  H.Count = 4
  Asm
    mov eax, H.Count
    add eax, 5
    mov H.Count, eax
  End Asm
  If (H.Count <> 9) Then Main = 1: Exit Function
  H.Add 1
  If (H.Count <> 10) Then Main = 2: Exit Function
  Main = 42
End Function
