Attribute VB_Name = "Module1"
Option Explicit

Private M As Long
Public P As LongLong

Private Sub Twice(ByRef X As Long, ByVal Y As Long)
  Asm
    mov eax, Y
    add X, eax
    add Y, 100
  End Asm
  M = Y
End Sub

Private Sub Bump(X As Long)
  Asm
    add X, 1
  End Asm
End Sub

Private Function Five() As Long
  Asm
    mov Five, 5
  End Asm
End Function

Private Function Counter() As Long
  Static N As Long
  Asm
    inc N
  End Asm
  Counter = N
End Function

Function Main() As Long
  Dim A As Long
  A = 10
  Twice A, 7
  If (A <> 17) Then Main = 1: Exit Function
  If (M <> 107) Then Main = 2: Exit Function
  Bump A
  If (A <> 18) Then Main = 3: Exit Function
  If (Five() <> 5) Then Main = 4: Exit Function
  Call Counter
  If (Counter() <> 2) Then Main = 5: Exit Function
  P = 1
  Asm
    shl P, 40
    mov Module2.SharedCount, 77
  End Asm
  If (P <> 1099511627776#) Then Main = 6: Exit Function
  If (SharedCount <> 77) Then Main = 7: Exit Function
  Main = 42
End Function
