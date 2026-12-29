'How much of the stack a procedure with a block takes below its caller: its return address, the registers it saves,
'its frame. Main reads rsp before each call, the procedure's block reads it inside (Inner).
Private Inner As LongLong

Function Main() As Long
  Dim Outer As LongLong
  Dim P As LongLong, U As LongLong, S As LongLong
  Asm
    mov Outer, rsp
  End Asm
  Plain
  P = (Outer - Inner)
  UsesTwo
  U = (Outer - Inner)
  SaveAllRegisters
  S = (Outer - Inner)
  If (P > 32) Then Main = 1: Exit Function
  If (U < (P + 16)) Then Main = 2: Exit Function
  If (S < (P + 40)) Then Main = 3: Exit Function
  Main = 42
End Function

'Saves nothing for its block.
Private Sub Plain()
  Asm
    mov Inner, rsp
  End Asm
End Sub

'Saves rbx and r12.
Private Sub UsesTwo()
  Asm Uses rbx, r12
    mov Inner, rsp
  End Asm
End Sub

'Saves every register the system keeps.
Private Sub SaveAllRegisters()
  Asm SaveAll
    mov Inner, rsp
  End Asm
End Sub
