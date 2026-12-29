Attribute VB_Name = "Module2"
Option Explicit

Public Function Twice(ByVal N As Long) As Long
  Twice = N
  Asm
    mov eax, N
    shl eax, 1
    mov Twice, eax
    jmpp done
  done:
  End Asm
End Function
