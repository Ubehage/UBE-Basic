' Compile errors in declarations of user-defined types: build it and compare with UdtDeclErrors.txt.
Option Explicit

Private Type P2
    X As Long
    Y As Long
End Type

Private Type Loop1
    A As Long
    B As Loop2
End Type

Private Type Loop2
    C As Loop1
End Type

Sub Main()
End Sub

Sub TakesByVal(ByVal p As P2)
End Sub

Sub TakesOptional(Optional p As P2)
End Sub
