' Compile errors found while type names are resolved: build it and compare with UdtUnknown.txt.
Option Explicit

Private Type P2
    X As Long
End Type

Private Type Unknown1
    A As NoSuchType
End Type

Sub Main()
    Dim x As Long
    x = New P2
End Sub

Sub NotDeclared(q As NoSuchType)
End Sub
