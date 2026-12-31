' Compile errors found while declarations are collected: build it and compare with UdtDupErrors.txt.
Option Explicit

Private Type Twice
    A As Long
    a As String
End Type

Private Type Clash
    A As Long
End Type

' (allowed: a Type may have the name of a variable)
Private Clash As Long

Private Type Twice
    B As Long
End Type

Sub Main()
End Sub
