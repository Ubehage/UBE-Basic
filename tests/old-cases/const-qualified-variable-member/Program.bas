Attribute VB_Name = "Module1"
' A name after a module's variable (Module2.V.Y, V a Long) in a constant's value is refused, as VB6 does
' (Invalid qualifier, measured 2026-12-15); UBE read it as Module2.Y until 0.0.195.
Option Explicit
Const C As Long = Module2.V.Y
Sub Main()
End Sub
