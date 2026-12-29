' Option Explicit after the first procedure is refused, as VB6 does ("Only comments may appear after End Sub,
' End Function, or End Property", measured 2026-12-15); UBE accepted it until 0.0.195.
Function Main() As Long
  Main = 3
End Function
Option Explicit
