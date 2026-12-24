Attribute VB_Name = "Calc"
'A test library: routines whose first statement, after Const or Static lines, is On Error Resume Next.
Option Explicit

'Returns V times 2; a Const comes before its On Error Resume Next.
Public Function TwiceConst(ByVal V As Long) As Long
  Const Factor As Long = 2
  On Error Resume Next
  TwiceConst = (V * Factor)
End Function

'Returns V plus how often it was called; a Static comes before its On Error Resume Next.
Public Function PlusCalls(ByVal V As Long) As Long
  Static Calls As Long
  On Error Resume Next
  Calls = (Calls + 1)
  PlusCalls = (V + Calls)
End Function
