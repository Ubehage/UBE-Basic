Attribute VB_Name = "Calc"
Option Explicit

Private Const Amount As Long = 10

Public Static Function Counter() As Long
  Dim Calls As Long
  Calls = (Calls + 1)
  Counter = Calls
End Function

Public Function Tally() As Long
  Static Seen As Long
  Seen = (Seen + Helper(Amount))
  Tally = Seen
End Function

Private Function Helper(ByVal Value As Long) As Long
  Const Twice As Long = 2
  Helper = (Value * Twice)
End Function

Public Sub Unused()
  Dim Never As Long
  Never = 1
End Sub
