' Step is a name as in VB6 (0.0.177; owner, 2026-12-14): a local variable, also as the start, end and
' step of a For and as its counter, an array, a parameter, a record's member (also in With) and a class's field.
Option Explicit

Private Type Holder
  Step As Long
End Type

Sub Main()
  Dim Step As Long
  Dim I As Long
  Dim R As Holder
  Dim O As New Thing
  Dim A(2) As Long

  Console.Show
  Step = 3
  For I = 1 To 7 Step Step
    Console.WriteLine "1 " & I
  Next I
  For Step = 1 To 9 Step 4
  Next Step
  Console.WriteLine "2 " & Step & " " & (Step + 1) * Step
  Step = 2
  For I = Step To Step * 3 Step Step
    Console.WriteLine "3 " & I
  Next
  R.Step = 7
  Console.WriteLine "4 " & R.Step
  With R
    .Step = 8
    Console.WriteLine "5 " & .Step
  End With
  Show 9
  O.Step = 14
  Console.WriteLine "7 " & O.Step
  Arrays
End Sub

Sub Show(ByVal Step As Long)
  Console.WriteLine "6 " & Step
End Sub

Sub Arrays()
  Dim Step(2) As Long
  Step(1) = 13
  Console.WriteLine "8 " & Step(1) & " " & UBound(Step)
End Sub
