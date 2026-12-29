'A member of a Function's record without parentheses (MakeR.L): the Function is called, as with MakeR().L
'(VB6, measured 2026-12-18), also members of members, an Optional left out, a String member, and in With.
Option Explicit
Type TA
  B As Byte
  L As Long
End Type
Type TB
  Inner As TA
  N As Long
  S As String
  A(2) As Long
End Type
Dim Calls As Long
Function MakeR() As TA
  Calls = Calls + 10
  MakeR.L = 7
End Function
Function MakeB() As TB
  Calls = Calls + 100
  MakeB.Inner.L = 9
  MakeB.N = 3
  MakeB.S = "text"
  MakeB.A(2) = 22
End Function
Function MakeO(Optional ByVal N As Long = 4) As TA
  Calls = Calls + 1000
  MakeO.L = N
End Function
Function MakeF() As TA
  Err.Raise 5
End Function
Sub TryFail()
  Dim X As Long
  On Error Resume Next
  X = 1
  X = MakeF.L
  Console.WriteLine "fails " & Err.Number & " " & X
End Sub
Sub Take(ByVal N As Long)
  Console.WriteLine "take " & N
End Sub
Sub Main()
  Dim X As Long
  Dim S As String
  Console.Show
  X = MakeR.L
  Console.WriteLine "a " & X & " " & Calls
  Console.WriteLine "b " & (MakeR.L + MakeR.B) & " " & Calls
  Console.WriteLine "c " & MakeB.Inner.L & " " & MakeB.N & " " & Calls
  S = MakeB.S & "!"
  Console.WriteLine "d " & S & " " & Len(MakeB.S) & " " & MakeB.A(2) & " " & UBound(MakeB.A)
  Console.WriteLine "e " & MakeO.L & " " & Calls
  Take MakeR.L
  If (MakeR.L = 7) Then Console.WriteLine "f " & Calls
  Select Case MakeB.N
    Case 3
      Console.WriteLine "g " & Calls
  End Select
  For X = MakeR.B To MakeR.L Step 3
    Console.WriteLine "h " & X
  Next X
  With MakeB
    Console.WriteLine "i " & .N & " " & .S
  End With
  TryFail
  MakeB.A(1) = 5
  Console.WriteLine "j " & Calls
End Sub
