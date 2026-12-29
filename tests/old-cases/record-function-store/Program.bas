'A store into a member of a Function's record (MakeR.L = 5, MakeS(5).L = 6, MakeR().A(1) = 5, MakeB.Inner = Y,
'Set MakeQ.O = Nothing): VB6 calls the Function, then works out an index, then the value; the store goes nowhere
'(measured 2026-12-18). Calls shows the order: R, S<n>, B, F, Q the calls, v<n> the values and indexes, e<n> an
'error.
Option Explicit
Type TA
  B As Byte
  L As Long
  S As String
  A(2) As Long
End Type
Type TQ
  V As Variant
  O As Object
End Type
Type TB
  Inner As TA
  N As Long
End Type
Dim Calls As String
Function MakeR() As TA
  Calls = Calls & "R"
  MakeR.L = 7
End Function
Function MakeS(ByVal N As Long) As TA
  Calls = Calls & "S" & N
End Function
Function MakeB() As TB
  Calls = Calls & "B"
End Function
Function MakeQ() As TQ
  Calls = Calls & "Q"
End Function
Function MakeF() As TA
  Calls = Calls & "F"
  Err.Raise 5
End Function
Function Bump(ByVal N As Long) As Long
  Calls = Calls & "v" & N
  Bump = N
End Function
Sub TryFail()
  On Error Resume Next
  MakeF.L = Bump(9)
  Calls = Calls & "e" & Err.Number
End Sub
Sub TryIndex()
  On Error Resume Next
  MakeR.A(Bump(7)) = Bump(8)
  Calls = Calls & "e" & Err.Number
End Sub
Sub Main()
  Dim Y As TA
  Console.Show
  MakeR.L = Bump(1)
  Console.WriteLine "a " & Calls
  Calls = ""
  MakeB.Inner.L = Bump(2)
  Console.WriteLine "b " & Calls
  Calls = ""
  MakeS(Bump(3)).L = Bump(4)
  Console.WriteLine "c " & Calls
  Calls = ""
  MakeR().A(Bump(1)) = Bump(5)
  Console.WriteLine "d " & Calls
  Calls = ""
  MakeR.S = "text" & Bump(6)
  Console.WriteLine "e " & Calls
  Calls = ""
  MakeB.Inner = Y
  Console.WriteLine "f " & Calls
  Calls = ""
  MakeR().L = 8
  MakeB().N = 9
  Console.WriteLine "g " & Calls
  Calls = ""
  TryFail
  Console.WriteLine "h " & Calls
  Calls = ""
  TryIndex
  Console.WriteLine "i " & Calls
  Calls = ""
  MakeR.A(Bump(1)) = Bump(8)
  Console.WriteLine "j " & Calls
  Calls = ""
  Set MakeQ.O = Nothing
  Set MakeQ().O = Nothing
  Console.WriteLine "k " & Calls
End Sub
