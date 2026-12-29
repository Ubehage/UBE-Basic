'A Function that returns a record, called as a statement: the Function runs and its record is dropped (VB6,
'measured 2026-12-18), with and without Call and parentheses, with arguments left out, and when it fails.
Option Explicit
Type TA
  B As Byte
  L As Long
End Type
Type TS
  S As String
  V As Variant
  L As Long
End Type
Dim Calls As Long
Function MakeS(ByVal N As Long) As TA
  Calls = Calls + 1
  MakeS.L = N
End Function
Function MakeR() As TA
  Calls = Calls + 10
  MakeR.L = 7
End Function
Function MakeO(Optional ByVal N As Long = 4) As TA
  Calls = Calls + N
  MakeO.L = N
End Function
Function MakeF(ByVal N As Long) As TA
  Calls = Calls + 1000
  If (N < 0) Then Err.Raise 5
  MakeF.L = N
End Function
Function MakeT(ByVal N As Long) As TS
  Calls = Calls + 100
  MakeT.S = String$(N, "s")
  MakeT.V = "v" & CStr(N)
  MakeT.L = N
End Function
Sub TryFail()
  On Error Resume Next
  MakeF -1
  Console.WriteLine "fails " & Err.Number & " " & Calls
End Sub
Sub Main()
  Console.Show
  MakeS 1000
  Console.WriteLine "a " & Calls
  Call MakeS(5)
  Console.WriteLine "b " & Calls
  MakeS (5)
  Console.WriteLine "c " & Calls
  MakeR
  Console.WriteLine "d " & Calls
  Call MakeR
  Console.WriteLine "e " & Calls
  MakeO
  MakeO 20
  Call MakeO
  Call MakeO()
  Console.WriteLine "f " & Calls
  MakeF 2
  Console.WriteLine "g " & Calls
  TryFail
  MakeT 3
  Call MakeT(4)
  Console.WriteLine "h " & Calls
End Sub
