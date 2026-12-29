Option Explicit
Dim ModuleCounter As Single

Sub CountBy(ByRef X As Double, ByRef N As Long)
  For X = 1 To 2 Step 0.5
    N = N + 1
  Next X
End Sub

Function StaticRounds() As Long
  Static S As Double
  For S = S To S + 1
    StaticRounds = StaticRounds + 1
  Next S
End Function

Function Fails(ByVal X As Double) As Double
  If (X = 2) Then Err.Raise 5
  Fails = X
End Function

Sub Main()
  Console.Show
  Dim D As Double, E As Double, F As Single, N As Long, Total As Double, Big As Double, Text As String
  CountBy D, N
  Console.WriteLine "byref " & N & " " & D
  N = 0
  For ModuleCounter = 3 To 1 Step -0.5
    N = N + 1
  Next ModuleCounter
  Console.WriteLine "module " & N & " " & ModuleCounter
  Console.WriteLine "static " & StaticRounds() & " " & StaticRounds()
  D = -2: N = 0
  GoTo Inside
  For D = 5 To 6
Inside:
    N = N + 1
  Next D
  Console.WriteLine "goto into " & N & " " & D
  On Error Resume Next
  Text = ""
  For D = 1 To 3
    Text = Text & " " & Fails(D)
  Next D
  Console.WriteLine "resume next" & Text & " " & D
  On Error GoTo 0
  Text = ""
  For D = 0.5 To 1.5
    For F = 0 To 0.5 Step 0.25
      Text = Text & " " & (D + F)
    Next F
    If (D > 1) Then Exit For
  Next D
  Console.WriteLine "nested" & Text & " " & D & " " & F
  Total = 0
  For D = 1 To 10000000
    Total = Total + D
  Next D
  Console.WriteLine "ten million " & Total & " " & D
  On Error Resume Next
  F = 7: Big = 1E+39
  For F = 0 To Big
    N = N + 1
  Next F
  Console.WriteLine "end too large " & Err.Number & " " & F
  Err.Clear
  For F = Big To 1
  Next F
  Console.WriteLine "start too large " & Err.Number & " " & F
  Err.Clear
  For F = 1 To 2 Step Big
  Next F
  Console.WriteLine "step too large " & Err.Number & " " & F
  On Error GoTo 0
  N = 0
  For E = 0 To 1 Step CSng(0.1)
    N = N + 1
  Next E
  Console.WriteLine "single step " & N & " " & E
  N = 0
  For F = 1 To 3
    N = N + 1
  Next F
  Console.WriteLine "whole bounds " & N & " " & F
End Sub
