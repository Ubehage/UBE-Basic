Option Explicit
Function Mark(ByVal Text As String, ByVal Value As Long) As Long
  Console.WriteLine Text
  Mark = Value
End Function
Function MarkD(ByVal Text As String, ByVal Value As Double) As Double
  Console.WriteLine Text
  MarkD = Value
End Function
Sub Main()
  Console.Show
  Dim I As Long, D As Double
  For I = Mark("start", 1) To Mark("end", 3) Step Mark("step", 2)
    Console.WriteLine "I " & I
  Next I
  For D = MarkD("start", 0.5) To MarkD("end", 1) Step MarkD("step", 0.5)
    Console.WriteLine "D " & D
  Next D
End Sub
