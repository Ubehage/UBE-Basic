Attribute VB_Name = "Module1"
Option Explicit

Private Function Bits(ByVal R As Single) As String
  Bits = CStr(CLng(R * 16777216))
End Function

Private Sub Row(ByVal Title As String, ByVal Count As Long)
  Dim T As String
  Dim I As Long
  T = Title
  For I = 1 To Count
    T = T & " " & Bits(Rnd)
  Next I
  Console.WriteLine T
End Sub

Sub Main()
  Dim R As Single
  Dim V As Variant
  Console.Show
  Row "start", 6
  Console.WriteLine "zero " & Bits(Rnd(0)) & " " & Bits(Rnd(0)) & " " & Bits(Rnd(5)) & " " & Bits(Rnd(0))
  Console.WriteLine "minus1 " & Bits(Rnd(-1)) & " " & Bits(Rnd(-1)) & " " & Bits(Rnd)
  Console.WriteLine "minus2 " & Bits(Rnd(-2)) & " " & Bits(Rnd(-0.5)) & " " & Bits(Rnd(-123456.789)) & " " & Bits(Rnd(-1E+30)) & " " & Bits(Rnd)
  R = Rnd(-1)
  Randomize 1
  Row "rand1", 3
  R = Rnd(-1)
  Randomize 2.5
  Row "rand2.5", 3
  R = Rnd(-1)
  Randomize -7
  Row "rand-7", 3
  R = Rnd(-1)
  Randomize 1E+100
  Row "rand1e100", 3
  R = Rnd(-1)
  Randomize 65536
  Row "rand65536", 3
  R = Rnd(-1)
  Randomize 0
  Row "rand0", 3
  Randomize 0
  Row "rand0again", 3
  R = Rnd
  Console.WriteLine "types " & CStr(VarType(Rnd)) & " " & CStr(VarType(Rnd(1)))
  On Error Resume Next
  V = Null
  R = Rnd(V)
  Console.WriteLine "null " & CStr(Err.Number)
  Err.Clear
  R = Rnd("abc")
  Console.WriteLine "text " & CStr(Err.Number)
  Err.Clear
  R = Rnd(-1)
  R = Rnd("0.5")
  Console.WriteLine "textnum " & CStr(Err.Number) & " " & Bits(R)
  Err.Clear
  Randomize "abc"
  Console.WriteLine "randtext " & CStr(Err.Number)
  Err.Clear
  Randomize V
  Console.WriteLine "randnull " & CStr(Err.Number)
End Sub
