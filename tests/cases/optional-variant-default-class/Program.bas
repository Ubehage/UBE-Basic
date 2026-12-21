Attribute VB_Name = "Program"
' Optional Variant parameters of a class's methods get their defaults when left out, called through a
' variable of the class, through Object (late) and inside the class. UBE 0.0.288 stopped at a clang internal
' error on this case's Date default; without it, it gave VarType 10 (Error) outside the class.
Option Explicit

Sub Main()
  Dim C As Class1
  Dim O As Object
  Console.Show
  Set C = New Class1
  Console.WriteLine C.Show
  Console.WriteLine C.Show()
  Console.WriteLine C.Show(, 1)
  Console.WriteLine C.Show(W:="w")
  Console.WriteLine C.Show("x", "y")
  C.Run
  C.Run , 5
  C.Run K:="k"
  Console.WriteLine C.Item
  Console.WriteLine C.Item(2)
  Console.WriteLine C.Inside
  Set O = C
  Console.WriteLine O.Show
  O.Run
  Console.WriteLine O.Item
End Sub
