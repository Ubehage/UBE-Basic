Option Explicit

Sub Main()
  Dim V As Variant
  Dim L() As Long
  Dim S As String
  Dim A(2) As Long

  Console.Show
  On Error Resume Next
  V = Array(1, 2)
  EraseIt V
  Console.WriteLine "1 " & Err.Number & " " & VarType(V)
  Err.Clear
  V = A
  Erase V
  L = V
  Console.WriteLine "2 " & Err.Number
  Err.Clear
  S = CStr(UBound(L))
  Console.WriteLine "3 " & Err.Number
  Err.Clear
  V = Array("a", "b")
  S = Join(V, 5)
  Console.WriteLine "5 " & Err.Number & " " & S
  Err.Clear
  V = Array()
  S = Join(V, "-")
  Console.WriteLine "6 " & Err.Number & " [" & S & "]"
  Err.Clear
  V = Array(1, 2)
  V = V
  Console.WriteLine "7 " & Err.Number & " " & UBound(V)
  Err.Clear
End Sub

Sub EraseIt(P As Variant)
  Erase P
End Sub
