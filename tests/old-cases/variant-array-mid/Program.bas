' The Mid statement on an element of the array a Variant holds (0.0.187; VB6 measured 2026-12-15, the output is
' VB6's but for line 13, X.V(0), whose change VB6 loses and UBE keeps (the owner's "Store it"), and 18, where UBE
' writes 92.5 on every PC): a String element changes, a Variant one becomes its text first (5 "7", Null 94, Empty
' "" then 5), a Long() element 13, outside 9, no array 13; nested, an object's field, a record element; the
' element is found after the value (15: Swap gives W a new array, which changes).
Option Explicit
Private Type R
  V As Variant
End Type
Dim W As Variant
Function Swap() As String
  W = Array("12345")
  Swap = "Q"
End Function
Sub Main()
  Dim L(1) As Long, X As New Holder, H(2) As R, Z As Variant
  Console.Show
  On Error Resume Next
  W = Array("abc", 5, Null, Empty, True, 2.5)
  Mid(W(0), 2, 1) = "Z"
  Console.WriteLine "1 " & W(0) & " " & Err.Number: Err.Clear
  Mid(W(1), 1, 1) = "7"
  Console.WriteLine "2 " & W(1) & " " & VarType(W(1)) & " " & Err.Number: Err.Clear
  Mid(W(2), 1, 1) = "x"
  Console.WriteLine "3 " & VarType(W(2)) & " " & Err.Number: Err.Clear
  Mid(W(3), 1, 1) = "x"
  Console.WriteLine "4 [" & W(3) & "] " & VarType(W(3)) & " " & Err.Number: Err.Clear
  Mid(W(4), 1) = "F"
  Console.WriteLine "5 " & W(4) & " " & VarType(W(4)) & " " & Err.Number: Err.Clear
  Mid$(W(5), 2, 1) = "x"
  Console.WriteLine "6 " & W(5) & " " & VarType(W(5)) & " " & Err.Number: Err.Clear
  Mid(W(9), 1, 1) = "x"
  Console.WriteLine "7 " & Err.Number: Err.Clear
  Mid(W(0), 0, 1) = "x"
  Console.WriteLine "8 " & W(0) & " " & Err.Number: Err.Clear
  W = L
  Mid(W(0), 1, 1) = "7"
  Console.WriteLine "9 " & W(0) & " " & Err.Number: Err.Clear
  W = Split("hello world")
  Mid(W(1), 1, 2) = "WO"
  Console.WriteLine "10 " & W(1) & " " & VarType(W) & " " & Err.Number: Err.Clear
  W = 5
  Mid(W(0), 1, 1) = "x"
  Console.WriteLine "11 " & W & " " & Err.Number: Err.Clear
  W = Array(Array("abc", 1), 2)
  Mid(W(0)(0), 3) = "Z"
  Console.WriteLine "12 " & W(0)(0) & " " & Err.Number: Err.Clear
  X.V = Array("abc")
  Mid(X.V(0), 2, 1) = "Z"
  Console.WriteLine "13 " & X.V(0) & " " & Err.Number: Err.Clear
  H(1).V = Array("abc")
  Mid(H(1).V(0), 1, 1) = "Z"
  Console.WriteLine "14 " & H(1).V(0) & " " & Err.Number: Err.Clear
  W = Array("abc")
  Mid(W(0), 1, 1) = Swap()
  Console.WriteLine "15 " & W(0) & " " & Err.Number: Err.Clear
  Z = Array("abcdef")
  Mid(Z(0), 2) = "XYZ"
  Console.WriteLine "16 " & Z(0) & " " & Err.Number: Err.Clear
  Mid(Z(0), 5, 9) = "123456"
  Console.WriteLine "17 " & Z(0) & " " & Err.Number: Err.Clear
  Z = Array(12.5)
  Mid(Z(0), 1, 1) = "9"
  Console.WriteLine "18 " & Z(0) & " " & VarType(Z(0)) & " " & Err.Number: Err.Clear
End Sub
