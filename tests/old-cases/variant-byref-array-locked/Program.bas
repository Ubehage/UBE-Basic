' A Variant's array is locked while one of its elements is passed ByRef (0.0.181): ReDim, ReDim Preserve and
' Erase of it in the called procedure are error 10 and change nothing, and the element is still written
' through afterwards; a typed array passed itself may be erased or dimensioned again meanwhile. VB6's output,
' measured 2026-12-15.
Option Explicit
Dim V As Variant
Dim L() As Long
Sub Main()
  Console.Show
  ReDim V(3) As Long
  V(2) = 7
  Touch V(2), 1
  Console.WriteLine "1 " & VarType(V) & " " & UBound(V) & " " & V(2)
  ReDim V(3) As Variant
  V(2) = "s"
  Touch V(2), 2
  Console.WriteLine "2 " & VarType(V) & " " & UBound(V) & " " & V(2)
  ReDim V(3) As String
  V(2) = "t"
  Touch V(2), 3
  Console.WriteLine "3 " & VarType(V) & " " & UBound(V) & " " & V(2)
  ReDim V(3) As Variant
  Touch V(1), 2
  Touch V(1), 1
  Console.WriteLine "4 " & VarType(V) & " " & UBound(V) & " " & V(1)
  ReDim V(1 To 2, 1 To 2) As Double
  Touch V(2, 1), 3
  Console.WriteLine "5 " & VarType(V) & " " & UBound(V, 2) & " " & V(2, 1)
  ReDim L(3)
  TouchL L, 7
  ReDim L(3)
  TouchL L, 8
  Console.WriteLine "8 " & UBound(L) & " " & L(1)
End Sub
Sub Touch(P As Variant, ByVal How As Long)
  On Error Resume Next
  Select Case How
    Case 1
      ReDim V(9)
    Case 2
      ReDim Preserve V(9)
    Case 3
      Erase V
  End Select
  Console.WriteLine "t" & How & " " & Err.Number & " " & P
  Err.Clear
  P = 99
End Sub
Sub TouchL(P As Variant, ByVal How As Long)
  On Error Resume Next
  If How = 7 Then
    Erase L
    Console.WriteLine "g " & Err.Number
    P(1) = 4
    Console.WriteLine "h " & Err.Number
  Else
    L(1) = 3
    ReDim L(9)
    Console.WriteLine "i " & Err.Number
    P(1) = 4
    Console.WriteLine "j " & Err.Number
  End If
End Sub
