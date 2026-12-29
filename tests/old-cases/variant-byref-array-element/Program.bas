' An element of a Variant's array passed ByRef to a Variant parameter (0.0.181): stored through as the
' element's type (13 when it does not convert), an object set, an element holding an array grown, passed on
' twice, a two-dimensional element and one out of bounds (9), a Variant that holds no array (13), ReDim,
' Preserve and Erase of the array meanwhile (10, nothing changes), and an element of a typed array passed
' itself. VB6's output, measured 2026-12-15.
Option Explicit
Dim V As Variant
Sub Main()
  Dim W As Variant
  Dim A(1 To 3) As Long
  Dim T(2) As String
  Console.Show
  On Error Resume Next
  ReDim V(2) As String
  V(1) = "x"
  SetText V(1)
  Console.WriteLine "1 " & Err.Number & " [" & V(1) & "] " & VarType(V(1))
  Err.Clear
  ReDim V(2) As Long
  SetText V(1)
  Console.WriteLine "2 " & Err.Number & " " & V(1)
  Err.Clear
  ReDim V(2) As Object
  SetObject V(2)
  Console.WriteLine "3 " & Err.Number & " " & TypeName(V(2))
  Err.Clear
  ReDim V(2)
  V(0) = A
  Grow V(0)
  Console.WriteLine "4 " & Err.Number & " " & UBound(V(0)) & " " & V(0)(5)
  Err.Clear
  ReDim V(2) As Long
  Pass V(2)
  Console.WriteLine "5 " & Err.Number & " " & V(2)
  Err.Clear
  ReDim V(1 To 2, 1 To 2) As Double
  Pass V(2, 1)
  Console.WriteLine "6 " & Err.Number & " " & V(2, 1)
  Err.Clear
  Pass V(3, 1)
  Console.WriteLine "7 " & Err.Number
  Err.Clear
  W = 5
  Pass W(1)
  Console.WriteLine "8 " & Err.Number & " " & W
  Err.Clear
  ReDim V(2) As Long
  Touch V(1), 1
  Console.WriteLine "9 " & Err.Number & " " & UBound(V) & " " & V(1)
  Err.Clear
  ReDim V(2) As Long
  Touch V(1), 2
  Console.WriteLine "10 " & Err.Number & " " & UBound(V) & " " & V(1)
  Err.Clear
  ReDim V(2) As Long
  Touch V(1), 3
  Console.WriteLine "11 " & Err.Number & " " & UBound(V) & " " & V(1)
  Err.Clear
  T(1) = "t"
  Typed T
  Console.WriteLine "12 " & Err.Number & " " & T(1)
  Err.Clear
End Sub
Sub SetText(P As Variant)
  P = "new"
End Sub
Sub SetObject(P As Variant)
  Set P = New Thing
End Sub
Sub Grow(P As Variant)
  ReDim Preserve P(1 To 5)
  P(5) = 55
End Sub
Sub Pass(P As Variant)
  Bump P
End Sub
Sub Bump(Q As Variant)
  Q = Q + 1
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
  Console.WriteLine "t " & Err.Number
  P = 7
End Sub
Sub Typed(P As Variant)
  Bump2 P(1)
End Sub
Sub Bump2(Q As Variant)
  Q = Q & "u"
End Sub
