Attribute VB_Name = "Module1"
Option Explicit

Private Calls As Long

Private Function Numbers(ByVal Count As Long) As Long()
  Dim T() As Long
  Dim I As Long
  Calls = Calls + 1
  If Count > 0 Then
    ReDim T(1 To Count)
    For I = 1 To Count
      T(I) = I * 10
    Next I
  End If
  Numbers = T
End Function

Private Function Words() As String()
  Dim T(0 To 2) As String
  T(0) = "zero": T(1) = "one": T(2) = "two"
  Words = T
End Function

Private Function Grid() As Long()
  ReDim Grid(1 To 2, 3 To 5)
End Function

Private Function Items() As Item()
  Dim T(1 To 2) As Item
  Set T(1) = New Item
  T(1).Name = "first"
  Set T(2) = New Item
  T(2).Name = "second"
  Items = T
End Function

Private Function Sum(A() As Long) As Long
  Dim I As Long
  For I = LBound(A) To UBound(A)
    Sum = Sum + A(I)
  Next I
End Function

Private Function Twice(A() As Long) As Long()
  Dim I As Long
  Dim T() As Long
  T = A
  For I = LBound(T) To UBound(T)
    T(I) = T(I) * 2
  Next I
  Twice = T
End Function

Private Sub Grow(A() As Long)
  ReDim Preserve A(LBound(A) To UBound(A) + 1)
  Console.WriteLine "grown " & CStr(UBound(A))
End Sub

Sub Main()
  Dim A() As Long
  Dim B() As Long
  Dim S As String
  Dim N As Long

  Console.Show
  Console.WriteLine "index " & CStr(Numbers(4)(4)) & " " & CStr(UBound(Numbers(5))) & " " & CStr(LBound(Numbers(5), 1))
  S = Words()(2)
  Console.WriteLine "string " & S & " " & Words()(0) & Words()(1)
  Console.WriteLine "grid " & CStr(UBound(Grid(), 2)) & " " & CStr(LBound(Grid, 2)) & " " & CStr(Grid()(2, 5))
  Console.WriteLine "sum " & CStr(Sum(Numbers(4)))
  ReDim B(2 To 3)
  B(2) = 5: B(3) = 6
  A = Twice(Twice(B))
  Console.WriteLine "twice twice " & CStr(LBound(A)) & " " & CStr(A(3))
  Grow Numbers(2)
  Calls = 0
  N = Numbers(3)(1) + Numbers(3)(2) + Sum(Numbers(3))
  Console.WriteLine "calls " & CStr(N) & " " & CStr(Calls)
  Console.WriteLine "item " & Items()(2).Name
  Console.WriteLine "after items"
  On Error Resume Next
  N = 1
  N = Numbers(2)(7)
  Console.WriteLine "out of range " & CStr(Err.Number) & " " & CStr(N)
  Err.Clear
  N = UBound(Numbers(0))
  Console.WriteLine "none " & CStr(Err.Number)
  Err.Clear
  N = Numbers(2)(1, 1)
  Console.WriteLine "dimensions " & CStr(Err.Number)
  Err.Clear
  N = UBound(Numbers(2), 2)
  Console.WriteLine "bound dimension " & CStr(Err.Number)
  Err.Clear
  Console.WriteLine "done"
End Sub
