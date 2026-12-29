Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  Name As String
  Value As Long
End Type

Private Calls As Long

'Builds its value in a local array and returns a copy of it.
Private Function Numbers(ByVal Count As Long) As Long()
  Dim T() As Long
  Dim I As Long
  If Count > 0 Then
    ReDim T(1 To Count)
    For I = 1 To Count
      T(I) = I * 10
    Next I
  End If
  Numbers = T
End Function

'Gives its own value elements with ReDim.
Private Function Direct(ByVal Count As Long) As String()
  ReDim Direct(0 To Count - 1)
End Function

'Never sets its value.
Private Function Never() As Long()
End Function

Private Function Pairs() As Pair()
  Dim P(1 To 2) As Pair
  P(1).Name = "one": P(1).Value = 1
  P(2).Name = "two": P(2).Value = 2
  Pairs = P
End Function

'Sets its value, then leaves by Err.Raise.
Private Function Fails() As Long()
  Dim T(1 To 2) As Long
  T(1) = 5
  Fails = T
  Err.Raise 11
End Function

'ReDim, UBound and ReDim Preserve on its own value.
Private Function Grow() As Long()
  Dim N As Long
  ReDim Grow(1 To 2)
  N = UBound(Grow)
  ReDim Preserve Grow(1 To 3)
  Console.WriteLine "inside " & CStr(N) & " " & CStr(UBound(Grow)) & " " & CStr(LBound(Grow))
End Function

Private Function Cleared() As Long()
  ReDim Cleared(1 To 2)
  Erase Cleared
End Function

Private Function Counted() As Long()
  Calls = Calls + 1
  ReDim Counted(0 To Calls)
End Function

'Calls itself.
Private Function Down(ByVal N As Long) As String()
  Dim T() As String
  If N = 0 Then
    ReDim T(0 To 0)
    T(0) = "end"
  Else
    T = Down(N - 1)
    ReDim Preserve T(0 To N)
    T(N) = CStr(N)
  End If
  Down = T
End Function

Private Function ExitEarly(ByVal Stop1 As Boolean) As Long()
  ReDim ExitEarly(1 To 4)
  If Stop1 Then Exit Function
  ReDim ExitEarly(1 To 8)
End Function

Private Function Mixed() As Variant()
  Dim T(0 To 2) As Variant
  T(0) = 1.5
  T(1) = "two"
  T(2) = Null
  Mixed = T
End Function

Private Function Items(ByVal Count As Long) As Item()
  Dim T() As Item
  Dim I As Long
  ReDim T(1 To Count)
  For I = 1 To Count
    Set T(I) = New Item
    T(I).Name = "item" & CStr(I)
  Next I
  Items = T
End Function

Sub Main()
  Dim A() As Long
  Dim S() As String
  Dim P() As Pair
  Dim V() As Variant
  Dim O() As Item
  Dim I As Long
  Dim N As Long
  Dim X As String

  Console.Show
  A = Numbers(3)
  Console.WriteLine "assign " & CStr(LBound(A)) & " " & CStr(UBound(A)) & " " & CStr(A(2))
  S = Direct(3)
  Console.WriteLine "direct " & CStr(UBound(S)) & "[" & S(0) & "]"
  P = Pairs()
  Console.WriteLine "records " & P(2).Name & " " & CStr(P(1).Value)
  V = Mixed()
  Console.WriteLine "variants " & CStr(V(0)) & " " & V(1) & " " & CStr(VarType(V(2)))
  O = Items(2)
  Console.WriteLine "objects " & O(1).Name & " " & O(2).Name
  O = Items(1)
  Console.WriteLine "objects again " & CStr(UBound(O))
  Erase O
  Console.WriteLine "objects erased"
  On Error Resume Next
  A = Never()
  Console.WriteLine "never assign " & CStr(Err.Number)
  N = UBound(A)
  Console.WriteLine "never ubound " & CStr(Err.Number)
  Err.Clear
  A = Numbers(2)
  A = Fails()
  Console.WriteLine "fails " & CStr(Err.Number) & " " & CStr(UBound(A)) & " " & CStr(A(1))
  Err.Clear
  A = Numbers(0)
  Console.WriteLine "zero " & CStr(Err.Number)
  N = UBound(A)
  Console.WriteLine "zero ubound " & CStr(Err.Number)
  Err.Clear
  A = Grow()
  Console.WriteLine "grow " & CStr(UBound(A)) & " " & CStr(A(1))
  A = Cleared()
  Console.WriteLine "cleared " & CStr(Err.Number)
  N = UBound(A)
  Console.WriteLine "cleared ubound " & CStr(Err.Number)
  Err.Clear
  A = Counted
  Console.WriteLine "no parentheses " & CStr(UBound(A)) & " " & CStr(Calls)
  Counted
  Call Counted
  Console.WriteLine "statement " & CStr(Calls)
  S = Down(4)
  For I = 0 To UBound(S)
    X = X & S(I) & ","
  Next I
  Console.WriteLine "down " & X
  A = ExitEarly(True)
  Console.WriteLine "exit " & CStr(UBound(A))
  A = ExitEarly(False)
  Console.WriteLine "no exit " & CStr(UBound(A))
  Console.WriteLine "done " & CStr(Err.Number)
End Sub
