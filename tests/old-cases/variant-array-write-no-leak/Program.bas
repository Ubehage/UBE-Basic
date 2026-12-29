' Stores into the elements of arrays Variants hold (0.0.176) leave nothing behind: Strings replaced in a String()
' and a Variant(), arrays stored into an element and replaced, nested stores, objects set and replaced, failed
' stores (13, 9, 94), a record's Variant and the Variant a Function gives, 200000 times within 32 MB.
Option Explicit
Private Type Holder
  V As Variant
End Type
Sub Main()
  Dim V As Variant, W As Variant, T As Variant, I As Long
  Dim A(3) As String, X(2) As Variant, O(1) As Thing, N(100) As Long
  Dim R As Holder
  On Error Resume Next
  A(1) = String$(50, "a")
  V = A: W = X: T = O
  R.V = X
  For I = 1 To 200000
    V(1) = String$(40, "b") & I
    V(2) = I
    W(0) = V(1)
    W(1) = N
    W(1)(5) = I
    W(2) = A
    W(2)(3) = "c" & I
    Set T(0) = New Thing
    Set W(0) = T(0)
    Set T(1) = T(0)
    V(9) = "x"
    W(1)(0) = "no"
    V(0) = Null
    W(2) = Empty
    W(1) = 1
    R.V(1) = String$(30, "d") & I
    R.V(2) = A
    R.V(2)(1) = "e" & I
    Gives(A)(1) = String$(30, "f")
  Next I
  On Error GoTo 0
  Err.Clear
  If (W(0).Name <> "") Then Err.Raise 5
  If (V(2) <> 200000) Then Err.Raise 5
  If (R.V(2)(1) <> "e200000") Then Err.Raise 5
  If (Left$(R.V(1), 1) <> "d") Then Err.Raise 5
End Sub

Function Gives(B() As String) As Variant
  Gives = B
End Function
