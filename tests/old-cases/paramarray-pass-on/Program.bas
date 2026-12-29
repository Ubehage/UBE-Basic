' ParamArray (0.0.105): elements passed on to another ParamArray, to VarPtr, a Variant Function's value and a
' Variant array's element as arguments, Call, 40 arguments, and B = A as a copy of its own.
Option Explicit
Private Type R
  L As Long
End Type
Private Function Mk(ByVal N As Long) As Variant
  Mk = "m" & N
End Function
Private Sub Inner(ParamArray B())
  Console.WriteLine "Inner " & UBound(B) & " " & B(0) & " " & TypeName(B(0))
End Sub
Private Sub Outer(ParamArray A())
  Dim I As Long
  Inner A(0), A(1)
  For I = 0 To UBound(A)
    Inner A(I)
  Next I
  Console.WriteLine "ptr " & (VarPtr(A(0)) <> 0)
End Sub
Private Function Many(ParamArray A()) As Long
  Many = UBound(A) + 1
End Function
Private Sub Copies(ParamArray A())
  Dim B() As Variant
  B = A
  B(0) = 5
  Console.WriteLine B(0) & " " & A(0)
End Sub
Sub Main()
  Console.Show
  Dim V(2) As Variant
  V(1) = 2.5
  Outer Mk(1), V(1), "s"
  Call Outer(7, 8)
  Copies 1
  Console.WriteLine Many(1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,36,37,38,39,40)
End Sub
