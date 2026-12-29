Option Explicit
Option Base 1
Private Declare Function SafeArrayGetLBound Lib "oleaut32" (ByVal P As LongPtr, ByVal D As Long, Bound As Long) As Long
Private Declare Function SafeArrayGetUBound Lib "oleaut32" (ByVal P As LongPtr, ByVal D As Long, Bound As Long) As Long

Sub Main()
  Dim V As Variant, L As Long, U As Long
  Console.Show
  V = Array("x", "y")
  Call SafeArrayGetLBound(PeekLongPtr(VarPtr(V) + 8), 1, L)
  Call SafeArrayGetUBound(PeekLongPtr(VarPtr(V) + 8), 1, U)
  Console.WriteLine L & " " & U & " " & LBound(V) & " " & UBound(V)
End Sub
