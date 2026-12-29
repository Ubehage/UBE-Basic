Attribute VB_Name = "Module2"
Option Explicit
Public P() As Long

Public Sub Fill(A() As Long, ByVal N As Long)
  Dim I As Long
  ReDim A(1 To N)
  For I = 1 To N
    A(I) = I
  Next I
End Sub

Public Function Total(A() As Long) As Long
  Dim I As Long
  For I = LBound(A) To UBound(A)
    Total = Total + A(I)
  Next I
End Function