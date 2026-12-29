Attribute VB_Name = "Module2"
Option Explicit

Public Function Squares(ByVal Count As Long) As Long()
  Dim T() As Long
  Dim I As Long
  ReDim T(1 To Count)
  For I = 1 To Count
    T(I) = I * I
  Next I
  Squares = T
End Function
