VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Middle"
Option Explicit

Private Items(1 To 5) As Item

Private Sub Class_Initialize()
  Dim I As Long
  For I = 1 To 5
    Set Items(I) = New Item
  Next I
End Sub

Public Function Index(ByVal N As Long) As Item
  Set Index = Items(N)
End Function
