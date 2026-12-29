VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "KidByRef"
Option Explicit

Public Function Down(N As Long, ByVal Self As Object) As Long
  Down = Self.Down(N, Self)
End Function
