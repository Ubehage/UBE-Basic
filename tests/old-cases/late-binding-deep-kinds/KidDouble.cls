VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "KidDouble"
Option Explicit

Public Function Down(ByVal N As Double, ByVal Self As Object) As Long
  Down = Self.Down((N + 1), Self)
End Function
