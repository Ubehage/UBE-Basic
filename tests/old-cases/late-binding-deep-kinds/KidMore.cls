VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "KidMore"
Option Explicit

Public Function Down(ByVal N As Long, ByVal Self As Object, ByVal A As String, ByVal B As Variant) As Long
  Down = Self.Down((N + 1), Self, A, B)
End Function
