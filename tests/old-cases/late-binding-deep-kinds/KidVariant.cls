VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "KidVariant"
Option Explicit

Public Function Down(ByVal N As Long, ByVal Self As Variant) As Long
  Down = Self.Down((N + 1), Self)
End Function
