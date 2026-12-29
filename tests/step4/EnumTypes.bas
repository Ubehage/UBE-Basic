Attribute VB_Name = "EnumTypes"
Option Explicit
' Enum errors found when the types are resolved: an Enum is not a class.

Enum Shade
    Red
End Enum

Dim m1 As New Shade

Sub Main()
    Dim o As Long
    Set o = New Shade
    If TypeOf o Is Shade Then Exit Sub
    ReDim a(1) As New Shade
End Sub
