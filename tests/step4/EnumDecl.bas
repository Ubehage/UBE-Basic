Attribute VB_Name = "EnumDecl"
Option Explicit
' Enum names declared twice, found when the declarations are collected.

Enum Twice
    A
    A
End Enum

Enum Twice
    B
End Enum

Enum Clash
    Main
End Enum

Sub Main()
End Sub

' (allowed: an Enum may have the name of a constant)
Const Twice = 1
