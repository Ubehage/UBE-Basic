Attribute VB_Name = "EnumParse"
Option Explicit
' Enum errors the parser finds; each block gives one error and the rest of it is skipped.

Enum Bad%
    A
End Enum

Enum NoMembers
End Enum

Enum Suffixed
    A&
End Enum

Enum TwoOnALine
    A B
End Enum

Sub Main()
End Sub

Enum WrongEnd
    A
End Type
