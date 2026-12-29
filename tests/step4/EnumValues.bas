Attribute VB_Name = "EnumValues"
Option Explicit
' Enum values that are not constant whole numbers in the Long range: one error per Enum.

Enum TooBig
    Max = &H7FFFFFFF
    Over
End Enum

Enum TooBig2
    Big = 2147483648
End Enum

Enum TooBig3
    Big3 = 2147483647 + 1
    NotReported = "x"
End Enum

Enum TooSmall
    Low = -2147483647 - 2
End Enum

Enum NotConst
    F = Len("x")
End Enum

Enum IsString
    S = "text"
End Enum

Enum ByZero
    Z = 1 \ 0
End Enum

Enum Loops
    L1 = L2
    L2 = L1
End Enum

Enum EnumValues
    Self
End Enum

Sub Main()
End Sub
