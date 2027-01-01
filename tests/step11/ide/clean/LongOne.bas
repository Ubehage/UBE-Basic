Attribute VB_Name = "LongOne"
Option Explicit

Public Sub Main()
    Dim k As Long, total As Long
    For k = 1 To 30
        total = total + Part1(k)
    Next
    Debug.Print total
End Sub

' The part number 1 of the sum.
Public Function Part1(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 1
    If other > 100 Then
        other = 100
    End If
    Part1 = other + Part2(Value)
End Function

' The part number 2 of the sum.
Public Function Part2(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 2
    If other > 100 Then
        other = 100
    End If
    Part2 = other + Part3(Value)
End Function

' The part number 3 of the sum.
Public Function Part3(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 3
    If other > 100 Then
        other = 100
    End If
    Part3 = other + Part4(Value)
End Function

' The part number 4 of the sum.
Public Function Part4(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 4
    If other > 100 Then
        other = 100
    End If
    Part4 = other + Part5(Value)
End Function

' The part number 5 of the sum.
Public Function Part5(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 5
    If other > 100 Then
        other = 100
    End If
    Part5 = other + Part6(Value)
End Function

' The part number 6 of the sum.
Public Function Part6(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 6
    If other > 100 Then
        other = 100
    End If
    Part6 = other + Part7(Value)
End Function

' The part number 7 of the sum.
Public Function Part7(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 7
    If other > 100 Then
        other = 100
    End If
    Part7 = other + Part8(Value)
End Function

' The part number 8 of the sum.
Public Function Part8(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 8
    If other > 100 Then
        other = 100
    End If
    Part8 = other + Part9(Value)
End Function

' The part number 9 of the sum.
Public Function Part9(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 9
    If other > 100 Then
        other = 100
    End If
    Part9 = other + Part10(Value)
End Function

' The part number 10 of the sum.
Public Function Part10(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 10
    If other > 100 Then
        other = 100
    End If
    Part10 = other + Part11(Value)
End Function

' The part number 11 of the sum.
Public Function Part11(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 11
    If other > 100 Then
        other = 100
    End If
    Part11 = other + Part12(Value)
End Function

' The part number 12 of the sum.
Public Function Part12(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 12
    If other > 100 Then
        other = 100
    End If
    Part12 = other + Part13(Value)
End Function

' The part number 13 of the sum.
Public Function Part13(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 13
    If other > 100 Then
        other = 100
    End If
    Part13 = other + Part14(Value)
End Function

' The part number 14 of the sum.
Public Function Part14(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 14
    If other > 100 Then
        other = 100
    End If
    Part14 = other + Part15(Value)
End Function

' The part number 15 of the sum.
Public Function Part15(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 15
    If other > 100 Then
        other = 100
    End If
    Part15 = other + Part16(Value)
End Function

' The part number 16 of the sum.
Public Function Part16(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 16
    If other > 100 Then
        other = 100
    End If
    Part16 = other + Part17(Value)
End Function

' The part number 17 of the sum.
Public Function Part17(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 17
    If other > 100 Then
        other = 100
    End If
    Part17 = other + Part18(Value)
End Function

' The part number 18 of the sum.
Public Function Part18(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 18
    If other > 100 Then
        other = 100
    End If
    Part18 = other + Part19(Value)
End Function

' The part number 19 of the sum.
Public Function Part19(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 19
    If other > 100 Then
        other = 100
    End If
    Part19 = other + Part20(Value)
End Function

' The part number 20 of the sum.
Public Function Part20(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 20
    If other > 100 Then
        other = 100
    End If
    Part20 = other + Part21(Value)
End Function

' The part number 21 of the sum.
Public Function Part21(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 21
    If other > 100 Then
        other = 100
    End If
    Part21 = other + Part22(Value)
End Function

' The part number 22 of the sum.
Public Function Part22(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 22
    If other > 100 Then
        other = 100
    End If
    Part22 = other + Part23(Value)
End Function

' The part number 23 of the sum.
Public Function Part23(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 23
    If other > 100 Then
        other = 100
    End If
    Part23 = other + Part24(Value)
End Function

' The part number 24 of the sum.
Public Function Part24(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 24
    If other > 100 Then
        other = 100
    End If
    Part24 = other + Part25(Value)
End Function

' The part number 25 of the sum.
Public Function Part25(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 25
    If other > 100 Then
        other = 100
    End If
    Part25 = other + Part26(Value)
End Function

' The part number 26 of the sum.
Public Function Part26(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 26
    If other > 100 Then
        other = 100
    End If
    Part26 = other + Part27(Value)
End Function

' The part number 27 of the sum.
Public Function Part27(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 27
    If other > 100 Then
        other = 100
    End If
    Part27 = other + Part28(Value)
End Function

' The part number 28 of the sum.
Public Function Part28(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 28
    If other > 100 Then
        other = 100
    End If
    Part28 = other + Part29(Value)
End Function

' The part number 29 of the sum.
Public Function Part29(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 29
    If other > 100 Then
        other = 100
    End If
    Part29 = other + Part30(Value)
End Function

' The part number 30 of the sum.
Public Function Part30(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 30
    If other > 100 Then
        other = 100
    End If
    Part30 = other + Part31(Value)
End Function

' The part number 31 of the sum.
Public Function Part31(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 31
    If other > 100 Then
        other = 100
    End If
    Part31 = other + Part32(Value)
End Function

' The part number 32 of the sum.
Public Function Part32(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 32
    If other > 100 Then
        other = 100
    End If
    Part32 = other + Part33(Value)
End Function

' The part number 33 of the sum.
Public Function Part33(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 33
    If other > 100 Then
        other = 100
    End If
    Part33 = other + Part34(Value)
End Function

' The part number 34 of the sum.
Public Function Part34(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 34
    If other > 100 Then
        other = 100
    End If
    Part34 = other + Part35(Value)
End Function

' The part number 35 of the sum.
Public Function Part35(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 35
    If other > 100 Then
        other = 100
    End If
    Part35 = other + Part36(Value)
End Function

' The part number 36 of the sum.
Public Function Part36(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 36
    If other > 100 Then
        other = 100
    End If
    Part36 = other + Part37(Value)
End Function

' The part number 37 of the sum.
Public Function Part37(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 37
    If other > 100 Then
        other = 100
    End If
    Part37 = other + Part38(Value)
End Function

' The part number 38 of the sum.
Public Function Part38(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 38
    If other > 100 Then
        other = 100
    End If
    Part38 = other + Part39(Value)
End Function

' The part number 39 of the sum.
Public Function Part39(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 39
    If other > 100 Then
        other = 100
    End If
    Part39 = other + Part40(Value)
End Function

' The part number 40 of the sum.
Public Function Part40(ByVal Value As Long) As Long
    Dim other As Long
    other = Value * 40
    If other > 100 Then
        other = 100
    End If
    Part40 = other + 1
End Function
