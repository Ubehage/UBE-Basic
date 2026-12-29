' Compile errors in the use of user-defined types: build it and compare with UdtErrors.txt.
Option Explicit

Private Type P2
    X As Long
    Y As Long
End Type

Private Type Q2
    X As Long
End Type

Private Type HoldsText
    S As String
    Fix(2) As Long
End Type

Sub Main(): Console.Show
End Sub

Function MakeP() As P2
End Function

Sub Takes(p As P2)
End Sub

Sub Operator()
    Dim p As P2, x As Long
    x = p + 1
End Sub

Sub AsTest()
    Dim p As P2
    If p Then Exit Sub
End Sub

Sub AsText()
    Dim p As P2
    Console.WriteLine p
End Sub

Sub NumberToType()
    Dim p As P2
    p = 5
End Sub

Sub TypeToNumber()
    Dim p As P2, x As Long
    x = p
End Sub

Sub OtherType()
    Dim p As P2, q As Q2
    p = q
End Sub

Sub NoMember()
    Dim p As P2
    p.Z = 1
End Sub

Sub NoMemberRead()
    Dim p As P2, x As Long
    x = p.Z
End Sub

Sub ToResult()
    MakeP().X = 5
End Sub

Sub ToResultWhole()
    MakeP() = MakeP()
End Sub

Sub SetType()
    Dim p As P2
    Set p = Nothing
End Sub

Sub WrongArg()
    Dim q As Q2
    Takes q
End Sub

Sub WrongArgValue()
    Takes 5
End Sub

Sub FixedWhole()
    Dim h As HoldsText, a() As Long
    h.Fix = a
End Sub

Sub FixedRedim()
    Dim h As HoldsText
    ReDim h.Fix(5)
End Sub

Sub FixedDims()
    Dim h As HoldsText
    h.Fix(1, 1) = 0
End Sub

Sub ScalarMember()
    Dim x As Long
    x.Y = 1
End Sub

Sub MakesNew()
    Dim p As New P2
End Sub
