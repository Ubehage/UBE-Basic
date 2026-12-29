Attribute VB_Name = "EnumUse"
Option Explicit
' Enum errors found when the code is made: one per procedure.

Public Enum Shade
    Red
End Enum

Sub Main(): Console.Show
    Console.WriteLine Shade.Pink
End Sub

Sub Assign()
    Shade.Red = 3
End Sub

Sub AssignBare()
    Red = 3
End Sub

Sub Ambiguous()
    Console.WriteLine Same
End Sub

Sub AmbiguousEnum()
    Console.WriteLine Twin.T1
End Sub

Sub Qualified()
    ' these are fine: the module names the one meant
    Console.WriteLine EnumUse2.Same + EnumUse3.Same + EnumUse2.Twin.T1 + EnumUse3.Twin.T1
    Console.WriteLine EnumUse2.Hidden
End Sub

Sub NotPublic()
    Console.WriteLine EnumUse2.Priv.P1
End Sub

Sub NotAValue()
    Dim x As Long
    x = Shade
End Sub

Sub AssignQualified()
    EnumUse2.Twin.T1 = 1
End Sub
