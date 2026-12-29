Attribute VB_Name = "NumErr"
Option Explicit
Private Type T
    A As Long
End Type
Sub A()
    Dim v As T, d As Double
    d = Abs(v)
End Sub
Sub B()
    Dim d As Double
    d = Abs()
End Sub
Sub C()
    Dim d As Double
    d = Round(1.5, 2, 3)
End Sub
Sub D()
    Dim d As Double, a(3) As Long
    d = Int(a)
End Sub
Sub E()
    Dim d As Double
    d = Abs(Number:=1)
End Sub
Private Sub F()
    Const K = Abs(-1)
    Dim d As Double
    d = K
End Sub
Sub Main()
End Sub
