VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GSrc"
Option Explicit
' Event errors found when the code is made, one in each procedure.

Public Event E(ByVal N As Long, S As String)
Public Event Plain()

Sub G1()
    RaiseEvent Missing
End Sub

Sub G2()
    RaiseEvent E(1)
End Sub

Sub G3()
    Dim t As String
    RaiseEvent E(1, t, 3)
End Sub

Sub G4()
    Dim t As String
    RaiseEvent E(N:=1, S:=t)
End Sub

Sub G5()
    Dim i As Integer
    RaiseEvent E(i, i)
End Sub

Sub G6()
    Dim t As String
    RaiseEvent E(, t)
End Sub

Sub G7()
    RaiseEvent Plain
    RaiseEvent Plain()
End Sub
