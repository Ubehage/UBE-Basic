Attribute VB_Name = "FixStrParse"
Option Explicit
' Fixed-length string errors found when the code is read: only variables, Type members, array
' elements and ReDim take String * n (as VB6), and n is a whole number or a constant's name.

Private Const C As String * 4 = "abcd"
Declare Function GetIt Lib "kernel32" () As String * 4

Sub Main()
    Dim a As String * (3)
    Dim b As String * -3
    Dim c As String * 2.5
    Dim d As String * Len("ab")
    Dim e As String * "4"
End Sub

Sub Param(ByVal S As String * 4)
End Sub

Function Give() As String * 4
End Function

Property Get Prop() As String * 4
End Property
