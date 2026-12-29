Attribute VB_Name = "NamedGen"
Option Explicit
' Named-argument errors found when the code is made: one per procedure.

Function Two(ByVal A As Long, Optional ByVal B As Long) As Long
    Two = A + B
End Function

Sub Main()
    Debug2 Two(A:=1, C:=2)
End Sub

Sub Twice()
    Debug2 Two(A:=1, A:=2)
End Sub

Sub PositionAndName()
    Debug2 Two(1, A:=2)
End Sub

Sub TooMany()
    Debug2 Two(1, 2, 3)
End Sub

Sub Missing()
    Debug2 Two(B:=2)
End Sub

Sub LenNamed()
    Debug2 Len(Expression:="abc")
End Sub

Sub InStrNamed()
    Debug2 InStr(Start:=1, String1:="ab", String2:="b")
End Sub

Sub CLngNamed()
    Debug2 CLng(Expression:=5)
End Sub

Sub UBoundNamed()
    Dim a(3) As Long
    Debug2 UBound(Arrayname:=a)
End Sub

Sub MidStatement()
    Dim s As String
    s = "abc"
    Mid(String:=s, Start:=1) = "x"
End Sub

Sub IndexNamed()
    Dim a(3) As Long
    Debug2 a(Index:=1)
End Sub

Sub VarPtrNamed()
    Dim n As Long
    Debug2 VarPtr(Bad:=n)
End Sub

Sub OwnName()
    Debug2 Mid(Text:="abc", Start:=2)
End Sub

Sub Debug2(ByVal v As Long)
End Sub
