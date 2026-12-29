Attribute VB_Name = "FileErr"
' Mistakes (not of syntax, see FileSyntax) in the statements for files: every procedure here but the last two has one error. The messages are in FileErr.txt.
Option Explicit
Private Type Holder
    O As Thread
    N As Integer
End Type
Private Type Plain
    N As Integer
End Type
Private Const C5 As Long = 5
Private f As String, s As String, i As Integer, v As Variant, o As Thread, t As Holder, u As Plain, a(3) As Integer, w(3) As Thread
Private Function Pick(ByVal n As Long) As Long
    Pick = n
End Function
Private Sub E6()
    Input #1, a
End Sub
Private Sub E7()
    Input #1, o
End Sub
Private Sub E8()
    Input #1, u
End Sub
Private Sub E9()
    Input #1, C5
End Sub
Private Sub E12()
    Line Input #1, i
End Sub
Private Sub E14()
    Get #1, , o
End Sub
Private Sub E15()
    Get #1, , w()
End Sub
Private Sub E17()
    Get #1, , Pick(1)
End Sub
Private Sub E18()
    Put #1, , t
End Sub
Private Sub E21()
    Print #1, a
End Sub
Private Sub E22()
    Print #1, u
End Sub
Private Sub E24()
    Write #1, a
End Sub
Private Sub E26()
    Name f, s
End Sub
Private Function Seek(ByVal n As Long) As Long
    Dim x(2) As String * 3, l As String * 5
    Seek = n
    Open f & "" For Random Access Read Write Lock Read Write As#1 Len=20
    Close#1
    Print#1,: Write #1,: Print #1, "a" "b"; i; Tab; Spc(3), Tab(5); o; v,
    Line Input #1, l: Line Input #1, x(1): Line Input #1, v
    Get #1, , a: Get #1, 5, a(): Get 1, , u.N: Put #1, , "text" & i: Put #1, , 5
    Lock #1: Lock #1, 5: Lock 1, 5 To 6: Unlock #1, To 6: Unlock 1
    s = Input$(5, #1) & Input(5, 1) & InputB(5, #1)
    If i = 1 Then Print #1, "x" Else Close #1, 2, #3
    If i = 1 Then Close Else Reset
    Name f & "a" As s
    Width #1, 40: Seek #1, 5: Flush #1, #2: Flush
End Function
Sub Main()
End Sub
