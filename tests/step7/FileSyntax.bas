Attribute VB_Name = "FileSyntax"
' Mistakes in the syntax of the statements for files: every procedure here but Main has one. The messages are in FileSyntax.txt.
Option Explicit
Private f As String, s As String, i As Integer, v As Variant
Private Sub E1()
    Open f For Append Access Read As #1
End Sub
Private Sub E2()
    Open f For Input Lock Write Read As #1
End Sub
Private Sub E3()
    Open f For Input As #1, Len = 5
End Sub
Private Sub E4()
    Open f For Both As #1
End Sub
Private Sub E5()
    Input #1, 5
End Sub
Private Sub E10()
    Input 1, s
End Sub
Private Sub E11()
    Input #1
End Sub
Private Sub E13()
    Line Input 1, s
End Sub
Private Sub E16()
    Get #1, i
End Sub
Private Sub E19()
    Put #1
End Sub
Private Sub E20()
    Print #1
End Sub
Private Sub E23()
    Print 1, 2
End Sub
Private Sub E25()
    Seek #1
End Sub
Private Sub E27()
    Width #1
End Sub
Private Sub E28()
    Lock #1, 1 To
End Sub
Sub Main()
End Sub
