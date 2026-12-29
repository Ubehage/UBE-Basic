Attribute VB_Name = "LikeGen"
Option Explicit
' Like errors found when the code is made: one per procedure.

Private Type R
    A As Long
End Type

Sub Main(): Console.Show
    Dim x As R
    Console.WriteLine x Like "a"
End Sub

Sub ArrayOperand()
    Dim a(3) As String
    Console.WriteLine "a" Like a
End Sub
