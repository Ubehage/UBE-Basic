Attribute VB_Name = "FixStrDecl"
Option Explicit
' Fixed-length string lengths that are not constant whole numbers from 1.

Private Const M As Long = 4
Private Const Flag As Boolean = True
Private Const Text As String = "x"

Private Type Bad
    F As String * 0
End Type

Private Huge As String * 536870912

Sub Main()
    Dim k As Long
    Dim a As String * k
    Dim b As String * Flag
    Dim c As String * Text
    Dim d As String * Nope
    Dim e As String * Later
    Const Later = 3
    Dim f(1 To 2) As String * 0
    ReDim g(1 To 2) As String * k
End Sub

Sub Hidden()
    Dim M As Long
    Dim z As String * M
End Sub

Sub Fine()
    Dim z As String * M
    Const W = M + 1
    Static s As String * W
    Dim t As String * 536870911
End Sub
