Attribute VB_Name = "SuffixErr"
' A type character other than the one of the name's type: every procedure here but the last two has one error.
' The messages are in SuffixErr.txt.
Option Explicit
Private mCount As Long
Private mName$
' free: the members of a Type, the parameters of a Declare and of an Event, a procedure's own name
Private Type Moment
    Year As Long
    Left As Long
End Type
Private Declare Function MulDiv Lib "kernel32" (ByVal Left As Long, ByVal Right As Long, ByVal Hour As Long) As Long
Function Own() As Long
    Own = 4
End Function
Private Function Oct(ByVal n As Long) As String
    Oct = "mine " & n
End Function
Private Sub WrongRead()
    mCount = 1 + mCount%
End Sub
Private Sub WrongStore()
    mCount$ = 5
End Sub
Private Sub WrongText()
    mName& = 5
End Sub
Private Sub WrongElement()
    Dim a(3) As Long
    a%(1) = 2
End Sub
Private Sub WrongFunction()
    mCount = Own%()
End Sub
Private Sub WrongNow()
    mName = Now$
End Sub
Private Sub WrongLibrary()
    mCount = UCase%("a")
End Sub
Private Sub Fine()
    Dim x%, t As Moment, a&(2)
    x = 3: x% = x + 1: a(1) = 2: a&(1) = 3
    t.Year = x%: t.Left = 2
    mName = Left$("abc", 2) & mName$ & Own&() & Oct(3)
End Sub
Sub Main()
End Sub
