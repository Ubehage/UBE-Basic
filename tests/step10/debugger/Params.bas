Attribute VB_Name = "ParamsMain"
' Parameters that have the name of a function, in the Immediate window: the function where only that can be meant, else the parameter.
Option Explicit
Private Right As Long

Private Function Doubled(ByVal N As Long) As Long
    Doubled = N * 2
End Function

Private Sub Tell(ByVal Text As String)
    Debug.Print "told "; Text
End Sub

Private Sub Both(ByVal Left As Single, ByVal Mid As String, ByVal Doubled As Long, ByVal Tell As Long)
    Debug.Print Left(Mid, 2); Left; Mid(Mid, 2, 1); Doubled(Doubled)
End Sub

Private Sub Unused(ByVal Left As Long, ByVal Right As Variant, Mid() As String)
    Debug.Print Left; Right(1); Mid(2)
End Sub

Public Sub Main()
    Dim t(1 To 2) As String
    t(2) = "two"
    Both 1.5, "word", 4, 7
    Unused 3, Array("zero", "one"), t
    Variables
End Sub

' variables with such names: one of the procedure, one of the module
Private Sub Variables()
    Dim Left As Long, Mid As Variant, Doubled As Long
    Left = 2: Right = 1: Doubled = 9
    Mid = Array("zero", "one")
    Debug.Print Left("abc", Left); Right("abc", Right); Mid(Right); Doubled(Doubled)
End Sub
