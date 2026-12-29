Attribute VB_Name = "NameErr"
' Names that variables, constants, parameters and Enum members may not have:
' every procedure here has one error. The messages are in NameErr.txt.
Option Explicit
Private Const Hex = 1
Private Second As Long
Enum Days
    First
    Minute
End Enum
' free: the members of a Type, the parameters of a Declare, a procedure's own name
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
Private Sub LocalOne()
    Dim Left As Long
End Sub
Private Sub LocalConst()
    Const Now = 5
End Sub
Private Sub LocalStatic()
    Static Year As Integer
End Sub
Private Sub Param(ByVal Len As Long)
End Sub
Private Sub OfTheProgram()
    Dim own As Long
End Sub
Sub Main()
End Sub
