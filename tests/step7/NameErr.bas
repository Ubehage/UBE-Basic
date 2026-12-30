Attribute VB_Name = "NameErr"
' Names that variables, constants and Enum members may not have: the 32 that are words of VB6's language, and those of the program's own functions. The
' procedures here with a variable or constant have one error each. The messages are in NameErr.txt.
Option Explicit
Private Const Abs = 1
Private Seek As Long
Enum Days
    First
    Tab
End Enum
' free: the members of a Type, parameters, a procedure's own name, all other functions of VB6 (addednames/FunctionNames.bas)
Private Type Moment
    Len As Long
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
    Dim Len As Long, Left As Long
End Sub
Private Sub LocalConst()
    Const CLng = 5, Now = 5
End Sub
Private Sub LocalStatic()
    Static LBound As Integer, Year As Integer
End Sub
Private Sub Param(ByVal Len As Long)
End Sub
Private Sub OfTheProgram()
    Dim own As Long
End Sub
Sub Main()
End Sub
