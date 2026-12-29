' Compile errors for arrays: build it and compare with the error lines in ArrErrors.txt.
Option Explicit
Private Const N As Long = 3
Private ModFixed(N) As Long
Private ModBad(Limit) As Long
Private Limit As Long

Sub Main()
End Sub

Sub AssignFixed()
    Dim a(3) As Long, b() As Long
    a = b
End Sub

Sub RedimFixed()
    Dim a(3) As Long
    ReDim a(4)
End Sub

Sub WrongDims()
    Dim a(3) As Long, x As Long
    x = a(1, 2)
End Sub

Sub ChangeType()
    Dim d() As Long
    ReDim d(3) As String
End Sub

Sub NotConst()
    Dim k As Long
    Dim a(k) As Long
End Sub

Sub NotArray()
    Dim x As Long, y As Long
    y = x(1)
End Sub

Sub EraseScalar()
    Dim x As Long
    Erase x
End Sub

Sub RedimNoType()
    ReDim w(3)
End Sub

Sub Mismatch()
    Dim a() As Long, b() As String
    a = b
End Sub

Sub TakesLongs(v() As Long)
End Sub

Sub WrongArrayArg()
    Dim s() As String
    TakesLongs s
End Sub

Sub ScalarForArray()
    Dim x As Long
    TakesLongs x
End Sub

Sub ArrayAsValue()
    Dim a() As Long, x As Long
    x = a + 1
End Sub

Sub TakesLong(x As Long)
End Sub

Sub ElementMismatch()
    Dim s(2) As String
    TakesLong s(1)
End Sub

Sub RedimScalar()
    Dim x As Long
    ReDim x(3)
End Sub
