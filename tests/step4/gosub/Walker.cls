VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Walker"
Option Explicit

Public Steps As Long

' GoSub in a method of a class, with the object's field.
Public Function Walk(ByVal Times As Long) As String
    Dim i As Long, s As String
    For i = 1 To Times
        GoSub OneStep
    Next
    Walk = s & Steps
    Exit Function
OneStep:
    Steps = Steps + 1
    s = s & "."
    Return
End Function
