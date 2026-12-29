Attribute VB_Name = "QualOther"
Option Explicit

Public Type Pair
    X As Long
    Y As Long
End Type
Public Enum Kind
    kFirst = 1
    kSecond
    kThird
End Enum
Public Total As Long

Public Sub Twice(ByRef N As Long)
    N = N * 2
End Sub

Public Function Sum(ByVal A As Long, ByVal B As Long) As Long
    Sum = A + B
End Function
