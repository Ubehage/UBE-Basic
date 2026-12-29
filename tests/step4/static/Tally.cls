VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tally"
Option Explicit
' Each object has its own Static locals (VB6, measured).

Public Function Bump() As Long
    Static n As Long
    n = n + 1
    Bump = n
End Function

Public Static Function Both() As String
    Dim a As Long, s As String
    a = a + 1
    s = s & "x"
    Both = a & s
End Function

Public Function Keep() As Long
    Static m As New Made
    m.Count = m.Count + 1
    Keep = m.Count
End Function
