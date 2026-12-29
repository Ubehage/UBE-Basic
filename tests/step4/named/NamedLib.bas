Attribute VB_Name = "NamedLib"
Option Explicit

Public Order As String

Public Function Mark(ByVal Tag As String, ByVal Value As Long) As Long
    Order = Order & Tag
    Mark = Value
End Function

Public Function Thrice(ByVal A As Long, ByVal B As Long, ByVal C As Long) As String
    Thrice = A & "," & B & "," & C
End Function

' Run on a thread by CallNew: Main reads Order after Wait.
Public Sub Store(ByVal A As Long, ByVal B As Long, ByVal C As Long)
    Order = Thrice(A, B, C)
End Sub
