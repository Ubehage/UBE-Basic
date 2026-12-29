Attribute VB_Name = "Module2"
Option Explicit
Private Const Base As Long = 100
Public Function G(ByVal X As Long, Optional ByVal Y As Long = Base) As String
  G = X & "," & Y
End Function
Public Sub Store(ByVal Count As Long, ByVal Text As String)
  Dim I As Long
  For I = 1 To Count
    Console.WriteLine Text
  Next I
End Sub
