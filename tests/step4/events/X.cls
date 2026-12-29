VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "X"
Option Explicit
' A class that implements Src (whose events are not part of the interface).

Implements Src

Private Property Get Src_Name() As String
    Src_Name = "x"
End Property

Private Property Let Src_Name(ByVal RHS As String)
End Property

Private Function Src_Fire(ByVal N As Long) As String
    Src_Fire = "x fire"
End Function

Private Sub Src_FirePing()
End Sub

Private Sub Src_FireCarry(ByVal Text As String, Arr() As Long, Total As Long)
End Sub
