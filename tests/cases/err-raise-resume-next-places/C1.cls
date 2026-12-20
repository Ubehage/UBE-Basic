VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "C1"
Option Explicit
Private mV As Long

Private Sub Class_Initialize()
  On Error Resume Next
  Err.Raise 61
  Console.WriteLine "init after " & Err.Number
End Sub

Private Sub Class_Terminate()
  On Error Resume Next
  Err.Raise 62
  Console.WriteLine "term after " & Err.Number
End Sub

Public Sub M()
  On Error Resume Next
  Err.Raise 63
  Console.WriteLine "method after " & Err.Number
End Sub

Public Property Get P() As Long
  On Error Resume Next
  Err.Raise 64
  P = 7
  Console.WriteLine "pget after " & Err.Number
End Property

Public Property Let P(ByVal V As Long)
  On Error Resume Next
  Err.Raise 65
  mV = V
  Console.WriteLine "plet after " & Err.Number & " " & mV
End Property
