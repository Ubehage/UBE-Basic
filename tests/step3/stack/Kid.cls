VERSION 1.0 CLASS
Attribute VB_Name = "Kid"
Option Explicit
Public Id As String
Public A As Kid
Public B As Kid
Public V As Variant
Public Arr As Variant
Public C As Collection
Private Sub Class_Terminate()
    If Mode = 0 Then Text = Text & Id & " ": Exit Sub
    Count = Count + 1
    If CLng(Id) <> LastId - 1 Then Wrong = Wrong + 1
    LastId = CLng(Id)
    If CountUp(20) <> 20 Then Wrong = Wrong + 1
End Sub
