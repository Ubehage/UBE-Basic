VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PSrc"
Option Explicit
' Event errors the parser finds (compiler/DESIGN.md "Events"; VB6: vb6-lang/measure/m88-events/compile-checks.txt).

Public Event Good(ByVal N As Long)
Private Event Hidden()
Public Event Opt(Optional ByVal N As Long)
Public Event Many(ParamArray A() As Long)
Public Event Gives() As Long
Public Event Class_Initialize()
Public Event Fixed(ByVal S As String * 4)
Private WithEvents W1() As PSrc
Private WithEvents W2 As New PSrc
Private WithEvents W3 As Long
Private WithEvents W4

Sub Go(ByVal S As PSrc)
    Dim WithEvents L As PSrc
    RaiseEvent S.Good(1)
    RaiseEvent Good 1
    RaiseEvent Good(1
End Sub
