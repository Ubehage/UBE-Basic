VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Option Explicit

Public NextOne As Class1
Public Name As String
Private mValue As Long

Private Sub Class_Initialize()
  Made = Made + 1
End Sub

Private Sub Class_Terminate()
  Ended = Ended + 1
End Sub

Public Property Get Value() As Long
  Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
  mValue = NewValue
End Property

Public Property Get Kid() As Class1
  Set Kid = NextOne
End Property

Public Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function
