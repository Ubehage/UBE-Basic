VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Kid"
Option Explicit

'A field, a property and a method that take numbers.
Public Age As Long
Private Held As Long
Public Total As Long

'Gives the count.
Public Property Get Count() As Long
  Count = Held
End Property

'Sets the count.
Public Property Let Count(ByVal Value As Long)
  Held = Value
End Property

'Adds a number to the total.
Public Sub Add(ByVal N As Long)
  Total = Total + N
End Sub
