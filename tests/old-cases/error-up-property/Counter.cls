VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Counter"
'A value whose Property Get and Property Let fail half-way when Divisor is 0, with no handler.
Option Explicit
Public Divisor As Long
Public Steps As Long
Private mValue As Long

Public Property Get Value() As Long
  Value = 5
  Value = (100 \ Divisor)
  Steps = (Steps + 1)
  Value = 6
End Property

Public Property Let Value(ByVal NewValue As Long)
  mValue = (NewValue \ Divisor)
  Steps = (Steps + 2)
  mValue = NewValue
End Property

Public Function Stored() As Long
  Stored = mValue
End Function
