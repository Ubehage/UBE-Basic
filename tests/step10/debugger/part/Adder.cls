VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Adder"
Attribute VB_Creatable = True
Attribute VB_Exposed = True
Option Explicit

Private mSum As Long
Public Event Passed(ByVal Sum As Long)

Public Sub Add(ByVal N As Long)
    mSum = mSum + N
    If mSum > 100 Then Err.Raise 6
    If mSum > 10 Then RaiseEvent Passed(mSum)
End Sub

Public Property Get Sum() As Long
    Sum = mSum
End Property
