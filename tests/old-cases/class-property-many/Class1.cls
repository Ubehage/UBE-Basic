VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Option Explicit

Private mValue As Long
Private mNext As Class1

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
  If (NewValue < 0) Then Err.Raise 5
  mValue = NewValue
End Property

Public Property Get NextOne() As Class1
  Set NextOne = mNext
End Property

Public Property Set NextOne(ByVal Item As Class1)
  Set mNext = Item
End Property

Public Property Let Cell(ByVal Row As Long, ByVal Column As Long, ByVal Amount As Long)
  If (Row = Column) Then mValue = (mValue + Amount)
End Property
