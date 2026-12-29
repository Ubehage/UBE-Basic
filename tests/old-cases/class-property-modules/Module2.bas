Attribute VB_Name = "Module2"
Option Explicit

Private mLimit As Long
Private mHolder As Counter

Public Property Get Limit() As Long
  Limit = mLimit
End Property

Public Property Let Limit(ByVal Value As Long)
  Console.WriteLine "  limit " & Value
  mLimit = Value
End Property

Public Property Get Holder() As Counter
  Set Holder = mHolder
End Property

Public Property Set Holder(ByVal Value As Counter)
  Set mHolder = Value
End Property

Public Function Make(ByVal Start As Long) As Counter
  Set Make = New Counter
  Make.Value = Start
End Function
