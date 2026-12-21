Attribute VB_Name = "Program"
' Arguments for a field of an object reached through an element of a record's array of records
' (S.I(1).K.M(1) = 2; VB6: Can't assign to read-only property, as for GH.K.M(1) = 2). Before 0.0.290 the message said
' M was a member of a record.
Option Explicit
Type TI
  K As Kid
End Type
Type TOut
  I(1) As TI
End Type
Sub Main()
  Dim S As TOut
  S.I(1).K.M(1) = 2
End Sub
