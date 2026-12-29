VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Public V As Variant

'Gives the class's own Variant an array.
Public Sub Fill()
  On Error Resume Next
  V = Array(1, 2, 3)
End Sub

'Empties the array the class's own Variant holds (Erase without an object in front).
Public Sub Clear()
  On Error Resume Next
  Erase V
End Sub

'Tells what the class's Variant holds and its upper bound (-1 after error 9).
Public Function Report() As String
  Dim N As Long
  On Error Resume Next
  N = -1
  N = UBound(V)
  Report = TypeName(V) & " " & N
End Function
