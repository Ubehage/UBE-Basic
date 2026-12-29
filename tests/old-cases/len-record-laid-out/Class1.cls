VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Private R As TN

'Len and LenB of a record in a field of the class.
Public Function Sizes() As String
  Sizes = Len(R) & " " & LenB(R)
End Function
