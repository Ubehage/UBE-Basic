VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Private mArr() As Long

'Fills the class's array, then names it through Me, which reaches only Public members.
Public Sub Work()
  ReDim mArr(4)
  Erase Me.mArr
End Sub
