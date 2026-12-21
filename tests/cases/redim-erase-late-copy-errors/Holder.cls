VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Public V As Variant
Public M As Long
Public K As Holder
Public Gets As Long

'Gives V, counting the reads.
Property Get PG() As Variant
  On Error Resume Next
  Gets = (Gets + 1)
  PG = V
End Property
