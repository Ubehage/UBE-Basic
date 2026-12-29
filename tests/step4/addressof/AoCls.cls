VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AoCls"
Option Explicit
' Step 4.10: AddressOf errors (AoErrMain.bas): a class's procedures are refused, also inside it.

Public Sub M()
End Sub

Public Sub Inside()
    Dim p As LongPtr
    p = AddressOf M
End Sub
