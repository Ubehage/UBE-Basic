VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Thing"
Option Explicit

Public Tally As Long

Public Sub SetIt(ParamArray P())
  P(0) = 42
End Sub
