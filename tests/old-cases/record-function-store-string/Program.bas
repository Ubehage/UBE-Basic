Attribute VB_Name = "Program"
Option Explicit

Private Type T1
  N As Long
End Type

'Text as the value of a Function that gives a record.
Private Function FT() As T1
  FT = "x"
End Function

'Calls it.
Sub Main()
  Dim T As T1
  T = FT()
End Sub
