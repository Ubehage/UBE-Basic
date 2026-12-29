Attribute VB_Name = "Program"
Option Explicit

Private Type T1
  N As Long
End Type

Private Type T2
  Sub1 As T1
End Type

'Text stored into a member that is a record.
Sub Main()
  Dim U As T2
  U.Sub1 = "x"
End Sub
