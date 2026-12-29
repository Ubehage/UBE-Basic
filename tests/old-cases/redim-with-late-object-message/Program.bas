Attribute VB_Name = "Program"
' ReDim through the object As Object of a With (With O: ReDim .V(2); VB6, measured 2026-12-21:
' Invalid ReDim). Before 0.0.290: "V is not an array; ReDim needs the name of an array".
Option Explicit
Sub Main()
  Dim O As Object
  Set O = New Holder
  With O
    ReDim .V(2)
  End With
End Sub
