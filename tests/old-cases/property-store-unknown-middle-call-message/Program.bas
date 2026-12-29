Attribute VB_Name = "Program"
' A name that is no member after a Function without parentheses in a store's path (MakeH.Nope.W = 1; VB6: Method or
' data member not found). Before 0.0.290: "a member after it without the call's parentheses is not supported yet".
Option Explicit
Function MakeH() As Holder
  Set MakeH = New Holder
End Function
Sub Main()
  MakeH.Nope.W = 1
End Sub
