Attribute VB_Name = "Program"
' A name in the middle of a store's path that is no member, through an object variable that holds Nothing
' (GH.Nope.W(2) = 1; VB6: Method or data member not found). Before 0.0.290 it compiled and ran without an error.
Option Explicit
Public GH As Holder
Sub Main()
  GH.Nope.W(2) = 1
End Sub
