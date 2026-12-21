Attribute VB_Name = "Program"
' A field given arguments at the end of a store's path (GH.K.M(2) = 1, M As Long; VB6: Can't assign to read-only
' property). Before 0.0.290: "GH.K is no object, so no name can follow it after a dot".
Option Explicit
Public GH As Holder
Sub Main()
  GH.K.M(2) = 1
End Sub
