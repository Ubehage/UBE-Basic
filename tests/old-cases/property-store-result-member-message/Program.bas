Attribute VB_Name = "Program"
' A field after a property that gives no object in a store's path (GH.K.W(1).M = 3, W As Long; VB6: Invalid
' qualifier). Before 0.0.290: "W is no Variant field of the object".
Option Explicit
Public GH As Holder
Sub Main()
  GH.K.W(1).M = 3
End Sub
