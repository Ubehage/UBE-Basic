Attribute VB_Name = "Program"
' A name in the middle of a store's path that is no member (K.Zzz.P2(3) = 5; VB6: Method or data member not found).
' Before 0.0.290 it was skipped and K.P2(3) = 5 ran.
Option Explicit
Sub Main()
  Dim K As New Kid
  K.Zzz.P2(3) = 5
End Sub
