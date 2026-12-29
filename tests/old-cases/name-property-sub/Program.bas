' A Sub named Property (0.0.178), called with Call, as VB6 takes it.
Option Explicit

Sub Main()
  Console.Show
  Call Property(7)
End Sub

Sub Property(ByVal N As Long)
  Console.WriteLine "property " & N
End Sub
