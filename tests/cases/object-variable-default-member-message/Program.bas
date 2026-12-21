Attribute VB_Name = "Program"
' A value given to an object variable without Set, whose class has a default member (K = 5): VB6 stores it into the
' default member (measured 2026-12-21). Default members are not built yet. Before: "it is given one with Set, as in
' VB6".
Option Explicit
Sub Main()
  Dim K As New Kid
  K = 5
End Sub
