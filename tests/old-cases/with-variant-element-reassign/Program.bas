' V changed inside With V(0) (V = 5, ReDim V(3)): the With keeps its copy of the element's object (0.0.191).
' VB6 refuses this when compiling (Can't ReDim, Erase or assign to Variant that contains array whose element
' is With object, measured 2026-12-15); UBE takes it, as its With holds a copy.
Option Explicit
Sub Main()
  Console.Show
  Dim V As Variant
  Dim T As Thing
  Set T = New Thing
  V = Array(T)
  With V(0)
    V = 5
    .X = 12
    ReDim V(3)
    .X = (.X + 1)
  End With
  Console.WriteLine CStr(T.X) & " " & TypeName(V)
End Sub
