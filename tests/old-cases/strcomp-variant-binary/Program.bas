' StrComp of a Variant with vbBinaryCompare as its third argument compiles and compares (0.0.135; 0.0.134
' refused the constant there). VB6 gives 0, -1 and 1.
Option Explicit
Sub Main()
  Console.Show
  Dim V As Variant
  V = "abc"
  Console.WriteLine StrComp(V, "abc", vbBinaryCompare)
  Console.WriteLine StrComp(V, "abd", 0)
  Console.WriteLine StrComp(V, "ABC", vbBinaryCompare)
End Sub
