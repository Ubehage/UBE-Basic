Option Explicit

'Raises 1000 with V as its description.
Sub RaiseWith(ByVal V As Variant)
  Err.Raise 1000, , V
End Sub

'Sets Err.Description to V and shows what Err holds; then the same through Err.Raise.
Sub Try(ByVal Label As String, ByVal V As Variant)
  On Error Resume Next
  Err.Clear
  Err.Number = 1000
  Err.Description = V
  Console.WriteLine Label & " set: " & Err.Number & " [" & Err.Description & "]"
  Err.Clear
  RaiseWith V
  Console.WriteLine Label & " raise: " & Err.Number & " [" & Err.Description & "]"
End Sub

Sub Main()
  Console.Show
  Try "text", "own text"
  Try "number", 12.5
  Try "long", 7&
  Try "boolean", True
  Try "empty", Empty
  Try "null", Null
End Sub
