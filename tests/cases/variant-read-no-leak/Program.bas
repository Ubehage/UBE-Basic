' Reading Variants gives back the Strings it makes (0.0.96): a Variant read as a String, joined with &, given
' to Len, passed to a String parameter, and a failed read (Null, error 94), millions of times in 32 MB.
Option Explicit
Function Size(ByVal Text As String) As Long
  On Error Resume Next
  Size = Len(Text)
End Function
Sub Main()
  On Error Resume Next
  Console.Show
  Dim V
  Dim W
  Dim S As String
  Dim K As Long
  Dim Total As Long
  W = Null
  For K = 1 To 2000000
    V = "some text " & K
    S = V
    S = V & " more " & V & W
    Total = (Total + Len(V) + Size(V))
    V = K
    S = V
    S = W
    Err.Clear
  Next K
  If (Total = 0) Then Console.WriteLine "never"
End Sub
