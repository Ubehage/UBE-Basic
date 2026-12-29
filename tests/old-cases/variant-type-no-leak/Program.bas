' Records with Variant members give back their Strings (0.0.104): stored, copied, a Function's record,
' an array of records, 2 million times in 32 MB.
Option Explicit
Private Type Item
  Value As Variant
  Text As String
End Type
Private Function Made(ByVal K As Long) As Item
  Made.Value = "made " & K
  Made.Text = "t"
End Function
Sub Main()
  Console.Show
  Dim A As Item
  Dim B As Item
  Dim List(1 To 3) As Item
  Dim K As Long
  For K = 1 To 2000000
    A.Value = "text " & K
    B = A
    List((K Mod 3) + 1) = Made(K)
    List(1).Value = List(2).Value & B.Value
    A.Value = K
  Next K
  If (Len(B.Value) = 0) Then Console.WriteLine "never"
End Sub
