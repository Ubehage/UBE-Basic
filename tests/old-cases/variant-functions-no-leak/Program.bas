' String functions given Variants give back their Strings (0.0.99), also with Null and failures, 2 million
' times in 32 MB.
Option Explicit
Sub Main()
  On Error Resume Next
  Console.Show
  Dim V
  Dim N
  Dim R
  Dim S As String
  Dim K As Long
  Dim Total As Long
  N = Null
  For K = 1 To 2000000
    V = "some text " & K
    R = Left(V, 4) & Mid(V, 3, 2) & Right(V, 2)
    S = Mid$(V, 2)
    Total = (Total + InStr(V, "t") + Len(R) + Len(CStr(K + V)))
    R = Left(N, 1)
    S = Left$(N, 1)
    R = CStr(V) & Hex(K)
    Err.Clear
  Next K
  If (Total = 0) Then Console.WriteLine "never"
End Sub
