Option Explicit

Sub Main()
  Console.Show
  Dim R() As Long, M() As Long, V As Variant, S As String, I As Long
  ReDim R("4"): Console.WriteLine LBound(R) & " " & UBound(R)
  ReDim R("1" To "3"): Console.WriteLine LBound(R) & " " & UBound(R)
  For I = 1 To 3: R(I) = I * 10: Next I
  S = "5"
  ReDim Preserve R("1" To S): Console.WriteLine LBound(R) & " " & UBound(R) & " " & R(1) & " " & R(3) & " " & R(5)
  ReDim R("2.5"): Console.WriteLine UBound(R)
  ReDim V(" &H2 "): Console.WriteLine UBound(V)
  ReDim M("1", "2"): Console.WriteLine UBound(M, 1) & " " & UBound(M, 2)
  On Error Resume Next
  ReDim R("abc"): Console.WriteLine "abc " & UBound(R) & " error " & Err.Number: Err.Clear
  ReDim R("1e30"): Console.WriteLine "1e30 " & UBound(R) & " error " & Err.Number: Err.Clear
End Sub
