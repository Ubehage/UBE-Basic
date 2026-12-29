Sub Main()
  Console.Show
  Dim A As LongLong, L As LongLong, N As Long, I As Integer, B As Byte, F As Double
  Const D = 6
  A = 17
  Console.WriteLine (A \ 5) & " " & (A Mod 5) & " " & (A \ -5) & " " & (A Mod -5)
  A = -17
  Console.WriteLine (A \ 5) & " " & (A Mod 5) & " " & (A \ -5) & " " & (A Mod -5)
  L = -9223372036854775807
  L = L - 1
  Console.WriteLine (L \ 2) & " " & (L \ 7) & " " & (L Mod 7) & " " & (L \ 1) & " " & (L Mod 1)
  Console.WriteLine (L \ 100000000000000000) & " " & (L Mod 100000000000000000)
  Console.WriteLine (L \ 1000000000000000000) & " " & (L Mod 1000000000000000000) & " " & (L Mod -1)
  N = 1000
  Console.WriteLine (N \ 7) & " " & (N Mod 7) & " " & (N \ D) & " " & (N Mod D)
  I = -32768
  B = 255
  F = 17.6
  Console.WriteLine (I \ 2) & " " & (I Mod 3) & " " & (B \ 16) & " " & (B Mod 16) & " " & (F \ 5) & " " & (F Mod 5)
End Sub
