Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim Want As Long
  Dim S As String
  Dim V As Variant

  Want = Len(Environ("PATH")) + Len(Environ$(1)) + Len(Command$) + Len(Command())
  For N = 1 To 100000
    S = Environ("PATH")
    V = Environ$(1)
    Total = Total + Len(S) + Len(V)
    S = Command$
    V = Command()
    Total = Total + Len(S) + Len(V) - Want
  Next N
  If ((Total = 0) And (Want > 400)) Then Main = 1
End Function
