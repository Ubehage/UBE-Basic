Private Own As TS

Function Check() As Boolean
  Own = Module1.List(1)
  Module1.List(2) = Own
  Common.S = "changed"
  Check = (Own.S = "shared") And (List(1).S = "shared")
End Function
