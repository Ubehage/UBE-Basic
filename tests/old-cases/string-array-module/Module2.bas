Public Tag As String
Private Own(2) As String

Function Check() As Boolean
  Own(0) = Module1.Names(3)
  Module1.Names(1) = "changed"
  Check = (Own(0) = "tagab") And (Names(1) = "changed")
End Function
