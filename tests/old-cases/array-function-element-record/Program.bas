Private Type Rec
  Name As String
End Type

Private Function Recs() As Rec()
  ReDim Recs(1 To 2)
End Function

Function Main() As Long
  Dim S As String
  S = Recs()(1).Name
End Function
