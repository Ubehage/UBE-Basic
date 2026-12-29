Type TS
  S As String
  L As Long
End Type

Private Count As Long

Sub Fill()
  Dim R(1 To 5000) As TS
  Dim I As Long
  For I = 1 To 5000 Step 250
    R(I).S = String$(1000, "h")
  Next I
  R(5000) = R(1)
  If Len(R(5000).S) = 1000 Then Count = Count + 1
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 2000
    Fill
  Next I
  If Count = 2000 Then Main = 1
End Function
