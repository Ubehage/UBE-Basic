Type TA
  I As Integer
  N(2) As String
End Type

Function Main() As Long
  Dim A As TA, A2 As TA
  A.N(1) = "n1"
  A.N(2) = A.N(1) & "!"
  A2 = A
  A.N(1) = "other"
  If A2.N(1) = "n1" And A2.N(2) = "n1!" And A.N(1) = "other" And A2.N(0) = "" Then Main = 1
  Mid$(A2.N(2), 3) = "?"
  If A2.N(2) = "n1?" And A.N(2) = "n1!" Then Main = Main + 2
End Function
