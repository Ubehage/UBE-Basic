Type TR
  L As Long
  S As String
End Type

Dim E As Long

Sub Fill(P() As TR, ByVal N As Long)
  Dim I As Long
  ReDim P(1 To N)
  For I = 1 To N
    P(I).L = I
    P(I).S = String$(I, "a")
  Next I
End Sub

Function Total(P() As TR) As Long
  Dim I As Long
  For I = LBound(P) To UBound(P)
    Total = Total + P(I).L + Len(P(I).S)
  Next I
End Function

Sub Grow(P() As TR)
  On Error Resume Next
  ReDim P(1 To 9)
  E = Err.Number
End Sub

Function Main() As Long
  Dim D() As TR
  Dim F(1 To 3) As TR
  Dim R As Long
  Fill D, 4
  R = Total(D)
  F(2).L = 5
  F(2).S = "xy"
  R = (R * 100) + Total(F)
  Grow F
  R = (R * 100) + E
  Grow D
  R = (R * 10) + UBound(D) + Total(D)
  Main = R
End Function
