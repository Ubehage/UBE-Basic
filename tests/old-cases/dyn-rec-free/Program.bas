Type TR
  L As Long
  S As String
  N(1 To 2) As String
End Type

Dim M() As TR

Sub Fill(P() As TR)
  Dim I As Long
  ReDim P(1 To 200)
  For I = 1 To 200
    P(I).S = String$(1000, "m")
  Next I
End Sub

Function Round(ByVal N As Long) As Long
  Dim A() As TR
  Dim I As Long
  ReDim A(1 To 500)
  For I = 1 To 500
    A(I).S = String$(1000, "x")
    A(I).N(2) = String$(1000, "y")
  Next I
  Select Case (N Mod 4)
    Case 0
      ReDim A(1 To 10)
    Case 1
      ReDim Preserve A(1 To 10)
    Case 2
      Erase A
  End Select
  Fill M
  Round = 1
End Function

Function Main() As Long
  Dim I As Long
  Dim R As Long
  For I = 1 To 2000
    R = R + Round(I)
  Next I
  Main = R
End Function
