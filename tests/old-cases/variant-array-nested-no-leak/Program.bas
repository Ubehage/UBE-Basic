' Arrays nested 3000 deep in Variants (0.0.188: past 64 levels they wait for the outermost copy or free), made,
' copied twice and freed 60 times within 16 MB, and every object ends. An error where none belongs (7: no
' memory) or an object that never ended is the exit code.
Option Explicit
Public Ended As Long
Dim Depth As Long
Dim S(1) As String
Dim Wrong As Long

Sub Check(ByVal Wanted As Long)
  If (Err.Number <> Wanted) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub

Sub Nest(V As Variant)
  Depth = (Depth + 1)
  S(0) = String$(20, "s")
  V = Array(Empty, String$(30, "l"), New Thing, S)
  If (Depth < 3000) Then Nest V(0)
End Sub

Function Main() As Long
  Dim I As Long
  Dim G As Variant
  Dim H As Variant
  Dim D As Variant
  S(1) = "t"
  For I = 1 To 60
    Depth = 0
    Nest G
    H = G
    D = H
    Check 0
    G = Empty
    D = Empty
    H = Empty
    Check 0
  Next I
  If ((Wrong = 0) And (Ended <> 180000)) Then Wrong = 2
  Main = Wrong
End Function
