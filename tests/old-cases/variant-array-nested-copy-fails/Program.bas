' A copy of arrays nested 150 deep in a Variant that runs out of memory part way (0.0.188: past 64 levels the
' copy waits for the outermost one): error 7, the copy keeps what it made and nothing is shared or lost, so
' freeing both is safe; 20 times within 46 MB (each copy about 18 MB). A wrong error is the exit code.
Option Explicit
Dim Depth As Long
Dim Wrong As Long

Sub Check(ByVal Wanted As Long)
  If (Err.Number <> Wanted) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub

Sub Nest(V As Variant)
  On Error Resume Next
  Depth = (Depth + 1)
  V = Array(Empty, String$(60000, "x"))
  If (Depth < 150) Then Nest V(0)
End Sub

Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim G As Variant
  Dim H As Variant
  Dim D As Variant
  For I = 1 To 20
    Depth = 0
    Nest G
    H = G
    Check 0
    D = H
    Check 7
    D = Empty
    H = Empty
    G = Empty
    Check 0
  Next I
  Main = Wrong
End Function
