'200000 calls whose String expression fails half-way, after a String of 1000 characters was made: each error leaves the
'procedure and frees what the statement made, so the memory does not grow (a leak would end in error 7, out of memory).
Option Explicit
Private Reached As Long

Private Function Fails(ByVal N As Long) As String
  Dim T As String

  T = (String$(1000, "x") & CStr(1 \ N) & String$(10, "y"))
  Reached = (Reached + 1)
  Fails = T
End Function

'100 when every call failed with error 11 and left; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim Index As Long
  Dim S As String
  Dim Bad As Long

  On Error Resume Next
  S = "kept"
  For Index = 1 To 200000
    Err.Clear
    S = Fails(0)
    If (Err.Number <> 11) Then Bad = (Bad Or 1)
  Next Index
  If (S <> "kept") Then Bad = (Bad Or 2)
  If (Reached <> 0) Then Bad = (Bad Or 4)
  Main = (100 + Bad)
End Function
