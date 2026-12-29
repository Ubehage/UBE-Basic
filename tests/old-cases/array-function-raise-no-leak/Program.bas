Option Explicit

'An array Function left by Err.Raise lets go of its array and its Strings: 20,000 rounds of 1,000 elements
'fit in 64 MB only when nothing stays behind. The variable it was to be stored in keeps its array. Main gives
'1 when every round failed with error 1000 and A kept its two elements.

Private Function Parts() As String()
  Dim Index As Long
  Dim Made() As String

  ReDim Made(0 To 999)
  For Index = 0 To 999
    Made(Index) = "part"
  Next Index
  Parts = Made
  Err.Raise 1000
End Function

Function Main() As Long
  On Error Resume Next
  Dim A() As String
  Dim Turn As Long
  Dim Good As Long

  ReDim A(0 To 1)
  For Turn = 1 To 20000
    A = Parts()
    If (Err.Number = 1000) Then Good = (Good + 1)
    Err.Clear
  Next Turn
  If ((Good = 20000) And (UBound(A) = 1)) Then Main = 1
End Function
