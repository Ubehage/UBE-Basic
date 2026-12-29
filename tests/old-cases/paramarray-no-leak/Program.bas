' ParamArray (0.0.105): the Strings in the array a call makes are freed after it, also when an argument
' after them fails (Fail raises error 5 before the call is made), 200000 times each within 32 MB.
Option Explicit
Private Sub Take(ParamArray A())
  If Len(A(0)) <> 1000 Then Err.Raise 9
End Sub
Private Function Fail() As Long
  Err.Raise 5
End Function
Sub Main()
  Dim S As String, V As Variant, I As Long
  Dim E As Long
  On Error Resume Next
  S = String$(999, "x")
  V = S & "y"
  For I = 1 To 200000
    Take S & "z", V, I, "abc"
    Take V, S & "q", Fail()
  Next I
  E = Err.Number
  On Error GoTo 0
  If E <> 5 Then Err.Raise 6
End Sub
