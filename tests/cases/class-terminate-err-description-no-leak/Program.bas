Option Explicit

'Leaves Err at 1000 with a description of its own (Text).
Sub Fail(ByVal Text As String)
  Err.Raise 1000, , Text
End Sub

'Ends an object whose Class_Terminate replaces Err's description with 1,000 characters (Mode 5).
Sub Try(ByVal Text As String)
  On Error Resume Next
  Dim X As Class1
  Fail Text
  Set X = New Class1
  X.Mode = 5
  Set X = Nothing
End Sub

'100,000 rounds with 1,000 characters on each side, which a leak would not fit; 1 when the caller's
'description is still there.
Function Main() As Long
  On Error Resume Next
  Dim Count As Long
  For Count = 1 To 100000
    Try String$(1000, "x")
  Next Count
  If ((Err.Number = 1000) And (Err.Description = String$(1000, "x"))) Then Main = 1
End Function
