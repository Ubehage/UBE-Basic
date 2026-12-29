Private Count As Long

Sub Takes(ByVal A As String, ByVal N As Long)
  Count = Count + 1
End Sub

Sub Raises(ByVal A As String, B As String)
  Err.Raise 5
End Sub

Function Fails() As String
  Fails = String$(1000, "f")
  Err.Raise 6
End Function

Function Zero() As Long
End Function

Function Main() As Long
  Dim S As String
  Dim T As String
  Dim I As Long
  S = String$(1000, "x")
  T = "kept"
  On Error Resume Next
  For I = 1 To 2000000
    Takes S, 1 \ Zero()
    Takes S & "a", 99999999999
    Raises S, S & "b"
    T = Fails()
    T = Fails() & S
    Takes Fails(), 1
  Next I
  If Count = 0 And T = "kept" And Err.Number = 6 Then Main = 1
End Function
