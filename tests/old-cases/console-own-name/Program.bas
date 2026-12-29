Private Count As Long

Sub WriteLine(ByVal N As Long)
  Count = Count + N
End Sub

Function Main() As Long
  Console.Show
  WriteLine 5
  WriteLine 6
  Console.WriteText "x"
  Main = Count
End Function
