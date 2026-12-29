Function F(A As Long, Optional B As Long = 10, Optional ByVal C As String = "c") As String
  F = A & "," & B & "," & C
End Function
Sub S(ByVal X As Long, ByVal Y As Long)
End Sub
Sub Main()
  Console.WriteLine F(A:=1, , C:="x")
End Sub
