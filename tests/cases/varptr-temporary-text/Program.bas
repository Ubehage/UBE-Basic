Sub Show(ByVal S As String)
  Console.WriteLine S
End Sub

Sub Main()
  Dim L As Long
  Show VarPtr(L + 1)
End Sub
