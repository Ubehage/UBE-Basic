Sub Paint(Optional ByVal Fore As Variant, Optional ByVal Back As Variant)
Attribute Paint.UBE_ArgumentNeeded = True
  Console.WriteLine "paint"
End Sub

Function Main() As Long
  Console.Show
  Call Paint()
End Function
