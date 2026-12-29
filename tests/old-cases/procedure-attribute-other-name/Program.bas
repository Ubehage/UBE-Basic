Sub Paint(Optional ByVal Fore As Variant)
Attribute Other.UBE_ArgumentNeeded = True
  Console.WriteLine "paint"
End Sub

Function Main() As Long
  Paint 1
End Function
