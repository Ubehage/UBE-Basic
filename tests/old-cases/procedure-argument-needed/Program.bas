Sub Paint(Optional ByVal Fore As Variant, Optional ByVal Back As Variant)
Attribute Paint.UBE_ArgumentNeeded = True
Attribute Paint.VB_Description = "Paints."
  Console.WriteLine "paint " & IsMissing(Fore) & " " & IsMissing(Back)
End Sub

Function Twice(Optional ByVal Value As Long = 4) As Long
Attribute Twice.VB_UserMemId = 0
  Twice = (Value * 2)
End Function

Function Main() As Long
  Console.Show
  Paint 1
  Paint , 2
  Paint Back:=3
  Call Paint(Fore:=4)
  Console.WriteLine CStr(Twice())
  Main = 1
End Function
