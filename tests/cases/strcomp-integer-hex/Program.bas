Attribute VB_Name = "Program"
'StrComp gives an Integer: Hex$ and Oct$ show it in 16 bits, and arithmetic with it is Integer arithmetic.
Option Explicit

Sub Main()
  Dim S As String
  Dim V As Variant
  Dim I As Integer
  Console.Show
  S = "b"
  V = "b"
  I = 2
  Console.WriteLine Hex$(StrComp(S, "c"))
  Console.WriteLine Oct$(StrComp(S, "c"))
  Console.WriteLine Hex$(StrComp(S, "C", 1))
  Console.WriteLine Hex(StrComp(S, "a"))
  Console.WriteLine Hex$(StrComp(V, "c"))
  Console.WriteLine Hex$(-StrComp(S, "a"))
  Console.WriteLine Hex$(StrComp(S, "c") * I)
  Console.WriteLine CStr(VarType(StrComp(S, "a") + 1)) & " " & CStr(StrComp(S, "a") + 1)
  Console.WriteLine CStr(VarType(StrComp(S, "c") * I)) & " " & CStr(StrComp(S, "c") * I)
  Console.WriteLine CStr(VarType(StrComp(S, "c") \ I)) & " " & CStr(StrComp(S, "c") \ I)
  Console.WriteLine CStr(VarType(StrComp(S, "c") And 255)) & " " & CStr(StrComp(S, "c") And 255)
  Console.WriteLine CStr(VarType(StrComp(S, "c") / I))
End Sub
