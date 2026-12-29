' Storing each kind of value into a Variant (0.0.95): the VarType and TypeName it gets, as VB6 gives them
' (measured 2026-12-11), but a whole number beyond a Long is a LongLong (UBE keeps 64 bits where VB6 makes a
' Double). -32768 is a Long (the minus goes on 32768), Byte + Byte beyond 255 an Integer, Integer + 1 beyond
' 32767 a Long (a Variant widens). Null and Empty, and a Variant copied from another.
Option Explicit
Sub Show(ByVal Label As String, V As Variant)
  Console.WriteLine Label & ": " & VarType(V) & " " & TypeName(V) & " " & IsEmpty(V) & " " & IsNull(V)
End Sub
Sub Main()
  Console.Show
  Dim V As Variant
  Dim W As Variant
  Dim B As Byte
  Dim I As Integer
  Dim D As Double
  Show "dim", V
  V = 5: Show "5", V
  V = 40000: Show "40000", V
  V = 5000000000#: Show "5e9#", V
  V = 5000000000: Show "5e9", V
  V = 1.5: Show "1.5", V
  V = 1.5!: Show "1.5!", V
  V = 2.5@: Show "2.5@", V
  V = #1/2/2030#: Show "date", V
  V = "x": Show "x", V
  V = True: Show "True", V
  V = (1 < 2): Show "cmp", V
  B = 200: V = B: Show "byte", V
  V = B + B: Show "byte+byte", V
  I = 32767: V = I + 1: Show "int+1", V
  V = -32768: Show "-32768", V
  V = Null: Show "Null", V
  W = "abc": V = W: Show "copy", V
  V = Empty: Show "Empty", V
  D = 2.5: V = D * 2: Show "dbl", V
End Sub
