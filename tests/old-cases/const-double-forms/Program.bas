Option Explicit
Const Half = 0.5
Const Third As Single = 1 / 3
Const Steps = 4 / Half
Const Size = 2.5 + 0.1
Const Big = 1E+300
Public Const Tau As Double = 6.28318530717959
Const Truth As Boolean = 0.25
Const Rounded As Integer = 7.5
Const PowerOfTwo = 2 ^ 10
Const Small = 10 ^ (-3)
Const Mask = 255.4 And 15
Enum Sizes
  SizeA = 1.5
  SizeB
  SizeC = 2.5 * 2
End Enum
Dim Table(Size) As Long

Function Scaled(ByVal X As Double, Optional ByVal Factor As Double = 0.25, Optional ByVal Shift As Single = -1.5) As Double
  Scaled = (X * Factor) + Shift
End Function

Sub Main()
  Console.Show
  Dim D As Double, F As Single, N As Long, Text As String
  Console.WriteLine "Half " & Half & " Third " & Third & " Steps " & Steps & " Big " & Big & " Tau " & Tau
  Console.WriteLine "Truth " & Truth & " Rounded " & Rounded & " PowerOfTwo " & PowerOfTwo & " Small " & Small & " Mask " & Mask
  Console.WriteLine "Table " & LBound(Table) & " To " & UBound(Table)
  Console.WriteLine "Enum " & SizeA & " " & SizeB & " " & SizeC
  Console.WriteLine "Scaled " & Scaled(10) & " " & Scaled(10, 2) & " " & Scaled(10, Shift:=0.5!)
  F = Third
  Console.WriteLine "Single " & (F = Third) & " " & (Third * 3)
  For D = 0 To 1 Step Half
    Text = Text & " " & D
  Next D
  Console.WriteLine "For" & Text
  Select Case 0.5
    Case Half: Console.WriteLine "Select Half"
    Case Else: Console.WriteLine "Select else"
  End Select
  N = Half * 5
  Console.WriteLine "Long " & N & " Other " & OtherHalf & " " & (OtherHalf + Tau)
  Console.WriteLine "Negative " & (-Half) & " " & -Third
End Sub
