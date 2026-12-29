Option Explicit
Const K As Long = 7
Public Enum Color
  Red
  Green
  Blue = 5
End Enum
Function F(A As Long, Optional B As Long = 10, Optional ByVal C As String = "c", Optional D As Integer) As String
  F = A & "," & B & "," & C & "," & D
End Function
Sub S(Optional ByRef X As Long = K * 2, Optional E As Color = Blue, Optional Bo As Boolean, Optional ByVal Y As Byte = 300 - 50)
  Console.WriteLine "S " & X & " " & E & " " & Bo & " " & Y
  X = X + 1
End Sub
Function G(Optional N As Long = -1) As Long
  G = N
End Function
Function H(Optional Txt As String) As Long
  H = Len(Txt)
End Function
Function J(Optional Txt As String = "a" & "b", Optional T As Boolean = True, Optional E As Color = Color.Green, Optional ByVal Q As Long = &HFF) As String
  J = Txt & T & E & Q
End Function
Sub BR(Optional ByRef Txt As String = "def")
  Console.WriteLine "BR " & Txt
  Txt = Txt & "!"
End Sub
Function B5(Optional B As Boolean = 5, Optional E As Color = 99) As String
  B5 = B & " " & E
End Function
Function Count(ByVal N As Long, Optional ByVal Total As Long) As Long
  If (N = 0) Then
    Count = Total
  Else
    Count = Count(N - 1, Total + N)
  End If
End Function
Sub Main()
  Console.Show
  Dim L As Long
  Dim T As String
  Console.WriteLine F(1)
  Console.WriteLine F(1, 2)
  Console.WriteLine F(1, , "x")
  Console.WriteLine F(1, 2, , 4)
  Console.WriteLine F(1, , , 4)
  S
  S 5
  L = 9: S L: Console.WriteLine "L " & L
  S , Green
  S , , True, 7
  Call S(, , , 1)
  Call S
  Call S()
  Console.WriteLine G & " " & G() & " " & G(3) & " " & (G + 1) & " " & (G * 2)
  Console.WriteLine H & " " & H("abc") & " " & H()
  Console.WriteLine J & J() & J("z", False)
  BR
  T = "t": BR T: Console.WriteLine "T " & T
  Console.WriteLine B5 & " " & B5(False, 3)
  Console.WriteLine Count(4) & " " & Count(4, 100)
End Sub
