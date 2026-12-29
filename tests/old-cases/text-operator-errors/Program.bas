Option Explicit

Private G As String

Private Type Holder
  Text As String
End Type

Private Sub Show(ByVal Name As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine Name & " error " & Err.Number
  Else
    Console.WriteLine Name & " " & TypeName(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub


Private Function Side() As Long
  Console.WriteLine "side called"
  Side = 1
End Function

Private Function Change() As Long
  G = "100"
  Change = 1
End Function

Private Function Txt() As String
  Txt = "21"
End Function

Sub Main()
  Console.Show
  Dim X As String, E As String, I As Integer, C As Currency, D As Double, V As Variant, A(2) As String, R As Holder
  Const K As String = "40"
  On Error Resume Next
  X = "abc": I = 3: C = 3
  V = Empty: V = X + I: Show "X + I", V
  V = Empty: V = E + I: Show "E + I", V
  V = Empty: V = " " + 0: Show """ "" + 0", V
  V = Empty: V = X = I: Show "X = I", V
  V = Empty: V = Not X: Show "Not X", V
  V = Empty: V = -X: Show "-X", V
  V = Empty: V = X * C: Show "X * C", V
  V = Empty: V = X \ I: Show "X \ I", V
  V = Empty: V = "True" + 1: Show """True"" + 1", V
  V = Empty: V = "True" = 1: Show """True"" = 1", V
  V = Empty: V = "1,5" + 0: Show """1,5"" + 0", V
  V = Empty: V = "(5)" + 0: Show """(5)"" + 0", V
  V = Empty: V = "5-" + 0: Show """5-"" + 0", V
  V = Empty: V = "1e400" + 0: Show """1e400"" + 0", V
  V = Empty: V = "abc" = True: Show """abc"" = True", V
  V = Empty: V = "" = True: Show """"" = True", V
  V = Empty: V = X + Side(): Show "X + Side()", V
  V = Empty: V = Side() + X: Show "Side() + X", V
  V = Empty: V = X = Side(): Show "X = Side()", V
  V = 5
  V = "abc" + 1
  Console.WriteLine "V " & V & " err " & Err.Number: Err.Clear
  D = 9
  D = "abc" + 1
  Console.WriteLine "D " & D & " err " & Err.Number: Err.Clear
  V = Empty: V = Txt() * 2: Show "Txt() * 2", V
  V = Empty: V = Left$("123", 2) + 1: Show "Left$(""123"", 2) + 1", V
  V = Empty: V = (X & "1") + 1: Show "(X & ""1"") + 1", V
  V = Empty: V = ("1" & "2") + 1: Show "(""1"" & ""2"") + 1", V
  A(1) = "7"
  V = Empty: V = A(1) * A(1): Show "A(1) * A(1)", V
  R.Text = "8"
  V = Empty: V = R.Text - 1: Show "R.Text - 1", V
  V = Empty: V = K / 8: Show "K / 8", V
  G = "12"
  V = Empty: V = G + Change(): Show "G + Change()", V
  G = "12"
  V = Empty: V = Change() + G: Show "Change() + G", V
  D = 0
  D = D + "1.5" * 2
  Console.WriteLine "D " & D
End Sub
