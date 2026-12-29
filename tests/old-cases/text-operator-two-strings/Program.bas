Option Explicit

Private Sub Show(ByVal Name As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine Name & " error " & Err.Number
  Else
    Console.WriteLine Name & " " & TypeName(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim S As String, S2 As String, I As Integer, V As Variant, W As Variant
  On Error Resume Next
  S = "12": S2 = "7": I = 3
  V = Empty: V = "3" * "4": Show """3"" * ""4""", V
  V = Empty: V = "3" - "4": Show """3"" - ""4""", V
  V = Empty: V = "3" / "4": Show """3"" / ""4""", V
  V = Empty: V = "3" \ "4": Show """3"" \ ""4""", V
  V = Empty: V = "7" Mod "4": Show """7"" Mod ""4""", V
  V = Empty: V = "2" ^ "3": Show """2"" ^ ""3""", V
  V = Empty: V = "6" And "3": Show """6"" And ""3""", V
  V = Empty: V = "abc" * "4": Show """abc"" * ""4""", V
  V = Empty: V = S2 + S: Show "S2 + S", V
  V = Empty: V = "7" + "12": Show """7"" + ""12""", V
  V = Empty: V = "10" > "9": Show """10"" > ""9""", V
  V = Empty: V = S2 > S: Show "S2 > S", V
  V = Empty: V = I & S: Show "I & S", V
  V = Empty: V = S & I + S: Show "S & I + S", V
  W = "12"
  V = Empty: V = W + I: Show "W + I", V
  V = Empty: V = W + S: Show "W + S", V
  V = Empty: V = S + W: Show "S + W", V
  V = Empty: V = W > I: Show "W > I", V
  V = Empty: V = W * S: Show "W * S", V
End Sub
