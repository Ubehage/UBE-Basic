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
  Dim S As String, P As String, I As Integer, L As Long, D As Double, C As Currency, T As Boolean, Dt As Date
  Dim LL As LongLong, W As Long128, V As Variant
  On Error Resume Next
  S = "12": P = "2.5"
  I = 3: L = 3: D = 2.25: C = 3: T = True: Dt = #1/2/2000#: LL = 3: W = 3
  V = Empty: V = S \ I: Show "S \ I", V
  V = Empty: V = L \ S: Show "L \ S", V
  V = Empty: V = S Mod I: Show "S Mod I", V
  V = Empty: V = I Mod S: Show "I Mod S", V
  V = Empty: V = S And I: Show "S And I", V
  V = Empty: V = S Or L: Show "S Or L", V
  V = Empty: V = S Xor I: Show "S Xor I", V
  V = Empty: V = I Xor S: Show "I Xor S", V
  V = Empty: V = S Eqv I: Show "S Eqv I", V
  V = Empty: V = I Eqv S: Show "I Eqv S", V
  V = Empty: V = S Imp I: Show "S Imp I", V
  V = Empty: V = I Imp S: Show "I Imp S", V
  V = Empty: V = Not S: Show "Not S", V
  V = Empty: V = Not "0": Show "Not ""0""", V
  V = Empty: V = S \ D: Show "S \ D", V
  V = Empty: V = S Mod D: Show "S Mod D", V
  V = Empty: V = S \ C: Show "S \ C", V
  V = Empty: V = S Mod C: Show "S Mod C", V
  V = Empty: V = S And C: Show "S And C", V
  V = Empty: V = S And T: Show "S And T", V
  V = Empty: V = T Or S: Show "T Or S", V
  V = Empty: V = "5" Or True: Show """5"" Or True", V
  V = Empty: V = S Mod T: Show "S Mod T", V
  V = Empty: V = S \ Dt: Show "S \ Dt", V
  V = Empty: V = S Mod Dt: Show "S Mod Dt", V
  V = Empty: V = S And Dt: Show "S And Dt", V
  V = Empty: V = Dt \ S: Show "Dt \ S", V
  V = Empty: V = Dt And S: Show "Dt And S", V
  V = Empty: V = S \ LL: Show "S \ LL", V
  V = Empty: V = S \ W: Show "S \ W", V
  V = Empty: V = P \ I: Show "P \ I", V
  V = Empty: V = "3.5" \ 1: Show """3.5"" \ 1", V
  V = Empty: V = "2.5" And 7: Show """2.5"" And 7", V
  V = Empty: V = Not P: Show "Not P", V
  V = Empty: V = "30000000000" \ 3: Show """30000000000"" \ 3", V
  V = Empty: V = "30000000000" And -1: Show """30000000000"" And -1", V
  V = Empty: V = "1e30" \ 3: Show """1e30"" \ 3", V
  V = Empty: V = Not "True": Show "Not ""True""", V
  V = Empty: V = "12" \ "0": Show """12"" \ ""0""", V
End Sub
