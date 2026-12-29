Option Explicit
Const K1 = Not Not 2.5
Const K2 = Not Not "5"
Const K3 = Not Not True
Const K4 = Not Not Not 2.5
Const K5 = Not (Not 2.5)
Sub Show(ByVal Title As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine Title & ": err " & Err.Number
  ElseIf IsNull(V) Then
    Console.WriteLine Title & ": " & VarType(V) & " Null"
  Else
    Console.WriteLine Title & ": " & VarType(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub
Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim S As String
  Dim B As Byte
  Dim I As Integer
  Dim L As Long
  Dim C As Currency
  Dim D As Date
  Dim F As Double
  Dim G As Single
  Dim T As Boolean
  Console.Show
  On Error Resume Next
  V = Empty: V = Not Not "5": Show "Not Not ""5""", V
  V = Empty: V = Not (Not "5"): Show "Not (Not ""5"")", V
  V = Empty: V = Not "5": Show "Not ""5""", V
  V = Empty: V = Not Not Not "5": Show "Not Not Not ""5""", V
  V = Empty: V = Not Not Not Not "5": Show "Not x4 ""5""", V
  V = Empty: V = Not Not Not Not Not "5": Show "Not x5 ""5""", V
  V = Empty: V = Not Not "abc": Show "Not Not ""abc""", V
  V = Empty: V = Not Not 2.5: Show "Not Not 2.5", V
  V = Empty: V = Not 2.5: Show "Not 2.5", V
  V = Empty: V = Not Not Not 2.5: Show "Not Not Not 2.5", V
  V = Empty: V = Not Not 3.5: Show "Not Not 3.5", V
  V = Empty: V = Not Not True: Show "Not Not True", V
  V = Empty: V = Not Not False: Show "Not Not False", V
  T = True
  V = Empty: V = Not Not T: Show "Not Not T", V
  B = 5
  V = Empty: V = Not Not B: Show "Not Not B", V
  I = 5
  V = Empty: V = Not Not I: Show "Not Not I", V
  L = 5
  V = Empty: V = Not Not L: Show "Not Not L", V
  C = 2.5
  V = Empty: V = Not Not C: Show "Not Not C 2.5", V
  V = Empty: V = Not C: Show "Not C 2.5", V
  C = 922337203685477@
  V = Empty: V = Not Not C: Show "Not Not C big", V
  D = #1/1/2000#
  V = Empty: V = Not Not D: Show "Not Not D", V
  V = Empty: V = Not D: Show "Not D", V
  F = 2.5
  V = Empty: V = Not Not F: Show "Not Not F", V
  F = 3000000000#
  V = Empty: V = Not Not F: Show "Not Not F 3e9", V
  G = 2.5
  V = Empty: V = Not Not G: Show "Not Not G", V
  V = Empty: V = Not Not Empty: Show "Not Not Empty", V
  V = Empty: V = Not Empty: Show "Not Empty", V
  V = Empty: V = Not Not Null: Show "Not Not Null", V
  W = "5"
  V = Empty: V = Not Not W: Show "Not Not W ""5""", V
  W = 2.5
  V = Empty: V = Not Not W: Show "Not Not W 2.5", V
  W = Empty
  V = Empty: V = Not Not W: Show "Not Not W Empty", V
  W = Null
  V = Empty: V = Not Not W: Show "Not Not W Null", V
  W = True
  V = Empty: V = Not Not W: Show "Not Not W True", V
  W = CByte(5)
  V = Empty: V = Not Not W: Show "Not Not W Byte", V
  S = "5"
  V = Empty: V = Not Not S: Show "Not Not S", V
  V = Empty: V = Not Not 5: Show "Not Not 5", V
  V = Empty: V = Not Not 40000: Show "Not Not 40000", V
  V = Empty: V = 1 + Not Not "5": Show "1 + Not Not ""5""", V
  V = Empty: V = Not Not "5" & "a": Show "Not Not ""5"" & ""a""", V
  V = Empty: V = Not Not 1 = 1: Show "Not Not 1 = 1", V
  V = K1: Show "K1 Const Not Not 2.5", V
  V = K2: Show "K2 Const Not Not ""5""", V
  V = K3: Show "K3 Const Not Not True", V
  V = K4: Show "K4 Const Not x3 2.5", V
  V = K5: Show "K5 Const Not (Not 2.5)", V
#If (Not Not 2.5) = 2 Then
  Console.WriteLine "#If Not Not 2.5 = 2"
#ElseIf (Not Not 2.5) = 2.5 Then
  Console.WriteLine "#If Not Not 2.5 = 2.5"
#Else
  Console.WriteLine "#If Not Not 2.5 other"
#End If
#If (Not Not "5") = "05" Then
  Console.WriteLine "#If Not Not ""5"" = ""05"" (number)"
#End If
End Sub
