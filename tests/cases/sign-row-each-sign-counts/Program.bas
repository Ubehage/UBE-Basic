Attribute VB_Name = "Program"
Option Explicit
Sub Show(ByVal Title As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine Title & ": err " & Err.Number
  Else
    Console.WriteLine Title & ": " & VarType(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub
Sub Main()
  Dim V As Variant
  Dim S As String
  Dim B As Byte
  Dim W As Variant
  Dim I As Integer
  Dim J As Integer
  Dim L As Long
  Console.Show
  On Error Resume Next
  V = Empty: V = - - "5": Show "- - ""5""", V
  V = Empty: V = - - "abc": Show "- - ""abc""", V
  V = Empty: V = -"5": Show "-""5""", V
  V = Empty: V = +"5": Show "+""5""", V
  V = Empty: V = +"abc": Show "+""abc""", V
  V = Empty: V = + + "abc": Show "+ + ""abc""", V
  V = Empty: V = - + "5": Show "- + ""5""", V
  V = Empty: V = + - "5": Show "+ - ""5""", V
  V = Empty: V = - - - "5": Show "- - - ""5""", V
  V = Empty: V = - - - "abc": Show "- - - ""abc""", V
  V = Empty: V = -True: Show "-True", V
  V = Empty: V = - -True: Show "- -True", V
  V = Empty: V = +True: Show "+True", V
  V = Empty: V = - - - True: Show "- - -True", V
  B = 5
  V = Empty: V = -B: Show "-B", V
  V = Empty: V = - -B: Show "- -B", V
  V = Empty: V = +B: Show "+B", V
  V = Empty: V = - - 1@: Show "- - 1@", V
  V = Empty: V = - - Empty: Show "- - Empty", V
  V = Empty: V = -Empty: Show "-Empty", V
  V = Empty: V = +Empty: Show "+Empty", V
  V = Empty: V = - - #1/1/2000#: Show "- - date", V
  V = Empty: V = -#1/1/2000#: Show "- date", V
  V = Empty: V = +#1/1/2000#: Show "+ date", V
  S = "5"
  V = Empty: V = - - S: Show "- - S", V
  V = Empty: V = +S: Show "+S", V
  W = "5"
  V = Empty: V = - - W: Show "- - W", V
  V = Empty: V = +W: Show "+W", V
  W = "abc"
  V = Empty: V = + + W: Show "+ + W abc", V
  V = Empty: V = - - W: Show "- - W abc", V
  V = Empty: V = - - 5: Show "- - 5", V
  V = Empty: V = -(-"5"): Show "-(-""5"")", V
  V = Empty: V = 2 - - "5": Show "2 - - ""5""", V
  V = Empty: V = 2 * - - "5": Show "2 * - - ""5""", V
  V = Empty: V = "a" & - - "5": Show """a"" & - - ""5""", V
  V = Empty: V = - - "5" & "a": Show "- - ""5"" & ""a""", V
  V = Empty: V = - - 2 ^ 2: Show "- - 2 ^ 2", V
  V = Empty: V = -2 ^ 2: Show "-2 ^ 2", V
  V = Empty: V = + "5" & "a": Show "+ ""5"" & ""a""", V
  V = Empty: V = + "5" + "a": Show "+ ""5"" + ""a""", V
  I = -32768
  V = Empty: V = -I: Show "-I", V
  V = Empty: V = - -I: Show "- -I", V
  V = Empty: V = - - -I: Show "- - -I", V
  V = Empty: V = I * -1: Show "I * -1", V
  V = Empty: V = I \ -1: Show "I \ -1", V
  V = Empty: V = 0 - I: Show "0 - I", V
  V = Empty: V = Abs(I): Show "Abs(I)", V
  V = Empty: V = -(I): Show "-(I)", V
  J = 5: J = -I: Show "J = -I, J", J
  I = -32768: I = -I: Show "I = -I, I", I
  I = -32768
  J = 5: J = -I + 0: Show "J = -I + 0", J
  V = Empty: V = -&H8000: Show "-&H8000", V
  V = Empty: V = - - &H8000: Show "- - &H8000", V
  V = Empty: V = -(&H8000): Show "-(&H8000)", V
  V = Empty: V = -&H8000 + 0: Show "-&H8000 + 0", V
  V = Empty: V = -&H8000&: Show "-&H8000&", V
  V = Empty: V = -&H80000000: Show "-&H80000000", V
  V = Empty: V = - -32768: Show "- -32768", V
  L = -2147483647 - 1
  V = Empty: V = -L: Show "-L", V
  L = 5: L = -2147483647 - 1: L = -L: Show "L = -L, L", L
  W = CInt(-32768)
  V = Empty: V = -W: Show "-W (Variant Integer)", V
  W = -2147483647 - 1
  V = Empty: V = -W: Show "-W (Variant Long)", V
End Sub
