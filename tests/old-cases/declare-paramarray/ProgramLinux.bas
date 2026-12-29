Attribute VB_Name = "Program"
'A ParamArray in a Declare on Linux (0.0.275): each extra argument goes as its value, whole numbers in the integer
'registers, Doubles in the floating-point registers, the rest on the stack in order. snprintf shows what arrived
'(12 whole numbers and 12 Doubles mixed: both kinds of register run out); llabs and pow take fixed arguments
'through one; memmove shows that a Long128 and a String go as addresses; a Currency or a Decimal goes as a Double
'(0.0.277).
Option Explicit

Private Declare Function Printed Lib "libc.so.6" Alias "snprintf" (ByRef Buffer As Byte, ByVal Room As LongPtr, ByRef Form As Byte, ParamArray Args()) As Long
Private Declare Function AbsAny Lib "libc.so.6" Alias "llabs" (ParamArray Args()) As LongLong
Private Declare Function PowerAny Lib "libm.so.6" Alias "pow" (ParamArray Args()) As Double
Private Declare Function ProcessAny Lib "libc.so.6" Alias "getpid" (ParamArray Args()) As Long
Private Declare Sub CopyAny Lib "libc.so.6" Alias "memmove" (ParamArray Args())

Private Buffer(299) As Byte
Private Form() As Byte

'Makes Form the text S, ended by a 0.
Private Sub SetForm(ByVal S As String)
  Dim Index As Long

  ReDim Form(Len(S))
  For Index = 1 To Len(S)
    Form(Index - 1) = Asc(Mid$(S, Index, 1))
  Next Index
  Form(Len(S)) = 0
End Sub

'Shows what snprintf wrote (Written bytes of Buffer).
Private Sub Show(ByVal Written As Long)
  Dim Index As Long
  Dim S As String

  For Index = 0 To (Written - 1)
    S = S & Chr$(Buffer(Index))
  Next Index
  Console.WriteLine S
End Sub

'Shows the error a call gave and the value its target kept.
Private Sub ShowFailed(ByVal Title As String, ByVal Kept As Long)
  Console.WriteLine Title & ": err " & CStr(Err.Number) & ", kept " & CStr(Kept)
  Err.Clear
End Sub

Sub Main()
  Dim N As Long
  Dim Big As LongLong
  Dim V As Variant
  Dim W As Variant
  Dim E As Variant
  Dim A(2) As Long
  Dim L As Long128
  Dim Got As Long128
  Dim D As Variant
  Dim C As Currency

  Console.Show
  On Error Resume Next
  SetForm "%d %d %d"
  Show Printed(Buffer(0), 300, Form(0), 1, -2, 3)
  Big = 9223372036854775807
  SetForm "%lld %lld"
  Show Printed(Buffer(0), 300, Form(0), Big, -Big)
  SetForm "%.2f %.3f"
  Show Printed(Buffer(0), 300, Form(0), 1.5, -2.25)
  SetForm "%c%c"
  Show Printed(Buffer(0), 300, Form(0), 97, 98)
  SetForm "%d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f"
  Show Printed(Buffer(0), 300, Form(0), 1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5, 5.5, 6, 6.5, 7, 7.5, 8, 8.5, 9, 9.5, 10, 10.5, 11, 11.5, 12, 12.5)
  SetForm "%d %d %d %.1f %.1f %.1f"
  Show Printed(Buffer(0), 300, Form(0), True, CByte(200), CInt(-7), CCur(1.5), CSng(0.5), #1/2/2000#)
  V = 42
  W = 2.5
  SetForm "%d %.2f %d %lld"
  Show Printed(Buffer(0), 300, Form(0), V, W, E, Nothing)
  SetForm "none"
  Show Printed(Buffer(0), 300, Form(0))
  V = Null
  N = 77
  SetForm "%d"
  N = Printed(Buffer(0), 300, Form(0), V)
  ShowFailed "Null", N
  N = Printed(Buffer(0), 300, Form(0), A)
  ShowFailed "array", N
  N = AbsAny(1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, _
    1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1)
  ShowFailed "129 arguments", N
  Console.WriteLine "llabs " & CStr(AbsAny(-21))
  Console.WriteLine "pow " & CStr(PowerAny(2#, 10#))
  Console.WriteLine "pid " & CStr(ProcessAny() > 0)
  L = 1
  L = ((((L * 4294967296) * 4294967296) * 1000) + 7)
  CopyAny VarPtr(Got), L, 16
  Console.WriteLine "Long128 " & CStr(Got)
  D = CDec("1234567890.123456789")
  V = CCur(-0.0001)
  SetForm "%.6f %.4f %.1f"
  Show Printed(Buffer(0), 300, Form(0), D, V, CDec(2.5))
  Console.WriteLine "kept " & CStr(D) & " " & TypeName(D) & ", " & CStr(V) & " " & TypeName(V)
  Got = 0
  CopyAny VarPtr(Got), "AB", 4
  Console.WriteLine "String " & CStr(Got)
  C = 2.25
  SetForm "%.2f"
  Show Printed(Buffer(0), 300, Form(0), C)
  Console.WriteLine "kept " & CStr(C) & " " & TypeName(C)
  Err.Number = 5
  SetForm "%.1f"
  Show Printed(Buffer(0), 300, Form(0), CCur(0.5))
  Console.WriteLine "err kept " & CStr(Err.Number)
  Err.Clear
  Console.WriteLine "err " & CStr(Err.Number)
End Sub
