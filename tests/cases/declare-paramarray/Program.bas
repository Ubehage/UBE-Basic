Attribute VB_Name = "Program"
'A ParamArray in a Declare (0.0.275, the owner's choice of 2026-12-19): each extra argument goes as its value, the
'way C functions with a variable number of arguments take them; a Currency or a Decimal as a Double (0.0.277). _snwprintf shows what arrived; MulDiv and pow take
'fixed arguments through one; RtlMoveMemory shows that a Long128 and a String go as addresses;
'VariantCopy gives a Variant through one.
Option Explicit

Private Declare Function Printed Lib "msvcrt" Alias "_snwprintf" (ByVal Buffer As String, ByVal Room As LongPtr, ByVal Form As String, ParamArray Args()) As Long
Private Declare Function MulDivAny Lib "kernel32" Alias "MulDiv" (ParamArray Args()) As Long
Private Declare Function PowerAny Lib "msvcrt" Alias "pow" (ParamArray Args()) As Double
Private Declare Function TicksAny Lib "kernel32" Alias "GetTickCount" (ParamArray Args()) As Long
Private Declare Sub CopyAny Lib "kernel32" Alias "RtlMoveMemory" (ParamArray Args())
Private Declare Function CopiedAny Lib "oleaut32" Alias "VariantCopy" (ParamArray Args()) As Variant

Private Buffer As String

'Shows what _snwprintf wrote (Written characters of Buffer).
Private Sub Show(ByVal Written As Long)
  Console.WriteLine Left$(Buffer, Written)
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
  Buffer = Space$(300)
  Show Printed(Buffer, 300, "%d %d %d", 1, -2, 3)
  Big = 9223372036854775807
  Show Printed(Buffer, 300, "%lld %lld", Big, -Big)
  Show Printed(Buffer, 300, "%.2f %.3f", 1.5, -2.25)
  Show Printed(Buffer, 300, "%s+%s", "abc", "de")
  Show Printed(Buffer, 300, "%d %.1f %d %.1f %d %.1f %d %.1f %d %.1f %d %.1f", 1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5, 5.5, 6, 6.5)
  Show Printed(Buffer, 300, "%d %d %d %.1f %.1f %.1f", True, CByte(200), CInt(-7), CCur(1.5), CSng(0.5), #1/2/2000#)
  V = 42
  W = 2.5
  Show Printed(Buffer, 300, "%d %.2f %d %lld", V, W, E, Nothing)
  Show Printed(Buffer, 300, "none")
  V = Null
  N = 77
  N = Printed(Buffer, 300, "%d", V)
  ShowFailed "Null", N
  N = Printed(Buffer, 300, "%d", A)
  ShowFailed "array", N
  N = MulDivAny(1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, _
    1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1)
  ShowFailed "129 arguments", N
  Console.WriteLine "MulDiv " & CStr(MulDivAny(6, 7, 2))
  Console.WriteLine "pow " & CStr(PowerAny(2#, 10#))
  Console.WriteLine "ticks " & CStr(TicksAny() > 0)
  L = 1
  L = ((((L * 4294967296) * 4294967296) * 1000) + 7)
  CopyAny VarPtr(Got), L, 16
  Console.WriteLine "Long128 " & CStr(Got)
  D = CDec("1234567890.123456789")
  V = CCur(-0.0001)
  Show Printed(Buffer, 300, "%.6f %.4f %.1f", D, V, CDec(2.5))
  Console.WriteLine "kept " & CStr(D) & " " & TypeName(D) & ", " & CStr(V) & " " & TypeName(V)
  Got = 0
  CopyAny VarPtr(Got), "AB", 4
  Console.WriteLine "String " & CStr(Got)
  W = 5
  Console.WriteLine "VariantCopy " & CStr(CopiedAny(VarPtr(W))) & " " & TypeName(CopiedAny(VarPtr(W)))
  C = 2.25
  Show Printed(Buffer, 300, "%.2f", C)
  Console.WriteLine "kept " & CStr(C) & " " & TypeName(C)
  Err.Number = 5
  Show Printed(Buffer, 300, "%.1f", CCur(0.5))
  Console.WriteLine "err kept " & CStr(Err.Number)
  Err.Clear
  Console.WriteLine "err " & CStr(Err.Number)
End Sub
