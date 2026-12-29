Attribute VB_Name = "Module1"
Option Explicit

Private Function MinusOne() As Integer
  MinusOne = -1
End Function

Private Sub Show(ByVal Title As String, V As Variant)
  Dim T As String
  On Error Resume Next
  T = Oct(V)
  If (Err.Number <> 0) Then
    Console.WriteLine Title & " err " & CStr(Err.Number)
  Else
    Console.WriteLine Title & " " & T & " " & CStr(VarType(Oct(V)))
  End If
End Sub

Private Sub ShowDollar(ByVal Title As String, V As Variant)
  Dim T As String
  On Error Resume Next
  T = Oct$(V)
  If (Err.Number <> 0) Then
    Console.WriteLine Title & " err " & CStr(Err.Number)
  Else
    Console.WriteLine Title & " " & T
  End If
End Sub

Sub Main()
  Dim B As Byte
  Dim I As Integer
  Dim L As Long
  Dim T As Boolean
  Dim D As Double
  Dim F As Single
  Dim C As Currency
  Dim S As String
  Dim V As Variant

  Console.Show
  Console.WriteLine "plain " & Oct$(0) & " " & Oct$(7) & " " & Oct$(8) & " " & Oct$(64) & " " & Oct$(511) & " " & Oct(2147483647)
  B = 200: I = -1: L = -1: T = True
  Console.WriteLine "types " & Oct$(B) & " " & Oct$(I) & " " & Oct$(L) & " " & Oct$(T) & " " & Oct$(MinusOne())
  I = -32768: L = -2147483647 - 1
  Console.WriteLine "lowest " & Oct$(I) & " " & Oct$(L)
  D = 2.5
  Console.WriteLine "double " & Oct$(D) & " " & Oct$(D + 1) & " " & Oct$(-D) & " " & Oct$(8.5)
  F = 9.5: C = 10.5
  Console.WriteLine "single currency " & Oct$(F) & " " & Oct$(C)
  On Error Resume Next
  S = "x"
  S = Oct$(1E+20)
  Console.WriteLine "huge " & S & " " & CStr(Err.Number)
  Err.Clear
  D = -3000000000#
  S = "x"
  S = Oct$(D)
  Console.WriteLine "below long " & S & " " & CStr(Err.Number)
  Err.Clear
  D = 3000000000#
  S = "x"
  S = Oct$(D)
  Console.WriteLine "above long " & S & " " & CStr(Err.Number)
  Err.Clear
  On Error GoTo 0
  Show "empty", Empty
  Show "null", Null
  Show "vint", CInt(-1)
  Show "vlong", CLng(-1)
  Show "vbyte", CByte(9)
  Show "vbool", True
  Show "vdouble", 2.5
  Show "vdoubleneg", -2.5
  Show "vbig", 3000000000#
  Show "vcur", CCur(-1)
  Show "vstr", "10"
  Show "vstrneg", "-1"
  Show "vstrbad", "abc"
  Show "vdate", CDate(1)
  ShowDollar "dnull", Null
  ShowDollar "dempty", Empty
  ShowDollar "dint", CInt(-8)
End Sub
