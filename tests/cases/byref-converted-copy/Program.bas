Attribute VB_Name = "Program"
Option Explicit

Const KS As String = "12"
Const KL As Long = 7
Dim Calls As Long

'Shows a ByRef String and writes into it (the copy).
Sub SStr(S As String)
  Calls = Calls + 1
  Console.WriteLine "str [" & S & "]"
  S = "w"
End Sub

'Shows a ByRef Integer and writes into it.
Sub SInt(N As Integer)
  Calls = Calls + 1
  Console.WriteLine "int " & CStr(N)
  N = 9
End Sub

'Shows a ByRef Long and writes into it.
Sub SLng(N As Long)
  Calls = Calls + 1
  Console.WriteLine "lng " & CStr(N)
  N = 9
End Sub

'Shows a ByRef Double.
Sub SDbl(D As Double)
  Console.WriteLine "dbl " & CStr(D)
  D = 9
End Sub

'Shows a ByRef Currency.
Sub SCur(C As Currency)
  Console.WriteLine "cur " & CStr(C)
End Sub

'Shows a ByRef Date as its number.
Sub SDat(D As Date)
  Console.WriteLine "dat " & CStr(CDbl(D))
End Sub

'Shows a ByRef Boolean.
Sub SBool(B As Boolean)
  Console.WriteLine "bool " & CStr(B)
End Sub

'Shows a ByRef Byte.
Sub SByte(B As Byte)
  Calls = Calls + 1
  Console.WriteLine "byte " & CStr(B)
End Sub

'Raises error 5.
Sub Boom(S As String)
  Calls = Calls + 1
  S = "changed"
  Err.Raise 5
End Sub

'A Long.
Function FL() As Long
  FL = 41
End Function

'A String.
Function FS() As String
  FS = "33"
End Function

'A Variant that holds a String.
Function FV() As Variant
  FV = "8"
End Function

'A value that is no variable, for a ByRef parameter of the other kind (String or number), goes as a copy converted
'to the parameter's type; the callee's writes go to the copy.
Sub Main()
  Dim L As Long, S As String, V As Variant
  Console.Show
  L = 41: S = "17": V = "5"
  SStr 42
  SStr KL
  SStr L + 1
  SStr FL()
  SStr (L)
  SStr 2.5
  SStr True
  SStr 1.5@
  SStr Empty
  Console.WriteLine "L " & CStr(L)
  SInt "5"
  SInt KS
  SInt FS()
  SInt (S)
  SInt S & "1"
  SInt True
  Console.WriteLine "S " & S
  SLng "7"
  SLng Empty
  SLng (V)
  SLng V & "1"
  SLng FV()
  SStr FV
  SDbl "7"
  SDbl "2.5"
  SCur "1.25"
  SDat "2020-01-02"
  SBool "True"
  SBool "0"
  SByte "200"
  On Error Resume Next
  Calls = 0
  SInt "40000"
  Console.WriteLine "overflow " & CStr(Err.Number) & " calls " & CStr(Calls)
  Err.Clear
  SByte 300
  Console.WriteLine "byte overflow " & CStr(Err.Number) & " calls " & CStr(Calls)
  Err.Clear
  SLng "abc"
  Console.WriteLine "mismatch " & CStr(Err.Number) & " calls " & CStr(Calls)
  Err.Clear
  Boom 42
  Console.WriteLine "boom " & CStr(Err.Number) & " calls " & CStr(Calls)
End Sub
