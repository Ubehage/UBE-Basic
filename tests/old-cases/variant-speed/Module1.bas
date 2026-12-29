Attribute VB_Name = "Module1"
'Variant arithmetic with two Longs (+ - * And Or Xor) and Len of a String Variant: the results and their types
'at the edges of a Long (a result that does not fit takes a larger type), then a speed part that times them.
Option Explicit

#If Win64 Then
Private Declare Function GetTickCount Lib "kernel32" () As Long
#Else
'Linux: the milliseconds of the monotonic clock, as GetTickCount gives them on Windows (GetTickCount at the end).
Private Type TickSpec
  Seconds As LongLong
  Nanoseconds As LongLong
End Type
Private Declare Function ClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, T As TickSpec) As Long
#End If

'Writes a Variant's VarType and value.
Private Sub Show(ByVal Name As String, Value As Variant)
  Console.WriteLine Name & ": " & CStr(VarType(Value)) & " " & CStr(Value)
End Sub

Sub Main()
  Dim A As Variant
  Dim B As Variant
  Dim V As Variant
  Dim W As Variant
  Dim T As Variant
  Dim I As Long
  Dim Check As Long
  Dim Ticks As Long

  Console.Show
  A = 2147483600
  B = 47&
  Show "max", A + B
  Show "min", (-A - B) - 1&
  Show "minus", B - A
  Show "times", B * 45691140
  Show "and", A And B
  Show "or", A Or (-B)
  Show "xor", A Xor B
  B = -47&
  Show "negative and", B And 255&
  T = "abcdef"
  Show "len", Len(T)
  T = ""
  Show "len empty", Len(T)
  T = 12345&
  Show "len long", Len(T)
  B = 47
  Show "integer", A + B
  Show "bool", B + True
  Check = 0
  Ticks = GetTickCount()
  V = 5&
  T = "abcdef"
  For I = 1 To 3000000
    W = V + I
    W = (W - V) * 3&
    W = ((W And 1048575) Or 1&) Xor 2&
    Check = ((Check + Len(T) + W) And 1048575)
  Next I
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 450) Then
    Console.WriteLine "fast: " & CStr(Check)
  Else
    Console.WriteLine "slow: " & CStr(Check) & " in " & CStr(Ticks) & " ms"
  End If
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
