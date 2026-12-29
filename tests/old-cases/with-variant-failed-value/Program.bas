' A With on a Variant whose value fails: the dots inside are error 91, through one name and more (VB6, measured
' 2026-12-15; UBE gave 424, the Empty its place holds, until 0.0.191).
Option Explicit
Sub Main()
  Console.Show
  On Error Resume Next
  Dim V As Variant, W As Variant
  Dim A(1) As Variant
  Dim T As Thing
  Set T = New Thing
  V = Array(T)
  With V(5)
    Console.WriteLine "element " & CStr(Err.Number)
    Err.Clear
    .X = 14
    Console.WriteLine "store " & CStr(Err.Number)
    Err.Clear
    .Inner.X = 14
    Console.WriteLine "chain " & CStr(Err.Number)
    Err.Clear
    Console.WriteLine "read " & CStr(.X)
    Console.WriteLine "after read " & CStr(Err.Number)
    Err.Clear
  End With
  With A(Five())
    Console.WriteLine "array " & CStr(Err.Number)
    Err.Clear
    .X = 14
    Console.WriteLine "store " & CStr(Err.Number)
    Err.Clear
    .Inner.X = 14
    Console.WriteLine "chain " & CStr(Err.Number)
    Err.Clear
  End With
  W = 3
  With W(0)
    Console.WriteLine "number " & CStr(Err.Number)
    Err.Clear
    .X = 14
    Console.WriteLine "store " & CStr(Err.Number)
    Err.Clear
  End With
  With Fails()
    Console.WriteLine "function " & CStr(Err.Number)
    Err.Clear
    .X = 14
    Console.WriteLine "store " & CStr(Err.Number)
    Err.Clear
    .Inner.X = 14
    Console.WriteLine "chain " & CStr(Err.Number)
    Err.Clear
  End With
  T.Inner = Array(T)
  With T.Inner(0)
    Console.WriteLine "field " & CStr(Err.Number)
    Err.Clear
    .Inner.X = 5
    Console.WriteLine "chain " & CStr(Err.Number)
    Err.Clear
  End With
End Sub

Function Five() As Long
  Five = 5
End Function

Function Fails() As Variant
  Err.Raise 5
End Function
