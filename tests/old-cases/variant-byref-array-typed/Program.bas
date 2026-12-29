' Typed arrays passed themselves to ByRef Variant parameters (0.0.181): a fixed array cannot be grown, erased
' or replaced (10, 458 for a String); a dynamic one is erased, replaced (only by an array of its own type:
' 458 otherwise) and dimensioned again; values converted to the array's type on the way in (13, 9 as in VB6);
' a record's and a module's arrays; a copy made inside; the parameter passed on. VB6's output, measured
' 2026-12-15, except line 4: a fixed array given a new array is error 10 and is kept (owner, 2026-12-15; VB6
' copies it in).
Option Explicit

Private Type Holder
  Arr() As Long
  Fixed(1 To 2) As String
End Type

Dim ModArr(2) As Integer

Sub Main()
  Dim A(1 To 3) As Long
  Dim D() As Long
  Dim S(1) As String
  Dim M(1, 1) As Long
  Dim O(1) As Object
  Dim H As Holder
  Dim X(1) As Variant
  Dim V As Variant

  Console.Show
  On Error Resume Next
  'A fixed array.
  GrowIt A
  Console.WriteLine "1 " & Err.Number & " " & UBound(A)
  Err.Clear
  EraseIt A
  Console.WriteLine "2 " & Err.Number & " " & A(2)
  Err.Clear
  A(2) = 5
  ReplaceIt A
  Console.WriteLine "3 " & Err.Number & " " & A(2)
  Err.Clear
  ReplaceArray A
  Console.WriteLine "4 " & Err.Number & " " & A(2)
  Err.Clear
  'A dynamic array.
  ReDim D(1 To 2)
  D(1) = 4
  EraseIt D
  Console.WriteLine "5 " & Err.Number & " " & UBound(D)
  Err.Clear
  ReDim D(1 To 2)
  D(1) = 4
  ReplaceArray D
  Console.WriteLine "6 " & Err.Number & " " & UBound(D) & " " & D(1)
  Err.Clear
  ReDim D(1 To 2)
  ReplaceLongs D
  Console.WriteLine "7 " & Err.Number & " " & UBound(D)
  Err.Clear
  ReDim D(1 To 2)
  Fresh D
  Console.WriteLine "8 " & Err.Number & " " & LBound(D) & " " & UBound(D)
  Err.Clear
  Erase D
  Fresh D
  Console.WriteLine "9 " & Err.Number & " " & UBound(D)
  Err.Clear
  ReDim D(1 To 2)
  Whatis D
  'Conversions through the parameter.
  S(0) = "a"
  Store S, 1, 12
  Console.WriteLine "10 [" & S(1) & "] " & Err.Number
  Err.Clear
  ReDim D(1)
  Store D, 1, "x"
  Console.WriteLine "11 " & D(1) & " " & Err.Number
  Err.Clear
  Store D, 1, "7"
  Console.WriteLine "12 " & D(1) & " " & Err.Number
  Err.Clear
  Store D, 5, 1
  Console.WriteLine "13 " & Err.Number
  Err.Clear
  M(1, 1) = 3
  Two M
  Console.WriteLine "14 " & M(1, 0) & " " & Err.Number
  Err.Clear
  SetIt O
  Console.WriteLine "15 " & TypeName(O(1)) & " " & Err.Number
  Err.Clear
  'A record's arrays and a module's array.
  ReDim H.Arr(1)
  Store H.Arr, 1, 9
  GrowIt H.Arr
  Console.WriteLine "16 " & H.Arr(1) & " " & UBound(H.Arr) & " " & Err.Number
  Err.Clear
  Store H.Fixed, 2, "f"
  Console.WriteLine "17 [" & H.Fixed(2) & "] " & Err.Number
  Err.Clear
  Store ModArr, 2, 6
  Console.WriteLine "18 " & ModArr(2) & " " & Err.Number
  Err.Clear
  'A copy made inside does not reach the caller.
  Copy A
  Console.WriteLine "19 " & A(1)
  'A Variant array element passed on.
  X(1) = A
  GrowIt X(1)
  Console.WriteLine "20 " & UBound(X(1)) & " " & Err.Number
  Err.Clear
  V = A
  Passes V
  Console.WriteLine "21 " & V(3) & " " & Err.Number
  Err.Clear
  Passes A
  Console.WriteLine "22 " & A(3) & " " & Err.Number
  Err.Clear
  ReDim D(1 To 2)
  PassesGrow D
  Console.WriteLine "23 " & UBound(D) & " " & Err.Number
  Err.Clear
  ReDim D(1 To 2)
  Typed D
  Console.WriteLine "24 " & UBound(D) & " " & Err.Number
  Err.Clear
End Sub

Sub GrowIt(P As Variant)
  ReDim Preserve P(1 To 6)
End Sub

Sub EraseIt(P As Variant)
  Erase P
End Sub

Sub ReplaceIt(P As Variant)
  P = "done"
End Sub

Sub ReplaceArray(P As Variant)
  Dim T(1 To 5) As Long
  T(1) = 8
  P = T
End Sub

Sub ReplaceLongs(P As Variant)
  Dim T(1 To 5) As Integer
  P = T
End Sub

Sub Fresh(P As Variant)
  ReDim P(4)
End Sub

Sub Whatis(P As Variant)
  Console.WriteLine "W " & VarType(P) & " " & TypeName(P) & " " & IsArray(P)
End Sub

Sub Store(P As Variant, ByVal I As Long, ByVal Value As Variant)
  P(I) = Value
End Sub

Sub Two(P As Variant)
  P(1, 0) = P(1, 1)
End Sub

Sub SetIt(P As Variant)
  Set P(1) = New Thing
End Sub

Sub Copy(P As Variant)
  Dim W As Variant
  W = P
  W(1) = 99
End Sub

Sub Passes(P As Variant)
  Store P, 3, 31
End Sub

Sub PassesGrow(P As Variant)
  GrowIt P
End Sub

Sub Typed(P As Variant)
  Dim L() As Long
  L = P
  ReDim L(9)
End Sub
