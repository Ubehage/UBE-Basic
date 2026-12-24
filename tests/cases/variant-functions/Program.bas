' String functions, CStr, CLng, Len and array indexes given a Variant (0.0.99), as VB6: without $ a function
' gives a Variant, Null for Null; with $ (Left$) Null is error 94; CStr and CLng of Null are error 94; Len(Null)
' is Null; Hex shows the digits of the Variant's type; an index is read as a whole number.
Option Explicit
Sub Show(ByVal Title As String, V As Variant)
  If IsNull(V) Then
    Console.WriteLine Title & " | Null | err=" & Err.Number
  Else
    Console.WriteLine Title & " | " & TypeName(V) & " [" & V & "] err=" & Err.Number
  End If
  Err.Clear
End Sub
Sub Main()
  On Error Resume Next
  Console.Show
  Dim V, N, R, U
  Dim S As String
  Dim L As Long
  Dim I As Integer
  Dim By As Byte
  N = Null
  V = "Hello"
  R = Left(V, 2): Show "Left(V, 2)", R
  R = Left$(V, 2): Show "Left$(V, 2)", R
  R = Right(V, 3): Show "Right(V, 3)", R
  R = Mid(V, 2, 3): Show "Mid(V, 2, 3)", R
  R = Mid(V, 2): Show "Mid(V, 2)", R
  R = Left(N, 1): Show "Left(Null, 1)", R
  R = 5: R = Left$(N, 1): Show "Left$(Null, 1)", R
  R = Mid(N, 2): Show "Mid(Null, 2)", R
  S = "abcdef": L = 3: V = 2
  R = Mid(S, V, L): Show "Mid(S, V(2), 3)", R
  V = "llo": R = InStr("Hello", V): Show "InStr(Hello, V)", R
  R = InStr(2, "Hello", V): Show "InStr(2, Hello, V)", R
  R = InStr(N, "x"): Show "InStr(Null, x)", R
  R = StrComp(V, "abc"): Show "StrComp(V, abc)", R
  R = StrComp(N, "abc"): Show "StrComp(Null, abc)", R
  V = 3: R = String(V, "x"): Show "String(V(3), x)", R
  V = "ab": R = String(2, V): Show "String(2, V(ab))", R
  R = String(2, N): Show "String(2, Null)", R
  I = -1: V = I: R = Hex(V): Show "Hex(Integer -1)", R
  By = 255: V = By: R = Hex(V): Show "Hex(Byte 255)", R
  V = 255: R = Hex$(V): Show "Hex$(255)", R
  R = Hex(N): Show "Hex(Null)", R
  V = 1.5: R = CStr(V): Show "CStr(1.5)", R
  V = True: R = CStr(V): Show "CStr(True)", R
  R = CStr(N): Show "CStr(Null)", R
  V = "2.5": R = CLng(V): Show "CLng(Str 2.5)", R
  V = 3.5: R = CLng(V): Show "CLng(3.5)", R
  V = 3000000000#: R = CLng(V): Show "CLng(3E9)", R
  R = CLng(N): Show "CLng(Null)", R
  V = "Hello": R = Len(V): Show "Len(V)", R
  R = Len(N): Show "Len(Null)", R
  R = LenB(V): Show "LenB(V)", R
  R = Len(U): Show "Len(Empty)", R
  V = 65: R = ChrW(V): Show "ChrW(V(65))", R
  V = "A": R = AscW(V): Show "AscW(V(A))", R
  S = Left(V & "bc", 2): Console.WriteLine "S = Left(V & bc, 2): " & S
  V = "Hello": L = Len(V) + 1: Console.WriteLine "L = Len(V) + 1: " & L
  Console.WriteLine "WriteLine Mid(V, 2): " & Mid(V, 2)
  Dim Arr(3) As Long
  Arr(2) = 7
  V = 2: Console.WriteLine "Arr(V): " & Arr(V)
  V = 2.5: Console.WriteLine "Arr(V 2.5): " & Arr(V)
  V = "2": Arr(V) = 9: Console.WriteLine "Arr(V Str 2) = 9: " & Arr(2)
  L = 1: L = Arr(N): Console.WriteLine "Arr(Null): err=" & Err.Number & " L=" & L
End Sub
