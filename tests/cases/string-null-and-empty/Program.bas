Attribute VB_Name = "Program"
Option Explicit

Private Type R
  M As String
End Type

'Gives "".
Function FE() As String
  FE = ""
End Function

'Gives a String never set.
Function FN() As String
End Function

'Whether a String is the null String (vbNullString, never set) or a text (also an empty one).
Function Kind(S As String) As String
  If (StrPtr(S) = 0) Then Kind = "null" Else Kind = "text"
End Function

'Shows the kind of a String passed ByRef.
Sub ShowRef(ByVal What As String, S As String)
  Console.WriteLine What & " " & Kind(S)
End Sub

'Shows the kind of a String passed ByVal (its copy).
Sub Show(ByVal What As String, ByVal S As String)
  Console.WriteLine What & " " & Kind(S)
End Sub

'"" and vbNullString differ as in VB6: a String never set, vbNullString and a copy of one are null (StrPtr 0), ""
'and what an operation makes are an empty text; both read the same everywhere else.
Sub Main()
  Dim S As String, T As String, A As String, B As String, V As Variant, X As R, Arr(1) As String, D() As String
  Console.Show
  ShowRef "never set", S
  S = ""
  ShowRef "S = """"", S
  S = vbNullString
  ShowRef "S = vbNullString", S
  S = S & ""
  ShowRef "null & """"", S
  S = vbNullString: T = vbNullString
  S = S & T
  ShowRef "null & null", S
  A = "": B = ""
  S = A & B
  ShowRef "empty & empty", S
  S = vbNullString: T = S
  ShowRef "T = null S", T
  S = "": T = S
  ShowRef "T = empty S", T
  S = Left$("abc", 0): ShowRef "Left$ 0", S
  S = Left$(vbNullString, 0): ShowRef "Left$ null 0", S
  S = Mid$("abc", 4): ShowRef "Mid$ 4", S
  S = Mid$("abc", 5): ShowRef "Mid$ 5", S
  S = Mid$("abc", 2, 0): ShowRef "Mid$ 2 0", S
  S = Right$("abc", 0): ShowRef "Right$ 0", S
  S = Trim$("  "): ShowRef "Trim$ spaces", S
  S = Trim$(vbNullString): ShowRef "Trim$ null", S
  S = Replace("a", "a", ""): ShowRef "Replace to empty", S
  S = Replace("abc", "a", "x", 5): ShowRef "Replace start 5", S
  S = Replace(vbNullString, "a", "x"): ShowRef "Replace null", S
  S = UCase$(""): ShowRef "UCase$ empty", S
  S = UCase$(vbNullString): ShowRef "UCase$ null", S
  S = String$(0, "a"): ShowRef "String$ 0", S
  S = Space$(0): ShowRef "Space$ 0", S
  S = CStr(""): ShowRef "CStr empty", S
  S = FE(): ShowRef "Function """"", S
  S = FN(): ShowRef "Function never set", S
  ShowRef "member never set", X.M
  X.M = "": ShowRef "member """"", X.M
  ShowRef "element never set", Arr(0)
  Arr(0) = "": ShowRef "element """"", Arr(0)
  Erase Arr: ShowRef "element after Erase", Arr(0)
  ReDim D(1): ShowRef "ReDim element", D(0)
  D(0) = "": ReDim Preserve D(2): ShowRef "ReDim Preserve """"", D(0)
  V = "": S = V: ShowRef "S = V empty", S
  V = vbNullString: S = V: ShowRef "S = V null", S
  Show "CStr(V null)", CStr(V)
  S = Join(Split("", ",")): ShowRef "Join of Split empty", S
  S = StrConv(vbNullString, vbUnicode): ShowRef "StrConv null", S
  Show "ByVal """"", ""
  Show "ByVal vbNullString", vbNullString
  S = vbNullString: T = ""
  Console.WriteLine "eq " & CStr(S = T) & " " & CStr(S = "") & " " & CStr(T = vbNullString) & " len " & CStr(Len(S)) & CStr(Len(T)) & " lenb " & _
    CStr(LenB(S)) & CStr(LenB(T)) & " strcomp " & CStr(StrComp(S, T)) & " instr " & CStr(InStr(S, T)) & CStr(InStr(T, S)) & CStr(InStr(1, "abc", S))
  V = vbNullString
  Console.WriteLine "V null vartype " & CStr(VarType(V)) & " len " & CStr(Len(V)) & " eq " & CStr(V = "")
  V = S & T
  Console.WriteLine "V = null & empty " & CStr(VarType(V))
  Console.WriteLine "[" & S & "][" & T & "]"
End Sub
