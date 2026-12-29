Attribute VB_Name = "Program"
Option Explicit

Const K = vbNullString
Const K2 As String = vbNullString
Const K3 = vbNullString & ""
Const K4 = ""
Const KK = K
Const K5 = (vbNullString)
Const K8 As String = (vbNullString)

'Writes whether a String is the null String (StrPtr 0) or an empty text.
Sub ShowRef(ByVal What As String, S As String)
  If (StrPtr(S) = 0) Then Console.WriteLine What & " null" Else Console.WriteLine What & " text"
End Sub

'Optional String parameters whose defaults are vbNullString and a constant made from it.
Sub Defaults(Optional ByVal T As String = vbNullString, Optional U As String = K)
  ShowRef "Optional = vbNullString", T
  ShowRef "Optional = K", U
End Sub

'Which constants and built-in functions give the null String and which an empty text, line for line as VB6.
Sub Main()
  Dim S As String
  Dim V As Variant

  Console.Show
  S = K: ShowRef "Const K = vbNullString", S
  S = K2: ShowRef "Const K2 As String = vbNullString", S
  S = K3: ShowRef "Const K3 = vbNullString & """"", S
  S = K4: ShowRef "Const K4 = """"", S
  S = KK: ShowRef "Const KK = K", S
  S = K5: ShowRef "Const K5 = (vbNullString)", S
  S = K8: ShowRef "Const K8 As String = (vbNullString)", S
  S = (vbNullString): ShowRef "S = (vbNullString)", S
  Console.WriteLine "StrPtr(K) " & CStr(StrPtr(K))
  Console.WriteLine "StrPtr(K4) <> 0 " & CStr(StrPtr(K4) <> 0)
  Console.WriteLine "StrPtr(K4) = StrPtr("""") " & CStr(StrPtr(K4) = StrPtr(""))
  Defaults
  S = Format$(""): ShowRef "Format$ empty", S
  S = Format$(Empty): ShowRef "Format$ Empty", S
  S = Format$("", ""): ShowRef "Format$ empty, empty", S
  S = Format$(vbNullString): ShowRef "Format$ null", S
  S = Format$(5, ";;;"): ShowRef "Format$ 5 ;;;", S
  S = Format(""): ShowRef "Format empty", S
  V = Null: S = Format$(V): ShowRef "Format$ Null", S
  S = Command$: ShowRef "Command$ " & CStr(Len(S)), S
  S = Environ$("NO_SUCH_VAR_UBE"): ShowRef "Environ$ none", S
  S = Error$(0): ShowRef "Error$ 0 [" & S & "]", S
  S = Error$: ShowRef "Error$ no error [" & S & "]", S
  S = LCase$(vbNullString): ShowRef "LCase$ null", S
  S = LTrim$(vbNullString): ShowRef "LTrim$ null", S
  S = RTrim$(vbNullString): ShowRef "RTrim$ null", S
  S = StrReverse(vbNullString): ShowRef "StrReverse null", S
  S = StrReverse(""): ShowRef "StrReverse empty", S
  S = Right$(vbNullString, 3): ShowRef "Right$ null 3", S
  S = Mid$(vbNullString, 1): ShowRef "Mid$ null 1", S
  S = String$(0, 65): ShowRef "String$ 0 code", S
  S = vbNullString & vbNullString: ShowRef "null & null", S
  S = Join(Array()): ShowRef "Join Array()", S
  S = Trim$(Space$(3)): ShowRef "Trim$ Space$", S
  V = Empty: S = V: ShowRef "S = Empty", S
  S = CStr(Empty): ShowRef "CStr(Empty)", S
End Sub
