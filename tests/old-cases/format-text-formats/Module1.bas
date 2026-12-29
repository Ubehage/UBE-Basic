Attribute VB_Name = "Module1"
Option Explicit

Private Function Esc(ByVal S As String) As String
  Dim I As Long
  Dim C As Long
  Dim R As String

  For I = 1 To Len(S)
    C = (AscW(Mid$(S, I, 1)) And 65535)
    If ((C < 32) Or (C > 126)) Then
      R = R & "{" & Hex$(C) & "}"
    Else
      R = R & Mid$(S, I, 1)
    End If
  Next I
  Esc = R
End Function

Private Function FV(ByVal V As Variant, ByVal F As Variant) As String
  Dim R As String

  On Error Resume Next
  Err.Clear
  R = Format(V, F)
  If (Err.Number <> 0) Then
    FV = "err " & CStr(Err.Number)
  Else
    FV = "[" & Esc(R) & "]"
  End If
End Function

Private Function FN(ByVal V As Variant) As String
  Dim R As String

  On Error Resume Next
  Err.Clear
  R = Format(V)
  If (Err.Number <> 0) Then
    FN = "err " & CStr(Err.Number)
  Else
    FN = "[" & Esc(R) & "]"
  End If
End Function

Private Sub T(ByVal Title As String, ByVal V As Variant, ByVal F As Variant)
  Console.WriteLine Title & " -> " & FV(V, F)
End Sub

Private Sub N(ByVal Title As String, ByVal V As Variant)
  Console.WriteLine Title & " -> " & FN(V)
End Sub

Private Sub Row(ByVal F As String)
  Dim V As Variant
  Dim NullValue As Variant
  Dim S As String

  NullValue = Null
  S = "D """ & F & """"
  S = S & " | ab " & FV("ab", F)
  S = S & " | abcdefg " & FV("abcdefg", F)
  S = S & " | empty-str " & FV("", F)
  S = S & " | 123 " & FV(123, F)
  S = S & " | Null " & FV(NullValue, F)
  S = S & " | Empty " & FV(V, F)
  S = S & " | AbC dE " & FV("AbC dE", F)
  S = S & " | -1.5 " & FV(CDbl(-1.5), F)
  S = S & " | True " & FV(True, F)
  S = S & " | date " & FV(#12/7/2026 2:05:09 PM#, F)
  Console.WriteLine S
End Sub

Sub Main()
  Dim S As String
  Console.Show
  Row "@"
  Row "@@@@@"
  Row "&&&&&"
  Row "!@@@@@"
  Row "!&&&&&"
  Row "<"
  Row ">"
  Row "<@@@"
  Row ">@@@"
  Row "@@@<"
  Row "><@@@"
  Row "<>@@@"
  Row "\(@@@\)"
  Row "(@@@)"
  Row "@@@-@@@"
  Row "&&&-&&&"
  Row "!@@@-@@@"
  Row "@&@&@"
  Row "@;\e\m\p\t\y"
  Row "@;"
  Row ";@"
  Row "@;\e;\n"
  Row "@@;\e"
  Row "x@x"
  Row "@ x"
  Row """q""@"
  Row "@""q"""
  Row "@!"
  Row "@@@!"
  Row "@<"
  Row "abc@"
  Row "d@"
  Row "@d"
  Row "0@"
  Row "@0"
  Row "@.@"
  Row "@,@"
  Row "@%"
  Row "*x@"
  Row "@\"
  Row "!"
  Row "!x"
  Row "&"
  Row "<!@@@@@@@@@"
  T "D Format$(""abc"", ""@@@@@"")", "abc", "@@@@@"
  S = Format$("abc", "!@@@@@"): Console.WriteLine "D Format$ !@@@@@ abc -> [" & S & "]"
  S = Format$(ChrW(229) & "b", ">"): Console.WriteLine "D Format$ > on a-ring+b -> [" & Esc(S) & "]"
  S = Format$(ChrW(197) & "B", "<"): Console.WriteLine "D Format$ < on A-ring+B -> [" & Esc(S) & "]"
  S = Format$("i", ">"): Console.WriteLine "D Format$ > on i -> [" & Esc(S) & "]"
End Sub
