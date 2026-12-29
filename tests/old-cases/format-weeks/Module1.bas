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

Private Function F4(ByVal V As Variant, ByVal Fm As String, ByVal A As Variant, ByVal B As Variant) As String
  Dim R As String

  On Error Resume Next
  Err.Clear
  R = Format(V, Fm, A, B)
  If (Err.Number <> 0) Then
    F4 = "err" & CStr(Err.Number)
  Else
    F4 = "[" & Esc(R) & "]"
  End If
End Function

Private Function F3(ByVal V As Variant, ByVal Fm As String, ByVal A As Variant) As String
  Dim R As String

  On Error Resume Next
  Err.Clear
  R = Format(V, Fm, A)
  If (Err.Number <> 0) Then
    F3 = "err" & CStr(Err.Number)
  Else
    F3 = "[" & Esc(R) & "]"
  End If
End Function

Private Function Day(ByVal I As Long) As Date
  Select Case I
    Case 0
      Day = #12/28/2025#
    Case 1
      Day = #12/29/2025#
    Case 2
      Day = #12/30/2025#
    Case 3
      Day = #12/31/2025#
    Case 4
      Day = #1/1/2026#
    Case 5
      Day = #1/2/2026#
    Case 6
      Day = #1/3/2026#
    Case 7
      Day = #1/4/2026#
    Case 8
      Day = #1/5/2026#
    Case 9
      Day = #12/31/2026#
    Case 10
      Day = #1/1/2027#
    Case 11
      Day = #1/3/2027#
    Case 12
      Day = #1/4/2027#
    Case 13
      Day = #12/31/2027#
    Case 14
      Day = #1/1/2028#
    Case 15
      Day = #1/2/2028#
    Case 16
      Day = #12/31/2028#
    Case 17
      Day = #1/1/2021#
    Case 18
      Day = #1/3/2021#
    Case 19
      Day = #1/4/2021#
    Case 20
      Day = #12/29/2003#
    Case 21
      Day = #12/31/2007#
    Case 22
      Day = #12/30/2019#
  End Select
End Function

Sub Main()
  Dim I As Long
  Dim A As Long
  Dim B As Long
  Dim S As String
  Dim V As Variant

  Console.Show
  S = "F dates:"
  For I = 0 To 22
    S = S & " " & Format$(Day(I), "yyyy-mm-dd") & "(" & Format$(Day(I), "ddd") & ")"
  Next I
  Console.WriteLine Esc(S)
  For A = 0 To 7
    S = "F w FirstDayOfWeek=" & CStr(A) & ":"
    For I = 0 To 22
      S = S & " " & F3(Day(I), "w", A)
    Next I
    Console.WriteLine S
  Next A
  For A = 0 To 7
    For B = 0 To 3
      S = "F ww FirstDayOfWeek=" & CStr(A) & " FirstWeekOfYear=" & CStr(B) & ":"
      For I = 0 To 22
        S = S & " " & F4(Day(I), "ww", A, B)
      Next I
      Console.WriteLine S
    Next B
  Next A
  S = "F ww no 3rd/4th args:"
  For I = 0 To 22
    S = S & " " & FV(Day(I), "ww")
  Next I
  Console.WriteLine S
  S = "F w no 3rd/4th args:"
  For I = 0 To 22
    S = S & " " & FV(Day(I), "w")
  Next I
  Console.WriteLine S
  Console.WriteLine "F invalid: w A=8 -> " & F3(#1/1/2026#, "w", 8)
  Console.WriteLine "F invalid: w A=-1 -> " & F3(#1/1/2026#, "w", -1)
  Console.WriteLine "F invalid: ww A=1 B=4 -> " & F4(#1/1/2026#, "ww", 1, 4)
  Console.WriteLine "F invalid: ww A=1 B=-1 -> " & F4(#1/1/2026#, "ww", 1, -1)
  Console.WriteLine "F invalid: dd A=8 -> " & F3(#1/1/2026#, "dd", 8)
  Console.WriteLine "F invalid: 0.00 on number A=8 -> " & F3(1.5, "0.00", 8)
  Console.WriteLine "F invalid: @ on string A=8 -> " & F3("ab", "@", 8)
  Console.WriteLine "F invalid: dd B=4 -> " & F4(#1/1/2026#, "dd", 1, 4)
  Console.WriteLine "F invalid: 0.00 B=99 -> " & F4(1.5, "0.00", 1, 99)
  V = Null
  Console.WriteLine "F A=Null w -> " & F3(#1/1/2026#, "w", V)
  Console.WriteLine "F B=Null ww -> " & F4(#1/1/2026#, "ww", 1, V)
  Console.WriteLine "F A=""2"" w -> " & F3(#1/1/2026#, "w", "2")
  Console.WriteLine "F A=2.6 w -> " & F3(#1/1/2026#, "w", 2.6)
  Console.WriteLine "F A=""x"" w -> " & F3(#1/1/2026#, "w", "x")
  V = Empty
  Console.WriteLine "F A=Empty w -> " & F3(#1/1/2026#, "w", V)
  Console.WriteLine "F dddd w A=2 -> " & Esc(F3(#1/1/2026#, "dddd w", 2))
  Console.WriteLine "F Long Date A=2 -> " & F3(#1/1/2026#, "Long Date", 2)
  Console.WriteLine "F c A=8 -> " & F3(#1/1/2026#, "c", 8)
  Console.WriteLine "F no format A=8 -> " & F3(#1/1/2026#, "", 8)
End Sub
