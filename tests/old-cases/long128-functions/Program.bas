'Every function with a number parameter, given a Long128 and a LongLong of the same value (T35).
Option Explicit

Sub Report(ByVal Text As String, V As Variant, ByVal E1 As Long, W As Variant, ByVal E2 As Long, ByVal Both As Boolean)
  Dim Line As String
  On Error Resume Next
  Line = Text & " = " & CStr(V) & " err " & CStr(E1)
  If Both Then
    If ((CStr(V) = CStr(W)) And (E1 = E2)) Then Line = Line & " (as LongLong)" Else Line = Line & " | LongLong " & CStr(W) & " err " & CStr(E2)
  End If
  Console.WriteLine Line
End Sub

Sub Test1(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Abs(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Abs(L)
  E2 = Err.Number
  Report Label & " Abs(N)", V, E1, W, E2, Both
End Sub

Sub Test2(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Atn(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Atn(L)
  E2 = Err.Number
  Report Label & " Atn(N)", V, E1, W, E2, Both
End Sub

Sub Test3(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CBool(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CBool(L)
  E2 = Err.Number
  Report Label & " CBool(N)", V, E1, W, E2, Both
End Sub

Sub Test4(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CByte(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CByte(L)
  E2 = Err.Number
  Report Label & " CByte(N)", V, E1, W, E2, Both
End Sub

Sub Test5(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CCur(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CCur(L)
  E2 = Err.Number
  Report Label & " CCur(N)", V, E1, W, E2, Both
End Sub

Sub Test6(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CDbl(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CDbl(L)
  E2 = Err.Number
  Report Label & " CDbl(N)", V, E1, W, E2, Both
End Sub

Sub Test7(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CInt(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CInt(L)
  E2 = Err.Number
  Report Label & " CInt(N)", V, E1, W, E2, Both
End Sub

Sub Test8(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CLng(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CLng(L)
  E2 = Err.Number
  Report Label & " CLng(N)", V, E1, W, E2, Both
End Sub

Sub Test9(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CLngLng(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CLngLng(L)
  E2 = Err.Number
  Report Label & " CLngLng(N)", V, E1, W, E2, Both
End Sub

Sub Test10(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CLng128(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CLng128(L)
  E2 = Err.Number
  Report Label & " CLng128(N)", V, E1, W, E2, Both
End Sub

Sub Test11(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CSng(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CSng(L)
  E2 = Err.Number
  Report Label & " CSng(N)", V, E1, W, E2, Both
End Sub

Sub Test12(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CVar(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CVar(L)
  E2 = Err.Number
  Report Label & " CVar(N)", V, E1, W, E2, Both
End Sub

Sub Test13(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CDate(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CDate(L)
  E2 = Err.Number
  Report Label & " CDate(N)", V, E1, W, E2, Both
End Sub

Sub Test14(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = CStr(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = CStr(L)
  E2 = Err.Number
  Report Label & " CStr(N)", V, E1, W, E2, Both
End Sub

Sub Test15(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Cos(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Cos(L)
  E2 = Err.Number
  Report Label & " Cos(N)", V, E1, W, E2, Both
End Sub

Sub Test16(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Exp(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Exp(L)
  E2 = Err.Number
  Report Label & " Exp(N)", V, E1, W, E2, Both
End Sub

Sub Test17(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Fix(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Fix(L)
  E2 = Err.Number
  Report Label & " Fix(N)", V, E1, W, E2, Both
End Sub

Sub Test18(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Int(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Int(L)
  E2 = Err.Number
  Report Label & " Int(N)", V, E1, W, E2, Both
End Sub

Sub Test19(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Log(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Log(L)
  E2 = Err.Number
  Report Label & " Log(N)", V, E1, W, E2, Both
End Sub

Sub Test20(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Round(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Round(L)
  E2 = Err.Number
  Report Label & " Round(N)", V, E1, W, E2, Both
End Sub

Sub Test21(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Round(N, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Round(L, L)
  E2 = Err.Number
  Report Label & " Round(N, N)", V, E1, W, E2, Both
End Sub

Sub Test22(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Sgn(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Sgn(L)
  E2 = Err.Number
  Report Label & " Sgn(N)", V, E1, W, E2, Both
End Sub

Sub Test23(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Sin(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Sin(L)
  E2 = Err.Number
  Report Label & " Sin(N)", V, E1, W, E2, Both
End Sub

Sub Test24(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Sqr(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Sqr(L)
  E2 = Err.Number
  Report Label & " Sqr(N)", V, E1, W, E2, Both
End Sub

Sub Test25(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Tan(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Tan(L)
  E2 = Err.Number
  Report Label & " Tan(N)", V, E1, W, E2, Both
End Sub

Sub Test26(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Str(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Str(L)
  E2 = Err.Number
  Report Label & " Str(N)", V, E1, W, E2, Both
End Sub

Sub Test27(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Hex(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Hex(L)
  E2 = Err.Number
  Report Label & " Hex(N)", V, E1, W, E2, Both
End Sub

Sub Test28(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Oct(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Oct(L)
  E2 = Err.Number
  Report Label & " Oct(N)", V, E1, W, E2, Both
End Sub

Sub Test29(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Format(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Format(L)
  E2 = Err.Number
  Report Label & " Format(N)", V, E1, W, E2, Both
End Sub

Sub Test30(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Mid$("abcdefgh", N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Mid$("abcdefgh", L)
  E2 = Err.Number
  Report Label & " Mid$(""abcdefgh"", N)", V, E1, W, E2, Both
End Sub

Sub Test31(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Mid$("abcdefgh", 1, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Mid$("abcdefgh", 1, L)
  E2 = Err.Number
  Report Label & " Mid$(""abcdefgh"", 1, N)", V, E1, W, E2, Both
End Sub

Sub Test32(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Left$("abcdefgh", N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Left$("abcdefgh", L)
  E2 = Err.Number
  Report Label & " Left$(""abcdefgh"", N)", V, E1, W, E2, Both
End Sub

Sub Test33(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Right$("abcdefgh", N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Right$("abcdefgh", L)
  E2 = Err.Number
  Report Label & " Right$(""abcdefgh"", N)", V, E1, W, E2, Both
End Sub

Sub Test34(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = ChrW$(N + 60)
  E1 = Err.Number
  Err.Clear
  If Both Then W = ChrW$(L + 60)
  E2 = Err.Number
  Report Label & " ChrW$(N + 60)", V, E1, W, E2, Both
End Sub

Sub Test35(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Chr$(N + 60)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Chr$(L + 60)
  E2 = Err.Number
  Report Label & " Chr$(N + 60)", V, E1, W, E2, Both
End Sub

Sub Test36(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = ChrA(N + 60)
  E1 = Err.Number
  Err.Clear
  If Both Then W = ChrA(L + 60)
  E2 = Err.Number
  Report Label & " ChrA(N + 60)", V, E1, W, E2, Both
End Sub

Sub Test37(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = String$(N, "x")
  E1 = Err.Number
  Err.Clear
  If Both Then W = String$(L, "x")
  E2 = Err.Number
  Report Label & " String$(N, ""x"")", V, E1, W, E2, Both
End Sub

Sub Test38(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = String$(3, N + 60)
  E1 = Err.Number
  Err.Clear
  If Both Then W = String$(3, L + 60)
  E2 = Err.Number
  Report Label & " String$(3, N + 60)", V, E1, W, E2, Both
End Sub

Sub Test39(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Space$(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Space$(L)
  E2 = Err.Number
  Report Label & " Space$(N)", V, E1, W, E2, Both
End Sub

Sub Test40(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = InStr(N, "abcabc", "c")
  E1 = Err.Number
  Err.Clear
  If Both Then W = InStr(L, "abcabc", "c")
  E2 = Err.Number
  Report Label & " InStr(N, ""abcabc"", ""c"")", V, E1, W, E2, Both
End Sub

Sub Test41(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = InStrRev("abcabc", "c", N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = InStrRev("abcabc", "c", L)
  E2 = Err.Number
  Report Label & " InStrRev(""abcabc"", ""c"", N)", V, E1, W, E2, Both
End Sub

Sub Test42(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Replace$("aaaaaaa", "a", "b", N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Replace$("aaaaaaa", "a", "b", L)
  E2 = Err.Number
  Report Label & " Replace$(""aaaaaaa"", ""a"", ""b"", N)", V, E1, W, E2, Both
End Sub

Sub Test43(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Replace$("aaaaaaa", "a", "b", 1, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Replace$("aaaaaaa", "a", "b", 1, L)
  E2 = Err.Number
  Report Label & " Replace$(""aaaaaaa"", ""a"", ""b"", 1, N)", V, E1, W, E2, Both
End Sub

Sub Test44(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Split("a b c", " ", N)(0)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Split("a b c", " ", L)(0)
  E2 = Err.Number
  Report Label & " Split(""a b c"", "" "", N)(0)", V, E1, W, E2, Both
End Sub

Sub Test45(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = StrConv("abc", N - 4)
  E1 = Err.Number
  Err.Clear
  If Both Then W = StrConv("abc", L - 4)
  E2 = Err.Number
  Report Label & " StrConv(""abc"", N - 4)", V, E1, W, E2, Both
End Sub

Sub Test46(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = MonthName(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = MonthName(L)
  E2 = Err.Number
  Report Label & " MonthName(N)", V, E1, W, E2, Both
End Sub

Sub Test47(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = WeekdayName(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = WeekdayName(L)
  E2 = Err.Number
  Report Label & " WeekdayName(N)", V, E1, W, E2, Both
End Sub

Sub Test48(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = DateAdd("d", N, #1/1/2000#)
  E1 = Err.Number
  Err.Clear
  If Both Then W = DateAdd("d", L, #1/1/2000#)
  E2 = Err.Number
  Report Label & " DateAdd(""d"", N, #1/1/2000#)", V, E1, W, E2, Both
End Sub

Sub Test49(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = DateSerial(2000, N, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = DateSerial(2000, L, L)
  E2 = Err.Number
  Report Label & " DateSerial(2000, N, N)", V, E1, W, E2, Both
End Sub

Sub Test50(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = TimeSerial(N, N, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = TimeSerial(L, L, L)
  E2 = Err.Number
  Report Label & " TimeSerial(N, N, N)", V, E1, W, E2, Both
End Sub

Sub Test51(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Weekday(#1/1/2000#, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Weekday(#1/1/2000#, L)
  E2 = Err.Number
  Report Label & " Weekday(#1/1/2000#, N)", V, E1, W, E2, Both
End Sub

Sub Test52(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = DatePart("d", #1/1/2000#, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = DatePart("d", #1/1/2000#, L)
  E2 = Err.Number
  Report Label & " DatePart(""d"", #1/1/2000#, N)", V, E1, W, E2, Both
End Sub

Sub Test53(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = DateDiff("d", #1/1/2000#, #1/1/2001#, N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = DateDiff("d", #1/1/2000#, #1/1/2001#, L)
  E2 = Err.Number
  Report Label & " DateDiff(""d"", #1/1/2000#, #1/1/2001#, N)", V, E1, W, E2, Both
End Sub

Sub Test54(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Day(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Day(L)
  E2 = Err.Number
  Report Label & " Day(N)", V, E1, W, E2, Both
End Sub

Sub Test55(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Year(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Year(L)
  E2 = Err.Number
  Report Label & " Year(N)", V, E1, W, E2, Both
End Sub

Sub Test56(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = VarType(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = VarType(L)
  E2 = Err.Number
  Report Label & " VarType(N)", V, E1, W, E2, Both
End Sub

Sub Test57(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = TypeName(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = TypeName(L)
  E2 = Err.Number
  Report Label & " TypeName(N)", V, E1, W, E2, Both
End Sub

Sub Test58(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = IsNumeric(N)
  E1 = Err.Number
  Err.Clear
  If Both Then W = IsNumeric(L)
  E2 = Err.Number
  Report Label & " IsNumeric(N)", V, E1, W, E2, Both
End Sub

Sub Test59(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = IIf(N > 0, N, 0)
  E1 = Err.Number
  Err.Clear
  If Both Then W = IIf(L > 0, L, 0)
  E2 = Err.Number
  Report Label & " IIf(N > 0, N, 0)", V, E1, W, E2, Both
End Sub

Sub Test60(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = Array(N, N)(1)
  E1 = Err.Number
  Err.Clear
  If Both Then W = Array(L, L)(1)
  E2 = Err.Number
  Report Label & " Array(N, N)(1)", V, E1, W, E2, Both
End Sub

Sub Test61(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = N ^ N
  E1 = Err.Number
  Err.Clear
  If Both Then W = L ^ L
  E2 = Err.Number
  Report Label & " N ^ N", V, E1, W, E2, Both
End Sub

Sub Test62(N As Long128, L As LongLong, ByVal Both As Boolean, ByVal Label As String)
  Dim V As Variant
  Dim W As Variant
  Dim E1 As Long
  Dim E2 As Long
  On Error Resume Next
  Err.Clear
  V = N / N
  E1 = Err.Number
  Err.Clear
  If Both Then W = L / L
  E2 = Err.Number
  Report Label & " N / N", V, E1, W, E2, Both
End Sub

Sub Main()
  Dim N As Long128
  Dim L As LongLong
  Console.Show
  N = 5: L = 5: Test1 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test1 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test1 N, L, False, "2^70:"
  N = 5: L = 5: Test2 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test2 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test2 N, L, False, "2^70:"
  N = 5: L = 5: Test3 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test3 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test3 N, L, False, "2^70:"
  N = 5: L = 5: Test4 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test4 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test4 N, L, False, "2^70:"
  N = 5: L = 5: Test5 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test5 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test5 N, L, False, "2^70:"
  N = 5: L = 5: Test6 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test6 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test6 N, L, False, "2^70:"
  N = 5: L = 5: Test7 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test7 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test7 N, L, False, "2^70:"
  N = 5: L = 5: Test8 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test8 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test8 N, L, False, "2^70:"
  N = 5: L = 5: Test9 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test9 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test9 N, L, False, "2^70:"
  N = 5: L = 5: Test10 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test10 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test10 N, L, False, "2^70:"
  N = 5: L = 5: Test11 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test11 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test11 N, L, False, "2^70:"
  N = 5: L = 5: Test12 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test12 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test12 N, L, False, "2^70:"
  N = 5: L = 5: Test13 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test13 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test13 N, L, False, "2^70:"
  N = 5: L = 5: Test14 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test14 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test14 N, L, False, "2^70:"
  N = 5: L = 5: Test15 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test15 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test15 N, L, False, "2^70:"
  N = 5: L = 5: Test16 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test16 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test16 N, L, False, "2^70:"
  N = 5: L = 5: Test17 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test17 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test17 N, L, False, "2^70:"
  N = 5: L = 5: Test18 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test18 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test18 N, L, False, "2^70:"
  N = 5: L = 5: Test19 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test19 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test19 N, L, False, "2^70:"
  N = 5: L = 5: Test20 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test20 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test20 N, L, False, "2^70:"
  N = 5: L = 5: Test21 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test21 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test21 N, L, False, "2^70:"
  N = 5: L = 5: Test22 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test22 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test22 N, L, False, "2^70:"
  N = 5: L = 5: Test23 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test23 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test23 N, L, False, "2^70:"
  N = 5: L = 5: Test24 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test24 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test24 N, L, False, "2^70:"
  N = 5: L = 5: Test25 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test25 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test25 N, L, False, "2^70:"
  N = 5: L = 5: Test26 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test26 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test26 N, L, False, "2^70:"
  N = 5: L = 5: Test27 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test27 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test27 N, L, False, "2^70:"
  N = 5: L = 5: Test28 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test28 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test28 N, L, False, "2^70:"
  N = 5: L = 5: Test29 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test29 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test29 N, L, False, "2^70:"
  N = 5: L = 5: Test30 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test30 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test30 N, L, False, "2^70:"
  N = 5: L = 5: Test31 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test31 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test31 N, L, False, "2^70:"
  N = 5: L = 5: Test32 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test32 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test32 N, L, False, "2^70:"
  N = 5: L = 5: Test33 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test33 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test33 N, L, False, "2^70:"
  N = 5: L = 5: Test34 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test34 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test34 N, L, False, "2^70:"
  N = 5: L = 5: Test35 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test35 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test35 N, L, False, "2^70:"
  N = 5: L = 5: Test36 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test36 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test36 N, L, False, "2^70:"
  N = 5: L = 5: Test37 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test37 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test37 N, L, False, "2^70:"
  N = 5: L = 5: Test38 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test38 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test38 N, L, False, "2^70:"
  N = 5: L = 5: Test39 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test39 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test39 N, L, False, "2^70:"
  N = 5: L = 5: Test40 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test40 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test40 N, L, False, "2^70:"
  N = 5: L = 5: Test41 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test41 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test41 N, L, False, "2^70:"
  N = 5: L = 5: Test42 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test42 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test42 N, L, False, "2^70:"
  N = 5: L = 5: Test43 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test43 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test43 N, L, False, "2^70:"
  N = 5: L = 5: Test44 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test44 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test44 N, L, False, "2^70:"
  N = 5: L = 5: Test45 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test45 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test45 N, L, False, "2^70:"
  N = 5: L = 5: Test46 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test46 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test46 N, L, False, "2^70:"
  N = 5: L = 5: Test47 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test47 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test47 N, L, False, "2^70:"
  N = 5: L = 5: Test48 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test48 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test48 N, L, False, "2^70:"
  N = 5: L = 5: Test49 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test49 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test49 N, L, False, "2^70:"
  N = 5: L = 5: Test50 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test50 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test50 N, L, False, "2^70:"
  N = 5: L = 5: Test51 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test51 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test51 N, L, False, "2^70:"
  N = 5: L = 5: Test52 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test52 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test52 N, L, False, "2^70:"
  N = 5: L = 5: Test53 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test53 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test53 N, L, False, "2^70:"
  N = 5: L = 5: Test54 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test54 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test54 N, L, False, "2^70:"
  N = 5: L = 5: Test55 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test55 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test55 N, L, False, "2^70:"
  N = 5: L = 5: Test56 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test56 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test56 N, L, False, "2^70:"
  N = 5: L = 5: Test57 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test57 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test57 N, L, False, "2^70:"
  N = 5: L = 5: Test58 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test58 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test58 N, L, False, "2^70:"
  N = 5: L = 5: Test59 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test59 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test59 N, L, False, "2^70:"
  N = 5: L = 5: Test60 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test60 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test60 N, L, False, "2^70:"
  N = 5: L = 5: Test61 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test61 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test61 N, L, False, "2^70:"
  N = 5: L = 5: Test62 N, L, True, "5:"
  N = 2 ^ 40: L = 2 ^ 40: Test62 N, L, True, "2^40:"
  N = CLng128(2 ^ 35) * CLng128(2 ^ 35): Test62 N, L, False, "2^70:"
End Sub
