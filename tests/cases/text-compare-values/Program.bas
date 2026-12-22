Attribute VB_Name = "Program"
'How the compare argument of InStr, StrComp, InStrRev, Replace and Split is read, from constants, variables of
'several types and Variants: a fraction rounds half to even, text is read as a number ("x" is error 13, Null error
'94), 1 compares by the user's regional settings, 2 is error 5 in InStr and StrComp but a locale in the others,
'another value is a locale when there is one with that number and error 5 when not. Which error comes first.
Option Explicit

Private Function TryInStr(ByVal Compare As Variant) As String
  On Error GoTo Failed
  TryInStr = CStr(InStr(1, "aBc", "b", Compare))
  Exit Function
Failed:
  TryInStr = "e" & CStr(Err.Number)
End Function

Private Function TryStrComp(ByVal Compare As Variant) As String
  On Error GoTo Failed
  TryStrComp = CStr(StrComp("a", "B", Compare))
  Exit Function
Failed:
  TryStrComp = "e" & CStr(Err.Number)
End Function

Private Function TryInStrRev(ByVal Compare As Variant) As String
  On Error GoTo Failed
  TryInStrRev = CStr(InStrRev("aBc", "b", -1, Compare))
  Exit Function
Failed:
  TryInStrRev = "e" & CStr(Err.Number)
End Function

Private Function TryReplace(ByVal Compare As Variant) As String
  On Error GoTo Failed
  TryReplace = Replace("aBc", "b", "#", 1, -1, Compare)
  Exit Function
Failed:
  TryReplace = "e" & CStr(Err.Number)
End Function

Private Function TrySplit(ByVal Compare As Variant) As String
  On Error GoTo Failed
  TrySplit = Join(Split("aBc", "b", -1, Compare), ",")
  Exit Function
Failed:
  TrySplit = "e" & CStr(Err.Number)
End Function

Private Sub Show(ByVal Name As String, ByVal Compare As Variant)
  Console.WriteLine Name & ": " & TryInStr(Compare) & " " & TryStrComp(Compare) & " " & TryInStrRev(Compare) & " " & TryReplace(Compare) & " " & TrySplit(Compare)
End Sub

Private Function Try(ByVal Which As Long) As String
  On Error GoTo Failed
  Dim V As Variant
  Dim P() As String
  V = Null
  Select Case Which
  Case 1: Try = CStr(InStr(0, "aBc", "b", -1))
  Case 2: Try = Replace("", "b", "#", 1, -1, -1)
  Case 3: P = Split("", "b", -1, -1): Try = CStr(UBound(P))
  Case 4: Try = Replace("abc", "b", "#", 0, -1, -1)
  Case 5: Try = CStr(InStrRev("abc", "b", 0, -1))
  Case 6: Try = CStr(IsNull(StrComp(V, "b", 2)))
  Case 7: Try = CStr(IsNull(InStr(1, V, "b", 2)))
  Case 8: Try = CStr(InStr(1, "", "b", 2))
  Case 9: Try = CStr(InStr(1, "abc", "", 2))
  Case 10: Try = CStr(InStr(1, "", "", -1))
  Case 11: Try = CStr(InStr(0, "abc", "", -1))
  Case 12: Try = CStr(InStr(0, "", "b", -1))
  Case 13: Try = CStr(InStrRev("", "b", -1, -1))
  Case 14: Try = Replace("abc", "", "x", 1, -1, -1)
  Case 15: Try = Replace("abc", "b", "x", 1, -2, 1)
  Case 16: P = Split("abc", "", -1, -1): Try = CStr(UBound(P))
  Case 17: P = Split("abc", "b", -2, 1): Try = CStr(UBound(P))
  Case 18: P = Split("abc", V, -1, -1): Try = CStr(UBound(P))
  Case 19: Try = CStr(StrComp("", "", &H3E8))
  Case 20: Try = CStr(StrComp("", "a", &H3E8))
  Case 21: Try = CStr(StrComp("a", "B", &H3E8))
  Case 22: Try = CStr(StrComp("", "", 2))
  Case 23: Try = CStr(InStr(1, "aBc", "b", 2))
  End Select
  Exit Function
Failed:
  Try = "e" & CStr(Err.Number)
End Function

Sub Main()
  Dim L As Long
  Dim D As Double
  Dim S As String
  Dim B As Byte
  Dim W As Variant
  Dim R As String
  Console.Show
  Show "0", 0
  Show "1", 1
  Show "2", 2
  Show "3", 3
  Show "7", 7
  Show "-1", -1
  Show "-2", -2
  Show "1000", 1000
  Show "1033", 1033
  Show "65535", 65535
  Show "2147483647", 2147483647
  Show "-2147483648", -2147483648#
  Show "0.5", 0.5
  Show "1.5", 1.5
  Show "2.5", 2.5
  Show "0.6", 0.6
  Show "byte 2", CByte(2)
  Show "text 2", "2"
  Show "text 1", " 1 "
  Show "Empty", Empty
  Show "True", True
  Show "text x", "x"
  Show "Null", Null
  Show "3e9", 3000000000#
  L = 1
  D = 0.4
  S = "1"
  B = 0
  Console.WriteLine "variables " & CStr(InStr(1, "aBc", "b", L)) & " " & CStr(InStr(1, "aBc", "b", D)) & " " & CStr(InStr(1, "aBc", "b", S)) & " " & CStr(InStr(1, "aBc", "b", B)) & " " & CStr(StrComp("a", "B", L)) & " " & CStr(StrComp("a", "B", D)) & " " & CStr(StrComp("a", "B", S)) & " " & CStr(StrComp("a", "B", B))
  W = 1
  Console.WriteLine "variant " & CStr(InStr(1, "aBc", "b", W)) & " " & CStr(StrComp("a", "B", W)) & " " & CStr(InStrRev("aBc", "b", -1, W)) & " " & Replace("aBc", "b", "#", 1, -1, W) & " " & Join(Split("aBc", "b", -1, W), ",")
  R = ""
  For L = 1 To 23
    R = R & " " & Try(L)
  Next L
  Console.WriteLine "order" & R
End Sub
