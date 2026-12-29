Attribute VB_Name = "StrLeak"
Option Explicit
' Memory must stay flat: build with -d LONGRUN=1 for ten times the rounds and compare the peak memory
' (measured from outside). Every Strings function, the Mid statement, text to numbers, and the errors
' they raise (the error path must free what it made too).

Function Fails(ByVal K As Long) As Long
    Dim s As String, l As Long, p() As String
    On Error GoTo Failed
    Select Case K
    Case 0: l = CLng("12.5x")
    Case 1: s = Mid$("abc", 0)
    Case 2: p = Split("a,b", ",", -2)
    Case 3: l = CLng("1,2,3,4,5,6,7,8,9E99999999")
    End Select
    Exit Function
Failed:
    Fails = Err.Number
End Function

Sub Main(): Console.Show
    Dim i As Long, rounds As Long, s As String, t As String, p() As String, n As LongLong, l As Long, e As Long
#If LONGRUN Then
    rounds = 1000000
#Else
    rounds = 100000
#End If
    For i = 1 To rounds
        s = "  item " & i & ", next, last  "
        t = Trim$(s) & LTrim$(s) & RTrim$(s)
        t = Left$(t, 5) & Right$(t, 5) & Mid$(t, 3, 4) & Mid$(t, 2)
        t = UCase$(t) & LCase$(t) & StrReverse(t)
        p = Split(s, ",")
        t = Join(p, ";")
        t = Replace(t, ";", "--") & Replace(t, "e", "", 3, 1)
        Mid(t, 2, 3) = "xyz"
        LSet t = "short"
        RSet t = s
        t = Space$(10) & String$(5, "q") & String$(3, 66) & Chr$(65) & ChrW$(&H1F600)
        n = InStr(t, "q") + InStr(2, t, "B") + InStrRev(t, "q") + Len(t) + LenB(t) + Asc(t) + AscW(t)
        l = CLng(" 1,234.5 ") + CInt("&HFF") + CLng(CStr(i))
        e = e + Fails(i Mod 4)
    Next
    Console.WriteLine "done " & e
End Sub
