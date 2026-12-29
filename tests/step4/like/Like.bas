Attribute VB_Name = "Like"
Option Explicit
' Step 4: Like with binary compare (10-strings.md "Like"). Each row is text, pattern, the expected
' result (T/F) or an error number. Prints "ok ..." or "FAIL ...".

Private Fails As Long

Sub Main(): Console.Show
    Dim fw As String
    T "abc", "abc", "T"
    T "abc", "ABC", "F"
    T "", "", "T"
    T "", "*", "T"
    T "a", "", "F"
    T "abc", "a?c", "T"
    T "ac", "a?c", "F"
    T "abc", "a*", "T"
    T "abc", "*c", "T"
    T "abc", "*b*", "T"
    T "abc", "*d*", "F"
    T "a5", "a#", "T"
    T "ax", "a#", "F"
    T "b", "[a-c]", "T"
    T "d", "[a-c]", "F"
    T "d", "[!a-c]", "T"
    T "b", "[!a-c]", "F"
    T "-", "[-a]", "T"
    T "a", "[-a]", "T"
    T "b", "[-a]", "F"
    T "-", "[!-a]", "F"
    T "-", "[a-]", "T"
    T "ab", "a[]b", "T"
    T "a", "a[]", "T"
    T "!", "[!]", "T"
    T "x!", "x!", "T"
    T "]", "]", "T"
    T "[", "[[]", "T"
    T "?", "[?]", "T"
    T "x", "[?]", "F"
    T "*", "[*]", "T"
    T "#", "[#]", "T"
    T "aXbYc", "a*b*c", "T"
    T "abcabd", "*abd", "T"
    T "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaab", "*a*a*a*a*a*a*a*a*a*a*a*a*c", "F"
    T "abc", "[a", "93"
    T "a", "b[z-a]", "93"
    T "bq", "b[z-a]", "93"
    T "x", "[!", "93"
    ' full-width forms of the special characters (U+FF0A * and U+FF1F ?), and a full-width digit for #
    fw = ChrW(&HFF0A&)
    T "abc", "a" & fw, "T"
    T "abc", "a" & ChrW(&HFF1F&) & "c", "T"
    T ChrW(&HFF15&), "#", "T"
    T fw, "[" & fw & "]", "T"
    ' a number is its text
    Chk "number", (123 Like "1#3") & " " & ("12" Like 12), "True True"
    Chk "not like", Not ("a" Like "b"), "True"
    Chk "precedence", "ab" Like "a*" And "c" Like "c", "True"
    Console.WriteLine "fails " & Fails
End Sub

Sub T(ByVal Text As String, ByVal Pattern As String, ByVal Want As String)
    Dim got As String
    On Error GoTo Bad
    If Text Like Pattern Then got = "T" Else got = "F"
    Chk """" & Text & """ Like """ & Pattern & """", got, Want
    Exit Sub
Bad:
    Chk """" & Text & """ Like """ & Pattern & """", CStr(Err.Number), Want
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub
