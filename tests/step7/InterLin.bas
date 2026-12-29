Attribute VB_Name = "InterLin"
' The Linux side of Interaction: Shell, the settings file, Environ. Run it in an empty folder; it uses the settings of a program
' "UBE test" and deletes them. Every line that starts with "WRONG" is a fault.
Option Explicit

Private Declare Function setenv Lib "libc.so.6" (ByVal N As LongPtr, ByVal V As LongPtr, ByVal Over As Long) As Long
Private Declare Function getpid Lib "libc.so.6" () As Long

Private Checks As Long, Wrong As Long

Private Sub Same(What As String, A As Variant, B As Variant)
    Checks = Checks + 1
    If CStr(A) <> CStr(B) Then Wrong = Wrong + 1: Console.WriteLine "WRONG " & What & ": [" & A & "] not [" & B & "]"
End Sub

' The text of a file once its last line is "end".
Private Function Contents(ByVal Path As String) As String
    Dim t As Single, f As Integer
    On Error Resume Next
    t = Timer
    Do
        f = FreeFile
        Open Path For Binary As #f
        Contents = Input$(LOF(f), f)
        Close #f
        If Right$(Contents, 4) = "end" & vbLf Then Exit Function
        DoEvents
    Loop While Timer - t < 5
    Contents = Contents & " (time out)"
End Function

Private Sub Script(ByVal Path As String, ByVal Text As String)
    Open Path For Output As #1
    Print #1, Replace(Text, vbCrLf, vbLf); vbLf;
    Close #1
    Dim id As Double
    id = Shell("chmod +x """ & Path & """")
    Dim t As Single
    t = Timer
    Do While Timer - t < 0.5
        DoEvents
    Loop
End Sub

Private Sub Shells()
    Dim n As Double, here As String, s As String
    On Error Resume Next
    here = CurDir$
    Script "show it.sh", "#!/bin/sh" & vbLf & "rm -f out.txt; for a in ""$@""; do printf '[%s]\n' ""$a"" >> out.txt; done; echo end >> out.txt"
    n = Shell("""" & here & "/show it.sh"" one ""two three"" a\\b ""c\\"" d\""e f""""g """" x""y z""w")
    Same "err", Err.Number, 0
    Same "pieces", Contents("out.txt"), "[one]" & vbLf & "[two three]" & vbLf & "[a\\b]" & vbLf & "[c\]" & vbLf & "[d""e]" & vbLf & "[fg]" & vbLf & "[]" & _
        vbLf & "[xy zw]" & vbLf & "end" & vbLf
    Kill "out.txt"
    n = Shell(here & "/show it.sh without quotes")
    Same "a path with a blank", Contents("out.txt"), "[without]" & vbLf & "[quotes]" & vbLf & "end" & vbLf
    Kill "out.txt"
    n = Shell(".\show"" it.sh"""): Same "a blank in the name, half in quotes", Err.Number, 53: Err.Clear
    n = Shell(""".\SHOW IT.sh""" & vbTab & "tab"): Same "backslash and case", Contents("out.txt"), "[tab]" & vbLf & "end" & vbLf: Kill "out.txt": Err.Clear
    n = Shell("nosuchprogram"): Same "no program", Err.Number, 53: Err.Clear
    n = Shell("/usr/nosuch"): Same "no file", Err.Number, 53: Err.Clear
    n = Shell("/nofolder/nosuch"): Same "no folder", Err.Number, 76: Err.Clear
    n = Shell("/usr"): Same "a folder", Err.Number, 5: Err.Clear
    n = Shell("/etc/passwd"): Same "no program at all", Err.Number, 5: Err.Clear
    n = Shell("  "): Same "blanks", Err.Number, 5: Err.Clear
    ' ended programs do not stay in the system's list
    Dim k As Long, t As Single
    For k = 1 To 50: n = Shell("true"): Next
    t = Timer
    Do While Timer - t < 0.5: DoEvents: Loop
    n = Shell("/bin/sh -c ""(ps --ppid " & getpid() & " -o stat= | grep -c Z; echo end) > out.txt""")
    s = Contents("out.txt")
    Same "ended programs", s, "0" & vbLf & "end" & vbLf
    Kill "out.txt": Kill "show it.sh"
End Sub

Private Sub Env()
    Dim i As Long, n As Long, p As String
    On Error Resume Next
    p = Environ("PATH")
    Same "PATH", Len(p) > 0, True
    Same "path", Environ("path"), p
    Same "none", Environ("no such name"), ""
    Same "setenv", setenv(StrPtr("P" & ChrW$(0)), StrPtr("P" & ChrW$(0)), 1), 0
    Do
        n = n + 1
        If Environ(n) = "PATH=" & p Then i = n
    Loop While Environ(n) <> ""
    Same "in the list", i > 0, True
End Sub

Private Sub Settings()
    Dim k As Long, s As String, all As Variant, names As Variant
    On Error Resume Next
    DeleteSetting "UBE test": Err.Clear
    names = Array("plain", "with = sign", "[bracket]", "back\slash", "line" & vbLf & "end", " blanks ", "=", "\", "#", ";x", "日本" & ChrW$(8364), ChrW$(0) & ChrW$(31), ChrW$(&HD800&), "a" & vbTab & vbCr)
    For k = 0 To UBound(names)
        SaveSetting "UBE test", names(k), names(k), names(k)
        SaveSetting "UBE test", "all", names(k), names(k)
    Next
    Same "saving", Err.Number, 0
    For k = 0 To UBound(names)
        Same "section " & k, GetSetting("ube TEST", UCase$(names(k)), LCase$(names(k))), names(k)
        Same "all " & k, GetSetting("UBE test", "ALL", names(k)), names(k)
    Next
    all = GetAllSettings("UBE test", "all")
    Same "how many", UBound(all, 1), UBound(names)
    For k = 0 To UBound(names)
        Same "name " & k, all(k, 0), names(k)
        Same "text " & k, all(k, 1), names(k)
    Next
    SaveSetting "UBE test", "plain", "second", "2": SaveSetting "UBE test", "PLAIN", "Plain", "new"
    all = GetAllSettings("UBE test", "plain")
    Same "plain", all(0, 0) & all(0, 1) & all(1, 0) & all(1, 1) & UBound(all, 1), "plainnewsecond21"
    DeleteSetting "UBE test", "all", "with = sign"
    Same "deleted", GetSetting("UBE test", "all", "with = sign", "gone"), "gone"
    DeleteSetting "UBE test", "all"
    Same "deleting", Err.Number, 0
    Same "a deleted section", TypeName(GetAllSettings("UBE test", "all")), "Empty"
    Same "the next one", GetSetting("UBE test", "plain", "second"), "2"
    DeleteSetting "UBE test", "all": Same "twice", Err.Number, 5: Err.Clear
    SaveSetting "UBE test", "up\under", "a", "1": DeleteSetting "UBE test", "up"
    Same "a section in a section", GetSetting("UBE test", "up\under", "a", "gone"), "gone"
    SaveSetting "UBE test/a\b%", "s", "k", "v": Same "a name with marks", GetSetting("ube test/A\B%", "s", "k") & Err.Number, "v0"
    DeleteSetting "UBE test/a\b%"
    DeleteSetting "UBE test": Same "the end", Err.Number, 0
    DeleteSetting "UBE test": Same "the end again", Err.Number, 5
End Sub

Private Sub Saver(ByVal N As Long)
    Dim i As Long
    For i = 1 To 50
        SaveSetting "UBE test", "threads", "n" & N & "." & i, CStr(i)
    Next
End Sub

Public Sub Main(): Console.Show
    Dim t(1 To 8) As Thread, i As Long, all As Variant
    Env
    Shells
    Settings
    For i = 1 To 8: Set t(i) = CallNew Saver(i): Next
    For i = 1 To 8: t(i).Wait: Next
    all = GetAllSettings("UBE test", "threads")
    Same "eight threads", UBound(all, 1), 399
    DeleteSetting "UBE test"
    Same "IME", IMEStatus, 0
    Beep
    Console.WriteLine Checks & " checks, " & Wrong & " wrong"
End Sub
