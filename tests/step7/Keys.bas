Attribute VB_Name = "Keys"
' SendKeys and AppActivate (vb6-lang/14-interaction-info-errors.md). It types into boxes of its own: started again with "target" on the
' command line it shows an InputBox and writes down what came. Run it where nobody works: it takes the focus.
Option Explicit

Private Declare Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer

Private Checks As Long, Wrong As Long, KeysNow As String

Private Sub Same(What As String, A As Variant, B As Variant)
    Checks = Checks + 1
    If CStr(A) <> CStr(B) Then Wrong = Wrong + 1: Print #1, "WRONG " & What & ": [" & A & "] not [" & B & "]"
End Sub

Private Sub Tick(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    Dim rc As Long, s As String
    rc = KillTimer(0, idEvent)
    s = KeysNow
    KeysNow = ""
    If s <> "" Then SendKeys s
End Sub

' What an InputBox with the text Start gives when these keys are typed into it.
Private Function Typed(ByVal Keys As String, Optional ByVal Start As String = "") As String
    Dim id As LongPtr
    KeysNow = Keys
    id = SetTimer(0, 0, 300, AddressOf Tick)
    Typed = InputBox("Typing: " & Keys, "Keys", Start)
End Function

Private Function Fault(ByVal Keys As String) As Long
    On Error Resume Next
    SendKeys Keys
    Fault = Err.Number
End Function

Private Sub Target()
    Dim s As String
    s = InputBox("The other program", "UBE target window", "start")
    Open Environ("TEMP") & "\keys-target.txt" For Output As #2
    Print #2, s
    Close #2
End Sub

Private Sub Settings()
    Dim k As Long
    On Error Resume Next
    SaveSetting "UBE keeps", "a", "b", "c"
    For k = 0 To 4
        Err.Clear
        DeleteSetting Choose(k + 1, "\", "\\", "\UBE keeps", "UBE keeps\", "UBE keeps\\a")
        Same "deleting " & k, Err.Number, 5
        Same "kept " & k, GetSetting("UBE keeps", "a", "b"), "c"
    Next
    Err.Clear: DeleteSetting "UBE keeps", "\": Same "section", Err.Number, 5
    Same "kept", GetSetting("UBE keeps", "a", "b"), "c"
    Err.Clear: DeleteSetting "UBE keeps": Same "all of it", Err.Number, 0
End Sub

Public Sub Main()
    Dim k As Long, id As Double, s As String, caps As Integer
    If Command$ = "target" Then Target: Exit Sub
    Open Environ("TEMP") & "\keys.txt" For Output As #1
    Settings
    Same "plain", Typed("Hello World~"), "Hello World"
    Same "a group", Typed("+(abc)def~"), "ABCdef"
    Same "one key", Typed("+abc{ENTER}"), "Abc"
    Same "names", Typed("abc{LEFT 2}X{HOME}Y{END}Z{BS}{ENTER}"), "YaXbc"
    Same "count", Typed("{a 5}{b}{+}{^}{%}{~}{(}{)}{{}{}}~"), "aaaaab+^%~(){}"
    Same "shift with arrows", Typed("abcdef{HOME}+{RIGHT 3}x~"), "xdef"
    Same "copy", Typed("abc+{HOME}^c{END}^v~"), "abcabc"
    Same "other letters", Typed(ChrW$(230) & ChrW$(8364) & ChrW$(26085) & ChrW$(233) & ChrW$(&HD83D&) & ChrW$(&HDE00&) & "@$~"), _
        ChrW$(230) & ChrW$(8364) & ChrW$(26085) & ChrW$(233) & ChrW$(&HD83D&) & ChrW$(&HDE00&) & "@$"
    Same "signs", Typed("!""#&/=?`'*<>|\-_.:,;~", ""), "!""#&/=?`'*<>|\-_.:,;"
    Same "escape", StrPtr(Typed("{ESC}", "abc")), 0
    Same "empty OK", StrPtr(Typed("{DEL}~", "abc")) <> 0, True
    Same "long", Len(Typed("{x 3000}~")), 3000
    caps = GetKeyState(20) And 1
    Same "caps", Typed("ab{CAPSLOCK}cd~"), "abCD"
    For k = 1 To 10: DoEvents: Sleep 20: Next           ' (the keys after the Enter are still to be handled)
    Same "caps afterwards", GetKeyState(20) And 1, caps
    SendKeys "{CAPSLOCK}": For k = 1 To 10: DoEvents: Sleep 20: Next
    Same "caps is never left changed", GetKeyState(20) And 1, caps
    For k = 1 To 13
        s = Choose(k, "++a", "(", ")", "((((a))))", "{", "}", "{nokey}", "{a x}", "{a 8176}", "{LEFT", "{a }", "{}", "a(b")
        Same "a fault in " & s, Fault(s), 5
    Next
    ' the other program
    id = Shell("""" & Environ("TEMP") & "\keys.exe"" target", vbNormalNoFocus)
    Sleep 1500
    For k = 1 To 4
        On Error Resume Next
        Err.Clear
        If k = 1 Then AppActivate id
        If k = 2 Then AppActivate "ube TARGET window", False
        If k = 3 Then AppActivate "UBE targ"
        If k = 4 Then AppActivate "target window"
        Same "AppActivate " & k, Err.Number, 0
        On Error GoTo 0
        SendKeys "{END}" & k, True
        Sleep 300
    Next
    SendKeys "~", True
    Sleep 700
    Open Environ("TEMP") & "\keys-target.txt" For Input As #2
    Line Input #2, s
    Close #2
    Same "typed into the other", s, "start1234"
    On Error Resume Next
    For k = 1 To 5
        Err.Clear
        If k = 1 Then AppActivate "no such window at all"
        If k = 2 Then AppActivate ""
        If k = 3 Then AppActivate id
        If k = 4 Then AppActivate Empty
        If k = 5 Then AppActivate Null
        Same "nothing found " & k, Err.Number, IIf(k = 5, 94, 5)
    Next
    Print #1, Checks & " checks, " & Wrong & " wrong"
    Close #1
End Sub
