Attribute VB_Name = "Inter"
' Interaction and Information: colours, Environ, the settings, Shell, Beep, DoEvents, Erl. VB6 and UBE compile this same file
' (vb6-lang/measure/m123-interaction holds VB6's output). It uses the settings of a program "UBE test" and deletes them.
Option Explicit

#If UBE Then
Private Declare Function SetEnvW Lib "kernel32" Alias "SetEnvironmentVariableW" (ByVal N As LongPtr, ByVal V As LongPtr) As Long
#Else
Private Declare Function SetEnvW Lib "kernel32" Alias "SetEnvironmentVariableW" (ByVal N As Long, ByVal V As Long) As Long
#End If
Private Const APPNAME As String = "UBE test"

Private Sub Colours()
    Dim i As Long, s As String, X As Variant
    On Error Resume Next
    Note "Colours"
    For i = 0 To 15: s = s & Hex$(QBColor(i)) & " ": Next
    R "QBColor 0 to 15", s
    Err.Clear: X = Empty: X = QBColor(16): R "QBColor(16)", X
    Err.Clear: X = Empty: X = QBColor(-1): R "QBColor(-1)", X
    Err.Clear: X = Empty: X = QBColor(3.5): R "QBColor(3.5)", X
    Err.Clear: X = Empty: X = QBColor("7"): R "QBColor(text 7)", X
    Err.Clear: X = Empty: X = QBColor(Null): R "QBColor(Null)", X
    R "RGB(1, 2, 3)", RGB(1, 2, 3)
    R "RGB(255, 255, 255)", RGB(255, 255, 255)
    R "RGB(300, 1000, 32767)", RGB(300, 1000, 32767)
    Err.Clear: X = Empty: X = RGB(-1, 0, 0): R "RGB(-1, 0, 0)", X
    Err.Clear: X = Empty: X = RGB(0, 0, -1): R "RGB(0, 0, -1)", X
    Err.Clear: X = Empty: X = RGB(40000, 0, 0): R "RGB(40000, 0, 0)", X
    Err.Clear: X = Empty: X = RGB("12", 1.5, 2.5): R "RGB(text 12, 1.5, 2.5)", X
    R "IMEStatus", IMEStatus
    R "TypeName(IMEStatus)", TypeName(IMEStatus)
End Sub

Private Sub Env()
    Dim X As Variant, i As Long, n As Long, k As String, isFound As Boolean
    On Error Resume Next
    Note "Environ"
    R "windir", LCase$(Environ("WinDir")): R "windir$", LCase$(Environ$("  windir "))
    R "TypeName", TypeName(Environ("windir")): R "TypeName of none", TypeName(Environ("no such name"))
    R "none", Environ("no such name")
    Err.Clear: X = Empty: X = Environ(""): R "empty", X
    Err.Clear: X = Empty: X = Environ("  "): R "blanks", X
    Err.Clear: X = Empty: X = Environ(0): R "0", X
    Err.Clear: X = Empty: X = Environ(-1): R "-1", X
    Err.Clear: X = Empty: X = Environ(Null): R "Null", X
    Err.Clear: X = Empty: X = Environ(Empty): R "Empty", X
    Err.Clear: X = Empty: X = Environ("1"): R "text 1", X
    Err.Clear: X = Empty: X = Environ(255): R "255", X
    Err.Clear: X = Empty: X = Environ("windir="): R "windir=", X
    For i = 1 To 254
        k = Environ(i)
        If k = "" Then Exit For
        If Left$(k, 1) = "=" Then R "starts with =", k
        If LCase$(Left$(k, 7)) = "windir=" Then isFound = True
        n = n + 1
    Next
    R "windir in the list", isFound: R "more than 10", n > 10
    R "Environ(1.4) = Environ(1)", Environ(1.4) = Environ(1)
    R "Environ(1.6) = Environ(2)", Environ(1.6) = Environ(2)
    R "SetEnvironmentVariable", SetEnvW(StrPtr("UBETESTVAR"), StrPtr("new"))
    R "seen afterwards", Environ("UBETESTVAR")
End Sub

Private Sub Settings()
    Dim X As Variant, V As Variant, i As Long
    On Error Resume Next
    Note "Settings"
    DeleteSetting APPNAME
    Err.Clear: X = Empty: X = GetSetting(APPNAME, "S", "K"): R "none", X
    Err.Clear: X = Empty: X = GetSetting(APPNAME, "S", "K", "dflt"): R "none, a default", X
    Err.Clear: X = Empty: X = GetSetting(APPNAME, "S", "K", 12): R "none, default 12", X
    Err.Clear: X = Empty: X = GetSetting(APPNAME, "S", "K", Null): R "none, default Null", X
    Err.Clear: X = Empty: X = GetAllSettings(APPNAME, "S"): R "all of none", X
    Err.Clear: SaveSetting APPNAME, "S", "K", "one": R "Save", GetSetting(APPNAME, "s", "k")
    Err.Clear: SaveSetting APPNAME, "S", "Second", "two" & vbCrLf & "lines = [x] \ ": R "Save lines", GetSetting(APPNAME, "S", "Second")
    Err.Clear: SaveSetting APPNAME, "S", "K", "1 again": R "Save again", GetSetting(APPNAME, "S", "K")
    Err.Clear: SaveSetting APPNAME, "S", "Empty", vbNullString: R "Save nothing", GetSetting(APPNAME, "S", "Empty", "d")
    Err.Clear: SaveSetting APPNAME, "T", "n", 12.5: R "Save a number", GetSetting(APPNAME, "T", "n")
    Err.Clear: V = Empty: V = GetAllSettings(APPNAME, "S"): R "TypeName of all", TypeName(V)
    R "bounds", LBound(V, 1) & " " & UBound(V, 1) & " " & LBound(V, 2) & " " & UBound(V, 2)
    For i = 0 To UBound(V, 1): R "  " & i, V(i, 0) & "|" & V(i, 1): Next
    Err.Clear: X = Empty: SaveSetting "", "S", "K", "x": R "no program", X
    Err.Clear: X = Empty: SaveSetting APPNAME, "", "K", "x": R "no section", X
    Err.Clear: X = Empty: SaveSetting APPNAME, "S", "", "x": R "no key", X
    Err.Clear: X = Empty: X = GetSetting(APPNAME, "S", ""): R "Get without a key", X
    Err.Clear: X = Empty: X = GetAllSettings(APPNAME, ""): R "all without a section", X
    Err.Clear: X = Empty: DeleteSetting APPNAME, "S", "nokey": R "Delete nokey", X
    Err.Clear: DeleteSetting APPNAME, "S", "Second": R "Delete Second", GetSetting(APPNAME, "S", "Second", "gone")
    Err.Clear: X = Empty: DeleteSetting APPNAME, , "K": R "Delete without a section", X
    Err.Clear: X = Empty: DeleteSetting APPNAME, "nosect": R "Delete nosect", X
    Err.Clear: DeleteSetting APPNAME, "T": R "Delete T", GetSetting(APPNAME, "T", "n", "gone")
    Err.Clear: DeleteSetting APPNAME: R "Delete all", GetSetting(APPNAME, "S", "K", "gone")
    Err.Clear: X = Empty: DeleteSetting APPNAME: R "Delete all again", X
End Sub

Private Sub Shells()
    Dim X As Variant
    On Error Resume Next
    Note "Shell"
    Err.Clear: X = Empty: X = Shell("cmd.exe /c exit", vbHide): R "TypeName", TypeName(X): R "id > 0", X > 0
    Err.Clear: X = Empty: X = Shell("no such program.exe"): R "no such program", X
    Err.Clear: X = Empty: X = Shell("C:\no such folder\x.exe"): R "no such folder", X
    Err.Clear: X = Empty: X = Shell(""): R "empty", X
    Err.Clear: X = Empty: X = Shell("cmd.exe /c exit", 10): R "style 10", X
    Err.Clear: X = Empty: X = Shell("cmd.exe /c exit", -1): R "style -1", X
    Err.Clear: X = Empty: X = Shell(Null): R "Null", X
    Err.Clear: X = Empty: X = Shell("C:\Windows"): R "a folder", X
    Err.Clear: X = Empty: X = Shell("C:\Windows\win.ini"): R "no program", X
End Sub

Private Sub E(ByVal What As String, ByVal N As Long)
    Err.Clear
    R What, N
End Sub

Private Sub Deep()
10  Err.Raise 5
End Sub

Private Sub DeepNoLines()
    Err.Raise 5
End Sub

Private Sub DeepKeeps()
    On Error Resume Next
70  Err.Raise 5
    E "Erl in it", Erl
End Sub

Private Sub Handler()
    On Error GoTo H
100 Err.Raise 5
    Exit Sub
H:
    E "Erl in the handler", Erl
    DeepKeeps
    E "Erl after a call that had its own", Erl
    Err.Clear
    E "Erl after Err.Clear", Erl
End Sub

Private Sub Lines()
    Dim i As Long
    Note "Erl"
    E "at first", Erl
    On Error Resume Next
    Err.Raise 5: E "before any line number", Erl
20  i = 1
    Err.Raise 5: E "after line 20", Erl
30  Err.Raise 5: E "on line 30", Erl
    Err.Clear: E "after Err.Clear", Erl
40  Deep: E "Deep raises on its line 10, called on 40", Erl
    Err.Clear
50  DeepNoLines: E "DeepNoLines, called on 50", Erl
    On Error Resume Next: E "after On Error", Erl
    Handler
    GoTo 90
80  Err.Raise 5: E "on line 80", Erl: GoTo Done
90  Err.Clear
    Err.Raise 5: E "after line 90, by GoTo", Erl
    GoTo 80
Done:
    Err.Raise 5: E "after 90, came from 80", Erl
    If i = 1 Then
200     i = 2
    End If
    Err.Raise 5: E "after line 200 in an If", Erl
    R "TypeName", TypeName(Erl)
End Sub

Public Sub Main()
    Dim s As String, t As Variant
    On Error Resume Next
    OpenReport
    Colours
    Env
    Settings
    Shells
    Lines
    Err.Clear: Beep: R "Beep", Err.Number
    R "DoEvents", DoEvents
    Err.Clear: DoEvents: R "DoEvents as a statement", Err.Number
    R "Error$(5)", Error$(5): R "Error(1000)", Error(1000): Err.Raise 11: s = Error$: t = Error: Err.Clear: R "Error$", s: R "Error", t
    s = Error$: R "Error$ without an error", s: R "TypeName(Error)", TypeName(Error(5)): R "Error$(0)", Error$(0)
    s = "?": s = Error$(70000): R "Error$(70000)", s: Err.Clear: s = Error$(-1): R "Error$(-1)", s
    CloseReport
End Sub
