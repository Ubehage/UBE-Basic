Attribute VB_Name = "ConsoleWindow"
Option Explicit
' The Console object in a window of its own (Windows): started without standard handles, it types keys into its own console and looks
' at what the screen holds. What it finds goes to ConsoleWindow.txt in the program's folder; the last line gives the number of
' faults. Run it with an argument to make it wait for a key at the end (to look at the colors).

Private Declare Function GetStdHandle Lib "kernel32" (ByVal Which As Long) As LongPtr
Private Declare Function GetConsoleWindow Lib "kernel32" () As LongPtr
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal Handle As LongPtr, ByRef Mode As Long) As Long
Private Declare Function WriteConsoleInputW Lib "kernel32" (ByVal Handle As LongPtr, ByVal Records As LongPtr, ByVal Count As Long, ByRef Done As Long) As Long
Private Declare Function GetConsoleScreenBufferInfo Lib "kernel32" (ByVal Handle As LongPtr, ByVal Info As LongPtr) As Long

Private Faults As Long
Private Checks As Long

Private Sub Check(What As String, Got As String, Wanted As String)
    Checks = Checks + 1
    If Got = Wanted Then
        Print #1, "ok    " & What & ": " & Got
    Else
        Faults = Faults + 1
        Print #1, "WRONG " & What & ": " & Got & ", not " & Wanted
    End If
End Sub

Private Sub Key(ByVal Vk As Integer, ByVal Char As Long, Optional ByVal State As Long, Optional ByVal Repeat As Integer = 1, Optional ByVal Down As Long = 1)
    Dim r(0 To 9) As Integer, n As Long, p As LongPtr
    r(0) = 1
    r(2) = Down
    r(4) = Repeat
    r(5) = Vk
    If Char > 32767 Then r(7) = Char - 65536 Else r(7) = Char
    r(8) = State
    p = VarPtr(r(0))
    WriteConsoleInputW GetStdHandle(-10), p, 1, n
End Sub

Private Sub TypeText(Text As String)
    Dim i As Long, u As Long
    For i = 1 To Len(Text)
        u = AscW(Mid$(Text, i, 1)) And 65535
        If u = 13 Then Key 13, 13 Else If u = 26 Then Key 90, 26, 8 Else Key 0, u
        Key 0, u, 0, 1, 0
    Next
End Sub

Private Function Codes(K As String) As String
    Dim i As Long
    For i = 1 To Len(K)
        If i > 1 Then Codes = Codes & " "
        Codes = Codes & (AscW(Mid$(K, i, 1)) And 65535)
    Next
End Function

Private Function NextKey() As String
    NextKey = Codes(Console.InKey())
End Function

Private Function Attr() As String
    Dim info(0 To 10) As Integer
    GetConsoleScreenBufferInfo GetStdHandle(-11), VarPtr(info(0))
    Attr = Hex$(info(4))
End Function

Private Function Vt() As Long
    Dim m As Long
    GetConsoleMode GetStdHandle(-11), m
    Vt = m And 4
End Function

Sub Main()
    Dim s As String, own As String, i As Long, c As Console
    Open App.Path & "\ConsoleWindow.txt" For Output As #1
    Check "no window before Show", CStr(GetConsoleWindow() = 0), "True"
    Console.Show
    Check "window after Show", CStr(GetConsoleWindow() <> 0), "True"

    Check "no key", NextKey(), ""
    Key 38, 0, 256
    Key 112, 0
    Key 112, 0, 16
    Key 113, 0, 8
    Key 114, 0, 2
    Key 122, 0
    Key 123, 0, 16
    Key 37, 0, 256 + 8
    Key 33, 0, 256 + 4
    Key 36, 0, 256 + 2
    Key 36, 0, 2            ' a number typed with Alt: nothing
    Key 18, 233, 0, 1, 0    ' and its character when Alt goes up
    Key 16, 0, 16           ' Shift alone
    Key 65, 97, 2
    Key 69, &H20AC&, 1 + 8  ' AltGr+E
    Key 9, 9
    Key 9, 9, 16
    Key 13, 13
    Key 8, 8
    Key 27, 27
    Key 65, 97, 0, 3
    Key 0, &HD83D&
    Key 0, &HDE00&
    s = ""
    For i = 1 To 26
        s = s & "|" & NextKey()
    Next
    Check "keys", s, "|0 72|0 59|0 84|0 95|0 106|0 133|0 136|0 115|0 132|0 151|233|0 30|8364|9|0 15|13|8|27|97|97|97|55357 56832||||"
    Key 40, 0, 256
    Check "ReadKey", Codes(Console.ReadKey()), "0 80"

    TypeText "Wörld €" & vbCr & "x"
    Check "ReadLine", Console.ReadLine(), "Wörld €"
    Check "key after the line", NextKey(), "120"
    TypeText vbCr
    Check "AtEnd", CStr(Console.AtEnd()), "False"
    Check "empty line", "[" & Console.ReadLine() & "]", "[]"

    own = Attr()
    Console.Color 14, 1
    Check "Color 14, 1", Attr(), "1E"
    Console.WriteLine "yellow on blue"
    Console.Color 12
    Check "Color 12", Attr(), "1C"
    Console.Color , 2
    Check "Color , 2", Attr(), "2C"
    On Error Resume Next
    Console.Color 16, 3
    Check "Color 16", Err.Number & " " & Attr(), "5 2C"
    Err.Clear
    Console.ColorRGB -1
    Check "ColorRGB -1", Err.Number & " " & Attr(), "5 2C"
    On Error GoTo 0
    Check "sequences off", CStr(Vt()), "0"
    Console.ColorRGB RGB(250, 128, 0), RGB(40, 0, 90)
    Check "sequences on", CStr(Vt()), "4"
    Console.WriteLine "orange on violet"
    Console.Color 15
    Console.WriteLine "white on violet"
    Check "still on", CStr(Vt()), "4"
    Console.Color 14, 1
    Check "sequences off again", Vt() & " " & Attr(), "0 1E"
    Console.ColorRGB , RGB(0, 90, 0)
    Console.WriteLine "yellow on green"
    Console.ResetColor
    Check "ResetColor", Vt() & " " & Attr(), "0 " & own
    Console.WriteLine "the console's own: Ωж漢 😀"

    TypeText Chr$(26) & vbCr
    Check "Ctrl+Z", CStr(Console.AtEnd()), "True"
    On Error Resume Next
    s = "kept"
    s = Console.ReadLine()
    Check "ReadLine at the end", Err.Number & " " & s, "62 kept"
    Err.Clear
    s = Console.ReadKey()
    Check "ReadKey at the end", Err.Number & " " & s, "62 kept"
    Err.Clear
    If Command$ <> "" Then
        Console.WriteLine "faults: " & Faults
        i = Timer
        Do While Timer < i + 20: Loop
    End If

    Console.Close
    Check "closed", CStr(GetConsoleWindow() = 0) & " " & GetStdHandle(-11), "True 0"
    Console.WriteLine "x"
    Check "WriteLine after Close", CStr(Err.Number), "91"
    Err.Clear
    Set c = New Console
    c.Show
    Console.Show
    Set c = Nothing
    Check "still shown", CStr(GetConsoleWindow() <> 0), "True"
    TypeText "again" & vbCr
    Check "a new window's input", Console.ReadLine(), "again"
    Set Console = Nothing
    Check "closed by Nothing", CStr(GetConsoleWindow() = 0), "True"
    Check "error", CStr(Err.Number), "0"
    Print #1, Checks & " checks, " & Faults & " wrong"
    Close #1
    On Error GoTo 0
    Console.Show
    If Command$ = "error" Then Error 5      ' its message comes in a box, not in the window that closes
End Sub
