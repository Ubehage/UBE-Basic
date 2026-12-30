Attribute VB_Name = "FunctionNames"
Option Explicit
Option Console
' Variables, constants and members of an Enum with the names of VB6's own functions, those that VB6 takes itself: the nearest is meant, and
' the function where only it can be, or by its module.

Private Right As Long
Public Month As String
Private Const Hex As Long = 16
Private Enum Sides
    Top = 1
    Second = 2
End Enum
Private good As Long, wrong As Long

Sub Main()
    Console.Show
    Statements
    Calls
    Arrays
    Objects
    Clock
    Loops 3
    Console.WriteLine good & " good, " & wrong & " wrong"
End Sub

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    If CStr(Got) = CStr(Want) Then good = good + 1 Else wrong = wrong + 1: Console.WriteLine What & ": " & Got & ", not " & Want
End Sub

' the statement Mid and MidB beside a variable of any type
Private Sub Statements()
    Dim Mid As Long, s As String, v As Variant, f As String * 4
    Mid = 3
    s = "abcd": v = "abcd": f = "abcd"
    Mid(s, 2, 1) = "x"
    Mid$(s, 3) = "y"
    Mid(v, Mid, 1) = "z"
    Mid(f, 1, 1) = "q"
    Check "Mid statement", s & v & f & Mid, "axydabzdqbcd3"
    Check "Mid call", Mid(s, 2, 1) & Mid$(s, 3, 1) & Mid, "xy3"
    MidInText
    MidInVariant
    Dim MidB As Integer
    MidB = 7
    MidB(s, 1, 2) = "k"
    Check "MidB", s & MidB & LenB(MidB(s, 1, 4)), "kxyd74"
End Sub

Private Sub MidInText()
    Dim Mid As String
    Mid = "abcd"
    Mid(Mid, 2, 1) = "x"
    Check "Mid of Mid", Mid & Mid(Mid, 2, 2), "axcdxc"
End Sub

Private Sub MidInVariant()
    Dim Mid As Variant, s As String
    s = "abcd"
    Mid(s, 2, 1) = "x"
    Mid = Array(1, 2, 3)
    Mid(1) = 9
    Check "Variant Mid", s & Mid(1) & Mid(2), "axcd93"
End Sub

Private Sub Calls()
    Dim Left As Long, Format As String, Str As String, s As String
    s = "abcd"
    Left = 1
    Left = Left + 1
    Check "Left", Left(s, 2) & Left & Left$(s, 1), "ab2a"
    Check "by module", VBA.Left(s, 3) & Strings.Left(s, 1) & Strings.Left$(s, Left), "abcaab"
    Format = Format(1.5, "0")
    Check "Format", Format & Format$(3, "00"), "203"
    Str = "q"
    Check "Str", Str & Str$ & Str(5) & Str$(6), "qq 5 6"
    Right = 5
    Check "module variable", Right & Right("abc", 2) & Right$("abc", 1), "5bcc"
    Check "constant", Hex & Hex(255) & Hex$(Hex), "16FF10"
    Check "Enum", Second & Top & Sides.Second, "212"
    Month = "May"
    Check "Public", Month & Month(DateSerial(2026, 12, 29)) & FunctionNames.Month, "May12May"
    Dim IIf As Boolean, Rnd As Single
    IIf = True: Rnd = 2
    Check "IIf", IIf & IIf(IIf, 1, 2) & (Rnd(1) < 1) & Rnd, "True1True2"
    Dim VarPtr As Long
    VarPtr = 4
    Check "VarPtr", (VarPtr(VarPtr) <> 0) & VarPtr, "True4"
    Dim Trim As Variant
    Trim = 5
    On Error Resume Next
    s = Trim(" a ")
    Check "a Variant is no array", Err.Number, 13
End Sub

Private Sub Arrays()
    Dim Mid(1 To 5) As String, MidB(0 To 5, 0 To 5) As String, Split(3) As Long, i As Long, s As String
    Mid(2) = "x"
    i = 2
    MidB(i, 1) = "y"
    s = "abcd"
    Mid(s, 1, 1) = "k"
    Split(2) = 7
    Check "arrays", Mid(2) & MidB(2, 1) & Split(2) & UBound(Split) & s, "xy73kbcd"
    Check "by module", Strings.Split("a b", " ")(1) & Strings.Mid("abc", 2), "bbc"
End Sub

Private Sub Objects()
    Dim Join As New Collection, Error As Long, Err As Long, App As Long, vbRed As Long, Beep As Long
    Join.Add 4
    Check "Collection", Join(1) & Join.Count, "41"
    Error = 5: Err = 6: App = 7: vbRed = 8: Beep = 9
    On Error Resume Next
    Error 6
    Check "Error", Error & VBA.Err.Number & Err & App & vbRed & Beep, "566789"
    Check "Error$", Error$(6) = VBA.Error(6), True
End Sub

Private Sub Clock()
    Dim Time As Long, Now As Long, Year As Integer, Timer As Double
    Time = 5
    Let Now = 6
    Timer = 1.5
    Year = Year(DateSerial(2026, 1, 1))
    Bump Now
    Check "clock", Time & Now & Year & Timer & Len(Time$), "5142026" & 1.5 & "8"
End Sub

Private Sub Bump(ByRef V As Long)
    V = V + 8
End Sub

Private Sub Loops(ByVal Upto As Long)
    Dim Minute As Long, Day As Variant, n As Long, c As New Collection
    c.Add 2: c.Add 3
    For Minute = 1 To Upto
        n = n + Minute
    Next Minute
    For Each Day In c
        n = n * Day
    Next Day
    Check "loops", n, 36
End Sub
