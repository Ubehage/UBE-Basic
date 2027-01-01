Attribute VB_Name = "Judge"
' Which changes of the declarations a stopped program can take (compiler/ChangeJudge.bas), from two texts that the compiler's front end reads (README.md).
Option Explicit
Private mGood As Long, mWrong As Long
Private mKind As String               ' "module" or "class": of the texts that come

Sub Main()
    Dim v As Variant
    Console.Show
    mKind = "module"
    Asks "Public A As Long", "Public A As Integer", "1<1 the declaration of A has changed"
    Asks "Public A As Long", "Private  a  AS  long, B As String ' x", ""
    Asks "Public A As Long", "Public A&", ""
    Asks "Public A", "Public A As Variant", ""
    Asks "Public A(1 To 3) As Long", "Public A(1 To 4) As Long", "1<1 the declaration of A has changed"
    Asks "Public A(1 To 3) As Long", "Const N = 3/Public A(1 To N) As Long", ""
    Asks "Public A(1 To 3) As Long", "Public A(1 To None) As Long", ""
    Asks "Public A(3) As Long", "Option Base 1/Public A(0 To 3) As Long", ""
    Asks "Public A(1 To 3) As Long", "Public A As Long", "1<1 the declaration of A has changed"
    Asks "Public A As New Collection", "Public A As Collection", ""
    Asks "Public A As VBA.Collection", "Public A As Collection", ""
    Asks "Public A As Collection", "Public A As Object", "1<1 the declaration of A has changed"
    Asks "Public A As Collection", "Public A As NoSuchThing", ""
    Asks "Public A As String", "Public A As String * 5", "1<1 the declaration of A has changed"
    Asks "Const N = 5/Public A As String * N", "Const N = 5/Public A As String * 5", ""
    Asks "DefInt A-Z/Public A", "DefInt A-Z/Public A As Integer", ""
    Asks "DefInt A-Z/Public A", "DefLng A-Z/Public A", "2<2 the declaration of A has changed"
    Asks "Public A As Long", "Public B As Long/Public A As Long", ""
    Asks "Public A As Long/Public B As Long", "Public C As Byte/Public B As Byte/Public A As Long", "2<2 the declaration of B has changed"
    Asks "Public A As Long/Public B As Long", "Public A As Long", ""
    Asks "Public A As Long, _/    B As Long", "Public A As Long, _/    B As Byte", "*the declaration of B has changed"
    Asks "Const A = 1/Declare Sub S Lib ""x"" (ByVal A As Long)", "Const A = 2/Declare Sub S Lib ""x"" (ByVal A As Integer)", ""
    Asks "Public A As Long", "Public A As Long/Public PerThread B As Long", "2< the PerThread variable B is new"
    ' (its place in the blocks of the threads stays when it goes)
    Asks "Public A As Long", "Public A As Long/Public PerThread B As Long", "", "Public A As Long/Public PerThread B As Long"
    Asks "Public A As Long", "Public A As Long/Public PerThread B As String", "2< the declaration of B has changed", "Public A As Long/Public PerThread B As Long"
    Asks "Public A As Long", "Public A As Long/Public PerThread C As Long", "2< the PerThread variable C is new", "Public A As Long/Public PerThread B As Long"
    Asks "Public A As Long", "Public A As Long/Public B As String", "", "Public A As Long/Public PerThread B As Long"
    ' ---- the other branch of a #If (the first judge, which read the text alone, asked for a restart here)
    Asks "#If Linux Then/Public A As Long/#Else/Public A As String/#End If", "#If Linux Then/Public A As Long/#Else/Public A As String ' here/#End If", ""
    Asks "#If Linux Then/Public A As Long/#Else/Public A As String/#End If", "#If Linux Then/Public A As Byte/#Else/Public A As String/#End If", ""
    Asks "#If Linux Then/Public A As Long/#Else/Public A As String/#End If", "#If Linux Then/Public A As Long/#Else/Public A As Byte/#End If", "4<4 the declaration of A has changed"
    ' ---- Types and Enums
    Asks "Type T/    X As Long/End Type", "Type T/    X As Integer/End Type", "1<1 the Type T has changed"
    Asks "Type T/    X As Long/End Type", "Type T/    X As Long  ' how far/End Type", ""
    Asks "Type T/    X As Long/End Type", "Type T/    X As Long/    Y As Long/End Type", "1<1 the Type T has changed"
    Asks "Type T/    X As Long/End Type", "Type U/    X As Long/End Type", ""
    Asks "Type T/    X As Long/End Type/Public A As T", "' one/Type T/    X As Long/End Type/Public A As T", ""
    Asks "Enum E/    One/End Enum/Public A As E", "Enum E/    One/    Two/End Enum/Public A As E", ""
    Asks "Enum E/    One/End Enum/Public A As E", "Enum E/    One/End Enum/Public A As Long", ""
    ' ---- procedures: "s:" the problem is one while S runs
    Asks "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long)/Dim X As Byte/End Sub", "2<2 m.s: the declaration of X has changed"
    Asks "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long)/If A Then/Dim X As Byte/End If/End Sub", "3<2 m.s: the declaration of X has changed"
    Asks "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long)/Dim Y As Byte/End Sub", ""
    Asks "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long, B)/Dim X As Long/End Sub", "1<1 m.s: the declaration of S has changed, and it is running"
    Asks "Sub S(A As Long)/Dim X As Long/End Sub", "Public  Sub S(a&)/Dim X As Long/End Sub", ""
    Asks "Function S(Optional A As Long = 3) As Long/End Function", "Function S(Optional A As Long = 4) As Byte/End Function", "1<1 m.s: the declaration of S has changed, and it is running"
    Asks "Function S(Optional A As Long = 3, Optional B As String) As Long/End Function", "Function S&(Optional A As Long = 4, Optional B$)/End Function", ""
    Asks "Function S()/End Function", "Function S() As Variant/End Function", ""
    Asks "Function S()/End Function", "Function S() As Long/End Function", "1<1 m.s: the declaration of S has changed, and it is running"
    Asks "DefLng A-Z/Function S(A)/End Function", "DefLng A-Z/Function S(A As Long) As Long/End Function", ""
    Asks "Property Let P(V As Long)/End Property", "Property Let P(V As Byte)/End Property", "1<1 m.p: the declaration of P has changed, and it is running"
    Asks "Sub S()/Dim X: X = 1/End Sub", "Sub S()/Dim X: X = 2/End Sub", ""
    Asks "Sub S()/Static X/End Sub", "Sub S()/Static X As Long/End Sub", "2<2 the declaration of X has changed"
    Asks "Sub S()/End Sub", "Sub S()/Static X As Long/End Sub", ""
    mKind = "class"
    Asks "Public A As Long", "Public B As Long/Public A As Long", ""
    Asks "Public A As Long", "Private WithEvents B As Bell/Public A As Long", "1< B is new, and WithEvents: the objects that exist have no place for its events"
    Asks "Private WithEvents B As Bell/Public A As Long", "Public A As Long", "<1 B is WithEvents and is gone: the objects that exist still get its events"
    Asks "Private WithEvents B As Bell/Public A As Long", "Public A As Long/Sub S(/End Sub", ""
    Asks "Private WithEvents B As Bell", "Private B As Bell", "1<1 the declaration of B has changed"
    Asks "Public A As Long", "Public A As Long ' the first", ""
    Asks "Public Event E()", "Public Event E()/Public Event F()", "1,2<1 the events of M have changed"
    Asks "Public A As Long", "Public Event E()/Public A As Long", "1< the events of M have changed"
    Asks "Public Event E()/Public A As Long", "Public A As Long", "<1 the events of M have changed"
    Asks "Public A As Long", "Implements Face/Public A As Long/Private Sub Face_Show()/End Sub", "1< what M implements has changed"
    Asks "Sub S()/Dim X As Long/End Sub", "Sub S()/Dim X As Byte/End Sub", "2<2 m.s: the declaration of X has changed"
    For Each v In Array("Dim", "Dim A As", "Type", "Sub", "Sub (", "Private", "Dim ,", "Dim A(", "Dim )", "Static", "Dim A As New", "'", "End Type", "Dim A As String *")
        Asks "Public B As Long", v & "/Public B As Long", ""
    Next
    Speed 500
    Speed 5000
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

Private Function Place(ByVal Name As String) As String
    Place = "judge" & PathSeparator() & Name
End Function

' The declarations of a project with the text Code in its module or class M.
Private Function Declares(ByVal Code As String, ByRef Said As String) As String
    Dim f As Compilation, head As String
    Code = Replace(Code, "/", vbCrLf)
    ForgetTexts
    PutText Place("P.ube"), "Type=Exe" & vbCrLf & IIf(mKind = "class", "Class", "Module") & "=M; M.src" & vbCrLf & "Class=Bell; Bell.cls" & vbCrLf & "Class=Face; Face.cls" & vbCrLf & _
        "Module=Start; Start.bas" & vbCrLf & "Startup=""Sub Main""" & vbCrLf & "Name=""P""" & vbCrLf
    PutText Place("Start.bas"), "Attribute VB_Name = ""Start""" & vbCrLf & "Sub Main()" & vbCrLf & "End Sub" & vbCrLf
    PutText Place("Bell.cls"), ClassHead("Bell") & "Public Event Rings()" & vbCrLf
    PutText Place("Face.cls"), ClassHead("Face") & "Public Sub Show()" & vbCrLf & "End Sub" & vbCrLf
    If mKind = "class" Then head = ClassHead("M") Else head = "Attribute VB_Name = ""M""" & vbCrLf
    PutText Place("M.src"), head & Code & vbCrLf
    Said = Analyse(Place("P.ube"), False, 4, f)
    Declares = DeclarationsOf(f)
End Function

Private Function ClassHead(ByVal Name As String) As String
    ClassHead = "VERSION 1.0 CLASS" & vbCrLf & "BEGIN" & vbCrLf & "  MultiUse = -1  'True" & vbCrLf & "END" & vbCrLf & "Attribute VB_Name = """ & Name & """" & vbCrLf
End Function

' Expected: "lines now<lines of the program [procedure:] why"; with * the lines are not looked at. The lines count from the first of the text. First: what it
' was before Was.
Private Sub Asks(ByVal Was As String, ByVal Now1 As String, ByVal Expected As String, Optional ByVal First As String)
    Dim a As String, b As String, saidA As String, saidB As String, got As String, rows() As String, w() As String, k As Long, n As Long
    a = Declares(Was, saidA)
    If First <> "" Then a = WithGone(Declares(First, saidB), a)
    b = Declares(Now1, saidB)
    n = IIf(mKind = "class", 5, 1)
    rows = Split(ChangeProblems(a, b, saidB = ""), vbLf)
    For k = 0 To UBound(rows) - 1
        w = Split(rows(k), vbTab)
        If got <> "" Then got = got & " + "
        got = got & Less(w(1), n) & "<" & Less(w(2), n) & " " & IIf(w(3) = "", "", w(3) & ": ") & w(4)
    Next
    If saidA <> "" Then got = "the first text is wrong: " & saidA
    If Left$(Expected, 1) = "*" Then If InStr(got, " ") > 0 Then got = "*" & Mid$(got, InStr(got, " ") + 1)
    If got = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & Was & " -> " & Now1 & ": [" & got & "], not [" & Expected & "]  " & saidB
End Sub

Private Function Less(ByVal Lines As String, ByVal N As Long) As String
    Dim w() As String, k As Long
    w = Split(Lines, ",")
    For k = 0 To UBound(w): w(k) = CStr(Val(w(k)) - N): Next
    Less = Join(w, ",")
End Function

Private Sub Speed(ByVal N As Long)
    Dim a As String, b As String, k As Long, s As String, said As String, t As Double, u As Double, s2 As String
    mKind = "module"
    For k = 1 To N: s = s & "Public V" & k & " As Long/": Next
    For k = 1 To 19000 \ 10: s2 = s2 & "Sub S" & k & "()/Dim A As Long/A = 1/A = 2/A = 3/A = 4/A = 5/A = 6/A = 7/End Sub/": Next
    a = Declares(s & s2, said)
    t = Timer
    b = Declares("' a line more/" & Replace(s, "V" & N & " As Long", "V" & N & " As Byte") & s2, said)
    u = Timer
    s = ChangeProblems(a, b, True)
    Console.WriteLine N & " variables, 19000 lines: read in " & CLng((u - t) * 1000) & " ms, compared in " & CLng((Timer - u) * 1000) & " ms"
    If s Like "*" & vbTab & "the declaration of V" & N & " has changed" & vbLf Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG: " & Left$(s, 300)
End Sub
