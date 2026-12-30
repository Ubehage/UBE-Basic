Attribute VB_Name = "Definitions"
' Where names are declared (Shift+F2): every name in demo/Names.bas that is asked for gives a file and a line.
Option Explicit

Private mGood As Long, mBad As Long
Private mModel As CodeModel, mDoc As ModuleDoc

Public Sub Main()
    Dim said As String
    Console.Show
    Set mModel = New CodeModel
    Look "tests/step11/ide/demo/Demo.ube", "Names"
    Ask "GetTickCount()", "GetTick", "Names.bas(4)"
    Ask "If Size > MOST", "MOST", "Names.bas(5)"
    Ask "If Size > MOST", "Size", "Names.bas(13)"
    Ask "GoTo TooLong", "TooLong", "Names.bas(30)"
    Ask "TooLong:", "TooLong", "Names.bas(30)"
    Ask "t.First.X = Colour.clRed", "t", "Names.bas(15)"
    Ask "t.First.X = Colour.clRed", "First", "Names.bas(8)"
    Ask "t.First.X = Colour.clRed", "X", "Start.bas(6)"
    Ask "t.First.X = Colour.clRed", "Colour", "Start.bas(10)"
    Ask "t.First.X = Colour.clRed", "clRed", "Start.bas(11)"
    Ask "= clGreen) As String", "clGreen", "Start.bas(12)"
    Ask "= clGreen) As String", "Colour ", "Start.bas(10)"
    Ask "mCount = mCount +", "mCount", "Names.bas(6)"
    Ask "Dim t As Pair", "Pair", "Names.bas(7)"
    Ask "Dim t As Pair", "Counter", "Counter.cls(1)"
    Ask "Dim t As Pair", "FMain", "FMain.frm(1)"
    Ask "c.Add t.Second1", "Add", "Counter.cls(15)"
    Ask "c.Add t.Second1", "Second1", "Names.bas(9)"
    Ask ".Label = Pick", "Label", "Start.bas(8)"
    Ask ".Label = Pick", "Pick", "Names.bas(13)"
    Ask "box.Label1.Caption", "box", "Names.bas(15)"
    Ask "box.Label1.Caption", "Label1", "FMain.frm(1)"
    Ask "box.Label1.Caption", "Caption", "Label.cls"
    Ask "calls = Start.Twice", "calls", "Names.bas(16)"
    Ask "calls = Start.Twice", "Start", "Start.bas(1)"
    Ask "calls = Start.Twice", "Twice", "Start.bas(28)"
    Ask "calls = Start.Twice", "Value", "Counter.cls(20)"
    Ask "VBA.Left(Left, Size)", "Left(", "Strings.bas"
    Ask "VBA.Left(Left, Size)", "Left,", "Names.bas(13)"
    Ask "VBA.Left(Left, Size)", "Mid$", "Strings.bas"
    Ask "Debug.Print Left(Left, 1)", "Left(", "Strings.bas"
    Ask "Debug.Print Left(Left, 1)", "Left,", "Names.bas(13)"
    Ask "Debug.Print Left(Left, 1)", "Number", "ErrObject.cls"
    Ask "Debug.Print Left(Left, 1)", "App", "App.cls"
    Ask "Debug.Print Left(Left, 1)", "Path", "App.cls"
    Ask "Debug.Print Left(Left, 1)", "Len", "Strings.bas"
    Ask "Set box = FMain", "FMain", "FMain.frm(1)"
    Ask "Right = Trim", "Right", "Names.bas(36)"
    Ask "Right = Trim", "Trim", "Names.bas(6)"
    Ask "Print Right(Trim(", "Right(", "Strings.bas"
    Ask "Print Right(Trim(", "Trim(", "Strings.bas"
    Ask "Print Right(Trim(", "Right)", "Names.bas(36)"
    Ask "Pick = 1: Twice", "Pick", "Names.bas(43)"
    Ask "Print Pick(", "Pick(", "Names.bas(13)"
    Ask "Print Pick(", "Pick)", "Names.bas(43)"
    Ask "Print Pick(", "Twice(", "Start.bas(28)"
    Ask "Print Pick(", "Twice)", "Names.bas(43)"
    Ask "Names.Pick(", "Pick(", "Names.bas(13)"
    If Dir$("temp/library/changed/Strings.bas") = "" Then Console.WriteLine "(tests/step10/library/make-copies.sh first: nothing was asked about Library=)" Else Libraries
    Console.WriteLine mGood & " good, " & mBad & " wrong"
End Sub

' Checks the project File and takes its module Name to ask about. The messages of the check.
Private Function Look(ByVal File As String, ByVal Name As String) As String
    Dim p As ProjectDoc, missing As String, f As Compilation, d As ModuleDoc
    Set p = New ProjectDoc
    Look = p.Load(FullPath(CurDir$, File), missing)
    If Look <> "" Then Console.WriteLine Look: Exit Function
    Look = Analyse(p.PlaceForCompiler, PathSeparator() = "/", 4, f)
    Console.WriteLine File & ": " & IIf(Look = "", "no messages", Look)
    For Each d In p.Docs
        If d.Name = Name Then Set mDoc = d
    Next
    missing = mDoc.OpenText()
    If Not f Is Nothing Then Set mModel.Compiled = f
End Function

' Projects with a library of their own (Library=, tests/step10/library): the names lead into it; one that does not fit gives a message, and the next check is
' as good as the first.
Private Sub Libraries()
    Dim k As Long
    For k = 1 To 3
        Look "tests/step10/library/Copy.ube", "LibUse"
        AskPath "Space(3)", "Space", "temp/library/changed/Strings.bas"
        Told "Gone", "was not found", "library/nothing"
        Told "Old", "has no Runtime.StrConcat", "library/old"
        Told "Torn", "Strings.bas was not found", "library/torn"
        Look "tests/step10/library/Normal.ube", "LibUse"
        AskPath "Space(3)", "Space", "std-lib/Strings.bas"
    Next
End Sub

Private Sub Told(ByVal Project As String, ByVal What As String, ByVal Folder As String)
    Dim s As String
    s = Replace(Look("tests/step10/library/" & Project & ".ube", "LibUse"), "\", "/")
    If InStr(s, ": error: ") > 0 And InStr(s, What) > 0 And InStr(s, Folder) > 0 And InStr(s, Project & ".ube(") > 0 Then
        mGood = mGood + 1
    Else
        mBad = mBad + 1
        Console.WriteLine "WRONG " & Project & ": " & s
    End If
End Sub

Private Sub AskPath(ByVal Line As String, ByVal What As String, ByVal Wanted As String)
    Dim k As Long, c As Long, path As String, at As Long, note As String
    For k = 0 To mDoc.Buffer.Count - 1
        c = InStr(mDoc.Buffer.Item(k), Line)
        If c > 0 Then Exit For
    Next
    mModel.Stand mDoc, k
    If mModel.DefinitionOf(What, k, c, path, at, note) Then path = Replace(FullPath("", path), "\", "/")
    If Right$(path, Len(Wanted)) = Wanted And at > 1 Then mGood = mGood + 1 Else mBad = mBad + 1: Console.WriteLine "WRONG " & What & ": " & path & "(" & at & "), wanted " & Wanted
End Sub

' The name What in the first line that has Line: its definition is to end with Wanted.
Private Sub Ask(ByVal Line As String, ByVal What As String, ByVal Wanted As String)
    Dim k As Long, c As Long, chain As String, path As String, at As Long, note As String, got As String
    For k = 0 To mDoc.Buffer.Count - 1
        c = InStr(mDoc.Buffer.Item(k), Line)
        If c > 0 Then c = InStr(c, mDoc.Buffer.Item(k), What) - 1: If c < 0 Then c = InStr(mDoc.Buffer.Item(k), What) - 1
        If c >= 0 And InStr(mDoc.Buffer.Item(k), Line) > 0 Then Exit For
    Next
    chain = ChainAt(mDoc.Buffer, k, c)
    mModel.Stand mDoc, k
    If mModel.DefinitionOf(chain, k, c, path, at, note) Then got = FilePart(path) & "(" & at & ")" Else got = "? " & note
    If Left$(got, Len(Wanted)) = Wanted Then
        mGood = mGood + 1
        If InStr(Wanted, "(") = 0 Then Console.WriteLine "      " & chain & " -> " & got & " " & note
    Else
        mBad = mBad + 1
        Console.WriteLine "WRONG " & Line & " / " & chain & ": " & got & ", wanted " & Wanted & " " & note
    End If
End Sub
