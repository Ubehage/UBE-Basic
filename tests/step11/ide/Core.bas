Attribute VB_Name = "Core"
' Tests the parts of the IDE that have no window: Core <folder with sources>. It reads files only.
Option Explicit

' (the compiler's Driver has it: where a form's pictures are read from)
Public Function PieceAt(ByVal Path As String) As String
    PieceAt = Path
End Function
Private mGood As Long
Private mWrong As Long
Private mFiles As Long
Private mSame As Long
Private mLines As Long
Private mFormatted As Long
Private mTold As Long

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Ok Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What
End Sub

Public Sub Main()
    Console.Show
    Buffers
    Hidden
    KeptTexts
    Restarts
    ListedMistakes
    Speed
    Tidying
    Projects
    Walk Command$
    Check "files the same after reading and writing: " & mSame & " of " & mFiles, mSame = mFiles And mFiles > 0
    Console.WriteLine mFiles & " files, " & mLines & " lines, tidying would change " & mFormatted & ", LineCheck objects to " & mTold
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

' What the book has: for each row !new or .old, the time, the text and the line.
Private Function Listed(ByVal Book As MistakeBook) As String
    Dim k As Long
    For k = 0 To Book.Count - 1
        Listed = Listed & IIf(Book.IsNew(k), "!", ".") & Book.Stamp(k) & " " & Book.Text(k) & IIf(Book.LineNow(k) >= 0, ":" & Book.LineNow(k), "") & " "
    Next
End Function

Private Sub ListedMistakes()
    Dim m As MistakeBook, b As TextBuffer, el As Long, ec As Long, k As Long, t As Double, more As Boolean
    Set m = New MistakeBook: Set b = New TextBuffer
    b.Take "zero" & vbCrLf & "one" & vbCrLf & "two" & vbCrLf & "three"
    m.Begin False, "p": m.Add 1, "x", "a.bas", "a", 2, b, 1: m.Finish "1", "fine"
    Check "a mistake", Listed(m) = "!1 x:1 " And m.FirstError = 0
    m.Begin False, "p": m.Add 1, "x", "a.bas", "a", 2, b, 1: m.Finish "2", "fine"
    Check "the same once more is another row", Listed(m) = ".1 x:1 !2 x:1 " And m.FirstError = 1
    m.Begin True, "p": m.Add 1, "x", "a.bas", "a", 2, b, 1
    Check "the check adds nothing that is known", Not m.Finish("3", "") And m.Count = 2
    b.Change 0, 0, 0, 0, "new" & vbCrLf & "new" & vbCrLf, el, ec
    Check "the lines go with the text", Listed(m) = ".1 x:3 !2 x:3 " And m.HasMoved() And Not m.HasMoved()
    b.Change 3, 0, 3, 0, "before" & vbCrLf, el, ec
    Check "a line put in right before", Listed(m) = ".1 x:4 !2 x:4 "
    b.Change 4, 1, 4, 1, "q", el, ec
    Check "typing in the line", Listed(m) = ".1 x:4 !2 x:4 " And Not (m.HasMoved() And m.HasMoved())
    b.Undo el, ec: b.Undo el, ec
    Check "and back with Undo", Listed(m) = ".1 x:3 !2 x:3 "
    m.Begin True, "p": m.Add 1, "y", "a.bas", "a", 2, b, 0
    Check "the check: one is gone, another came", m.Finish("4", "") And Listed(m) = ".1 x:3 .2 x:3 !4 y:0 " And m.FirstNew = 2
    m.Begin True, "p": m.Add 1, "x", "a.bas", "a", 2, b, 0
    Check "the same words at another place are another mistake", m.Finish("4b", "") And Listed(m) = ".1 x:3 .2 x:3 !4b x:0 "
    m.Begin True, "other": more = m.Finish("5", "")
    Check "what the check alone knew goes", more And Listed(m) = ".1 x:3 .2 x:3 " And m.FirstNew = -1
    m.Begin False, "p": m.Finish "6", "fine"
    Check "without a mistake", Listed(m) = ".1 x:3 .2 x:3 !6 fine " And m.FirstError = -1
    m.Begin False, "p": m.Add 2, "w", "a.bas", "a", 2, b, 0: m.Finish "7", "fine"
    Check "only a warning", Listed(m) = ".1 x:3 .2 x:3 .6 fine !7 w:0 !7 fine "
    m.Begin False, "p": m.Add 1, "tool", "", "", 0, Nothing, 0: m.Finish "8", ""
    m.Begin True, "p": m.Finish "9", ""
    Check "the check knows nothing of tools", m.IsNew(m.Count - 1) And m.Text(m.Count - 1) = "tool" And m.LineNow(m.Count - 1) = -1
    m.Clear
    Check "cleared", m.Count = 0 And m.FirstNew = -1
    t = Timer
    For k = 1 To 1200
        m.Begin False, "p": m.Add 1, "n" & k, "a.bas", "a", 1, b, k Mod 4: m.Finish CStr(k), ""
    Next
    Check "1000 are kept", m.Count = 1000 And m.Text(0) = "n201" And m.Text(999) = "n1200" And m.FirstError = 999
    m.Begin False, "p"
    For k = 1 To 1500: m.Add 1, "m" & k, "a.bas", "a", 1, b, 0: Next
    m.Finish "z", ""
    Check "of very many the first", m.Count = 1000 And m.Text(0) = "m1" And m.Text(999) = "m1000"
    Console.WriteLine "1200 compilations and one with 1500 mistakes: " & Format$((Timer - t) * 1000, "0") & " ms"
    t = Timer
    For k = 1 To 100: b.Change 0, 0, 0, 0, vbCrLf, el, ec: Next
    Console.WriteLine "100 lines put in before 1000 mistakes: " & Format$((Timer - t) * 1000, "0") & " ms"
    Check "they moved", m.LineNow(999) = 100
End Sub

Private Sub Buffers()
    Dim b As TextBuffer, l As Long, c As Long, k As Long, texts(0 To 400) As String, el As Long, ec As Long, l2 As Long, c2 As Long, s As String
    Set b = New TextBuffer
    b.Take "one" & vbCrLf & "two" & vbLf & "three" & vbCr & "four"
    Check "4 lines", b.Count = 4 And b.Item(1) = "two" And b.Item(2) = "three" And b.Item(3) = "four"
    Check "mixed line ends are kept", b.Whole() = "one" & vbCrLf & "two" & vbLf & "three" & vbCr & "four"
    b.Take ""
    Check "an empty text", b.Count = 1 And b.Whole() = ""
    b.Take "a" & vbCrLf
    Check "a last line end", b.Count = 2 And b.Whole() = "a" & vbCrLf
    b.Mark(0) = 2
    b.Change 0, 0, 0, 0, "new" & vbCrLf, el, ec
    Check "a mark goes with its line", b.Mark(1) = 2 And b.Mark(0) = 0 And el = 1 And ec = 0
    Rnd -1: Randomize 7
    b.Take "alpha beta" & vbCrLf & "gamma" & vbCrLf & vbCrLf & "delta epsilon"
    texts(0) = b.Whole()
    For k = 1 To 400
        l = Int(Rnd * b.Count): c = Int(Rnd * (Len(b.Item(l)) + 1))
        l2 = l + Int(Rnd * 3): If l2 >= b.Count Then l2 = b.Count - 1
        c2 = Int(Rnd * (Len(b.Item(l2)) + 1)): If l2 = l And c2 < c Then c2 = c
        s = Choose(1 + Int(Rnd * 5), "x", "", "yy" & vbCrLf & "z", vbCrLf, "long text" & vbCrLf & vbCrLf & "q")
        b.Change l, c, l2, c2, s & k
        texts(k) = b.Whole()
    Next
    For k = 399 To 0 Step -1
        If Not b.Undo(l, c) Then Exit For
        If b.Whole() <> texts(k) Then Exit For
    Next
    Check "400 changes undone", k = -1 And Not b.Dirty And Not b.CanUndo
    For k = 1 To 400
        If Not b.Redo(l, c) Then Exit For
        If b.Whole() <> texts(k) Then Exit For
    Next
    Check "and done again", k = 401
    b.Take "": b.Change 0, 0, 0, 0, "a", l, c, True: b.Change 0, 1, 0, 1, "b", l, c, True
    Check "typing is one step", b.Undo(l, c) And b.Whole() = ""
    b.BeginGroup: b.Change 0, 0, 0, 0, "x": b.Change 0, 1, 0, 1, "y": b.EndGroup
    Check "a group is one step", b.Undo(l, c) And b.Whole() = "" And Not b.Dirty
End Sub

Private Function NewHidden(ByVal Text As String) As TextBuffer
    Set NewHidden = New TextBuffer
    NewHidden.HidesNotes = True
    NewHidden.Take Replace(Text, "/", vbCrLf)
End Function

' The text that the running program has, and how the lines moved since.
Private Sub KeptTexts()
    Dim b As TextBuffer, l As Long, c As Long, s As String, k As Long, n As Long, j As Long
    Set b = NewHidden("Dim A/Sub X()/Attribute X.VB_Description = ""d""/    One/    Two/    Three/End Sub/Sub Y()/    Four/    Five/End Sub/")
    Check "nothing kept yet", Not b.IsOther And b.Moves() = "" And b.LineShown(4) = 2
    b.Keep
    s = b.Whole()
    Check "kept", Not b.IsOther And b.Moves() = "" And b.LineShown(4) = 2 And b.LineThere(2) = 4
    b.Change 3, 4, 3, 7, "Twice"
    Check "an edited line is the same line", b.IsOther And b.Moves() = "" And b.LineThere(3) = 5
    b.Change 2, 0, 2, 0, vbCrLf
    Check "Enter before a statement: " & b.Moves(), b.LineShown(4) = 3 And b.LineShown(5) = 4 And b.LineThere(3) = 4 And b.LineThere(2) = 0
    Check "moves: " & b.Moves(), b.Moves() = "1-2>1 4-12>5 "
    Do While b.Undo(l, c)
    Loop
    Check "undone: " & b.Moves(), Not b.IsOther And b.Moves() = "" And b.Whole() = s
    b.Change 3, 0, 4, 0, ""
    Check "a line that is gone: " & b.Moves(), b.LineShown(5) = 3 And b.LineShown(6) = 3 And b.Moves() = "1-4>1 6-12>5 "
    b.Undo l, c
    Check "and came back: " & b.Moves(), Not b.IsOther And b.Moves() = "" And b.LineThere(3) = 5
    ' Y before X
    s = b.Part(6, 0, 10, 0)
    b.Change 6, 0, 10, 0, ""
    b.Change 1, 0, 1, 0, s
    Check "cut and pasted: " & b.Moves(), b.LineShown(9) = 2 And b.LineShown(4) = 6 And InStr(b.Moves(), "8-11>2 ") > 0
    n = b.StepsDone
    b.Change 0, 5, 0, 5, " As Long"
    b.Change 0, 0, 0, 0, "' x" & vbCrLf
    b.UndoTo n, l, c
    Check "taken back to a step", b.StepsDone = n And b.Item(0) = "Dim A" And b.IsOther
    s = b.Whole()
    b.PutKeptBack
    Check "the kept text again", Not b.IsOther And b.Moves() = "" And b.LineShown(4) = 2 And b.StepsDone = n + 1
    Check "and one Undo brings the changes back", b.Undo(l, c) And b.Whole() = s And b.LineShown(9) = 2
    b.Change 0, 0, b.Count - 1, Len(b.Item(b.Count - 1)), ""
    Check "all gone, the first line is empty: " & b.Moves(), b.Moves() = "12-12>1 "
    b.Take "x"
    Check "another file has nothing kept", Not b.IsOther
    ' many edits: every line that the moves name has the text that it had, or was edited in place
    Rnd -1: Randomize 11
    s = ""
    For k = 1 To 300
        s = s & "line " & k & vbCrLf
    Next
    b.Take s: b.Keep
    For k = 1 To 200
        l = Int(Rnd * (b.Count - 4))
        Select Case Int(Rnd * 4)
        Case 0: b.Change l, 0, l, 0, "new " & k & vbCrLf
        Case 1: b.Change l, 0, l + 1, 0, ""
        Case 2: b.Change l, Len(b.Item(l)), l, Len(b.Item(l)), vbCrLf & "more " & k
        Case 3: b.Undo l, c
        End Select
        For j = 0 To b.Count - 1
            n = b.LineThere(j)
            If n > 0 Then If b.Item(j) <> "line " & n And b.Item(j) <> "" Then Exit For
            If n > 0 Then If b.LineShown(n) <> j Then Exit For
            If n = 0 Then If Left$(b.Item(j), 5) = "line " Then Exit For
        Next
        If j < b.Count Then Exit For
    Next
    Check "200 edits keep the lines (" & k & ", line " & j & ")", k = 201
End Sub

' What is told about a changed line. Was and Now: with / for line ends; At: the line that was changed; Running: the procedures that run.
Private Sub Asks(ByVal Kind As String, ByVal Was As String, ByVal Now As String, ByVal At As Long, ByVal Running As String, ByVal Expected As String)
    Dim b As TextBuffer, s As String
    Set b = NewHidden(Was)
    b.Keep
    b.Change 0, 0, b.Count - 1, Len(b.Item(b.Count - 1)), Replace(Now, "/", vbCrLf)
    s = ChangeProblem(b, Kind, At, At, Running)
    Check Now & " says [" & s & "], not [" & Expected & "]", s = Expected
End Sub

Private Sub Restarts()
    Dim v As Variant
    Asks "module", "Dim A As Long", "Dim A As Integer", 0, "", "the declaration of A has changed"
    Asks "module", "Dim A As Long", "Private  a  AS  long, B As String ' x", 0, "", ""
    Asks "module", "Dim A As Long", "Dim A&", 0, "", ""
    Asks "module", "Dim A", "Dim A As Variant", 0, "", ""
    Asks "module", "Dim A(1 To 3) As Long", "Dim A(1 To 4) As Long", 0, "", ""
    Asks "module", "Dim A(1 To 3) As Long", "Dim A As Long", 0, "", "the declaration of A has changed"
    Asks "module", "Dim A As New Collection", "Dim A As Collection", 0, "", ""
    Asks "module", "Dim A As VBA.Collection", "Dim A As Collection", 0, "", ""
    Asks "module", "Dim A As String", "Dim A As String * 5", 0, "", "the declaration of A has changed"
    Asks "module", "Dim A As String * N", "Dim A As String * 5", 0, "", ""
    Asks "module", "DefInt A-Z/Dim A", "DefInt A-Z/Dim A As Integer", 1, "", ""
    Asks "module", "Dim A As Long", "Dim B As Long/Dim A As Long", 0, "", ""
    Asks "module", "Dim A As Long, _/    B As Long", "Dim A As Long, _/    B As Byte", 1, "", "the declaration of B has changed"
    Asks "module", "Const A = 1/Declare Sub S Lib ""x"" (ByVal A As Long)", "Const A = 2/Declare Sub S Lib ""x"" (ByVal A As Integer)", 1, "", ""
    Asks "class", "Dim A As Long", "Dim B As Long/Dim A As Long", 0, "", ""
    Asks "class", "Dim A As Long", "Private WithEvents B As Bell/Dim A As Long", 0, "", "a WithEvents variable is new, and there may be objects without it: B"
    Asks "class", "Dim A As Long", "Dim A As Long ' the first", 0, "", ""
    Asks "module", "Type T/    X As Long/End Type", "Type T/    X As Integer/End Type", 1, "", "the Type T has changed"
    Asks "module", "Type T/    X As Long/End Type", "Type T/    X As Long  ' how far/End Type", 1, "", ""
    Asks "module", "Type T/    X As Long/End Type", "Type U/    X As Long/End Type", 1, "", ""
    Asks "module", "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long)/Dim X As Byte/End Sub", 1, "", ""
    Asks "module", "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long)/Dim X As Byte/End Sub", 1, "|s|", "the declaration of X has changed"
    Asks "module", "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long)/Dim Y As Byte/End Sub", 1, "|s|", ""
    Asks "module", "Sub S(A As Long)/Dim X As Long/End Sub", "Sub S(A As Long, B)/Dim X As Long/End Sub", 0, "|s|", "the declaration of S has changed, and it is running"
    Asks "module", "Sub S(A As Long)/Dim X As Long/End Sub", "Public  Sub S(a&)/Dim X As Long/End Sub", 0, "|s|", ""
    Asks "module", "Function S(Optional A As Long = 3) As Long/End Function", "Function S(Optional A As Long = 4) As Byte/End Function", 0, "|s|", "the declaration of S has changed, and it is running"
    Asks "module", "Function S(Optional A As Long = 3, B() As String) As Long/End Function", "Function S&(Optional A As Long = 4, B$())/End Function", 0, "|s|", ""
    Asks "module", "Function S()/End Function", "Function S() As Variant/End Function", 0, "|s|", ""
    Asks "module", "Function S()/End Function", "Function S() As Long/End Function", 0, "|s|", "the declaration of S has changed, and it is running"
    Asks "module", "DefLng A-Z/Function S(A)/End Function", "DefLng A-Z/Function S(A As Long) As Long/End Function", 1, "|s|", ""
    Asks "module", "Property Get P() As Long/End Property/Property Let P(V As Long)/End Property", "Property Get P() As Long/End Property/Property Let P(V As Byte)/End Property", 2, "|p|", "the declaration of P has changed, and it is running"
    Asks "module", "Sub S()/X = 1/End Sub", "Sub S()/X = 2/End Sub", 1, "|s|", ""
    Asks "module", "Sub S()/Static X/End Sub", "Sub S()/Static X As Long/End Sub", 1, "|s|", "the declaration of X has changed"
    For Each v In Array("Dim", "Dim A As", "Type", "Sub", "Sub (", "Private", "Dim ,", "Dim A(", "Dim )", "Static", "Dim A As New", "'", "End Type", "Dim A As String *")
        Asks "class", "", CStr(v), 0, "|s|", ""
    Next
End Sub

' Text of B with / for its line ends.
Private Sub Has(ByVal What As String, ByVal B As TextBuffer, ByVal Text As String)
    Dim s As String
    s = Replace(Replace(B.Whole(), vbCrLf, "/"), "Attribute ", "@")
    If s <> Text Then Console.WriteLine "[" & s & "] and not [" & Text & "]"
    Check What, s = Text
End Sub

' The Attribute lines of members: not among the lines, and never lost.
Private Sub Hidden()
    Dim b As TextBuffer, l As Long, c As Long, k As Long, n As Long, texts(0 To 400) As String, l2 As Long, c2 As Long, s As String, w() As String, ok As Boolean, v As Variant
    s = "Public A As Long/Attribute A.VB_VarDescription = ""a""/Public Sub X()/Attribute X.VB_Description = ""d""/Attribute X.VB_HelpID = 4/    y = 1/End Sub/Public Sub Z(ByVal P As Long, _/    ByVal Q As Long)/Attribute Z.VB_Description = ""z""/End Sub/"
    Set b = NewHidden(s)
    s = Replace(s, "Attribute ", "@")
    Check "hidden lines are no lines", b.Count = 8 And b.Item(2) = "    y = 1"
    Has "and are written", b, s
    Check "their numbers", b.FileLine(0) = 1 And b.FileLine(1) = 3 And b.FileLine(2) = 6 And b.FileLine(5) = 9 And b.FileLine(6) = 11
    Check "and back", b.LineAt(1) = 0 And b.LineAt(2) = 0 And b.LineAt(3) = 1 And b.LineAt(5) = 1 And b.LineAt(6) = 2 And b.LineAt(9) = 5 And b.LineAt(10) = 5 And b.LineAt(11) = 6
    ' ---- the header is broken and joined
    b.Change 1, 14, 1, 14, vbCrLf, l, c
    Has "Enter after the header", b, Replace(s, "    y = 1", "/    y = 1")
    b.Change 1, 14, 2, 0, ""
    Has "and Backspace", b, s
    b.Change 1, 0, 1, 0, vbCrLf
    Has "Enter before the header", b, Replace(s, "Public Sub X", "/Public Sub X")
    b.Change 0, 16, 1, 0, ""
    Has "Backspace again", b, s
    b.Change 5, 4, 5, 4, "ByVal R As Long, _" & vbCrLf & "    "
    Has "a longer header", b, Replace(s, "    ByVal Q", "    ByVal R As Long, _/    ByVal Q")
    b.Undo l, c
    b.Change 4, 30, 5, 4, ""
    Has "a header on one line", b, Replace(s, "_/    ByVal Q", "ByVal Q")
    b.Undo l, c
    b.Change 1, 13, 1, 13, "ByVal T As Long, _" & vbCrLf & "  ByVal U As Long"
    Has "X with parameters", b, Replace(s, "X()/", "X(ByVal T As Long, _/  ByVal U As Long)/")
    b.Undo l, c
    Has "undone", b, s
    ' ---- another name
    b.Change 1, 11, 1, 12, "New1"
    Has "another name", b, Replace(Replace(Replace(s, "Sub X", "Sub New1"), "@X.", "@New1."), "@X.", "@New1.")
    b.Undo l, c
    b.Change 0, 7, 0, 8, "Bc"
    Has "of a variable", b, Replace(Replace(s, "Public A", "Public Bc"), "@A.", "@Bc.")
    b.Undo l, c
    ' ---- a procedure is moved
    s = b.FullPart(1, 0, 4, 0)
    Check "copied with them", Replace(s, vbCrLf, "/") = "Public Sub X()/Attribute X.VB_Description = ""d""/Attribute X.VB_HelpID = 4/    y = 1/End Sub/"
    Check "but not seen", b.Part(1, 0, 4, 0) = "Public Sub X()" & vbCrLf & "    y = 1" & vbCrLf & "End Sub" & vbCrLf
    texts(0) = b.Whole()
    b.Change 1, 0, 4, 0, ""
    Check "cut", InStr(b.Whole(), "X.VB_") = 0 And b.Count = 5
    b.Change 0, 0, 0, 0, s, l, c
    Check "put in", Left$(b.Whole(), Len(s)) = s And l = 3 And c = 0 And b.Count = 8
    b.Undo l, c: b.Undo l, c
    Check "both undone", b.Whole() = texts(0)
    b.Redo l, c: b.Redo l, c
    Check "and done again", Left$(b.Whole(), Len(s)) = s
    ' ---- odd files stay as they are
    For Each v In Array("Sub X()/Attribute X.VB_Description = ""1""", "Attribute X.VB_Description = ""1""/Sub X()/", "Public A, B/Attribute B.VB_VarDescription = ""1""//", "Attribute", "Sub X()/Attribute Y.VB_HelpID = 1/End Sub")
        Set b = NewHidden(v)
        Has "as it was: " & v, b, Replace(v, "Attribute ", "@")
    Next
    ' ---- anything, undone and done again
    Rnd -1: Randomize 11
    Set b = NewHidden("Public A As Long/Attribute A.VB_VarDescription = ""a""/Public Sub X()/Attribute X.VB_Description = ""d""/    y = 1/End Sub/Public Sub Z(ByVal P As Long, _/  ByVal Q)/Attribute Z.VB_Description = ""z""/End Sub/")
    texts(0) = b.Whole()
    ok = True
    For k = 1 To 400
        l = Int(Rnd * b.Count): c = Int(Rnd * (Len(b.Item(l)) + 1))
        l2 = l + Int(Rnd * 3): If l2 >= b.Count Then l2 = b.Count - 1
        c2 = Int(Rnd * (Len(b.Item(l2)) + 1)): If l2 = l And c2 < c Then c2 = c
        s = Choose(1 + Int(Rnd * 6), "x", "", " _" & vbCrLf & "z", vbCrLf, "Sub N" & k & "()" & vbCrLf & "Attribute N" & k & ".VB_HelpID = " & k & vbCrLf & "End Sub" & vbCrLf, b.FullPart(l, c, l2, c2))
        b.Change l, c, l2, c2, s & IIf(Rnd < 0.3, "", k)
        texts(k) = b.Whole()
        w = Split(Replace(Replace(texts(k), vbCrLf, vbLf), vbCr, vbLf), vbLf)
        For n = 0 To b.Count - 1
            If w(b.FileLine(n) - 1) <> b.Item(n) Or b.LineAt(b.FileLine(n)) <> n Then ok = False
        Next
    Next
    Check "the numbers hold in 400 changes", ok
    For k = 399 To 0 Step -1
        ' (what a line hides may have its own name and an older one below: a step between them that the file does not show)
        For n = 1 To 2
            If b.Whole() <> texts(k) Then b.Undo l, c
        Next
        If b.Whole() <> texts(k) Then Exit For
    Next
    Check "400 changes with hidden lines undone (" & k & ")", k = -1
    For k = 1 To 400
        For n = 1 To 2
            If b.Whole() <> texts(k) Then b.Redo l, c
        Next
        If b.Whole() <> texts(k) Then Exit For
    Next
    Check "and done again (" & k & ")", k = 401
End Sub

Private Sub Speed()
    Dim b As TextBuffer, s As String, k As Long, t As Double, l As Long, c As Long
    s = Replace(Space$(20000), " ", "    value = value + other * 2      ' a comment" & vbCrLf)
    Set b = New TextBuffer
    t = Timer
    b.Take s
    Console.WriteLine "20,000 lines taken in " & Format$((Timer - t) * 1000, "0") & " ms"
    t = Timer
    For k = 1 To 1000
        b.Change 5, 0, 5, 0, vbCrLf, l, c
    Next
    Console.WriteLine "a new line near the start: " & Format$((Timer - t), "0.000") & " ms"
    Check "fast enough", Timer - t < 2
    t = Timer
    s = b.Whole()
    Console.WriteLine "the whole text: " & Format$((Timer - t) * 1000, "0") & " ms"
End Sub

' The lines of a project file: where new ones go, the section [UBE], and taking lines out.
Private Sub Projects()
    Dim p As ProjectDoc, s As String, f As String, k As Long, top As String
    f = JoinPath(Environ$(IIf(PathSeparator() = "/", "HOME", "TEMP")), "ube-core-test.vbp")
    top = "Type=Exe" & vbCrLf & "Startup=""Sub Main""" & vbCrLf & "Name=""One""" & vbCrLf & "MajorVer=1" & vbCrLf & "MinorVer=0" & vbCrLf & "RevisionVer=0" & vbCrLf & "ServerSupportFiles=0" & vbCrLf
    s = top & "CompilationType=0" & vbCrLf & vbCrLf & "[MS Transaction Server]" & vbCrLf & "AutoRefresh=1" & vbCrLf
    Check "a project is written", SaveText(f, s, k) = ""
    Set p = New ProjectDoc
    Check "and read", p.Load(f, s) = ""
    s = p.FileText()
    p.PutSetting "VersionProductName", "A ""good"" one", True
    p.PutSetting "VersionComments", "mine", True
    Check "version lines stand where VB6 has them", p.FileText() = Replace(s, "CompilationType", "VersionComments=""mine""" & vbCrLf & "VersionProductName=""A """"good"""" one""" & vbCrLf & "CompilationType")
    Check "and are read", p.Setting("VersionProductName") = "A ""good"" one" And p.Setting("versioncomments") = "mine"
    p.RemoveSetting "VersionProductName": p.RemoveSetting "VersionComments"
    Check "taken out again", p.FileText() = s
    p.PutSetting "Console", "Yes", False
    p.PutSetting "Library", "mylib", True
    Check "UBE's keys are in their section", p.FileText() = s & "[UBE]" & vbCrLf & "Console=Yes" & vbCrLf & "Library=""mylib""" & vbCrLf
    p.PutSetting "HelpFile", "a.chm", True
    Check "VB6's are not", InStr(p.FileText(), "Startup=""Sub Main""" & vbCrLf & "HelpFile=""a.chm""" & vbCrLf) > 0
    Check "they count", p.Setting("Console") = "Yes" And p.Setting("Library") = "mylib" And p.Setting("AutoRefresh") = ""
    p.PutSetting "Console", "No", False
    Check "one line for each", p.Setting("Console") = "No" And InStr(p.FileText(), "Yes") = 0
    ' a .ube has them above; saved as a .vbp they go down
    Set p = New ProjectDoc
    p.Make "Exe", "Two", FolderPart(f), True
    p.PutSetting "Library", "mylib", True
    p.PutSetting "VersionComments", "mine", True
    Check "a .ube has no section", InStr(p.FileText(), "[") = 0 And p.Setting("Library") = "mylib"
    p.Move f
    s = p.FileText()
    Check "a .vbp has one", Right$(s, 37) = "[UBE]" & vbCrLf & "Console=Yes" & vbCrLf & "Library=""mylib""" & vbCrLf And InStr(s, "Console") > InStr(s, "[UBE]")
    Kill f
End Sub

Private Sub T(ByVal Before As String, ByVal After As String)
    Dim n As NameBook, r As String
    Set n = New NameBook
    n.Add "MyValue": n.Add "Print1": n.Add "MsgBox"
    r = TidyLine(Before, n)
    Check "tidy [" & Before & "] gives [" & r & "], not [" & After & "]", r = After
End Sub

Private Sub Tidying()
    T "dim a as integer,b as string", "Dim a As Integer, b As String"
    T "  if a=1and b<>-2then msgbox ""if a=1"",vbokonly", "  If a = 1 And b <> -2 Then MsgBox ""if a=1"", vbokonly"
    T "myvalue=myvalue+1'count", "MyValue = MyValue + 1'count"
    T "x = -1 : y=a - -b", "x = -1: y = a - -b"
    T "Dim a      As Long      ' why", "Dim a      As Long      ' why"
    T "call foo(a,(b+c)*2,name:=3)", "Call foo(a, (b + c) * 2, name:=3)"
    T "print #1,a;b", "Print #1, a; b"
    T "?a", "Print a"
    T "for i=1to 10 step 2", "For i = 1 To 10 Step 2"
    T "rem  as it is", "rem  as it is"
    T "x = &hff& + 1e5", "x = &HFF& + 1e5"
    T "with a.b(1).c", "With a.b(1).c"
    T " .text=""a""&b&""c""", " .text = ""a"" & b & ""c"""
    T "on error goto 0", "On Error GoTo 0"
    T "private declare function f lib ""a""alias""b""(byval x as long)as long", "Private Declare Function f Lib ""a"" Alias ""b"" (ByVal x As Long) As Long"
    T "  ", ""
    T "foo -1", "foo -1"
    T "a.b(1).c , 2", "a.b(1).c , 2"
    T "a.c (1+2)*3", "a.c (1 + 2) * 3"
    T "x.Line (1,2)-(3,4),5,BF", "x.Line (1, 2)-(3, 4), 5, BF"
    T "x=&h10^+2^3", "x = &H10^ + 2 ^ 3"
    T "name=1: line = 2", "name = 1: line = 2"
    T "x = a-1", "x = a - 1"
    T "x = a -1", "x = a - 1"
    T "x=-5&&", "x = -5&&"
    T "if n=3 then a.show &17 else x = s &17", "If n = 3 Then a.show &17 Else x = s & 17"
    T "x = n^+1+k^ 2+a^(1)+&17", "x = n^ + 1 + k ^ 2 + a^(1) + &17"
    T "here:", "here:"
    Check "a mistake is told", LineProblem("x = = 2", True) <> ""
    Check "and one in a call", LineProblem("If a Then b = (1", True) <> ""
    Check "none in a right line", LineProblem("If a Then", True) = "" And LineProblem("Next i", True) = ""
    Check "none in a procedure on one line", LineProblem("Private Sub A(): b = 1: End Sub", False) = ""
End Sub

Private Sub Walk(ByVal Folder As String)
    Dim names As Collection, f As String, v As Variant
    Set names = New Collection
    f = Dir$(Folder & "/*", vbDirectory)
    Do While f <> ""
        If Left$(f, 1) <> "." Then names.Add f
        f = Dir$()
    Loop
    For Each v In names
        f = Folder & "/" & v
        If (GetAttr(f) And vbDirectory) <> 0 Then
            Walk f
        Else
            Select Case Extension(f)
            Case "bas", "cls", "frm", "ctl", "pag", "dob", "vbp", "ube", "vbg": OneFile f
            End Select
        End If
    Next
End Sub

Private Sub OneFile(ByVal Path As String)
    Dim b() As Byte, b2() As Byte, n As Long, n2 As Long, k As Long, d As ModuleDoc, p As ProjectDoc, enc As Long, text As String, missing As String, ext As String
    n = ReadBytesFile(Path, b)
    mFiles = mFiles + 1
    ext = Extension(Path)
    If ext = "vbp" Or ext = "ube" Then
        Set p = New ProjectDoc
        If p.Load(Path, missing) <> "" Then Console.WriteLine Path: Exit Sub
        text = p.FileText()
        text = LoadText(Path, enc)
        If p.FileText() <> text Then Console.WriteLine Path & ": the text differs": Exit Sub
        p.PutSetting "Name", p.Setting("Name"), True
        If p.Dirty Then Console.WriteLine Path & ": changed by nothing": Exit Sub
    ElseIf ext = "vbg" Then
        text = LoadText(Path, enc)
    Else
        Set d = New ModuleDoc
        d.Path = Path
        If d.OpenText() <> "" Then Console.WriteLine Path: Exit Sub
        text = d.FileText()
        enc = d.Buffer.Encoding
        Lines d
    End If
    n2 = EncodeText(text, enc, b2)
    If n2 <> n Then Console.WriteLine Path & ": " & n & " bytes became " & n2: Exit Sub
    For k = 0 To n - 1
        If b(k) <> b2(k) Then Console.WriteLine Path & ": byte " & k: Exit Sub
    Next
    mSame = mSame + 1
End Sub

Private Sub Lines(ByVal D As ModuleDoc)
    Dim k As Long, s As String, r As String, inside As Boolean, carried As Boolean, whole As String, first As Long, problem As String, quiet As Boolean, inAsm As Boolean, block As Boolean
    quiet = InStr(LCase$(Replace(D.Path, "\", "/")), "/old-cases/") > 0          ' (many of them have mistakes that are meant)
    If quiet Then If mFiles Mod 20 > 0 Then Exit Sub
    For k = 0 To D.Buffer.Count - 1
        s = D.Buffer.Item(k)
        mLines = mLines + 1
        If LCase$(Trim$(s)) = "end asm" Then inAsm = False
        If Not inAsm Then
            r = TidyLine(s, Nothing, carried)
            If r <> RTrim$(s) And Not quiet Then
                mFormatted = mFormatted + 1
                If mFormatted <= 40 Then Console.WriteLine "  " & FilePart(D.Path) & " [" & Trim$(s) & "] -> [" & Trim$(r) & "]"
            End If
            If Replace(LCase$(r), " ", "") <> Replace(LCase$(s), " ", "") And InStr(s, "?") = 0 Then Check "tidying changed " & s, Replace(Replace(LCase$(r), " ", ""), vbTab, "") = Replace(Replace(LCase$(s), " ", ""), vbTab, "")
            If whole = "" Then whole = s Else whole = whole & vbCrLf & s
            If Not GoesOn(s) Then
                If IsProcEnd(whole) Then inside = False
                problem = LineProblem(whole, inside)
                If ProcStart(whole) <> "" Then inside = True
                If problem <> "" And Not quiet Then mTold = mTold + 1: If mTold <= 60 Then Console.WriteLine "  " & FilePart(D.Path) & "(" & (k + 1) & ") " & problem & ": " & Trim$(s)
                whole = ""
            End If
            carried = GoesOn(s) And (carried Or EndsInComment(s))
        End If
        If LCase$(Left$(Trim$(s) & " ", 4)) = "asm " Then inAsm = True
    Next
End Sub
