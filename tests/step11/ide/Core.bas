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
    MarksKept
    Together
    Restarts
    ListedMistakes
    Speed
    Overviews
    Tidying
    Capitals
    Projects
    Walk Command$
    Check "files the same after reading and writing: " & mSame & " of " & mFiles, mSame = mFiles And mFiles > 0
    Console.WriteLine mFiles & " files, " & mLines & " lines, tidying would change " & mFormatted & ", LineCheck objects to " & mTold
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

' The program's text comes back, and Undo brings the changes back: breakpoints stay with their lines.
Private Sub MarksKept()
    Dim r As Long, t As String, l As Long, m As Long, x() As String, y() As String, lost As Long, bad As Long, b As TextBuffer, el As Long, ec As Long, k As Long, s As String
    For k = 0 To 3
        Set b = New TextBuffer
        b.Take "zero" & vbCrLf & "one" & vbCrLf & "two" & vbCrLf & "three"
        b.Mark(1) = 2: b.Mark(3) = 1
        b.Keep
        s = b.Whole()
        Select Case k
        Case 0: b.Change 1, 0, 1, 0, "new" & vbCrLf & "new2" & vbCrLf, el, ec
        Case 1: b.Change 0, 4, 0, 4, vbCrLf & "new", el, ec
        Case 2: b.Change 0, 0, 1, 0, "", el, ec: b.Change 1, 0, 1, 3, "other", el, ec
        Case 3: b.Change 1, 0, 1, 0, "new" & vbCrLf, el, ec: b.Change 4, 0, 4, 1, "T", el, ec: b.Change 4, 0, 4, 1, "X", el, ec
        End Select
        b.PutKeptBack
        Check "the kept text is back, way " & k, b.Whole() = s
        Check "its marks, way " & k & ": " & b.Mark(0) & b.Mark(1) & b.Mark(2) & b.Mark(3), b.Mark(0) = 0 And b.Mark(1) = 2 And b.Mark(2) = 0 And b.Mark(3) = 1
        If k = 0 Then
            b.Undo el, ec
            Check "and Undo keeps them", b.Count = 6 And b.Mark(3) = 2 And b.Mark(5) = 1 And b.Mark(1) = 0
        End If
    Next
    ' any changes, on both sides of the lines with marks; each line that is in both texts keeps its mark, there and back, and forward again
    Rnd -7: Randomize 7
    For r = 1 To 300
        Set b = New TextBuffer
        s = ""
        For k = 0 To 19
            s = s & IIf(k = 0, "", vbCrLf) & "line " & k
        Next
        b.Take s
        For k = 0 To 19 Step 3
            b.Mark(k) = 2
        Next
        b.Keep
        For k = 1 To 1 + Int(Rnd * 5)
            l = Int(Rnd * b.Count)
            Select Case Int(Rnd * 4)
            Case 0: b.Change l, 0, l, 0, "new " & r & "." & k & vbCrLf & "more" & vbCrLf, el, ec
            Case 1: b.Change l, Len(b.Item(l)), l, Len(b.Item(l)), vbCrLf & "after " & k, el, ec
            Case 2: If l + 2 < b.Count Then b.Change l, 0, l + 1 + Int(Rnd * 2), 0, "", el, ec
            Case 3: b.Change l, Len(b.Item(l)), l, Len(b.Item(l)), "!", el, ec
            End Select
        Next
        t = b.Whole(): y = Split(t, vbCrLf)
        ReDim x(0 To UBound(y))
        For k = 0 To UBound(y)
            x(k) = b.Mark(k)
        Next
        b.PutKeptBack
        If b.Whole() <> s Then bad = bad + 1
        For m = 0 To 1
            b.Undo el, ec
            If b.Whole() <> t Then bad = bad + 1
            For k = 0 To UBound(y)
                If y(k) Like "line *" And b.Mark(k) <> Val(x(k)) Then lost = lost + 1
            Next
            b.Redo el, ec
            If b.Whole() <> s Then bad = bad + 1
        Next
    Next
    Check "300 changed texts come back, and the changes: " & bad & " wrong", bad = 0
    Check "with their marks: " & lost & " lost", lost = 0
End Sub

' Capitals that go to two modules are one step in both; typing over a selection is one step.
Private Sub Together()
    Dim docs As Collection, h As ModuleDoc, o As ModuleDoc, s() As SaidName, at(0 To 0) As Long, n As Long, d() As DoubtfulPlace, dn As Long, were() As Long, el As Long, ec As Long, h1 As String, o1 As String, h2 As String, o2 As String, k As Long, link As Long
    Set h = DocOf("module", "Home", "Public Total As Long/Sub A()/Total = 1/End Sub"): Set o = DocOf("module", "Other", "Sub B()/Total = 2/End Sub")
    Set docs = New Collection: docs.Add h: docs.Add o
    h1 = h.Buffer.Whole(): o1 = o.Buffer.Whole()
    h.Buffer.Change 0, 7, 0, 12, "T", el, ec, True
    For k = 2 To 5
        h.Buffer.Change el, ec, el, ec, Mid$("TOTAL", k, 1), el, ec, True
    Next
    Check "typing over a selection is one step", h.Buffer.StepsDone = 1
    n = NamesSaid(h.Buffer.Item(0), False, "", False, s)
    were = BeginTogether(docs, h, True)
    SpreadCapitals docs, h, s, at, n, New NameBook, d, dn
    EndTogether docs, h, were
    h2 = h.Buffer.Whole(): o2 = o.Buffer.Whole()
    Check "both have the capitals", InStr(h2, "TOTAL = 1") > 0 And InStr(o2, "TOTAL = 2") > 0
    link = h.Buffer.NextLink(True)
    h.Buffer.Undo el, ec
    Check "one Undo in both", RepeatOthers(docs, h.Buffer, True, link) = 1 And h.Buffer.Whole() = h1 And o.Buffer.Whole() = o1
    link = o.Buffer.NextLink(False)
    o.Buffer.Redo el, ec
    Check "one Redo from the other", RepeatOthers(docs, o.Buffer, False, link) = 1 And h.Buffer.Whole() = h2 And o.Buffer.Whole() = o2
    o.Buffer.Change 0, 0, 0, 0, " ", el, ec
    link = h.Buffer.NextLink(True)
    h.Buffer.Undo el, ec
    Check "not where something was changed since", RepeatOthers(docs, h.Buffer, True, link) = 0 And h.Buffer.Whole() = h1 And InStr(o.Buffer.Whole(), "TOTAL = 2") > 0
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
    Check "the kept text again", Not b.IsOther And b.Moves() = "" And b.LineShown(4) = 2 And b.StepsDone > n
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

' The code overview: kept up to date line by line it is the same picture as one that is drawn at once; where the mouse is; what it marks.
Private Sub Overviews()
    Dim b As TextBuffer, a As Overview, c As Overview, w(0 To 7) As Long, r As Long, k As Long, s As String, el As Long, ec As Long, l As Long, n As Long, y1 As Long, y2 As Long, bad As Long, badBand As Long
    Dim top As Long, caret As Long, other As Long, had() As Long, x As Long, y As Long, h As Long, changed As Boolean, t As Double, wrongs As Long
    Rnd -3: Randomize 3
    For k = 0 To 399
        s = s & IIf(k = 0, "", vbCrLf) & Choose(k Mod 6 + 1, "Public Sub Name" & k & "(ByVal Value As Long)", "    ' a comment", "    Value = Value + " & k, vbTab & "Print ""text""; Value", "End Sub", "")
    Next
    Set b = New TextBuffer
    b.Take s
    Set a = New Overview
    Set a.Buffer = b
    Paint a
    h = 301
    a.SetSize 60, h, 1
    ReDim had(0 To 59, 0 To h - 1)
    For r = 1 To 400
        l = Int(Rnd * b.Count)
        Select Case Int(Rnd * 9)
        Case 0: b.Change l, 0, l, 0, "' new" & vbCrLf & "x = 1" & vbCrLf, el, ec
        Case 1: b.Change l, Len(b.Item(l)), l, Len(b.Item(l)), " ' goes on _", el, ec
        Case 2: n = l + Int(Rnd * 6): If n >= b.Count Then n = b.Count - 1
            b.Change l, 0, n, 0, "", el, ec
        Case 3: b.Change l, 0, l, Len(b.Item(l)), "    other = 2", el, ec
        Case 4: b.Undo el, ec
        Case 5: b.Mark(l) = Int(Rnd * 4)
        Case 6: top = Int(Rnd * b.Count)
        Case 7: caret = l: other = l + Int(Rnd * 4)
        Case 8: top = top + 3
        End Select
        If top > b.Count - 30 Then top = b.Count - 30
        If top < 0 Then top = 0
        wrongs = r Mod 3: w(0) = l: w(1) = l + 9
        changed = a.Follow(b.Count, top, 30, caret, other, r Mod 50, -1, w, wrongs, y1, y2)
        Set c = New Overview
        Set c.Buffer = b
        Paint c
        c.SetSize 60, h, 1
        c.Follow b.Count, top, 30, caret, other, r Mod 50, -1, w, wrongs, el, ec
        For y = 0 To h - 1
            For x = 0 To 59
                If a.Pixel(x, y) <> c.Pixel(x, y) Then bad = bad + 1
                If had(x, y) <> a.Pixel(x, y) Then If Not changed Or y < y1 Or y > y2 Then badBand = badBand + 1
                had(x, y) = a.Pixel(x, y)
            Next
        Next
    Next
    Check "an overview that follows the changes is as a new one: " & bad, bad = 0
    Check "and says which rows are others: " & badBand, badBand = 0
    ' both ends, and the mark goes as the mouse does
    Set b = New TextBuffer
    b.Take Replace(Space$(999), " ", "x = 1" & vbCrLf)
    Set a = New Overview
    Set a.Buffer = b
    Paint a
    a.SetSize 60, 300, 1
    a.Follow 1000, 0, 40, 0, 0, -1, -1, w, 0, y1, y2
    Check "it begins with the first line", a.FirstLine = 0 And a.MarkAt = 0 And a.LineHigh = 2
    a.Follow 1000, 960, 40, 0, 0, -1, -1, w, 0, y1, y2
    Check "and ends with the last", a.FirstLine = 850 And a.MarkAt = 220
    bad = 0
    For top = 0 To 960 Step 7
        a.Follow 1000, top, 40, 0, 0, -1, -1, w, 0, y1, y2
        y = a.MarkAt
        a.Grab y + 5
        If Abs(a.Pulled(y + 5) - top) > 5 Then bad = bad + 1
        If a.TopFor(y + 40) <> top Then bad = bad + 1
        If Not a.IsOnMark(y) Or a.IsOnMark(y + 80) Then bad = bad + 1
    Next
    Check "the mark is pulled to where the mouse is: " & bad, bad = 0
    Check "no further than the ends", a.Pulled(-500) = 0 And a.Pulled(900) = 960
    ' a short text
    b.Take "a" & vbCrLf & "b"
    Check "a short text", a.Follow(2, 0, 40, 0, 0, -1, -1, w, 0, y1, y2) And a.FirstLine = 0 And a.Pulled(200) = 0 And a.TopFor(200) = 0
    Check "nothing new", Not a.Follow(2, 0, 40, 0, 0, -1, -1, w, 0, y1, y2)
    b.Mark(1) = 2
    Check "a breakpoint is seen", a.Follow(2, 0, 40, 0, 0, -1, -1, w, 0, y1, y2) And a.Pixel(2, 2) = &H904800
    ' speed
    b.Take Replace(Space$(15000), " ", "    value = value + other * 2      ' a comment" & vbCrLf)
    a.SetSize 110, 1000, 1
    t = Timer
    For k = 1 To 200
        b.Change 7000, 4, 7000, 4, "x", el, ec
        a.Follow 15001, 6980, 50, 7000, 7000, -1, -1, w, 0, y1, y2
    Next
    Console.WriteLine "the overview after a key: " & Format$((Timer - t) * 5, "0.00") & " ms"
    t = Timer
    For k = 1 To 200
        a.Follow 15001, k * 70, 50, 7000, 7000, -1, -1, w, 0, y1, y2
    Next
    Console.WriteLine "after a page: " & Format$((Timer - t) * 5, "0.00") & " ms"
End Sub

Private Sub Paint(ByVal A As Overview)
    Dim k As Long
    For k = mcPaper To mcRunning: A.SetColor k, k * 16 + k * 2048: Next
    A.SetColor mcPaper, vbWhite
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

' Said: the names of a statement, as "name:p" (seen in the procedure), m (module), g (project), with t for a member of a Type.
Private Sub Says(ByVal Text As String, ByVal InProc As Boolean, ByVal Block As String, ByVal Expected As String)
    Dim a() As SaidName, n As Long, k As Long, s As String
    n = NamesSaid(Text, InProc, Block, False, a)
    For k = 0 To n - 1
        s = s & IIf(k = 0, "", " ") & a(k).Name & ":" & Mid$("pmg", a(k).Seen, 1) & IIf(a(k).IsMember, "t", "") & IIf(a(k).IsLabel, "l", "") & IIf(a(k).IsEvent, "e", "") & IIf(a(k).IsObject, "o", "")
    Next
    Check "[" & Text & "] declares [" & s & "], not [" & Expected & "]", s = Expected
End Sub

Private Function DocOf(ByVal Kind As String, ByVal Name As String, ByVal Text As String) As ModuleDoc
    Set DocOf = New ModuleDoc
    DocOf.Kind = Kind: DocOf.Name = Name: DocOf.Path = "C:\none\" & Name
    DocOf.TakeText Replace(Text, "/", vbCrLf), 0
End Function

' The names that line L of Home declares go everywhere; what the two texts are then.
Private Sub Spreads(ByVal Kind As String, ByVal A As String, ByVal L As Long, ByVal B As String, ByVal A2 As String, ByVal B2 As String, Optional ByVal DoubtsThen As Long)
    Dim docs As Collection, h As ModuleDoc, o As ModuleDoc, s() As SaidName, at() As Long, n As Long, k As Long, d() As DoubtfulPlace, dn As Long, known As NameBook, hidden As Boolean, isIn As Boolean, block As String
    Set known = New NameBook: known.Add "Count"
    Set docs = New Collection
    Set h = DocOf(Kind, "Home", A): Set o = DocOf("module", "Other", B)
    docs.Add h: docs.Add o
    For k = 0 To L - 1
        If ProcStart(h.Buffer.Item(k)) <> "" Then isIn = True
        If IsProcEnd(h.Buffer.Item(k)) Then isIn = False
    Next
    If Not isIn Then block = BlockAt(h.Buffer, L, hidden)
    n = NamesSaid(Joined(h.Buffer, L, False, k), isIn, block, hidden, s)
    ReDim at(0 To n)
    For k = 0 To n - 1: at(k) = L: Next
    SpreadCapitals docs, h, s, at, n, known, d, dn
    Check "capitals of line " & L & " in [" & A & "] give [" & Replace(h.Buffer.Whole(), vbCrLf, "/") & "]", h.Buffer.Whole() = Replace(A2, "/", vbCrLf)
    Check "and in the other [" & Replace(o.Buffer.Whole(), vbCrLf, "/") & "]", o.Buffer.Whole() = Replace(B2, "/", vbCrLf)
    Check "doubts " & dn & " in " & B, dn = DoubtsThen
End Sub

Private Sub Capitals()
    Dim b As ModuleDoc, s As String, k As Long, t As Double, a() As SaidName, at(0 To 0) As Long, n As Long, d() As DoubtfulPlace, dn As Long, docs As Collection
    Says "Dim a As Long, b$, c(1 To n) As Foo", True, "", "a:p b:p c:p"
    Says "Private WithEvents x As Foo", False, "", "x:mo"
    Says "Public Const A = 1, B As Long = 2 ' c", False, "", "A:g B:g"
    Says "Const A = 1", False, "", "A:m"
    Says "Private Function F%(ByVal a As Long, Optional b = 3, c() As T) As Long", False, "", "F:m a:p b:p c:p"
    Says "Friend Sub S(): Dim q As Long: End Sub", False, "", "S:g"
    Says "Public Declare Function G Lib ""k"" Alias ""x"" (ByVal a As Long) As Long", False, "", "G:g"
    Says "Event Done(ByVal a As Long)", False, "", "Done:ge"
    Says "Private Type Pair", False, "", "Pair:m"
    Says "Name As String * 8", False, "type", "Name:gt"
    Says "Red = 1", False, "enum", "Red:g"
    Says "End Enum", False, "enum", ""
    Says "again: x = 1", True, "", "again:pl"
    Says "x = 1: y = 2", True, "", ""
    Says "Static n As Long: Dim m", True, "", "n:p m:p"
    ' a variable of a procedure stays in it
    Spreads "module", "Sub A()/Dim Foo/foo = foo + x.foo/End Sub/Sub B()/foo = 1/End Sub", 1, "foo = 1", "Sub A()/Dim Foo/Foo = Foo + x.foo/End Sub/Sub B()/foo = 1/End Sub", "foo = 1"
    ' one of a module: not where a procedure has its own, not in texts and remarks, not in the other module
    Spreads "module", "Private Foo/Sub A()/foo = ""foo"" 'foo/End Sub/Sub B(foo)/foo = 1/End Sub/Sub C()/F foo:=foo/End Sub", 0, "foo = 1", "Private Foo/Sub A()/Foo = ""foo"" 'foo/End Sub/Sub B(foo)/foo = 1/End Sub/Sub C()/F foo:=Foo/End Sub", "foo = 1"
    ' a public one of a module goes everywhere, with and without a dot; not where the module has its own
    Spreads "module", "Public Sub Foo()/End Sub", 0, "Sub X()/foo: home.foo/End Sub", "Public Sub Foo()/End Sub", "Sub X()/Foo: home.Foo/End Sub"
    Spreads "module", "Public Sub Foo()/End Sub", 0, "Private foo/Sub X()/foo = 1: home.foo/End Sub", "Public Sub Foo()/End Sub", "Private foo/Sub X()/foo = 1: home.Foo/End Sub"
    ' of a class only after a dot
    Spreads "class", "Public Sub Foo()/Me.foo: foo/End Sub", 0, "Sub X()/foo = a.foo/End Sub", "Public Sub Foo()/Me.Foo: Foo/End Sub", "Sub X()/foo = a.Foo/End Sub"
    ' a member that the library has too must be asked for
    Spreads "class", "Public count", 0, "Sub X()/a = b.Count/End Sub", "Public count", "Sub X()/a = b.Count/End Sub", 1
    ' Property Get, Let; the handlers of an object, of an event; a class that is implemented
    Spreads "class", "Property Get Foo()/foo = 1/End Property/Property Let foo(v)/End Property", 0, "", "Property Get Foo()/Foo = 1/End Property/Property Let Foo(v)/End Property", ""
    Spreads "class", "Private WithEvents Foo As T/Private Sub foo_Done()/End Sub", 0, "Sub foo_Done()/End Sub", "Private WithEvents Foo As T/Private Sub Foo_Done()/End Sub", "Sub foo_Done()/End Sub"
    Spreads "class", "Event Done()/Sub A()/RaiseEvent done/End Sub", 0, "Sub x_done()/done = 1/End Sub", "Event Done()/Sub A()/RaiseEvent Done/End Sub", "Sub x_Done()/done = 1/End Sub"
    Spreads "class", "Public Sub Draw()/End Sub", 0, "Sub Home_draw()/End Sub/Sub x_draw()/End Sub", "Public Sub Draw()/End Sub", "Sub Home_Draw()/End Sub/Sub x_draw()/End Sub"
    ' a Type, its members; an Enum of a class; a label
    Spreads "module", "Public Type Pair/Left As Long/End Type/Sub A(p As pair)/p.left = left/End Sub", 0, "Dim q As pair", "Public Type Pair/Left As Long/End Type/Sub A(p As Pair)/p.left = left/End Sub", "Dim q As Pair"
    Spreads "module", "Public Type Pair/Left1 As Long/End Type/Sub A(p As pair)/p.left1 = left1/End Sub", 1, "q.left1", "Public Type Pair/Left1 As Long/End Type/Sub A(p As pair)/p.Left1 = left1/End Sub", "q.Left1"
    Spreads "class", "Public Enum E/Red/End Enum", 1, "a = red + E.red", "Public Enum E/Red/End Enum", "a = Red + E.Red"
    Spreads "module", "Sub A()/Dim foo/Foo:/GoTo foo/foo = 1/End Sub", 2, "", "Sub A()/Dim foo/Foo:/GoTo Foo/foo = 1/End Sub", ""
    ' lines that go on
    Spreads "module", "Sub A(ByVal Foo As Long, _/ByVal Bar As Long)/x = foo + _/bar ' foo _/ foo/End Sub", 0, "", "Sub A(ByVal Foo As Long, _/ByVal Bar As Long)/x = Foo + _/Bar ' foo _/ foo/End Sub", ""
    ' only capitals: the program has the same text
    Set b = DocOf("module", "M", "Dim a/b = ""x""")
    b.Buffer.Keep
    b.Buffer.Change 0, 4, 0, 5, "A"
    Check "capitals are no other text", Not b.Buffer.IsOther
    b.Buffer.Change 1, 5, 1, 6, "X"
    Check "those in a string are", b.Buffer.IsOther
    ' how long it takes
    s = "Public Value/" & Replace(Space$(1000), " ", "Private Sub S()/    Dim k As Long/    For k = 1 To 10/        value = value + other(k) * 2      ' a comment/        If k = 3 Then/            Exit For/        End If/    Next/End Sub//")
    Set b = DocOf("module", "Big", s)
    n = NamesSaid("Public Value", False, "", False, a)
    Set docs = New Collection: docs.Add b
    t = Timer
    k = SpreadCapitals(docs, b, a, at, n, New NameBook, d, dn)
    Console.WriteLine "other capitals in " & b.Buffer.Count & " lines (" & k & " changed): " & Format$((Timer - t) * 1000, "0") & " ms"
    Check "1000 lines changed", k = 1000
    t = Timer
    k = SpreadCapitals(docs, b, a, at, n, New NameBook, d, dn)
    Console.WriteLine "and when they are right already: " & Format$((Timer - t) * 1000, "0") & " ms"
    Check "none changed", k = 0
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
