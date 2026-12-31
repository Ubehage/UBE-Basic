Attribute VB_Name = "Spelling"
' Names are written as their declaration writes them: what a statement declares, and putting the capitals of a declaration that was typed anew
' everywhere it is meant (ide/DESIGN.md "The capitals of names").
Option Explicit

Public Const IN_PROC As Long = 1        ' seen in its procedure
Public Const IN_MODULE As Long = 2
Public Const IN_PROJECT As Long = 3

Public Type SaidName
    Name As String
    Seen As Long
    IsMember As Boolean                 ' of a Type: only after a dot
    IsWide As Boolean                   ' other modules write it without a dot, also when a class declares it: Types, Enums and their members, Declares
    IsType As Boolean                   ' a Type, an Enum or a class: what follows As
    IsEvent As Boolean
    IsObject As Boolean                 ' WithEvents, or a control: Name_Event in its module
    IsLabel As Boolean
    IsProc As Boolean
End Type

' a place that only the compiler's tables can decide: the member of an object, when other things have a member of the name
Public Type DoubtfulPlace
    Doc As ModuleDoc
    Line As Long
    At As Long                          ' column, from 0
    Name As String
End Type
Private Const DOUBTS_MOST As Long = 400

' one module being looked through
Private mRows() As String, mStart() As Long, mLow As String, mCount As Long
Private mLinks As Long                  ' the last number for steps that belong together
Private mTop As Long, mEnd As Long      ' the procedure of the last place, mTop -1: between procedures

' What the statement Text (all its lines as one) declares. InProc: it stands in a procedure; Block: "type" or "enum" when it is a row of such a block,
' HiddenBlock: of a Private one.
Public Function NamesSaid(ByVal Text As String, ByVal InProc As Boolean, ByVal Block As String, ByVal HiddenBlock As Boolean, ByRef List() As SaidName) As Long
    Dim p() As Piece, n As Long, k As Long, a As Long, count As Long, s As String
    ReDim List(0 To 7)
    If Text = "" Then Exit Function
    n = Pieces(Text, p)
    If n > 0 Then If p(n - 1).Kind = PC_COMMENT Then n = n - 1
    For k = 0 To n
        If k < n Then If p(k).Kind = PC_SIGN Then s = Mid$(Text, p(k).At, p(k).Size) Else s = ""
        If k = n Or s = ":" Then
            If k > a Then
                If k < n And k = a + 1 And a = 0 And InProc And p(a).Kind = PC_NAME Then
                    AddSaid List, count, Text, p(a), IN_PROC
                    List(count - 1).IsLabel = True
                ElseIf OneStatement(Text, p, a, k - 1, InProc, Block, HiddenBlock, List, count) Then
                    Exit For
                End If
            End If
            a = k + 1
        End If
    Next
    NamesSaid = count
End Function

Private Sub AddSaid(ByRef List() As SaidName, ByRef Count As Long, ByVal Text As String, ByRef P As Piece, ByVal Seen As Long)
    Dim s As String, e As SaidName
    s = Bare(Mid$(Text, P.At, P.Size))
    If s = "" Then Exit Sub
    If Count > UBound(List) Then ReDim Preserve List(0 To 2 * Count)
    List(Count) = e
    List(Count).Name = s
    List(Count).Seen = Seen
    Count = Count + 1
End Sub

' Without its type character; "" for a name in square brackets.
Private Function Bare(ByVal Name As String) As String
    If Left$(Name, 1) = "[" Then Exit Function
    Bare = Name
    If Len(Name) > 1 Then If InStr("%&!#@$^", Right$(Name, 1)) > 0 Then Bare = Left$(Name, Len(Name) - 1)
End Function

' The pieces A to Z are a statement. True: it begins a procedure, and what follows on the line is in that.
Private Function OneStatement(ByVal Text As String, ByRef P() As Piece, ByVal A As Long, ByVal Z As Long, ByVal InProc As Boolean, ByVal Block As String, _
    ByVal HiddenBlock As Boolean, ByRef List() As SaidName, ByRef Count As Long) As Boolean
    Dim k As Long, w As String, hidden As Boolean, open1 As Boolean, seen As Long, n As Long, first As Long, events As Boolean
    k = A
    Do While k <= Z
        w = LCase$(Mid$(Text, P(k).At, P(k).Size))
        If w = "private" Or w = "dim" Then
            hidden = True
        ElseIf w = "public" Or w = "global" Or w = "friend" Then
            open1 = True
        ElseIf w = "withevents" Then
            events = True
        ElseIf w <> "static" And w <> "perthread" Then
            Exit Do
        End If
        k = k + 1
    Loop
    If k > Z Then Exit Function
    first = Count
    If P(k).Kind = PC_WORD Then
        Select Case w
        Case "sub", "function", "property", "event", "declare", "type", "enum"
            If InProc Then Exit Function
            seen = IIf(hidden, IN_MODULE, IN_PROJECT)
            For n = k + 1 To Z
                If P(n).Kind = PC_NAME Then Exit For
            Next
            If n > Z Then Exit Function
            AddSaid List, Count, Text, P(n), seen
            If Count = first Then Exit Function
            With List(first)
                Select Case w
                Case "event": .IsEvent = True
                Case "declare": .IsWide = True
                Case "type", "enum": .IsWide = True: .IsType = True
                Case Else
                    .IsProc = True
                    OneStatement = True
                    Variables Text, P, n + 1, Z, 1, IN_PROC, False, List, Count
                End Select
            End With
        Case "const", "#const"
            Variables Text, P, k + 1, Z, 0, IIf(InProc, IN_PROC, IIf(open1, IN_PROJECT, IN_MODULE)), False, List, Count
        Case Else
            If Block <> "" Then BlockRow Text, P(k), Block, HiddenBlock, List, Count
        End Select
    ElseIf k > A Then
        Variables Text, P, k, Z, 0, IIf(InProc, IN_PROC, IIf(open1, IN_PROJECT, IN_MODULE)), events, List, Count
    ElseIf Block <> "" And P(k).Kind = PC_NAME Then
        BlockRow Text, P(k), Block, HiddenBlock, List, Count
    End If
End Function

' (a member may have the name of a word)
Private Sub BlockRow(ByVal Text As String, ByRef P As Piece, ByVal Block As String, ByVal HiddenBlock As Boolean, ByRef List() As SaidName, ByRef Count As Long)
    Dim n As Long
    If LCase$(Mid$(Text, P.At, P.Size)) = "end" Or P.Kind = PC_SIGN Then Exit Sub
    n = Count
    AddSaid List, Count, Text, P, IIf(HiddenBlock, IN_MODULE, IN_PROJECT)
    If Count = n Then Exit Sub
    If Block = "type" Then List(n).IsMember = True Else List(n).IsWide = True
End Sub

' The names of a list of variables, constants or parameters: the first one after each comma, Depth brackets deep.
Private Sub Variables(ByVal Text As String, ByRef P() As Piece, ByVal A As Long, ByVal Z As Long, ByVal Depth As Long, ByVal Seen As Long, ByVal Events As Boolean, _
    ByRef List() As SaidName, ByRef Count As Long)
    Dim k As Long, d As Long, s As String, isNamed As Boolean
    For k = A To Z
        s = LCase$(Mid$(Text, P(k).At, P(k).Size))
        If s = "(" Then
            d = d + 1
        ElseIf s = ")" Then
            d = d - 1
            If d < Depth Then If Depth > 0 Then Exit Sub
        ElseIf d = Depth Then
            If s = "," Then
                isNamed = False
            ElseIf s = "withevents" Then
                Events = True
            ElseIf Not isNamed And P(k).Kind = PC_NAME Then
                isNamed = True
                AddSaid List, Count, Text, P(k), Seen
                If Events Then If Count > 0 Then List(Count - 1).IsObject = True
                Events = False
            ElseIf s = "as" Or s = "=" Then
                isNamed = True
            End If
        End If
    Next
End Sub

' The Type or Enum block that line L stands in: "type", "enum" or "". Hidden: it is Private.
Public Function BlockAt(ByVal Buffer As TextBuffer, ByVal L As Long, ByRef Hidden As Boolean) As String
    Dim k As Long, w As String
    For k = L - 1 To 0 Step -1
        w = LCase$(LTrim$(Buffer.Item(k)))
        If InStr(w, "type") + InStr(w, "enum") + InStr(w, "sub") + InStr(w, "function") + InStr(w, "property") > 0 Then
            w = StartWords(w, 2) & " "
            If Left$(w, 4) = "end " Then Exit Function
            If Left$(w, 5) = "type " Or Left$(w, 5) = "enum " Then
                ' (a member can have such a name:  Type As Long)
                If Not (w Like "* as " Or w = "type " Or w = "enum ") Then BlockAt = Left$(w, 4): Hidden = LCase$(LTrim$(Buffer.Item(k))) Like "private*": Exit Function
            End If
            If ProcStart(Buffer.Item(k)) <> "" Then Exit Function
        End If
    Next
End Function

' ---------------------------------------------------------------- the capitals of a declaration for all that mean it

' List: Count names that Home declares; InLine: for each the line of its statement. Every place that means one of them gets its capitals.
' Known: the names of the library. Doubts: the places that must be asked for. The number of lines that were changed.
Public Function SpreadCapitals(ByVal Docs As Collection, ByVal Home As ModuleDoc, ByRef List() As SaidName, ByRef InLine() As Long, ByVal Count As Long, _
    ByVal Known As NameBook, ByRef Doubts() As DoubtfulPlace, ByRef DoubtCount As Long) As Long
    Dim k As Long, d As ModuleDoc, wide As Boolean
    DoubtCount = 0
    ReDim Doubts(0 To 15)
    SpreadCapitals = InOne(Docs, Home, Home, List, InLine, Count, Known, Doubts, DoubtCount)
    For k = 0 To Count - 1
        If List(k).Seen = IN_PROJECT Then wide = True
    Next
    If wide And Not Docs Is Nothing Then
        For Each d In Docs
            If Not d Is Home And d.CopyOf = "" And Not d.IsLibrary Then
                If d.OpenText() = "" Then SpreadCapitals = SpreadCapitals + InOne(Docs, d, Home, List, InLine, Count, Known, Doubts, DoubtCount)
            End If
        Next
    End If
    Erase mRows: Erase mStart: mLow = ""
End Function

' Before SpreadCapitals and the like, for all texts that it may change: what it does there is one step. Home: the text of the declaration. WithLast:
' its step is the last one, the typing.
Public Function BeginTogether(ByVal Docs As Collection, ByVal Home As ModuleDoc, ByVal WithLast As Boolean) As Long()
    Dim were() As Long, k As Long, d As ModuleDoc
    Home.Buffer.BeginGroup WithLast
    If Docs Is Nothing Then ReDim were(0 To 0): BeginTogether = were: Exit Function
    ReDim were(0 To Docs.Count)
    For Each d In Docs
        k = k + 1
        were(k) = -1
        If Not d Is Home Then If d.OpenText() = "" Then d.Buffer.BeginGroup: were(k) = d.Buffer.StepsDone
    Next
    were(0) = IIf(WithLast, -1, Home.Buffer.StepsDone)
    BeginTogether = were
End Function

' After it: when another text than Home was changed, the steps get the same number.
Public Sub EndTogether(ByVal Docs As Collection, ByVal Home As ModuleDoc, ByRef Were() As Long)
    Dim k As Long, d As ModuleDoc, others As Long
    Home.Buffer.EndGroup
    If Docs Is Nothing Then Exit Sub
    For Each d In Docs
        k = k + 1
        If Were(k) >= 0 Then
            d.Buffer.EndGroup
            If d.Buffer.StepsDone > Were(k) Then
                If others = 0 Then mLinks = mLinks + 1
                others = others + 1
                d.Buffer.LinkLast mLinks
            End If
        End If
    Next
    If others > 0 And Home.Buffer.StepsDone > Were(0) Then Home.Buffer.LinkLast mLinks
End Sub

' Undo (Back) or Redo has done the step Link in the text Done: the same step in the others, where nothing was changed since. How many.
Public Function RepeatOthers(ByVal Docs As Collection, ByVal Done As TextBuffer, ByVal Back As Boolean, ByVal Link As Long) As Long
    Dim d As ModuleDoc, l As Long, c As Long, ok As Boolean
    For Each d In Docs
        If Not d.Buffer Is Nothing Then
            If Not d.Buffer Is Done And d.Buffer.NextLink(Back) = Link Then
                If Back Then ok = d.Buffer.Undo(l, c) Else ok = d.Buffer.Redo(l, c)
                If ok Then RepeatOthers = RepeatOthers + 1
            End If
        End If
    Next
End Function

' The text of B as one, in small letters, to search in it at once.
Private Function Ready1(ByVal B As TextBuffer) As Boolean
    Dim k As Long, at As Long
    mCount = B.Count
    ReDim mRows(0 To mCount - 1): ReDim mStart(0 To mCount)
    at = 1
    For k = 0 To mCount - 1
        mRows(k) = B.Item(k)
        mStart(k) = at
        at = at + Len(mRows(k)) + 1
    Next
    mStart(mCount) = at
    mLow = LCase$(Join(mRows, vbLf))
    mTop = -2
    Ready1 = (Len(mLow) = at - 2)
End Function

Private Function RowAt(ByVal P As Long) As Long
    Dim a As Long, z As Long, m As Long
    z = mCount - 1
    Do While a < z
        m = (a + z + 1) \ 2
        If mStart(m) <= P Then a = m Else z = m - 1
    Loop
    RowAt = a
End Function

Private Function InOne(ByVal Docs As Collection, ByVal Doc As ModuleDoc, ByVal Home As ModuleDoc, ByRef List() As SaidName, ByRef InLine() As Long, ByVal Count As Long, _
    ByVal Known As NameBook, ByRef Doubts() As DoubtfulPlace, ByRef DoubtCount As Long) As Long
    Dim k As Long, p As Long, low As String, size As Long, l As Long, a As Long, z As Long, after As String, isPart As Boolean, does As Long, taken As Long, own As Long, lastRow As Long
    If Doc.Buffer Is Nothing Then Exit Function
    If Not Ready1(Doc.Buffer) Then Exit Function
    lastRow = -1
    For k = 0 To Count - 1
        If Doc Is Home Or List(k).Seen = IN_PROJECT Then
            low = LCase$(List(k).Name): size = Len(low)
            a = 1: z = Len(mLow)
            If List(k).Seen = IN_PROC Then
                ProcAround Doc.Buffer, InLine(k)
                If mTop >= 0 Then a = mStart(mTop): z = mStart(mEnd + 1) - 1 Else z = 0
            End If
            taken = -1: own = -1
            p = InStr(a, mLow, low)
            Do While p > 0 And p <= z
                l = RowAt(p)
                If Mid$(mRows(l), p - mStart(l) + 1, size) <> List(k).Name Then
                    after = Mid$(mLow, p + size, 1)
                    isPart = False
                    If p > 1 Then isPart = IsNameChar(AscW(Mid$(mLow, p - 1, 1)))
                    If after <> "" Then If IsNameChar(AscW(after)) Then isPart = True
                    does = 0
                    If Not isPart Then
                        does = Meant(Docs, Doc, Home, List(k), l, p - mStart(l) + 1, own)
                    ElseIf IsHandler(Doc, Home, List(k), l, p - mStart(l) + 1) Then
                        does = 1
                    End If
                    If does = 2 Then
                        If taken < 0 Then taken = IIf(Known.Has(low), 1, 0)
                        If taken = 0 Then If OthersSay(Docs, Home, low) Then taken = 1
                        If taken = 0 Then does = 1
                    End If
                    If does = 1 Then
                        a = p - mStart(l)
                        Doc.Buffer.Change l, a, l, a + size, List(k).Name
                        mRows(l) = Doc.Buffer.Item(l)
                        If l <> lastRow Then InOne = InOne + 1: lastRow = l
                    ElseIf does = 2 And DoubtCount < DOUBTS_MOST Then
                        If DoubtCount > UBound(Doubts) Then ReDim Preserve Doubts(0 To 2 * DoubtCount)
                        Set Doubts(DoubtCount).Doc = Doc
                        Doubts(DoubtCount).Line = l: Doubts(DoubtCount).At = p - mStart(l): Doubts(DoubtCount).Name = List(k).Name
                        DoubtCount = DoubtCount + 1
                    End If
                End If
                p = InStr(p + size, mLow, low)
            Loop
        End If
    Next
End Function

' The row goes on with a comment.
Private Function CommentGoesOn(ByVal L As Long) As Boolean
    Do While L > 0
        If Not GoesOn(mRows(L - 1)) Then Exit Do
        L = L - 1
        If EndsInComment(mRows(L)) Then CommentGoesOn = True: Exit Function
    Loop
End Function

' The place (column At, from 1) means the name: 1 yes, 2 it is a member of something, 0 no. Own: whether the module has another thing of the name.
Private Function Meant(ByVal Docs As Collection, ByVal Doc As ModuleDoc, ByVal Home As ModuleDoc, ByRef S As SaidName, ByVal L As Long, ByVal At As Long, ByRef Own As Long) As Long
    Dim p() As Piece, n As Long, k As Long, before As String, t As String, hidden As Boolean, low As String
    t = mRows(L)
    n = Pieces(t, p, CommentGoesOn(L))
    For k = 0 To n - 1
        If p(k).At >= At Then Exit For
    Next
    If k >= n Then Exit Function
    If p(k).At <> At Or p(k).Kind <> PC_NAME Then Exit Function
    If k > 0 Then before = LCase$(Mid$(t, p(k - 1).At, p(k - 1).Size))
    If before = "." Or before = "!" Then
        If S.Seen = IN_PROC Or S.IsLabel Or S.IsEvent Then Exit Function
        If S.Seen = IN_MODULE And Not S.IsMember And Not S.IsWide Then Exit Function
        Meant = 2
        If k > 1 Then
            before = LCase$(Mid$(t, p(k - 2).At, p(k - 2).Size))
            If Not S.IsMember Then If before = "me" And Doc Is Home Or before = LCase$(Home.Name) Then Meant = 1
        End If
        Exit Function
    End If
    If k < n - 1 Then If Mid$(t, p(k + 1).At, p(k + 1).Size) = ":=" Then Exit Function
    If S.IsMember Then Exit Function
    Select Case before
    Case "as", "new", "implements", "typeof": If Not S.IsType Then Exit Function
    Case "raiseevent": If S.IsEvent And Doc Is Home Then Meant = 1
        Exit Function
    Case "goto", "gosub", "resume": If S.IsLabel Then Meant = 1
        Exit Function
    End Select
    If S.IsLabel Then
        If k = 0 And Mid$(t, p(0).At + p(0).Size, 1) = ":" Then Meant = 1
        If before = "," Then If InStr(1, t, "goto", vbTextCompare) + InStr(1, t, "gosub", vbTextCompare) > 0 Then Meant = 1
        Exit Function
    End If
    If S.IsEvent Then Exit Function
    If Not Doc Is Home And Not S.IsWide And Home.Kind <> "module" And Not S.IsType Then Exit Function
    If S.Seen = IN_PROC Then Meant = 1: Exit Function
    low = LCase$(S.Name)
    ProcAround Doc.Buffer, L
    If mTop >= 0 Then
        If ProcSays(low) Then Exit Function
    ElseIf k = 0 Then
        If BlockAt(Doc.Buffer, L, hidden) = "type" Then Exit Function
    End If
    If Not Doc Is Home Then
        If Own < 0 Then Own = IIf(ModuleSays(Doc.Buffer, low, False), 1, 0)
        If Own = 1 Then Exit Function
    End If
    Meant = 1
End Function

' The place is a part of a name that begins or ends with it: the handlers of an object, of an event and of an interface.
Private Function IsHandler(ByVal Doc As ModuleDoc, ByVal Home As ModuleDoc, ByRef S As SaidName, ByVal L As Long, ByVal At As Long) As Boolean
    Dim t As String, a As Long, z As Long, isFront As Boolean, w As String, p() As Piece, n As Long, k As Long
    If S.Seen = IN_PROC Then Exit Function
    If Not (S.IsObject And Doc Is Home) And Not S.IsEvent And Not (Home.Kind = "class" And S.Seen = IN_PROJECT) Then Exit Function
    t = mRows(L)
    a = At: z = At + Len(S.Name)
    Do While a > 1
        If Not IsNameChar(AscW(Mid$(t, a - 1, 1))) Then Exit Do
        a = a - 1
    Loop
    Do While z <= Len(t)
        If Not IsNameChar(AscW(Mid$(t, z, 1))) Then Exit Do
        z = z + 1
    Loop
    w = LCase$(Mid$(t, a, z - a))
    isFront = (a = At And Mid$(w, Len(S.Name) + 1, 1) = "_")
    If isFront Then
        If Not (S.IsObject Or S.IsType) Then Exit Function
    ElseIf z = At + Len(S.Name) And a < At - 1 Then
        If Mid$(t, At - 1, 1) <> "_" Then Exit Function
        If ProcStart(t) = "" Then Exit Function
        If Not S.IsEvent And Left$(w, Len(w) - Len(S.Name) - 1) <> LCase$(Home.Name) Then Exit Function
    Else
        Exit Function
    End If
    n = Pieces(t, p, CommentGoesOn(L))
    For k = 0 To n - 1
        If p(k).At = a Then
            If p(k).Kind = PC_NAME Then IsHandler = True
            If k > 0 Then If Mid$(t, p(k - 1).At, 1) = "." Then IsHandler = False
        End If
    Next
End Function

' The procedure around row L into mTop and mEnd; the rows of the last one are remembered.
Private Sub ProcAround(ByVal B As TextBuffer, ByVal L As Long)
    Dim k As Long
    If mTop <> -2 And L <= mEnd And L >= IIf(mTop < 0, mEnd, mTop) Then Exit Sub
    mTop = -1: mEnd = L
    For k = L To 0 Step -1
        If k < L Then If IsProcEnd(mRows(k)) Then Exit Sub
        If ProcStart(mRows(k)) <> "" Then mTop = k: Exit For
    Next
    If mTop < 0 Then Exit Sub
    For mEnd = L To mCount - 2
        If IsProcEnd(mRows(mEnd)) Then Exit For
    Next
End Sub

' The procedure mTop has a variable, a constant or a parameter of its own with the name.
Private Function ProcSays(ByVal Low As String) As Boolean
    Dim p As Long, l As Long, z As Long, a() As SaidName, n As Long, k As Long, done As Long, isIn As Boolean
    done = -1
    z = mStart(mEnd + 1)
    p = InStr(mStart(mTop), mLow, Low)
    Do While p > 0 And p < z
        l = StartOf(RowAt(p))
        If l > done Then
            isIn = (l > mTop)
            n = NamesSaid(StatementAt(l, done), isIn, "", False, a)
            For k = 0 To n - 1
                If a(k).Seen = IN_PROC And Not a(k).IsLabel Then If LCase$(a(k).Name) = Low Then ProcSays = True: Exit Function
            Next
        End If
        p = InStr(p + Len(Low), mLow, Low)
    Loop
End Function

Private Function StartOf(ByVal L As Long) As Long
    Do While L > 0
        If Not GoesOn(mRows(L - 1)) Then Exit Do
        L = L - 1
    Loop
    StartOf = L
End Function

Private Function StatementAt(ByVal L As Long, ByRef Past As Long) As String
    StatementAt = mRows(L)
    Do While GoesOn(StatementAt) And L < mCount - 1
        L = L + 1
        StatementAt = Left$(StatementAt, Len(StatementAt) - 1) & LTrim$(mRows(L))
    Loop
    Past = L
End Function

' B declares the name outside its procedures. ForOthers: so that other modules see it as a member.
Private Function ModuleSays(ByVal B As TextBuffer, ByVal Low As String, ByVal ForOthers As Boolean) As Boolean
    Dim k As Long, t As String, a() As SaidName, n As Long, j As Long, isIn As Boolean, block As String, hidden As Boolean, full As String
    For k = 0 To B.Count - 1
        t = B.Item(k)
        If isIn Then
            If IsProcEnd(t) Then isIn = False
        Else
            full = t
            Do While GoesOn(full) And k < B.Count - 1
                k = k + 1
                full = Left$(full, Len(full) - 1) & LTrim$(B.Item(k))
            Loop
            If ProcStart(full) <> "" Then isIn = Not (LCase$(full) Like "*: end *")
            If InStr(1, full, Low, vbTextCompare) > 0 Then
                block = "": hidden = False
                If Not isIn Then block = BlockAt(B, k, hidden)
                n = NamesSaid(full, False, block, hidden, a)
                For j = 0 To n - 1
                    If LCase$(a(j).Name) = Low And a(j).Seen <> IN_PROC And Not a(j).IsEvent Then
                        If ForOthers Then
                            If a(j).IsMember Or a(j).Seen = IN_PROJECT Then ModuleSays = True: Exit Function
                        ElseIf Not a(j).IsMember Then
                            ModuleSays = True: Exit Function
                        End If
                    End If
                Next
            End If
        End If
    Next
End Function

' Another module of the project has a member of that name.
Private Function OthersSay(ByVal Docs As Collection, ByVal Home As ModuleDoc, ByVal Low As String) As Boolean
    Dim d As ModuleDoc
    If Docs Is Nothing Then Exit Function
    For Each d In Docs
        If Not d Is Home Then
            If d.OpenText() = "" Then
                If InStr(1, d.Buffer.Head, " " & Low, vbTextCompare) > 0 Then OthersSay = True: Exit Function
                If ModuleSays(d.Buffer, Low, True) Then OthersSay = True: Exit Function
            End If
        End If
    Next
End Function
