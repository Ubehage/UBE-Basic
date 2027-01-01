Attribute VB_Name = "ChangeJudge"
' Whether a program that is stopped can take a change of its declarations (compiler/DESIGN.md "Changing code in break mode"). DeclarationsOf writes down what
' the front end knows of the project's own modules; ChangeProblems compares two of them. A build with -edit keeps its own in "declares.txt"; the IDE's check
' has those of the text in the editor. Only what is certain is a problem here: PatchMaker, which compares all of the code, has the last word.
Option Explicit

Private Const OPEN_MARK As String = "?"          ' a part of a type that is not known: it is equal to everything

' A row for each, with tabs between: what it is, its key in small letters, its type, its lines in the file (with commas), its name as it is written.
'   M module file      a module; the rows after it are its
'   V                  a variable of the module, a field of the class or a Static local (key: the procedure and its kind before it)
'   T                  a Type; its type is the list of its members
'   P                  a procedure: the types of its parameters and of its result
'   L                  a local variable of that procedure
'   E                  the class's events, and I what it implements
'   G                  (WithGone) a PerThread variable that was there once
Public Function DeclarationsOf(ByVal C As Compilation) As String
    Dim out As TextBuilder, i As Long, n As Long, mm As SourceModule, key As String, s As String, lines As String, last As Long
    If C Is Nothing Then Exit Function
    Set out = New TextBuilder
    For i = 0 To C.ModuleCount - 1
        Set mm = C.Module(i)
        If Not mm.IsLibrary And mm.ComKind = 0 Then
            out.AppendLine "M" & vbTab & LCase$(mm.ModuleName) & vbTab & mm.FileName & vbTab & "0" & vbTab & mm.ModuleName
            n = mm.A(mm.RootNode)
            s = "": key = "": lines = ""
            Do While n <> 0
                Select Case mm.Kind(n)
                Case ND_DIM
                    If mm.Text2(n) <> "const" And Not mm.IsMade(n) Then PutVariable out, C, mm, n, "V", ""
                Case ND_TYPE
                    PutRow out, mm, n, "T", LCase$(mm.Text(n)), MembersOf(C, mm, n), ""
                Case ND_PROC
                    PutProcedure out, C, mm, n
                Case ND_EVENT
                    s = s & LCase$(mm.Text(n)) & "|"
                    lines = lines & "," & mm.FileLine(mm.NodeLine(n)): last = n
                End Select
                n = mm.NextNode(n)
            Loop
            If lines <> "" Then PutRow out, mm, last, "E", "events", s, Mid$(lines, 2)
            lines = ""
            For n = 1 To mm.NodeCount - 1
                If mm.Kind(n) = ND_IMPLEMENTS And Not mm.IsMade(n) Then
                    key = key & LCase$(mm.TypeText(n)) & "|"
                    lines = lines & "," & mm.FileLine(mm.NodeLine(n)): last = n
                End If
            Next
            If lines <> "" Then PutRow out, mm, last, "I", "implements", key, Mid$(lines, 2)
        End If
    Next
    DeclarationsOf = out.ToText()
End Function

Private Sub PutRow(ByVal Out As TextBuilder, ByVal Mm As SourceModule, ByVal Node As Long, ByVal Kind As String, ByVal Key As String, ByVal Ty As String, ByVal Lines As String)
    Out.Append Kind: Out.Append vbTab: Out.Append Key: Out.Append vbTab: Out.Append Ty: Out.Append vbTab
    If Lines = "" Then Out.Append CStr(Mm.FileLine(Mm.NodeLine(Node))) Else Out.Append Lines
    Out.Append vbTab: Out.AppendLine Mm.Text(Node)
End Sub

Private Sub PutVariable(ByVal Out As TextBuilder, ByVal C As Compilation, ByVal Mm As SourceModule, ByVal Node As Long, ByVal Kind As String, ByVal Before As String)
    Dim s As String
    s = TypeOf1(C, Mm, Node)
    If (Mm.Flags(Node) And DF_WITHEVENTS) <> 0 Then s = "withevents " & s
    If (Mm.Flags(Node) And DF_PERTHREAD) <> 0 Then s = "perthread " & s
    PutRow Out, Mm, Node, Kind, Before & LCase$(Mm.Text(Node)), s, ""
End Sub

Private Function MembersOf(ByVal C As Compilation, ByVal Mm As SourceModule, ByVal Node As Long) As String
    Dim n As Long
    n = Mm.A(Node)
    Do While n <> 0
        MembersOf = MembersOf & LCase$(Mm.Text(n)) & " " & TypeOf1(C, Mm, n) & "|"
        n = Mm.NextNode(n)
    Loop
End Function

Private Sub PutProcedure(ByVal Out As TextBuilder, ByVal C As Compilation, ByVal Mm As SourceModule, ByVal Node As Long)
    Dim f As Long, kind As String, s As String, n As Long
    f = Mm.Flags(Node)
    kind = "sub"
    If (f And PF_PROPGET) <> 0 Then kind = "get"
    If (f And PF_PROPLET) <> 0 Then kind = "let"
    If (f And PF_PROPSET) <> 0 Then kind = "set"
    n = Mm.A(Node)
    Do While n <> 0
        s = s & TypeName1(C, Mm.TypeId(n)) & "|"
        n = Mm.NextNode(n)
    Loop
    PutRow Out, Mm, Node, "P", LCase$(Mm.Text(Node)) & "." & kind, s & ">" & TypeName1(C, Mm.TypeId(Node)), ""
    PutLocals Out, C, Mm, Mm.B(Node), LCase$(Mm.Text(Node)) & "." & kind & "."
End Sub

Private Sub PutLocals(ByVal Out As TextBuilder, ByVal C As Compilation, ByVal Mm As SourceModule, ByVal Node As Long, ByVal Before As String)
    Dim cs As Long
    Do While Node <> 0
        Select Case Mm.Kind(Node)
        Case ND_DIM
            If Mm.Text2(Node) <> "const" Then PutVariable Out, C, Mm, Node, IIf((Mm.Flags(Node) And DF_STATIC) <> 0, "V", "L"), Before
        Case ND_IF
            PutLocals Out, C, Mm, Mm.B(Node), Before
            PutLocals Out, C, Mm, Mm.C(Node), Before
        Case ND_FOR, ND_FOREACH
            PutLocals Out, C, Mm, Mm.E(Node), Before
        Case ND_DO, ND_WHILE, ND_WITH, ND_SYNCLOCK
            PutLocals Out, C, Mm, Mm.B(Node), Before
        Case ND_SELECT
            cs = Mm.B(Node)
            Do While cs <> 0
                PutLocals Out, C, Mm, Mm.B(cs), Before
                cs = Mm.NextNode(cs)
            Loop
        End Select
        Node = Mm.NextNode(Node)
    Loop
End Sub

' The type of a declaration, with the bounds of an array that has them.
Private Function TypeOf1(ByVal C As Compilation, ByVal Mm As SourceModule, ByVal Node As Long) As String
    Dim b As Long
    TypeOf1 = TypeName1(C, Mm.TypeId(Node))
    If Not C.IsArrayType(Mm.TypeId(Node)) Then Exit Function
    b = Mm.B(Node)
    If b = 0 Then Exit Function
    TypeOf1 = Left$(TypeOf1, Len(TypeOf1) - 1)
    Do While b <> 0
        If Mm.A(b) = 0 Then TypeOf1 = TypeOf1 & Mm.OptionBase Else TypeOf1 = TypeOf1 & BoundOf(C, Mm, Mm.A(b))
        TypeOf1 = TypeOf1 & "-" & BoundOf(C, Mm, Mm.B(b)) & ","
        b = Mm.NextNode(b)
    Loop
    TypeOf1 = TypeOf1 & ")"
End Function

Private Function BoundOf(ByVal C As Compilation, ByVal Mm As SourceModule, ByVal Node As Long) As String
    Dim v As String, ty As Long
    BoundOf = OPEN_MARK
    If C.ConstValue(Mm, Node, v, ty, 0) Then If C.ConstToLongLong(v, ty) Then BoundOf = v
End Function

Private Function TypeName1(ByVal C As Compilation, ByVal Ty As Long) As String
    If C.IsArrayType(Ty) Then
        TypeName1 = TypeName1(C, C.ElemType(Ty)) & "()"
    ElseIf Ty = TY_UNRESOLVED Then
        TypeName1 = OPEN_MARK
    ElseIf C.IsUdtType(Ty) Then
        TypeName1 = "type " & LCase$(C.Module(C.UdtModule(Ty - TY_UDT)).SymbolName & "." & C.UdtName(Ty - TY_UDT))
    ElseIf C.IsFixStr(Ty) Then
        TypeName1 = "string*" & C.FixLen(Ty)
    ElseIf C.IsClassType(Ty) Then
        TypeName1 = "class " & LCase$(C.Module(Ty - TY_CLASS).SymbolName)
    Else
        TypeName1 = CStr(Ty)
    End If
End Function

' ---------------------------------------------------------------- the judgement

' What the program with the declarations Had cannot take of those of Now: a row for each, "file<tab>lines now<tab>lines of the program<tab>procedure<tab>why",
' the lines with commas, "" when it is new or gone. A problem with a procedure ("module.name", small letters) is one only while that procedure is on a call stack.
' Whole: Now is of a text without mistakes; only then it is certain that something is gone.
Public Function ChangeProblems(ByVal Had As String, ByVal Now As String, ByVal Whole As Boolean) As String
    Dim old() As String, rows() As String, k As Long, w() As String, v() As String, at As Collection, mods As Collection, before As String, file As String, why As String, proc As String
    Dim j As Long, e As Long, out As TextBuilder, inStep As Boolean, was As String, seen() As Boolean
    If Had = "" Or Now = "" Then Exit Function
    Set at = New Collection: Set mods = New Collection
    Set out = New TextBuilder
    old = Split(Had, vbLf): rows = Split(Now, vbLf)
    ReDim seen(0 To UBound(old))
    For k = 0 To UBound(old) - 1
        e = InStr(3, old(k), vbTab)
        If Left$(old(k), 1) = "M" Then before = Mid$(old(k), 3, e - 3)
        If Left$(old(k), 1) = "G" Then
            w = Split(old(k), vbTab): AddFirst at, k, w(4) & vbTab & "G" & vbTab & w(1)
        Else
            AddFirst at, k, before & vbTab & Left$(old(k), e - 1)
        End If
    Next
    before = ""
    For k = 0 To UBound(rows) - 1
        If Left$(rows(k), 1) = "M" Then
            w = Split(rows(k), vbTab)
            before = w(1): file = w(2)
            AddFirst mods, k, before
            inStep = False
            If k < UBound(old) Then inStep = (rows(k) = old(k))
            ' (a module that is new: nothing of it was there)
            e = PlaceIn(at, before & vbTab & "M" & vbTab & before)
            GoTo Same
        End If
        If e < 0 Then GoTo Same
        ' (most rows are as they were, and at the same place)
        If inStep Then
            inStep = (k < UBound(old))
            If inStep Then inStep = (Left$(old(k), 1) <> "M")
            If inStep Then If rows(k) = old(k) Then seen(k) = True: GoTo Same
        End If
        w = Split(rows(k), vbTab)
        j = PlaceIn(at, before & vbTab & w(0) & vbTab & w(1))
        why = "": proc = "": was = ""
        If j < 0 Then If Left$(w(2), 10) = "perthread " Then j = PlaceIn(at, before & vbTab & "G" & vbTab & w(1))
        If j < 0 Then
            If w(0) = "V" Then
                If InStr(w(2), "withevents ") > 0 Then why = w(4) & " is new, and WithEvents: the objects that exist have no place for its events"
                If InStr(w(2), "perthread ") > 0 Then why = "the PerThread variable " & w(4) & " is new"
            ElseIf w(0) = "E" Or w(0) = "I" Then
                why = WhyOther(w, rows, k)
            End If
        Else
            seen(j) = True
            v = Split(old(j), vbTab)
            was = v(3)
            If Not IsSame(v(2), w(2)) Then
                why = WhyOther(w, rows, k)
                If w(0) = "L" Or w(0) = "P" Then proc = before & "." & Left$(w(1), InStr(w(1), ".") - 1)
            End If
        End If
        If why <> "" Then out.AppendLine file & vbTab & w(3) & vbTab & was & vbTab & proc & vbTab & why
Same:
    Next
    ' what is gone although the objects that exist have it
    If Whole Then
        For k = 0 To UBound(old) - 1
            Select Case Left$(old(k), 1)
            Case "M"
                w = Split(old(k), vbTab): file = w(2): e = PlaceIn(mods, w(1))
            Case "V", "E", "I"
                If Not seen(k) And e >= 0 Then
                    w = Split(old(k), vbTab): why = ""
                    If w(0) <> "V" Then
                        why = WhyOther(w, old, k)
                    ElseIf InStr(w(2), "withevents ") > 0 Then
                        why = w(4) & " is WithEvents and is gone: the objects that exist still get its events"
                    End If
                    If why <> "" Then out.AppendLine file & vbTab & vbTab & w(3) & vbTab & vbTab & why
                End If
            End Select
        Next
    End If
    ChangeProblems = out.ToText()
End Function

' The declarations Now for the next comparison: the PerThread variables that are gone since Had keep their places in the blocks of the threads, so each can come
' back as it was. A row for each at the end: G, key, type, no line, module.
Public Function WithGone(ByVal Had As String, ByVal Now As String) As String
    Dim old() As String, k As Long, w() As String, before As String, out As TextBuilder, there As Collection
    WithGone = Now
    If InStr(Had, "perthread ") = 0 Then Exit Function
    Set there = New Collection
    old = Split(Now, vbLf)
    For k = 0 To UBound(old) - 1
        If Left$(old(k), 1) = "M" Then before = Split(old(k), vbTab)(1)
        If InStr(old(k), vbTab & "perthread ") > 0 Then AddFirst there, k, before & vbTab & Split(old(k), vbTab)(1)
    Next
    Set out = New TextBuilder
    out.Append Now
    old = Split(Had, vbLf)
    For k = 0 To UBound(old) - 1
        If Left$(old(k), 1) = "M" Then before = Split(old(k), vbTab)(1)
        If InStr(old(k), vbTab & "perthread ") > 0 Then
            w = Split(old(k), vbTab)
            If w(0) = "G" Then before = w(4)
            If PlaceIn(there, before & vbTab & w(1)) < 0 Then out.AppendLine "G" & vbTab & w(1) & vbTab & w(2) & vbTab & vbTab & before
        End If
    Next
    WithGone = out.ToText()
End Function

' The reason for a row W (row K of Rows) that is another one now.
Private Function WhyOther(ByRef W() As String, ByRef Rows() As String, ByVal K As Long) As String
    Select Case W(0)
    Case "T": WhyOther = "the Type " & W(4) & " has changed"
    Case "E": WhyOther = "the events of " & NameIn(Rows, K) & " have changed"
    Case "I": WhyOther = "what " & NameIn(Rows, K) & " implements has changed"
    Case "P": WhyOther = "the declaration of " & W(4) & " has changed, and it is running"
    Case Else: WhyOther = "the declaration of " & W(4) & " has changed"
    End Select
End Function

' The first of Problems that no running procedure is needed for: why, "" when there is none.
Public Function FirstProblem(ByVal Problems As String) As String
    Dim rows() As String, w() As String, k As Long
    rows = Split(Problems, vbLf)
    For k = 0 To UBound(rows) - 1
        w = Split(rows(k), vbTab)
        If w(3) = "" Then FirstProblem = w(4): Exit Function
    Next
End Function

Private Sub AddFirst(ByVal To1 As Collection, ByVal K As Long, ByVal Key As String)
    On Error Resume Next             ' (a name that is there twice is a mistake of its own)
    To1.Add K, Key
End Sub

Private Function PlaceIn(ByVal From As Collection, ByVal Key As String) As Long
    PlaceIn = -1
    On Error Resume Next
    PlaceIn = From(Key)
End Function

' The module that row K is of.
Private Function NameIn(ByRef Rows() As String, ByVal K As Long) As String
    Do While Left$(Rows(K), 1) <> "M"
        K = K - 1
    Loop
    NameIn = Split(Rows(K), vbTab)(4)
End Function

' Equal, as far as both are known.
Private Function IsSame(ByVal A As String, ByVal B As String) As Boolean
    Dim p As Long, q As Long
    If A = B Then IsSame = True: Exit Function
    If InStr(A, OPEN_MARK) = 0 And InStr(B, OPEN_MARK) = 0 Then Exit Function
    p = 1: q = 1
    Do While p <= Len(A) And q <= Len(B)
        If Mid$(A, p, 1) = OPEN_MARK Or Mid$(B, q, 1) = OPEN_MARK Then
            ' (on to the next sign that ends a type, a bound or a member)
            p = EndOfPart(A, p): q = EndOfPart(B, q)
        ElseIf Mid$(A, p, 1) <> Mid$(B, q, 1) Then
            Exit Function
        Else
            p = p + 1: q = q + 1
        End If
    Loop
    IsSame = (p > Len(A) And q > Len(B))
End Function

Private Function EndOfPart(ByVal S As String, ByVal P As Long) As Long
    For EndOfPart = P To Len(S)
        If InStr("|>(),-", Mid$(S, EndOfPart, 1)) > 0 Then Exit Function
    Next
End Function
