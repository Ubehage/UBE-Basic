VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Parser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Builds the syntax tree of one module from its tokens. One Parser per module.
Option Explicit

Private m As SourceModule
Private mDiag As Diagnostics
Private P As Long              ' the current token
Private mNextMore As Boolean     ' after "Next j,": the names of the enclosing loops follow (ParseFor)
Private mFailed As Boolean     ' an error in the current statement: skip to its end
Private mSawProc As Boolean    ' a procedure was read (no Option may follow)
Private mOptions As String     ' the Options read, as "|explicit|base|"
Private mSawDecl As Boolean    ' a declaration that has a type was read (no Def statement may follow)
Private mSawArray As Boolean   ' an array was declared (Option Base must come before)
Private mWith() As Long        ' the With blocks open where the parser is, innermost last
Private mWithCount As Long
Private mIndexAt As Long       ' the token of the last (...) ParseChainAfter read
Private mPerThread As Long     ' ParseDimList reads the variables of a PerThread declaration: DF_PERTHREAD or DF_FORMTHREAD, else 0
Private mStaticProc As Boolean ' in a Static procedure: every Dim is Static
Private mLetValue As Boolean    ' ParseParams reads those of a Property Let or Set: the last is the value
Private mEventParams As Boolean ' ParseParams reads the parameters of an Event

Private mProcWord As String         ' the procedure being read: sub, function, property (a Let or Set) or get
Private Const NO_ME As String = "Me is the object that a class's or form's code belongs to; a standard module has none (as VB6)"

Private Sub Class_Initialize()
    ReDim mWith(0 To 7)
End Sub

Public Sub ParseModule(ByVal Module As SourceModule, ByVal Diag As Diagnostics)
    Dim root As Long, tail As Long, item As Long
    Set m = Module
    Set mDiag = Diag
    P = 0
    mSawArray = False
    mSawProc = False
    mSawDecl = False
    mOptions = "|"
    mLetValue = False
    root = m.NewNode(ND_MODULE, 1)
    m.RootNode = root
    Do
        SkipNewlines
        If Kind() = TK_EOF Then Exit Do
        mFailed = False
        If m.MadeToken > 0 And m.FirstMade = 0 Then If P >= m.MadeToken Then m.FirstMade = m.NodeCount
        If m.CopyToken > 0 And m.CopyNode = 0 Then If P >= m.CopyToken Then m.CopyNode = m.NodeCount
        item = ParseModuleItem()
        If item <> 0 Then
            If tail = 0 Then m.A(root) = item Else m.NextNode(tail) = item
            tail = LastInChain(item)
        End If
        EndStatement
    Loop
    m.CopyEnd = m.NodeCount
    If m.IsClass Then AddDefaultLet tail
End Sub

' A class whose default member can be assigned to gets a hidden procedure for it, Sub $defaultlet(ByVal $v As Variant):
' Me.Member = $v, for an assignment to an object whose class is known only at run time (Compilation checks its type).
Private Sub AddDefaultLet(ByVal Last As Long)
    Dim n As Long, nm As String, hasLet As Boolean, pr As Long, a As Long, t As Long, v As Long
    nm = m.DefaultField
    hasLet = (nm <> "")
    n = m.A(m.RootNode)
    Do While n <> 0 And nm = ""
        If m.Kind(n) = ND_PROC And (m.Flags(n) And PF_DEFAULT) <> 0 Then nm = m.Text(n)
        n = m.NextNode(n)
    Loop
    If nm = "" Then Exit Sub
    n = m.A(m.RootNode)
    Do While n <> 0
        If m.Kind(n) = ND_PROC And (m.Flags(n) And PF_PROPLET) <> 0 Then
            If LCase$(m.Text(n)) = LCase$(nm) Then hasLet = True
        End If
        n = m.NextNode(n)
    Loop
    If Not hasLet Then Exit Sub
    pr = m.NewNode(ND_PROC, TokLine())
    m.Text(pr) = "$defaultlet"
    m.Flags(pr) = PF_FRIEND
    a = m.NewNode(ND_PARAM, TokLine())
    m.Text(a) = "$v"
    m.Flags(a) = PM_BYVAL
    m.TypeId(a) = TY_VARIANT
    m.A(pr) = a
    a = m.NewNode(ND_ASSIGN, TokLine())
    t = m.NewNode(ND_MEMBER, TokLine())
    m.Text(t) = nm
    v = m.NewNode(ND_NAME, TokLine())
    m.Text(v) = "Me"
    m.A(t) = v
    v = m.NewNode(ND_NAME, TokLine())
    m.Text(v) = "$v"
    m.A(a) = t
    m.B(a) = v
    m.B(pr) = a
    m.NextNode(Last) = pr
End Sub

' ---------------------------------------------------------------- tokens

Private Function Kind() As Long
    Kind = m.TokKind(P)
End Function

Private Function Low() As String
    Low = m.TokLow(P)
End Function

Private Function LowAt(ByVal Offset As Long) As String
    If P + Offset < m.TokCount Then LowAt = m.TokLow(P + Offset)
End Function

Private Function KindAt(ByVal Offset As Long) As Long
    If P + Offset < m.TokCount Then KindAt = m.TokKind(P + Offset) Else KindAt = TK_EOF
End Function

Private Function TokLine() As Long
    TokLine = m.TokLine(P)
End Function

Private Sub Advance()
    If m.TokKind(P) <> TK_EOF Then P = P + 1
End Sub

' True when the current token is the word (an identifier without a type character).
Private Function IsWord(ByVal Word As String) As Boolean
    If Kind() = TK_IDENT Then
        If m.TokSuffix(P) = "" Then IsWord = (Low() = Word)
    End If
End Function

Private Function IsOp(ByVal Op As String) As Boolean
    If Kind() = TK_OP Then IsOp = (m.TokText(P) = Op)
End Function

' A dot that goes on a name, a call or an element: one with no space before it (the lexer marks a
' leading dot, the start of a With's .Name, with the suffix "lead").
Private Function IsMemberDot() As Boolean
    If IsOp(".") Then IsMemberDot = (m.TokSuffix(P) = "")
End Function

' c!name, the same as c("name"): the ! belongs to what is right before it.
Private Function IsBang() As Boolean
    If IsOp("!") Then IsBang = (m.TokSuffix(P) = "")
End Function

' A dot or ! that starts a name of a With.
Private Function IsLead() As Boolean
    IsLead = (IsOp(".") Or IsOp("!"))
End Function

' N!name, at the !: an ND_INDEX (Flags 1) of N with the name as its text.
Private Function ParseBang(ByVal N As Long) As Long
    Dim x As Long, a As Long, s As Long
    x = m.NewNode(ND_INDEX, TokLine())
    Advance
    m.Flags(x) = 1
    m.A(x) = N
    s = m.NewNode(ND_STR, TokLine())
    m.Text(s) = ReadName()
    a = m.NewNode(ND_ARG, TokLine())
    m.A(a) = s
    m.B(x) = a
    ParseBang = x
End Function

' .Name inside a With: an ND_MEMBER of an ND_WITHREF that names the innermost With. !Name: ParseBang of it.
Private Function ParseWithRef() As Long
    Dim w As Long, x As Long
    If mWithCount = 0 Then Fail "a name with a leading " & IIf(IsOp("!"), "!", "dot") & " is allowed only inside a With block": Exit Function
    w = m.NewNode(ND_WITHREF, TokLine())
    m.C(w) = mWith(mWithCount - 1)
    If IsOp("!") Then ParseWithRef = ParseBang(w): Exit Function
    Advance ' .
    x = m.NewNode(ND_MEMBER, TokLine())
    m.A(x) = w
    m.Text(x) = ReadName()
    m.TypeId(x) = SuffixType(m.TokSuffix(P - 1))
    ParseWithRef = x
End Function

Private Function AcceptWord(ByVal Word As String) As Boolean
    If IsWord(Word) Then Advance: AcceptWord = True
End Function

Private Function AcceptOp(ByVal Op As String) As Boolean
    If IsOp(Op) Then Advance: AcceptOp = True
End Function

Private Sub ExpectWord(ByVal Word As String)
    If Not AcceptWord(Word) Then Fail "expected " & Word
End Sub

Private Sub ExpectOp(ByVal Op As String)
    If AcceptOp(Op) Then Exit Sub
    If Op = "," Then Fail "expected a comma" Else Fail "expected " & Op
End Sub

Private Function AtStatementEnd() As Boolean
    Dim k As Long
    k = Kind()
    AtStatementEnd = (k = TK_NEWLINE Or k = TK_COLON Or k = TK_EOF)
End Function

' SyncLock at P starts a block: the procedure has an End SyncLock after it. Else it is the name of a procedure of the program.
Private Function EndsLater(ByVal Word As String) As Boolean
    Dim k As Long
    If KindAt(1) = TK_OP Then If LowAt(1) = "=" Then Exit Function
    For k = P + 1 To m.TokCount - 2
        If m.TokKind(k) = TK_IDENT Then
            If m.TokLow(k) = "end" Then
                Select Case m.TokLow(k + 1)
                Case Word: EndsLater = True: Exit Function
                Case "sub", "function", "property": Exit Function
                End Select
            End If
        End If
    Next
End Function

' CallNew before the name of what the new thread runs. Else the word is a name of the program, as programs for VB6 may have it.
Private Function AtCallNew() As Boolean
    If Not IsWord("callnew") Then Exit Function
    If KindAt(1) = TK_IDENT Then
        If InStr(" and or xor eqv imp mod is like to step then else as ", " " & LowAt(1) & " ") > 0 Then Exit Function
    ElseIf KindAt(1) = TK_OP And (LowAt(1) = "." Or LowAt(1) = "!") Then
        If m.TokSuffix(P + 1) = "" Then Exit Function
    Else
        Exit Function
    End If
    If m.OwnCallNew Then Exit Function
    AtCallNew = Not HasProcedure("callnew")
    If AtCallNew Then m.SaysCallNew = True
End Function

' A Public procedure Name of a standard module: other modules mean it when they say CallNew.
Private Sub SeeName(ByVal Name As String)
    If Not m.IsClass Then If LCase$(Name) = "callnew" Then m.GivesCallNew = True
End Sub

' This module has a procedure of its own named Word.
Private Function HasProcedure(ByVal Word As String) As Boolean
    Dim k As Long
    For k = 1 To m.TokCount - 1
        If m.TokKind(k) = TK_IDENT Then
            If m.TokLow(k) = Word And m.TokKind(k - 1) = TK_IDENT Then
                Select Case m.TokLow(k - 1)
                Case "sub", "function", "get": HasProcedure = (LCase$(m.TokText(k)) = Word): If HasProcedure Then Exit Function
                End Select
            End If
        End If
    Next
End Function

' A statement ends here: also at the Else of a one-line If (If a Then Foo Else Bar 1).
Private Function AtCallEnd() As Boolean
    AtCallEnd = AtStatementEnd()
    If Not AtCallEnd Then AtCallEnd = IsWord("else")
End Function

Private Sub Fail(ByVal Message As String)
    If mFailed Then Exit Sub
    mFailed = True
    Dim shown As String
    Select Case Kind()
    Case TK_NEWLINE, TK_EOF: shown = "the end of the line"
    Case TK_STRING: shown = """" & m.TokText(P) & """"
    Case TK_OP: shown = "'" & m.TokText(P) & "'"
    Case TK_DATE: shown = "a date"
    Case Else: shown = "'" & m.TokText(P) & m.TokSuffix(P) & "'"
    End Select
    mDiag.Add m.FileName, TokLine(), Message & ", found " & shown
End Sub

' Every ND_DIM of the chain N becomes Static.
Private Sub MarkStatic(ByVal N As Long)
    Do While N <> 0
        m.Flags(N) = m.Flags(N) Or DF_STATIC
        N = m.NextNode(N)
    Loop
End Sub

' After the error that a block has no End (the parser stands at the End of the procedure): back to the
' line break before it, so that the End Sub is still read and gives no error of its own.
Private Sub MissingEnd()
    If P > 0 Then
        If m.TokKind(P - 1) = TK_NEWLINE Then P = P - 1: mFailed = False
    End If
End Sub

' Text: that the block or procedure Node has no End. It is reported here, where the End should be; at the block itself when the text
' ends here, or when only the procedures made for a form follow.
Private Sub NoEnd(ByVal Node As Long, ByVal Text As String)
    If Not mFailed Then
        If Kind() = TK_EOF Or (AtHeading() And Left$(LowAt(2), 1) = "@") Then
            mDiag.Add m.FileName, m.NodeLine(Node), Text
            mFailed = True
        End If
    End If
    Fail Text
    MissingEnd
End Sub

' The heading of a procedure, which is never a statement of another one.
Private Function AtHeading() As Boolean
    Dim k As Long
    If Kind() <> TK_IDENT Then Exit Function
    Select Case Low()
    Case "public", "private", "friend", "global": k = 1
    End Select
    If LowAt(k) = "static" Then k = k + 1
    Select Case LowAt(k)
    Case "sub", "function": AtHeading = (KindAt(k) = TK_IDENT And KindAt(k + 1) = TK_IDENT)
    Case "property"
        Select Case LowAt(k + 1)
        Case "get", "let", "set": AtHeading = (KindAt(k + 2) = TK_IDENT)
        End Select
    End Select
End Function

Private Sub SkipNewlines()
    Do While Kind() = TK_NEWLINE Or Kind() = TK_COLON
        Advance
    Loop
End Sub

' After a statement: the line must end (or a ":" follows). After an error, the rest is skipped, but not the End of the procedure (Sub A(): x = )1: End Sub).
Private Sub EndStatement()
    If Not mFailed And Not AtStatementEnd() Then Fail "expected the end of the statement"
    If Not mFailed Then Exit Sub
    Do While Kind() <> TK_NEWLINE And Kind() <> TK_EOF
        If Kind() = TK_COLON And LowAt(1) = "end" Then
            Select Case LowAt(2)
            Case "sub", "function", "property": Exit Do
            End Select
        End If
        Advance
    Loop
    mFailed = False
End Sub

Private Function LastInChain(ByVal Node As Long) As Long
    Do While m.NextNode(Node) <> 0
        Node = m.NextNode(Node)
    Loop
    LastInChain = Node
End Function

Private Function ReadName() As String
    If Kind() = TK_IDENT Then
        ReadName = m.TokText(P)
        Advance
    Else
        Fail "expected a name"
    End If
End Function

' ---------------------------------------------------------------- Asm

' Asm [Uses register, ... | SaveAll] ... End Asm. The Lexer gives each line of the block as one token.
Private Function ParseAsm() As Long
    Dim n As Long, ln As Long, tail As Long, labels As String, k As Long, r As String
    n = m.NewNode(ND_ASM, TokLine())
    Advance
    If AcceptWord("saveall") Then
        m.Flags(n) = 1
    ElseIf AcceptWord("uses") Then
        Do
            r = AsmRegister(Low())
            If Kind() <> TK_IDENT Or r = "" Then Fail "expected the name of a register": Exit Do
            If r = "rsp" Or r = "rbp" Then Fail "an Asm block cannot give " & r & " away: the procedure's variables are found through it": Exit Do
            m.Text(n) = m.Text(n) & r & "|"
            Advance
            If Not AcceptOp(",") Then Exit Do
        Loop
    End If
    If Not mFailed And Not AtStatementEnd() Then Fail "expected the end of the line"
    ' the labels first: a jump may come before its label
    labels = "|"
    k = P
    Do While k < m.TokCount
        If m.TokKind(k) = TK_ASM Then
            r = AsmLabel(m.TokText(k))
            If r <> "" Then
                If InStr(labels, "|" & LCase$(r) & "|") > 0 Then mDiag.Add m.FileName, m.TokLine(k), "the label " & r & " is there twice"
                labels = labels & LCase$(r) & "|"
            End If
        ElseIf m.TokKind(k) = TK_IDENT And m.TokLine(k) > m.NodeLine(n) Then
            Exit Do
        End If
        k = k + 1
    Loop
    Do While Kind() <> TK_EOF
        If Kind() = TK_ASM Then
            ln = m.NewNode(ND_ASMLINE, TokLine())
            AsmLine ln, m.TokText(P), labels
            If tail = 0 Then m.A(n) = ln Else m.NextNode(tail) = ln
            tail = ln
        ElseIf Kind() <> TK_NEWLINE And m.TokLine(P) > m.NodeLine(n) Then
            Exit Do
        End If
        Advance
    Loop
    If IsWord("end") And LowAt(1) = "asm" Then
        Advance
        Advance
        If Not mFailed Then ParseAsm = n
    Else
        If Not mFailed Then mDiag.Add m.FileName, m.NodeLine(n), "Asm without End Asm"
        mFailed = True
    End If
End Function

' The label that the line Text starts with (Name:), or "".
Private Function AsmLabel(ByVal Text As String) As String
    Dim k As Long
    k = 1
    Do While k <= Len(Text)
        If Not AsmNameChar(Mid$(Text, k, 1)) Then Exit Do
        k = k + 1
    Loop
    If k = 1 Or Mid$(Text, 1, 1) Like "#" Then Exit Function
    If Left$(LTrim$(Mid$(Text, k)), 1) = ":" Then AsmLabel = Left$(Text, k - 1)
End Function

Private Function AsmNameChar(ByVal c As String) As Boolean
    AsmNameChar = (c >= "a" And c <= "z") Or (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Or c = "_" Or AscW(c) > 127 Or AscW(c) < 0
End Function

' One line for the assembler, in the ND_ASMLINE Node: labels get a name of their own in the program, a VB number (&H1F) an
' assembler's, and the names of the program are kept apart.
Private Sub AsmLine(ByVal Node As Long, ByVal Text As String, ByVal Labels As String)
    Dim out As String, k As Long, j As Long, w As String, lw As String, c As String, started As Boolean, nm As Long, tail As Long, cnt As Long
    w = AsmLabel(Text)
    If w <> "" Then
        out = AsmLabelName(w) & ":"
        Text = LTrim$(Mid$(Text, InStr(Text, ":") + 1))
    End If
    k = 1
    Do While k <= Len(Text)
        c = Mid$(Text, k, 1)
        If c = "&" And InStr(1, "HhOo", Mid$(Text & " ", k + 1, 1)) > 0 Then
            If LCase$(Mid$(Text, k + 1, 1)) = "h" Then out = out & "0x" Else out = out & "0"
            k = k + 2
            Do While k <= Len(Text)
                If Not AsmNameChar(Mid$(Text, k, 1)) Then Exit Do
                out = out & Mid$(Text, k, 1)
                k = k + 1
            Loop
            Do While InStr("&%^", Mid$(Text & " ", k, 1)) > 0
                k = k + 1
            Loop
        ElseIf AsmNameChar(c) Then
            j = k
            Do While k <= Len(Text)
                If Not AsmNameChar(Mid$(Text, k, 1)) Then Exit Do
                k = k + 1
            Loop
            w = Mid$(Text, j, k - j)
            lw = LCase$(w)
            If c >= "0" And c <= "9" Then
                out = out & w
            ElseIf Not started Then
                ' the instruction, after its prefixes
                out = out & lw
                started = InStr(" lock rep repe repz repne repnz xacquire xrelease ", " " & lw & " ") = 0
            ElseIf AsmRegister(lw) <> "" Or InStr(" byte word dword qword tbyte oword xmmword ymmword zmmword mmword ptr short near far cs ds es fs gs ss st z rn rd ru sae ", " " & lw & " ") > 0 Or (lw Like "k#" Or lw Like "mm#" Or lw Like "1to#*") Then
                out = out & lw
            ElseIf InStr(Labels, "|" & lw & "|") > 0 Then
                out = out & AsmLabelName(w)
            Else
                nm = m.NewNode(ND_NAME, TokLine())
                m.Text(nm) = w
                If tail = 0 Then m.A(Node) = nm Else m.NextNode(tail) = nm
                tail = nm
                out = out & ChrW$(1) & cnt & ChrW$(2)
                cnt = cnt + 1
            End If
        Else
            out = out & c
            k = k + 1
        End If
    Loop
    m.Text(Node) = out
End Sub

Private Function AsmLabelName(ByVal Name As String) As String
    Dim k As Long, c As String
    AsmLabelName = ".Lube_"
    For k = 1 To Len(Name)
        c = LCase$(Mid$(Name, k, 1))
        If (c >= "a" And c <= "z") Or (c >= "0" And c <= "9") Or c = "_" Then
            AsmLabelName = AsmLabelName & c
        Else
            AsmLabelName = AsmLabelName & "_u" & Hex$(AscW(c) And &HFFFF&)
        End If
    Next
    AsmLabelName = AsmLabelName & "_${:uid}"
End Function

' ---------------------------------------------------------------- module level

' An error of the whole statement: the rest of its line is skipped.
Private Sub Problem(ByVal Message As String)
    If Not mFailed Then mDiag.Add m.FileName, TokLine(), Message
    mFailed = True
End Sub

Private Function TokText2(ByVal Word As String) As String
    TokText2 = UCase$(Left$(Word, 1)) & Mid$(Word, 2)
End Function

' What an attribute at Name.VB_... = value tells the users of a component about a member; in the library also CodeGen.AddRefusals.
Private Sub ReadNote()
    If Not m.Exposed And Not m.IsLibrary Then Exit Sub
    If Kind() <> TK_IDENT Or LowAt(1) <> "." Or LowAt(3) <> "=" Then Exit Sub
    If m.IsLibrary And LowAt(2) = "vb_ext_key" Then m.AddNote m.TokText(P), LCase$(m.TokText(P + 4)), m.TokText(P + 6)
    If Not m.Exposed Then Exit Sub
    Select Case LowAt(2)
    Case "vb_description", "vb_vardescription": m.AddNote m.TokText(P), "vb_description", m.TokText(P + 4)
    Case "vb_usermemid", "vb_varusermemid": If LowAt(4) = "-" And KindAt(5) = TK_INTEGER Then m.AddNote m.TokText(P), "vb_usermemid", "-" & m.TokText(P + 5)
    Case "vb_helpid", "vb_varhelpid": m.AddNote m.TokText(P), "vb_helpid", m.TokText(P + 4)
    Case "vb_memberflags", "vb_varmemberflags": m.AddNote m.TokText(P), "vb_memberflags", m.TokText(P + 4)
    End Select
End Sub

Private Function ParseModuleItem() As Long
    Dim isPublic As Boolean, sawScope As Boolean, isFriend As Boolean
    If IsWord("attribute") Then
        ' Attribute Name.VB_UserMemId = 0 after a variable of a class makes it the default member
        Advance
        If m.IsClass And Kind() = TK_IDENT And KindAt(1) = TK_OP And LowAt(1) = "." Then
            If (LowAt(2) = "vb_varusermemid" Or LowAt(2) = "vb_usermemid") And LowAt(3) = "=" And KindAt(4) = TK_INTEGER And LowAt(4) = "0" Then
                m.DefaultField = m.TokText(P)
            End If
        End If
        ReadNote
        If KindAt(1) = TK_OP And LowAt(1) = "." Then WarnAttribute mDiag, m, TokLine(), m.TokText(P + 2) Else WarnAttribute mDiag, m, TokLine(), m.TokText(P)
        Do While Not AtStatementEnd(): Advance: Loop
        Exit Function
    End If
    If IsWord("option") Then
        Dim o As String
        o = TokText2(LowAt(1))
        If mSawProc Then Problem "Option " & o & " must come before the first Sub or Function": Exit Function
        If InStr(mOptions, "|" & o & "|") > 0 Then Problem "this module already has an Option " & o: Exit Function
        mOptions = mOptions & o & "|"
        Advance
        If AcceptWord("explicit") Then
            m.Explicit = True
        ElseIf AcceptWord("private") Then
            ' its Public members are for this project only: a program has no other
            ExpectWord "module"
            If m.IsClass And Not mFailed Then P = P - 1: Fail "Option Private Module is for a standard module"
        ElseIf IsWord("console") Then
            m.OptionConsole = TokLine()
            Advance
        ElseIf AcceptWord("base") Then
            If mSawArray Then Fail "Option Base must come before any array declaration": Exit Function
            If Kind() = TK_INTEGER And (m.TokText(P) = "0" Or m.TokText(P) = "1") Then
                If m.TokText(P) = "1" Then m.OptionBase = 1 Else m.OptionBase = 0
                Advance
            Else
                Fail "Option Base must be 0 or 1"
            End If
        ElseIf AcceptWord("compare") Then
            If AcceptWord("text") Then
                m.CompareText = True
            ElseIf AcceptWord("binary") Then
                m.CompareText = False
            ElseIf IsWord("database") Then
                Fail "Option Compare Database is for Microsoft Access only: expected Text or Binary"
            Else
                Fail "expected Text or Binary"
            End If
        Else
            Fail "expected Explicit, Console, Base, Compare or Private Module"
        End If
        Exit Function
    End If
    If DefWordType() <> 0 Then ParseDef: Exit Function
    If IsWord("global") And m.IsClass Then Fail "Global is allowed only in a standard module (as VB6); a class has Public": Exit Function
    If IsWord("public") Or IsWord("global") Then
        isPublic = True: sawScope = True: Advance
    ElseIf IsWord("private") Or IsWord("dim") Then
        sawScope = True: Advance
    ElseIf IsWord("friend") Then
        If Not m.IsClass Then Fail "Friend is allowed only in a class": Exit Function
        isFriend = True: sawScope = True: Advance
    End If
    ' a procedure or Declare without Public or Private is Public, as in VB6
    If Not sawScope Then isPublic = True
    If IsWord("static") And (LowAt(1) = "sub" Or LowAt(1) = "function" Or LowAt(1) = "property") Then
        ' [Public | Private | Friend] Static Sub|Function|Property: all its locals are Static
        Advance
        mStaticProc = True
        ParseModuleItem = ParseProc(isPublic, isFriend)
        mStaticProc = False
        If ParseModuleItem <> 0 Then m.Flags(ParseModuleItem) = m.Flags(ParseModuleItem) Or PF_STATIC
        Exit Function
    End If
    If m.IsLibrary And (IsWord("hides") Or IsWord("shows")) And KindAt(1) = TK_IDENT Then
        ' UBE's own, for std-lib: inherited members and events that programs do not see from this class on, or see again
        Dim hd As Long, hn As Long
        hd = 0
        If IsWord("shows") Then hd = 1
        Advance
        Do While Kind() = TK_IDENT
            hn = m.NewNode(ND_HIDES, TokLine())
            m.Text(hn) = ReadName()
            m.Flags(hn) = hd
            m.NextNode(hn) = ParseModuleItem
            ParseModuleItem = hn
        Loop
        Exit Function
    End If
    If (m.IsLibrary Or m.FirstMade > 0) And IsWord("inherits") Then
        ' UBE's own, for std-lib: the class extends another one (compiler/DESIGN.md "Inheritance")
        If sawScope Or Not m.IsClass Then Fail "Inherits stands alone in a class": Exit Function
        Dim ih As Long
        ih = m.NewNode(ND_IMPLEMENTS, TokLine())
        m.Flags(ih) = 1
        Advance
        m.Text(ih) = ReadName()
        m.TypeText(ih) = m.Text(ih)
        ParseModuleItem = ih
    ElseIf IsWord("implements") Then
        If sawScope Then Fail "Implements has no Public or Private": Exit Function
        If Not m.IsClass Then Fail "Implements is allowed only in a class": Exit Function
        Dim im As Long
        im = m.NewNode(ND_IMPLEMENTS, TokLine())
        Advance
        m.Text(im) = ReadName()
        If IsOp(".") Then Advance: m.Text(im) = m.Text(im) & "." & ReadName()
        m.TypeText(im) = m.Text(im)
        ParseModuleItem = im
    ElseIf IsWord("sub") Or IsWord("function") Or IsWord("property") Then
        ParseModuleItem = ParseProc(isPublic, isFriend)
    ElseIf isFriend Then
        Fail "Friend goes only with Sub, Function or Property"
    ElseIf IsWord("static") Then
        Fail "Static is allowed only in a procedure, or before Sub, Function or Property"
    ElseIf IsWord("declare") Then
        ParseModuleItem = ParseDeclare(isPublic)
    ElseIf IsWord("const") Then
        Advance
        ParseModuleItem = ParseConstList(isPublic And sawScope, True)   ' a bare Const is Private
    ElseIf IsWord("type") Then
        If m.IsClass And isPublic And Not m.Exposed Then Fail "a class that only its own program sees can have only a Private Type (as VB6)": Exit Function
        ParseModuleItem = ParseTypeBlock(isPublic)
    ElseIf IsWord("enum") Then
        ParseModuleItem = ParseEnumBlock(isPublic)
    ElseIf IsWord("event") Then
        If sawScope And Not isPublic Then Fail "an Event is always Public (as VB6)": Exit Function
        ParseModuleItem = ParseEvent()
    ElseIf sawScope Then
        If AtPerThread() Then
            If m.IsClass Then Fail "PerThread is for a variable of a standard module": Exit Function
            If IsWord("perthread") Then mPerThread = DF_PERTHREAD Else mPerThread = DF_FORMTHREAD
            Advance
            If IsWord("const") Then Fail "a Const never changes: it cannot be PerThread": Exit Function
        End If
        ParseModuleItem = ParseDimList(isPublic, True)
        mPerThread = 0
    Else
        Fail "expected a declaration or a procedure (statements must be inside a procedure)"
    End If
End Function

' The word PerThread before the name of a variable (alone it is a name itself).
Private Function AtPerThread() As Boolean
    If KindAt(1) <> TK_IDENT Then Exit Function
    If IsWord("perthread") Or (m.IsLibrary And IsWord("performthread")) Then AtPerThread = (LowAt(1) <> "as")
End Function

' The type that the word of a Def statement (DefInt ...) stands for; 0: the current token is no such word.
Private Function DefWordType() As Long
    If Kind() <> TK_IDENT Then Exit Function
    If m.TokSuffix(P) <> "" Then Exit Function
    Select Case Low()
    Case "defbool": DefWordType = TY_BOOLEAN
    Case "defbyte": DefWordType = TY_BYTE
    Case "defint": DefWordType = TY_INTEGER
    Case "deflng": DefWordType = TY_LONG
    Case "deflnglng", "deflngptr": DefWordType = TY_LONGLONG
    Case "defcur": DefWordType = TY_CURRENCY
    Case "defsng": DefWordType = TY_SINGLE
    Case "defdbl": DefWordType = TY_DOUBLE
    Case "defdec": DefWordType = TY_DECIMAL
    Case "defdate": DefWordType = TY_DATE
    Case "defstr": DefWordType = TY_STRING
    Case "defvar": DefWordType = TY_VARIANT
    Case "defobj": DefWordType = TY_OBJECT
    End Select
End Function

' DefInt A, C-F: what has a name with one of these first letters, and no type of its own, gets the type.
Private Sub ParseDef()
    Dim ty As Long, a As Long, b As Long, k As Long, w As String
    w = m.TokText(P)
    ty = DefWordType()
    If mSawDecl Then Problem w & " must come before the declarations (as VB6)": Exit Sub
    Do
        Advance
        a = ReadLetter()
        If mFailed Then Exit Sub
        b = a
        If AcceptOp("-") Then b = ReadLetter()
        If mFailed Then Exit Sub
        If b < a Then k = a: a = b: b = k
        For k = a To b
            If Not m.SetDefault(k, ty) Then Problem "the letter " & UCase$(ChrW$(97 + k)) & " has a type from a Def statement already": Exit Sub
        Next
    Loop While IsOp(",")
End Sub

Private Function ReadLetter() As Long
    If Kind() = TK_IDENT And Len(m.TokText(P)) = 1 And m.TokSuffix(P) = "" Then
        ReadLetter = AscW(Low()) - 97
        If ReadLetter >= 0 And ReadLetter <= 25 Then Advance: Exit Function
    End If
    Fail "expected a letter from A to Z"
End Function

' [Public] Event Name[(parameters)] in a class (compiler/DESIGN.md "Events"): an ND_EVENT. No Optional,
' no ParamArray, no result, not named Class_Initialize or Class_Terminate (as VB6). Its arguments are
' given by position only (PF_NONAMED).
Private Function ParseEvent() As Long
    Dim n As Long
    If Not m.IsClass Then Fail "Event is allowed only in a class (as VB6)": Exit Function
    n = m.NewNode(ND_EVENT, TokLine())
    Advance ' Event
    m.Text(n) = ReadName()
    If mFailed Then Exit Function
    If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "an event's name has no type character": Exit Function
    Select Case LCase$(m.Text(n))
    Case "class_initialize", "class_terminate"
        P = P - 1: Fail "an event cannot be named " & m.Text(n) & " (as VB6)": Exit Function
    End Select
    m.Flags(n) = PF_NONAMED
    If IsOp("(") Then
        mEventParams = True
        m.A(n) = ParseParams()
        mEventParams = False
        If mFailed Then Exit Function
    End If
    If IsWord("as") Then Fail "an event gives no value (as VB6)": Exit Function
    ParseEvent = n
End Function

' [Public | Private] Type Name, one member a line (name[(bounds)] As type), End Type: an ND_TYPE (Text
' the name, A the chain of members as ND_DIM, Flags DF_PUBLIC). After an error the rest of the block is
' skipped, so its lines do not give errors of their own.
Private Function ParseTypeBlock(ByVal isPublic As Boolean) As Long
    Dim n As Long, mem As Long, tail As Long
    n = m.NewNode(ND_TYPE, TokLine())
    Advance ' Type
    m.Text(n) = ReadName()
    If Not mFailed Then
        If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "a Type's name has no type character"
    End If
    If Not mFailed And Not AtStatementEnd() Then Fail "expected the end of the line after the Type's name"
    If isPublic Then m.Flags(n) = DF_PUBLIC
    Do While Not mFailed
        SkipNewlines
        If Kind() = TK_EOF Then Fail "Type without End Type": Exit Do
        If IsWord("end") Then
            If LowAt(1) = "type" Then
                If m.A(n) = 0 Then Fail "a Type needs at least one member": Exit Do
                Advance
                Advance
                ParseTypeBlock = n
                Exit Function
            End If
            Advance
            Fail "expected End Type"
            Exit Do
        End If
        mem = ParseTypeMember()
        If mFailed Then Exit Do
        If tail = 0 Then m.A(n) = mem Else m.NextNode(tail) = mem
        tail = mem
        If Not AtStatementEnd() Then Fail "expected the end of the line after a member of a Type"
    Loop
    ' skip to the end of the block
    Do While Kind() <> TK_EOF
        If IsWord("end") Then
            If LowAt(1) = "type" Then Advance: Advance: Exit Do
        End If
        Advance
    Loop
End Function

' [Public | Private] Enum Name, one member a line (name [= constant]), End Enum: an ND_ENUM (Text the
' name, A the chain of members, Flags DF_PUBLIC). A member is an ND_DIM constant of type Long with
' DF_ENUM: A its value (0: the member before + 1, or 0 for the first), C the ND_ENUM, D the member
' before (0 for the first). After an error the rest of the block is skipped.
Private Function ParseEnumBlock(ByVal isPublic As Boolean) As Long
    Dim n As Long, mem As Long, tail As Long
    n = m.NewNode(ND_ENUM, TokLine())
    Advance ' Enum
    m.Text(n) = ReadName()
    If Not mFailed Then
        If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "an Enum's name has no type character"
    End If
    If Not mFailed And Not AtStatementEnd() Then Fail "expected the end of the line after the Enum's name"
    If isPublic Then m.Flags(n) = DF_PUBLIC
    Do While Not mFailed
        SkipNewlines
        If Kind() = TK_EOF Then Fail "Enum without End Enum": Exit Do
        If IsWord("end") Then
            If LowAt(1) = "enum" Then
                If m.A(n) = 0 Then Fail "an Enum needs at least one member": Exit Do
                Advance
                Advance
                ParseEnumBlock = n
                Exit Function
            End If
            Advance
            Fail "expected End Enum"
            Exit Do
        End If
        mem = m.NewNode(ND_DIM, TokLine())
        m.Text(mem) = ReadName()
        If mFailed Then Exit Do
        If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "a member of an Enum has no type character": Exit Do
        m.Text2(mem) = "const"
        m.TypeId(mem) = TY_LONG
        m.Flags(mem) = DF_MODULE Or DF_ENUM
        If isPublic Then m.Flags(mem) = m.Flags(mem) Or DF_PUBLIC
        m.C(mem) = n
        m.D(mem) = tail
        If AcceptOp("=") Then
            m.A(mem) = ParseExpr()
            If mFailed Then Exit Do
        End If
        If tail = 0 Then m.A(n) = mem Else m.NextNode(tail) = mem
        tail = mem
        If Not AtStatementEnd() Then Fail "expected the end of the line after a member of an Enum"
    Loop
    ' skip to the end of the block
    Do While Kind() <> TK_EOF
        If IsWord("end") Then
            If LowAt(1) = "enum" Then Advance: Advance: Exit Do
        End If
        Advance
    Loop
End Function

' name[(bounds)] As type: a member of a Type (an ND_DIM; a fixed array's bounds in B).
Private Function ParseTypeMember() As Long
    Dim n As Long, isArr As Boolean
    n = m.NewNode(ND_DIM, TokLine())
    m.Text(n) = ReadName()
    If mFailed Then Exit Function
    If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "a member of a Type is declared with As, not a type character": Exit Function
    If AcceptOp("(") Then
        isArr = True
        mSawArray = True
        If Not AcceptOp(")") Then
            m.B(n) = ParseBounds()
            If mFailed Then Exit Function
            ExpectOp ")"
            If mFailed Then Exit Function
        End If
    End If
    If Not AcceptWord("as") Then Fail "a member of a Type needs As and its type": Exit Function
    If IsWord("new") Then Fail "As New is not allowed in a Type (as VB6)": Exit Function
    m.TypeId(n) = ParseTypeName(False, n)
    If mFailed Then Exit Function
    If isArr Then m.TypeId(n) = -m.TypeId(n) - 1      ' array of (Compilation.ArrayOf)
    ParseTypeMember = n
End Function

' The name of a new variable, constant or parameter: the words that statements are made of are none (as VB6).
Private Function ReadNewName() As String
    If Kind() = TK_IDENT Then
        If InStr(" addressof and as byref byval call case const declare dim do each else elseif empty end enum eqv erase event exit false for friend " & _
            "function global gosub goto if imp implements in is let like loop me mod new next not nothing null on option optional or paramarray preserve " & _
            "private public raiseevent redim resume return select set static stop sub then to true type typeof until wend while with withevents xor ", _
            " " & Low() & " ") > 0 Then Fail "a variable, constant or parameter cannot be called " & m.TokText(P) & ", a word of the language": Exit Function
    End If
    ReadNewName = ReadName()
End Function

' Name[(bounds)] [As Type] [, ...] after Dim/Public/Private. An array's TypeId is "array of" its
' element type (-T - 1, Compilation.ArrayOf); B holds its bounds, 0 for a dynamic array (Name()).
Private Function ParseDimList(ByVal isPublic As Boolean, ByVal atModule As Boolean) As Long
    Dim first As Long, tail As Long, n As Long, isArr As Boolean, withEv As Boolean
    mSawDecl = True
    If AtPerThread() Then Fail "PerThread is for a variable of a standard module, outside procedures": Exit Function
    Do
        withEv = False
        If IsWord("withevents") Then
            If Not atModule Then Fail "WithEvents is allowed only for a variable of a class, outside procedures (as VB6)": Exit Function
            If Not m.IsClass Then Fail "WithEvents is allowed only in a class (as VB6)": Exit Function
            Advance
            withEv = True
        End If
        n = m.NewNode(ND_DIM, TokLine())
        m.Text(n) = ReadNewName()
        m.TypeId(n) = SuffixType(m.TokSuffix(P - 1))
        If mFailed Then Exit Function
        isArr = False
        If AcceptOp("(") Then
            isArr = True
            mSawArray = True
            If Not AcceptOp(")") Then
                m.B(n) = ParseBounds()
                If mFailed Then Exit Function
                ExpectOp ")"
                If mFailed Then Exit Function
            End If
        End If
        If AcceptWord("as") Then
            If m.TypeId(n) <> TY_NONE Then Fail "a name with a type character cannot have As": Exit Function
            If AcceptWord("new") Then m.Flags(n) = m.Flags(n) Or DF_NEW
            If isPublic And atModule And m.IsClass Then
                m.TypeId(n) = ParseTypeName(False, n, "a class cannot have a Public fixed-length String (as VB6; make it Private, or a Property)")
            Else
                m.TypeId(n) = ParseTypeName(False, n)
            End If
            If (m.Flags(n) And DF_NEW) <> 0 And m.TypeId(n) <> TY_UNRESOLVED And Not mFailed Then
                Fail "As New needs a class": Exit Function
            End If
        End If
        If withEv Then
            If isArr Then Fail "a WithEvents variable cannot be an array (as VB6)": Exit Function
            If (m.Flags(n) And DF_NEW) <> 0 Then Fail "a WithEvents variable cannot be As New (as VB6)": Exit Function
            If m.TypeId(n) <> TY_UNRESOLVED Then Fail "WithEvents needs As and a class that has events": Exit Function
            m.Flags(n) = m.Flags(n) Or DF_WITHEVENTS
        End If
        ' (the variables that a form file makes are its controls)
        If m.FirstMade > 0 And atModule Then m.Flags(n) = m.Flags(n) Or DF_CONTROL
        If m.TypeId(n) = TY_NONE Then m.TypeId(n) = m.DefaultType(m.Text(n))
        If isArr Then
            If isPublic And atModule And m.IsClass Then Fail "a class cannot have a Public array (as VB6)": Exit Function
            m.TypeId(n) = -m.TypeId(n) - 1
        End If
        If isPublic Then m.Flags(n) = m.Flags(n) Or DF_PUBLIC
        If atModule Then m.Flags(n) = m.Flags(n) Or DF_MODULE
        m.Flags(n) = m.Flags(n) Or mPerThread
        If first = 0 Then first = n Else m.NextNode(tail) = n
        tail = n
        If Not AcceptOp(",") Then Exit Do
    Loop
    ParseDimList = first
End Function

' [lower To] upper [, ...] of Dim and ReDim: a chain of ND_BOUND (A: lower or 0, B: upper).
Private Function ParseBounds() As Long
    Dim first As Long, tail As Long, b As Long, e As Long
    Do
        b = m.NewNode(ND_BOUND, TokLine())
        e = ParseExpr()
        If mFailed Then Exit Function
        If AcceptWord("to") Then
            m.A(b) = e
            m.B(b) = ParseExpr()
            If mFailed Then Exit Function
        Else
            m.B(b) = e
        End If
        If first = 0 Then first = b Else m.NextNode(tail) = b
        tail = b
        If Not AcceptOp(",") Then Exit Do
    Loop
    ParseBounds = first
End Function

' Name [As Type] = expression [, ...] after Const. Kept as ND_DIM with Flags DF_* and A = value;
' Text2 = "const".
Private Function ParseConstList(ByVal isPublic As Boolean, ByVal atModule As Boolean) As Long
    Dim first As Long, tail As Long, n As Long
    Do
        n = m.NewNode(ND_DIM, TokLine())
        m.Text(n) = ReadNewName()
        m.Text2(n) = "const"
        m.TypeId(n) = SuffixType(m.TokSuffix(P - 1))
        If mFailed Then Exit Function
        If AcceptWord("as") Then
            m.TypeId(n) = ParseTypeName(False, n, "a Const cannot be a fixed-length String (as VB6)")
            If m.TypeId(n) = TY_OBJECT And Not mFailed Then P = P - 1: Fail "a Const is a number, a String, a Boolean or a Date"
        End If
        If m.TypeId(n) = TY_VARIANT Then m.TypeId(n) = TY_NONE      ' As Variant: the type of its value
        If mFailed Then Exit Function
        ExpectOp "="
        If mFailed Then Exit Function
        m.A(n) = ParseExpr()
        If isPublic Then m.Flags(n) = m.Flags(n) Or DF_PUBLIC
        If atModule Then m.Flags(n) = m.Flags(n) Or DF_MODULE
        If first = 0 Then first = n Else m.NextNode(tail) = n
        tail = n
        If Not AcceptOp(",") Then Exit Do
    Loop
    ParseConstList = first
End Function

Private Function SuffixType(ByVal Suffix As String) As Long
    Select Case Suffix
    Case "%": SuffixType = TY_INTEGER
    Case "&": SuffixType = TY_LONG
    Case "^": SuffixType = TY_LONGLONG
    Case "$": SuffixType = TY_STRING
    Case "!": SuffixType = TY_SINGLE
    Case "#": SuffixType = TY_DOUBLE
    Case "@": SuffixType = TY_CURRENCY
    Case Else: SuffixType = TY_NONE
    End Select
End Function

' The type after As, for Node. AllowAny: "As Any" in a Declare (given as TY_NONE). Any other name is a
' class, a Type or an Enum: TY_UNRESOLVED with the name (or Module.Name) in TypeText, resolved when every
' module is read. String * length gives TY_FIXPEND with the length in E(Node); NoFixed, when given, is
' the error for it where a fixed-length String is not allowed (reported, and read on as a String).
Private Function ParseTypeName(ByVal AllowAny As Boolean, ByVal Node As Long, Optional ByVal NoFixed As String) As Long
    Dim w As String
    w = Low()
    If Kind() <> TK_IDENT Then Fail "expected a type": Exit Function
    Advance
    Select Case w
    Case "variant": ParseTypeName = TY_VARIANT
    Case "decimal": ParseTypeName = TY_DECIMAL: NewTypeName Node
    Case "long128": ParseTypeName = TY_LONG128: NewTypeName Node
    Case "date": ParseTypeName = TY_DATE
    Case "object": ParseTypeName = TY_OBJECT
    Case "boolean": ParseTypeName = TY_BOOLEAN
    Case "byte": ParseTypeName = TY_BYTE
    Case "integer": ParseTypeName = TY_INTEGER
    Case "long": ParseTypeName = TY_LONG
    Case "longlong", "longptr": ParseTypeName = TY_LONGLONG: NewTypeName Node
    Case "string"
        ParseTypeName = TY_STRING
        If AcceptOp("*") Then
            ' String * length (compiler/DESIGN.md "Fixed-length strings"): as VB6, the length is a whole
            ' number or the name of a constant; Compilation.ResolveTypes works it out
            ' where it is not allowed the error is reported, and the line is read on as As String
            If NoFixed <> "" And Not mFailed Then P = P - 1: Fail NoFixed: mFailed = False: P = P + 1
            Dim ln As Long
            If Kind() = TK_INTEGER Then
                ln = m.NewNode(ND_NUM, TokLine())
                m.Text(ln) = m.TokText(P)
                m.Text2(ln) = m.TokSuffix(P)
            ElseIf Kind() = TK_IDENT And m.TokSuffix(P) = "" Then
                ln = m.NewNode(ND_NAME, TokLine())
                m.Text(ln) = m.TokText(P)
            Else
                Fail "the length of a fixed-length String is a whole number or the name of a constant (as VB6)"
                Exit Function
            End If
            Advance
            If NoFixed = "" Then m.E(Node) = ln: ParseTypeName = TY_FIXPEND
        End If
    Case "single": ParseTypeName = TY_SINGLE
    Case "double": ParseTypeName = TY_DOUBLE
    Case "currency": ParseTypeName = TY_CURRENCY
    Case "any"
        If Not AllowAny Then Fail "As Any is allowed only in a Declare"
        ParseTypeName = TY_NONE
    Case Else
        If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "expected a type": Exit Function
        m.TypeText(Node) = m.TokText(P - 1)
        ' Module.Name: a Type or Enum of that module; a library's or the project's name may come first
        Do While AcceptOp(".")
            If Kind() <> TK_IDENT Then Fail "expected a type": Exit Function
            If m.TokSuffix(P) <> "" Then Fail "expected a type": Exit Function
            m.TypeText(Node) = m.TypeText(Node) & "." & m.TokText(P)
            Advance
        Loop
        ParseTypeName = TY_UNRESOLVED
    End Select
End Function

' The type just read is one that VB6 does not have, so a program may have a Type of its own with that name: Compilation.ResolveTypes looks.
Private Sub NewTypeName(ByVal Node As Long)
    If Not m.IsLibrary Then m.TypeText(Node) = m.TokText(P - 1)
End Sub

' The class that New and TypeOf name, perhaps with the name of its library or project before it (VBA.Collection).
Private Sub ClassName(ByVal Node As Long)
    m.TypeText(Node) = m.TokText(P)
    Do While KindAt(1) = TK_OP
        If LowAt(1) <> "." Or KindAt(2) <> TK_IDENT Then Exit Do
        Advance
        Advance
        m.TypeText(Node) = m.TypeText(Node) & "." & m.TokText(P)
    Loop
    m.Text(Node) = m.TokText(P)
    m.TypeId(Node) = TY_UNRESOLVED
    Advance
End Sub

Private Function ParseParams() As Long
    Dim first As Long, tail As Long, n As Long, isArr As Boolean, params As Boolean, late As Boolean
    ExpectOp "("
    If mFailed Then Exit Function
    If AcceptOp(")") Then Exit Function
    Do
        n = m.NewNode(ND_PARAM, TokLine())
        If IsWord("paramarray") Then
            If mEventParams Then Fail "an event cannot have a ParamArray (as VB6)": Exit Function
            If late Or params Then Fail "a ParamArray must be the last parameter (as VB6)": Exit Function
            If first <> 0 Then
                If m.Text3(tail) = "optional" Then Fail "a ParamArray cannot follow an Optional parameter (as VB6)": Exit Function
            End If
            Advance
            params = True
            m.Flags(n) = PM_PARAMARRAY
        ElseIf late Or (params And Not mLetValue) Then
            If params Then Fail "a ParamArray must be the last parameter (as VB6)" Else Fail "a parameter after an Optional one must be Optional too"
            Exit Function
        ElseIf params Then
            late = True          ' the value of a Property Let or Set
        End If
        If (IsWord("optional") Or IsWord("byval") Or IsWord("byref")) And (m.Flags(n) And PM_PARAMARRAY) <> 0 Then Fail "a ParamArray takes no Optional, ByVal or ByRef (as VB6)": Exit Function
        If IsWord("optional") And mEventParams Then Fail "an event cannot have Optional parameters (as VB6)": Exit Function
        If AcceptWord("optional") Then m.Text3(n) = "optional"
        If AcceptWord("byval") Then
            m.Flags(n) = PM_BYVAL
        ElseIf m.Flags(n) = 0 Then
            AcceptWord "byref"
        End If
        m.Text(n) = ReadNewName()
        m.TypeId(n) = SuffixType(m.TokSuffix(P - 1))
        If mFailed Then Exit Function
        isArr = False
        If AcceptOp("(") Then
            ExpectOp ")"
            If mFailed Then Exit Function
            If (m.Flags(n) And PM_BYVAL) <> 0 Then Fail "an array parameter cannot be ByVal (as VB6)": Exit Function
            If m.Text3(n) = "optional" Then Fail "an array parameter cannot be Optional (as VB6)": Exit Function
            isArr = True
        End If
        If AcceptWord("as") Then
            m.TypeId(n) = ParseTypeName(True, n, "a parameter cannot be a fixed-length String (as VB6; give it As String)")
            If mFailed Then Exit Function
            If m.TypeId(n) = TY_NONE And LCase$(m.TokText(P - 1)) = "any" Then m.Text2(n) = "any"
        End If
        If m.TypeId(n) = TY_NONE And m.Text2(n) <> "any" Then
            If (m.Flags(n) And PM_PARAMARRAY) <> 0 Then m.TypeId(n) = TY_VARIANT Else m.TypeId(n) = m.DefaultType(m.Text(n))
        End If
        If (m.Flags(n) And PM_PARAMARRAY) <> 0 And (Not isArr Or m.TypeId(n) <> TY_VARIANT) Then Fail "a ParamArray is an array of Variants: ParamArray " & m.Text(n) & "() As Variant (as VB6)": Exit Function
        If isArr Then
            m.TypeId(n) = -m.TypeId(n) - 1      ' array of (Compilation.ArrayOf)
        End If
        If m.Text3(n) = "optional" Then
            ' A: the default value (a constant expression); without one, the type's empty value
            If AcceptOp("=") Then m.A(n) = ParseExpr()
        ElseIf first <> 0 Then
            If m.Text3(tail) = "optional" Then
                If Not mLetValue Then Fail "a parameter after an Optional one must be Optional too": Exit Function
                late = True      ' the value of a Property Let or Set
            End If
        End If
        If first = 0 Then first = n Else m.NextNode(tail) = n
        tail = n
        If Not AcceptOp(",") Then Exit Do
    Loop
    ExpectOp ")"
    ParseParams = first
End Function

' Attribute Proc.UBE_ArgNames = "A B C": parameter i of procedure N is named by the i-th name in
' calls (its B: an ND_STR with that name). One name for every parameter, else False.
Private Function SetArgNames(ByVal N As Long, ByVal Names As String) As Boolean
    Dim nm() As String, p As Long, i As Long, s As Long
    nm = Split(Trim$(Names), " ")
    p = m.A(N)
    Do While p <> 0
        If i > UBound(nm) Then Exit Do
        If nm(i) = "" Then Exit Do
        s = m.NewNode(ND_STR, TokLine())
        m.Text(s) = nm(i)
        m.B(p) = s
        i = i + 1
        p = m.NextNode(p)
    Loop
    If p <> 0 Or i <= UBound(nm) Then Exit Function
    SetArgNames = True
End Function

Private Function ParseDeclare(ByVal isPublic As Boolean) As Long
    Dim n As Long, isFunction As Boolean, pm As Long, wide As Boolean
    mSawDecl = True
    Advance ' Declare
    AcceptWord "ptrsafe"
    wide = AcceptWord("unicode")
    n = m.NewNode(ND_DECLARE, TokLine())
    If AcceptWord("function") Then
        isFunction = True
    ElseIf Not AcceptWord("sub") Then
        Fail "expected Sub or Function": Exit Function
    End If
    m.Text(n) = ReadName()
    m.TypeId(n) = SuffixType(m.TokSuffix(P - 1))
    AcceptWord "cdecl"
    ExpectWord "lib"
    If Kind() <> TK_STRING Then Fail "expected the library name in quotes": Exit Function
    m.Text2(n) = m.TokText(P)
    Advance
    If AcceptWord("alias") Then
        If Kind() <> TK_STRING Then Fail "expected the alias in quotes": Exit Function
        m.Text3(n) = m.TokText(P)
        Advance
    Else
        m.Text3(n) = m.Text(n)
    End If
    If IsOp("(") Then m.A(n) = ParseParams()
    If isFunction Then
        m.Flags(n) = PF_FUNCTION
        If AcceptWord("as") Then m.TypeId(n) = ParseTypeName(False, n, "a Function cannot give a fixed-length String (as VB6; give it As String)")
        If m.TypeId(n) = TY_NONE And Not mFailed Then m.TypeId(n) = m.DefaultType(m.Text(n))
        If m.TypeId(n) < 0 And Not mFailed Then Fail "a Declare cannot give an array"
        If m.TypeId(n) = TY_DECIMAL And Not mFailed Then Fail "a Declare cannot give a Decimal"
        If m.TypeId(n) = TY_LONG128 And Not mFailed Then Fail "a Declare cannot give a Long128"
    End If
    pm = m.A(n)
    Do While pm <> 0
        If m.TypeId(pm) = TY_DECIMAL And (m.Flags(pm) And PM_BYVAL) <> 0 And Not mFailed Then Fail "a Declare cannot take a Decimal ByVal (ByRef gives its address)"
        If m.TypeId(pm) = TY_LONG128 And (m.Flags(pm) And PM_BYVAL) <> 0 And Not mFailed Then Fail "a Declare cannot take a Long128 ByVal (ByRef gives its address)"
        pm = m.NextNode(pm)
    Loop
    If isPublic Then m.Flags(n) = m.Flags(n) Or PF_PUBLIC: SeeName m.Text(n)
    If wide Then m.Flags(n) = m.Flags(n) Or PF_UNICODE
    If isPublic And m.IsClass Then Fail "a Declare in a class module must be Private"
    ParseDeclare = n
End Function

Private Function ParseProc(ByVal isPublic As Boolean, ByVal isFriend As Boolean) As Long
    Dim n As Long, endWord As String
    mNextMore = False
    mSawProc = True
    mSawDecl = True
    n = m.NewNode(ND_PROC, TokLine())
    If AcceptWord("sub") Then
        endWord = "sub"
    ElseIf AcceptWord("function") Then
        endWord = "function"
        m.Flags(n) = PF_FUNCTION
    Else
        Advance ' Property
        endWord = "property"
        If AcceptWord("get") Then
            m.Flags(n) = PF_FUNCTION Or PF_PROPGET
        ElseIf AcceptWord("let") Then
            m.Flags(n) = PF_PROPLET
        ElseIf AcceptWord("set") Then
            m.Flags(n) = PF_PROPSET
        Else
            Fail "expected Get, Let or Set"
            Exit Function
        End If
    End If
    m.Text(n) = ReadName()
    m.TypeId(n) = SuffixType(m.TokSuffix(P - 1))
    If mFailed Then Exit Function
    mLetValue = (m.Flags(n) And (PF_PROPLET Or PF_PROPSET)) <> 0
    If IsOp("(") Then m.A(n) = ParseParams()
    mLetValue = False
    If mFailed Then Exit Function
    If (m.Flags(n) And (PF_PROPLET Or PF_PROPSET)) <> 0 Then
        ' the last parameter is the value given; it cannot be Optional
        Dim lp As Long
        lp = m.A(n)
        If lp = 0 Then Fail "Property Let and Set need the value as their last parameter": Exit Function
        Do While m.NextNode(lp) <> 0: lp = m.NextNode(lp): Loop
        If m.Text3(lp) = "optional" Then Fail "the value of Property Let or Set cannot be Optional": Exit Function
        If (m.Flags(lp) And PM_PARAMARRAY) <> 0 Then Fail "Property Let and Set need the value as their last parameter, after the ParamArray": Exit Function
    End If
    If isFriend Then m.Flags(n) = m.Flags(n) Or PF_FRIEND
    If (m.Flags(n) And PF_FUNCTION) <> 0 Then
        If AcceptWord("as") Then
            If m.TypeId(n) <> TY_NONE Then Fail "a name with a type character cannot have As"
            m.TypeId(n) = ParseTypeName(False, n, "a Function or Property cannot give a fixed-length String (as VB6; give it As String)")
        End If
        If m.TypeId(n) = TY_NONE Then m.TypeId(n) = m.DefaultType(m.Text(n))
        ' As Type(): the Function gives an array
        If AcceptOp("(") Then
            ExpectOp ")"
            If Not mFailed Then m.TypeId(n) = -m.TypeId(n) - 1      ' array of (Compilation.ArrayOf)
        End If
    End If
    If isPublic Then m.Flags(n) = m.Flags(n) Or PF_PUBLIC: SeeName m.Text(n)
    EndStatement
    ' VB6 writes the member's attributes right after its first line:
    ' Attribute Name.VB_UserMemId = 0 makes it the default member, -4 what For Each asks. UBE's own, for std-lib:
    ' Attribute Name.UBE_ArgNames = "A B C" gives the parameters the names a call uses (VB's names,
    ' which may be keywords: Mid(String:=...)), and Attribute Name.UBE_NamedArgs = False refuses
    ' named arguments (VB6's built-in forms: Len, InStr, CLng ...). Attribute Name.UBE_ArgumentNeeded = True refuses a call
    ' without any argument. Others are skipped.
    Do
        SkipNewlines
        If Not IsWord("attribute") Then Exit Do
        Advance
        If Kind() = TK_IDENT And KindAt(1) = TK_OP And LowAt(1) = "." Then
            If LCase$(m.TokText(P)) = LCase$(m.Text(n)) And LowAt(3) = "=" Then
                Select Case LowAt(2)
                Case "vb_usermemid"
                    If KindAt(4) = TK_INTEGER And LowAt(4) = "0" Then m.Flags(n) = m.Flags(n) Or PF_DEFAULT
                    If LowAt(4) = "-" And LowAt(5) = "4" Then m.Flags(n) = m.Flags(n) Or PF_NEWENUM
                    ReadNote
                Case "vb_varusermemid": WarnAttribute mDiag, m, TokLine(), "VB_VarUserMemId of a procedure"
                Case "ube_argnames"
                    ' an error here is reported, and the procedure is read on
                    If KindAt(4) <> TK_STRING Then
                        P = P + 4: Fail "UBE_ArgNames needs the names in a string": mFailed = False
                    ElseIf Not SetArgNames(n, m.TokText(P + 4)) Then
                        P = P + 4: Fail "UBE_ArgNames needs one name for each parameter of " & m.Text(n): mFailed = False
                    End If
                Case "ube_namedargs"
                    If LowAt(4) = "false" Then
                        m.Flags(n) = m.Flags(n) Or PF_NONAMED
                    Else
                        P = P + 4: Fail "UBE_NamedArgs can only be False": mFailed = False
                    End If
                Case "ube_argumentneeded"
                    If LowAt(4) = "true" Then
                        m.Flags(n) = m.Flags(n) Or PF_ARGNEEDED
                    Else
                        P = P + 4: Fail "UBE_ArgumentNeeded can only be True": mFailed = False
                    End If
                Case Else
                    ReadNote
                    WarnAttribute mDiag, m, TokLine(), m.TokText(P + 2)
                End Select
            End If
        End If
        Do While Not AtStatementEnd(): Advance: Loop
    Loop
    mProcWord = endWord
    If (m.Flags(n) And PF_PROPGET) <> 0 Then mProcWord = "get"
    m.B(n) = ParseBlock("end " & endWord, "", "", "")
    NoteEnd n
    If IsWord("end") Then
        Advance
        If Not AcceptWord(endWord) Then Fail "expected End " & UCase$(Left$(endWord, 1)) & Mid$(endWord, 2)
    Else
        endWord = UCase$(Left$(endWord, 1)) & Mid$(endWord, 2)
        NoEnd n, endWord & " " & m.Text(n) & " without End " & endWord
    End If
    ParseProc = n
End Function

' ---------------------------------------------------------------- statements

' Statements up to (not including) one of the stop words, which may be two words ("end if") or
' one ("next"). Returns the first statement of the chain.
Private Function ParseBlock(ByVal Stop1 As String, ByVal Stop2 As String, ByVal Stop3 As String, _
    ByVal Stop4 As String) As Long
    Dim first As Long, tail As Long, s As Long
    Do
        SkipNewlines
        If Kind() = TK_EOF Then Exit Do
        If AtStop(Stop1) Or AtStop(Stop2) Or AtStop(Stop3) Or AtStop(Stop4) Then Exit Do
        If IsWord("end") And (LowAt(1) = "sub" Or LowAt(1) = "function" Or LowAt(1) = "property") Then
            Exit Do ' a missing End of an inner block; the caller reports it
        End If
        If AtHeading() Then Exit Do
        mFailed = False
        s = ParseStatement()
        If s <> 0 Then
            If first = 0 Then first = s Else m.NextNode(tail) = s
            tail = LastInChain(s)
        End If
        If mNextMore Then
            If Stop1 = "next" Then Exit Do
            mNextMore = False
            Fail "Next names more variables than there are loops"
        End If
        EndStatement
    Loop
    ParseBlock = first
End Function

Private Function AtStop(ByVal StopWord As String) As Boolean
    Dim sp As Long
    If StopWord = "" Then Exit Function
    If Kind() <> TK_IDENT Then Exit Function
    sp = InStr(StopWord, " ")
    If sp = 0 Then
        AtStop = (Low() = StopWord)
    Else
        AtStop = (Low() = Left$(StopWord, sp - 1) And LowAt(1) = Mid$(StopWord, sp + 1))
    End If
End Function

Private Function ParseStatement() As Long
    Dim n As Long, w As String, bad As Boolean
    m.StartCol = m.TokCol(P)
    ' a line number or a label
    If Kind() = TK_LINENUMBER Then
        n = m.NewNode(ND_LABEL, TokLine())
        m.Text(n) = m.TokText(P)
        Advance
        ParseStatement = n
        If Not AtStatementEnd() Then m.NextNode(n) = ParseStatement()
        Exit Function
    End If
    If Kind() = TK_IDENT And KindAt(1) = TK_COLON And m.TokSuffix(P) = "" Then
        bad = (P = 0)
        If Not bad Then bad = (m.TokKind(P - 1) = TK_NEWLINE)
        Select Case Low()
        Case "close", "stop", "end", "return", "resume", "do", "loop", "next", "wend", "else", "randomize", "doevents"
            bad = False         ' a whole statement (Close: x = 1), no label, as in VB6 (Beep: and Reset: are labels there too)
        End Select
        If bad Then
            bad = False
            n = m.NewNode(ND_LABEL, TokLine())
            m.Text(n) = m.TokText(P)
            Advance
            ParseStatement = n
            Exit Function
        End If
    End If
    If IsLead() Then ParseStatement = ParseAssignOrCall(): Exit Function    ' .Name ... in a With
    If Kind() <> TK_IDENT Then Fail "expected a statement": Exit Function
    w = Low()
    If IsFileStatement(w) Then ParseStatement = ParseFile(w): Exit Function
    If m.TokSuffix(P) <> "" Then w = ""
    If AtGo("to") Then w = "goto"
    If AtGo("sub") Then w = "gosub"
    Select Case w
    Case "debug"
        ParseStatement = ParseDebug()
    Case "dim"
        Advance
        ParseStatement = ParseDimList(False, False)
        If mStaticProc Then MarkStatic ParseStatement
    Case "static"
        Advance
        If Kind() = TK_IDENT And Low() = "const" Then Fail "a Const cannot be Static (it never changes)": Exit Function
        ParseStatement = ParseDimList(False, False)
        MarkStatic ParseStatement
    Case "set"
        n = m.NewNode(ND_SET, TokLine())
        Advance
        m.A(n) = ParseChainAfter(ParseNameChain())     ' a, a.b, a(i), a(i).b ...
        If mFailed Then Exit Function
        ExpectOp "="
        If mFailed Then Exit Function
        m.B(n) = ParseExpr()
        ParseStatement = n
    Case "attribute"
        Fail "Attribute belongs right after the first line of a procedure"
    Case "select"
        ParseStatement = ParseSelect()
    Case "case"
        Fail "Case without Select Case"
    Case "redim"
        ParseStatement = ParseRedim()
    Case "erase"
        ParseStatement = ParseErase()
    Case "lset", "rset"
        n = m.NewNode(ND_LSET, TokLine())
        If w = "rset" Then m.Flags(n) = 1
        Advance
        m.A(n) = ParseChainAfter(ParseNameChain())
        If mFailed Then Exit Function
        ExpectOp "="
        If mFailed Then Exit Function
        m.B(n) = ParseExpr()
        ParseStatement = n
    Case "with"
        n = m.NewNode(ND_WITH, TokLine())
        Advance
        If AtStatementEnd() Then
            Fail "With needs an object or a user-defined type"
        Else
            m.A(n) = ParseExpr()
        End If
        bad = mFailed           ' the block is still read, so its End With is not reported as well
        EndStatement
        If mWithCount > UBound(mWith) Then ReDim Preserve mWith(0 To mWithCount * 2)
        mWith(mWithCount) = n
        mWithCount = mWithCount + 1
        m.B(n) = ParseBlock("end with", "", "", "")
        mWithCount = mWithCount - 1
        NoteEnd n
        If IsWord("end") And LowAt(1) = "with" Then
            Advance
            Advance
        Else
            NoEnd n, "With without End With"
        End If
        If bad Then mFailed = True Else ParseStatement = n
    Case "synclock"
        If Not EndsLater("synclock") Then ParseStatement = ParseAssignOrCall(): Exit Function
        n = m.NewNode(ND_SYNCLOCK, TokLine())
        Advance
        If AtStatementEnd() Then Fail "SyncLock needs an object" Else m.A(n) = ParseExpr()
        bad = mFailed
        EndStatement
        m.B(n) = ParseBlock("end synclock", "", "", "")
        NoteEnd n
        If IsWord("end") And LowAt(1) = "synclock" Then
            Advance
            Advance
        Else
            NoEnd n, "SyncLock without End SyncLock"
        End If
        If bad Then mFailed = True Else ParseStatement = n
    Case "asm"
        If (KindAt(1) = TK_NEWLINE And EndsLater("asm")) Or LowAt(1) = "uses" Or LowAt(1) = "saveall" Then
            ParseStatement = ParseAsm()
        Else
            ParseStatement = ParseAssignOrCall()
        End If
    Case "stop"
        ' Stop: VB6's message, then as End (Flags 1; compiler/DESIGN.md "Stop")
        n = m.NewNode(ND_END, TokLine())
        m.Flags(n) = 1
        Advance
        ParseStatement = n
    Case "print"
        ParseStatement = ParseAssignOrCall()       ' on the form it stands in
    Case "input", "write", "width"
        If KindAt(1) = TK_INTEGER Then Fail m.TokText(P) & " needs a # before the number of the file": Exit Function
        ParseStatement = ParseAssignOrCall()
    Case "raiseevent"
        ' RaiseEvent Name[(arguments)]: an event of this class (compiler/DESIGN.md "Events")
        If Not m.IsClass Then Fail "RaiseEvent is allowed only in a class (as VB6)": Exit Function
        n = m.NewNode(ND_RAISE, TokLine())
        Advance
        m.Text(n) = ReadName()
        If mFailed Then Exit Function
        If m.TokSuffix(P - 1) <> "" Then P = P - 1: Fail "an event's name has no type character": Exit Function
        If IsOp(".") Then Fail "RaiseEvent raises an event of its own class only (as VB6)": Exit Function
        If AcceptOp("(") Then
            m.B(n) = ParseArgs(")")
            If mFailed Then Exit Function
            ExpectOp ")"
            If mFailed Then Exit Function
        ElseIf Not AtCallEnd() Then
            Fail "the arguments of RaiseEvent go in parentheses (as VB6)": Exit Function
        End If
        ParseStatement = n
    Case "const"
        Advance
        ParseStatement = ParseConstList(False, False)
    Case "if"
        ParseStatement = ParseIf()
    Case "for"
        ParseStatement = ParseFor()
    Case "do"
        ParseStatement = ParseDo()
    Case "while"
        n = m.NewNode(ND_WHILE, TokLine())
        Advance
        m.A(n) = ParseExpr()
        EndStatement
        m.B(n) = ParseBlock("wend", "", "", "")
        NoteEnd n
        If Not AcceptWord("wend") Then NoEnd n, "While without Wend"
        ParseStatement = n
    Case "exit"
        n = m.NewNode(ND_EXIT, TokLine())
        Advance
        If AcceptWord("sub") Then
            m.Flags(n) = EX_SUB
            If mProcWord = "function" Or mProcWord = "property" Then P = P - 1: Fail "Exit Sub is not allowed in a Function or Property (as VB6)"
        ElseIf AcceptWord("function") Then
            m.Flags(n) = EX_FUNCTION
            If mProcWord = "sub" Or mProcWord = "property" Then P = P - 1: Fail "Exit Function is not allowed in a Sub or Property (as VB6)"
        ElseIf AcceptWord("property") Then
            m.Flags(n) = EX_PROPERTY
            If mProcWord = "sub" Or mProcWord = "function" Then P = P - 1: Fail "Exit Property is not allowed in a Sub or Function (as VB6)"
        ElseIf AcceptWord("for") Then
            m.Flags(n) = EX_FOR
        ElseIf AcceptWord("do") Then
            m.Flags(n) = EX_DO
        Else
            Fail "expected Sub, Function, Property, For or Do"
        End If
        ParseStatement = n
    Case "goto"
        n = m.NewNode(ND_GOTO, TokLine())
        AcceptGo "to"
        m.Text(n) = ReadLabel()
        ParseStatement = n
    Case "gosub"
        n = m.NewNode(ND_GOSUB, TokLine())
        AcceptGo "sub"
        m.Text(n) = ReadLabel()
        ParseStatement = n
    Case "return"
        ParseStatement = m.NewNode(ND_RETURN, TokLine())
        Advance
    Case "on"
        ParseStatement = ParseOn()
    Case "resume"
        n = m.NewNode(ND_RESUME, TokLine())
        Advance
        If AcceptWord("next") Then
            m.Flags(n) = RS_NEXT
        ElseIf AtCallEnd() Then
            m.Flags(n) = RS_SAME
        ElseIf Kind() = TK_INTEGER And m.TokText(P) = "0" And m.TokSuffix(P) = "" Then
            Advance
            m.Flags(n) = RS_SAME
        Else
            m.Flags(n) = RS_LABEL
            m.Text(n) = ReadLabel()
        End If
        ParseStatement = n
    Case "error"
        If m.TokKind(P + 1) = TK_OP And m.TokText(P + 1) = "=" Then
            ParseStatement = ParseAssignOrCall()        ' std-lib's own function Error gets its value
            Exit Function
        End If
        n = m.NewNode(ND_ERROR, TokLine())
        Advance
        m.A(n) = ParseExpr()
        ParseStatement = n
    Case "end"
        If LowAt(1) = "if" Or LowAt(1) = "select" Or LowAt(1) = "with" Or LowAt(1) = "type" Or LowAt(1) = "synclock" Or LowAt(1) = "asm" Then
            Fail "End " & m.TokText(P + 1) & " without its start"
        Else
            n = m.NewNode(ND_END, TokLine())
            Advance
            ParseStatement = n
        End If
    Case "call"
        Advance
        ParseStatement = ParseCallTarget(ND_CALL, True)
    Case "callnew"
        If Not AtCallNew() Then ParseStatement = ParseAssignOrCall(): Exit Function
        Advance
        ParseStatement = ParseCallTarget(ND_CALLNEW, True)
    Case "let"
        Advance
        ParseStatement = ParseAssignOrCall()
    Case "else", "elseif", "next", "loop", "wend"
        Fail m.TokText(P) & " without its start"
    Case Else
        ParseStatement = ParseAssignOrCall()
    End Select
End Function

' The current token starts GoTo or GoSub written as two words, Go To or Go Sub (Word: "to" or "sub").
Private Function AtGo(ByVal Word As String) As Boolean
    If IsWord("go") Then AtGo = (KindAt(1) = TK_IDENT And LowAt(1) = Word)
End Function

' GoTo or GoSub, in one word or two.
Private Function AcceptGo(ByVal Word As String) As Boolean
    If AtGo(Word) Then
        Advance
        Advance
        AcceptGo = True
    Else
        AcceptGo = AcceptWord("go" & Word)
    End If
End Function

' Debug.Print items and Debug.Assert condition (01-language.md "Debug.Print").
Private Function ParseDebug() As Long
    Dim n As Long
    If KindAt(1) = TK_OP And LowAt(1) = "." Then
        Select Case LowAt(2)
        Case "print"
            n = m.NewNode(ND_PRINT, TokLine())
            m.Flags(n) = 2
            Advance
            Advance
            Advance
            PrintItems n, False
        Case "assert"
            n = m.NewNode(ND_ASSERT, TokLine())
            Advance
            Advance
            Advance
            m.A(n) = ParseExpr()
        End Select
    End If
    If n = 0 Then Fail "expected Debug.Print or Debug.Assert"
    If Not mFailed Then ParseDebug = n
End Function

' ---- the statements for files (vb6-lang/13-files.md)

' The statement that starts with the word W is one for files: they have a syntax of their own. The others (Kill, MkDir, Reset
' ...) are Subs of std-lib. "W =" is an assignment (Seek = 5 in a Function Seek).
Private Function IsFileStatement(ByVal W As String) As Boolean
    Dim hash As Boolean, depth As Long, k As Long
    If KindAt(1) = TK_OP And LowAt(1) = "=" Then Exit Function
    ' (Print#1: the # is read as a type character)
    hash = (m.TokSuffix(P) = "#")
    If m.TokSuffix(P) <> "" And Not hash Then Exit Function
    If KindAt(1) = TK_OP And LowAt(1) = "#" Then hash = True
    Select Case W
    Case "open", "close", "get", "put", "lock", "unlock", "seek": IsFileStatement = True
    Case "print", "write", "input", "width", "flush": IsFileStatement = hash
    Case "line": IsFileStatement = (KindAt(1) = TK_IDENT And LowAt(1) = "input")
    Case "name"
        ' Name a As b
        If hash Or KindAt(1) = TK_NEWLINE Or KindAt(1) = TK_EOF Then Exit Function
        k = P + 1
        Do While k < m.TokCount
            Select Case m.TokKind(k)
            Case TK_NEWLINE, TK_COLON, TK_EOF: Exit Do
            Case TK_OP
                If m.TokText(k) = "(" Then depth = depth + 1
                If m.TokText(k) = ")" Then depth = depth - 1
            Case TK_IDENT
                If depth = 0 And LCase$(m.TokText(k)) = "as" Then IsFileStatement = True: Exit Function
            End Select
            k = k + 1
        Loop
    End Select
End Function

' Goes past the word of a statement and the # after it, which may be its type character. True: there was one.
Private Function PassHash() As Boolean
    PassHash = (m.TokSuffix(P) = "#")
    Advance
    If Not PassHash Then PassHash = AcceptOp("#")
End Function

' One more argument, Value, for the call Node.
Private Sub AddArg(ByVal Node As Long, ByVal Value As Long)
    Dim a As Long
    a = m.NewNode(ND_ARG, m.NodeLine(Node))
    m.A(a) = Value
    If m.B(Node) = 0 Then m.B(Node) = a Else m.NextNode(LastInChain(m.B(Node))) = a
End Sub

Private Function NumberNode(ByVal Value As Long) As Long
    NumberNode = m.NewNode(ND_NUM, TokLine())
    m.Text(NumberNode) = CStr(Value)
End Function

' A call of ModuleName.Proc of std-lib, its arguments to come (What ND_CALL: a statement, ND_INDEX: a value).
Private Function LibCall(ByVal What As Long, ByVal ModuleName As String, ByVal Proc As String) As Long
    Dim p1 As Long
    LibCall = m.NewNode(What, TokLine())
    p1 = m.NewNode(ND_LIBPROC, TokLine())
    m.Text(p1) = ModuleName
    m.Text2(p1) = Proc
    m.A(LibCall) = p1
End Function

' A statement of IsFileStatement: a call of std-lib's Files, or a node of its own when it has a list of items or variables.
Private Function ParseFile(ByVal W As String) As Long
    Dim n As Long, k As Long, first As Long, tail As Long, hash As Boolean
    Select Case W
    Case "open": ParseFile = ParseOpen()
    Case "close", "flush"
        ' Close or Flush [#]n [, [#]m ...]: a call for each
        hash = PassHash()
        If AtCallEnd() And Not hash Then ParseFile = LibCall(ND_CALL, "Files", "FilesCloseAll"): Exit Function
        Do
            If W = "close" Then n = LibCall(ND_CALL, "Files", "FilesClose") Else n = LibCall(ND_CALL, "Files", "FilesFlush")
            AddArg n, ParseExpr()
            If mFailed Then Exit Function
            If first = 0 Then first = n Else m.NextNode(tail) = n
            tail = n
            If Not AcceptOp(",") Then Exit Do
            hash = AcceptOp("#")
        Loop
        ParseFile = first
    Case "seek", "width"
        n = LibCall(ND_CALL, "Files", IIf(W = "seek", "FilesSeekTo", "FilesWidth"))
        hash = PassHash()
        AddArg n, ParseExpr()
        If mFailed Then Exit Function
        ExpectOp ","
        If mFailed Then Exit Function
        AddArg n, ParseExpr()
        ParseFile = n
    Case "lock", "unlock": ParseFile = ParseLock(W = "unlock")
    Case "print", "write": ParseFile = ParsePrint(W = "write")
    Case "get", "put"
        n = m.NewNode(ND_GETPUT, TokLine())
        If W = "put" Then m.Flags(n) = 1
        hash = PassHash()
        m.A(n) = ParseExpr()
        If mFailed Then Exit Function
        If Not AcceptOp(",") Then Fail "expected a comma (as in " & UCase$(Left$(W, 1)) & Mid$(W, 2) & " #1, record, variable; the record may be left out)": Exit Function
        If Not IsOp(",") Then
            m.B(n) = ParseExpr()
            If mFailed Then Exit Function
        End If
        If Not AcceptOp(",") Then Fail "expected a comma (as in " & UCase$(Left$(W, 1)) & Mid$(W, 2) & " #1, , variable)": Exit Function
        If W = "put" Then m.C(n) = ParseExpr() Else m.C(n) = ParseChainAfter(ParseNameChain())
        ParseFile = n
    Case "input"
        n = m.NewNode(ND_INPUT, TokLine())
        hash = PassHash()
        m.A(n) = ParseExpr()
        If mFailed Then Exit Function
        ExpectOp ","
        If mFailed Then Exit Function
        Do
            AddArg n, ParseChainAfter(ParseNameChain())
            If mFailed Then Exit Function
            If Not AcceptOp(",") Then Exit Do
        Loop
        ParseFile = n
    Case "line"
        ' Line Input #n, a: a = the next line
        Advance
        If Not PassHash() Then Fail "Line Input needs a # before the number of the file": Exit Function
        n = m.NewNode(ND_ASSIGN, TokLine())
        k = LibCall(ND_INDEX, "Files", "FilesLine")
        AddArg k, ParseExpr()
        If mFailed Then Exit Function
        ExpectOp ","
        If mFailed Then Exit Function
        m.A(n) = ParseChainAfter(ParseNameChain())
        m.B(n) = k
        m.Flags(n) = 1
        ParseFile = n
    Case "name"
        n = LibCall(ND_CALL, "Folders", "FileRename")
        Advance
        AddArg n, ParseExpr()
        If mFailed Then Exit Function
        ExpectWord "as"
        If mFailed Then Exit Function
        AddArg n, ParseExpr()
        ParseFile = n
    End Select
End Function

' Open path [For mode] [Access access] [Shared | Lock what] As [#]number [Len = length], in this order as in VB6.
Private Function ParseOpen() As Long
    Dim n As Long, mode As Long, acc As Long, deny As Long, hash As Boolean
    n = LibCall(ND_CALL, "Files", "FilesOpen")
    Advance
    AddArg n, ParseExpr()
    If mFailed Then Exit Function
    mode = 4
    If AcceptWord("for") Then
        Select Case Low()
        Case "input": mode = 1
        Case "output": mode = 2
        Case "random": mode = 4
        Case "append": mode = 8
        Case "binary": mode = 32
        Case Else: Fail "expected Input, Output, Append, Binary or Random after For": Exit Function
        End Select
        Advance
    End If
    If AcceptWord("access") Then
        If AcceptWord("read") Then
            acc = 1
            If AcceptWord("write") Then acc = 3
        ElseIf AcceptWord("write") Then
            acc = 2
        Else
            Fail "expected Read, Write or Read Write after Access": Exit Function
        End If
        If (mode = 1 And acc <> 1) Or (mode = 2 And acc <> 2) Or (mode = 8 And acc = 1) Then
            Fail "this Access does not go with the mode (as VB6)": Exit Function
        End If
    End If
    If AcceptWord("shared") Then
    ElseIf AcceptWord("lock") Then
        If AcceptWord("read") Then
            deny = 1
            If AcceptWord("write") Then deny = 3
        ElseIf AcceptWord("write") Then
            deny = 2
        Else
            Fail "expected Read, Write or Read Write after Lock": Exit Function
        End If
    End If
    If Not IsWord("as") And Not (Kind() = TK_IDENT And Low() = "as" And m.TokSuffix(P) = "#") Then Fail "expected As and the number of the file": Exit Function
    hash = PassHash()
    AddArg n, NumberNode(mode)
    AddArg n, NumberNode(acc)
    AddArg n, NumberNode(deny)
    AddArg n, ParseExpr()
    If mFailed Then Exit Function
    If AcceptWord("len") Then
        ExpectOp "="
        If mFailed Then Exit Function
        AddArg n, ParseExpr()
    End If
    ParseOpen = n
End Function

' Lock or Unlock [#]number [, record | [first] To last]
Private Function ParseLock(ByVal Undo As Boolean) As Long
    Dim n As Long, hash As Boolean, whole As Long
    n = LibCall(ND_CALL, "Files", "FilesLock")
    hash = PassHash()
    AddArg n, ParseExpr()
    If mFailed Then Exit Function
    whole = 1
    If AcceptOp(",") Then
        If IsWord("to") Then AddArg n, NumberNode(1) Else AddArg n, ParseExpr()
        If mFailed Then Exit Function
        If AcceptWord("to") Then
            whole = 0
            AddArg n, ParseExpr()
            If mFailed Then Exit Function
        Else
            whole = 2
            AddArg n, NumberNode(0)
        End If
    Else
        AddArg n, NumberNode(0)
        AddArg n, NumberNode(0)
    End If
    AddArg n, NumberNode(whole)
    AddArg n, NumberNode(IIf(Undo, 1, 0))
    ParseLock = n
End Function

' Print #number, items or Write #number, items. Text gets a letter for every part (Files.FilesPrint): v a value, s Spc, t Tab(n),
' z Tab alone or a comma of Print, "," the separator of Write and its Tab alone, n the end of the line.
Private Function ParsePrint(ByVal Quoted As Boolean) As Long
    Dim n As Long, hash As Boolean
    n = m.NewNode(ND_PRINT, TokLine())
    If Quoted Then m.Flags(n) = 1
    hash = PassHash()
    m.A(n) = ParseExpr()
    If mFailed Then Exit Function
    If Not AcceptOp(",") Then Fail "expected a comma after the number of the file (also when nothing follows)": Exit Function
    PrintItems n, Quoted
    If Not mFailed Then ParsePrint = n
End Function

' The items of Print or Write (Quoted) for the ND_PRINT N.
Private Sub PrintItems(ByVal N As Long, ByVal Quoted As Boolean)
    Dim codes As String, sep As Boolean, w As String, any1 As Boolean
    Do Until AtCallEnd()
        If IsOp(";") Or IsOp(",") Then
            If Quoted Then
                ' (after Spc and Tab(n) the separator writes nothing, as in VB6)
                If sep Or InStr(1, "st", Right$("v" & codes, 1)) = 0 Then codes = codes & ","
            ElseIf IsOp(",") Then
                codes = codes & "z"
            End If
            sep = True
            Advance
        Else
            ' two values without a separator: as with ; (in Write with ,)
            If Quoted And any1 And Not sep And InStr(1, "st", Right$(codes, 1)) = 0 Then codes = codes & ","
            sep = False
            any1 = True
            w = ""
            If Kind() = TK_IDENT And m.TokSuffix(P) = "" Then w = Low()
            If w = "tab" And Not (KindAt(1) = TK_OP And LowAt(1) = "(") Then
                Advance
                If Quoted Then codes = codes & "," Else codes = codes & "z"
            ElseIf (w = "tab" Or w = "spc") And KindAt(1) = TK_OP And LowAt(1) = "(" Then
                Advance
                Advance
                codes = codes & Left$(w, 1)
                AddArg n, ParseExpr()
                If mFailed Then Exit Sub
                ExpectOp ")"
            Else
                codes = codes & "v"
                AddArg n, ParseExpr()
            End If
            If mFailed Then Exit Sub
        End If
    Loop
    If Not sep Then codes = codes & "n"
    m.Text(n) = codes
End Sub

Private Function ReadLabel() As String
    If Kind() = TK_IDENT Or Kind() = TK_INTEGER Or Kind() = TK_LINENUMBER Then
        ReadLabel = m.TokText(P)
        Advance
    Else
        Fail "expected a label or line number"
    End If
End Function

Private Function ParseOn() As Long
    Dim n As Long
    If LowAt(1) <> "error" And Not (LowAt(1) = "local" And LowAt(2) = "error") Then ParseOn = ParseOnGoTo(): Exit Function
    n = m.NewNode(ND_ONERROR, TokLine())
    Advance ' On
    AcceptWord "local"         ' (On Local Error: an old spelling, which means the same)
    Advance ' Error
    If AcceptWord("resume") Then
        ExpectWord "next"
        m.Flags(n) = OE_RESUMENEXT
    ElseIf AcceptGo("to") Then
        If Kind() = TK_INTEGER And m.TokText(P) = "0" Then
            Advance
            m.Flags(n) = OE_GOTO0
        ElseIf IsOp("-") And KindAt(1) = TK_INTEGER And LowAt(1) = "1" Then
            Advance
            Advance
            m.Flags(n) = OE_GOTOMINUS1
        Else
            m.Flags(n) = OE_GOTO
            m.Text(n) = ReadLabel()
        End If
    Else
        Fail "expected GoTo or Resume Next"
    End If
    ParseOn = n
End Function

' On expression GoTo|GoSub label, label ...
Private Function ParseOnGoTo() As Long
    Dim n As Long, g As Long, tail As Long
    n = m.NewNode(ND_ONGOTO, TokLine())
    Advance ' On
    m.A(n) = ParseExpr()
    If mFailed Then Exit Function
    If AcceptGo("sub") Then
        m.Flags(n) = 1
    ElseIf Not AcceptGo("to") Then
        Fail "expected GoTo or GoSub": Exit Function
    End If
    Do
        g = m.NewNode(ND_GOTO, TokLine())
        m.Text(g) = ReadLabel()
        If mFailed Then Exit Function
        If tail = 0 Then m.B(n) = g Else m.NextNode(tail) = g
        tail = g
    Loop While AcceptOp(",")
    ParseOnGoTo = n
End Function

' Where the block of the statement N ends, for the debugger (Text3 of N).
Private Sub NoteEnd(ByVal N As Long)
    m.Text3(N) = TokLine() & ":" & m.TokCol(P)
End Sub

Private Function ParseIf() As Long
    Dim n As Long, cond As Long
    m.StartCol = m.TokCol(P)
    n = m.NewNode(ND_IF, TokLine())
    Advance ' If or ElseIf
    m.A(n) = ParseExpr()
    If Not (IsWord("goto") Or AtGo("to")) Then ExpectWord "then"      ' If a GoTo label
    If mFailed Then Exit Function
    If Not (Kind() = TK_NEWLINE Or Kind() = TK_EOF) Then
        ' one-line If: statements up to Else or the end of the line
        m.B(n) = ParseLineStatements()
        If AcceptWord("else") Then m.C(n) = ParseLineStatements()
        ParseIf = n
        Exit Function
    End If
    EndStatement
    m.B(n) = ParseBlock("elseif", "else", "end if", "")
    ' (for the debugger: the lines of the Else and of the End If)
    If Not IsWord("end") Then m.Text2(n) = TokLine() & ":"
    If IsWord("elseif") Then
        m.C(n) = ParseIf()   ' the ElseIf chain ends at the same End If
        m.Text3(n) = m.Text3(m.C(n))
        m.Text3(m.C(n)) = ""
        m.Text2(n) = m.Text2(n) & Val(m.Text3(n))
        ParseIf = n
        Exit Function
    ElseIf AcceptWord("else") Then
        EndStatement
        m.C(n) = ParseBlock("end if", "", "", "")
    End If
    NoteEnd n
    If m.Text2(n) <> "" Then m.Text2(n) = m.Text2(n) & TokLine()
    If IsWord("end") And LowAt(1) = "if" Then
        Advance
        Advance
    Else
        NoEnd n, "If without End If"
    End If
    ParseIf = n
End Function

' Statements of a one-line If, separated by ":", up to Else or the end of the line.
Private Function ParseLineStatements() As Long
    Dim first As Long, tail As Long, s As Long
    Do
        If Kind() = TK_NEWLINE Or Kind() = TK_EOF Or IsWord("else") Then Exit Do
        If Kind() = TK_COLON Then
            Advance
        Else
            If Kind() = TK_INTEGER Or Kind() = TK_LINENUMBER Then
                ' If x Then 100: a GoTo
                m.StartCol = m.TokCol(P)
                s = m.NewNode(ND_GOTO, TokLine())
                m.Text(s) = m.TokText(P)
                Advance
            Else
                s = ParseStatement()
            End If
            If mFailed Then Exit Do
            If s <> 0 Then
                If first = 0 Then first = s Else m.NextNode(tail) = s
                tail = LastInChain(s)
            End If
        End If
    Loop
    ParseLineStatements = first
End Function

Private Function ParseFor() As Long
    Dim n As Long, isEach As Boolean
    n = m.NewNode(ND_FOR, TokLine())
    Advance ' For
    If IsWord("each") Then
        ' (For each = 1 To 3 has a variable of that name)
        isEach = (KindAt(1) = TK_IDENT)
        If KindAt(1) = TK_OP Then isEach = ((LowAt(1) = "." Or LowAt(1) = "!") And m.TokSuffix(P + 1) = "lead")
    End If
    If isEach Then
        n = m.NewNode(ND_FOREACH, TokLine())
        Advance
        m.A(n) = ParseChainAfter(ParseNameChain())
        If mFailed Then Exit Function
        ExpectWord "in"
        m.B(n) = ParseExpr()
        ParseLoopBody n
        ParseFor = n
        Exit Function
    End If
    m.A(n) = ParseChainAfter(ParseNameChain())
    If mFailed Then Exit Function
    ExpectOp "="
    m.B(n) = ParseExpr()
    ExpectWord "to"
    m.C(n) = ParseExpr()
    If AcceptWord("step") Then m.D(n) = ParseExpr()
    ParseLoopBody n
    ParseFor = n
End Function

' The body of the For or For Each N, up to its Next (E of N).
Private Sub ParseLoopBody(ByVal N As Long)
    Dim v As Long
    v = ChainStart(m.A(N))
    If mFailed Then Exit Sub
    EndStatement
    m.E(N) = ParseBlock("next", "", "", "")
    NoteEnd N
    If mNextMore And Kind() <> TK_IDENT And Not IsLead() Then
        mNextMore = False
        Fail "expected the variable of a For"
    ElseIf mNextMore Or AcceptWord("next") Then
        mNextMore = False
        If Kind() = TK_IDENT Or IsLead() Then
            ' Next a or Next a(i) for an element: the first name counts (as VB6)
            If LCase$(m.Text(ChainStart(ParseChainAfter(ParseNameChain())))) <> LCase$(m.Text(v)) And Not mFailed Then Fail "Next names another variable"
            ' Next j, i: the enclosing For ends here too
            If Not mFailed And IsOp(",") Then Advance: mNextMore = True
        End If
    Else
        NoEnd N, "For without Next"
    End If
End Sub

' Select Case test / Case items (value, low To high, Is op value; separated by commas) / Case Else /
' End Select. A statement may follow a Case line after ":".
Private Function ParseSelect() As Long
    Dim n As Long, cs As Long, it As Long, lastCase As Long, lastItem As Long, sawElse As Boolean
    n = m.NewNode(ND_SELECT, TokLine())
    Advance ' Select
    ExpectWord "case"
    If mFailed Then Exit Function
    m.A(n) = ParseExpr()
    If mFailed Then Exit Function
    EndStatement
    Do
        SkipNewlines
        If IsWord("end") And LowAt(1) = "select" Then
            NoteEnd n
            Advance
            Advance
            Exit Do
        End If
        If Kind() = TK_EOF Or AtHeading() Then NoEnd n, "Select Case without End Select": Exit Function
        If Not IsWord("case") Then Fail "expected Case or End Select": Exit Function
        If sawElse Then Fail "Case Else must be the last Case": Exit Function
        m.StartCol = m.TokCol(P)
        cs = m.NewNode(ND_CASE, TokLine())
        Advance ' Case
        If AcceptWord("else") Then
            m.Flags(cs) = 1
            sawElse = True
        Else
            lastItem = 0
            Do
                it = m.NewNode(ND_CASEITEM, TokLine())
                ' "Case < 5" is "Case Is < 5", as VB6 reads it
                If AcceptWord("is") Or IsOp("=") Or IsOp("<>") Or IsOp("<") Or IsOp(">") Or IsOp("<=") Or IsOp(">=") Then
                    If IsOp("=") Or IsOp("<>") Or IsOp("<") Or IsOp(">") Or IsOp("<=") Or IsOp(">=") Then
                        m.Text(it) = m.TokText(P)
                        Advance
                    Else
                        Fail "expected =, <>, <, >, <= or >= after Case Is": Exit Function
                    End If
                    m.Flags(it) = CI_IS
                    m.A(it) = ParseExpr()
                Else
                    m.A(it) = ParseExpr()
                    If AcceptWord("to") Then
                        m.Flags(it) = CI_RANGE
                        m.B(it) = ParseExpr()
                    End If
                End If
                If mFailed Then Exit Function
                If lastItem = 0 Then m.A(cs) = it Else m.NextNode(lastItem) = it
                lastItem = it
                If Not AcceptOp(",") Then Exit Do
            Loop
        End If
        EndStatement
        m.B(cs) = ParseBlock("case", "end select", "", "")
        If lastCase = 0 Then m.B(n) = cs Else m.NextNode(lastCase) = cs
        lastCase = cs
        If Not (IsWord("case") Or (IsWord("end") And LowAt(1) = "select")) Then NoEnd n, "Select Case without End Select": Exit Function
    Loop
    ParseSelect = n
End Function

Private Function ParseDo() As Long
    Dim n As Long
    n = m.NewNode(ND_DO, TokLine())
    Advance ' Do
    If AcceptWord("while") Then
        m.Flags(n) = DO_WHILE
        m.A(n) = ParseExpr()
    ElseIf AcceptWord("until") Then
        m.A(n) = ParseExpr()
    End If
    EndStatement
    m.B(n) = ParseBlock("loop", "", "", "")
    NoteEnd n
    If Not AcceptWord("loop") Then NoEnd n, "Do without Loop": Exit Function
    If m.A(n) = 0 Then
        If AcceptWord("while") Then
            m.Flags(n) = DO_WHILE Or DO_TEST_AT_END
            m.A(n) = ParseExpr()
        ElseIf AcceptWord("until") Then
            m.Flags(n) = DO_TEST_AT_END
            m.A(n) = ParseExpr()
        End If
    End If
    ParseDo = n
End Function

' Call / CallNew target: name, Module.name or a member of an object (Call a(i).Item(2).Run(x)), with its arguments in
' parentheses (or, without the Call word, without them).
Private Function ParseCallTarget(ByVal NodeKind As Long, ByVal WithCallWord As Boolean) As Long
    Dim n As Long, target As Long
    n = m.NewNode(NodeKind, TokLine())
    target = ParseNameChain()
    If mFailed Then Exit Function
    target = ParseChainAfter(target)
    If mFailed Then Exit Function
    m.A(n) = target
    If m.Kind(target) = ND_INDEX Then
        m.A(n) = m.A(target)
        m.B(n) = m.B(target)
    ElseIf WithCallWord And Not AtCallEnd() Then
        Fail "expected ( after the procedure name"
    End If
    ParseCallTarget = n
End Function

' The first name of the chain N (a of a(i).b); of .b in a With that member.
Private Function ChainStart(ByVal N As Long) As Long
    ChainStart = N
    Do While m.Kind(N) = ND_MEMBER Or m.Kind(N) = ND_INDEX
        ChainStart = N
        N = m.A(N)
    Loop
    If m.Kind(N) <> ND_WITHREF Then ChainStart = N
End Function

' name or name.name.name (a part may be !name)
Private Function ParseNameChain() As Long
    Dim n As Long, mm As Long
    If IsLead() Then
        n = ParseWithRef()
        If mFailed Then Exit Function
    Else
        If IsWord("me") And Not m.IsClass Then Fail NO_ME: Exit Function
        n = m.NewNode(ND_NAME, TokLine())
        m.Text(n) = ReadName()
        m.TypeId(n) = SuffixType(m.TokSuffix(P - 1))
    End If
    Do
        If IsBang() Then
            n = ParseBang(n)
        ElseIf IsMemberDot() Then
            Advance
            mm = m.NewNode(ND_MEMBER, TokLine())
            m.A(mm) = n
            m.Text(mm) = ReadName()
            m.TypeId(mm) = SuffixType(m.TokSuffix(P - 1))
            n = mm
        Else
            Exit Do
        End If
        If mFailed Then Exit Function
    Loop
    ParseNameChain = n
End Function

' After N: more .name and (arguments) parts, as a(i).Item(2).Name.
Private Function ParseChainAfter(ByVal N As Long) As Long
    Dim x As Long, at As Long
    Do
        If mFailed Then Exit Do
        If AtDrawing(N) Then Exit Do
        If IsOp("(") Then
            x = m.NewNode(ND_INDEX, TokLine())
            at = P
            Advance
            m.A(x) = N
            m.B(x) = ParseArgs(")")
            ExpectOp ")"
            mIndexAt = at
            N = x
        ElseIf IsBang() Then
            N = ParseBang(N)
        ElseIf IsMemberDot() Then
            x = m.NewNode(ND_MEMBER, TokLine())
            Advance
            m.A(x) = N
            m.Text(x) = ReadName()
            m.TypeId(x) = SuffixType(m.TokSuffix(P - 1))
            N = x
        Else
            Exit Do
        End If
    Loop
    ParseChainAfter = N
End Function

' ReDim [Preserve] name(bounds) [As type] [, ...]: a chain of ND_REDIM, a statement each. The name
' may be a member of an element, as a(i).Items(bounds): a group in parentheses followed by a dot is
' indices, the last group the bounds.
Private Function ParseRedim() As Long
    Dim first As Long, tail As Long, n As Long, pres As Boolean, x As Long
    Advance ' ReDim
    pres = AcceptWord("preserve")
    Do
        n = m.NewNode(ND_REDIM, TokLine())
        If pres Then m.Flags(n) = 1
        m.A(n) = ParseNameChain()
        If mFailed Then Exit Function
        Do While IsOp("(")
            If Not GroupThenDot() Then Exit Do
            x = m.NewNode(ND_INDEX, TokLine())
            Advance
            m.A(x) = m.A(n)
            m.B(x) = ParseArgs(")")
            ExpectOp ")"
            If mFailed Then Exit Function
            Do While IsMemberDot()
                Advance
                m.A(n) = m.NewNode(ND_MEMBER, TokLine())
                m.A(m.A(n)) = x
                m.Text(m.A(n)) = ReadName()
                m.TypeId(m.A(n)) = SuffixType(m.TokSuffix(P - 1))
                If mFailed Then Exit Function
                x = m.A(n)
            Loop
        Loop
        If Not AcceptOp("(") Then Fail "ReDim needs the new bounds in parentheses": Exit Function
        m.B(n) = ParseBounds()
        If mFailed Then Exit Function
        ExpectOp ")"
        If mFailed Then Exit Function
        If AcceptWord("as") Then
            If m.TypeId(m.A(n)) <> TY_NONE Then Fail "a name with a type character cannot have As": Exit Function
            If AcceptWord("new") Then m.Flags(n) = m.Flags(n) Or 2     ' As New: elements made at first use
            m.TypeId(n) = ParseTypeName(False, n)
            If mFailed Then Exit Function
            If (m.Flags(n) And 2) <> 0 And m.TypeId(n) <> TY_UNRESOLVED Then Fail "As New needs a class": Exit Function
        Else
            m.TypeId(n) = m.TypeId(m.A(n))      ' a type character, or TY_NONE
        End If
        If first = 0 Then first = n Else m.NextNode(tail) = n
        tail = n
        If Not AcceptOp(",") Then Exit Do
    Loop
    ParseRedim = first
End Function

' At "(": the group it opens is followed by a dot.
Private Function GroupThenDot() As Boolean
    Dim k As Long, depth As Long
    k = P
    Do While k < m.TokCount
        If m.TokKind(k) = TK_NEWLINE Or m.TokKind(k) = TK_COLON Or m.TokKind(k) = TK_EOF Then Exit Function
        If m.TokKind(k) = TK_OP Then
            If m.TokText(k) = "(" Then
                depth = depth + 1
            ElseIf m.TokText(k) = ")" Then
                depth = depth - 1
                If depth = 0 Then
                    If k + 1 < m.TokCount Then
                        If m.TokKind(k + 1) = TK_OP Then GroupThenDot = (m.TokText(k + 1) = ".")
                    End If
                    Exit Function
                End If
            End If
        End If
        k = k + 1
    Loop
End Function

' Erase array [, array ...] (an array may be a member of an element: a(i).Items)
Private Function ParseErase() As Long
    Dim n As Long, a As Long, tail As Long
    n = m.NewNode(ND_ERASE, TokLine())
    Advance ' Erase
    Do
        a = m.NewNode(ND_ARG, TokLine())
        m.A(a) = ParseChainAfter(ParseNameChain())
        If mFailed Then Exit Function
        If tail = 0 Then m.A(n) = a Else m.NextNode(tail) = a
        tail = a
        If Not AcceptOp(",") Then Exit Do
    Loop
    ParseErase = n
End Function

' A statement that starts with a name: an assignment (x = 1) or a call (Foo 1, 2 / Foo (1)).
Private Function ParseAssignOrCall() As Long
    Dim target As Long, n As Long
    target = ParseNameChain()
    If mFailed Then Exit Function
    If AtDrawing(target) Then ParseAssignOrCall = ParseDrawing(target): Exit Function
    If IsOp("(") Then
        ' Foo(x) = 1 (later: arrays) or Foo (x): a call with one argument in parentheses
        Dim args As Long, openAt As Long
        openAt = P
        Advance
        args = ParseArgs(")")
        ExpectOp ")"
        If mFailed Then Exit Function
        If IsMemberDot() Or IsBang() Or IsOp("(") Then
            ' a(i).Name = value, a(i).Method args, a(i)(j) ...: the rest of the chain
            Dim rest As Long
            rest = m.NewNode(ND_INDEX, m.NodeLine(target))
            m.A(rest) = target
            m.B(rest) = args
            rest = ParseChainAfter(rest)
            If mFailed Then Exit Function
            If AtDrawing(rest) Then ParseAssignOrCall = ParseDrawing(rest): Exit Function
            If AcceptOp("=") Then
                n = m.NewNode(ND_ASSIGN, m.NodeLine(target))
                m.A(n) = rest
                m.B(n) = ParseExpr()
            ElseIf m.Kind(rest) = ND_INDEX Then
                ' ... .Method(arguments) as a statement
                n = m.NewNode(ND_CALL, m.NodeLine(target))
                m.A(n) = m.A(rest)
                m.B(n) = StatementArgs(m.B(rest), mIndexAt)
            Else
                n = m.NewNode(ND_CALL, m.NodeLine(target))
                m.A(n) = rest
                If Not AtCallEnd() Then m.B(n) = ParseArgs("")
            End If
            ParseAssignOrCall = n
            Exit Function
        End If
        If AcceptOp("=") Then
            ' name(arguments) = value: the code generator knows what the name is
            Dim ix As Long
            ix = m.NewNode(ND_INDEX, m.NodeLine(target))
            m.A(ix) = target
            m.B(ix) = args
            n = m.NewNode(ND_ASSIGN, m.NodeLine(target))
            m.A(n) = ix
            m.B(n) = ParseExpr()
            ParseAssignOrCall = n
            Exit Function
        End If
        n = m.NewNode(ND_CALL, m.NodeLine(target))
        m.A(n) = target
        m.B(n) = StatementArgs(args, openAt)
        ParseAssignOrCall = n
        Exit Function
    End If
    If AcceptOp("=") Then
        n = m.NewNode(ND_ASSIGN, m.NodeLine(target))
        m.A(n) = target
        m.B(n) = ParseExpr()
        ParseAssignOrCall = n
        Exit Function
    End If
    n = m.NewNode(ND_CALL, m.NodeLine(target))
    m.A(n) = target
    If Not AtCallEnd() Then m.B(n) = ParseArgs("")
    ParseAssignOrCall = n
End Function

' ---- drawing: Print, Line, Circle, PSet and Scale have a syntax of their own (vb6-lang/20-forms.md "The drawing model")

' Token K starts (x, y): the token after its ")", else 0.
Private Function AfterPoint(ByVal K As Long) As Long
    Dim depth As Long, commas As Long
    If m.TokKind(K) <> TK_OP Then Exit Function
    If m.TokText(K) <> "(" Then Exit Function
    Do While K < m.TokCount
        If m.TokKind(K) = TK_NEWLINE Or m.TokKind(K) = TK_COLON Or m.TokKind(K) = TK_EOF Then Exit Function
        If m.TokKind(K) = TK_OP Then
            Select Case m.TokText(K)
            Case "(": depth = depth + 1
            Case ",": If depth = 1 Then commas = commas + 1
            Case ")"
                depth = depth - 1
                If depth = 0 Then
                    If commas = 1 Then AfterPoint = K + 1
                    Exit Function
                End If
            End Select
        End If
        K = K + 1
    Loop
End Function

' At token K stands Step (x, y) or, when it may be alone, (x, y): the token after it, else 0.
Private Function AfterStep(ByVal K As Long) As Long
    If m.TokKind(K) = TK_IDENT Then
        If LCase$(m.TokText(K)) = "step" Then AfterStep = AfterPoint(K + 1)
    Else
        AfterStep = AfterPoint(K)
    End If
End Function

Private Function IsOpAt(ByVal K As Long, ByVal Op As String) As Boolean
    If K > 0 Then If m.TokKind(K) = TK_OP Then IsOpAt = (m.TokText(K) = Op)
End Function

' N, just read, names one of them, and what follows is its own syntax and not that of a call.
Private Function AtDrawing(ByVal N As Long) As Boolean
    Dim k As Long
    If m.Kind(N) <> ND_NAME And m.Kind(N) <> ND_MEMBER Then Exit Function
    Select Case LCase$(m.Text(N))
    Case "print": AtDrawing = Not IsOp("=")
    Case "line"
        If IsOp("-") Then AtDrawing = (AfterStep(P + 1) > 0) Else AtDrawing = IsOpAt(AfterStep(P), "-")
    Case "circle": AtDrawing = IsOpAt(AfterStep(P), ",")
    Case "pset": AtDrawing = (AfterStep(P) > 0)
    Case "scale": AtDrawing = IsOpAt(AfterPoint(P), "-")
    End Select
End Function

' [Step](x, y): two arguments of N, whose flags F get Bit for a Step.
Private Sub DrawPoint(ByVal N As Long, ByRef F As Long, ByVal Bit As Long)
    If AcceptWord("step") Then F = F Or Bit
    ExpectOp "("
    If Not mFailed Then AddArg N, ParseExpr()
    If Not mFailed Then ExpectOp ","
    If Not mFailed Then AddArg N, ParseExpr()
    If Not mFailed Then ExpectOp ")"
End Sub

' , value: the next argument of N, 0 when it is left out. F gets Bit when it is there.
Private Sub DrawOption(ByVal N As Long, ByRef F As Long, ByVal Bit As Long)
    If mFailed Then Exit Sub
    If AcceptOp(",") Then
        If Not IsOp(",") And Not AtCallEnd() Then AddArg N, ParseExpr(): F = F Or Bit: Exit Sub
    End If
    AddArg N, NumberNode(0)
End Sub

' The call that the statement is, with VB6's bits in its first argument (measured in m62, m64 and m137).
Private Function ParseDrawing(ByVal Target As Long) As Long
    Dim n As Long, f As Long, nm As String, flagAt As Long, w As String
    nm = LCase$(m.Text(Target))
    n = m.NewNode(ND_CALL, m.NodeLine(Target))
    m.A(n) = Target
    If nm = "print" Then
        m.Text(Target) = "@Print"
        flagAt = m.NewNode(ND_ITEMS, m.NodeLine(Target))
        PrintItems flagAt, False
        AddArg n, flagAt
        ParseDrawing = n
        Exit Function
    End If
    flagAt = NumberNode(0)
    m.Text3(flagAt) = "draw"
    AddArg n, flagAt
    Select Case nm
    Case "line", "scale"
        If IsOp("-") Then
            AddArg n, NumberNode(0)
            AddArg n, NumberNode(0)
        Else
            f = 4
            DrawPoint n, f, 1
        End If
        If mFailed Then Exit Function
        Advance ' -
        DrawPoint n, f, 8
        If nm = "line" Then
            DrawOption n, f, 2
            If Not mFailed Then
                If AcceptOp(",") Then
                    w = Low()
                    If Kind() <> TK_IDENT Or (w <> "b" And w <> "bf") Then Fail "expected B or BF": Exit Function
                    Advance
                    If w = "b" Then f = f Or 16 Else f = f Or 32
                End If
            End If
        End If
    Case "circle"
        DrawPoint n, f, 1
        If mFailed Then Exit Function
        ExpectOp ","
        AddArg n, ParseExpr()
        DrawOption n, f, 2
        DrawOption n, f, 64
        DrawOption n, f, 128
        DrawOption n, f, 256
    Case "pset"
        DrawPoint n, f, 1
        DrawOption n, f, 2
    End Select
    If mFailed Then Exit Function
    If Not AtCallEnd() Then Fail "expected the end of the statement": Exit Function
    m.Text(flagAt) = CStr(f)
    ParseDrawing = n
End Function

' The arguments of a call statement with a "(" after the name, at token OpenAt; Args: what was read inside
' it. Foo (x): x is an expression in parentheses, so the procedure gets a copy, as in VB6. When more follows
' the ")", as in Foo (a + b) * 2, c, the parentheses belong to the first argument.
Private Function StatementArgs(ByVal Args As Long, ByVal OpenAt As Long) As Long
    Dim pn As Long
    If Not AtCallEnd() Then
        P = OpenAt
        StatementArgs = ParseArgs("")
        Exit Function
    End If
    StatementArgs = Args
    If Args = 0 Then Exit Function
    If m.NextNode(Args) <> 0 Then
        Fail "a call statement with more than one argument has no parentheses (or use Call)"
        Exit Function
    End If
    pn = m.NewNode(ND_UNARY, m.NodeLine(Args))
    m.Text(pn) = "paren"
    m.A(pn) = m.A(Args)
    m.A(Args) = pn
End Function

' Arguments separated by commas, up to Closing (")") or the end of the statement ("").
Private Function ParseArgs(ByVal Closing As String) As Long
    Dim first As Long, tail As Long, a As Long, named As Boolean, na As Long, hash As Boolean
    If Closing <> "" Then
        If IsOp(Closing) Then Exit Function
        ' Input(5, #1): the # before the number of the file
        If P >= 2 Then
            If m.TokKind(P - 2) = TK_IDENT Then hash = (LCase$(m.TokText(P - 2)) = "input" Or LCase$(m.TokText(P - 2)) = "inputb")
        End If
    End If
    Do
        If hash And first <> 0 Then
            If IsOp("#") Then Advance
        End If
        a = m.NewNode(ND_ARG, TokLine())
        If Kind() = TK_IDENT And KindAt(1) = TK_OP And LowAt(1) = ":=" Then
            ' Name:=value, in any order after the arguments given by position
            na = m.NewNode(ND_NAMEDARG, TokLine())
            m.Text(na) = m.TokText(P)
            Advance
            Advance
            m.A(na) = ParseArg()
            If mFailed Then Exit Function
            m.A(a) = na
            named = True
        ElseIf named Then
            Fail "an argument by position cannot follow a named argument (Name:=value)": Exit Function
        ElseIf IsOp(",") Then
            ' left out: the callee's Optional default is used
            m.A(a) = m.NewNode(ND_MISSING, TokLine())
        Else
            m.A(a) = ParseArg()
            If mFailed Then Exit Function
        End If
        If first = 0 Then first = a Else m.NextNode(tail) = a
        tail = a
        If Not AcceptOp(",") Then Exit Do
    Loop
    ParseArgs = first
End Function

' One argument; ByVal before it hands its value to a Declare that takes an address (CopyMemory x, ByVal p, 4).
Private Function ParseArg() As Long
    Dim n As Long
    If IsWord("byval") Then
        n = m.NewNode(ND_BYVAL, TokLine())
        Advance
        m.A(n) = ParseExpr()
        ParseArg = n
    Else
        ParseArg = ParseExpr()
    End If
End Function

' ---------------------------------------------------------------- expressions
' Precedence, lowest first: Imp, Eqv, Xor, Or, And, Not, comparisons, &, + -, Mod, \, * /, unary -, ^.

Private Function ParseExpr() As Long
    ParseExpr = ParseBinaryLevel(0)
End Function

Private Function OpLevel(ByRef Op As String) As Long
    ' gives the level of the current token as a binary operator, or -1
    OpLevel = -1
    If Kind() = TK_IDENT Then
        If m.TokSuffix(P) <> "" Then Exit Function
        Op = Low()
        Select Case Op
        Case "imp": OpLevel = 0
        Case "eqv": OpLevel = 1
        Case "xor": OpLevel = 2
        Case "or": OpLevel = 3
        Case "and": OpLevel = 4
        Case "mod": OpLevel = 9
        Case "like", "is": OpLevel = 6
        End Select
    ElseIf Kind() = TK_OP Then
        Op = m.TokText(P)
        Select Case Op
        Case "=", "<>", "<", ">", "<=", ">=": OpLevel = 6
        Case "&": OpLevel = 7
        Case "+", "-": OpLevel = 8
        Case "\": OpLevel = 10
        Case "*", "/": OpLevel = 11
        End Select
    End If
End Function

' Level 5 is Not (unary), 12 is unary minus, 13 is ^.
Private Function ParseBinaryLevel(ByVal Level As Long) As Long
    Dim lhs As Long, op As String, lv As Long, n As Long
    If Level = 5 Then
        If IsWord("not") Then
            n = m.NewNode(ND_UNARY, TokLine())
            Advance
            m.Text(n) = "not"
            m.A(n) = ParseBinaryLevel(5)
            ParseBinaryLevel = n
            Exit Function
        End If
        ParseBinaryLevel = ParseBinaryLevel(6)
        Exit Function
    End If
    If Level >= 12 Then
        ParseBinaryLevel = ParseUnary()
        Exit Function
    End If
    lhs = ParseBinaryLevel(Level + 1)
    Do
        If mFailed Then Exit Do
        lv = OpLevel(op)
        If lv <> Level Then Exit Do
        n = m.NewNode(ND_BINARY, TokLine())
        Advance
        m.Text(n) = op
        m.A(n) = lhs
        m.B(n) = ParseBinaryLevel(Level + 1)
        lhs = n
    Loop
    ParseBinaryLevel = lhs
End Function

Private Function ParseUnary() As Long
    Dim n As Long
    If IsOp("-") Then
        n = m.NewNode(ND_UNARY, TokLine())
        Advance
        m.Text(n) = "-"
        m.A(n) = ParseUnary()
        ParseUnary = n
        Exit Function
    End If
    If IsOp("+") Then
        Advance
        ParseUnary = ParseUnary()
        Exit Function
    End If
    If IsWord("not") Then
        ' Not after another operator takes everything up to the next And, Or ..., as VB6 (m98)
        ParseUnary = ParseBinaryLevel(5)
        Exit Function
    End If
    ParseUnary = ParsePower()
End Function

Private Function ParsePower() As Long
    Dim lhs As Long, n As Long
    lhs = ParsePostfix()
    Do While IsOp("^")
        n = m.NewNode(ND_BINARY, TokLine())
        Advance
        m.Text(n) = "^"
        m.A(n) = lhs
        If IsOp("-") Or IsOp("+") Or IsWord("not") Then
            m.B(n) = ParseUnary()   ' 2 ^ -1
        Else
            m.B(n) = ParsePostfix()
        End If
        lhs = n
    Loop
    ParsePower = lhs
End Function

Private Function ParsePostfix() As Long
    Dim n As Long, x As Long
    n = ParsePrimary()
    Do
        If mFailed Then Exit Do
        If IsOp("(") Then
            x = m.NewNode(ND_INDEX, TokLine())
            Advance
            m.A(x) = n
            m.B(x) = ParseArgs(")")
            ExpectOp ")"
            n = x
        ElseIf IsBang() Then
            n = ParseBang(n)
        ElseIf IsMemberDot() Then
            x = m.NewNode(ND_MEMBER, TokLine())
            Advance
            m.A(x) = n
            m.Text(x) = ReadName()
            m.TypeId(x) = SuffixType(m.TokSuffix(P - 1))
            n = x
        Else
            Exit Do
        End If
    Loop
    ParsePostfix = n
End Function

' The number of the token here as a Double, a Single (type character !) or a Currency (@), into the ND_NUM Node.
Private Sub ReadFloat(ByVal Node As Long)
    Dim bits As String, top As String
    Select Case m.TokSuffix(P)
    Case "", "#", "!"
    Case "@"
        m.TypeId(Node) = TY_CURRENCY
        ' the smallest Currency has one unit more than the largest: allowed after a minus
        top = "9223372036854775807"
        If P > 0 Then
            If m.TokKind(P - 1) = TK_OP And m.TokText(P - 1) = "-" Then top = "9223372036854775808"
        End If
        If CyFromLiteral(m.TokText(P), bits) <> 0 Then bits = "99999999999999999999"
        If CompareAbs(bits, top) > 0 Then Fail "the number " & m.TokText(P) & " is too large for a Currency": Exit Sub
        m.Text(Node) = bits
        Exit Sub
    Case Else: Fail "a number with a fraction or an exponent cannot have the type character " & m.TokSuffix(P): Exit Sub
    End Select
    If m.TokSuffix(P) = "!" Then m.TypeId(Node) = TY_SINGLE Else m.TypeId(Node) = TY_DOUBLE
    If SfFromLiteral(m.TokText(P), m.TokSuffix(P) = "!", bits) <> 0 Then
        If m.TokSuffix(P) = "!" Then Fail "the number " & m.TokText(P) & " is too large for a Single" Else Fail "the number " & m.TokText(P) & " is too large for a Double"
        Exit Sub
    End If
    m.Text(Node) = bits
End Sub

Private Function ParsePrimary() As Long
    Dim n As Long
    Select Case Kind()
    Case TK_INTEGER
        n = m.NewNode(ND_NUM, TokLine())
        m.Text(n) = m.TokText(P)
        m.Text2(n) = m.TokSuffix(P)
        ' too large for a LongLong: a Double (2^63 itself stays, for the smallest LongLong after a minus)
        If m.TokSuffix(P) = "" And Not FitsSigned("-" & m.TokText(P), 64) And Left$(m.TokText(P), 1) <> "-" Then ReadFloat n
        Advance
    Case TK_FLOAT
        n = m.NewNode(ND_NUM, TokLine())
        ReadFloat n
        Advance
    Case TK_DATE
        n = m.NewNode(ND_NUM, TokLine())
        m.Text(n) = m.TokText(P)
        m.TypeId(n) = TY_DATE
        Advance
    Case TK_STRING
        n = m.NewNode(ND_STR, TokLine())
        m.Text(n) = m.TokText(P)
        Advance
    Case TK_IDENT
        If IsWord("true") Or IsWord("false") Then
            n = m.NewNode(ND_BOOL, TokLine())
            If IsWord("true") Then m.Flags(n) = 1
            Advance
        ElseIf AtCallNew() Then
            ' CallNew Target(arguments) as a value: the new thread's Thread object
            Advance
            n = ParseCallTarget(ND_CALLNEW, False)
        ElseIf IsWord("new") Then
            n = m.NewNode(ND_NEW, TokLine())
            Advance
            If Kind() <> TK_IDENT Or m.TokSuffix(P) <> "" Then Fail "expected a class name after New": Exit Function
            ClassName n
        ElseIf IsWord("nothing") Then
            n = m.NewNode(ND_NOTHING, TokLine())
            Advance
        ElseIf IsWord("typeof") Then
            ' TypeOf object Is Class
            n = m.NewNode(ND_TYPEOF, TokLine())
            Advance
            m.A(n) = ParsePostfix()
            If mFailed Then Exit Function
            ExpectWord "is"
            If mFailed Then Exit Function
            If Kind() <> TK_IDENT Or m.TokSuffix(P) <> "" Then Fail "expected a class name": Exit Function
            ClassName n
        ElseIf IsWord("addressof") Then
            ' AddressOf Procedure or AddressOf Module.Procedure (compiler/DESIGN.md "AddressOf")
            n = m.NewNode(ND_ADDRESSOF, TokLine())
            Advance
            If Kind() <> TK_IDENT Or m.TokSuffix(P) <> "" Then Fail "expected the name of a procedure after AddressOf": Exit Function
            m.Text(n) = m.TokText(P)
            Advance
            If IsOp(".") Then
                Advance
                If Kind() <> TK_IDENT Or m.TokSuffix(P) <> "" Then Fail "expected the name of a procedure after the module's name": Exit Function
                m.Text2(n) = m.Text(n)
                m.Text(n) = m.TokText(P)
                Advance
            End If
            If IsOp("(") Then Fail "AddressOf takes the name of a procedure, without parentheses or arguments": Exit Function
        ElseIf IsWord("me") And Not m.IsClass Then
            Fail NO_ME: Exit Function
        Else
            n = m.NewNode(ND_NAME, TokLine())
            m.Text(n) = m.TokText(P)
            m.TypeId(n) = SuffixType(m.TokSuffix(P))
            Advance
        End If
    Case TK_OP
        If IsLead() Then
            n = ParseWithRef()     ' .Name inside a With
        ElseIf IsOp("(") Then
            Advance
            n = m.NewNode(ND_UNARY, TokLine())
            m.Text(n) = "paren"
            m.A(n) = ParseExpr()
            ExpectOp ")"
        Else
            Fail "expected a value"
        End If
    Case Else
        Fail "expected a value"
    End Select
    ParsePrimary = n
End Function
