VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Lexer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Splits a module's text into tokens. One Lexer per module; it keeps no state between modules.
Option Explicit

Private Const LEAD_NOT As String = "_)]$%&!#@^"   ' a dot right after one of these (or a letter or digit) goes on a name
' After these words comes a value (&17 there is a number), and in OPERAND_BEFORE none starts (the ^ of n^ And is its type character).
Private Const OPERAND_NEXT As String = " and or xor eqv imp mod not is like to step case if elseif while until in then else print error byval "
Private Const OPERAND_BEFORE As String = " and or xor eqv imp mod is like to step then else goto gosub go as in rem "
Private Const DECLARES As String = " dim public private global static get function byval byref optional paramarray preserve redim withevents perthread performthread const "
Private mSrc As String
Private mLowSrc As String           ' mSrc in small letters, made when it is first asked for
Private mLongNames As String        ' arrays and functions declared with ^ so far, in small letters, a blank around each
Private mPos As Long
Private mLineAt As Long                ' where the line starts, and the token
Private mStart As Long
Private mLen As Long
Private mLine As Long
Private mModule As SourceModule
Private mDiag As Diagnostics
Private mAtLineStart As Boolean

' Conditional compilation (vb6-lang/01-language.md "#If, #ElseIf, #Else, #End If")
Private mProject As CondTable       ' the predefined, CondComp and -d constants
Private mLocal As CondTable         ' this module's #Const
Private mSkip As Boolean            ' the current lines are in a branch that is not taken
Private mIfState() As Long          ' per open #If: IF_*
Private mIfElse() As Boolean        ' its #Else was seen
Private mIfLine() As Long
Private mIfDepth As Long
Private mCapture As Boolean         ' a # line is being read: its tokens go to mCap*, not the module
Private mCapKind() As Long
Private mCapText() As String
Private mCapCount As Long
Private mCp As Long                 ' the next of mCap* to read
Private mDirLine As Long
Private mDirFailed As Boolean

Private Const IF_TAKING As Long = 0     ' this branch is taken
Private Const IF_SEEKING As Long = 1    ' no branch taken yet: a later #ElseIf or #Else may be
Private Const IF_DONE As Long = 2       ' a branch was taken: the rest are not
Private Const IF_DEAD As Long = 3       ' the whole #If is inside a branch that is not taken

' Project gives the compiler constants every module sees (a module's #Const hides one of them).
Public Sub Tokenize(ByVal Module As SourceModule, ByVal Text As String, ByVal Diag As Diagnostics, _
    ByVal Project As CondTable)
    Set mModule = Module
    Set mDiag = Diag
    Set mProject = Project
    Set mLocal = New CondTable
    ReDim mIfState(0 To 7): ReDim mIfElse(0 To 7): ReDim mIfLine(0 To 7)
    ReDim mCapKind(0 To 15): ReDim mCapText(0 To 15)
    mSrc = Text
    mLowSrc = ""
    mLongNames = " "
    mLen = Len(Text)
    mPos = 1
    mLineAt = 1
    mLine = 1
    mAtLineStart = True
    SkipHeader
    Do While mPos <= mLen
        If AtAsm() Then AsmBlock Else LexOne Mid$(mSrc, mPos, 1)
    Loop
    If mIfDepth > 0 Then mDiag.Add mModule.FileName, mIfLine(mIfDepth - 1), "#If without #End If"
    mSkip = False
    Emit TK_NEWLINE, "", ""
    Emit TK_EOF, "", ""
End Sub

' At the word Asm that starts a block (vb6-lang/01-language.md "Asm ... End Asm"): at the start of a statement, and after it
' the end of the line, Uses or SaveAll.
Private Function AtAsm() As Boolean
    Dim k As Long, rest As String, at As Long
    If InStr(1, "Aa", Mid$(mSrc, mPos, 1)) = 0 Then Exit Function
    If Not mAtLineStart Then
        If mSkip Then Exit Function
        If mModule.TokKind(mModule.TokCount - 1) <> TK_COLON Then Exit Function
    End If
    If LCase$(Mid$(mSrc, mPos, 3)) <> "asm" Then Exit Function
    k = LineEndAt(mPos)
    rest = LCase$(Trim$(Replace(Mid$(mSrc, mPos + 3, k - mPos - 3), vbTab, " ")))
    If rest <> "" Then
        If InStr(" '" & vbTab, Mid$(mSrc, mPos + 3, 1)) = 0 Then Exit Function
        If Left$(rest, 1) <> "'" And Left$(rest & " ", 5) <> "uses " And Left$(Replace(rest, "'", " ") & " ", 8) <> "saveall " Then Exit Function
        If Left$(rest, 1) <> "'" Then AtAsm = True: Exit Function
    End If
    ' (Asm alone, and no End Asm after it in the procedure: the program calls a procedure of that name)
    Do While k <= mLen
        at = k + 1
        k = LineEndAt(at)
        rest = LTrim$(Replace(Mid$(mSrc, at, k - at), vbTab, " "))
        If LCase$(Left$(rest, 4)) = "end " Then
            Select Case LCase$(Left$(LTrim$(Mid$(rest, 4)), 3))
            Case "asm": AtAsm = True: Exit Function
            Case "sub", "fun", "pro": Exit Function
            End Select
        End If
    Loop
End Function

' Where the line of position At ends (the place of its line break, or after the text).
Private Function LineEndAt(ByVal At As Long) As Long
    Do While At <= mLen
        If Mid$(mSrc, At, 1) = vbCr Or Mid$(mSrc, At, 1) = vbLf Then Exit Do
        At = At + 1
    Loop
    LineEndAt = At
End Function

' The Asm line as usual, then every line up to End Asm as one token, without its comment (after ' or ;). # lines count in it.
Private Sub AsmBlock()
    Dim k As Long, t As String, w As String
    k = LineEndAt(mPos)
    Do While mPos < k
        LexOne Mid$(mSrc, mPos, 1)
    Loop
    Do While mPos <= mLen
        EmitNewline
        k = LineEndAt(mPos)
        t = Trim$(Replace(Mid$(mSrc, mPos, k - mPos), vbTab, " "))
        If Left$(t, 1) = "#" Then
            Do While Mid$(mSrc, mPos, 1) <> "#"
                mPos = mPos + 1
            Loop
            Directive
        Else
            w = LCase$(t) & " "
            If Left$(w, 4) = "end " Then
                w = LTrim$(Mid$(w, 4))
                If Left$(w, 3) = "asm" And InStr(" ':", Mid$(w, 4, 1)) > 0 Then Exit Sub
            End If
            If InStr(t, "'") > 0 Then t = Left$(t, InStr(t, "'") - 1)
            If InStr(t, ";") > 0 Then t = Left$(t, InStr(t, ";") - 1)
            t = Trim$(t)
            If t <> "" Then Emit TK_ASM, t, ""
        End If
        mPos = LineEndAt(mPos)
    Loop
End Sub

' Reads the token (or space, comment, line break) that starts with the character c at mPos.
Private Sub LexOne(ByVal c As String)
        mStart = mPos
        Select Case c
        Case " ", vbTab
            mPos = mPos + 1
        Case vbCr, vbLf
            EmitNewline
        Case "'"
            SkipComment
        Case """"
            ReadString
        Case "0" To "9"
            ReadNumber
        Case "."
            If mPos < mLen And IsDigit(Mid$(mSrc, mPos + 1, 1)) Then
                ReadNumber
            Else
                ' a dot after a space, a line's start or an operator starts a With's .Name: "lead"
                EmitLead c
            End If
        Case "!"
            EmitLead c           ' With's !name, or c!name
        Case "&"
            If mPos < mLen And InStr(1, "HhOo", Mid$(mSrc, mPos + 1, 1)) > 0 Then
                ReadRadix 2
            ElseIf BareOctal() Then
                ReadRadix 1
            Else
                Emit TK_OP, "&", ""
                mPos = mPos + 1
            End If
        Case "_"
            If IsContinuation() Then
                ' the line goes on: skip to the next line without a NEWLINE token
                SkipToLineEnd
                If mPos <= mLen Then SkipLineBreak
            Else
                ReadIdent
            End If
        Case "["
            ReadBracketIdent
        Case "#"
            If mAtLineStart And Not mCapture Then
                Directive
            ElseIf Not ReadDate() Then
                Emit TK_OP, "#", ""
                mPos = mPos + 1
            End If
        Case "<"
            If TakeSecond(">") Then
                Emit TK_OP, "<>", ""
            ElseIf TakeSecond("=") Then
                Emit TK_OP, "<=", ""
            Else
                Emit TK_OP, "<", "": mPos = mPos + 1
            End If
        Case ">"
            If TakeSecond("=") Then
                Emit TK_OP, ">=", ""
            ElseIf TakeSecond("<") Then
                Emit TK_OP, "<>", ""
            Else
                Emit TK_OP, ">", "": mPos = mPos + 1
            End If
        Case "="
            If TakeSecond("<") Then
                Emit TK_OP, "<=", ""
            ElseIf TakeSecond(">") Then
                Emit TK_OP, ">=", ""
            Else
                Emit TK_OP, "=", "": mPos = mPos + 1
            End If
        Case ":"
            If mPos < mLen And Mid$(mSrc, mPos + 1, 1) = "=" Then
                Emit TK_OP, ":=", "": mPos = mPos + 2
            Else
                Emit TK_COLON, ":", "": mPos = mPos + 1
            End If
        Case "+", "-", "*", "/", "\", "^", "(", ")", ",", ";"
            Emit TK_OP, c, ""
            mPos = mPos + 1
        Case "?"                                   ' the short form of Print, as VB6 takes it
            Emit TK_IDENT, "Print", ""
            mPos = mPos + 1
        Case Else
            If IsLetter(c) Then
                ReadIdent
            Else
                LexError "unexpected character '" & c & "'"
                mPos = mPos + 1
            End If
        End Select
End Sub

' A .bas or .cls file starts with lines VB6 writes for itself (VERSION, BEGIN ... END, Attribute).
' They are skipped; the module name comes from the project file. VB_Creatable = False is kept: a std-lib
' class with it cannot be made with New by a program (as VB6's PublicNotCreatable for other projects).
' VB_PredeclaredId = True gives the class an object of its own name (Compilation.AddPredeclared).
Private Sub SkipHeader()
    Dim lineText As String, depth As Long, parts() As String
    Do While mPos <= mLen
        lineText = PeekLine()
        If UCase$(Left$(lineText, 8)) = "VERSION " Then
            SkipWholeLine
        ElseIf UCase$(Trim$(lineText)) = "BEGIN" Then
            depth = depth + 1
            SkipWholeLine
        ElseIf depth > 0 Then
            If UCase$(Trim$(lineText)) = "END" Then depth = depth - 1
            If UCase$(Left$(Replace(lineText, " ", ""), 10)) = "MULTIUSE=0" Then mModule.SingleUse = True
            SkipWholeLine
        ElseIf UCase$(Left$(lineText, 10)) = "ATTRIBUTE " Then
            Select Case UCase$(Replace(lineText, " ", ""))
            Case "ATTRIBUTEVB_CREATABLE=FALSE": mModule.NotCreatable = True
            Case "ATTRIBUTEVB_PREDECLAREDID=TRUE": mModule.Predeclared = True
            Case "ATTRIBUTEVB_EXPOSED=TRUE": mModule.Exposed = True
            Case "ATTRIBUTEVB_GLOBALNAMESPACE=TRUE": mModule.GlobalNames = True
            Case Else
                If UCase$(Replace(lineText, " ", "")) Like "ATTRIBUTEVB_DESCRIPTION=*" Then
                    lineText = Trim$(Mid$(lineText, InStr(lineText, "=") + 1))
                    If Len(lineText) > 2 Then mModule.AddNote "", "vb_description", Replace(Mid$(lineText, 2, Len(lineText) - 2), """""", """")
                    lineText = ""
                End If
                If mModule.IsLibrary And UCase$(lineText) Like "ATTRIBUTE VB_EXT_KEY = ""*"", ""*""" Then
                    ' (what std-lib's class says about its properties: Compilation.Refuses)
                    parts = Split(lineText, """")
                    mModule.AddNote "", LCase$(parts(1)), parts(3)
                End If
                If InStr(lineText, "=") > 0 Then WarnAttribute mDiag, mModule, mModule.FileLine(mLine), Trim$(Mid$(lineText, 11, InStr(lineText, "=") - 11))
            End Select
            SkipWholeLine
        Else
            Exit Do
        End If
    Loop
End Sub

Private Function PeekLine() As String
    Dim p As Long, c As String
    p = mPos
    Do While p <= mLen
        c = Mid$(mSrc, p, 1)
        If c = vbCr Or c = vbLf Then Exit Do
        p = p + 1
    Loop
    PeekLine = Mid$(mSrc, mPos, p - mPos)
End Function

Private Sub SkipWholeLine()
    SkipToLineEnd
    If mPos <= mLen Then SkipLineBreak
End Sub

Private Sub SkipToLineEnd()
    Dim c As String
    Do While mPos <= mLen
        c = Mid$(mSrc, mPos, 1)
        If c = vbCr Or c = vbLf Then Exit Do
        mPos = mPos + 1
    Loop
End Sub

' A comment, at mPos: to the end of its line, and of the next one when it ends in " _" (as VB6).
Private Sub SkipComment()
    Dim p As Long
    Do
        SkipToLineEnd
        p = mPos - 1
        Do While p > 2
            If Mid$(mSrc, p, 1) <> " " And Mid$(mSrc, p, 1) <> vbTab Then Exit Do
            p = p - 1
        Loop
        If p < 2 Or mPos > mLen Then Exit Do
        If Mid$(mSrc, p, 1) <> "_" Then Exit Do
        If Mid$(mSrc, p - 1, 1) <> " " And Mid$(mSrc, p - 1, 1) <> vbTab Then Exit Do
        SkipLineBreak
    Loop
End Sub

' The next character after the operator at mPos, blanks left out, is C: the two are one operator (>= and => alike, also > =).
Private Function TakeSecond(ByVal C As String) As Boolean
    Dim p As Long
    p = AfterBlanks(mPos + 1)
    If p > mLen Then Exit Function
    If Mid$(mSrc, p, 1) <> C Then Exit Function
    mPos = p + 1
    TakeSecond = True
End Function

Private Function AfterBlanks(ByVal At As Long) As Long
    Do While At <= mLen
        If Mid$(mSrc, At, 1) <> " " And Mid$(mSrc, At, 1) <> vbTab Then Exit Do
        At = At + 1
    Loop
    AfterBlanks = At
End Function

Private Sub SkipLineBreak()
    If Mid$(mSrc, mPos, 1) = vbCr Then mPos = mPos + 1
    If mPos <= mLen Then
        If Mid$(mSrc, mPos, 1) = vbLf Then mPos = mPos + 1
    End If
    mLine = mLine + 1
    mLineAt = mPos
End Sub

Private Sub EmitNewline()
    Emit TK_NEWLINE, "", ""
    SkipLineBreak
    mAtLineStart = True
End Sub

' A token: to the module, or to the # line being read; none from lines of a branch not taken (they
' are still split into tokens, so an unclosed string there is still reported).
Private Sub Emit(ByVal Kind As Long, ByVal Text As String, ByVal Suffix As String)
    If mCapture Then
        If mCapCount > UBound(mCapKind) Then
            ReDim Preserve mCapKind(0 To mCapCount * 2): ReDim Preserve mCapText(0 To mCapCount * 2)
        End If
        mCapKind(mCapCount) = Kind
        mCapText(mCapCount) = Text
        ' of a number's type characters only @ matters in a # line
        If Kind = TK_FLOAT And Suffix = "@" Then mCapText(mCapCount) = Text & Suffix
        mCapCount = mCapCount + 1
        mAtLineStart = False
        Exit Sub
    End If
    If Not mSkip Then mModule.AddToken Kind, Text, Suffix, mLine, mStart - mLineAt + 1
    mAtLineStart = (Kind = TK_NEWLINE)
End Sub

' A lexing error; none from a line in a branch that is not taken, except an unclosed string.
Private Sub LexError(ByVal Message As String)
    If mSkip And Not mCapture Then Exit Sub
    mDiag.Add mModule.FileName, mModule.FileLine(mLine), Message
End Sub

' ---------------------------------------------------------------- conditional compilation

' A line that starts with #: #If, #ElseIf, #Else, #End If (#EndIf), #Const or #Set. The line itself gives
' the parser nothing; it ends like an empty line.
Private Sub Directive()
    Dim w As String, v As Boolean
    mDirLine = mLine
    mPos = mPos + 1
    mCapture = True
    mCapCount = 0
    mAtLineStart = False
    Do While mPos <= mLen
        If Mid$(mSrc, mPos, 1) = vbCr Or Mid$(mSrc, mPos, 1) = vbLf Then Exit Do
        LexOne Mid$(mSrc, mPos, 1)
    Loop
    mCapture = False
    mDirFailed = False
    mCp = 1
    If mCapCount > 0 Then
        If mCapKind(0) = TK_IDENT Then w = LCase$(mCapText(0))
    End If
    Select Case w
    Case "if"
        If mSkip Then
            PushIf IF_DEAD
        ElseIf DirTest(v) Then
            If v Then PushIf IF_TAKING Else PushIf IF_SEEKING
        Else
            PushIf IF_DONE      ' a wrong test: take no branch (the error is reported)
        End If
    Case "elseif"
        If mIfDepth = 0 Then DirError "#ElseIf without #If": Exit Sub
        If mIfElse(mIfDepth - 1) Then DirError "#ElseIf after #Else": Exit Sub
        Select Case mIfState(mIfDepth - 1)
        Case IF_TAKING
            mIfState(mIfDepth - 1) = IF_DONE     ' its test is not worked out (owner, 2026-12-23)
        Case IF_SEEKING
            If DirTest(v) Then
                If v Then mIfState(mIfDepth - 1) = IF_TAKING
            Else
                mIfState(mIfDepth - 1) = IF_DONE
            End If
        End Select
    Case "else"
        If mIfDepth = 0 Then DirError "#Else without #If": Exit Sub
        If mIfElse(mIfDepth - 1) Then DirError "#Else is written twice for one #If": Exit Sub
        mIfElse(mIfDepth - 1) = True
        Select Case mIfState(mIfDepth - 1)
        Case IF_TAKING: mIfState(mIfDepth - 1) = IF_DONE
        Case IF_SEEKING: mIfState(mIfDepth - 1) = IF_TAKING
        End Select
        DirEnd
    Case "end", "endif"
        If w = "end" Then
            If Not DirWord("if") Then DirError "expected #End If": Exit Sub
        End If
        If mIfDepth = 0 Then DirError "#End If without #If": Exit Sub
        mIfDepth = mIfDepth - 1
        DirEnd
    Case "const"
        If Not mSkip Then DirConst
    Case "set"
        If Not mSkip Then DirSet
    Case Else
        If Not mSkip Then DirError "a # line must be #If, #ElseIf, #Else, #End If, #Const or #Set"
    End Select
    mSkip = False
    If mIfDepth > 0 Then mSkip = (mIfState(mIfDepth - 1) <> IF_TAKING)
End Sub

Private Sub PushIf(ByVal State As Long)
    If mIfDepth > UBound(mIfState) Then
        ReDim Preserve mIfState(0 To mIfDepth * 2): ReDim Preserve mIfElse(0 To mIfDepth * 2)
        ReDim Preserve mIfLine(0 To mIfDepth * 2)
    End If
    mIfState(mIfDepth) = State
    mIfElse(mIfDepth) = False
    mIfLine(mIfDepth) = mDirLine
    mIfDepth = mIfDepth + 1
End Sub

Private Sub DirError(ByVal Message As String)
    If mDirFailed Then Exit Sub
    mDiag.Add mModule.FileName, mDirLine, Message
    mDirFailed = True
End Sub

' The # line has nothing more.
Private Sub DirEnd()
    If mCp < mCapCount And Not mDirFailed Then DirError "unexpected '" & mCapText(mCp) & "' at the end of the # line"
End Sub

' The next token is the word W: read it.
Private Function DirWord(ByVal W As String) As Boolean
    If mCp >= mCapCount Then Exit Function
    If mCapKind(mCp) <> TK_IDENT Then Exit Function
    If LCase$(mCapText(mCp)) <> W Then Exit Function
    mCp = mCp + 1
    DirWord = True
End Function

' Whether the next token is the word W (not read).
Private Function DirAtWord(ByVal W As String) As Boolean
    If mCp >= mCapCount Then Exit Function
    If mCapKind(mCp) = TK_IDENT Then DirAtWord = (LCase$(mCapText(mCp)) = W)
End Function

' The next token is the operator Op: read it.
Private Function DirOp(ByVal Op As String) As Boolean
    If mCp >= mCapCount Then Exit Function
    If mCapKind(mCp) <> TK_OP Then Exit Function
    If mCapText(mCp) <> Op Then Exit Function
    mCp = mCp + 1
    DirOp = True
End Function

' The test of #If or #ElseIf, then Then. False when the line is wrong (reported).
Private Function DirTest(ByRef Result As Boolean) As Boolean
    Dim k As Long, n As Long, s As String
    If Not DirExpr(1, k, n, s) Then Exit Function
    If Not DirWord("then") Then DirError "expected Then at the end of the # line": Exit Function
    DirEnd
    If mDirFailed Then Exit Function
    If k = CK_STRING Then DirError "a String cannot be the test of #If": Exit Function
    If k = CK_DOUBLE Then
        Result = Not SfIsZero(s)
    ElseIf k = CK_CURRENCY Then
        Result = (s <> "0")
    Else
        Result = (n <> 0)
    End If
    DirTest = True
End Function

' #Const name = expression: a constant of this module.
Private Sub DirConst()
    Dim nm As String, k As Long, n As Long, s As String
    If mCp >= mCapCount Then DirError "expected a name after #Const": Exit Sub
    If mCapKind(mCp) <> TK_IDENT Then DirError "expected a name after #Const": Exit Sub
    nm = mCapText(mCp)
    mCp = mCp + 1
    If Not DirOp("=") Then DirError "expected = after #Const " & nm: Exit Sub
    If Not DirExpr(1, k, n, s) Then Exit Sub
    DirEnd
    If mDirFailed Then Exit Sub
    mLocal.SetConst nm, k, n, s
End Sub

' #Set name = value: a line of the project file, for a program of a single .bas file (ProjectFile.TakeSettings, which knows
' the names). The value is Yes, No or an expression of compiler constants; a number that stands alone is kept as it is written.
Private Sub DirSet()
    Dim nm As String, k As Long, n As Long, s As String, raw As String, alone As Boolean
    If mCp >= mCapCount Then DirError "expected a name after #Set, for example #Set ICON=""file.ico""": Exit Sub
    If mCapKind(mCp) <> TK_IDENT Then DirError "expected a name after #Set, for example #Set ICON=""file.ico""": Exit Sub
    nm = mCapText(mCp)
    mCp = mCp + 1
    If Not DirOp("=") Then DirError "expected = after #Set " & nm: Exit Sub
    If DirWord("yes") Then
        s = "Yes"
    ElseIf DirWord("no") Then
        s = "No"
    Else
        If mCp >= mCapCount Then DirError "expected a value after #Set " & nm & "=": Exit Sub
        alone = ((mCapKind(mCp) = TK_INTEGER Or mCapKind(mCp) = TK_FLOAT) And mCp = mCapCount - 1)
        If Not DirExpr(1, k, n, s) Then Exit Sub
        Select Case k
        Case CK_NUMBER
            s = CStr(n)
            If alone Then
                raw = RestOfLine()
                If Left$(raw, 1) = "&" Then s = raw
            End If
        Case CK_BOOLEAN
            If n <> 0 Then s = "Yes" Else s = "No"
        Case CK_STRING
        Case Else
            If alone Then s = RestOfLine() Else DirError "the value of a #Set line is a String, a whole number, Yes or No": Exit Sub
        End Select
    End If
    DirEnd
    If mDirFailed Then Exit Sub
    mModule.AddSetting nm, s, (k = CK_STRING), mDirLine
End Sub

' What this # line has after its first =, without a comment (there is one token, a number).
Private Function RestOfLine() As String
    Dim a As Long, p As Long
    a = mPos
    Do While a > 1
        If Mid$(mSrc, a - 1, 1) = vbLf Or Mid$(mSrc, a - 1, 1) = vbCr Then Exit Do
        a = a - 1
    Loop
    RestOfLine = Mid$(mSrc, a, mPos - a)
    RestOfLine = Mid$(RestOfLine, InStr(RestOfLine, "=") + 1)
    p = InStr(RestOfLine, "'")
    If p > 0 Then RestOfLine = Left$(RestOfLine, p - 1)
    RestOfLine = Trim$(Replace(RestOfLine, vbTab, " "))
End Function

' An expression of compiler constants, literals and operators, from precedence level Lv up (1 Imp,
' 2 Eqv, 3 Xor, 4 Or, 5 And, 6 Not, 7 comparisons, 8 &, 9 + -, 10 Mod, 11 \, 12 * /, 13 unary -,
' 14 ^, 15 a value). K, N, S: the value (CondTable's kinds).
Private Function DirExpr(ByVal Lv As Long, ByRef K As Long, ByRef N As Long, ByRef S As String) As Boolean
    Dim op As String, k2 As Long, n2 As Long, s2 As String
    Select Case Lv
    Case 6
        If DirWord("not") Then
            If Not DirExpr(6, K, N, S) Then Exit Function
            If Not DirNumber(K, S) Then Exit Function
            If Not DirWhole(K, N, S) Then Exit Function
            N = Not N
        ElseIf Not DirExpr(7, K, N, S) Then
            Exit Function
        End If
    Case 13
        If DirOp("-") Then
            If Not DirExpr(13, K, N, S) Then Exit Function
            If Not DirNumber(K, S) Then Exit Function
            If K = CK_DOUBLE Then
                S = SfNegate(S)
            ElseIf K = CK_CURRENCY Then
                S = Negate(S)
                If Not DirFits(S) Then Exit Function
            Else
                If Not DirArith("-", 0, N, N) Then Exit Function
                K = CK_NUMBER
            End If
        ElseIf DirOp("+") Then
            If Not DirExpr(13, K, N, S) Then Exit Function
            If Not DirNumber(K, S) Then Exit Function
            If K <> CK_DOUBLE And K <> CK_CURRENCY Then K = CK_NUMBER
        ElseIf DirAtWord("not") Then
            ' Not after another operator, as in Parser.ParseUnary
            If Not DirExpr(6, K, N, S) Then Exit Function
        ElseIf Not DirExpr(14, K, N, S) Then
            Exit Function
        End If
    Case 15
        If Not DirValue(K, N, S) Then Exit Function
    Case Else
        If Not DirExpr(Lv + 1, K, N, S) Then Exit Function
        Do
            op = DirOpAt(Lv)
            If op = "" Then Exit Do
            mCp = mCp + 1
            If Lv = 14 And DirSignNext() Then
                ' 2 ^ -1: the sign takes the powers after it (as Parser.ParsePower)
                If Not DirExpr(13, k2, n2, s2) Then Exit Function
            ElseIf Not DirExpr(Lv + 1, k2, n2, s2) Then
                Exit Function
            End If
            If Not DirApply(op, K, N, S, k2, n2, s2) Then Exit Function
        Loop
    End Select
    DirExpr = Not mDirFailed
End Function

' A sign or Not is next.
Private Function DirSignNext() As Boolean
    If mCp >= mCapCount Then Exit Function
    If mCapKind(mCp) = TK_OP Then DirSignNext = (mCapText(mCp) = "-" Or mCapText(mCp) = "+") Else DirSignNext = DirAtWord("not")
End Function

' The binary operator of level Lv at mCp, else "".
Private Function DirOpAt(ByVal Lv As Long) As String
    Dim t As String
    If mCp >= mCapCount Then Exit Function
    t = LCase$(mCapText(mCp))
    If mCapKind(mCp) = TK_IDENT Then
        Select Case Lv
        Case 1: If t = "imp" Then DirOpAt = t
        Case 2: If t = "eqv" Then DirOpAt = t
        Case 3: If t = "xor" Then DirOpAt = t
        Case 4: If t = "or" Then DirOpAt = t
        Case 5: If t = "and" Then DirOpAt = t
        Case 10: If t = "mod" Then DirOpAt = t
        End Select
    ElseIf mCapKind(mCp) = TK_OP Then
        Select Case Lv
        Case 7
            If t = "=" Or t = "<>" Or t = "<" Or t = ">" Or t = "<=" Or t = ">=" Then DirOpAt = t
        Case 8: If t = "&" Then DirOpAt = t
        Case 9: If t = "+" Or t = "-" Then DirOpAt = t
        Case 11: If t = "\" Then DirOpAt = t
        Case 12: If t = "*" Or t = "/" Then DirOpAt = t
        Case 14: If t = "^" Then DirOpAt = t
        End Select
    End If
End Function

' A literal, a compiler constant (an unknown name is the number 0, as in VB6) or ( expression ).
Private Function DirValue(ByRef K As Long, ByRef N As Long, ByRef S As String) As Boolean
    Dim t As String
    If mCp >= mCapCount Then DirError "a value is missing at the end of the # line": Exit Function
    t = mCapText(mCp)
    S = ""
    N = 0
    Select Case mCapKind(mCp)
    Case TK_INTEGER, TK_LINENUMBER
        K = CK_NUMBER
        If Not DirLong(t, N) Then
            ' beyond a Long: a Double, as VB6 reads it
            N = 0
            K = CK_DOUBLE
            If Left$(t, 1) = "-" Then DirError "the number " & t & " is too large for a # line": Exit Function
            If SfFromLiteral(t, False, S) <> 0 Then DirError "the number " & t & " is too large for a Double": Exit Function
        End If
    Case TK_STRING
        K = CK_STRING
        S = t
    Case TK_FLOAT
        If Right$(t, 1) = "@" Then
            t = Left$(t, Len(t) - 1)
            If CyFromLiteral(t, S) <> 0 Then S = "99999999999999999999"
            If Not FitsSigned(S, 64) Then DirError "the number " & t & " is too large for a Currency": Exit Function
            K = CK_CURRENCY
            mCp = mCp + 1
            DirValue = True
            Exit Function
        End If
        If SfFromLiteral(t, False, S) <> 0 Then DirError "the number " & t & " is too large for a Double": Exit Function
        K = CK_DOUBLE
    Case TK_IDENT
        Select Case LCase$(t)
        Case "true": K = CK_BOOLEAN: N = -1
        Case "false": K = CK_BOOLEAN: N = 0
        Case Else
            If Not mLocal.Find(t, K, N, S) Then
                If Not mProject.Find(t, K, N, S) Then K = CK_NUMBER: N = 0: S = ""
            End If
        End Select
    Case TK_OP
        If t <> "(" Then DirError "unexpected '" & t & "' in the # line": Exit Function
        mCp = mCp + 1
        If Not DirExpr(1, K, N, S) Then Exit Function
        If Not DirOp(")") Then DirError "expected ) in the # line": Exit Function
        DirValue = True
        Exit Function
    Case Else
        DirError "a value is missing in the # line": Exit Function
    End Select
    mCp = mCp + 1
    DirValue = True
End Function

' A number operand (a Boolean counts as -1 or 0); a String is read as a Double.
Private Function DirNumber(ByRef K As Long, ByRef S As String) As Boolean
    If K = CK_STRING Then
        Select Case SfFromText(S, False, S)
        Case 13: DirError "in the # line: Type mismatch": Exit Function
        Case 6: DirError "in the # line: Overflow": Exit Function
        End Select
        K = CK_DOUBLE
    End If
    DirNumber = True
End Function

' The units of 1/10000 of a value; a whole number or a Double (Limited False: of any size) becomes one, a
' String is read as CCur reads it.
Private Function DirUnits(ByVal K As Long, ByVal N As Long, ByRef S As String, ByVal Limited As Boolean) As Boolean
    Select Case K
    Case CK_STRING
        Limited = True
        Select Case CyFromText(S, S)
        Case 13: DirError "in the # line: Type mismatch": Exit Function
        Case 6: DirError "in the # line: Overflow": Exit Function
        End Select
    Case CK_DOUBLE: If Not CyFromFloat(S, S) Then Exit Function
    Case CK_NUMBER, CK_BOOLEAN: S = MulSigned(CStr(N), "10000")
    End Select
    If Limited Then DirUnits = DirFits(S) Else DirUnits = True
End Function

' Whether S fits a Currency (error Overflow).
Private Function DirFits(ByVal S As String) As Boolean
    DirFits = FitsSigned(S, 64)
    If Not DirFits Then DirError "in the # line: Overflow"
End Function

' A number with a fraction rounded to a whole number, half to even (for \, Mod and the logical operators).
Private Function DirWhole(ByRef K As Long, ByRef N As Long, ByRef S As String) As Boolean
    If K = CK_DOUBLE Then
        If Not DirLong(SfToWhole(S), N) Then DirError "in the # line: Overflow": Exit Function
        K = CK_NUMBER
        S = ""
    ElseIf K = CK_CURRENCY Then
        If Not DirLong(CyToWhole(S), N) Then DirError "in the # line: Overflow": Exit Function
        K = CK_NUMBER
        S = ""
    End If
    DirWhole = True
End Function

' The bits of a number as a Double.
Private Function DirBits(ByVal K As Long, ByVal N As Long, ByVal S As String) As String
    If K = CK_DOUBLE Then
        DirBits = S
    ElseIf K = CK_CURRENCY Then
        DirBits = CyToFloat(S, False)
    ElseIf SfFromWhole(CStr(N), False, S) = 0 Then
        DirBits = S
    End If
End Function

' Applies a binary operator to (K, N, S) and (K2, N2, S2), leaving the result in K, N, S.
Private Function DirApply(ByVal Op As String, ByRef K As Long, ByRef N As Long, ByRef S As String, _
    ByVal K2 As Long, ByVal N2 As Long, ByVal S2 As String) As Boolean
    Dim r As Boolean, i As Long, money As Boolean
    Select Case Op
    Case "&"
        S = DirText(K, N, S) & DirText(K2, N2, S2)
        K = CK_STRING
        N = 0
    Case "=", "<>", "<", ">", "<=", ">="
        money = (K = CK_CURRENCY Or K2 = CK_CURRENCY)
        If money Then
            If Not DirUnits(K, N, S, False) Then Exit Function
            If Not DirUnits(K2, N2, S2, False) Then Exit Function
        ElseIf (K = CK_STRING) <> (K2 = CK_STRING) Then
            If Not DirNumber(K, S) Then Exit Function
            If Not DirNumber(K2, S2) Then Exit Function
        End If
        If K = CK_STRING And K2 = CK_STRING And Not money Then
            Select Case Op
            Case "=": r = (S = S2)
            Case "<>": r = (S <> S2)
            Case "<": r = (S < S2)
            Case ">": r = (S > S2)
            Case "<=": r = (S <= S2)
            Case ">=": r = (S >= S2)
            End Select
        ElseIf money Or K = CK_DOUBLE Or K2 = CK_DOUBLE Then
            If money Then i = CompareSigned(S, S2) Else i = SfCompare(DirBits(K, N, S), DirBits(K2, N2, S2))
            Select Case Op
            Case "=": r = (i = 0)
            Case "<>": r = (i <> 0)
            Case "<": r = (i < 0)
            Case ">": r = (i > 0)
            Case "<=": r = (i <= 0)
            Case ">=": r = (i >= 0)
            End Select
        Else
            Select Case Op
            Case "=": r = (N = N2)
            Case "<>": r = (N <> N2)
            Case "<": r = (N < N2)
            Case ">": r = (N > N2)
            Case "<=": r = (N <= N2)
            Case ">=": r = (N >= N2)
            End Select
        End If
        K = CK_BOOLEAN
        If r Then N = -1 Else N = 0
        S = ""
    Case "and", "or", "xor", "eqv", "imp"
        If Not DirNumber(K, S) Then Exit Function
        If Not DirNumber(K2, S2) Then Exit Function
        If Not DirWhole(K, N, S) Then Exit Function
        If Not DirWhole(K2, N2, S2) Then Exit Function
        Select Case Op
        Case "and": N = N And N2
        Case "or": N = N Or N2
        Case "xor": N = N Xor N2
        Case "eqv": N = Not (N Xor N2)
        Case "imp": N = (Not N) Or N2
        End Select
        ' two Booleans give a Boolean, else a number (as VB6)
        If Not (K = CK_BOOLEAN And K2 = CK_BOOLEAN) Then K = CK_NUMBER
    Case "^"
        If Not DirNumber(K, S) Then Exit Function
        If Not DirNumber(K2, S2) Then Exit Function
        i = SfPower(DirBits(K, N, S), DirBits(K2, N2, S2), S)
        If i = 5 Then DirError "in the # line: Invalid procedure call": Exit Function
        If i <> 0 Then DirError "in the # line: Overflow": Exit Function
        K = CK_DOUBLE
        N = 0
    Case Else
        If Op = "+" And K = CK_STRING And K2 = CK_STRING Then
            S = S & S2
            DirApply = True
            Exit Function
        End If
        ' as Compilation.FractionResult and TextOperand
        money = (K = CK_CURRENCY Or K2 = CK_CURRENCY)
        If Op = "*" Then money = money And K <> CK_DOUBLE And K2 <> CK_DOUBLE And K <> CK_STRING And K2 <> CK_STRING
        If money And (Op = "+" Or Op = "-" Or Op = "*") Then
            If Not DirUnits(K, N, S, Op <> "*") Then Exit Function
            If Not DirUnits(K2, N2, S2, Op <> "*") Then Exit Function
            If CyArith(S, Op, S2, S) <> 0 Then S = "99999999999999999999"
            If Not DirFits(S) Then Exit Function
            K = CK_CURRENCY
            N = 0
            DirApply = True
            Exit Function
        End If
        If Not DirNumber(K, S) Then Exit Function
        If Not DirNumber(K2, S2) Then Exit Function
        If Op = "/" Or ((Op = "+" Or Op = "-" Or Op = "*") And (K = CK_DOUBLE Or K2 = CK_DOUBLE)) Then
            If K = CK_CURRENCY Or K2 = CK_CURRENCY Then
                If K <> CK_CURRENCY Then S = DirBits(K, N, S)
                If K2 <> CK_CURRENCY Then S2 = DirBits(K2, N2, S2)
                i = CyFloatArith(S, K = CK_CURRENCY, Op, S2, K2 = CK_CURRENCY, S)
            Else
                i = SfArith(DirBits(K, N, S), Op, DirBits(K2, N2, S2), False, S)
            End If
            If i = 11 Then DirError "in the # line: Division by zero": Exit Function
            If i <> 0 Then DirError "in the # line: Overflow": Exit Function
            K = CK_DOUBLE
            N = 0
            DirApply = True
            Exit Function
        End If
        If Not DirWhole(K, N, S) Then Exit Function
        If Not DirWhole(K2, N2, S2) Then Exit Function
        If Not DirArith(Op, N, N2, N) Then Exit Function
        K = CK_NUMBER
    End Select
    DirApply = True
End Function

' Whole-number arithmetic with VB6's errors (Overflow, Division by zero).
Private Function DirArith(ByVal Op As String, ByVal A As Long, ByVal B As Long, ByRef R As Long) As Boolean
    On Error GoTo Failed
    Select Case Op
    Case "+": R = A + B
    Case "-": R = A - B
    Case "*": R = A * B
    Case "\": R = A \ B
    Case "mod": R = A Mod B
    End Select
    DirArith = True
    Exit Function
Failed:
    DirError "in the # line: " & Err.Description
End Function

' A value as text, for &: a number in decimal, a Boolean as True or False.
Private Function DirText(ByVal K As Long, ByVal N As Long, ByVal S As String) As String
    Select Case K
    Case CK_STRING: DirText = S
    Case CK_BOOLEAN: If N <> 0 Then DirText = "True" Else DirText = "False"
    Case CK_DOUBLE: DirText = SfToText(S, False)
    Case CK_CURRENCY: DirText = CyToText(S)
    Case Else: DirText = CStr(N)
    End Select
End Function

' A number token's text (decimal digits, or the signed value of &H and &O) as a Long.
Private Function DirLong(ByVal T As String, ByRef V As Long) As Boolean
    Dim i As Long, neg As Boolean, d As Long
    On Error GoTo TooLarge
    V = 0
    If Left$(T, 1) = "-" Then neg = True: T = Mid$(T, 2)
    For i = 1 To Len(T)
        d = AscW(Mid$(T, i, 1)) - 48
        If neg Then V = V * 10 - d Else V = V * 10 + d
    Next
    DirLong = True
    Exit Function
TooLarge:
End Function

' "_" after a space or tab, with nothing but spaces, tabs or a comment after it on the line.
Private Function IsContinuation() As Boolean
    Dim p As Long, c As String
    If mPos = 1 Then Exit Function
    c = Mid$(mSrc, mPos - 1, 1)
    If c <> " " And c <> vbTab Then Exit Function
    p = mPos + 1
    Do While p <= mLen
        c = Mid$(mSrc, p, 1)
        If c = vbCr Or c = vbLf Then Exit Do
        If c <> " " And c <> vbTab Then Exit Function
        p = p + 1
    Loop
    IsContinuation = True
End Function

Private Sub ReadString()
    Dim from As Long, value As String, c As String
    mPos = mPos + 1
    from = mPos         ' the first character that is not in value yet
    Do
        If mPos > mLen Then
            value = value & Mid$(mSrc, from)
            mDiag.Add mModule.FileName, mLine, "the text has no closing quote"
            Exit Do
        End If
        c = Mid$(mSrc, mPos, 1)
        If c = vbCr Or c = vbLf Then
            value = value & Mid$(mSrc, from, mPos - from)
            mDiag.Add mModule.FileName, mLine, "the text has no closing quote"
            Exit Do
        End If
        If c = """" Then
            If mPos < mLen And Mid$(mSrc, mPos + 1, 1) = """" Then
                value = value & Mid$(mSrc, from, mPos - from + 1)
                mPos = mPos + 2
                from = mPos
            Else
                value = value & Mid$(mSrc, from, mPos - from)
                mPos = mPos + 1
                Exit Do
            End If
        Else
            mPos = mPos + 1
        End If
    Loop
    Emit TK_STRING, value, ""
End Sub

' A date literal, #1/2/2003 1:30 PM#, at mPos. False: this # starts none (it is a file number's: Print #1).
Private Function ReadDate() As Boolean
    Dim p As Long, t As String, bits As String, message As String
    If mCapture Then Exit Function
    p = InStr(mPos + 1, mSrc, "#")
    If p = 0 Or p > mPos + 60 Then Exit Function
    t = Mid$(mSrc, mPos + 1, p - mPos - 1)
    Select Case DateLiteral(t, bits, message)
    Case 0: Exit Function
    Case 2: LexError message
    End Select
    If bits = "" Then bits = "0000000000000000"
    Emit TK_DATE, bits, ""
    mPos = p + 1
    ReadDate = True
End Function

Private Sub ReadNumber()
    Dim start As Long, isFloat As Boolean, digits As String, suffix As String, c As String
    Dim lineStart As Boolean
    lineStart = mAtLineStart
    start = mPos
    Do While mPos <= mLen
        If Not IsDigit(Mid$(mSrc, mPos, 1)) Then Exit Do
        mPos = mPos + 1
    Loop
    If mPos <= mLen Then
        If Mid$(mSrc, mPos, 1) = "." Then
            isFloat = True
            mPos = mPos + 1
            Do While mPos <= mLen
                If Not IsDigit(Mid$(mSrc, mPos, 1)) Then Exit Do
                mPos = mPos + 1
            Loop
        End If
    End If
    If mPos <= mLen Then
        c = UCase$(Mid$(mSrc, mPos, 1))
        If c = "E" Or c = "D" Then
            Dim p As Long
            p = mPos + 1
            If p <= mLen Then
                If Mid$(mSrc, p, 1) = "+" Or Mid$(mSrc, p, 1) = "-" Then p = p + 1
            End If
            If p <= mLen Then
                If IsDigit(Mid$(mSrc, p, 1)) Then
                    isFloat = True
                    mPos = p
                    Do While mPos <= mLen
                        If Not IsDigit(Mid$(mSrc, mPos, 1)) Then Exit Do
                        mPos = mPos + 1
                    Loop
                End If
            End If
        End If
    End If
    digits = Mid$(mSrc, start, mPos - start)
    If mPos <= mLen Then
        c = Mid$(mSrc, mPos, 1)
        If InStr(1, "%&^!#@", c) > 0 And Not PowerNext(c) Then
            suffix = c
            mPos = mPos + 1
        End If
    End If
    If isFloat Or suffix = "!" Or suffix = "#" Or suffix = "@" Then
        Emit TK_FLOAT, digits, suffix
    ElseIf lineStart And suffix = "" Then
        Emit TK_LINENUMBER, StripZeros(digits), ""
    Else
        Emit TK_INTEGER, StripZeros(digits), suffix
    End If
End Sub

' The ^ (C) at mPos, right after a number or a name, is the operator and not the type character of a LongLong: an operand
' follows it (2^3, n^2, n^ 2, as VB6 allows; after a type character it would be no BASIC).
Private Function PowerNext(ByVal C As String) As Boolean
    Dim x As String, p As Long, q As Long
    If C <> "^" Or mPos >= mLen Then Exit Function
    p = AfterBlanks(mPos + 1)
    If p > mLen Then Exit Function
    x = Mid$(mSrc, p, 1)
    If IsDigit(x) Then PowerNext = True: Exit Function
    If p = mPos + 1 Then
        PowerNext = IsLetter(x) Or x = "(" Or x = "."
    ElseIf IsLetter(x) Then
        q = p
        Do While q <= mLen
            If Not IsLetter(Mid$(mSrc, q, 1)) Then Exit Do
            q = q + 1
        Loop
        PowerNext = (InStr(OPERAND_BEFORE, " " & LCase$(Mid$(mSrc, p, q - p)) & " ") = 0)
    End If
End Function

' The & at mPos starts an octal number (&17), as in VB6: a digit follows it, and no value stands before it that it could join a
' text to. After the name of a statement (Console.WriteLine &17) it is a number, too.
Private Function BareOctal() As Boolean
    Dim k As Long, t As String
    If mPos >= mLen Then Exit Function
    t = Mid$(mSrc, mPos + 1, 1)
    If t < "0" Or t > "7" Then Exit Function
    If mCapture Then
        If mCapCount = 0 Then Exit Function
        t = LCase$(mCapText(mCapCount - 1))
        Select Case mCapKind(mCapCount - 1)
        Case TK_OP: BareOctal = (t <> ")")
        Case TK_IDENT: BareOctal = (InStr(OPERAND_NEXT, " " & t & " ") > 0)
        End Select
        Exit Function
    End If
    k = mModule.TokCount - 1
    If k < 0 Then Exit Function
    If mModule.TokKind(k) = TK_OP Then BareOctal = (mModule.TokText(k) <> ")"): Exit Function
    If mModule.TokKind(k) <> TK_IDENT Then Exit Function
    If InStr(OPERAND_NEXT, " " & mModule.TokLow(k) & " ") > 0 Then BareOctal = True: Exit Function
    Do While k > 1
        If mModule.TokKind(k) <> TK_IDENT Or mModule.TokText(k - 1) <> "." Then Exit Do
        k = k - 2
    Loop
    If k = 0 Then BareOctal = True: Exit Function
    Select Case mModule.TokKind(k - 1)
    Case TK_NEWLINE, TK_COLON, TK_LINENUMBER: BareOctal = True
    Case TK_IDENT: BareOctal = (mModule.TokLow(k - 1) = "then" Or mModule.TokLow(k - 1) = "else")
    End Select
End Function

' &H and &O literals. Without a suffix the width follows the digits, as in VB6: up to 4 hex digits
' (6 octal) an Integer, up to 8 (11) a Long, more a LongLong. Before: the characters before the digits (1 for a bare &).
Private Sub ReadRadix(ByVal Before As Long)
    Dim radix As Long, start As Long, digits As String, suffix As String, bits As Long, c As String
    If UCase$(Mid$(mSrc, mPos + 1, 1)) = "H" Then radix = 16 Else radix = 8
    mPos = mPos + Before
    start = mPos
    Do While mPos <= mLen
        c = UCase$(Mid$(mSrc, mPos, 1))
        If radix = 16 Then
            If Not (IsDigit(c) Or (c >= "A" And c <= "F")) Then Exit Do
        Else
            If Not (c >= "0" And c <= "7") Then Exit Do
        End If
        mPos = mPos + 1
    Loop
    digits = StripZeros(Mid$(mSrc, start, mPos - start))
    If mPos = start Then
        LexError "a number is missing after &H or &O"
        digits = "0"
    End If
    If mPos <= mLen Then
        c = Mid$(mSrc, mPos, 1)
        If (c = "%" Or c = "&" Or c = "^") And Not PowerNext(c) Then suffix = c: mPos = mPos + 1
    End If
    Select Case suffix
    Case "%": bits = 16
    Case "&": bits = 32
    Case "^": bits = 64
    Case Else
        If radix = 16 Then
            If Len(digits) <= 4 Then bits = 16 Else If Len(digits) <= 8 Then bits = 32 Else bits = 64
        Else
            If Len(digits) <= 6 Then bits = 16 Else If Len(digits) <= 11 Then bits = 32 Else bits = 64
        End If
    End Select
    If CompareAbs(RadixValue(digits, radix), PowerOfTwo(bits)) >= 0 Then
        LexError "the number is too large for its type"
    End If
    Select Case bits
    Case 16: suffix = "%"
    Case 32: suffix = "&"
    Case Else: suffix = "^"
    End Select
    Emit TK_INTEGER, FromRadix(digits, radix, bits), suffix
End Sub

Private Sub ReadIdent()
    Dim start As Long, c As String, name As String, suffix As String
    start = mPos
    Do While mPos <= mLen
        c = Mid$(mSrc, mPos, 1)
        If Not (IsLetter(c) Or IsDigit(c) Or c = "_") Then Exit Do
        mPos = mPos + 1
    Loop
    name = Mid$(mSrc, start, mPos - start)
    If LCase$(name) = "rem" Then
        If Not AtStatementStart() Then LexError "Rem must start a statement (a colon goes before it)"
        SkipComment
        Exit Sub
    End If
    If LCase$(name) = "endif" And Not mCapture Then
        If AtStatementStart() Then
            Emit TK_IDENT, "End", ""
            Emit TK_IDENT, "If", ""
            Exit Sub
        End If
    End If
    If mPos <= mLen Then
        c = Mid$(mSrc, mPos, 1)
        If InStr(1, "%&^!#@$", c) > 0 Then
            ' a type character belongs to the name unless it starts something else (x& is a Long,
            ' but "a &b" has a space)
            If Not (c = "&" And mPos < mLen And InStr(1, "HhOo", Mid$(mSrc, mPos + 1, 1)) > 0) Then
                If Not (c = "!" And mPos < mLen And (IsLetter(Mid$(mSrc, mPos + 1, 1)) Or Mid$(mSrc, mPos + 1, 1) = "[")) Then
                    If c = "^" Then
                        If PowerNext(c) Then If Not DeclaredLongLong(name) Then c = ""
                    End If
                    suffix = c
                    mPos = mPos + Len(c)
                End If
            End If
        End If
    End If
    Emit TK_IDENT, name, suffix
End Sub

' A statement starts here: after a line break, a colon, a line number, Then or Else.
Private Function AtStatementStart() As Boolean
    Dim k As Long, w As String
    k = mModule.TokCount - 1
    If mAtLineStart Or mSkip Or mCapture Or k < 0 Then AtStatementStart = True: Exit Function
    Select Case mModule.TokKind(k)
    Case TK_NEWLINE, TK_COLON, TK_LINENUMBER: AtStatementStart = True
    Case TK_IDENT
        w = mModule.TokLow(k)
        AtStatementStart = (w = "then" Or w = "else")
    End Select
End Function

' Name, before a ^( at mPos, has the ^ as its type character: it is being declared here, or somewhere in this module
' (Function Size^(...), Dim a^(...)). Otherwise n^(2) is a power.
Private Function DeclaredLongLong(ByVal Name As String) As Boolean
    Dim k As Long, w As String
    If mCapture Or mSkip Or Mid$(mSrc, mPos + 1, 1) <> "(" Then Exit Function
    k = mModule.TokCount - 1
    If k >= 0 Then
        w = " " & mModule.TokLow(k) & " "
        If InStr(DECLARES, w) > 0 Then DeclaredLongLong = True: mLongNames = mLongNames & LCase$(Name) & " ": Exit Function
        If w = " , " Or w = " ( " Then
            Do While k >= 0
                If mModule.TokKind(k) = TK_NEWLINE Or mModule.TokKind(k) = TK_COLON Then Exit Do
                k = k - 1
            Loop
            If InStr(DECLARES & "declare friend sub property ", " " & mModule.TokLow(k + 1) & " ") > 0 Then DeclaredLongLong = True: mLongNames = mLongNames & LCase$(Name) & " ": Exit Function
        End If
    End If
    If InStr(mLongNames, " " & LCase$(Name) & " ") > 0 Then DeclaredLongLong = True: Exit Function
    If mLowSrc = "" Then mLowSrc = LCase$(mSrc)
    w = LCase$(Name) & "^("
    DeclaredLongLong = InStr(mLowSrc, "function " & w) > 0 Or InStr(mLowSrc, "get " & w) > 0 Or InStr(mLowSrc, "dim " & w) > 0 _
        Or InStr(mLowSrc, "private " & w) > 0 Or InStr(mLowSrc, "public " & w) > 0 Or InStr(mLowSrc, "static " & w) > 0
End Function

' The operator Op (. or !), with the suffix "lead" when nothing it could belong to is right before it.
Private Sub EmitLead(ByVal Op As String)
    Dim before As String, sfx As String
    sfx = "lead"
    If mPos > 1 Then
        before = Mid$(mSrc, mPos - 1, 1)
        If InStr(LEAD_NOT, before) > 0 Or IsLetter(before) Or IsDigit(before) Then sfx = ""
    End If
    Emit TK_OP, Op, sfx
    mPos = mPos + 1
End Sub

Private Sub ReadBracketIdent()
    Dim start As Long
    mPos = mPos + 1
    start = mPos
    Do While mPos <= mLen
        If Mid$(mSrc, mPos, 1) = "]" Then Exit Do
        If Mid$(mSrc, mPos, 1) = vbCr Or Mid$(mSrc, mPos, 1) = vbLf Then Exit Do
        mPos = mPos + 1
    Loop
    If mPos > mLen Or Mid$(mSrc, mPos, 1) <> "]" Then
        LexError "a [name] has no closing ]"
    End If
    Emit TK_IDENT, Mid$(mSrc, start, mPos - start), ""
    If Not mCapture Then mModule.MarkBracket
    If mPos <= mLen Then mPos = mPos + 1
End Sub

Private Function IsDigit(ByVal c As String) As Boolean
    IsDigit = (c >= "0" And c <= "9")
End Function

Private Function IsLetter(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    IsLetter = (c >= "A" And c <= "Z") Or (c >= "a" And c <= "z") Or AscW(c) > 127
End Function
