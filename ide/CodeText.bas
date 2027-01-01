Attribute VB_Name = "CodeText"
' A line of source text in pieces: for the colours of the editor and for tidying (ide/DESIGN.md "The editor").
Option Explicit

Public CutShown As String                 ' the last text that was cut or copied, and the same with the hidden Attribute lines
Public CutWhole As String

Public Const PC_NAME As Long = 1
Public Const PC_WORD As Long = 2          ' a word of the language
Public Const PC_NUMBER As Long = 3
Public Const PC_STRING As Long = 4
Public Const PC_COMMENT As Long = 5
Public Const PC_SIGN As Long = 6
Public Const PC_DATE As Long = 7

Public Type Piece
    Kind As Long
    At As Long            ' from 1
    Size As Long
End Type

' (with a blank at both ends of each)
Private Const WORDS_1 As String = " Any And As Boolean ByRef Byte ByVal Call Case Const Currency Date Declare Dim Do Double Each Else ElseIf Empty End EndIf Enum Eqv Erase Event Exit False For Friend Function Get Global GoSub GoTo If Imp Implements In Integer Is Let Like Long Long128 LongLong LongPtr Loop LSet Me Mod New Next Not Nothing Null "
Private Const WORDS_2 As String = "On Option Optional Or ParamArray Preserve Private Property Public RaiseEvent ReDim Resume Return RSet Select Set Single Static Stop String Sub Then To True Type TypeOf Until Variant Wend While With WithEvents Xor CallNew SyncLock PerThread Asm AddressOf "
' words of the language only at the start of a statement
Private Const FIRST_WORDS As String = " Attribute Open Close Print Input Line Write Name Put Seek Lock Unlock Error DefBool DefByte DefInt DefLng DefLngLng DefLngPtr DefCur DefSng DefDbl DefDec DefDate DefStr DefObj DefVar "
' and after such a start
Private Const OPTION_WORDS As String = " Explicit Base Compare Text Binary Module Console "
Private Const DECLARE_WORDS As String = " Lib Alias Unicode "
Private Const OPEN_WORDS As String = " Input Output Append Random Binary Access Read Write Lock Shared Len "
Private Const FOR_WORDS As String = " Step "
Private mWords As String
Private mLow As String

Private Sub Ready()
    If mWords = "" Then mWords = WORDS_1 & WORDS_2: mLow = LCase$(mWords)
End Sub

Public Function IsNameStart(ByVal Code As Long) As Boolean
    IsNameStart = (Code >= 97 And Code <= 122) Or (Code >= 65 And Code <= 90) Or Code > 127 Or Code < 0
End Function

Public Function IsNameChar(ByVal Code As Long) As Boolean
    IsNameChar = (Code >= 97 And Code <= 122) Or (Code >= 65 And Code <= 90) Or (Code >= 48 And Code <= 57) Or Code = 95 Or Code > 127 Or Code < 0
End Function

' The word as the language writes it, "" when it is none of its words here. First: the first word of the statement, in small letters.
Private Function WordOf(ByVal Low As String, ByVal First As String, ByVal IsFirst As Boolean) As String
    Dim p As Long
    Ready
    p = InStr(mLow, " " & Low & " ")
    If p > 0 Then WordOf = Mid$(mWords, p + 1, Len(Low)): Exit Function
    If IsFirst Then WordOf = InList(FIRST_WORDS, Low): Exit Function       ' (Pieces has seen that it is no variable of that name)
    Select Case First
    Case "option": WordOf = InList(OPTION_WORDS, Low)
    Case "declare": WordOf = InList(DECLARE_WORDS, Low)
    Case "open": WordOf = InList(OPEN_WORDS, Low)
    Case "for": WordOf = InList(FOR_WORDS, Low)
    Case "on": If Low = "error" Then WordOf = "Error"
    Case "line": If Low = "input" Then WordOf = "Input"
    End Select
End Function

Private Function InList(ByVal List As String, ByVal Low As String) As String
    Dim p As Long
    p = InStr(LCase$(List), " " & Low & " ")
    If p > 0 Then InList = Mid$(List, p + 1, Len(Low))
End Function

' The pieces of a line, without the blanks between them. Carried: the line goes on with the comment of the line before.
Public Function Pieces(ByVal Text As String, ByRef List() As Piece, Optional ByVal Carried As Boolean) As Long
    Dim i As Long, n As Long, c As Long, start As Long, stopAt As Long, low As String, first As String, isFirst As Boolean, after As Long, count As Long, prior As String, naming As Boolean
    ReDim List(0 To 31)
    n = Len(Text)
    If Carried Then
        If n > 0 Then AddPiece List, count, PC_COMMENT, 1, n
        Pieces = count
        Exit Function
    End If
    i = 1
    isFirst = True
    Do While i <= n
        c = AscW(Mid$(Text, i, 1))
        start = i
        If c = 32 Or c = 9 Then
            i = i + 1
        ElseIf c = 39 Then
            AddPiece List, count, PC_COMMENT, i, n - i + 1
            Exit Do
        ElseIf c = 34 Then
            i = i + 1
            Do While i <= n
                If Mid$(Text, i, 1) = """" Then
                    If Mid$(Text, i + 1, 1) = """" Then i = i + 2 Else i = i + 1: Exit Do
                Else
                    i = i + 1
                End If
            Loop
            AddPiece List, count, PC_STRING, start, i - start
            isFirst = False
        ElseIf IsNameStart(c) Then
            Do While i <= n
                If Not IsNameChar(AscW(Mid$(Text, i, 1))) Then Exit Do
                i = i + 1
            Loop
            low = LCase$(Mid$(Text, start, i - start))
            If after <> 46 And after <> 33 And low = "rem" And isFirst Then
                AddPiece List, count, PC_COMMENT, start, n - start + 1
                Exit Do
            End If
            If after = 46 Or after = 33 Or naming Or (low = "any" And prior <> "as") Then
                stopAt = TakeSuffix(Text, i, n)
                AddPiece List, count, PC_NAME, start, stopAt - start
                i = stopAt
            ElseIf isFirst And IsValueStart(Text, i) And InList(FIRST_WORDS, low) <> "" Then
                AddPiece List, count, PC_NAME, start, i - start          ' name = 1
            ElseIf WordOf(low, first, isFirst) <> "" And Not (isFirst And Mid$(Text, i, 1) = ":" And Mid$(Text, i + 1, 1) <> "=" And count = 0 And IsLabelWord(low)) Then
                ' (Mid$ and Date$ are no words)
                stopAt = TakeSuffix(Text, i, n)
                AddPiece List, count, IIf(stopAt > i, PC_NAME, PC_WORD), start, stopAt - start
                i = stopAt
            Else
                stopAt = TakeSuffix(Text, i, n)
                AddPiece List, count, PC_NAME, start, stopAt - start
                i = stopAt
            End If
            If isFirst Then first = low: isFirst = (low = "public" Or low = "private" Or low = "friend" Or low = "global" Or low = "else" Or low = "then")
            If low = "declare" Then first = low
            naming = Not naming And (low = "sub" Or low = "function" Or low = "event" Or ((low = "get" Or low = "let" Or low = "set") And prior = "property")) And prior <> "end" And prior <> "exit"
            prior = low
            If low = "then" Or low = "else" Then isFirst = True
        ElseIf c = 91 Then
            Do While i <= n
                If Mid$(Text, i, 1) = "]" Then i = i + 1: Exit Do
                i = i + 1
            Loop
            AddPiece List, count, PC_NAME, start, i - start
            isFirst = False
        ElseIf (c >= 48 And c <= 57) Or (c = 46 And IsDigitAt(Text, i + 1)) Then
            i = NumberEnd(Text, i, n)
            AddPiece List, count, PC_NUMBER, start, i - start
        ElseIf c = 38 And (IsBased(Text, i) Or IsOctal(Text, i, List, count)) Then
            i = i + 2
            Do While i <= n
                If InStr("0123456789abcdefABCDEF", Mid$(Text, i, 1)) = 0 Then Exit Do
                i = i + 1
            Loop
            If IsLongSign(Text, i) Then i = i + 1 Else i = TakeSuffix(Text, i, n)
            AddPiece List, count, PC_NUMBER, start, i - start
            isFirst = False
        ElseIf c = 35 And DateEnd(Text, i) > 0 And after <> 35 Then
            i = DateEnd(Text, i) + 1
            AddPiece List, count, PC_DATE, start, i - start
            isFirst = False
        ElseIf c = 35 And count = 0 And IsNameStart(CodeAt(Text, i + 1)) Then
            ' #If, #Const
            i = i + 1
            Do While i <= n
                If Not IsNameChar(AscW(Mid$(Text, i, 1))) Then Exit Do
                i = i + 1
            Loop
            AddPiece List, count, PC_WORD, start, i - start
            isFirst = False
        Else
            i = i + 1
            If i <= n Then
                Select Case Mid$(Text, start, 2)
                Case "<=", ">=", "<>", ":=", "=<", "=>", "><": i = i + 1
                End Select
            End If
            AddPiece List, count, PC_SIGN, start, i - start
            isFirst = (c = 58 And i - start = 1)
        End If
        If c <> 32 And c <> 9 Then after = IIf(i - start = 1, c, 0) Else after = 32
    Loop
    Pieces = count
End Function

' The word that ends before I is given a value or is an object: = or a dot follows.
Private Function IsValueStart(ByVal Text As String, ByVal I As Long) As Boolean
    If CodeAt(Text, I) = 46 Then IsValueStart = True: Exit Function
    Do While CodeAt(Text, I) = 32
        I = I + 1
    Loop
    IsValueStart = (CodeAt(Text, I) = 61)
End Function

' What ends with piece K and hangs together with dots: a.b(1).c when that is c.
Public Function ChainTo(ByVal Text As String, ByRef List() As Piece, ByVal K As Long) As String
    Dim a As Long, depth As Long, s As String
    a = K
    If Mid$(Text, List(a).At, List(a).Size) = ")" Then a = OpenBracket(Text, List, a)
    Do While a > 0
        s = Mid$(Text, List(a - 1).At, List(a - 1).Size)
        If s <> "." And s <> "!" Then Exit Do
        If a = 1 Then a = 0: Exit Do
        If List(a - 2).At + List(a - 2).Size < List(a - 1).At Or List(a - 2).Kind = PC_SIGN And Mid$(Text, List(a - 2).At, 1) <> ")" Then a = a - 1: Exit Do        ' ( .Name of a With)
        a = a - 2
        If Mid$(Text, List(a).At, List(a).Size) = ")" Then a = OpenBracket(Text, List, a)
    Loop
    ChainTo = Mid$(Text, List(a).At, List(K).At + List(K).Size - List(a).At)
End Function

' The name before the bracket that the one at K closes.
Private Function OpenBracket(ByVal Text As String, ByRef List() As Piece, ByVal K As Long) As Long
    Dim depth As Long, s As String
    depth = 1
    Do While K > 0 And depth > 0
        K = K - 1
        s = Mid$(Text, List(K).At, List(K).Size)
        If s = ")" Then depth = depth + 1 Else If s = "(" Then depth = depth - 1
    Loop
    If K > 0 Then If List(K - 1).Kind = PC_NAME Or List(K - 1).Kind = PC_WORD Then K = K - 1
    OpenBracket = K
End Function

' Such a word before a colon is a label.
Private Function IsLabelWord(ByVal Low As String) As Boolean
    IsLabelWord = InStr(" else loop next wend return stop end resume beep ", " " & Low & " ") = 0
End Function

Private Sub AddPiece(ByRef List() As Piece, ByRef Count As Long, ByVal Kind As Long, ByVal At As Long, ByVal Size As Long)
    If Count > UBound(List) Then ReDim Preserve List(0 To 2 * Count)
    List(Count).Kind = Kind
    List(Count).At = At
    List(Count).Size = Size
    Count = Count + 1
End Sub

' Past a type character that belongs to the name or number before I.
Private Function TakeSuffix(ByVal Text As String, ByVal I As Long, ByVal N As Long) As Long
    TakeSuffix = I
    If I > N Then Exit Function
    If IsLongSign(Text, I) Then TakeSuffix = I + 1: Exit Function
    If InStr("%&!#@$", Mid$(Text, I, 1)) = 0 Then Exit Function
    If I < N Then
        If Mid$(Text, I, 2) = "&&" And CodeAt(Text, I + 2) <> 34 And Not IsNameChar(CodeAt(Text, I + 2)) Then TakeSuffix = I + 2: Exit Function
        If IsNameChar(CodeAt(Text, I + 1)) Or Mid$(Text, I + 1, 1) = """" Or Mid$(Text, I + 1, 1) = "[" Then Exit Function
    End If
    TakeSuffix = I + 1
End Function

' The code of the letter at I, 0 past the end.
Private Function CodeAt(ByVal Text As String, ByVal I As Long) As Long
    If I <= Len(Text) Then CodeAt = AscW(Mid$(Text, I, 1))
End Function

Private Function IsDigitAt(ByVal Text As String, ByVal I As Long) As Boolean
    IsDigitAt = Mid$(Text, I, 1) >= "0" And Mid$(Text, I, 1) <= "9" And I <= Len(Text)
End Function

' &17: a number in base 8, where a value is wanted.
Private Function IsOctal(ByVal Text As String, ByVal I As Long, ByRef List() As Piece, ByVal Count As Long) As Boolean
    If CodeAt(Text, I + 1) < 48 Or CodeAt(Text, I + 1) > 55 Then Exit Function
    Dim k As Long
    If Count = 0 Then IsOctal = True: Exit Function
    With List(Count - 1)
        Select Case .Kind
        Case PC_SIGN: IsOctal = (Mid$(Text, .At, .Size) <> ")")
        Case PC_WORD: IsOctal = True
        Case PC_NAME                      ' after the name of a statement:  Show &17
            If .At + .Size = I Then Exit Function
            For k = Count - 2 To 0 Step -1
                If List(k).Kind = PC_WORD Or Mid$(Text, List(k).At, List(k).Size) = ":" Then Exit For
                If List(k).Kind <> PC_NAME And Mid$(Text, List(k).At, List(k).Size) <> "." Then Exit Function
            Next
            IsOctal = True
        End Select
    End With
End Function

Private Function IsBased(ByVal Text As String, ByVal I As Long) As Boolean
    Select Case LCase$(Mid$(Text, I + 1, 1))
    Case "h": IsBased = InStr("0123456789abcdef", LCase$(Mid$(Text & " ", I + 2, 1))) > 0
    Case "o": IsBased = InStr("01234567", Mid$(Text & " ", I + 2, 1)) > 0
    End Select
End Function

Private Function NumberEnd(ByVal Text As String, ByVal I As Long, ByVal N As Long) As Long
    Dim dot As Boolean, c As String
    Do While I <= N
        c = Mid$(Text, I, 1)
        If c >= "0" And c <= "9" Then
            I = I + 1
        ElseIf c = "." And Not dot Then
            dot = True: I = I + 1
        ElseIf LCase$(c) = "e" Or LCase$(c) = "d" Then
            If IsDigitAt(Text, I + 1) Then
                I = I + 2
            ElseIf (Mid$(Text, I + 1, 1) = "+" Or Mid$(Text, I + 1, 1) = "-") And IsDigitAt(Text, I + 2) Then
                I = I + 3
            Else
                Exit Do
            End If
            Do While IsDigitAt(Text, I)
                I = I + 1
            Loop
            Exit Do
        Else
            Exit Do
        End If
    Loop
    If IsLongSign(Text, I) Then NumberEnd = I + 1 Else NumberEnd = TakeSuffix(Text, I, N)
End Function

' A ^ that makes the number before it a LongLong, and is no power: nothing that has a value follows at once.
Private Function IsLongSign(ByVal Text As String, ByVal I As Long) As Boolean
    If CodeAt(Text, I) <> 94 Then Exit Function
    Dim q As Long
    If I = Len(Text) Then IsLongSign = True: Exit Function
    If InStr(" ,):;=+*/\<>", Mid$(Text, I + 1, 1)) = 0 Then Exit Function
    I = I + 1
    Do While CodeAt(Text, I) = 32
        I = I + 1
    Loop
    If IsNameStart(CodeAt(Text, I)) Then
        q = I
        Do While IsNameChar(CodeAt(Text, I))
            I = I + 1
        Loop
        IsLongSign = InStr(" and or xor eqv imp mod is like then to step as else goto gosub ", " " & LCase$(Mid$(Text, q, I - q)) & " ") > 0
    Else
        IsLongSign = InStr("0123456789(.""[#", Chr$(CodeAt(Text, I) And 127)) = 0
    End If
End Function

' Where the date that begins at I ends, or 0: #1/2/2000#, #10:30 PM#.
Private Function DateEnd(ByVal Text As String, ByVal I As Long) As Long
    Dim q As Long, inside As String
    q = InStr(I + 1, Text, "#")
    If q < I + 4 Then Exit Function
    inside = Mid$(Text, I + 1, q - I - 1)
    If inside Like "*[!0-9A-Za-z:/. -]*" Then Exit Function
    If Not (inside Like "*#*") Then Exit Function
    If InStr(inside, "/") + InStr(inside, ":") + InStr(inside, "-") = 0 Then Exit Function
    If Left$(inside, 1) = " " Then Exit Function
    DateEnd = q
End Function

' ---------------------------------------------------------------- tidying

' The line as VB6 writes it when the cursor leaves it. Names: how the names are written that are known. GoesOnHere: a statement of the line before
' goes on in it (its blanks stay).
Public Function TidyLine(ByVal Text As String, ByVal Names As NameBook, Optional ByVal Carried As Boolean, Optional ByVal GoesOnHere As Boolean) As String
    Dim p() As Piece, n As Long, k As Long, out As String, t As String, before As String, gap As Long, need As Long
    Dim wasKind As Long, unary As Boolean, first As String, low As String, statement As Long, proper As String
    Dim head As Boolean, depth As Long, called As Boolean, lineSign As Boolean, follows As Long
    n = Pieces(Text, p, Carried)
    If n = 0 Then
        If Trim$(Text) = "" Then TidyLine = "" Else TidyLine = Text
        Exit Function
    End If
    If p(0).Kind = PC_COMMENT Then TidyLine = RTrim$(Text): Exit Function
    out = Left$(Text, p(0).At - 1)
    For k = 0 To n - 1
        t = Mid$(Text, p(k).At, p(k).Size)
        low = LCase$(t)
        If statement = 0 Then first = low: head = (p(k).Kind = PC_NAME Or t = "."): depth = 0
        follows = 0
        If k < n - 1 Then follows = p(k + 1).At - p(k).At - p(k).Size
        Select Case p(k).Kind
        Case PC_WORD
            If Left$(t, 1) = "#" Then
                t = "#" & DirectiveWord(Mid$(low, 2))
            Else
                proper = WordOf(low, IIf(InStr(" " & LCase$(Left$(Text, p(k).At)), " declare ") > 0, "declare", first), statement = 0 Or wasKind = PC_WORD)
                If proper <> "" Then t = proper
            End If
        Case PC_NAME
            If Not Names Is Nothing And Left$(t, 1) <> "[" Then If before = "." Or before = "!" Then t = Names.ProperMember(t) Else t = Names.Proper(t)
        Case PC_NUMBER
            If Left$(t, 1) = "&" Then t = UCase$(t)
        Case PC_SIGN
            If t = "?" And statement = 0 Then t = "Print": p(k).Kind = PC_WORD
        Case PC_COMMENT
            t = RTrim$(t)
        End Select
        If k > 0 Then
            gap = p(k).At - p(k - 1).At - p(k - 1).Size
            need = GapOf(before, wasKind, unary, t, p(k).Kind, gap, statement)
            If head And depth = 0 And gap > 0 Then
                ' the arguments of a call without brackets:  Foo -1   Foo (a) + b   Foo , b
                If t = "(" Or t = "," Then need = 1
                If (t = "-" Or t = "+") And follows = 0 And wasKind = PC_NAME Then called = True
            End If
            If t = "-" And before = ")" And gap = 0 And follows = 0 And k < n - 1 Then
                If Mid$(Text, p(k + 1).At, 1) = "(" And InStr(1, out, "Line", vbTextCompare) > 0 Then need = 0: lineSign = True
            End If
            If (t = "^" Or before = "^") And gap = 0 Then
                ' (a^(1) may be an element of a LongLong array)
                If Mid$(Text, p(k).At + p(k).Size, 1) = "(" Or t = "(" Then need = 0
            End If
            If gap > 1 And need = 1 And (t = "As" Or p(k).Kind = PC_COMMENT) Then need = gap
            If GoesOnHere Then need = gap
            out = out & Space$(need)
        End If
        out = out & t
        ' a sign before a value has no blank after it
        unary = False
        If p(k).Kind = PC_SIGN And (t = "-" Or t = "+") Then
            If k = 0 Then
                unary = True
            ElseIf wasKind = PC_SIGN Then
                unary = (before <> ")" And before <> "]")
            ElseIf wasKind = PC_WORD Then
                unary = (before <> "Me" And before <> "True" And before <> "False" And before <> "Nothing" And before <> "Null" And before <> "Empty" And before <> "Date")
            End If
        End If
        If called Or lineSign Then unary = True: called = False: lineSign = False
        If p(k).Kind = PC_SIGN Then
            If t = "(" Then
                depth = depth + 1
            ElseIf t = ")" Then
                depth = depth - 1
            ElseIf depth = 0 And t <> "." And t <> "!" Then
                head = False
            End If
        ElseIf depth = 0 And k > 0 Then
            If p(k).Kind <> PC_NAME Or (statement > 0 And before <> "." And before <> "!") Then head = False
        End If
        before = t
        wasKind = p(k).Kind
        statement = statement + 1
        If t = ":" Or t = "Then" Or t = "Else" Then statement = 0
    Next
    TidyLine = out
End Function

Private Function DirectiveWord(ByVal Low As String) As String
    Select Case Low
    Case "if": DirectiveWord = "If"
    Case "else": DirectiveWord = "Else"
    Case "elseif": DirectiveWord = "ElseIf"
    Case "end": DirectiveWord = "End"
    Case "const": DirectiveWord = "Const"
    Case "endif": DirectiveWord = "EndIf"
    Case "set": DirectiveWord = "Set"
    Case Else: DirectiveWord = Low
    End Select
End Function

' How many blanks belong between Before and T.
Private Function GapOf(ByVal Before As String, ByVal BeforeKind As Long, ByVal Unary As Boolean, ByVal T As String, ByVal Kind As Long, ByVal Gap As Long, ByVal Statement As Long) As Long
    Dim keep As Long
    keep = IIf(Gap > 0, 1, 0)
    If Kind = PC_COMMENT Then GapOf = Gap: Exit Function
    If Unary Then Exit Function
    If T = ")" Then Exit Function
    If BeforeKind = PC_SIGN Then
        Select Case Before
        Case "(", ".", "!", "#", "{", ":="
            If Before = "#" Or Before = "!" Then GapOf = keep
            Exit Function
        Case ",", ":", ";"
            If Kind = PC_SIGN And (T = "," Or T = ")" Or T = ";" Or T = ":") Then GapOf = keep Else GapOf = 1
            Exit Function
        Case ")"
        Case Else
            GapOf = 1
            Exit Function
        End Select
    End If
    If Kind = PC_SIGN Then
        Select Case T
        Case ",", ")", ";", ":=": Exit Function
        Case ":": Exit Function
        Case "(": If BeforeKind = PC_STRING Then GapOf = 1 Else If BeforeKind = PC_WORD Then GapOf = IIf(IsTypeWord(Before), keep, 1) Else GapOf = IIf(Statement <= 1, keep, 0)
        Case ".", "!", "#", "}": GapOf = keep
        Case Else: GapOf = 1
        End Select
        Exit Function
    End If
    If Before = ")" Then GapOf = 1: Exit Function
    GapOf = 1
End Function

' Date() and the like: a bracket may follow at once.
Private Function IsTypeWord(ByVal Word As String) As Boolean
    IsTypeWord = InStr(" Date String Get Let Set Input Print Any Me New Boolean Byte Integer Long Single Double Currency Variant Preserve PerThread LongLong LongPtr Sub Function Line Write ", " " & Word & " ") > 0
End Function

' ---------------------------------------------------------------- what a line is

' The first words of a line in small letters, with one blank between them and "public", "private", "friend", "static" and "global" left out.
Public Function StartWords(ByVal Text As String, ByVal HowMany As Long) As String
    Dim p() As Piece, n As Long, k As Long, low As String
    n = Pieces(Text, p)
    For k = 0 To n - 1
        If p(k).Kind <> PC_NAME And p(k).Kind <> PC_WORD Then Exit For
        low = LCase$(Mid$(Text, p(k).At, p(k).Size))
        If low <> "public" And low <> "private" And low <> "friend" And low <> "static" And low <> "global" Then
            StartWords = StartWords & IIf(StartWords = "", "", " ") & low
            HowMany = HowMany - 1
            If HowMany = 0 Then Exit Function
        End If
    Next
End Function

' A line with those that it goes on in, on one line; Past: the last of them. Kept: of the text that the program has.
Public Function Joined(ByVal Buffer As TextBuffer, ByVal L As Long, ByVal Kept As Boolean, ByRef Past As Long) As String
    Dim n As Long
    n = IIf(Kept, Buffer.KeptCount, Buffer.Count)
    If Kept Then Joined = Buffer.KeptItem(L) Else Joined = Buffer.Item(L)
    Past = L
    Do While GoesOn(Joined) And Past < n - 1
        Past = Past + 1
        Joined = RTrim$(Joined)
        Joined = Left$(Joined, Len(Joined) - 1)
        If Kept Then Joined = Joined & Trim$(Buffer.KeptItem(Past)) Else Joined = Joined & Trim$(Buffer.Item(Past))
    Loop
End Function

' The line begins a procedure: its kind in small letters (sub, function, property get ...), and its name.
Public Function ProcStart(ByVal Text As String, Optional ByRef Name As String) As String
    Dim low As String, w() As String
    low = LCase$(Text)
    If InStr(low, "sub") = 0 And InStr(low, "function") = 0 And InStr(low, "property") = 0 Then Exit Function
    w = Split(StartWords(Text, 3) & "   ", " ")
    Select Case w(0)
    Case "sub", "function": ProcStart = w(0): Name = NameIn(Text, w(1))
    Case "property": If w(1) = "get" Or w(1) = "let" Or w(1) = "set" Then ProcStart = w(0) & " " & w(1): Name = NameIn(Text, w(2))
    End Select
    If Name = "" Then ProcStart = ""
End Function

' Attribute Name.Something = Value, which the editor does not show (TextBuffer): Name, or "" for another line. At: where Name begins.
Public Function NoteName(ByVal Text As String, Optional ByRef At As Long) As String
    Dim p As Long, a As Long
    If InStr(1, Text, "attribute ", vbTextCompare) = 0 Then Exit Function
    a = Len(Text) - Len(LTrim$(Text)) + 1
    If LCase$(Mid$(Text, a, 10)) <> "attribute " Then Exit Function
    a = a + 10
    Do While Mid$(Text, a, 1) = " "
        a = a + 1
    Loop
    p = InStr(a, Text, ".")
    If p <= a Then Exit Function
    If InStr(p, Text, "=") = 0 Or InStr(Mid$(Text, a, p - a), " ") > 0 Then Exit Function
    At = a
    NoteName = Mid$(Text, a, p - a)
End Function

' The only member that a statement declares: a procedure, an event or one variable; "" for none or several.
Public Function MemberIn(ByVal Text As String) As String
    Dim p() As Piece, n As Long, k As Long, w As String, depth As Long, nm As String
    If ProcStart(Text, nm) <> "" Then MemberIn = nm: Exit Function
    If InStr(1, Text, "event", vbTextCompare) = 0 And InStr(1, Text, "public", vbTextCompare) = 0 Then Exit Function
    n = Pieces(Text, p)
    If n < 2 Then Exit Function
    w = LCase$(Mid$(Text, p(0).At, p(0).Size))
    If w = "public" Then
        w = LCase$(Mid$(Text, p(1).At, p(1).Size))
        k = 1
        If w = "event" Or w = "withevents" Or w = "perthread" Then k = 2
    ElseIf w = "event" Then
        k = 1
    Else
        Exit Function
    End If
    If k >= n Or InStr(" const enum type declare ", " " & w & " ") > 0 Then Exit Function
    nm = Mid$(Text, p(k).At, p(k).Size)
    If w <> "event" Then
        For k = k + 1 To n - 1
            w = Mid$(Text, p(k).At, p(k).Size)
            If w = "(" Then depth = depth + 1
            If w = ")" Then depth = depth - 1
            If w = "," And depth = 0 Then Exit Function
        Next
    End If
    If Len(nm) > 1 And InStr("%&!#@$", Right$(nm, 1)) > 0 Then nm = Left$(nm, Len(nm) - 1)
    MemberIn = nm
End Function

Private Function NameIn(ByVal Text As String, ByVal Low As String) As String
    Dim p() As Piece, n As Long, k As Long
    If Low = "" Then Exit Function
    n = Pieces(Text, p)
    For k = n - 1 To 0 Step -1
        If LCase$(Mid$(Text, p(k).At, p(k).Size)) = Low Then NameIn = Mid$(Text, p(k).At, p(k).Size)
    Next
    If Len(NameIn) > 1 And InStr("%&!#@$", Right$(NameIn, 1)) > 0 Then NameIn = Left$(NameIn, Len(NameIn) - 1)
End Function

Public Function IsProcEnd(ByVal Text As String) As Boolean
    Dim s As String
    If InStr(1, Text, "end ", vbTextCompare) = 0 Then Exit Function
    s = StartWords(Text, 2)
    IsProcEnd = (s = "end sub" Or s = "end function" Or s = "end property")
End Function

' The line goes on in the next one: a blank and _ at its end.
Public Function GoesOn(ByVal Text As String) As Boolean
    If Right$(Text, 2) = " _" Or Text = "_" Or Right$(Text, 2) = vbTab & "_" Then GoesOn = True
End Function

' The line ends in a comment (which goes on when the line does).
Public Function EndsInComment(ByVal Text As String) As Boolean
    Dim p() As Piece, n As Long
    If InStr(Text, "'") = 0 And InStr(1, Text, "rem", vbTextCompare) = 0 Then Exit Function
    n = Pieces(Text, p)
    If n > 0 Then EndsInComment = (p(n - 1).Kind = PC_COMMENT)
End Function

' The lines differ in the capitals of names and words only.
Public Function IsSameCode(ByVal A As String, ByVal B As String) As Boolean
    Dim p() As Piece, n As Long, k As Long
    If Len(A) <> Len(B) Then Exit Function
    If LCase$(A) <> LCase$(B) Then Exit Function
    If InStr(A, """") > 0 Then
        n = Pieces(A, p)
        For k = 0 To n - 1
            If p(k).Kind = PC_STRING Then If Mid$(A, p(k).At, p(k).Size) <> Mid$(B, p(k).At, p(k).Size) Then Exit Function
        Next
    End If
    IsSameCode = True
End Function

' The words of the language, for the list of all names.
Public Function LanguageWords() As String
    Ready
    LanguageWords = mWords & "Error Input Line Name Open Close Print Write Get Put Seek Lock Unlock "
End Function

' Which call the cursor is in at the end of Text (a line up to the cursor): what is called, and in Which the number of the argument from 0. "" for none.
Public Function CallAt(ByVal Text As String, ByRef Which As Long) As String
    Dim p() As Piece, n As Long, k As Long, s As String, from As Long, top As Long, who(0 To 63) As String, args(0 To 63) As Long, low As String, e As Long
    n = Pieces(Text, p)
    If n = 0 Then Exit Function
    If p(n - 1).Kind = PC_COMMENT Then Exit Function
    ' the statement that the cursor is in
    For k = 0 To n - 1
        low = LCase$(Mid$(Text, p(k).At, p(k).Size))
        If p(k).Kind = PC_SIGN And low = ":" Or p(k).Kind = PC_WORD And (low = "then" Or low = "else") Then from = k + 1
    Next
    If from >= n Then Exit Function
    ' a call without brackets: names with dots, then a blank
    k = from
    If LCase$(Mid$(Text, p(k).At, p(k).Size)) = "call" Then k = k + 1
    Do While k < n
        If p(k).Kind <> PC_NAME And Not (p(k).Kind = PC_WORD And LCase$(Mid$(Text, p(k).At, p(k).Size)) = "me") Then Exit Do
        e = k + 1
        If k + 2 >= n Then Exit Do
        If Mid$(Text, p(k + 1).At, p(k + 1).Size) <> "." Then Exit Do
        k = k + 2
    Loop
    If e > from Then
        s = ""
        If e < n Then s = Mid$(Text, p(e).At, p(e).Size)
        If s <> "=" And s <> "(" And s <> "." And Len(Text) >= p(e - 1).At + p(e - 1).Size Then who(0) = ChainTo(Text, p, e - 1)
    End If
    For k = IIf(e > from, e, from) To n - 1
        s = Mid$(Text, p(k).At, p(k).Size)
        If p(k).Kind = PC_SIGN Then
            If s = "(" Then
                If top < 63 Then top = top + 1
                who(top) = "": args(top) = 0
                If k > from Then If p(k - 1).Kind = PC_NAME Then who(top) = ChainTo(Text, p, k - 1)
            ElseIf s = ")" Then
                If top > 0 Then top = top - 1
            ElseIf s = "," Then
                args(top) = args(top) + 1
            End If
        End If
    Next
    CallAt = who(top)
    Which = args(top)
End Function

' What the name at line L, column C belongs to, with the dots before it; "" for none. C comes back as the name's first column.
Public Function ChainAt(ByVal Buffer As TextBuffer, ByVal L As Long, ByRef C As Long) As String
    Dim p() As Piece, n As Long, k As Long, t As String
    If L < 0 Or L >= Buffer.Count Then Exit Function
    t = Buffer.Item(L)
    n = Pieces(t, p)
    For k = 0 To n - 1
        If C + 1 >= p(k).At And C < p(k).At - 1 + p(k).Size Or (C = p(k).At - 1 + p(k).Size And p(k).Kind = PC_NAME) Then
            If p(k).Kind = PC_NAME Or LCase$(Mid$(t, p(k).At, p(k).Size)) = "me" Then ChainAt = ChainTo(t, p, k): C = p(k).At - 1: Exit Function
        End If
    Next
End Function
