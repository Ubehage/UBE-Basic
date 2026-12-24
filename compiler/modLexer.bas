Attribute VB_Name = "modLexer"
'Splits a unit's text into tokens: names, numbers, strings, symbols and line ends. Comments are
'skipped. Every character is checked, comments and strings included: invisible ones are refused. A line
'that ends in " _" goes on in the next one (line continuation), a comment too. The lines of conditional compilation
'(#If, #ElseIf, #Else, #End If, #Const) and the lines of a branch that is not compiled become no tokens: modConditional
'works them out here, before any parsing.
Option Explicit

'Fills the unit's tokens from its text. Stops at the first error, which it records in the unit.
Public Sub ScanTokens(Unit As SourceUnit)
  Dim Position As Long
  Dim Line As Long
  Dim LineStart As Long
  Dim AtLineStart As Boolean
  Dim Code As Long
  Dim Start As Long
  Dim TypeCode As Long
  Dim CharacterLength As Long
  Dim Conditional As ConditionalState

  Line = 1
  AtLineStart = True
  StartConditional Unit, Conditional
  Do While (Position < Unit.TextLength)
    Code = Unit.Text(Position)
    Start = Position
    If IsInvisible(Code) Then
      SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source.", Line, ((Position - LineStart) + 1)
      Exit Sub
    End If
    Select Case Code
      Case 32&, 9&
        Position = (Position + 1)
      Case 13&, 10&
        AddToken Unit, TOKEN_END_OF_LINE, Position, 1, Line, ((Position - LineStart) + 1)
        Position = (Position + 1)
        If (Code = 13&) And (Position < Unit.TextLength) Then
          If (Unit.Text(Position) = 10&) Then Position = (Position + 1)
        End If
        Line = (Line + 1)
        LineStart = Position
        AtLineStart = True
        'Asm alone on its line: the lines up to End Asm are instructions (T40).
        If IsAsmStart(Unit) Then
          If Not ScanAsmLines(Unit, Position, Line, LineStart) Then Exit Sub
        End If
      Case 39&  ' a comment: '
        If Not SkipComment(Unit, Position, Line, LineStart) Then Exit Sub
      Case 34&  ' a string: "
        If Not ScanString(Unit, Position, Line, LineStart) Then Exit Sub
        AtLineStart = False
      Case 48& To 57&
        If Not ScanNumber(Unit, Position, Line, LineStart) Then Exit Sub
        AtLineStart = False
      Case 38&  ' &: hex and octal numbers start with it
        If IsRadixStart(Unit, Position) Then
          If Not ScanNumber(Unit, Position, Line, LineStart) Then Exit Sub
        Else
          AddToken Unit, TOKEN_SYMBOL, Position, 1, Line, ((Position - LineStart) + 1)
          Position = (Position + 1)
        End If
        AtLineStart = False
      Case 95&  ' _: at the end of a line it continues the line
        If IsLineContinuation(Unit, Position) Then
          If Not SkipContinuation(Unit, Position, Line, LineStart) Then Exit Sub
        Else
          SetError Unit, "A name cannot start with _.", Line, ((Position - LineStart) + 1)
          Exit Sub
        End If
      Case 46&  ' .: a member's dot, or a number that starts with its point (.5)
        If IsFractionStart(Unit, Position) Then
          If Not ScanNumber(Unit, Position, Line, LineStart) Then Exit Sub
        Else
          'A dot that does not touch a name or ) before it starts a name inside a With block (.X): a hidden name
          'of no characters goes before it, which stands for the With's object or record, so .X.Y is read as
          'any name written with dots is.
          If IsDetachedDot(Unit, Position) Then AddToken Unit, TOKEN_NAME, Position, 0, Line, ((Position - LineStart) + 1)
          AddToken Unit, TOKEN_SYMBOL, Position, 1, Line, ((Position - LineStart) + 1)
          Position = (Position + 1)
        End If
        AtLineStart = False
      Case 40&, 41&, 42&, 43&, 44&, 45&, 47&, 58&, 59&, 60&, 61&, 62&, 92&, 94&  ' ( ) * + , - / : ; < = > \ ^
        AddToken Unit, TOKEN_SYMBOL, Position, 1, Line, ((Position - LineStart) + 1)
        Position = (Position + 1)
        AtLineStart = False
      Case 35&  ' #: a directive of conditional compilation at a line's start (#If), a date (#12/11/2026#), else a symbol
        If (AtLineStart And IsDirectiveAt(Unit, Position)) Then
          'It and the lines it leaves out become no tokens; Position ends on the end of the last line it read.
          If Not ConditionalLine(Unit, Conditional, Position, Line, LineStart) Then Exit Sub
        Else
          'A # alone or with another word at a line's start (VB6 does not take And as a shortcut: two Ifs).
          If AtLineStart Then
            If IsMistakenDirective(Unit, Position, Line, LineStart) Then Exit Sub
          End If
          If Not ScanDate(Unit, Position, Line, LineStart) Then Exit Sub
          AtLineStart = False
        End If
      Case 91&  ' [: a name in brackets ([Big Pear], [_First])
        If Not ScanBracketedName(Unit, Position, Line, LineStart) Then Exit Sub
        AtLineStart = False
      Case Else
        If IsNameStart(Code) Then
          Do While (Position < Unit.TextLength)
            If Not IsNamePart(Unit.Text(Position)) Then Exit Do
            If IsInvisible(Unit.Text(Position)) Then Exit Do
            Position = (Position + 1)
          Loop
          'A type character right after the name (A%, F$, Const F! = 0.5) gives its type; it is not part of the
          'name, and the token keeps it (TypeCharacter). $ is part of the name of UBE's string functions (Mid$).
          '&& is UBE's for a LongLong (A&&), as on numbers (5&&), where the name ends after it as after &.
          TypeCode = TYPE_NONE
          CharacterLength = 1
          If (Position < Unit.TextLength) Then
            If (Unit.Text(Position) = 36&) Then
              If IsDollarName(FoldName(CodePointsToText(Unit.Text, Start, (Position - Start)))) Then
                Position = (Position + 1)
              Else
                TypeCode = TYPE_STRING
              End If
            ElseIf IsLongLongAfterName(Unit, Position) Then
              TypeCode = TYPE_LONGLONG
              CharacterLength = 2
            ElseIf IsTypeCharacterAfterName(Unit, Position) Then
              TypeCode = TypeOfCharacter(Unit.Text(Position))
              If ((Unit.Text(Position) = 38&) And Not EndsNameAt(Unit, (Position + 1))) Then
                If IsKeyword(FoldName(CodePointsToText(Unit.Text, Start, (Position - Start)))) Then
                  'X And&HFF: on a keyword the & starts what follows, as before.
                  TypeCode = TYPE_NONE
                ElseIf StartsValueAt(Unit, (Position + 1)) Then
                  SetError Unit, CodePointsToText(Unit.Text, Start, (Position - Start)) & "& is " & CodePointsToText(Unit.Text, Start, (Position - Start)) & _
                    " with the type character & (a Long), so nothing can follow it directly; to join texts, write a space before &, " & _
                    "as in A & B (VB6: Syntax error).", Line, ((Position - LineStart) + 2)
                  Exit Sub
                End If
              End If
            End If
          End If
          AddToken Unit, TOKEN_NAME, Start, (Position - Start), Line, ((Start - LineStart) + 1)
          If TokenIs(Unit, Unit.TokenCount, "rem") Then
            'Rem starts a comment where a statement starts (VB6, measured 2026-12-24); anywhere else it is an error.
            If Not (AtLineStart Or IsRemPlace(Unit)) Then
              SetError Unit, "Rem starts a comment only where a statement starts: at a line's start, after a line number, a label, a colon or Else; " & _
                RemPlaceName(Unit) & ", write ' for a comment (VB6: Syntax error).", Line, ((Start - LineStart) + 1)
              Exit Sub
            End If
            Unit.TokenCount = (Unit.TokenCount - 1)
            If Not SkipComment(Unit, Position, Line, LineStart) Then Exit Sub
          Else
            AtLineStart = False
            If (TypeCode <> TYPE_NONE) Then
              'On a keyword VB6 takes it and ignores it (Dim% A, If% X Then, Len%("x"); measured 2026-12-15).
              If Not IsKeyword(FoldName(CodePointsToText(Unit.Text, Start, (Position - Start)))) Then Unit.Tokens(Unit.TokenCount).TypeCharacter = TypeCode
              Position = (Position + CharacterLength)
            End If
          End If
        Else
          SetError Unit, "The character " & CodePointsToText(Unit.Text, Position, 1) & " (" & CodePointName(Code) & ") cannot be used here.", Line, ((Position - LineStart) + 1)
          Exit Sub
        End If
    End Select
  Loop
  If (Unit.TokenCount > 0) Then
    If (Unit.Tokens(Unit.TokenCount).Kind <> TOKEN_END_OF_LINE) Then AddToken Unit, TOKEN_END_OF_LINE, Position, 0, Line, ((Position - LineStart) + 1)
  End If
  If IsAsmStart(Unit) Then
    'Asm on the file's last line.
    If Not ScanAsmLines(Unit, Position, Line, LineStart) Then Exit Sub
  End If
  If Not EndConditional(Unit, Conditional) Then Exit Sub
  AddToken Unit, TOKEN_END_OF_FILE, Position, 0, Line, ((Position - LineStart) + 1)
End Sub

'Tells whether the line just scanned starts with Asm, the start of an Asm block (T40): Asm alone, or with Uses or
'SaveAll after it (T44; the parser checks what follows), a comment maybe after it. Asm is a keyword, so no other
'statement starts with it. The line's end is the last token.
Private Function IsAsmStart(Unit As SourceUnit) As Boolean
  Dim Token As Long

  Token = (Unit.TokenCount - 1)
  If (Token < 1) Then Exit Function
  If (Unit.Tokens(Token + 1).Kind <> TOKEN_END_OF_LINE) Then Exit Function
  If (Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Then Exit Function
  'Back to the line's first token.
  Do While (Token > 1)
    If (Unit.Tokens(Token - 1).Kind = TOKEN_END_OF_LINE) Then Exit Do
    Token = (Token - 1)
  Loop
  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  If Unit.Tokens(Token).Bracketed Then Exit Function
  If (Unit.Tokens(Token).Length <> 3) Then Exit Function
  If (FoldName(CodePointsToText(Unit.Text, Unit.Tokens(Token).Start, 3)) <> "asm") Then Exit Function
  If (Token > 1) Then
    If (Unit.Tokens(Token - 1).Kind <> TOKEN_END_OF_LINE) Then Exit Function
  End If
  IsAsmStart = True
End Function

'Scans the lines of an Asm block (T40), Position at the start of the line after Asm, up to the line that holds
'End Asm, where it stops (Position at that line's start, which is scanned as any line). Each instruction line
'gives a TOKEN_ASM_LINE and the names in it (ScanAsmLine), each line its end. Returns False after an error.
Private Function ScanAsmLines(Unit As SourceUnit, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim AsmToken As Long

  AsmToken = (Unit.TokenCount - 1)
  Do
    If (Position >= Unit.TextLength) Then
      SetErrorAt Unit, AsmToken, "This Asm block has no End Asm; End Asm stands on a line of its own after the block's last instruction."
      Exit Function
    End If
    If IsAsmEnd(Unit, Position) Then Exit Do
    If Not ScanAsmLine(Unit, Position, Line, LineStart) Then Exit Function
    AddToken Unit, TOKEN_END_OF_LINE, Position, 1, Line, ((Position - LineStart) + 1)
    Position = PastLineEnd(Unit, Position)
    Line = (Line + 1)
    LineStart = Position
  Loop
  ScanAsmLines = True
End Function

'Tells whether the line that starts at Position is End Asm: the two words, spaces or tabs around and between them,
'maybe a comment after them.
Private Function IsAsmEnd(Unit As SourceUnit, ByVal Position As Long) As Boolean
  Dim Word As Long
  Dim Start As Long

  For Word = 1 To 2
    Do While (Position < Unit.TextLength)
      If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
      Position = (Position + 1)
    Loop
    Start = Position
    Do While (Position < Unit.TextLength)
      If Not IsNamePart(Unit.Text(Position)) Then Exit Do
      Position = (Position + 1)
    Loop
    If (Word = 1) Then
      If (FoldName(CodePointsToText(Unit.Text, Start, (Position - Start))) <> "end") Then Exit Function
      If (Position >= Unit.TextLength) Then Exit Function
      If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Function
    ElseIf (FoldName(CodePointsToText(Unit.Text, Start, (Position - Start))) <> "asm") Then
      Exit Function
    End If
  Next Word
  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
    Position = (Position + 1)
  Loop
  If (Position >= Unit.TextLength) Then
    IsAsmEnd = True
  Else
    Select Case Unit.Text(Position)
      Case 13&, 10&, 39&
        IsAsmEnd = True
    End Select
  End If
End Function

'Scans one line of an Asm block (T40) from Position to its end (where Position stops: its CR or LF, or the text's
'end). Its text up to a comment (' or ;), without the spaces around it, is a TOKEN_ASM_LINE (none for a line of
'only spaces or a comment). The words in it that can be names of the program follow it as tokens: every word where
'an operand stands (a name written with dots, R.B, as its names with a . between them), except inside { } and
'words that start with a dot (directives and local labels); not the instruction, nor prefixes before it (rep,
'lock), nor numbers. A word followed by : at the line's start is a label (TOKEN_ASM_LABEL). The parser tells the
'registers and the assembler's words among them (modAsm). Returns False after an error.
Private Function ScanAsmLine(Unit As SourceUnit, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Code As Long
  Dim Start As Long
  Dim Finish As Long
  Dim Scan As Long
  Dim WordStart As Long
  Dim SegmentStart As Long
  Dim Braces As Long
  Dim Look As Long
  Dim AtInstruction As Boolean
  Dim Folded As String

  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
    Position = (Position + 1)
  Loop
  Start = Position
  Finish = Start
  'The instruction's text, up to a comment or the line's end; every character is checked, the comment's too.
  Do While (Position < Unit.TextLength)
    Code = Unit.Text(Position)
    If ((Code = 13&) Or (Code = 10&)) Then Exit Do
    If IsInvisible(Code) Then
      SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source.", Line, ((Position - LineStart) + 1)
      Exit Function
    End If
    If ((Code = 39&) Or (Code = 59&)) Then
      Do While (Position < Unit.TextLength)
        Code = Unit.Text(Position)
        If ((Code = 13&) Or (Code = 10&)) Then Exit Do
        If IsInvisible(Code) Then
          SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source, not even in a comment.", Line, ((Position - LineStart) + 1)
          Exit Function
        End If
        Position = (Position + 1)
      Loop
      Exit Do
    End If
    If ((Code <> 32&) And (Code <> 9&)) Then Finish = (Position + 1)
    Position = (Position + 1)
  Loop
  If (Finish = Start) Then
    ScanAsmLine = True
    Exit Function
  End If
  AddToken Unit, TOKEN_ASM_LINE, Start, (Finish - Start), Line, ((Start - LineStart) + 1)
  AtInstruction = True
  Scan = Start
  Do While (Scan < Finish)
    Code = Unit.Text(Scan)
    If ((Code = 32&) Or (Code = 9&)) Then
      Scan = (Scan + 1)
    ElseIf (Code = 34&) Then
      SetError Unit, "Asm takes no text in quotes.", Line, ((Scan - LineStart) + 1)
      Exit Function
    ElseIf ((Code >= 48&) And (Code <= 57&)) Then
      'A number (12, 0x1F, 0FFh, 1.5): the assembler reads it.
      Do While (Scan < Finish)
        If Not (IsAsmWordPart(Unit.Text(Scan)) And (Unit.Text(Scan) < 128&)) Then Exit Do
        Scan = (Scan + 1)
      Loop
      AtInstruction = False
    ElseIf (Code = 123&) Then
      Braces = (Braces + 1)
      Scan = (Scan + 1)
    ElseIf (Code = 125&) Then
      Braces = (Braces - 1)
      Scan = (Scan + 1)
    ElseIf IsAsmSymbol(Code) Then
      Scan = (Scan + 1)
    ElseIf (IsNameStart(Code) Or (Code = 95&) Or (Code = 46&) Or (Code = 64&) Or (Code = 63&)) Then
      WordStart = Scan
      Do While (Scan < Finish)
        If Not IsAsmWordPart(Unit.Text(Scan)) Then Exit Do
        Scan = (Scan + 1)
      Loop
      Folded = FoldName(CodePointsToText(Unit.Text, WordStart, (Scan - WordStart)))
      If AtInstruction Then
        If Not IsAsciiText(Unit, WordStart, Scan) Then
          SetError Unit, "An instruction or label in Asm is written in ASCII letters, digits and _ . @ ?.", Line, ((WordStart - LineStart) + 1)
          Exit Function
        End If
        Look = Scan
        Do While (Look < Finish)
          If ((Unit.Text(Look) <> 32&) And (Unit.Text(Look) <> 9&)) Then Exit Do
          Look = (Look + 1)
        Loop
        If ((Look < Finish) And (Unit.Text(WordStart) <> 46&) And (InStr(Folded, ".") = 0)) Then
          If (Unit.Text(Look) = 58&) Then
            'A label: the instruction may follow it.
            AddToken Unit, TOKEN_ASM_LABEL, WordStart, (Scan - WordStart), Line, ((WordStart - LineStart) + 1)
            Scan = (Look + 1)
          ElseIf Not IsAsmPrefix(Folded) Then
            AtInstruction = False
          End If
        ElseIf Not IsAsmPrefix(Folded) Then
          AtInstruction = False
        End If
      ElseIf ((Braces = 0) And (Unit.Text(WordStart) <> 46&)) Then
        'A name, maybe written with dots: its names with a . between them, as anywhere else.
        SegmentStart = WordStart
        For Look = WordStart To Scan
          If (Look = Scan) Then
            AddToken Unit, TOKEN_NAME, SegmentStart, (Look - SegmentStart), Line, ((SegmentStart - LineStart) + 1)
          ElseIf (Unit.Text(Look) = 46&) Then
            AddToken Unit, TOKEN_NAME, SegmentStart, (Look - SegmentStart), Line, ((SegmentStart - LineStart) + 1)
            AddToken Unit, TOKEN_SYMBOL, Look, 1, Line, ((Look - LineStart) + 1)
            SegmentStart = (Look + 1)
          End If
        Next Look
      ElseIf Not IsAsciiText(Unit, WordStart, Scan) Then
        SetError Unit, "A word in Asm that is no name of the program is written in ASCII letters, digits and _ . @ ?.", Line, ((WordStart - LineStart) + 1)
        Exit Function
      End If
    Else
      SetError Unit, "The character " & CodePointsToText(Unit.Text, Scan, 1) & " (" & CodePointName(Code) & ") cannot be used in Asm.", Line, ((Scan - LineStart) + 1)
      Exit Function
    End If
  Loop
  ScanAsmLine = True
End Function

'Tells whether a code point can be part of a word in Asm: a name's character, or . @ ? $ (the assembler's).
Private Function IsAsmWordPart(ByVal Code As Long) As Boolean
  Select Case Code
    Case 46&, 64&, 63&, 36&
      IsAsmWordPart = True
    Case Else
      IsAsmWordPart = IsNamePart(Code)
  End Select
End Function

'Tells whether a code point is a symbol the assembler reads in Asm: [ ] ( ) + - * / , : < > = ! ~ & | ^ % $.
Private Function IsAsmSymbol(ByVal Code As Long) As Boolean
  Select Case Code
    Case 91&, 93&, 40&, 41&, 43&, 45&, 42&, 47&, 44&, 58&, 60&, 62&, 61&, 33&, 126&, 38&, 124&, 94&, 37&, 36&
      IsAsmSymbol = True
  End Select
End Function

'Tells whether the text from Start to before Finish is ASCII.
Private Function IsAsciiText(Unit As SourceUnit, ByVal Start As Long, ByVal Finish As Long) As Boolean
  Dim Position As Long

  For Position = Start To (Finish - 1)
    If (Unit.Text(Position) >= 128&) Then Exit Function
  Next Position
  IsAsciiText = True
End Function

'Scans a name in brackets, Position on its [: the text up to the ] on the same line is the name, as written
'([Big Pear], [_First], [If]), and the token's Start and Length are that text; Bracketed marks it. VB6 refuses a [
'without its ] on the line, [] and a type character right after the ] ([X]%; measured 2026-12-17). Returns False
'after an error.
Private Function ScanBracketedName(Unit As SourceUnit, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Closing As Long
  Dim Code As Long
  Dim Found As Boolean

  Closing = (Position + 1)
  Do While (Closing < Unit.TextLength)
    Code = Unit.Text(Closing)
    If (Code = 93&) Then
      Found = True
      Exit Do
    End If
    If ((Code = 13&) Or (Code = 10&)) Then Exit Do
    If IsInvisible(Code) Then
      SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source.", Line, ((Closing - LineStart) + 1)
      Exit Function
    End If
    Closing = (Closing + 1)
  Loop
  If Not Found Then
    SetError Unit, "This name in brackets has no ] on its line (VB6: Syntax error).", Line, ((Position - LineStart) + 1)
    Exit Function
  End If
  If (Closing = (Position + 1)) Then
    SetError Unit, "A name in brackets cannot be empty ([]) (VB6: External name not defined).", Line, ((Position - LineStart) + 1)
    Exit Function
  End If
  If ((Closing + 1) < Unit.TextLength) Then
    Select Case Unit.Text(Closing + 1)
      Case 33&, 35&, 36&, 37&, 64&  ' ! # $ % @
        SetError Unit, "A name in brackets takes no type character (VB6: Syntax error).", Line, (((Closing + 1) - LineStart) + 1)
        Exit Function
    End Select
  End If
  AddToken Unit, TOKEN_NAME, (Position + 1), ((Closing - Position) - 1), Line, ((Position - LineStart) + 1)
  Unit.Tokens(Unit.TokenCount).Bracketed = True
  Position = (Closing + 1)
  ScanBracketedName = True
End Function

'Tells whether the dot at Position stands apart from what comes before it: no name, ) or dot ends right before it
'(VB6: .X inside a With block; Bump .X too, with a space).
Private Function IsDetachedDot(Unit As SourceUnit, ByVal Position As Long) As Boolean
  Dim Last As Long

  IsDetachedDot = True
  If (Unit.TokenCount = 0) Then Exit Function
  Last = Unit.TokenCount
  If (TokenSourceEnd(Unit, Last) <> Position) Then Exit Function
  If (Unit.Tokens(Last).Kind = TOKEN_NAME) Then
    IsDetachedDot = False
  ElseIf (Unit.Tokens(Last).Kind = TOKEN_SYMBOL) Then
    'A dot right after ) or after another dot (..X, a syntax error the parser reports) starts no name.
    Select Case Unit.Text(Unit.Tokens(Last).Start)
      Case 41&, 46&
        IsDetachedDot = False
    End Select
  End If
End Function

'Tells whether the token before the last one is the symbol : that separates statements on a line, so a Rem
'there starts a comment, as at the start of a line (VB6, measured 2026-12-12: X = 1: Rem note).
Private Function IsAfterColon(Unit As SourceUnit) As Boolean
  If (Unit.TokenCount < 2) Then Exit Function
  If (Unit.Tokens(Unit.TokenCount - 1).Kind <> TOKEN_SYMBOL) Then Exit Function
  IsAfterColon = (Unit.Text(Unit.Tokens(Unit.TokenCount - 1).Start) = 58&)
End Function

'Tells whether the token before the last one (a Rem, not at its line's start) leaves the place where a statement starts:
'a colon (after a statement or a label), a line number (a number, first on its line) or Else, but not Case Else (VB6,
'measured 2026-12-24: 10 Rem x and Else Rem x are comments; If X Then Rem x and Case Else Rem x are Syntax errors).
Private Function IsRemPlace(Unit As SourceUnit) As Boolean
  Dim Before As Long

  If IsAfterColon(Unit) Then
    IsRemPlace = True
    Exit Function
  End If
  Before = (Unit.TokenCount - 1)
  If (Before < 1) Then Exit Function
  If (Unit.Tokens(Before).Kind = TOKEN_NUMBER) Then
    If (Before = 1) Then
      IsRemPlace = True
    Else
      IsRemPlace = (Unit.Tokens(Before - 1).Kind = TOKEN_END_OF_LINE)
    End If
  ElseIf TokenIs(Unit, Before, "else") Then
    If (Before = 1) Then
      IsRemPlace = True
    Else
      IsRemPlace = Not TokenIs(Unit, (Before - 1), "case")
    End If
  End If
End Function

'Returns where a Rem that starts no comment stands (the last token; IsRemPlace said no), as the message about it names
'that place: "after Then", "after Case Else", or "inside a statement" (X = 3 _ with Rem on the next line).
Private Function RemPlaceName(Unit As SourceUnit) As String
  Dim Before As Long

  Before = (Unit.TokenCount - 1)
  RemPlaceName = "inside a statement"
  If (Before < 1) Then Exit Function
  If TokenIs(Unit, Before, "then") Then
    RemPlaceName = "after Then"
  ElseIf TokenIs(Unit, Before, "else") Then
    If (Before > 1) Then
      If TokenIs(Unit, (Before - 1), "case") Then RemPlaceName = "after Case Else"
    End If
  End If
End Function

'Skips a comment up to the line end, checking every character. A comment that ends in " _" goes on in the
'next line, as in VB6 (measured 2026-12-10, also after Rem). Returns False after an error.
Private Function SkipComment(Unit As SourceUnit, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim Code As Long
  Dim Start As Long

  Start = Position
  Do While (Position < Unit.TextLength)
    Code = Unit.Text(Position)
    If ((Code = 13&) Or (Code = 10&)) Then
      If Not EndsInContinuation(Unit, Start, Position) Then Exit Do
      Position = PastLineEnd(Unit, Position)
      Line = (Line + 1)
      LineStart = Position
      Start = Position
    Else
      If IsInvisible(Code) Then
        SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source, not even in a comment.", Line, ((Position - LineStart) + 1)
        Exit Function
      End If
      Position = (Position + 1)
    End If
  Loop
  SkipComment = True
End Function

'Reads a # (Position is on it): a date up to the next # on the line (a TOKEN_FLOAT of its text with the # signs,
'checked by modDate) when DateEnd finds one there that is a date; else the # alone, a symbol (Print #1, Close #1,
'and Open "f" For Output As #1: Close #1, where "#1: Close #" is no date; VB6 takes that line, measured
'2026-12-19). A # that starts no value where one is expected gets the date's message then (DateProblem, from the
'parser). Returns True.
Private Function ScanDate(Unit As SourceUnit, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Finish As Long
  Dim Bits As String

  Finish = DateEnd(Unit, Position)
  If (Finish > 0) Then
    If (Len(DateLiteralValue(CodePointsToText(Unit.Text, Position, ((Finish - Position) + 1)), Bits)) > 0) Then Finish = 0
  End If
  If (Finish <= 0) Then
    AddToken Unit, TOKEN_SYMBOL, Position, 1, Line, ((Position - LineStart) + 1)
    Position = (Position + 1)
    ScanDate = True
    Exit Function
  End If
  AddToken Unit, TOKEN_FLOAT, Position, ((Finish - Position) + 1), Line, ((Position - LineStart) + 1)
  Position = (Finish + 1)
  ScanDate = True
End Function

'Returns where the date a # starts (Position is on it) ends: the next # on the line, when the # does not follow a
'name or number right away (a type character, F#) and only digits, letters, spaces and / - : . come before it;
'else 0.
Private Function DateEnd(Unit As SourceUnit, ByVal Position As Long) As Long
  Dim Finish As Long
  Dim Code As Long

  If (Position > 0) Then
    If IsNamePart(Unit.Text(Position - 1)) Then Exit Function
  End If
  Finish = (Position + 1)
  Do While (Finish < Unit.TextLength)
    Code = Unit.Text(Finish)
    If (Code = 35&) Then Exit Do
    Select Case Code
      Case 48& To 57&, 65& To 90&, 97& To 122&, 32&, 47&, 45&, 58&, 46&  ' digits, letters, space / - : .
        Finish = (Finish + 1)
      Case Else
        Exit Function
    End Select
  Loop
  If (Finish < Unit.TextLength) Then DateEnd = Finish
End Function

'Returns what is wrong with the date a # symbol starts (Position: the #'s place in the text), "" when it starts
'none: the parser's message where a value was expected (X = #13/45/2026#).
Public Function DateProblem(Unit As SourceUnit, ByVal Position As Long) As String
  Dim Finish As Long
  Dim Bits As String

  Finish = DateEnd(Unit, Position)
  If (Finish > 0) Then DateProblem = DateLiteralValue(CodePointsToText(Unit.Text, Position, ((Finish - Position) + 1)), Bits)
End Function

'Reads a string in double quotes; "" inside it stands for one quote. Returns False after an error.
Private Function ScanString(Unit As SourceUnit, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Start As Long
  Dim Code As Long

  Start = Position
  Position = (Position + 1)
  Do While (Position < Unit.TextLength)
    Code = Unit.Text(Position)
    If ((Code = 13&) Or (Code = 10&)) Then Exit Do
    If IsInvisible(Code) Then
      SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source, not even in a string.", Line, ((Position - LineStart) + 1)
      Exit Function
    End If
    Position = (Position + 1)
    If (Code = 34&) Then
      If Not IsQuoteAt(Unit, Position) Then
        AddToken Unit, TOKEN_STRING, Start, (Position - Start), Line, ((Start - LineStart) + 1)
        ScanString = True
        Exit Function
      End If
      Position = (Position + 1)
    End If
  Loop
  SetError Unit, "This string has no closing quote.", Line, ((Start - LineStart) + 1)
End Function

'Tells whether there is a double quote at Position (False at the end of the text).
Private Function IsQuoteAt(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If (Position < Unit.TextLength) Then IsQuoteAt = (Unit.Text(Position) = 34&)
End Function

'Tells whether the point at Position starts a number (.5): a digit follows (no name starts with a digit, so
'it is never a member's dot).
Private Function IsFractionStart(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If ((Position + 1) < Unit.TextLength) Then IsFractionStart = IsDigitOf(Unit.Text(Position + 1), 10)
End Function

'Tells whether the & at Position starts a hex or octal number (&H or &O, in any case).
Private Function IsRadixStart(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If ((Position + 1) < Unit.TextLength) Then
    Select Case Unit.Text(Position + 1)
      Case 72&, 104&, 79&, 111&  ' H h O o
        IsRadixStart = True
    End Select
  End If
End Function

'Reads a number: decimal digits, or &H and hex digits, or &O and octal digits; then a type character
'% (Integer), & (Long) or && (LongLong) may follow, with nothing between. Checks that its value fits
'(modNumber). A decimal number with a point or an exponent, or ending in ! (Single), # (Double) or @ (Currency),
'is a TOKEN_FLOAT, checked by modFloat. Returns False after an error.
Private Function ScanNumber(Unit As SourceUnit, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Start As Long
  Dim Code As Long
  Dim Base As Long
  Dim DigitsStart As Long
  Dim DigitsEnd As Long
  Dim Problem As String
  Dim Value As String
  Dim Written As String
  Dim TypeCode As Long
  Dim IsFloat As Boolean

  Start = Position
  Base = 10
  If (Unit.Text(Position) = 38&) Then
    If ((Unit.Text(Position + 1) = 72&) Or (Unit.Text(Position + 1) = 104&)) Then Base = 16 Else Base = 8
    Position = (Position + 2)
  End If
  DigitsStart = Position
  Do While (Position < Unit.TextLength)
    If Not IsDigitOf(Unit.Text(Position), Base) Then Exit Do
    Position = (Position + 1)
  Loop
  If ((Position = DigitsStart) And (Base <> 10)) Then
    If (Base = 16) Then
      SetError Unit, "&H must be followed directly by hex digits (0 to 9, A to F).", Line, ((Start - LineStart) + 1)
    Else
      SetError Unit, "&O must be followed directly by octal digits (0 to 7).", Line, ((Start - LineStart) + 1)
    End If
    Exit Function
  End If
  DigitsEnd = Position
  If (Base = 10) Then
    If Not ScanFraction(Unit, Position, Line, LineStart, Start, IsFloat) Then Exit Function
    DigitsEnd = Position
  End If
  If (IsFloat And (Position < Unit.TextLength)) Then
    'Only ! (Single), # (Double) or @ (Currency) may follow a number with a point or an exponent (a ^ after a
    'number is the operator, as in VB6: 2^3).
    Code = Unit.Text(Position)
    Select Case Code
      Case 33&, 35&, 64&  ' ! # @
        Position = (Position + 1)
      Case 37&, 38&  ' % &
        SetError Unit, "A number with a point or an exponent is no whole number; it can only end in ! (Single), # (Double) or @ (Currency), not in " & _
          CodePointsToText(Unit.Text, Position, 1) & ".", Line, ((Start - LineStart) + 1)
        Exit Function
    End Select
  ElseIf (Position < Unit.TextLength) Then
    Code = Unit.Text(Position)
    Select Case Code
      Case 33&, 35&, 64&  ' ! # @: a whole number written as a Single, a Double or a Currency
        If (Base = 10) Then
          IsFloat = True
          Position = (Position + 1)
        Else
          SetError Unit, "A hex or octal number is a whole number; it can only end in % (Integer), & (Long) or && (LongLong).", Line, ((Start - LineStart) + 1)
          Exit Function
        End If
      Case 37&  ' %
        Position = (Position + 1)
      Case 38&  ' & or &&
        Position = (Position + 1)
        If (Position < Unit.TextLength) Then
          If (Unit.Text(Position) = 38&) Then Position = (Position + 1)
        End If
    End Select
  End If
  If (Position < Unit.TextLength) Then
    Code = Unit.Text(Position)
    If (((Code >= 48&) And (Code <= 57&)) Or IsTypeCharacter(Code)) Then
      If ((Base = 8) And (Position = DigitsEnd)) Then
        SetError Unit, "Octal numbers have only the digits 0 to 7.", Line, ((Start - LineStart) + 1)
      Else
        SetError Unit, "A number can have only one type character, and nothing directly after it.", Line, ((Start - LineStart) + 1)
      End If
      Exit Function
    ElseIf (IsNamePart(Code) And Not IsInvisible(Code)) Then
      SetError Unit, "A number cannot be followed directly by a letter.", Line, ((Start - LineStart) + 1)
      Exit Function
    End If
  End If
  If IsFloat Then
    Written = CodePointsToText(Unit.Text, Start, (Position - Start))
    If IsCurrencyText(Written) Then
      Problem = CurrencyValue(Written, Value)
    Else
      Problem = FloatBits(Written, Value)
    End If
    If (Len(Problem) > 0) Then
      SetError Unit, Problem, Line, ((Start - LineStart) + 1)
      Exit Function
    End If
    AddToken Unit, TOKEN_FLOAT, Start, (Position - Start), Line, ((Start - LineStart) + 1)
    ScanNumber = True
    Exit Function
  End If
  Problem = ReadNumber(CodePointsToText(Unit.Text, Start, (Position - Start)), Value, TypeCode)
  If (Len(Problem) > 0) Then
    SetError Unit, Problem, Line, ((Start - LineStart) + 1)
    Exit Function
  End If
  AddToken Unit, TOKEN_NUMBER, Start, (Position - Start), Line, ((Start - LineStart) + 1)
  ScanNumber = True
End Function

'Reads the rest of a decimal number after its whole digits (Position is past them): a point and digits, then an
'exponent (E or D, a sign, digits). Sets IsFloat when there is either. A number may also start with the point
'(.5). Returns False after an error.
Private Function ScanFraction(Unit As SourceUnit, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long, ByVal Start As Long, ByRef IsFloat As Boolean) As Boolean
  Dim Code As Long
  Dim DigitsStart As Long

  If (Position < Unit.TextLength) Then
    If (Unit.Text(Position) = 46&) Then
      IsFloat = True
      Position = (Position + 1)
      Do While (Position < Unit.TextLength)
        If Not IsDigitOf(Unit.Text(Position), 10) Then Exit Do
        Position = (Position + 1)
      Loop
    End If
  End If
  If (Position < Unit.TextLength) Then
    Code = Unit.Text(Position)
    Select Case Code
      Case 69&, 101&, 68&, 100&  ' E e D d
        IsFloat = True
        Position = (Position + 1)
        If (Position < Unit.TextLength) Then
          If ((Unit.Text(Position) = 43&) Or (Unit.Text(Position) = 45&)) Then Position = (Position + 1)
        End If
        DigitsStart = Position
        Do While (Position < Unit.TextLength)
          If Not IsDigitOf(Unit.Text(Position), 10) Then Exit Do
          Position = (Position + 1)
        Loop
        If (Position = DigitsStart) Then
          SetError Unit, "The exponent of a number (E or D) must be followed by its digits, with + or - before them if needed (1E5, 2.5E-3).", Line, ((Start - LineStart) + 1)
          Exit Function
        End If
    End Select
  End If
  ScanFraction = True
End Function

'Tells whether the character at Position, right after a name, is a type character other than $ (A%, A!, A@,
'A& = 3, Dim A#, A&(1)). & always counts, as in VB6, where A&B, A&"x" and A& B are syntax errors and A&&B is
'A& & B (measured 2026-12-16; UBE's && is found before this, where the name ends after it). # counts only when
'the name ends there (a space, =, a comma, ( or ), : or the line's end follows); ! only when no name follows
'(Rs!Field is another thing).
Private Function IsTypeCharacterAfterName(Unit As SourceUnit, ByVal Position As Long) As Boolean
  Dim After As Long

  If (Position >= Unit.TextLength) Then Exit Function
  After = -1
  If ((Position + 1) < Unit.TextLength) Then After = Unit.Text(Position + 1)
  Select Case Unit.Text(Position)
    Case 37&, 64&, 38&  ' % @ &
      IsTypeCharacterAfterName = True
    Case 33&  ' !
      If (After < 0) Then
        IsTypeCharacterAfterName = True
      Else
        IsTypeCharacterAfterName = Not IsNameStart(After)
      End If
    Case 35&  ' #
      IsTypeCharacterAfterName = EndsNameAt(Unit, (Position + 1))
  End Select
End Function

'Tells whether the characters at Position, right after a name, are UBE's type character && (A&& = 5, Dim A&&):
'&& where the name ends after it (as IsTypeCharacterAfterName for #); A&&B is A& & B.
Private Function IsLongLongAfterName(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If ((Position + 1) >= Unit.TextLength) Then Exit Function
  If ((Unit.Text(Position) <> 38&) Or (Unit.Text(Position + 1) <> 38&)) Then Exit Function
  IsLongLongAfterName = EndsNameAt(Unit, (Position + 2))
End Function

'Tells whether the character at Position starts a value: a name, a digit or a String's quote.
Private Function StartsValueAt(Unit As SourceUnit, ByVal Position As Long) As Boolean
  Dim Code As Long

  If (Position >= Unit.TextLength) Then Exit Function
  Code = Unit.Text(Position)
  StartsValueAt = (IsNameStart(Code) Or ((Code >= 48&) And (Code <= 57&)) Or (Code = 34&))
End Function

'Tells whether the character at Position ends a name with a type character before it: the text's end, a tab,
'a line end, a space, ( or ), a comma, : or =.
Private Function EndsNameAt(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If (Position >= Unit.TextLength) Then
    EndsNameAt = True
    Exit Function
  End If
  Select Case Unit.Text(Position)
    Case 9&, 10&, 13&, 32&, 40&, 41&, 44&, 58&, 61&  ' tab, LF, CR, space, ( ) , : =
      EndsNameAt = True
  End Select
End Function

'Returns the type a type character gives (% Integer, & Long, ! Single, # Double, @ Currency, $ String).
Private Function TypeOfCharacter(ByVal Code As Long) As Long
  Select Case Code
    Case 37&  ' %
      TypeOfCharacter = TYPE_INTEGER
    Case 38&  ' &
      TypeOfCharacter = TYPE_LONG
    Case 33&  ' !
      TypeOfCharacter = TYPE_SINGLE
    Case 35&  ' #
      TypeOfCharacter = TYPE_DOUBLE
    Case 36&  ' $
      TypeOfCharacter = TYPE_STRING
    Case 64&  ' @
      TypeOfCharacter = TYPE_CURRENCY
  End Select
End Function

'Tells whether a code point is a type character VB6 knows on numbers: % & ! # @.
Private Function IsTypeCharacter(ByVal Code As Long) As Boolean
  Select Case Code
    Case 37&, 38&, 33&, 35&, 64&
      IsTypeCharacter = True
  End Select
End Function

'Tells whether a code point is a digit of a base (10, 16 or 8).
Private Function IsDigitOf(ByVal Code As Long, ByVal Base As Long) As Boolean
  Select Case Base
    Case 16
      IsDigitOf = (((Code >= 48&) And (Code <= 57&)) Or ((Code >= 65&) And (Code <= 70&)) Or ((Code >= 97&) And (Code <= 102&)))
    Case 8
      IsDigitOf = ((Code >= 48&) And (Code <= 55&))
    Case Else
      IsDigitOf = ((Code >= 48&) And (Code <= 57&))
  End Select
End Function

'Tells whether the _ at Position follows a space and ends its line (only spaces and tabs after it).
Private Function IsLineContinuation(Unit As SourceUnit, ByVal Position As Long) As Boolean
  Dim Index As Long

  If (Position = 0) Then Exit Function
  If ((Unit.Text(Position - 1) <> 32&) And (Unit.Text(Position - 1) <> 9&)) Then Exit Function
  For Index = (Position + 1) To (Unit.TextLength - 1)
    Select Case Unit.Text(Index)
      Case 32&, 9&
      Case 13&, 10&
        Exit For
      Case Else
        Exit Function
    End Select
  Next Index
  IsLineContinuation = True
End Function

'Goes past a line continuation (IsLineContinuation: the _ at Position) into the next line, which must not be
'empty (VB6: Syntax error, measured 2026-12-10; also at the end of the text). VB6 allows 24 continuations in
'one statement; UBE has no limit. Returns False after an error.
Private Function SkipContinuation(Unit As SourceUnit, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim Column As Long
  Dim Index As Long

  Column = ((Position - LineStart) + 1)
  Position = (Position + 1)
  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
    Position = (Position + 1)
  Loop
  Position = PastLineEnd(Unit, Position)
  Index = Position
  Do While (Index < Unit.TextLength)
    Select Case Unit.Text(Index)
      Case 32&, 9&
        Index = (Index + 1)
      Case 13&, 10&
        Exit Do
      Case Else
        Line = (Line + 1)
        LineStart = Position
        SkipContinuation = True
        Exit Function
    End Select
  Loop
  SetError Unit, "This line ends in _, so the statement goes on in the next line, but the next line is empty (VB6: Syntax error).", Line, Column
End Function

'Tells whether the text from Start up to the line end at Position ends in a line continuation: _ after a space
'or a tab, then only spaces and tabs.
Private Function EndsInContinuation(Unit As SourceUnit, ByVal Start As Long, ByVal Position As Long) As Boolean
  Dim Index As Long

  Index = (Position - 1)
  Do While (Index >= Start)
    If ((Unit.Text(Index) <> 32&) And (Unit.Text(Index) <> 9&)) Then Exit Do
    Index = (Index - 1)
  Loop
  If ((Index < Start) Or (Index < 1)) Then Exit Function
  If (Unit.Text(Index) <> 95&) Then Exit Function
  EndsInContinuation = ((Unit.Text(Index - 1) = 32&) Or (Unit.Text(Index - 1) = 9&))
End Function

'Returns the position after the line end at Position (CR LF, CR or LF); Position itself when there is none.
Private Function PastLineEnd(Unit As SourceUnit, ByVal Position As Long) As Long
  PastLineEnd = Position
  If (Position >= Unit.TextLength) Then Exit Function
  If (Unit.Text(Position) = 13&) Then
    PastLineEnd = (Position + 1)
    If (PastLineEnd < Unit.TextLength) Then
      If (Unit.Text(PastLineEnd) = 10&) Then PastLineEnd = (PastLineEnd + 1)
    End If
  ElseIf (Unit.Text(Position) = 10&) Then
    PastLineEnd = (Position + 1)
  End If
End Function

'Tells whether a name (in lower case) may end in the type character $: UBE's string functions that have it,
'and the library's (Str$, Environ$, Command$ and Format$ are the library's Str, Environ, Command and Format;
'Date$ and Time$ are the library's text of today and now; Error$ is Error).
Private Function IsDollarName(ByVal Folded As String) As Boolean
  Select Case Folded
    Case "mid", "left", "right", "chrw", "string", "hex", "str", "date", "time", "ucase", "lcase", "trim", "ltrim", "rtrim", "space", "strreverse", "replace", "chr", "chra", "oct", "environ", "command", "format", "error"
      IsDollarName = True
  End Select
End Function

'Tells whether a code point can start a name: a letter A-Z or a-z, or any character beyond ASCII, as in VB6
'(measured 2026-12-16: all 128 of the code page, symbols such as U+00D7 and U+00A9 included). Invisible characters
'and special spaces are refused before a name is read (IsInvisible).
Private Function IsNameStart(ByVal Code As Long) As Boolean
  IsNameStart = (((Code >= 65&) And (Code <= 90&)) Or ((Code >= 97&) And (Code <= 122&)) Or (Code >= 128&))
End Function

'Tells whether a code point can be part of a name: what can start one, a digit or _.
Private Function IsNamePart(ByVal Code As Long) As Boolean
  IsNamePart = (IsNameStart(Code) Or ((Code >= 48&) And (Code <= 57&)) Or (Code = 95&))
End Function
