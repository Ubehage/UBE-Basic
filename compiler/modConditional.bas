Attribute VB_Name = "modConditional"
'Conditional compilation: #If, #ElseIf, #Else, #End If and #Const, as VB6 has them (LANGUAGE.md, "Conditional
'compilation"; measured in VB6 2026-12-23). The lexer hands each line that starts with # and one of those words to
'ConditionalLine, which works the line out and then passes over the lines of a branch that is not compiled: they never
'become tokens, so the parser never sees them, and the lines after them keep their numbers. Each module's state is its
'own (a ConditionalState the lexer holds), and the project's and the command line's constants come as read-only text
'in each unit (SourceUnit.ConditionalConstants), so modules can be scanned side by side.
Option Explicit

'The kinds of value an expression of #If or #Const has: VB6's VarType numbers.
Private Const KIND_EMPTY As Long = 0
Private Const KIND_NULL As Long = 1
Private Const KIND_INTEGER As Long = 2
Private Const KIND_LONG As Long = 3
Private Const KIND_SINGLE As Long = 4
Private Const KIND_DOUBLE As Long = 5
Private Const KIND_CURRENCY As Long = 6
Private Const KIND_DATE As Long = 7
Private Const KIND_STRING As Long = 8
Private Const KIND_ERROR As Long = 10     'an error value, of CVErr: Value its number
Private Const KIND_BOOLEAN As Long = 11
Private Const KIND_BYTE As Long = 17
Private Const KIND_LONGLONG As Long = 20
Private Const KIND_LONG128 As Long = 128   'UBE's, VarType vbLong128

'The kinds of a directive line's tokens.
Private Const PIECE_NAME As Long = 1
Private Const PIECE_WHOLE As Long = 2     'a whole number: Value its modWhole value, Kind its type
Private Const PIECE_FLOAT As Long = 3     'a Single or Double (Value its bits), a Currency (its 1/10000ths) or a Date (bits)
Private Const PIECE_STRING As Long = 4    'Value its text, without the quotes
Private Const PIECE_SYMBOL As Long = 5    'Value its text: one of ( ) , + - * / \ ^ & = < > <= >= <>

'Parentheses, Nots after an operator and signs after ^ inside each other in one expression, as the parser allows
'parentheses (modParser).
Private Const MOST_DEPTH As Long = 200

'The kinds of level an expression reads inside each other (Deeper), so that the rest of a line past MOST_DEPTH can be
'read for its shape without them (ReadShapeRest).
Private Const LEVEL_PREFIX As Long = 1    'a Not after an operator, or the signs after ^: nothing closes it
Private Const LEVEL_GROUP As Long = 2     'an expression in parentheses
Private Const LEVEL_KNOWN As Long = 3     'the parentheses of a function #If and #Const may use: one value
Private Const LEVEL_CALL As Long = 4      'the parentheses after any other name: its arguments, read for their shape

'A value of an expression of #If or #Const. Constants (#Const, the project's, the predefined ones) are Variants, as
'in VB6, where they compare and grow as Variants do; numbers and strings written in the line are typed values.
Public Type ConditionalValue
  Kind As Long
  IsVariant As Boolean
  Value As String     'a whole number or Boolean (-1 or 0): modWhole; a Single, Double or Date: its bits (modFloat); a
                      'Currency: its 1/10000ths (modWhole); a String: its text
End Type

'What a module's scan knows of its conditional compilation: the #If blocks open around the current line, innermost
'last, and the module's #Const constants, in a table by their names' hashes.
Public Type ConditionalState
  Depth As Long
  Room As Long
  Active() As Boolean     'the lines of the block's current branch are compiled
  Taken() As Boolean      'a branch of the block was chosen (its condition True), so the ones after it are not
  ParentLive() As Boolean 'the lines around the block are compiled
  SeenElse() As Boolean
  IfLine() As Long        'where the block's #If is, for the message when it has no #End If
  IfColumn() As Long
  Count As Long
  Names() As String       'folded
  Values() As ConditionalValue
  DefinedLine() As Long
  NextInBucket() As Long
  Buckets() As Long
  Given As String         'the project's and command line's constants (SourceUnit.ConditionalConstants)
  GivenReady As Boolean   'Given is in the table below (FillGivenTable, at the first name looked up there)
  GivenCount As Long      'the given constants in a table by their names' hashes (AddGiven), which grows with them
  GivenNames() As String  'folded
  GivenValues() As String 'decimal text
  GivenNext() As Long
  GivenBuckets() As Long
  Target As Long
End Type

'One token of a directive line (its own small tokens: the line never becomes the unit's tokens).
Private Type DirectivePiece
  Kind As Long
  Start As Long
  Length As Long
  Line As Long
  Column As Long
  Value As String
  ValueKind As Long
  Folded As String
  NeedsMinus As Boolean   'a whole number one beyond the largest Long128, Value the smallest one: only a minus sign takes it
  Fault As String         'what is wrong with its value (a number too large, a date that does not exist): an error only
                          'where the line is worked out (ReadOperand); elsewhere the line's shape is still read
End Type

'A directive line being read: its tokens and the parser's place in them.
Private Type DirectiveLine
  Pieces() As DirectivePiece
  Count As Long
  Cursor As Long
  Evaluate As Boolean     'False: only its form is checked (a line in a branch that is not compiled may be no
                          'directive at all, VB6), True: it is worked out (IsWorkedOutHere)
  Apply As Boolean        'True: what it does to the blocks is done (the second reading, RunDirective)
  Depth As Long
  Problem As String
  ProblemPiece As Long
  IsFormProblem As Boolean
  ProblemLine As Long     'where a problem of the line's text is (PieceProblem), when it is at no piece
  ProblemColumn As Long
  SmallestPiece As Long  'the NeedsMinus piece that the minus sign being read takes (IsSmallestAfterMinus), else 0
  PassedRest As Boolean  'more than MOST_DEPTH levels in a line that is not worked out: the rest of its expression was
                         'read for its shape without recursion (ReadShapeRest), so nothing deeper is read
  Levels() As Long       'the kind of each level open now (LEVEL_), 1 to Depth
  LevelPieces() As Long  'the piece where each level opened (its "(", Not or sign)
  EndLine As Long        'where the line ends, for a message about something missing at its end
  EndColumn As Long
End Type

'Starts the conditional compilation of a unit: no blocks open, no #Const yet; the project's and command line's
'constants and the predefined ones of the unit's system (Unit.Target).
Public Sub StartConditional(Unit As SourceUnit, State As ConditionalState)
  State.Depth = 0
  State.Room = 0
  State.Count = 0
  State.Given = Unit.ConditionalConstants
  State.GivenReady = False
  State.GivenCount = 0
  State.Target = Unit.Target
End Sub

'Tells whether the lines at the current place are compiled.
Public Function IsCompiledHere(State As ConditionalState) As Boolean
  If (State.Depth = 0) Then
    IsCompiledHere = True
  Else
    IsCompiledHere = State.Active(State.Depth)
  End If
End Function

'Tells whether the line at Position (its first character that is no space or tab) is a directive: # (spaces or tabs may
'follow it) and If, ElseIf, Else, End, EndIf or Const, in any case.
Public Function IsDirectiveAt(Unit As SourceUnit, ByVal Position As Long) As Boolean
  IsDirectiveAt = (Len(DirectiveWordAt(Unit, Position)) > 0)
End Function

'Tells whether the line at Position (on its #, at the start of its line, and no directive: IsDirectiveAt) is a # alone
'or a # with another word (#Foo), which VB6 refuses as a Syntax error, after recording the error. A # with something
'else after it (a date, #12/11/2026#) is left to the lexer.
Public Function IsMistakenDirective(Unit As SourceUnit, ByVal Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Place As Long
  Dim Start As Long
  Dim Code As Long

  Place = (Position + 1)
  Do While (Place < Unit.TextLength)
    If ((Unit.Text(Place) <> 32&) And (Unit.Text(Place) <> 9&)) Then Exit Do
    Place = (Place + 1)
  Loop
  If (Place < Unit.TextLength) Then Code = Unit.Text(Place) Else Code = 10&
  If ((Code = 10&) Or (Code = 13&) Or (Code = 39&)) Then
    SetError Unit, "A # alone is no directive: the directives are #If, #ElseIf, #Else, #End If and #Const (VB6: Syntax error).", Line, ((Position - LineStart) + 1)
  ElseIf IsAsciiLetter(Code) Then
    Start = Place
    Do While (Place < Unit.TextLength)
      If Not IsPiecePart(Unit.Text(Place)) Then Exit Do
      If ((Place - Start) >= 40) Then Exit Do
      'An invisible character in the word (#End<U+200B>If) gets the lexer's message, which names it, at its place.
      If IsInvisible(Unit.Text(Place)) Then
        SetError Unit, "The character " & CodePointName(Unit.Text(Place)) & " is invisible or a special space; it is never allowed in UBE source.", Line, ((Place - LineStart) + 1)
        IsMistakenDirective = True
        Exit Function
      End If
      Place = (Place + 1)
    Loop
    SetError Unit, "#" & CodePointsToText(Unit.Text, Start, (Place - Start)) & " is no directive: the directives are #If, #ElseIf, #Else, #End If and #Const (VB6: Syntax error).", _
      Line, ((Position - LineStart) + 1)
  Else
    Exit Function
  End If
  IsMistakenDirective = True
End Function

'Works out the directive at Position (on its #, at the start of its line; IsDirectiveAt) and passes over the lines that
'are then not compiled, up to the directive after which lines are compiled again, or the text's end. Position, Line and
'LineStart end on the end of the last line handled (its CR or LF, or the text's end), which the lexer reads next.
'Returns False after recording an error in the unit.
Public Function ConditionalLine(Unit As SourceUnit, State As ConditionalState, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim First As Long
  Dim Scan As Long
  Dim ScanLine As Long
  Dim ScanLineStart As Long

  If Not RunDirective(Unit, State, Position, Line, LineStart) Then Exit Function
  Do While Not IsCompiledHere(State)
    If (Position >= Unit.TextLength) Then Exit Do
    Position = LineEndPast(Unit, Position)
    Line = (Line + 1)
    LineStart = Position
    First = Position
    Do While (First < Unit.TextLength)
      If ((Unit.Text(First) <> 32&) And (Unit.Text(First) <> 9&)) Then Exit Do
      First = (First + 1)
    Loop
    If IsDirectiveAt(Unit, First) Then
      'A directive's line is checked for forbidden characters first, as a line that is no directive: one there must
      'not make it a malformed directive, which a false branch passes over.
      Scan = Position
      ScanLine = Line
      ScanLineStart = LineStart
      If Not PassFalseLine(Unit, Scan, ScanLine, ScanLineStart) Then Exit Function
      Position = First
      If Not RunDirective(Unit, State, Position, Line, LineStart) Then Exit Function
    Else
      If Not PassFalseLine(Unit, Position, Line, LineStart) Then Exit Function
    End If
  Loop
  ConditionalLine = True
End Function

'Checks at the end of a unit's text that every #If has its #End If. Returns False after recording an error.
Public Function EndConditional(Unit As SourceUnit, State As ConditionalState) As Boolean
  If (State.Depth > 0) Then
    SetError Unit, "This #If has no #End If: every #If block ends with #End If on a line of its own (VB6: You must terminate the #If block with an #EndIf).", _
      State.IfLine(State.Depth), State.IfColumn(State.Depth)
    Exit Function
  End If
  EndConditional = True
End Function

'Reads the constants of a project's CondComp line or of the command line's -d (Text): Name = number, separated by :
'(VB6's form, A = 1 : B = 2), the numbers whole and with a sign or none, from the smallest to the largest LongLong
'(VB6 takes -32768 to 32767). Sets Given to them in the form SourceUnit.ConditionalConstants has (GivenConstant) and
'returns "", or returns what is wrong, with Offset the place in Text (from 1) it is about. Its time grows with Text's
'length alone: the names already read are in a table by their hashes, and Given grows in a buffer.
Public Function ReadGivenConstants(ByVal Text As String, ByRef Given As String, ByRef Offset As Long) As String
  Dim Position As Long
  Dim Start As Long
  Dim NameStart As Long
  Dim Name As String
  Dim Digits As String
  Dim Negative As Boolean
  Dim Value As String
  Dim Overflow As Boolean
  Dim Char As String
  Dim Seen As ConditionalState   'only its table of given constants: the names read so far
  Dim Buffer As String
  Dim Used As Long

  Given = ""
  Position = 1
  If (Len(TrimBlanks(Text)) = 0) Then Exit Function
  Do
    Position = PastBlanks(Text, Position)
    Offset = Position
    Start = Position
    NameStart = Position
    Do While (Position <= Len(Text))
      If Not IsGivenNamePart(Mid$(Text, Position, 1), (Position = Start)) Then Exit Do
      Position = (Position + 1)
    Loop
    If (Position = Start) Then
      ReadGivenConstants = "a name of a constant is expected here, then = and its value (Name = 1 : Other = 2)."
      Exit Function
    End If
    Name = Mid$(Text, Start, (Position - Start))
    If (IsKeyword(FoldName(Name)) Or IsReservedWord(FoldName(Name))) Then
      ReadGivenConstants = Name & " is a word of the language; a constant needs another name."
      Exit Function
    End If
    Position = PastBlanks(Text, Position)
    If (Mid$(Text, Position, 1) <> "=") Then
      Offset = Position
      ReadGivenConstants = "= is expected after the constant's name " & Name & ", then its value (" & Name & " = 1)."
      Exit Function
    End If
    Position = PastBlanks(Text, (Position + 1))
    Offset = Position
    Negative = False
    Char = Mid$(Text, Position, 1)
    If ((Char = "-") Or (Char = "+")) Then
      Negative = (Char = "-")
      Position = PastBlanks(Text, (Position + 1))
    End If
    Start = Position
    Do While (Position <= Len(Text))
      Char = Mid$(Text, Position, 1)
      If ((Char < "0") Or (Char > "9")) Then Exit Do
      Position = (Position + 1)
    Loop
    Value = ""
    'Leading zeros do not count: the limit is the value's range, not its length (as #Const takes 0002).
    Do While (Start < (Position - 1))
      If (Mid$(Text, Start, 1) <> "0") Then Exit Do
      Start = (Start + 1)
    Loop
    Digits = Mid$(Text, Start, (Position - Start))
    If ((Len(Digits) > 0) And (Len(Digits) <= 40)) Then
      If Negative Then Digits = "-" & Digits
      Value = WholeFromDecimal(Digits, Overflow)
      If Overflow Then Value = ""
    End If
    If (Len(Value) > 0) Then
      If Not WholeIsBetween(Value, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG)) Then Value = ""
    End If
    'A number that goes on in something else than digits (1.5, 2E3, 5&) is no whole number in digits either.
    Char = Mid$(Text, Position, 1)
    If ((Len(Char) > 0) And (Char <> ":") And (Char <> " ") And (Char <> ChrW$(9))) Then Value = ""
    If (Len(Value) = 0) Then
      ReadGivenConstants = "the value of " & Name & " must be a whole number written in digits, with - in front or not, from " & TypeSmallest(TYPE_LONGLONG) & _
        " to " & TypeLargest(TYPE_LONGLONG) & "."
      Exit Function
    End If
    If (FindGiven(Seen, FoldName(Name)) <> 0) Then
      Offset = NameStart
      ReadGivenConstants = "the constant " & Name & " is given twice."
      Exit Function
    End If
    AddGiven Seen, FoldName(Name), ""
    AddGivenText Buffer, Used, FoldName(Name) & "=" & WholeToDecimal(Value) & ":"
    Position = PastBlanks(Text, Position)
    If (Position > Len(Text)) Then Exit Do
    If (Mid$(Text, Position, 1) <> ":") Then
      Offset = Position
      ReadGivenConstants = ": is expected between two constants (A = 1 : B = 2), or the end after the last one."
      Exit Function
    End If
    Position = (Position + 1)
  Loop
  Given = Left$(Buffer, Used)
End Function

'Returns the given constants Given with those of Over put over them: one of Over replaces one of Given of its name
'(the command line's -d over the project's CondComp, as VB6's /d). Over's names are in a table by their hashes, so the
'time grows with the two texts' lengths alone.
Public Function MergedGivenConstants(ByVal Given As String, ByVal Over As String) As String
  Dim Position As Long
  Dim Equals As Long
  Dim Finish As Long
  Dim Table As ConditionalState   'only its table of given constants: Over's
  Dim Buffer As String
  Dim Used As Long

  FillGivenTable Table, Over
  Position = 1
  Do While (Position <= Len(Given))
    Equals = InStr(Position, Given, "=")
    Finish = InStr(Equals, Given, ":")
    If (FindGiven(Table, Mid$(Given, Position, (Equals - Position))) = 0) Then AddGivenText Buffer, Used, Mid$(Given, Position, ((Finish - Position) + 1))
    Position = (Finish + 1)
  Loop
  MergedGivenConstants = Left$(Buffer, Used) & Over
End Function

'Adds Text to the text in Buffer, of which Used characters are used; Buffer grows by doubling, so a long list of given
'constants is not copied again for each one.
Private Sub AddGivenText(ByRef Buffer As String, ByRef Used As Long, ByVal Text As String)
  If (Len(Text) = 0) Then Exit Sub
  If ((Used + Len(Text)) > Len(Buffer)) Then Buffer = Buffer & Space$((Len(Buffer) + Len(Text)))
  Mid$(Buffer, (Used + 1), Len(Text)) = Text
  Used = (Used + Len(Text))
End Sub

'Puts the given constants of Given ("name=value:" for each, SourceUnit.ConditionalConstants) in Table's table of given
'constants (AddGiven); a later one of a name is found before an earlier one.
Private Sub FillGivenTable(Table As ConditionalState, ByVal Given As String)
  Dim Position As Long
  Dim Equals As Long
  Dim Finish As Long

  Position = 1
  Do While (Position <= Len(Given))
    Equals = InStr(Position, Given, "=")
    Finish = InStr(Equals, Given, ":")
    AddGiven Table, Mid$(Given, Position, (Equals - Position)), Mid$(Given, (Equals + 1), ((Finish - Equals) - 1))
    Position = (Finish + 1)
  Loop
  Table.GivenReady = True
End Sub

'Adds the given constant Name (folded) of Value (decimal text) to Table's table of given constants (ConditionalState's
'Given fields). The table has as many buckets as room for names and doubles both together, so a bucket holds about one.
Private Sub AddGiven(Table As ConditionalState, ByVal Name As String, ByVal Value As String)
  Dim Bucket As Long
  Dim Index As Long

  If (Table.GivenCount = 0) Then
    ReDim Table.GivenNames(1 To 16) As String
    ReDim Table.GivenValues(1 To 16) As String
    ReDim Table.GivenNext(1 To 16) As Long
    ReDim Table.GivenBuckets(0 To 15) As Long
  ElseIf (Table.GivenCount = UBound(Table.GivenNames)) Then
    ReDim Preserve Table.GivenNames(1 To (Table.GivenCount * 2)) As String
    ReDim Preserve Table.GivenValues(1 To (Table.GivenCount * 2)) As String
    ReDim Preserve Table.GivenNext(1 To (Table.GivenCount * 2)) As Long
    ReDim Table.GivenBuckets(0 To ((Table.GivenCount * 2) - 1)) As Long
    'The names already in go into the new buckets, first to last, so a later one of a name is still found first.
    For Index = 1 To Table.GivenCount
      Bucket = (HashOf(Table.GivenNames(Index)) And UBound(Table.GivenBuckets))
      Table.GivenNext(Index) = Table.GivenBuckets(Bucket)
      Table.GivenBuckets(Bucket) = Index
    Next Index
  End If
  Table.GivenCount = (Table.GivenCount + 1)
  Table.GivenNames(Table.GivenCount) = Name
  Table.GivenValues(Table.GivenCount) = Value
  Bucket = (HashOf(Name) And UBound(Table.GivenBuckets))
  Table.GivenNext(Table.GivenCount) = Table.GivenBuckets(Bucket)
  Table.GivenBuckets(Bucket) = Table.GivenCount
End Sub

'Returns the number of the given constant Name (folded) in Table's table of given constants (AddGiven), or 0.
Private Function FindGiven(Table As ConditionalState, ByVal Name As String) As Long
  Dim Index As Long

  If (Table.GivenCount = 0) Then Exit Function
  Index = Table.GivenBuckets(HashOf(Name) And UBound(Table.GivenBuckets))
  Do While (Index <> 0)
    If (Table.GivenNames(Index) = Name) Then
      FindGiven = Index
      Exit Function
    End If
    Index = Table.GivenNext(Index)
  Loop
End Function

'Returns the value (decimal text) of the given constant Name (folded) in the unit's given constants (State.Given), or
'"". The first one looked up puts them in State's table (FillGivenTable), once for the unit.
Private Function GivenConstant(State As ConditionalState, ByVal Name As String) As String
  Dim Found As Long

  If Not State.GivenReady Then FillGivenTable State, State.Given
  Found = FindGiven(State, Name)
  If (Found <> 0) Then GivenConstant = State.GivenValues(Found)
End Function

'Tells whether a character can be part of a given constant's name (its first: a letter or one beyond ASCII).
Private Function IsGivenNamePart(ByVal Char As String, ByVal IsFirst As Boolean) As Boolean
  Dim Code As Long

  If (Len(Char) = 0) Then Exit Function
  Code = (AscW(Char) And &HFFFF&)
  If (((Code >= 65) And (Code <= 90)) Or ((Code >= 97) And (Code <= 122)) Or (Code >= 128)) Then
    IsGivenNamePart = Not IsInvisible(Code)
  ElseIf Not IsFirst Then
    IsGivenNamePart = (((Code >= 48) And (Code <= 57)) Or (Code = 95))
  End If
End Function

'Returns the first place from Position on in Text that is no space or tab. Text is taken by reference: a copy for each
'call would make reading a long CondComp take time that grows with its length squared.
Private Function PastBlanks(Text As String, ByVal Position As Long) As Long
  Do While (Position <= Len(Text))
    If ((Mid$(Text, Position, 1) <> " ") And (Mid$(Text, Position, 1) <> ChrW$(9))) Then Exit Do
    Position = (Position + 1)
  Loop
  PastBlanks = Position
End Function

'Returns the directive word (folded: "if", "elseif", "else", "end", "endif" or "const") of the line whose first
'character that is no space or tab is at Position, or "" when it is no directive.
Private Function DirectiveWordAt(Unit As SourceUnit, ByVal Position As Long) As String
  Dim Start As Long
  Dim Word As String

  If (Position >= Unit.TextLength) Then Exit Function
  If (Unit.Text(Position) <> 35&) Then Exit Function
  Position = (Position + 1)
  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
    Position = (Position + 1)
  Loop
  Start = Position
  Do While (Position < Unit.TextLength)
    If ((Position - Start) > 6) Then Exit Function
    If Not IsAsciiLetter(Unit.Text(Position)) Then Exit Do
    Position = (Position + 1)
  Loop
  If ((Position - Start) < 2) Then Exit Function
  If (Position < Unit.TextLength) Then
    If IsPiecePart(Unit.Text(Position)) Then Exit Function
  End If
  Word = LCase$(CodePointsToText(Unit.Text, Start, (Position - Start)))
  Select Case Word
    Case "if", "elseif", "else", "end", "endif", "const"
      DirectiveWordAt = Word
  End Select
End Function

'Tells whether a code point is an ASCII letter.
Private Function IsAsciiLetter(ByVal Code As Long) As Boolean
  IsAsciiLetter = (((Code >= 65&) And (Code <= 90&)) Or ((Code >= 97&) And (Code <= 122&)))
End Function

'Reads and works out one directive line (Position on its #): its form is checked, then it is worked out. A line in a
'branch that is not compiled whose form is wrong is no directive and is passed over, as in VB6 (#If 0 Then, then #If
'with no Then, or #ElseIf with no Then after a branch that is not taken); where lines are compiled (the lines just before
'it are) it is an error, as in VB6 (measured 2026-12-24). Its value is worked out only where it can count
'(IsWorkedOutHere): a fault in a value that is not (1 / 0, 1E999, #99/99/9999#, more than MOST_DEPTH levels) is no error.
'Position, Line and LineStart end at the line's end (after its continuations). Returns False after recording an error.
Private Function RunDirective(Unit As SourceUnit, State As ConditionalState, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim Directive As DirectiveLine
  Dim Compiled As Boolean
  Dim Word As String

  Compiled = IsCompiledHere(State)
  Word = DirectiveWordAt(Unit, Position)
  If Not ReadDirectivePieces(Unit, Directive, Position, Line, LineStart) Then
    If Not Compiled Then
      RunDirective = True
      Exit Function
    End If
    ReportDirective Unit, Directive
    Exit Function
  End If
  Directive.Evaluate = False
  Directive.Apply = False
  If Not DoDirective(Unit, State, Directive, Word) Then
    If (Directive.IsFormProblem And Not Compiled) Then
      RunDirective = True
      Exit Function
    End If
    ReportDirective Unit, Directive
    Exit Function
  End If
  'Only the first branch whose condition is True counts (owner, 2026-12-23): a condition is worked out only where it can
  'choose a branch, and a #Const defines only where it is compiled. Elsewhere only its shape was read, above.
  Directive.Evaluate = IsWorkedOutHere(State, Word)
  Directive.Apply = True
  Directive.Cursor = 1
  Directive.Depth = 0
  If Not DoDirective(Unit, State, Directive, Word) Then
    ReportDirective Unit, Directive
    Exit Function
  End If
  RunDirective = True
End Function

'Tells whether a directive (Word) at the current place is worked out (owner, 2026-12-23: "only one branch taken. The
'first that matches." and "nothing inside a skipped condition should count"): an #If where its lines are compiled, an
'#ElseIf when the lines around its block are and no branch before it was taken, a #Const where it is compiled. Every
'other condition is not worked out, so a fault in it (Division by zero, an unknown function) is no error, and a #Const
'there defines nothing. #Else and #End If have nothing to work out.
Private Function IsWorkedOutHere(State As ConditionalState, ByVal Word As String) As Boolean
  Select Case Word
    Case "if", "const"
      IsWorkedOutHere = IsCompiledHere(State)
    Case "elseif"
      If (State.Depth > 0) Then IsWorkedOutHere = (State.ParentLive(State.Depth) And Not State.Taken(State.Depth))
  End Select
End Function

'Records a directive line's problem in the unit, at its piece (or at the line's end when it is past its last piece).
Private Sub ReportDirective(Unit As SourceUnit, Directive As DirectiveLine)
  If ((Directive.ProblemPiece >= 1) And (Directive.ProblemPiece <= Directive.Count)) Then
    SetError Unit, Directive.Problem, Directive.Pieces(Directive.ProblemPiece).Line, Directive.Pieces(Directive.ProblemPiece).Column
  ElseIf (Directive.ProblemLine > 0) Then
    SetError Unit, Directive.Problem, Directive.ProblemLine, Directive.ProblemColumn
  Else
    SetError Unit, Directive.Problem, Directive.EndLine, Directive.EndColumn
  End If
End Sub

'Records a problem of a directive line's form at a piece (past the last: at the line's end). Returns False.
Private Function FormProblem(Directive As DirectiveLine, ByVal Piece As Long, ByVal Text As String) As Boolean
  If (Len(Directive.Problem) = 0) Then
    Directive.Problem = Text
    Directive.ProblemPiece = Piece
    Directive.IsFormProblem = True
  End If
End Function

'Records a problem found while working a directive line out, at a piece. Returns False.
Private Function ValueProblem(Directive As DirectiveLine, ByVal Piece As Long, ByVal Text As String) As Boolean
  If (Len(Directive.Problem) = 0) Then
    Directive.Problem = Text
    Directive.ProblemPiece = Piece
    Directive.IsFormProblem = False
  End If
End Function

'Checks a directive line whose pieces are read (Word is its directive): its form, and with Directive.Evaluate its
'values; with Directive.Apply it also does what the line does to the blocks and the constants. Returns False after
'recording the problem in Directive.
Private Function DoDirective(Unit As SourceUnit, State As ConditionalState, Directive As DirectiveLine, ByVal Word As String) As Boolean
  Dim Value As ConditionalValue
  Dim Truth As Boolean
  Dim NamePiece As Long

  Directive.Cursor = 2
  Directive.PassedRest = False
  Select Case Word
    Case "if", "elseif"
      If (Word = "elseif") Then
        If (State.Depth = 0) Then
          DoDirective = FormStructure(Directive, "This #ElseIf has no #If before it: #ElseIf goes between #If and #End If (VB6: An #ElseIf, #Else, or #EndIf must be preceded by an #If clause).")
          Exit Function
        End If
        If State.SeenElse(State.Depth) Then
          DoDirective = FormStructure(Directive, "This #ElseIf comes after the block's #Else: #Else is the last branch of an #If block (VB6: An #ElseIf must be preceded by an #If or #ElseIf and followed by an #Else or #EndIf).")
          Exit Function
        End If
      End If
      If (Directive.Cursor > Directive.Count) Then
        DoDirective = FormProblem(Directive, Directive.Cursor, "#" & DirectiveTitle(Word) & " needs a condition after it, then Then (#If Win64 Then).")
        Exit Function
      End If
      If Not ReadExpression(State, Directive, Value) Then Exit Function
      If Not IsPieceWord(Directive, Directive.Cursor, "then") Then
        If (Directive.Cursor > Directive.Count) Then
          DoDirective = FormProblem(Directive, Directive.Cursor, "#" & DirectiveTitle(Word) & " needs Then at the end of its line (#If Win64 Then).")
        Else
          DoDirective = FormProblem(Directive, Directive.Cursor, "Then or the end of the condition is expected here; #" & DirectiveTitle(Word) & " ends with Then, and only a comment may follow it on its line.")
        End If
        Exit Function
      End If
      If (Directive.Cursor < Directive.Count) Then
        DoDirective = FormProblem(Directive, (Directive.Cursor + 1), "Nothing may follow Then on the line of #" & DirectiveTitle(Word) & " but a comment; the lines of the branch follow on lines of their own.")
        Exit Function
      End If
      If Directive.Apply Then
        'A condition that is not worked out chooses no branch.
        If Directive.Evaluate Then
          If Not ValueTruth(Directive, Value, 2, Truth) Then Exit Function
        End If
        If (Word = "if") Then
          PushBlock State, Truth, Directive.Pieces(1).Line, Directive.Pieces(1).Column
        Else
          State.Active(State.Depth) = (State.ParentLive(State.Depth) And Truth And Not State.Taken(State.Depth))
          If Truth Then State.Taken(State.Depth) = True
        End If
      End If
    Case "else"
      If (State.Depth = 0) Then
        DoDirective = FormStructure(Directive, "This #Else has no #If before it: #Else goes between #If and #End If (VB6: An #ElseIf, #Else, or #EndIf must be preceded by an #If clause).")
        Exit Function
      End If
      If State.SeenElse(State.Depth) Then
        DoDirective = FormStructure(Directive, "This #If block has an #Else already; it has only one, its last branch (VB6: An #Else clause must be preceded by an #If).")
        Exit Function
      End If
      If (Directive.Count >= Directive.Cursor) Then
        DoDirective = FormProblem(Directive, Directive.Cursor, "Nothing may follow #Else on its line but a comment.")
        Exit Function
      End If
      If Directive.Apply Then
        State.SeenElse(State.Depth) = True
        State.Active(State.Depth) = (State.ParentLive(State.Depth) And Not State.Taken(State.Depth))
        State.Taken(State.Depth) = True
      End If
    Case "end", "endif"
      If (Word = "end") Then
        If Not IsPieceWord(Directive, Directive.Cursor, "if") Then
          DoDirective = FormProblem(Directive, Directive.Cursor, "#End needs If after it: #End If ends an #If block.")
          Exit Function
        End If
        Directive.Cursor = (Directive.Cursor + 1)
      End If
      If (State.Depth = 0) Then
        DoDirective = FormStructure(Directive, "This #End If has no #If before it (VB6: An #ElseIf, #Else, or #EndIf must be preceded by an #If clause).")
        Exit Function
      End If
      If (Directive.Count >= Directive.Cursor) Then
        DoDirective = FormProblem(Directive, Directive.Cursor, "Nothing may follow #End If on its line but a comment.")
        Exit Function
      End If
      If Directive.Apply Then State.Depth = (State.Depth - 1)
    Case "const"
      NamePiece = Directive.Cursor
      If (NamePiece > Directive.Count) Then
        DoDirective = FormProblem(Directive, NamePiece, "#Const needs the constant's name after it, then = and its value (#Const Level = 2).")
        Exit Function
      End If
      If (Directive.Pieces(NamePiece).Kind <> PIECE_NAME) Then
        DoDirective = FormProblem(Directive, NamePiece, "The constant's name is expected here (#Const Level = 2) (VB6: Expected: identifier).")
        Exit Function
      End If
      If (IsKeyword(Directive.Pieces(NamePiece).Folded) Or IsReservedWord(Directive.Pieces(NamePiece).Folded)) Then
        DoDirective = FormProblem(Directive, NamePiece, Directive.Pieces(NamePiece).Value & " is a word of the language; a constant needs another name (VB6: Expected: identifier).")
        Exit Function
      End If
      If Not IsPieceSymbol(Directive, (NamePiece + 1), "=") Then
        DoDirective = FormProblem(Directive, (NamePiece + 1), "= is expected after the constant's name, then its value (#Const " & Directive.Pieces(NamePiece).Value & " = 2) (VB6: Expected: =).")
        Exit Function
      End If
      Directive.Cursor = (NamePiece + 2)
      If (Directive.Cursor > Directive.Count) Then
        DoDirective = FormProblem(Directive, Directive.Cursor, "The constant's value is expected after = (#Const " & Directive.Pieces(NamePiece).Value & " = 2).")
        Exit Function
      End If
      If Not ReadExpression(State, Directive, Value) Then Exit Function
      If (Directive.Cursor <= Directive.Count) Then
        DoDirective = FormProblem(Directive, Directive.Cursor, "The end of the line is expected here: #Const gives one constant its value (VB6: Expected: end of statement).")
        Exit Function
      End If
      'Only where it is compiled (IsWorkedOutHere): one in a branch that is not taken defines nothing.
      If (Directive.Apply And Directive.Evaluate) Then
        If Not DefineConstant(State, Directive, NamePiece, Value) Then Exit Function
      End If
  End Select
  DoDirective = True
End Function

'Records a problem with the blocks' structure (an #End If with no #If) at the directive's first piece. It counts as a
'problem of the line's form only in the first look (Evaluate False), so that it is not taken for a line that is no
'directive. Returns False.
Private Function FormStructure(Directive As DirectiveLine, ByVal Text As String) As Boolean
  Call ValueProblem(Directive, 1, Text)
End Function

'Returns a directive word as it is written in messages.
Private Function DirectiveTitle(ByVal Word As String) As String
  Select Case Word
    Case "if"
      DirectiveTitle = "If"
    Case "elseif"
      DirectiveTitle = "ElseIf"
    Case "else"
      DirectiveTitle = "Else"
    Case "const"
      DirectiveTitle = "Const"
    Case Else
      DirectiveTitle = "End If"
  End Select
End Function

'Opens an #If block: its first branch is compiled when Truth is and the lines around it are.
Private Sub PushBlock(State As ConditionalState, ByVal Truth As Boolean, ByVal Line As Long, ByVal Column As Long)
  Dim Live As Boolean

  Live = IsCompiledHere(State)
  If (State.Depth = State.Room) Then
    If (State.Room = 0) Then State.Room = 16 Else State.Room = (State.Room * 2)
    ReDim Preserve State.Active(1 To State.Room) As Boolean
    ReDim Preserve State.Taken(1 To State.Room) As Boolean
    ReDim Preserve State.ParentLive(1 To State.Room) As Boolean
    ReDim Preserve State.SeenElse(1 To State.Room) As Boolean
    ReDim Preserve State.IfLine(1 To State.Room) As Long
    ReDim Preserve State.IfColumn(1 To State.Room) As Long
  End If
  State.Depth = (State.Depth + 1)
  State.ParentLive(State.Depth) = Live
  State.Active(State.Depth) = (Live And Truth)
  State.Taken(State.Depth) = Truth
  State.SeenElse(State.Depth) = False
  State.IfLine(State.Depth) = Line
  State.IfColumn(State.Depth) = Column
End Sub

'Gives the module's #Const its value (a Variant); only a #Const that is compiled comes here (IsWorkedOutHere). A second
'one of a name in a module is refused (VB6: Duplicate definition); one of the name of a project's, the command line's or
'a predefined constant takes its place in the module. Returns False after recording the problem.
Private Function DefineConstant(State As ConditionalState, Directive As DirectiveLine, ByVal NamePiece As Long, Value As ConditionalValue) As Boolean
  Dim Found As Long
  Dim Bucket As Long
  Dim Index As Long

  Found = FindConstant(State, Directive.Pieces(NamePiece).Folded)
  If (Found <> 0) Then
    DefineConstant = ValueProblem(Directive, NamePiece, "The constant " & Directive.Pieces(NamePiece).Value & " has a #Const in this module already (line " & _
      CStr(State.DefinedLine(Found)) & "); a module gives each constant one value (VB6: Duplicate definition).")
    Exit Function
  End If
  'The table has as many buckets as room for names, and both double together (as AddGiven's), so a bucket holds about
  'one name however many the module has.
  If (State.Count = 0) Then
    ReDim State.Names(1 To 16) As String
    ReDim State.Values(1 To 16) As ConditionalValue
    ReDim State.DefinedLine(1 To 16) As Long
    ReDim State.NextInBucket(1 To 16) As Long
    ReDim State.Buckets(0 To 15) As Long
  ElseIf (State.Count = UBound(State.Names)) Then
    ReDim Preserve State.Names(1 To (State.Count * 2)) As String
    ReDim Preserve State.Values(1 To (State.Count * 2)) As ConditionalValue
    ReDim Preserve State.DefinedLine(1 To (State.Count * 2)) As Long
    ReDim Preserve State.NextInBucket(1 To (State.Count * 2)) As Long
    ReDim State.Buckets(0 To ((State.Count * 2) - 1)) As Long
    For Index = 1 To State.Count
      Bucket = (HashOf(State.Names(Index)) And UBound(State.Buckets))
      State.NextInBucket(Index) = State.Buckets(Bucket)
      State.Buckets(Bucket) = Index
    Next Index
  End If
  State.Count = (State.Count + 1)
  State.Names(State.Count) = Directive.Pieces(NamePiece).Folded
  State.Values(State.Count) = Value
  State.Values(State.Count).IsVariant = True
  State.DefinedLine(State.Count) = Directive.Pieces(NamePiece).Line
  Bucket = (HashOf(State.Names(State.Count)) And UBound(State.Buckets))
  State.NextInBucket(State.Count) = State.Buckets(Bucket)
  State.Buckets(Bucket) = State.Count
  DefineConstant = True
End Function

'Returns the number of the module's #Const of a name (folded), or 0.
Private Function FindConstant(State As ConditionalState, ByVal Folded As String) As Long
  Dim Index As Long

  If (State.Count = 0) Then Exit Function
  Index = State.Buckets(HashOf(Folded) And UBound(State.Buckets))
  Do While (Index <> 0)
    If (State.Names(Index) = Folded) Then
      FindConstant = Index
      Exit Function
    End If
    Index = State.NextInBucket(Index)
  Loop
End Function

'Gives the value of a constant's name (folded), as VB6 finds it: the module's #Const above, else the command line's or
'the project's, else a predefined one of the program's system (UBE and VBA7 True; Win32 1 and Win16 0 as VB6 has them,
'Win64, Linux and Mac True or False), else 0 (an Integer), as VB6 gives a name that has none.
Private Sub ConstantValue(State As ConditionalState, ByVal Folded As String, Value As ConditionalValue)
  Dim Found As Long
  Dim Given As String
  Dim Overflow As Boolean

  Found = FindConstant(State, Folded)
  If (Found <> 0) Then
    Value = State.Values(Found)
    Exit Sub
  End If
  Value.IsVariant = True
  Given = GivenConstant(State, Folded)
  If (Len(Given) > 0) Then
    Value.Value = WholeFromDecimal(Given, Overflow)
    Value.Kind = WholeKindFor(Value.Value, KIND_INTEGER)
    Exit Sub
  End If
  Value.Kind = KIND_BOOLEAN
  Select Case Folded
    Case "ube"
      Value.Value = WholeFromBoolean(True)
    Case "win64"
      Value.Value = WholeFromBoolean(State.Target = TARGET_WINDOWS)
    Case "linux"
      Value.Value = WholeFromBoolean(State.Target = TARGET_LINUX)
    Case "mac"
      Value.Value = WholeFromBoolean(False)
    Case "vba7"
      'True on every system (owner, 2026-12-23: "Yes, let's include VBA7."), so code written for 64-bit Office
      '(#If VBA7 Then Declare PtrSafe ... #Else ... #End If) takes its 64-bit branch; Declare takes PtrSafe (modParser).
      Value.Value = WholeFromBoolean(True)
    Case "win32"
      Value.Kind = KIND_INTEGER
      If (State.Target = TARGET_WINDOWS) Then Value.Value = WholeFromDecimal("1", Overflow) Else Value.Value = WholeZero()
    Case Else
      'Win16 among them: 0, as VB6 gives it.
      Value.Kind = KIND_INTEGER
      Value.Value = WholeZero()
  End Select
End Sub

'Reads the pieces of a directive line (Position on its #) up to its end, continuations (" _" at a line's end) joining
'the lines after it, a comment (' or Rem) ending it. Position, Line and LineStart end on its end. Returns False when a
'piece cannot be read (Directive's problem says why; Position still ends on the line's end).
Private Function ReadDirectivePieces(Unit As SourceUnit, Directive As DirectiveLine, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim Code As Long
  Dim Start As Long
  Dim Failed As Boolean

  Directive.Count = 0
  Directive.Problem = ""
  Directive.ProblemLine = 0
  Directive.SmallestPiece = 0
  ReDim Directive.Pieces(1 To 8) As DirectivePiece
  ReDim Directive.Levels(1 To MOST_DEPTH) As Long
  ReDim Directive.LevelPieces(1 To MOST_DEPTH) As Long
  'The # and the directive's word, as one name piece.
  Start = Position
  Position = (Position + 1)
  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
    Position = (Position + 1)
  Loop
  Code = Position
  Do While (Position < Unit.TextLength)
    If Not IsAsciiLetter(Unit.Text(Position)) Then Exit Do
    Position = (Position + 1)
  Loop
  AddPiece Unit, Directive, PIECE_NAME, Code, (Position - Code), Line, ((Start - LineStart) + 1)
  Do While (Position < Unit.TextLength)
    Code = Unit.Text(Position)
    If ((Code = 13&) Or (Code = 10&)) Then Exit Do
    If Failed Then
      'After a problem only the line's end is looked for (a continuation goes on to the next line).
      If ((Code = 95&) And IsLineGoingOn(Unit, Position)) Then
        Position = LineEndPast(Unit, LineEndAt(Unit, Position))
        Line = (Line + 1)
        LineStart = Position
      Else
        Position = (Position + 1)
      End If
    ElseIf ((Code = 32&) Or (Code = 9&)) Then
      Position = (Position + 1)
    ElseIf IsInvisible(Code) Then
      Failed = PieceProblem(Directive, Line, ((Position - LineStart) + 1), "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source.")
    ElseIf (Code = 39&) Then
      Failed = Not SkipCommentText(Unit, Directive, Position, Line, LineStart)
    ElseIf ((Code = 95&) And IsLineGoingOn(Unit, Position)) Then
      'The message is at the _, as for a code line (modLexer).
      Start = Position
      Position = LineEndPast(Unit, LineEndAt(Unit, Position))
      If IsBlankLine(Unit, Position) Then
        Failed = PieceProblem(Directive, Line, ((Start - LineStart) + 1), "This line ends in _, so it goes on in the next line, but the next line is empty (VB6: Syntax error).")
      End If
      Line = (Line + 1)
      LineStart = Position
    ElseIf (Code = 34&) Then
      Failed = Not ReadStringPiece(Unit, Directive, Position, Line, LineStart)
    ElseIf ((Code >= 48&) And (Code <= 57&)) Or ((Code = 46&) And IsDigitAt(Unit, (Position + 1))) Or ((Code = 38&) And IsRadixAt(Unit, (Position + 1))) Then
      Failed = Not ReadNumberPiece(Unit, Directive, Position, Line, LineStart)
    ElseIf (Code = 35&) Then
      Failed = Not ReadDatePiece(Unit, Directive, Position, Line, LineStart)
    ElseIf IsPieceStart(Code) Then
      Start = Position
      Do While (Position < Unit.TextLength)
        If Not IsPiecePart(Unit.Text(Position)) Then Exit Do
        If IsInvisible(Unit.Text(Position)) Then Exit Do
        Position = (Position + 1)
      Loop
      If (LCase$(CodePointsToText(Unit.Text, Start, (Position - Start))) = "rem") Then
        Failed = Not SkipCommentText(Unit, Directive, Position, Line, LineStart)
      Else
        AddPiece Unit, Directive, PIECE_NAME, Start, (Position - Start), Line, ((Start - LineStart) + 1)
        If (Position < Unit.TextLength) Then
          Select Case Unit.Text(Position)
            Case 37&, 38&, 33&, 35&, 64&, 36&
              Failed = PieceProblem(Directive, Line, ((Position - LineStart) + 1), "A constant of #If and #Const takes no type character.")
          End Select
        End If
      End If
    Else
      Select Case Code
        Case 40&, 41&, 42&, 43&, 44&, 45&, 47&, 92&, 94&, 38&, 61&
          AddPiece Unit, Directive, PIECE_SYMBOL, Position, 1, Line, ((Position - LineStart) + 1)
          Position = (Position + 1)
        Case 60&, 62&
          Start = Position
          Position = (Position + 1)
          If (Position < Unit.TextLength) Then
            If ((Unit.Text(Position) = 61&) Or ((Code = 60&) And (Unit.Text(Position) = 62&))) Then Position = (Position + 1)
          End If
          AddPiece Unit, Directive, PIECE_SYMBOL, Start, (Position - Start), Line, ((Start - LineStart) + 1)
        Case Else
          'Any other character (. : ; ! [) is a symbol of its own, which the directive's form refuses where it stands.
          AddPiece Unit, Directive, PIECE_SYMBOL, Position, 1, Line, ((Position - LineStart) + 1)
          Position = (Position + 1)
      End Select
    End If
  Loop
  Directive.EndLine = Line
  Directive.EndColumn = ((Position - LineStart) + 1)
  ReadDirectivePieces = Not Failed
End Function

'Records a problem of a directive line's text at a place: it is never a piece, so ProblemPiece is past them. Returns
'True (the line failed).
Private Function PieceProblem(Directive As DirectiveLine, ByVal Line As Long, ByVal Column As Long, ByVal Text As String) As Boolean
  Directive.Problem = Text
  Directive.ProblemPiece = 0
  Directive.IsFormProblem = True
  Directive.ProblemLine = Line
  Directive.ProblemColumn = Column
  PieceProblem = True
End Function

'Adds a piece to a directive line; a name's folded text is kept with it.
Private Sub AddPiece(Unit As SourceUnit, Directive As DirectiveLine, ByVal Kind As Long, ByVal Start As Long, ByVal Length As Long, ByVal Line As Long, ByVal Column As Long)
  If (Directive.Count = UBound(Directive.Pieces)) Then ReDim Preserve Directive.Pieces(1 To (Directive.Count * 2)) As DirectivePiece
  Directive.Count = (Directive.Count + 1)
  Directive.Pieces(Directive.Count).Kind = Kind
  Directive.Pieces(Directive.Count).Start = Start
  Directive.Pieces(Directive.Count).Length = Length
  Directive.Pieces(Directive.Count).Line = Line
  Directive.Pieces(Directive.Count).Column = Column
  Directive.Pieces(Directive.Count).Value = CodePointsToText(Unit.Text, Start, Length)
  Directive.Pieces(Directive.Count).ValueKind = 0
  Directive.Pieces(Directive.Count).NeedsMinus = False
  Directive.Pieces(Directive.Count).Fault = ""
  If (Kind = PIECE_NAME) Then Directive.Pieces(Directive.Count).Folded = FoldName(Directive.Pieces(Directive.Count).Value) Else Directive.Pieces(Directive.Count).Folded = ""
End Sub

'Reads a string in quotes ("" inside it is one quote) as a piece. Returns False after recording a problem.
Private Function ReadStringPiece(Unit As SourceUnit, Directive As DirectiveLine, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Start As Long
  Dim Code As Long
  Dim Units() As Long
  Dim Count As Long
  Dim Closed As Boolean

  Start = Position
  ReDim Units(0 To 15) As Long
  Position = (Position + 1)
  Do While (Position < Unit.TextLength)
    Code = Unit.Text(Position)
    If ((Code = 13&) Or (Code = 10&)) Then Exit Do
    If IsInvisible(Code) Then
      Call PieceProblem(Directive, Line, ((Position - LineStart) + 1), "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source, not even in a string.")
      Exit Function
    End If
    Position = (Position + 1)
    If (Code = 34&) Then
      If (Position >= Unit.TextLength) Then
        Closed = True
        Exit Do
      End If
      If (Unit.Text(Position) <> 34&) Then
        Closed = True
        Exit Do
      End If
      Position = (Position + 1)
    End If
    If (Count > UBound(Units)) Then ReDim Preserve Units(0 To (Count * 2)) As Long
    Units(Count) = Code
    Count = (Count + 1)
  Loop
  If Not Closed Then
    Call PieceProblem(Directive, Line, ((Start - LineStart) + 1), "This string has no closing quote.")
    Exit Function
  End If
  AddPiece Unit, Directive, PIECE_STRING, Start, (Position - Start), Line, ((Start - LineStart) + 1)
  Directive.Pieces(Directive.Count).Value = CodePointsToText(Units, 0, Count)
  Directive.Pieces(Directive.Count).ValueKind = KIND_STRING
  ReadStringPiece = True
End Function

'Reads a number (decimal with a point and an exponent, or &H or &O digits, a type character after it) as a piece: a
'whole number's type is VB6's (an Integer, a Long when it does not fit one; UBE goes on to a LongLong, a Long128, then a Double), a
'number with a point or an exponent a Double, ! a Single, # a Double, @ a Currency. Returns False after recording a
'problem.
Private Function ReadNumberPiece(Unit As SourceUnit, Directive As DirectiveLine, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Start As Long
  Dim Code As Long
  Dim Text As String
  Dim Value As String
  Dim TypeCode As Long
  Dim Problem As String
  Dim Bits As String
  Dim IsFloat As Boolean
  Dim IsBased As Boolean
  Dim Overflow As Boolean

  Start = Position
  If (Unit.Text(Position) = 38&) Then
    IsBased = True
    Position = (Position + 2)
    Do While (Position < Unit.TextLength)
      If ((Unit.Text((Start + 1)) = 72&) Or (Unit.Text((Start + 1)) = 104&)) Then
        If Not IsHexDigit(Unit.Text(Position)) Then Exit Do
      ElseIf ((Unit.Text(Position) < 48&) Or (Unit.Text(Position) > 55&)) Then
        Exit Do
      End If
      Position = (Position + 1)
    Loop
    If (Position = (Start + 2)) Then
      Call PieceProblem(Directive, Line, ((Start - LineStart) + 1), "&H and &O must be followed directly by their digits (&HFF, &O17).")
      Exit Function
    End If
  Else
    Do While (Position < Unit.TextLength)
      Code = Unit.Text(Position)
      If ((Code >= 48&) And (Code <= 57&)) Then
        Position = (Position + 1)
      ElseIf (Code = 46&) And Not IsFloat Then
        IsFloat = True
        Position = (Position + 1)
      Else
        Exit Do
      End If
    Loop
    If (Position < Unit.TextLength) Then
      Select Case Unit.Text(Position)
        Case 69&, 101&, 68&, 100&
          IsFloat = True
          Position = (Position + 1)
          If (Position < Unit.TextLength) Then
            If ((Unit.Text(Position) = 43&) Or (Unit.Text(Position) = 45&)) Then Position = (Position + 1)
          End If
          If Not IsDigitAt(Unit, Position) Then
            Call PieceProblem(Directive, Line, ((Start - LineStart) + 1), "The exponent of a number (E or D) must be followed by its digits (1E5, 2.5E-3).")
            Exit Function
          End If
          Do While (Position < Unit.TextLength)
            Code = Unit.Text(Position)
            If ((Code < 48&) Or (Code > 57&)) Then Exit Do
            Position = (Position + 1)
          Loop
      End Select
    End If
  End If
  If (Position < Unit.TextLength) Then
    Select Case Unit.Text(Position)
      Case 33&, 35&, 64&
        If Not IsBased Then
          IsFloat = True
          Position = (Position + 1)
        End If
      Case 37&
        Position = (Position + 1)
      Case 38&
        Position = (Position + 1)
        If (Position < Unit.TextLength) Then
          If (Unit.Text(Position) = 38&) Then Position = (Position + 1)
        End If
    End Select
  End If
  If (Position < Unit.TextLength) Then
    If IsPiecePart(Unit.Text(Position)) Or (Unit.Text(Position) = 46&) Then
      Call PieceProblem(Directive, Line, ((Start - LineStart) + 1), "This number is not written as a number is (12, 2.5, 1E3, &HFF, 5&).")
      Exit Function
    End If
  End If
  Text = CodePointsToText(Unit.Text, Start, (Position - Start))
  AddPiece Unit, Directive, PIECE_FLOAT, Start, (Position - Start), Line, ((Start - LineStart) + 1)
  If IsFloat Then
    If IsCurrencyText(Text) Then
      Problem = CurrencyValue(Text, Value)
      If (Len(Problem) = 0) Then
        Directive.Pieces(Directive.Count).Value = WholeFromDecimal(Value, Overflow)
        Directive.Pieces(Directive.Count).ValueKind = KIND_CURRENCY
      End If
    Else
      If (Left$(Text, 1) = ".") Then Text = "0" & Text
      Problem = FloatBits(Text, Bits)
      Directive.Pieces(Directive.Count).Value = Bits
      If IsSingleText(Text) Then Directive.Pieces(Directive.Count).ValueKind = KIND_SINGLE Else Directive.Pieces(Directive.Count).ValueKind = KIND_DOUBLE
    End If
  Else
    Problem = ReadNumber(Text, Value, TypeCode)
    If (Len(Problem) = 0) Then
      Directive.Pieces(Directive.Count).Kind = PIECE_WHOLE
      Directive.Pieces(Directive.Count).Value = WholeFromDecimal(Value, Overflow)
      Select Case TypeCode
        Case TYPE_INTEGER
          Directive.Pieces(Directive.Count).ValueKind = KIND_INTEGER
        Case TYPE_LONG
          Directive.Pieces(Directive.Count).ValueKind = KIND_LONG
        Case TYPE_LONGLONG
          Directive.Pieces(Directive.Count).ValueKind = KIND_LONGLONG
        Case Else
          'Beyond a LongLong: a Long128, as in code (LANGUAGE.md, Long128).
          Directive.Pieces(Directive.Count).ValueKind = KIND_LONG128
          If Overflow Then
            If (Value = TypeSmallestMagnitude(TYPE_LONG128)) Then
              'One beyond the largest Long128: the smallest Long128 when a minus sign takes it (IsSmallestAfterMinus),
              'as in code (modCheck, CheckNumberValue); anywhere else too large (ReadOperand).
              Directive.Pieces(Directive.Count).Value = WholeFromDecimal(TypeSmallest(TYPE_LONG128), Overflow)
              Directive.Pieces(Directive.Count).NeedsMinus = True
            Else
              'Beyond a Long128: the message code gives (modCheck, CheckNumberValue).
              Problem = TooLargeWholeNumber(Value)
            End If
          End If
      End Select
    End If
  End If
  'A value it cannot have (too large for its type) is kept on the piece: an error only where the line is worked out
  '(ReadOperand), so in a line that is not, the line is still read for its shape (owner, 2026-12-23: "nothing inside a
  'skipped condition should count").
  If (Len(Problem) > 0) Then Directive.Pieces(Directive.Count).Fault = Problem
  ReadNumberPiece = True
End Function

'Returns the message for a whole number (Value, decimal text without leading zeros) beyond a Long128, as code gives it
'(modCheck, CheckNumberValue).
Private Function TooLargeWholeNumber(Value As String) As String
  Dim Shown As String

  If (Len(Value) > 30) Then Shown = Left$(Value, 30) & "..." Else Shown = Value
  TooLargeWholeNumber = "The number " & Shown & " is too large: whole numbers go from " & TypeSmallest(TYPE_LONG128) & " to " & _
    TypeLargest(TYPE_LONG128) & " (a Long128)."
End Function

'Reads a date in # signs (#1/2/2000#) as a piece, a Date. Returns False after recording a problem.
Private Function ReadDatePiece(Unit As SourceUnit, Directive As DirectiveLine, ByRef Position As Long, ByVal Line As Long, ByVal LineStart As Long) As Boolean
  Dim Finish As Long
  Dim Problem As String
  Dim Bits As String

  Finish = (Position + 1)
  Do While (Finish < Unit.TextLength)
    If ((Unit.Text(Finish) = 35&) Or (Unit.Text(Finish) = 13&) Or (Unit.Text(Finish) = 10&)) Then Exit Do
    Finish = (Finish + 1)
  Loop
  If (Finish >= Unit.TextLength) Then
    Problem = "A date is written between two # on one line (#2026-12-23#)."
  ElseIf (Unit.Text(Finish) <> 35&) Then
    Problem = "A date is written between two # on one line (#2026-12-23#)."
  End If
  If (Len(Problem) > 0) Then
    Call PieceProblem(Directive, Line, ((Position - LineStart) + 1), Problem)
    Exit Function
  End If
  AddPiece Unit, Directive, PIECE_FLOAT, Position, ((Finish - Position) + 1), Line, ((Position - LineStart) + 1)
  'A date that does not exist (#99/99/9999#) is kept on the piece, as a number too large is (ReadNumberPiece).
  Problem = DateLiteralValue(CodePointsToText(Unit.Text, Position, ((Finish - Position) + 1)), Bits)
  Directive.Pieces(Directive.Count).Fault = Problem
  Directive.Pieces(Directive.Count).Value = Bits
  Directive.Pieces(Directive.Count).ValueKind = KIND_DATE
  Position = (Finish + 1)
  ReadDatePiece = True
End Function

'Goes past a comment of a directive line up to its line's end (Position stops on it); a comment that ends in " _" goes
'on in the next line, as in VB6. Its characters are checked as the lexer checks a comment's: an invisible one is
'refused. Returns False after recording that problem in Directive (Position on the character).
Private Function SkipCommentText(Unit As SourceUnit, Directive As DirectiveLine, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim Finish As Long

  Do
    Finish = LineEndAt(Unit, Position)
    Do While (Position < Finish)
      If IsInvisible(Unit.Text(Position)) Then
        Call PieceProblem(Directive, Line, ((Position - LineStart) + 1), "The character " & CodePointName(Unit.Text(Position)) & _
          " is invisible or a special space; it is never allowed in UBE source, not even in a comment.")
        Exit Function
      End If
      Position = (Position + 1)
    Loop
    If Not EndsGoingOn(Unit, LineStart, Finish) Then Exit Do
    If (Finish >= Unit.TextLength) Then Exit Do
    Position = LineEndPast(Unit, Finish)
    Line = (Line + 1)
    LineStart = Position
  Loop
  SkipCommentText = True
End Function

'Passes over a line of a branch that is not compiled (Position at its start) up to its end, where Position stops: a
'line that ends in " _" goes on in the next one, as VB6 joins them there too (also inside a string or a comment). Its
'characters are not checked, as in VB6, but for those never allowed in UBE source (IsInvisible: invisible ones, special
'spaces, a zero byte), which give the lexer's message at their place (in a comment or a string, after a ' or a " on
'the line, it says so). A comment starts with ' or, as the lexer takes it, with the word Rem at a statement's start (the
'line's start, after a line number, a : or Else, but not Case Else; a continuation changes nothing; Remark is a name).
'Returns False after recording the error in the unit.
Private Function PassFalseLine(Unit As SourceUnit, ByRef Position As Long, ByRef Line As Long, ByRef LineStart As Long) As Boolean
  Dim Code As Long
  Dim InString As Boolean
  Dim InComment As Boolean
  Dim AtStatement As Boolean
  Dim AtLineStart As Boolean
  Dim AfterCase As Boolean
  Dim Finish As Long
  Dim Where As String

  AtStatement = True
  AtLineStart = True
  Do
    Do While (Position < Unit.TextLength)
      Code = Unit.Text(Position)
      Finish = (Position + 1)
      If ((Code < 32&) Or (Code > 126&)) Then
        If ((Code = 13&) Or (Code = 10&)) Then Exit Do
        If IsInvisible(Code) Then
          If InComment Then
            Where = ", not even in a comment"
          ElseIf InString Then
            Where = ", not even in a string"
          End If
          SetError Unit, "The character " & CodePointName(Code) & " is invisible or a special space; it is never allowed in UBE source" & Where & ".", Line, ((Position - LineStart) + 1)
          Exit Function
        End If
      End If
      If InComment Then
      ElseIf InString Then
        If (Code = 34&) Then InString = False
      ElseIf (Code = 34&) Then
        InString = True
        AtStatement = False
        AfterCase = False
        AtLineStart = False
      ElseIf (Code = 39&) Then
        InComment = True
      ElseIf (Code = 58&) Then
        AtStatement = True
        AfterCase = False
        AtLineStart = False
      ElseIf ((Code = 32&) Or (Code = 9&)) Then
      ElseIf ((Code = 95&) And IsLineGoingOn(Unit, Position)) Then
        'A continuation changes nothing: the next line goes on where this one stands.
      ElseIf IsPieceStart(Code) Then
        'A word: Rem at a statement's start starts a comment; Else (not Case Else) starts a statement.
        Do While (Finish < Unit.TextLength)
          If Not IsPiecePart(Unit.Text(Finish)) Then Exit Do
          If IsInvisible(Unit.Text(Finish)) Then Exit Do
          Finish = (Finish + 1)
        Loop
        If AtStatement Then InComment = IsWordAt(Unit, Position, Finish, "rem")
        AtStatement = (IsWordAt(Unit, Position, Finish, "else") And Not AfterCase)
        AfterCase = IsWordAt(Unit, Position, Finish, "case")
        AtLineStart = False
      ElseIf (AtLineStart And (Code >= 48&) And (Code <= 57&)) Then
        'A line number: a statement starts after it.
        Do While (Finish < Unit.TextLength)
          If ((Unit.Text(Finish) < 48&) Or (Unit.Text(Finish) > 57&)) Then Exit Do
          Finish = (Finish + 1)
        Loop
        AtLineStart = False
      Else
        AtStatement = False
        AfterCase = False
        AtLineStart = False
      End If
      Position = Finish
    Loop
    If Not EndsGoingOn(Unit, LineStart, Position) Then Exit Do
    If (Position >= Unit.TextLength) Then Exit Do
    Position = LineEndPast(Unit, Position)
    Line = (Line + 1)
    LineStart = Position
    InString = False
  Loop
  PassFalseLine = True
End Function

'Tells whether the word from Start up to Finish (not included) is Word (lowercase ASCII letters), in any case.
Private Function IsWordAt(Unit As SourceUnit, ByVal Start As Long, ByVal Finish As Long, ByVal Word As String) As Boolean
  Dim Index As Long

  If ((Finish - Start) <> Len(Word)) Then Exit Function
  For Index = 1 To Len(Word)
    If ((Unit.Text((Start + Index) - 1) Or 32&) <> AscW(Mid$(Word, Index, 1))) Then Exit Function
  Next Index
  IsWordAt = True
End Function

'Returns where the line that Position is in ends: its CR or LF, or the text's end.
Private Function LineEndAt(Unit As SourceUnit, ByVal Position As Long) As Long
  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) = 13&) Or (Unit.Text(Position) = 10&)) Then Exit Do
    Position = (Position + 1)
  Loop
  LineEndAt = Position
End Function

'Returns the place after the line end at Position (CR LF, CR or LF); Position when there is none.
Private Function LineEndPast(Unit As SourceUnit, ByVal Position As Long) As Long
  LineEndPast = Position
  If (Position >= Unit.TextLength) Then Exit Function
  If (Unit.Text(Position) = 13&) Then
    LineEndPast = (Position + 1)
    If (LineEndPast < Unit.TextLength) Then
      If (Unit.Text(LineEndPast) = 10&) Then LineEndPast = (LineEndPast + 1)
    End If
  ElseIf (Unit.Text(Position) = 10&) Then
    LineEndPast = (Position + 1)
  End If
End Function

'Tells whether the text from Start up to the line end at Finish ends in " _" (a space or tab, _, then only spaces and
'tabs).
Private Function EndsGoingOn(Unit As SourceUnit, ByVal Start As Long, ByVal Finish As Long) As Boolean
  Dim Index As Long

  Index = (Finish - 1)
  Do While (Index >= Start)
    If ((Unit.Text(Index) <> 32&) And (Unit.Text(Index) <> 9&)) Then Exit Do
    Index = (Index - 1)
  Loop
  If (Index <= Start) Then Exit Function
  If (Unit.Text(Index) <> 95&) Then Exit Function
  EndsGoingOn = ((Unit.Text((Index - 1)) = 32&) Or (Unit.Text((Index - 1)) = 9&))
End Function

'Tells whether the _ at Position continues the line: a space or tab before it, only spaces and tabs after it.
Private Function IsLineGoingOn(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If (Position = 0) Then Exit Function
  If ((Unit.Text((Position - 1)) <> 32&) And (Unit.Text((Position - 1)) <> 9&)) Then Exit Function
  IsLineGoingOn = (LineEndAt(Unit, Position) = SkipBlanksAt(Unit, (Position + 1)))
End Function

'Returns the first place from Position on that is no space or tab.
Private Function SkipBlanksAt(Unit As SourceUnit, ByVal Position As Long) As Long
  Do While (Position < Unit.TextLength)
    If ((Unit.Text(Position) <> 32&) And (Unit.Text(Position) <> 9&)) Then Exit Do
    Position = (Position + 1)
  Loop
  SkipBlanksAt = Position
End Function

'Tells whether the line that starts at Position holds only spaces and tabs (or is the text's end).
Private Function IsBlankLine(Unit As SourceUnit, ByVal Position As Long) As Boolean
  IsBlankLine = (SkipBlanksAt(Unit, Position) = LineEndAt(Unit, Position))
End Function

'Tells whether a code point starts a name: a letter, or one beyond ASCII.
Private Function IsPieceStart(ByVal Code As Long) As Boolean
  IsPieceStart = (IsAsciiLetter(Code) Or (Code >= 128&))
End Function

'Tells whether a code point can be part of a name.
Private Function IsPiecePart(ByVal Code As Long) As Boolean
  IsPiecePart = (IsPieceStart(Code) Or ((Code >= 48&) And (Code <= 57&)) Or (Code = 95&))
End Function

'Tells whether the code point at Position is a decimal digit.
Private Function IsDigitAt(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If (Position < Unit.TextLength) Then IsDigitAt = ((Unit.Text(Position) >= 48&) And (Unit.Text(Position) <= 57&))
End Function

'Tells whether the code point at Position is H or O (after &, a hex or octal number).
Private Function IsRadixAt(Unit As SourceUnit, ByVal Position As Long) As Boolean
  If (Position < Unit.TextLength) Then
    Select Case Unit.Text(Position)
      Case 72&, 104&, 79&, 111&
        IsRadixAt = True
    End Select
  End If
End Function

'Tells whether a code point is a hex digit.
Private Function IsHexDigit(ByVal Code As Long) As Boolean
  IsHexDigit = (((Code >= 48&) And (Code <= 57&)) Or ((Code >= 65&) And (Code <= 70&)) Or ((Code >= 97&) And (Code <= 102&)))
End Function

'Tells whether piece Index is the name Word (folded).
Private Function IsPieceWord(Directive As DirectiveLine, ByVal Index As Long, ByVal Word As String) As Boolean
  If ((Index < 1) Or (Index > Directive.Count)) Then Exit Function
  If (Directive.Pieces(Index).Kind <> PIECE_NAME) Then Exit Function
  IsPieceWord = (Directive.Pieces(Index).Folded = Word)
End Function

'Tells whether piece Index is the symbol Symbol.
Private Function IsPieceSymbol(Directive As DirectiveLine, ByVal Index As Long, ByVal Symbol As String) As Boolean
  If ((Index < 1) Or (Index > Directive.Count)) Then Exit Function
  If (Directive.Pieces(Index).Kind <> PIECE_SYMBOL) Then Exit Function
  IsPieceSymbol = (Directive.Pieces(Index).Value = Symbol)
End Function

'Reads an expression from the cursor on (VB6's order of operators, lowest first: Imp, Eqv, Xor, Or, And, Not, the
'comparisons, &, + and -, Mod, \, * and /, the minus sign, ^) and, when Directive.Evaluate is True, works it out into
'Value. Returns False after recording the problem.
Private Function ReadExpression(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  ReadExpression = ReadLogical(State, Directive, Value, 1)
End Function

'Reads the operands joined by the logical operator of a level (1 Imp, 2 Eqv, 3 Xor, 4 Or, 5 And), from left to right.
Private Function ReadLogical(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue, ByVal Level As Long) As Boolean
  Dim Other As ConditionalValue
  Dim Word As String
  Dim Piece As Long

  Word = LogicalWord(Level)
  If (Level = 5) Then
    If Not ReadNot(State, Directive, Value) Then Exit Function
  ElseIf Not ReadLogical(State, Directive, Value, (Level + 1)) Then
    Exit Function
  End If
  Do While IsPieceWord(Directive, Directive.Cursor, Word)
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If (Level = 5) Then
      If Not ReadNot(State, Directive, Other) Then Exit Function
    ElseIf Not ReadLogical(State, Directive, Other, (Level + 1)) Then
      Exit Function
    End If
    If Directive.Evaluate Then
      If Not LogicalOperation(Directive, Piece, Word, Value, Other) Then Exit Function
    End If
  Loop
  ReadLogical = True
End Function

'Returns the logical operator of a level of ReadLogical.
Private Function LogicalWord(ByVal Level As Long) As String
  Select Case Level
    Case 1
      LogicalWord = "imp"
    Case 2
      LogicalWord = "eqv"
    Case 3
      LogicalWord = "xor"
    Case 4
      LogicalWord = "or"
    Case Else
      LogicalWord = "and"
  End Select
End Function

'Returns the name of a Single's, Double's or Date's type with "a" before it, for messages.
Private Function FloatKindTitle(ByVal Kind As Long) As String
  Select Case Kind
    Case KIND_SINGLE
      FloatKindTitle = "a Single"
    Case KIND_DATE
      FloatKindTitle = "a Date"
    Case Else
      FloatKindTitle = "a Double"
  End Select
End Function

'Returns a text without the spaces and tabs around it.
Private Function TrimBlanks(ByVal Text As String) As String
  Dim First As Long
  Dim Last As Long

  First = 1
  Last = Len(Text)
  Do While (First <= Last)
    If ((Mid$(Text, First, 1) <> " ") And (Mid$(Text, First, 1) <> ChrW$(9))) Then Exit Do
    First = (First + 1)
  Loop
  Do While (Last >= First)
    If ((Mid$(Text, Last, 1) <> " ") And (Mid$(Text, Last, 1) <> ChrW$(9))) Then Exit Do
    Last = (Last - 1)
  Loop
  TrimBlanks = Mid$(Text, First, ((Last - First) + 1))
End Function

'Reads a row of Nots (or none) and the comparison after them. Each Not counts, the last one first, as in VB6 (measured
'2026-12-24, scratchpad t301\fix2\vb6\n1: Not Not "5" is the Long 5, Not Not 2.5 the Long 2, Not Not Empty the Integer
'0) and as in code (modParser, ParseNot). After the first Not the value is a whole number, a Boolean or Null, whose type
'Not keeps and which two Nots give back (NotOperation: the bits turned over twice, a Byte's 255 - (255 - B)), so of a
'longer row only the last one (odd) or two (even) are worked out. The row is read in a loop and counts no level; a Not
'after an operator counts one (ReadOperand), as in code.
Private Function ReadNot(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim First As Long
  Dim Count As Long
  Dim Kept As Long
  Dim Made As Long

  First = Directive.Cursor
  Do While IsPieceWord(Directive, Directive.Cursor, "not")
    Count = (Count + 1)
    Directive.Cursor = (Directive.Cursor + 1)
  Loop
  If Not ReadComparison(State, Directive, Value) Then Exit Function
  Kept = Count
  If (Kept > 2) Then Kept = (2 - (Count Mod 2))
  If Directive.Evaluate Then
    Do While (Made < Kept)
      If Not NotOperation(Directive, ((First + Count) - (Made + 1)), Value) Then Exit Function
      Made = (Made + 1)
    Loop
  End If
  ReadNot = True
End Function

'Counts one more level (Kind, a LEVEL_; the cursor on the piece that opens it) of parentheses (a function's too), Nots
'after an operator or signs after ^ inside each other: each is read inside the one before, so the count keeps that
'within MOST_DEPTH. Past it, a line that is worked out gets the error (returns False); in a line that is not, it is no
'error (owner, 2026-12-23: "nothing inside a skipped condition should count"): the rest of its expression is read for
'its shape without recursion (ReadShapeRest, PassedRest), so its block ends never depend on how deep it goes. Returns
'False after recording a problem. A row of minus signs or of Nots is read in a loop and counts no level (ReadNegation,
'ReadNot).
Private Function Deeper(Directive As DirectiveLine, ByVal Kind As Long) As Boolean
  If (Directive.Depth >= MOST_DEPTH) Then
    If Directive.Evaluate Then
      Call ValueProblem(Directive, Directive.Cursor, "This expression has more than " & CStr(MOST_DEPTH) & " parentheses, Nots or signs after ^ inside each other.")
      Exit Function
    End If
    Directive.PassedRest = True
    Deeper = ReadShapeRest(Directive, Kind)
    Exit Function
  End If
  Directive.Depth = (Directive.Depth + 1)
  Directive.Levels(Directive.Depth) = Kind
  Directive.LevelPieces(Directive.Depth) = Directive.Cursor
  Deeper = True
End Function

'Reads the rest of an expression for its shape only, in a loop (no recursion), from a level past MOST_DEPTH (Kind, the
'cursor on the piece that opens it) to the expression's end, where the cursor stays (on Then, at the line's end, or on
'what cannot go on the expression): the same shape the expression's reading takes (ReadExpression and the routines it
'calls), with the same messages, the open levels (Directive.Levels) closed by the parentheses still to come. Returns
'False after recording a problem.
Private Function ReadShapeRest(Directive As DirectiveLine, ByVal Kind As Long) As Boolean
  Dim Kinds() As Long
  Dim Opens() As Long
  Dim Count As Long
  Dim Index As Long
  Dim Operand As Boolean    'a value is expected next (after a sign or a Not too)
  Dim Slot As Boolean       'at an argument's place of a call: it may be left out or named
  Dim ListStart As Boolean  'right after a call's "(": its list may end at once (Foo())
  Dim Chained As Boolean    'after a name or a call: a member or another list of arguments may follow
  Dim Piece As Long
  Dim Symbol As String
  Dim Folded As String

  ReDim Kinds(1 To 16) As Long
  ReDim Opens(1 To 16) As Long
  For Index = 1 To Directive.Depth
    If (Directive.Levels(Index) <> LEVEL_PREFIX) Then PushShapeLevel Kinds, Opens, Count, Directive.Levels(Index), Directive.LevelPieces(Index)
  Next Index
  Operand = True
  If (Kind <> LEVEL_PREFIX) Then
    If Not OpenShapeLevel(Directive, Kinds, Opens, Count, Kind, Slot, ListStart) Then Exit Function
  End If
  Do
    Piece = Directive.Cursor
    If Operand Then
      If (Piece > Directive.Count) Then
        ReadShapeRest = FormProblem(Directive, Piece, "A value is expected at the end of this line: the expression is not complete.")
        Exit Function
      End If
      Chained = False
      Select Case Directive.Pieces(Piece).Kind
        Case PIECE_WHOLE, PIECE_FLOAT, PIECE_STRING
          Directive.Cursor = (Piece + 1)
          Operand = False
        Case PIECE_SYMBOL
          Symbol = Directive.Pieces(Piece).Value
          If ((Symbol = "-") Or (Symbol = "+")) Then
            Directive.Cursor = (Piece + 1)
            Slot = False
          ElseIf (Symbol = "(") Then
            If Not OpenShapeLevel(Directive, Kinds, Opens, Count, LEVEL_GROUP, Slot, ListStart) Then Exit Function
          ElseIf (Slot And (Symbol = ",")) Then
            'An argument left out (Foo(, 1)); only the last one must be there.
            Directive.Cursor = (Piece + 1)
            ListStart = False
          ElseIf (Slot And ListStart And (Symbol = ")")) Then
            'Foo(): no arguments.
            Count = (Count - 1)
            Directive.Cursor = (Piece + 1)
            Operand = False
            Chained = True
          Else
            ReadShapeRest = FormProblem(Directive, Piece, "A value is expected here, not " & Symbol & ".")
            Exit Function
          End If
        Case Else
          Folded = Directive.Pieces(Piece).Folded
          If (Slot And IsNamedArgumentAt(Directive, Piece)) Then
            Directive.Cursor = (Piece + 3)
            Slot = False
          Else
            Select Case Folded
              Case "true", "false", "empty", "null", "nothing"
                Directive.Cursor = (Piece + 1)
                Operand = False
              Case "not"
                Directive.Cursor = (Piece + 1)
                Slot = False
              Case "abs", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cint", "clng", "clnglng", "clngptr", "csng", "cstr", "cvar", "cverr", "fix", "int", "len", "lenb", "sgn"
                If IsPieceSymbol(Directive, (Piece + 1), "(") Then
                  Directive.Cursor = (Piece + 1)
                  If Not OpenShapeLevel(Directive, Kinds, Opens, Count, LEVEL_KNOWN, Slot, ListStart) Then Exit Function
                ElseIf ((Folded = "len") Or (Folded = "lenb")) Then
                  ReadShapeRest = FormProblem(Directive, (Piece + 1), "( is expected after " & Directive.Pieces(Piece).Value & ": " & Directive.Pieces(Piece).Value & "(<text>).")
                  Exit Function
                Else
                  Directive.Cursor = (Piece + 1)
                  Operand = False
                End If
              Case Else
                If (IsKeyword(Folded) Or IsReservedWord(Folded)) Then
                  ReadShapeRest = FormProblem(Directive, Piece, "A value is expected here, not " & Directive.Pieces(Piece).Value & ".")
                  Exit Function
                End If
                Directive.Cursor = (Piece + 1)
                Operand = False
                Chained = True
            End Select
          End If
      End Select
    ElseIf (Chained And IsPieceSymbol(Directive, Piece, "(")) Then
      'A call's arguments (Foo(1), Foo(1)(2), A.B(1)).
      Operand = True
      If Not OpenShapeLevel(Directive, Kinds, Opens, Count, LEVEL_CALL, Slot, ListStart) Then Exit Function
    ElseIf (Chained And IsMemberAt(Directive, Piece)) Then
      Directive.Cursor = (Piece + 2)
    ElseIf IsOperatorPiece(Directive, Piece) Then
      Directive.Cursor = (Piece + 1)
      Operand = True
      Slot = False
    ElseIf (IsPieceSymbol(Directive, Piece, ")") And (Count > 0)) Then
      Count = (Count - 1)
      Directive.Cursor = (Piece + 1)
      Chained = (Kinds(Count + 1) = LEVEL_CALL)
    ElseIf (Count = 0) Then
      'The expression's end: what follows is read by the directive (Then, or nothing).
      ReadShapeRest = True
      Exit Function
    ElseIf (IsPieceSymbol(Directive, Piece, ",") And (Kinds(Count) = LEVEL_CALL)) Then
      Directive.Cursor = (Piece + 1)
      Operand = True
      Slot = True
      ListStart = False
    ElseIf (IsPieceSymbol(Directive, Piece, ",") And (Kinds(Count) = LEVEL_KNOWN)) Then
      ReadShapeRest = FormProblem(Directive, Piece, Directive.Pieces(Opens(Count) - 1).Value & " takes one value in its parentheses.")
      Exit Function
    Else
      ReadShapeRest = FormProblem(Directive, Piece, ") is expected here, to close the ( of column " & CStr(Directive.Pieces(Opens(Count)).Column) & ".")
      Exit Function
    End If
  Loop
End Function

'Opens a level of parentheses in ReadShapeRest (Kind, a LEVEL_; the cursor on its "("), which the cursor passes: the
'value of a group or of a function #If may use is expected, or a call's first argument (Slot, ListStart). Returns False
'after recording a problem (a function #If may use with nothing in its parentheses).
Private Function OpenShapeLevel(Directive As DirectiveLine, Kinds() As Long, Opens() As Long, ByRef Count As Long, ByVal Kind As Long, ByRef Slot As Boolean, ByRef ListStart As Boolean) As Boolean
  PushShapeLevel Kinds, Opens, Count, Kind, Directive.Cursor
  Directive.Cursor = (Directive.Cursor + 1)
  Slot = (Kind = LEVEL_CALL)
  ListStart = Slot
  If ((Kind = LEVEL_KNOWN) And IsPieceSymbol(Directive, Directive.Cursor, ")")) Then
    OpenShapeLevel = FormProblem(Directive, Directive.Cursor, Directive.Pieces(Directive.Cursor - 2).Value & " takes one value in its parentheses.")
    Exit Function
  End If
  OpenShapeLevel = True
End Function

'Adds a level of parentheses (Kind; Piece: its "(") to ReadShapeRest's list of open ones, which grows as needed.
Private Sub PushShapeLevel(Kinds() As Long, Opens() As Long, ByRef Count As Long, ByVal Kind As Long, ByVal Piece As Long)
  If (Count >= UBound(Kinds)) Then
    ReDim Preserve Kinds(1 To (UBound(Kinds) * 2)) As Long
    ReDim Preserve Opens(1 To (UBound(Opens) * 2)) As Long
  End If
  Count = (Count + 1)
  Kinds(Count) = Kind
  Opens(Count) = Piece
End Sub

'Tells whether piece Index is an operator between two values: Imp, Eqv, Xor, Or, And, Mod, a comparison, &, + - * / \
'or ^ (ReadExpression's).
Private Function IsOperatorPiece(Directive As DirectiveLine, ByVal Index As Long) As Boolean
  If ((Index < 1) Or (Index > Directive.Count)) Then Exit Function
  Select Case Directive.Pieces(Index).Kind
    Case PIECE_NAME
      Select Case Directive.Pieces(Index).Folded
        Case "imp", "eqv", "xor", "or", "and", "mod"
          IsOperatorPiece = True
      End Select
    Case PIECE_SYMBOL
      Select Case Directive.Pieces(Index).Value
        Case "=", "<>", "<", ">", "<=", ">=", "&", "+", "-", "*", "/", "\", "^"
          IsOperatorPiece = True
      End Select
  End Select
End Function

'Tells whether a named argument starts at piece Index of a call's arguments: a name, then := (Foo(A:=1), which VB6 reads
'as a call's shape too).
Private Function IsNamedArgumentAt(Directive As DirectiveLine, ByVal Index As Long) As Boolean
  If ((Index < 1) Or (Index > Directive.Count)) Then Exit Function
  If (Directive.Pieces(Index).Kind <> PIECE_NAME) Then Exit Function
  If Not IsPieceSymbol(Directive, (Index + 1), ":") Then Exit Function
  IsNamedArgumentAt = IsPieceSymbol(Directive, (Index + 2), "=")
End Function

'Tells whether a member follows a name or a call at piece Index: . or ! and a name (Foo.Bar, Foo!Bar, Foo(1).Bar), which
'VB6 reads as a value's shape (measured 2026-12-24, scratchpad t301\fix2\vb6, probes c38 and c40 to c45: Invalid use of
'object when it works it out).
Private Function IsMemberAt(Directive As DirectiveLine, ByVal Index As Long) As Boolean
  If Not (IsPieceSymbol(Directive, Index, ".") Or IsPieceSymbol(Directive, Index, "!")) Then Exit Function
  If ((Index + 1) > Directive.Count) Then Exit Function
  IsMemberAt = (Directive.Pieces(Index + 1).Kind = PIECE_NAME)
End Function

'Reads the comparisons (= <> < > <= >=), from left to right.
Private Function ReadComparison(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long
  Dim Symbol As String

  If Not ReadJoin(State, Directive, Value) Then Exit Function
  Do While (Directive.Cursor <= Directive.Count)
    If (Directive.Pieces(Directive.Cursor).Kind <> PIECE_SYMBOL) Then Exit Do
    Symbol = Directive.Pieces(Directive.Cursor).Value
    Select Case Symbol
      Case "=", "<>", "<", ">", "<=", ">="
      Case Else
        Exit Do
    End Select
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If Not ReadJoin(State, Directive, Other) Then Exit Function
    If Directive.Evaluate Then
      If Not CompareOperation(Directive, Piece, Symbol, Value, Other) Then Exit Function
    End If
  Loop
  ReadComparison = True
End Function

'Reads the operands joined by &.
Private Function ReadJoin(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long

  If Not ReadSum(State, Directive, Value) Then Exit Function
  Do While IsPieceSymbol(Directive, Directive.Cursor, "&")
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If Not ReadSum(State, Directive, Other) Then Exit Function
    If Directive.Evaluate Then
      If ErrorValueUsed(Directive, Piece, Value, Other) Then Exit Function
      JoinValues Value, Other
    End If
  Loop
  ReadJoin = True
End Function

'Reads the operands joined by + and -.
Private Function ReadSum(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long

  If Not ReadModulo(State, Directive, Value) Then Exit Function
  Do While (IsPieceSymbol(Directive, Directive.Cursor, "+") Or IsPieceSymbol(Directive, Directive.Cursor, "-"))
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If Not ReadModulo(State, Directive, Other) Then Exit Function
    If Directive.Evaluate Then
      If Not ArithmeticOperation(Directive, Piece, Directive.Pieces(Piece).Value, Value, Other) Then Exit Function
    End If
  Loop
  ReadSum = True
End Function

'Reads the operands joined by Mod.
Private Function ReadModulo(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long

  If Not ReadWholeDivision(State, Directive, Value) Then Exit Function
  Do While IsPieceWord(Directive, Directive.Cursor, "mod")
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If Not ReadWholeDivision(State, Directive, Other) Then Exit Function
    If Directive.Evaluate Then
      If Not WholeDivision(Directive, Piece, True, Value, Other) Then Exit Function
    End If
  Loop
  ReadModulo = True
End Function

'Reads the operands joined by \.
Private Function ReadWholeDivision(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long

  If Not ReadProduct(State, Directive, Value) Then Exit Function
  Do While IsPieceSymbol(Directive, Directive.Cursor, "\")
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If Not ReadProduct(State, Directive, Other) Then Exit Function
    If Directive.Evaluate Then
      If Not WholeDivision(Directive, Piece, False, Value, Other) Then Exit Function
    End If
  Loop
  ReadWholeDivision = True
End Function

'Reads the operands joined by * and /.
Private Function ReadProduct(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long

  If Not ReadNegation(State, Directive, Value) Then Exit Function
  Do While (IsPieceSymbol(Directive, Directive.Cursor, "*") Or IsPieceSymbol(Directive, Directive.Cursor, "/"))
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If Not ReadNegation(State, Directive, Other) Then Exit Function
    If Directive.Evaluate Then
      If Not ArithmeticOperation(Directive, Piece, Directive.Pieces(Piece).Value, Value, Other) Then Exit Function
    End If
  Loop
  ReadProduct = True
End Function

'Reads plus and minus signs and what follows them, or a power. Each minus sign negates, the last one first, as in VB6
'(measured in 0.0.299 fix 4: - - "abc" is Type mismatch in code and in #Const, - - "5" a Double), and a plus sign does
'nothing. The signs are read in a loop, and from four minus signs on only the last two or three negate (as many as the
'row has, odd or even), as in code (modParser, ParseSigned, says why that means the same): so a row of any length works,
'as in VB6. A row needs no recursion, so its signs count no level of MOST_DEPTH: that limit is on parentheses, Nots
'and signs after ^, which are read inside each other (Deeper).
Private Function ReadNegation(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim First As Long
  Dim Last As Long
  Dim Piece As Long
  Dim Minuses As Long
  Dim Kept As Long
  Dim Made As Long
  Dim SmallestSign As Long

  First = Directive.Cursor
  Do While (IsPieceSymbol(Directive, Directive.Cursor, "-") Or IsPieceSymbol(Directive, Directive.Cursor, "+"))
    If IsPieceSymbol(Directive, Directive.Cursor, "-") Then Minuses = (Minuses + 1)
    Directive.Cursor = (Directive.Cursor + 1)
  Loop
  Last = (Directive.Cursor - 1)
  Kept = Minuses
  If (Kept >= 4) Then Kept = (2 + (Minuses Mod 2))
  'The minus sign of the smallest Long128 is part of the number (its piece holds the negative value): the sign right
  'before it negates nothing.
  If (Last >= First) Then
    If IsPieceSymbol(Directive, Last, "-") Then
      If IsSmallestAfterMinus(Directive, Directive.Cursor) Then SmallestSign = Last
    End If
  End If
  If Not ReadPower(State, Directive, Value) Then Exit Function
  Piece = Last
  Do While (Made < Kept)
    If IsPieceSymbol(Directive, Piece, "-") Then
      If (Directive.Evaluate And (Piece <> SmallestSign)) Then
        If Not NegateValue(Directive, Piece, Value) Then Exit Function
      End If
      Made = (Made + 1)
    End If
    Piece = (Piece - 1)
  Loop
  ReadNegation = True
End Function

'Tells whether the operand at Piece, after a minus sign, is the smallest Long128 written with it: one beyond the largest
'Long128 (NeedsMinus), also in parentheses, and not the left side of ^ (-N ^ 2 is -(N ^ 2), also after a ^: 2 ^ -N ^ 2
'is 2 ^ -(N ^ 2)). Then that piece is the one the minus sign takes (SmallestPiece). The same as code allows it (modCheck,
'CheckNumberValue: the minus sign must work on the number itself).
Private Function IsSmallestAfterMinus(Directive As DirectiveLine, ByVal Piece As Long) As Boolean
  Dim Opened As Long
  Dim Number As Long
  Dim Index As Long

  Do While IsPieceSymbol(Directive, Piece, "(")
    Opened = (Opened + 1)
    Piece = (Piece + 1)
  Loop
  If (Piece > Directive.Count) Then Exit Function
  If Not Directive.Pieces(Piece).NeedsMinus Then Exit Function
  Number = Piece
  Piece = (Piece + 1)
  For Index = 1 To Opened
    If Not IsPieceSymbol(Directive, Piece, ")") Then Exit Function
    Piece = (Piece + 1)
  Next Index
  If IsPieceSymbol(Directive, Piece, "^") Then Exit Function
  Directive.SmallestPiece = Number
  IsSmallestAfterMinus = True
End Function

'Reads the operands joined by ^, from left to right (2 ^ 3 ^ 2 is 64, as in VB6). A sign after ^ takes the rest of the
'powers, as in code and VB6 (VB6, measured: 2 ^ -1 ^ 2 is 2 ^ -(1 ^ 2), 0.5): ReadNegation reads them.
Private Function ReadPower(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Other As ConditionalValue
  Dim Piece As Long

  If Not ReadOperand(State, Directive, Value) Then Exit Function
  Do While IsPieceSymbol(Directive, Directive.Cursor, "^")
    Piece = Directive.Cursor
    Directive.Cursor = (Directive.Cursor + 1)
    If (IsPieceSymbol(Directive, Directive.Cursor, "-") Or IsPieceSymbol(Directive, Directive.Cursor, "+")) Then
      'The signs and the rest of the powers are read inside this one: a level (Deeper).
      If Not Deeper(Directive, LEVEL_PREFIX) Then Exit Function
      If Directive.PassedRest Then
        ReadPower = True
        Exit Function
      End If
      If Not ReadNegation(State, Directive, Other) Then Exit Function
      Directive.Depth = (Directive.Depth - 1)
    Else
      If Not ReadOperand(State, Directive, Other) Then Exit Function
    End If
    If Directive.Evaluate Then
      If Not ArithmeticOperation(Directive, Piece, "^", Value, Other) Then Exit Function
    End If
  Loop
  ReadPower = True
End Function

'Reads an operand: a number, a string, a date, True, False, Empty, Null, a constant's name, one of the functions VB6
'allows there (Abs, CBool, CByte, CCur, CDate, CDbl, CInt, CLng, CSng, CStr, CVar, CVErr, Fix, Int, Len, LenB and Sgn; UBE's
'CLngLng and CLngPtr too) with one argument, an expression in parentheses, or Not and what follows it.
Private Function ReadOperand(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue) As Boolean
  Dim Piece As Long
  Dim Folded As String

  Piece = Directive.Cursor
  If (Piece > Directive.Count) Then
    ReadOperand = FormProblem(Directive, Piece, "A value is expected at the end of this line: the expression is not complete.")
    Exit Function
  End If
  Select Case Directive.Pieces(Piece).Kind
    Case PIECE_WHOLE, PIECE_FLOAT, PIECE_STRING
      'A value it cannot have is an error only where the line is worked out (owner, 2026-12-23: "nothing inside a
      'skipped condition should count"); elsewhere only the line's shape counts.
      If (Len(Directive.Pieces(Piece).Fault) > 0) Then
        If Directive.Evaluate Then
          ReadOperand = ValueProblem(Directive, Piece, Directive.Pieces(Piece).Fault)
          Exit Function
        End If
      End If
      If Directive.Pieces(Piece).NeedsMinus Then
        If (Directive.SmallestPiece <> Piece) Then
          If Directive.Evaluate Then
            ReadOperand = ValueProblem(Directive, Piece, TooLargeWholeNumber(TypeSmallestMagnitude(TYPE_LONG128)))
            Exit Function
          End If
        End If
        Directive.SmallestPiece = 0
      End If
      Value.Kind = Directive.Pieces(Piece).ValueKind
      Value.Value = Directive.Pieces(Piece).Value
      Value.IsVariant = False
      Directive.Cursor = (Piece + 1)
    Case PIECE_SYMBOL
      If (Directive.Pieces(Piece).Value <> "(") Then
        ReadOperand = FormProblem(Directive, Piece, "A value is expected here, not " & Directive.Pieces(Piece).Value & ".")
        Exit Function
      End If
      If Not Deeper(Directive, LEVEL_GROUP) Then Exit Function
      If Directive.PassedRest Then
        ReadOperand = True
        Exit Function
      End If
      Directive.Cursor = (Piece + 1)
      If Not ReadExpression(State, Directive, Value) Then Exit Function
      If Directive.PassedRest Then
        ReadOperand = True
        Exit Function
      End If
      If Not IsPieceSymbol(Directive, Directive.Cursor, ")") Then
        ReadOperand = FormProblem(Directive, Directive.Cursor, ") is expected here, to close the ( of column " & CStr(Directive.Pieces(Piece).Column) & ".")
        Exit Function
      End If
      Directive.Cursor = (Directive.Cursor + 1)
      Directive.Depth = (Directive.Depth - 1)
    Case Else
      Folded = Directive.Pieces(Piece).Folded
      Directive.Cursor = (Piece + 1)
      Select Case Folded
        Case "true", "false"
          Value.Kind = KIND_BOOLEAN
          Value.Value = WholeFromBoolean(Folded = "true")
          Value.IsVariant = False
        Case "empty"
          Value.Kind = KIND_EMPTY
          Value.Value = ""
          Value.IsVariant = True
        Case "null"
          Value.Kind = KIND_NULL
          Value.Value = ""
          Value.IsVariant = True
        Case "nothing"
          'Only where the line is worked out: a condition that is not is never an error (owner, 2026-12-23).
          If Directive.Evaluate Then
            ReadOperand = ValueProblem(Directive, Piece, "Nothing is no value of #If or #Const: they work out numbers, Booleans and strings (VB6: Invalid use of object).")
            Exit Function
          End If
        Case "not"
          'A Not after an operator (1 + Not 2) takes what follows it up to the next And, Or, Xor, Eqv or Imp, read inside
          'this operand: one level, however long its row of Nots, as in code (modParser, ParsePrimary).
          Directive.Cursor = Piece
          If Not Deeper(Directive, LEVEL_PREFIX) Then Exit Function
          If Directive.PassedRest Then
            ReadOperand = True
            Exit Function
          End If
          If Not ReadNot(State, Directive, Value) Then Exit Function
          Directive.Depth = (Directive.Depth - 1)
          ReadOperand = True
          Exit Function
        Case "abs", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cint", "clng", "clnglng", "clngptr", "csng", "cstr", "cvar", "cverr", "fix", "int", "len", "lenb", "sgn"
          If IsPieceSymbol(Directive, Directive.Cursor, "(") Then
            ReadOperand = ReadFunction(State, Directive, Value, Piece)
            Exit Function
          End If
          If (Folded = "len") Or (Folded = "lenb") Then
            ReadOperand = FormProblem(Directive, Directive.Cursor, "( is expected after " & Directive.Pieces(Piece).Value & ": " & Directive.Pieces(Piece).Value & "(<text>).")
            Exit Function
          End If
          ConstantValue State, Folded, Value
        Case Else
          If (IsKeyword(Folded) Or IsReservedWord(Folded)) Then
            ReadOperand = FormProblem(Directive, Piece, "A value is expected here, not " & Directive.Pieces(Piece).Value & ".")
            Exit Function
          End If
          If (IsPieceSymbol(Directive, Directive.Cursor, "(") Or IsMemberAt(Directive, Directive.Cursor)) Then
            'Where the line is not worked out, a call's arguments and a member are read for their shape, as any value (VB6
            'reads a directive line's shape before it works it out, measured 2026-12-24, scratchpad t301\fix2\vb6, probes
            'c1 to c45).
            If Not Directive.Evaluate Then
              ReadOperand = ReadNameShape(State, Directive)
              Exit Function
            End If
            If Not IsPieceSymbol(Directive, Directive.Cursor, "(") Then
              ReadOperand = ValueProblem(Directive, Piece, Directive.Pieces(Piece).Value & Directive.Pieces(Piece + 1).Value & Directive.Pieces(Piece + 2).Value & " cannot be used in #If or #Const: " & _
                "they work out numbers, Booleans and strings, not objects (VB6: Invalid use of object).")
              Exit Function
            End If
            ReadOperand = ValueProblem(Directive, Piece, Directive.Pieces(Piece).Value & " cannot be used in #If or #Const: they may use only Abs, CBool, CByte, CCur, CDate, CDbl, CInt, CLng, CLngLng, CLngPtr, " & _
              "CSng, CStr, CVar, CVErr, Fix, Int, Len, LenB and Sgn (VB6: Variable not defined).")
            Exit Function
          End If
          ConstantValue State, Folded, Value
      End Select
  End Select
  ReadOperand = True
End Function

'Reads what follows a name in a line that is not worked out, for its shape only (the cursor after the name, on a "(" or
'a member), as VB6 reads it (measured 2026-12-24, scratchpad t301\fix2\vb6, probes c1 to c45): the arguments of a call
'of a function #If and #Const cannot use, values separated by commas, any but the last one left out (Foo(, 1); Foo(,)
'and Foo(1, ) are errors), a named one (Foo(A:=1)) or none (Foo()); more lists after it (Foo(1)(2)); and members
'(Foo.Bar, Foo!Bar, Foo(1).Bar(2)). The cursor ends after the last of them. Returns False after recording a problem.
Private Function ReadNameShape(State As ConditionalState, Directive As DirectiveLine) As Boolean
  Dim OpenPiece As Long
  Dim Other As ConditionalValue

  Do
    If IsMemberAt(Directive, Directive.Cursor) Then
      Directive.Cursor = (Directive.Cursor + 2)
    ElseIf IsPieceSymbol(Directive, Directive.Cursor, "(") Then
      OpenPiece = Directive.Cursor
      If Not Deeper(Directive, LEVEL_CALL) Then Exit Function
      If Directive.PassedRest Then
        ReadNameShape = True
        Exit Function
      End If
      Directive.Cursor = (OpenPiece + 1)
      If Not IsPieceSymbol(Directive, Directive.Cursor, ")") Then
        Do
          If Not IsPieceSymbol(Directive, Directive.Cursor, ",") Then
            If IsNamedArgumentAt(Directive, Directive.Cursor) Then Directive.Cursor = (Directive.Cursor + 3)
            If Not ReadExpression(State, Directive, Other) Then Exit Function
            If Directive.PassedRest Then
              ReadNameShape = True
              Exit Function
            End If
            If Not IsPieceSymbol(Directive, Directive.Cursor, ",") Then Exit Do
          End If
          Directive.Cursor = (Directive.Cursor + 1)
        Loop
        If Not IsPieceSymbol(Directive, Directive.Cursor, ")") Then
          ReadNameShape = FormProblem(Directive, Directive.Cursor, ") is expected here, to close the ( of column " & CStr(Directive.Pieces(OpenPiece).Column) & ".")
          Exit Function
        End If
      End If
      Directive.Cursor = (Directive.Cursor + 1)
      Directive.Depth = (Directive.Depth - 1)
    Else
      Exit Do
    End If
  Loop
  ReadNameShape = True
End Function

'Reads a call of one of the functions #If and #Const may use (Piece: its name; ( follows it) and works it out.
Private Function ReadFunction(State As ConditionalState, Directive As DirectiveLine, Value As ConditionalValue, ByVal Piece As Long) As Boolean
  Dim OpenPiece As Long

  OpenPiece = (Piece + 1)
  If Not Deeper(Directive, LEVEL_KNOWN) Then Exit Function
  If Directive.PassedRest Then
    ReadFunction = True
    Exit Function
  End If
  Directive.Cursor = (OpenPiece + 1)
  If IsPieceSymbol(Directive, Directive.Cursor, ")") Then
    ReadFunction = FormProblem(Directive, Directive.Cursor, Directive.Pieces(Piece).Value & " takes one value in its parentheses.")
    Exit Function
  End If
  If Not ReadExpression(State, Directive, Value) Then Exit Function
  If Directive.PassedRest Then
    ReadFunction = True
    Exit Function
  End If
  If Not IsPieceSymbol(Directive, Directive.Cursor, ")") Then
    If IsPieceSymbol(Directive, Directive.Cursor, ",") Then
      ReadFunction = FormProblem(Directive, Directive.Cursor, Directive.Pieces(Piece).Value & " takes one value in its parentheses.")
    Else
      ReadFunction = FormProblem(Directive, Directive.Cursor, ") is expected here, to close the ( of column " & CStr(Directive.Pieces(OpenPiece).Column) & ".")
    End If
    Exit Function
  End If
  Directive.Cursor = (Directive.Cursor + 1)
  Directive.Depth = (Directive.Depth - 1)
  If Directive.Evaluate Then
    If Not FunctionValue(Directive, Piece, (OpenPiece + 1), Value) Then Exit Function
  End If
  ReadFunction = True
End Function

'---- Working values out ----

'Returns the smallest whole kind from Least on (Byte, Integer, Long, LongLong) that holds a whole number, or 0 when
'it is beyond a LongLong; from a Long128 on, a Long128 (every value of modWhole is one).
Private Function WholeKindFor(ByVal Value As String, ByVal Least As Long) As Long
  If (Least = KIND_LONG128) Then
    WholeKindFor = KIND_LONG128
    Exit Function
  End If
  If (Least = KIND_BYTE) Then
    If WholeIsBetween(Value, "0", "255") Then
      WholeKindFor = KIND_BYTE
      Exit Function
    End If
    Least = KIND_INTEGER
  End If
  If (Least = KIND_INTEGER) Then
    If WholeIsBetween(Value, TypeSmallest(TYPE_INTEGER), TypeLargest(TYPE_INTEGER)) Then
      WholeKindFor = KIND_INTEGER
      Exit Function
    End If
    Least = KIND_LONG
  End If
  If (Least = KIND_LONG) Then
    If WholeIsBetween(Value, TypeSmallest(TYPE_LONG), TypeLargest(TYPE_LONG)) Then
      WholeKindFor = KIND_LONG
      Exit Function
    End If
  End If
  If WholeIsBetween(Value, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG)) Then WholeKindFor = KIND_LONGLONG
End Function

'Tells whether a kind is a whole number (a Boolean counts as one, an Integer).
Private Function IsWholeKind(ByVal Kind As Long) As Boolean
  Select Case Kind
    Case KIND_BYTE, KIND_INTEGER, KIND_LONG, KIND_LONGLONG, KIND_LONG128, KIND_BOOLEAN
      IsWholeKind = True
  End Select
End Function

'Returns how large a whole kind is, for the type of an operation's result: Byte 1, Integer and Boolean 2, Long 3,
'LongLong 4, Long128 5.
Private Function WholeRank(ByVal Kind As Long) As Long
  Select Case Kind
    Case KIND_BYTE
      WholeRank = 1
    Case KIND_INTEGER, KIND_BOOLEAN, KIND_EMPTY
      WholeRank = 2
    Case KIND_LONG
      WholeRank = 3
    Case KIND_LONG128
      WholeRank = 5
    Case Else
      WholeRank = 4
  End Select
End Function

'Returns the whole kind of a rank (WholeRank).
Private Function KindOfRank(ByVal Rank As Long) As Long
  Select Case Rank
    Case 1
      KindOfRank = KIND_BYTE
    Case 2
      KindOfRank = KIND_INTEGER
    Case 3
      KindOfRank = KIND_LONG
    Case 4
      KindOfRank = KIND_LONGLONG
    Case Else
      KindOfRank = KIND_LONG128
  End Select
End Function

'Makes a whole number the result of an operation: of the kind of Rank, or the next larger one that holds it (as UBE
'keeps a constant's value and VB6 a Variant's). Below a Long128 (Rank 4 at most) it goes no further than a LongLong, as
'in code, where an operation is done in 128 bits only when a Long128 is on either side (LANGUAGE.md, Long128): beyond
'a LongLong a Double when one of the operands was a Variant (as VB6 makes a Variant beyond a Long), else an Overflow.
'A Long128 beyond 128 bits (Overflow) is an Overflow; the callers make a Variant's a Double first, as Whole holds no
'value then. Returns False after recording the problem.
Private Function SetWholeResult(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, ByVal Whole As String, ByVal Rank As Long, ByVal IsVariant As Boolean, ByVal Overflow As Boolean) As Boolean
  Dim Kind As Long
  Dim Title As String

  If Not Overflow Then Kind = WholeKindFor(Whole, KindOfRank(Rank))
  Value.IsVariant = IsVariant
  If (Kind = 0) Then
    If IsVariant And Not Overflow Then
      Value.Kind = KIND_DOUBLE
      Value.Value = FloatFromDecimal(WholeToDecimal(Whole), False)
      SetWholeResult = True
      Exit Function
    End If
    If (Rank = 5) Then Title = "a Long128" Else Title = "a LongLong"
    SetWholeResult = ValueProblem(Directive, Piece, "This is too large for " & Title & " while it is worked out (VB6: Overflow).")
    Exit Function
  End If
  Value.Kind = Kind
  Value.Value = Whole
  SetWholeResult = True
End Function

'Returns a value as text, as & and CStr make it: a String as it is, Empty and Null as "", True or False, a number as
'CStr writes it (UBE's form, with a point), a Date as UBE writes one.
Private Function ValueText(Value As ConditionalValue) As String
  Select Case Value.Kind
    Case KIND_STRING
      ValueText = Value.Value
    Case KIND_EMPTY, KIND_NULL
      ValueText = ""
    Case KIND_ERROR
      ValueText = "Error " & WholeToDecimal(Value.Value)
    Case KIND_BOOLEAN
      If WholeIsZero(Value.Value) Then ValueText = "False" Else ValueText = "True"
    Case KIND_SINGLE
      ValueText = FloatToText(Value.Value, 7)
    Case KIND_DOUBLE
      ValueText = FloatToText(Value.Value, 15)
    Case KIND_CURRENCY
      ValueText = CurrencyText(Value.Value)
    Case KIND_DATE
      ValueText = DateBitsText(Value.Value)
    Case Else
      ValueText = WholeToDecimal(Value.Value)
  End Select
End Function

'Joins two values as & does (Null and Empty are ""). The result is a String.
Private Sub JoinValues(Value As ConditionalValue, Other As ConditionalValue)
  Value.Value = ValueText(Value) & ValueText(Other)
  Value.IsVariant = (Value.IsVariant Or Other.IsVariant)
  Value.Kind = KIND_STRING
End Sub

'Reads a String as a number (a Double; &H and &O digits as a whole number), as a program reads one in arithmetic: spaces
'around it, a sign, digits with a point and an exponent. Returns False after recording a Type mismatch.
Private Function TextNumber(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue) As Boolean
  Dim Body As String
  Dim Negative As Boolean
  Dim Whole As String
  Dim Bits As String

  Body = TrimBlanks(Value.Value)
  If NumberTextBody(Body, Negative) Then
    If (Left$(Body, 1) = "&") Then
      If (BasedTextWhole(Body, Negative, Whole) = 0) Then
        Value.Kind = WholeKindFor(Whole, KIND_INTEGER)
        Value.Value = Whole
        TextNumber = True
        Exit Function
      End If
    ElseIf (Len(FloatBits(Body, Bits)) = 0) Then
      If Negative Then Bits = FloatNegate(Bits)
      Value.Kind = KIND_DOUBLE
      Value.Value = Bits
      TextNumber = True
      Exit Function
    End If
  End If
  TextNumber = ValueProblem(Directive, Piece, "The text """ & Shortened(Value.Value) & """ is no number, so it cannot be used here (VB6: Type mismatch).")
End Function

'Reads a String as a Currency (its 1/10000ths) from the text itself, as a program reads one (Strings.StringToCurrency;
'ConstantFromText): its digits rounded half to even at the fourth place after the point ("0.00005" is 0), &H and &O
'digits as a whole number. A text beyond the Currency's range is an Overflow when Typed; otherwise Beyond is set to 1
'or -1 by its sign and Value is left as it is. Returns False after recording a Type mismatch or an Overflow.
Private Function TextCurrency(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, ByVal Typed As Boolean, ByRef Beyond As Long) As Boolean
  Dim Number As ConditionalValue
  Dim Body As String
  Dim Negative As Boolean
  Dim Raw As String
  Dim Units As String
  Dim Overflow As Boolean

  Body = TrimBlanks(Value.Value)
  If Not NumberTextBody(Body, Negative) Then Body = "&"
  If (Left$(Body, 1) = "&") Then
    'No number (TextNumber records the Type mismatch), or &H or &O digits: a whole number.
    Number = Value
    If Not TextNumber(Directive, Piece, Number) Then Exit Function
    Negative = WholeIsNegative(Number.Value)
    Units = WholeMultiply(Number.Value, WholeFromDecimal("10000", Overflow), Overflow)
  Else
    'Decimal digits, read to 1/10000ths at once (beyond a Double too: "1E400" is an Overflow, VB6: error 6).
    If DecimalTextScaled(Body, 4, Raw) Then
      If Negative Then Raw = "-" & Raw
      Units = WholeFromDecimal(Raw, Overflow)
    Else
      Overflow = True
    End If
  End If
  If Not Overflow Then Overflow = Not WholeIsBetween(Units, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY))
  If Overflow Then
    If Typed Then
      TextCurrency = ValueProblem(Directive, Piece, "This is too large for a Currency (922337203685477.5807 at most) (VB6: Overflow).")
      Exit Function
    End If
    If Negative Then Beyond = -1 Else Beyond = 1
    TextCurrency = True
    Exit Function
  End If
  Value.Kind = KIND_CURRENCY
  Value.Value = Units
  TextCurrency = True
End Function

'Tells whether a text without the blanks around it (Body) reads as a number as TextNumber reads it: decimal digits
'within a Double's range, or &H or &O digits within 64 bits.
Private Function IsReadableNumber(ByVal Body As String) As Boolean
  Dim Negative As Boolean
  Dim Whole As String
  Dim Bits As String

  If Not NumberTextBody(Body, Negative) Then Exit Function
  If (Left$(Body, 1) = "&") Then
    IsReadableNumber = (BasedTextWhole(Body, Negative, Whole) = 0)
  Else
    IsReadableNumber = (Len(FloatBits(Body, Bits)) = 0)
  End If
End Function

'Returns a text cut to 40 characters for a message.
Private Function Shortened(ByVal Text As String) As String
  If (Len(Text) > 40) Then Shortened = Left$(Text, 40) & "..." Else Shortened = Text
End Function

'Makes an operand of arithmetic a number: Empty an Integer 0, a String what it reads as. Returns False after recording
'a problem.
Private Function MadeNumber(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue) As Boolean
  If ErrorValueUsed(Directive, Piece, Value, Value) Then Exit Function
  If (Value.Kind = KIND_EMPTY) Then
    Value.Kind = KIND_INTEGER
    Value.Value = WholeZero()
  ElseIf (Value.Kind = KIND_STRING) Then
    If Not TextNumber(Directive, Piece, Value) Then Exit Function
  End If
  MadeNumber = True
End Function

'Tells whether Value or Other is an error value (of CVErr), which no operation takes, after recording the Type mismatch
'at Piece. (VB6 itself stops with an access violation on some of them, measured 2026-12-23; a program gives error 13.)
Private Function ErrorValueUsed(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, Other As ConditionalValue) As Boolean
  If ((Value.Kind <> KIND_ERROR) And (Other.Kind <> KIND_ERROR)) Then Exit Function
  Call ValueProblem(Directive, Piece, "An error value (of CVErr) can only be kept in a #Const or made text with CStr; it is no number, Boolean or String (VB6: Type mismatch).")
  ErrorValueUsed = True
End Function

'Returns a number's value as a Double's bits (a Currency's divided by 10000).
Private Function DoubleBitsOf(Value As ConditionalValue) As String
  Dim Result As String

  Select Case Value.Kind
    Case KIND_SINGLE, KIND_DOUBLE, KIND_DATE
      DoubleBitsOf = Value.Value
    Case KIND_CURRENCY
      Call FloatArithmetic("/", FloatFromDecimal(WholeToDecimal(Value.Value), False), FloatFromDecimal("10000", False), False, Result)
      DoubleBitsOf = Result
    Case Else
      DoubleBitsOf = FloatFromDecimal(WholeToDecimal(Value.Value), False)
  End Select
End Function

'Makes a number a whole number, a Single, Double, Date or Currency rounded half to even as a program rounds it (2.5 is
'2). Returns False after recording an Overflow (beyond a LongLong).
Private Function MadeWhole(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue) As Boolean
  Dim Text As String
  Dim Overflow As Boolean

  Select Case Value.Kind
    Case KIND_SINGLE, KIND_DOUBLE, KIND_DATE
      If Not FloatToDecimal(Value.Value, Text) Then
        MadeWhole = ValueProblem(Directive, Piece, "This is too large to be made a whole number (a LongLong) (VB6: Overflow).")
        Exit Function
      End If
      Value.Value = WholeFromDecimal(Text, Overflow)
      Value.Kind = WholeKindFor(Value.Value, KIND_LONG)
    Case KIND_CURRENCY
      Value.Value = CurrencyRounded(Value.Value)
      Value.Kind = WholeKindFor(Value.Value, KIND_LONG)
  End Select
  If (Value.Kind = 0) Then
    MadeWhole = ValueProblem(Directive, Piece, "This is too large to be made a whole number (a LongLong) (VB6: Overflow).")
    Exit Function
  End If
  MadeWhole = True
End Function

'Makes a number a Currency (its 1/10000ths). Returns False after recording an Overflow.
Private Function MadeCurrency(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue) As Boolean
  Dim Text As String
  Dim Overflow As Boolean

  Select Case Value.Kind
    Case KIND_CURRENCY
    Case KIND_SINGLE, KIND_DOUBLE, KIND_DATE
      If FloatToCurrency(Value.Value, Text) Then Value.Value = WholeFromDecimal(Text, Overflow) Else Overflow = True
    Case Else
      Value.Value = WholeMultiply(Value.Value, WholeFromDecimal("10000", Overflow), Overflow)
  End Select
  If Not Overflow Then Overflow = Not WholeIsBetween(Value.Value, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY))
  If Overflow Then
    MadeCurrency = ValueProblem(Directive, Piece, "This is too large for a Currency (922337203685477.5807 at most) (VB6: Overflow).")
    Exit Function
  End If
  Value.Kind = KIND_CURRENCY
  MadeCurrency = True
End Function

'Works out + - * / or ^ (Operation) of two values into Value, as a program does with their types (VB6's rules for the
'type of the result; a whole number that grows past its type takes the next larger one). Returns False after recording
'the problem.
Private Function ArithmeticOperation(Directive As DirectiveLine, ByVal Piece As Long, ByVal Operation As String, Value As ConditionalValue, Other As ConditionalValue) As Boolean
  Dim IsVariant As Boolean
  Dim Kind As Long
  Dim Whole As String
  Dim Result As String
  Dim Overflow As Boolean
  Dim Code As Long
  Dim IsSmall As Boolean

  IsVariant = (Value.IsVariant Or Other.IsVariant)
  If ErrorValueUsed(Directive, Piece, Value, Other) Then Exit Function
  If ((Value.Kind = KIND_NULL) Or (Other.Kind = KIND_NULL)) Then
    Value.Kind = KIND_NULL
    Value.IsVariant = True
    ArithmeticOperation = True
    Exit Function
  End If
  If ((Operation = "+") And (Value.Kind = KIND_STRING) And (Other.Kind = KIND_STRING)) Then
    JoinValues Value, Other
    ArithmeticOperation = True
    Exit Function
  End If
  If Not MadeNumber(Directive, Piece, Value) Then Exit Function
  If Not MadeNumber(Directive, Piece, Other) Then Exit Function
  'The kind of the result, as VB6 types it.
  If (Operation = "^") Then
    Kind = KIND_DOUBLE
  ElseIf ((Value.Kind = KIND_DATE) Or (Other.Kind = KIND_DATE)) Then
    Kind = KIND_DOUBLE
    If (Operation = "+") Then
      Kind = KIND_DATE
    ElseIf (Operation = "-") Then
      If Not ((Value.Kind = KIND_DATE) And (Other.Kind = KIND_DATE)) Then Kind = KIND_DATE
    End If
  ElseIf ((Value.Kind = KIND_CURRENCY) Or (Other.Kind = KIND_CURRENCY)) Then
    Kind = KIND_CURRENCY
    If (Operation = "/") Then Kind = KIND_DOUBLE
    If (Operation = "*") Then
      If ((Value.Kind = KIND_SINGLE) Or (Value.Kind = KIND_DOUBLE) Or (Other.Kind = KIND_SINGLE) Or (Other.Kind = KIND_DOUBLE)) Then Kind = KIND_DOUBLE
    End If
  ElseIf ((Value.Kind = KIND_DOUBLE) Or (Other.Kind = KIND_DOUBLE)) Then
    Kind = KIND_DOUBLE
  ElseIf ((Value.Kind = KIND_SINGLE) Or (Other.Kind = KIND_SINGLE)) Then
    'A Single with a Single, Byte, Integer or Boolean stays a Single; with a Long or LongLong it is a Double (VB6).
    IsSmall = True
    If (Value.Kind <> KIND_SINGLE) Then IsSmall = (WholeRank(Value.Kind) <= 2)
    If (Other.Kind <> KIND_SINGLE) Then IsSmall = (IsSmall And (WholeRank(Other.Kind) <= 2))
    If IsSmall Then Kind = KIND_SINGLE Else Kind = KIND_DOUBLE
  ElseIf (Operation = "/") Then
    Kind = KIND_DOUBLE
  Else
    'Whole numbers: worked out exactly, the result of the larger type (a Boolean's an Integer).
    Select Case Operation
      Case "+"
        Whole = WholeAdd(Value.Value, Other.Value, Overflow)
      Case "-"
        Whole = WholeSubtract(Value.Value, Other.Value, Overflow)
      Case Else
        Whole = WholeMultiply(Value.Value, Other.Value, Overflow)
    End Select
    Code = WholeRank(Value.Kind)
    If (WholeRank(Other.Kind) > Code) Then Code = WholeRank(Other.Kind)
    If ((Code = 1) And ((Value.Kind <> KIND_BYTE) Or (Other.Kind <> KIND_BYTE))) Then Code = 2
    If Not (Overflow And IsVariant) Then
      ArithmeticOperation = SetWholeResult(Directive, Piece, Value, Whole, Code, IsVariant, Overflow)
      Exit Function
    End If
    'A Variant beyond a Long128: a Double, worked out as Doubles below.
    Kind = KIND_DOUBLE
  End If
  If (Kind = KIND_CURRENCY) Then
    If Not MadeCurrency(Directive, Piece, Value) Then Exit Function
    If (Operation = "*") Then
      'The other is no Single or Double: a whole number, as it is.
      If (Other.Kind = KIND_CURRENCY) Then
        Whole = CurrencyRounded(WholeMultiply(Value.Value, Other.Value, Overflow))
      Else
        Whole = WholeMultiply(Value.Value, Other.Value, Overflow)
      End If
    Else
      If Not MadeCurrency(Directive, Piece, Other) Then Exit Function
      If (Operation = "+") Then Whole = WholeAdd(Value.Value, Other.Value, Overflow) Else Whole = WholeSubtract(Value.Value, Other.Value, Overflow)
    End If
    If Not Overflow Then Overflow = Not WholeIsBetween(Whole, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY))
    If Overflow Then
      ArithmeticOperation = ValueProblem(Directive, Piece, "This is too large for a Currency while it is worked out (922337203685477.5807 at most; VB6: Overflow).")
      Exit Function
    End If
    Value.Kind = KIND_CURRENCY
    Value.Value = Whole
    Value.IsVariant = IsVariant
    ArithmeticOperation = True
    Exit Function
  End If
  'Singles and Doubles (a Date is one).
  If (Operation = "^") Then
    Code = FloatPowerAsProgram(DoubleBitsOf(Value), DoubleBitsOf(Other), Result)
  Else
    Code = FloatArithmetic(Operation, DoubleBitsOf(Value), DoubleBitsOf(Other), (Kind = KIND_SINGLE), Result)
  End If
  Select Case Code
    Case 0
    Case 11
      ArithmeticOperation = ValueProblem(Directive, Piece, "Division by zero.")
      Exit Function
    Case 5
      ArithmeticOperation = ValueProblem(Directive, Piece, "0 ^ a power below 0, or a number below 0 ^ a power that is no whole number (VB6: Invalid procedure call or argument).")
      Exit Function
    Case Else
      If ((Operation = "/") And FloatIsZero(DoubleBitsOf(Value))) Then
        ArithmeticOperation = ValueProblem(Directive, Piece, "0 / 0 has no value (VB6: Overflow).")
      Else
        ArithmeticOperation = ValueProblem(Directive, Piece, "This is too large for " & FloatKindTitle(Kind) & " while it is worked out (VB6: Overflow).")
      End If
      Exit Function
  End Select
  If (Kind = KIND_DATE) Then
    If Not IsDateInRange(Result) Then
      ArithmeticOperation = ValueProblem(Directive, Piece, "This is no date: a Date is from 0100-01-01 to 9999-12-31 (VB6: Overflow).")
      Exit Function
    End If
  End If
  Value.Kind = Kind
  Value.Value = Result
  Value.IsVariant = IsVariant
  ArithmeticOperation = True
End Function

'Tells whether a Double (its bits) is a date: above -657435 (the year 100) and below 2958466 (after 9999-12-31).
Private Function IsDateInRange(ByVal Bits As String) As Boolean
  IsDateInRange = ((FloatCompare(Bits, FloatFromDecimal("-657435", False)) > 0) And (FloatCompare(Bits, FloatFromDecimal("2958466", False)) < 0))
End Function

'Works out \ or Mod (IsModulo) of two values into Value: both made whole numbers first (rounded half to even), the
'result of the larger type. Returns False after recording the problem.
Private Function WholeDivision(Directive As DirectiveLine, ByVal Piece As Long, ByVal IsModulo As Boolean, Value As ConditionalValue, Other As ConditionalValue) As Boolean
  Dim IsVariant As Boolean
  Dim Quotient As String
  Dim Remainder As String
  Dim Failed As Boolean
  Dim Overflow As Boolean
  Dim Rank As Long

  IsVariant = (Value.IsVariant Or Other.IsVariant)
  If ErrorValueUsed(Directive, Piece, Value, Other) Then Exit Function
  If ((Value.Kind = KIND_NULL) Or (Other.Kind = KIND_NULL)) Then
    Value.Kind = KIND_NULL
    Value.IsVariant = True
    WholeDivision = True
    Exit Function
  End If
  If Not MadeNumber(Directive, Piece, Value) Then Exit Function
  If Not MadeNumber(Directive, Piece, Other) Then Exit Function
  If Not MadeWhole(Directive, Piece, Value) Then Exit Function
  If Not MadeWhole(Directive, Piece, Other) Then Exit Function
  WholeDivide Value.Value, Other.Value, Quotient, Remainder, Failed, Overflow
  If Failed Then
    WholeDivision = ValueProblem(Directive, Piece, "Division by zero.")
    Exit Function
  End If
  Rank = WholeRank(Value.Kind)
  If (WholeRank(Other.Kind) > Rank) Then Rank = WholeRank(Other.Kind)
  If ((Rank = 1) And ((Value.Kind <> KIND_BYTE) Or (Other.Kind <> KIND_BYTE))) Then Rank = 2
  If IsModulo Then
    WholeDivision = SetWholeResult(Directive, Piece, Value, Remainder, Rank, IsVariant, False)
  ElseIf (Overflow And IsVariant) Then
    'The smallest Long128 \ -1, in a Variant: a Double.
    Value.Value = FloatNegate(DoubleBitsOf(Value))
    Value.Kind = KIND_DOUBLE
    Value.IsVariant = True
    WholeDivision = True
  Else
    WholeDivision = SetWholeResult(Directive, Piece, Value, Quotient, Rank, IsVariant, Overflow)
  End If
End Function

'Works out the minus sign of a value. Returns False after recording the problem.
Private Function NegateValue(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue) As Boolean
  Dim Overflow As Boolean
  Dim Whole As String

  If ErrorValueUsed(Directive, Piece, Value, Value) Then Exit Function
  If (Value.Kind = KIND_NULL) Then
    NegateValue = True
    Exit Function
  End If
  If Not MadeNumber(Directive, Piece, Value) Then Exit Function
  Select Case Value.Kind
    Case KIND_SINGLE, KIND_DOUBLE, KIND_DATE
      Value.Value = FloatNegate(Value.Value)
      If (Value.Kind = KIND_DATE) Then
        If Not IsDateInRange(Value.Value) Then
          NegateValue = ValueProblem(Directive, Piece, "This is no date: a Date is from 0100-01-01 to 9999-12-31 (VB6: Overflow).")
          Exit Function
        End If
      End If
    Case KIND_CURRENCY
      Value.Value = WholeNegate(Value.Value, Overflow)
      If Not WholeIsBetween(Value.Value, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY)) Then
        NegateValue = ValueProblem(Directive, Piece, "This is too large for a Currency (922337203685477.5807 at most) (VB6: Overflow).")
        Exit Function
      End If
    Case Else
      Whole = WholeNegate(Value.Value, Overflow)
      If (Overflow And Value.IsVariant) Then
        'The smallest Long128, in a Variant: its opposite is a Double.
        Value.Value = FloatNegate(DoubleBitsOf(Value))
        Value.Kind = KIND_DOUBLE
        NegateValue = True
        Exit Function
      End If
      If (Value.Kind = KIND_BYTE) Then
        NegateValue = SetWholeResult(Directive, Piece, Value, Whole, 2, Value.IsVariant, Overflow)
      Else
        NegateValue = SetWholeResult(Directive, Piece, Value, Whole, WholeRank(Value.Kind), Value.IsVariant, Overflow)
      End If
      Exit Function
  End Select
  NegateValue = True
End Function

'Works out Not of a value: of a Boolean a Boolean, else of the whole number (a Byte stays a Byte). Returns False after
'recording the problem.
Private Function NotOperation(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue) As Boolean
  Dim Overflow As Boolean

  If ErrorValueUsed(Directive, Piece, Value, Value) Then Exit Function
  If (Value.Kind = KIND_NULL) Then
    NotOperation = True
    Exit Function
  End If
  If Not MadeNumber(Directive, Piece, Value) Then Exit Function
  If Not MadeWhole(Directive, Piece, Value) Then Exit Function
  If (Value.Kind = KIND_BYTE) Then
    Value.Value = WholeSubtract(WholeFromDecimal("255", Overflow), Value.Value, Overflow)
  Else
    Value.Value = WholeNot(Value.Value)
  End If
  NotOperation = True
End Function

'Works out And, Or, Xor, Eqv or Imp (Word) of two values: of two Booleans a Boolean, else of the whole numbers bit by
'bit, the result of the larger type. Null as VB6 has it: False And Null is False, True Or Null True, else Null.
'Returns False after recording the problem.
Private Function LogicalOperation(Directive As DirectiveLine, ByVal Piece As Long, ByVal Word As String, Value As ConditionalValue, Other As ConditionalValue) As Boolean
  Dim IsVariant As Boolean
  Dim Whole As String
  Dim Rank As Long
  Dim Overflow As Boolean
  Dim IsBoolean As Boolean

  IsVariant = (Value.IsVariant Or Other.IsVariant)
  If ErrorValueUsed(Directive, Piece, Value, Other) Then Exit Function
  If ((Value.Kind = KIND_NULL) Or (Other.Kind = KIND_NULL)) Then
    'Imp keeps its order (NullImplication): x Imp Null is Not x, Null Imp x is x, each Null where that is 0.
    If (Word = "imp") Then
      LogicalOperation = NullImplication(Directive, Piece, Value, Other)
      Exit Function
    End If
    If (Value.Kind = KIND_NULL) And (Other.Kind <> KIND_NULL) Then
      Value = Other
      Other.Kind = KIND_NULL
    End If
    If (Value.Kind <> KIND_NULL) Then
      If Not MadeNumber(Directive, Piece, Value) Then Exit Function
      If Not MadeWhole(Directive, Piece, Value) Then Exit Function
      If ((Word = "and") And WholeIsZero(Value.Value)) Then
        Value.IsVariant = True
        LogicalOperation = True
        Exit Function
      End If
      If ((Word = "or") And Not WholeIsZero(Value.Value)) Then
        Value.IsVariant = True
        LogicalOperation = True
        Exit Function
      End If
    End If
    Value.Kind = KIND_NULL
    Value.IsVariant = True
    LogicalOperation = True
    Exit Function
  End If
  IsBoolean = ((Value.Kind = KIND_BOOLEAN) And (Other.Kind = KIND_BOOLEAN))
  If Not MadeNumber(Directive, Piece, Value) Then Exit Function
  If Not MadeNumber(Directive, Piece, Other) Then Exit Function
  If Not MadeWhole(Directive, Piece, Value) Then Exit Function
  If Not MadeWhole(Directive, Piece, Other) Then Exit Function
  Select Case Word
    Case "and", "or", "xor"
      Whole = WholeBitwise(Value.Value, Other.Value, Word)
    Case "eqv"
      Whole = WholeNot(WholeBitwise(Value.Value, Other.Value, "xor"))
    Case Else
      Whole = WholeBitwise(WholeNot(Value.Value), Other.Value, "or")
  End Select
  If IsBoolean Then
    Value.Kind = KIND_BOOLEAN
    Value.Value = Whole
    Value.IsVariant = IsVariant
    LogicalOperation = True
    Exit Function
  End If
  Rank = WholeRank(Value.Kind)
  If (WholeRank(Other.Kind) > Rank) Then Rank = WholeRank(Other.Kind)
  If (Rank = 1) Then
    If ((Value.Kind <> KIND_BYTE) Or (Other.Kind <> KIND_BYTE)) Then
      Rank = 2
    Else
      'Eqv and Imp of two Bytes: the low 8 bits.
      Whole = WholeBitwise(Whole, WholeFromDecimal("255", Overflow), "and")
    End If
  End If
  LogicalOperation = SetWholeResult(Directive, Piece, Value, Whole, Rank, IsVariant, False)
End Function

'Works out Imp where one side is Null, into Value, as VB6 does (measured 2026-12-23): x Imp Null is Not x (0 Imp Null is
'-1, 5 Imp Null is -6) and Null Imp x is x (Null Imp 5 is 5), but Null where that would be 0. Returns False after recording a problem.
Private Function NullImplication(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, Other As ConditionalValue) As Boolean
  If (Value.Kind <> KIND_NULL) Then
    If Not MadeNumber(Directive, Piece, Value) Then Exit Function
    If Not MadeWhole(Directive, Piece, Value) Then Exit Function
    If Not WholeIsZero(WholeNot(Value.Value)) Then
      If (Value.Kind = KIND_BYTE) Then Value.Kind = KIND_INTEGER
      Value.Value = WholeNot(Value.Value)
      Value.IsVariant = True
      NullImplication = True
      Exit Function
    End If
  ElseIf (Other.Kind <> KIND_NULL) Then
    If Not MadeNumber(Directive, Piece, Other) Then Exit Function
    If Not MadeWhole(Directive, Piece, Other) Then Exit Function
    If Not WholeIsZero(Other.Value) Then
      Value = Other
      Value.IsVariant = True
      NullImplication = True
      Exit Function
    End If
  End If
  Value.Kind = KIND_NULL
  Value.Value = ""
  Value.IsVariant = True
  NullImplication = True
End Function

'Compares two values (Symbol: = <> < > <= >=) into Value, a Boolean, as VB6's conditional compilation compares them
'(measured 2026-12-23): two Strings as text that ignores case (the same on every PC: by Unicode's case folding, then
'character by character); two numbers by value; a String and a number as a program compares a typed value with a Variant:
'two typed ones as numbers (the String read as one), a Variant number with a typed String as text, a typed number with
'a Variant String as numbers when it reads as one (within a Double, or &H digits within 64 bits; VB6, measured
'2026-12-24, scratchpad t301\fix3\vb6\i2: a #Const "-1E400" is larger than 0@ and 0#), else the number is the
'smaller, as it is between two Variants. Empty is "" against a String, else 0; Null gives Null. Returns False after
'recording the problem.
Private Function CompareOperation(Directive As DirectiveLine, ByVal Piece As Long, ByVal Symbol As String, Value As ConditionalValue, Other As ConditionalValue) As Boolean
  Dim IsVariant As Boolean
  Dim Order As Long
  Dim Truth As Boolean
  Dim Body As String

  IsVariant = (Value.IsVariant Or Other.IsVariant)
  If ErrorValueUsed(Directive, Piece, Value, Other) Then Exit Function
  If ((Value.Kind = KIND_NULL) Or (Other.Kind = KIND_NULL)) Then
    Value.Kind = KIND_NULL
    Value.IsVariant = True
    CompareOperation = True
    Exit Function
  End If
  If (Value.Kind = KIND_EMPTY) And (Other.Kind = KIND_STRING) Then Value.Kind = KIND_STRING
  If (Other.Kind = KIND_EMPTY) And (Value.Kind = KIND_STRING) Then Other.Kind = KIND_STRING
  If ((Value.Kind = KIND_STRING) And (Other.Kind = KIND_STRING)) Then
    Order = TextOrder(Value.Value, Other.Value)
  ElseIf ((Value.Kind <> KIND_STRING) And (Other.Kind <> KIND_STRING)) Then
    If Not NumberOrder(Directive, Piece, Value, Other, Order) Then Exit Function
  ElseIf (Value.IsVariant And Other.IsVariant) Then
    If (Value.Kind = KIND_STRING) Then Order = 1 Else Order = -1
  ElseIf (Not Value.IsVariant) And (Not Other.IsVariant) Then
    'Two typed values: the String read as a number (a Boolean: True or False too), as a Currency against one.
    If Not TypedTextOrder(Directive, Piece, Value, Other, True, Order) Then Exit Function
  ElseIf ((Value.Kind = KIND_STRING) <> Value.IsVariant) Then
    'The String is the typed one: the Variant number is compared as text.
    Order = TextOrder(ValueText(Value), ValueText(Other))
  Else
    'The number is the typed one: as numbers when the String reads as one, else the number is the smaller.
    If (Value.Kind = KIND_STRING) Then Body = TrimBlanks(Value.Value) Else Body = TrimBlanks(Other.Value)
    If IsReadableNumber(Body) Then
      If Not TypedTextOrder(Directive, Piece, Value, Other, False, Order) Then Exit Function
    ElseIf (Value.Kind = KIND_STRING) Then
      Order = 1
    Else
      Order = -1
    End If
  End If
  Select Case Symbol
    Case "="
      Truth = (Order = 0)
    Case "<>"
      Truth = (Order <> 0)
    Case "<"
      Truth = (Order < 0)
    Case ">"
      Truth = (Order > 0)
    Case "<="
      Truth = (Order <= 0)
    Case Else
      Truth = (Order >= 0)
  End Select
  Value.Kind = KIND_BOOLEAN
  Value.Value = WholeFromBoolean(Truth)
  Value.IsVariant = IsVariant
  CompareOperation = True
End Function

'Compares a String with a number (or Boolean) as numbers: the String is read as one (against a Boolean, True and False
'are read too). Against a Currency the text itself is made a Currency (TextCurrency), as in code: a typed String
'against a typed Currency (Typed) beyond the Currency's range is an Overflow, a Variant String there larger or smaller
'by its sign (VB6, measured 2026-12-24, scratchpads t301\fix2\vb6\q1 and t301\fix3\vb6\i1: #If "922337203685478" > 1@
'is an Overflow, also in a Const; #If "0,00005" = 0@ is True on that PC, so is it with the text in a #Const, and a
'#Const "1E20" is larger than 0@). Sets Order. Returns False after recording a Type mismatch or an Overflow.
Private Function TypedTextOrder(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, Other As ConditionalValue, ByVal Typed As Boolean, ByRef Order As Long) As Boolean
  Dim Text As ConditionalValue
  Dim Number As ConditionalValue
  Dim Folded As String
  Dim Beyond As Long

  If (Value.Kind = KIND_STRING) Then
    Text = Value
    Number = Other
  Else
    Text = Other
    Number = Value
  End If
  Folded = LCase$(TrimBlanks(Text.Value))
  If ((Number.Kind = KIND_BOOLEAN) And ((Folded = "true") Or (Folded = "false"))) Then
    Text.Kind = KIND_BOOLEAN
    Text.Value = WholeFromBoolean(Folded = "true")
  ElseIf (Number.Kind = KIND_CURRENCY) Then
    If Not TextCurrency(Directive, Piece, Text, Typed, Beyond) Then Exit Function
    If (Beyond <> 0) Then
      If (Value.Kind = KIND_STRING) Then Order = Beyond Else Order = -Beyond
      TypedTextOrder = True
      Exit Function
    End If
  ElseIf Not TextNumber(Directive, Piece, Text) Then
    Exit Function
  End If
  If (Value.Kind = KIND_STRING) Then
    TypedTextOrder = NumberOrder(Directive, Piece, Text, Number, Order)
  Else
    TypedTextOrder = NumberOrder(Directive, Piece, Number, Text, Order)
  End If
End Function

'Compares two numbers (Empty is 0) by value: exactly when both are whole numbers or Currencies (a whole number with a
'Currency in 1/10000ths; but a Long128 with a Currency as Doubles), a Single or Double with a Currency as a Currency,
'else as Doubles. Sets Order. Returns True.
Private Function NumberOrder(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, Other As ConditionalValue, ByRef Order As Long) As Boolean
  Dim A As ConditionalValue
  Dim B As ConditionalValue
  Dim Overflow As Boolean

  A = Value
  B = Other
  If (A.Kind = KIND_EMPTY) Then
    A.Kind = KIND_INTEGER
    A.Value = WholeZero()
  End If
  If (B.Kind = KIND_EMPTY) Then
    B.Kind = KIND_INTEGER
    B.Value = WholeZero()
  End If
  If (IsWholeKind(A.Kind) And IsWholeKind(B.Kind)) Then
    Order = WholeCompare(A.Value, B.Value)
  ElseIf ((A.Kind = KIND_LONG128) Or (B.Kind = KIND_LONG128)) Then
    'A Long128 with a Currency compares as Doubles, as in a program (LANGUAGE.md, Long128).
    Order = FloatCompare(DoubleBitsOf(A), DoubleBitsOf(B))
  ElseIf ((IsWholeKind(A.Kind) Or (A.Kind = KIND_CURRENCY)) And (IsWholeKind(B.Kind) Or (B.Kind = KIND_CURRENCY))) Then
    'A whole number with a Currency: exactly, the whole number in 1/10000ths, so one past the Currency's range compares
    'too, as in a program (0.0.301: until then it was made a Currency first, an Overflow).
    If IsWholeKind(A.Kind) Then A.Value = WholeMultiply(A.Value, WholeFromDecimal("10000", Overflow), Overflow)
    If IsWholeKind(B.Kind) Then B.Value = WholeMultiply(B.Value, WholeFromDecimal("10000", Overflow), Overflow)
    Order = WholeCompare(A.Value, B.Value)
  ElseIf (((A.Kind = KIND_CURRENCY) And ((B.Kind = KIND_SINGLE) Or (B.Kind = KIND_DOUBLE))) Or ((B.Kind = KIND_CURRENCY) And ((A.Kind = KIND_SINGLE) Or (A.Kind = KIND_DOUBLE)))) Then
    'A Single or Double with a Currency: made a Currency, rounded half to even, as a program compares them (VB6,
    'measured 2026-12-24, scratchpad t301\fix2\vb6\q1a: #If 0.00001 > 0@ is False, #If 1E+20 > 1@ True); beyond the
    'Currency's range it is larger or smaller (FloatCurrencyOrderText), no Overflow.
    If (A.Kind <> KIND_CURRENCY) Then A.Value = WholeFromDecimal(FloatCurrencyOrderText(A.Value), Overflow)
    If (B.Kind <> KIND_CURRENCY) Then B.Value = WholeFromDecimal(FloatCurrencyOrderText(B.Value), Overflow)
    Order = WholeCompare(A.Value, B.Value)
  Else
    Order = FloatCompare(DoubleBitsOf(A), DoubleBitsOf(B))
  End If
  NumberOrder = True
End Function

'Returns -1, 0 or 1 as a text comes before, is the same as or comes after another, ignoring case: both folded as names
'are (Unicode's case folding, the same on every PC), then character by character.
Private Function TextOrder(ByVal First As String, ByVal Other As String) As Long
  First = FoldName(First)
  Other = FoldName(Other)
  If (First < Other) Then
    TextOrder = -1
  ElseIf (First > Other) Then
    TextOrder = 1
  End If
End Function

'Tells whether a value (the condition of #If or #ElseIf) is True: a number or Boolean that is not 0, Empty False, a
'String that reads as a number or as True or False; Null and other text are refused. Returns False after recording
'the problem at Piece.
Private Function ValueTruth(Directive As DirectiveLine, Value As ConditionalValue, ByVal Piece As Long, ByRef Truth As Boolean) As Boolean
  Dim Folded As String
  Dim Copy As ConditionalValue

  Select Case Value.Kind
    Case KIND_NULL
      ValueTruth = ValueProblem(Directive, Piece, "The condition is Null, which is neither True nor False (VB6: Invalid use of Null).")
      Exit Function
    Case KIND_ERROR
      If ErrorValueUsed(Directive, Piece, Value, Value) Then Exit Function
    Case KIND_EMPTY
      Truth = False
    Case KIND_STRING
      Folded = LCase$(TrimBlanks(Value.Value))
      If ((Folded = "true") Or (Folded = "false")) Then
        Truth = (Folded = "true")
      Else
        Copy = Value
        If Not TextNumber(Directive, Piece, Copy) Then Exit Function
        If IsWholeKind(Copy.Kind) Then Truth = Not WholeIsZero(Copy.Value) Else Truth = Not FloatIsZero(Copy.Value)
      End If
    Case KIND_SINGLE, KIND_DOUBLE, KIND_DATE
      Truth = Not FloatIsZero(Value.Value)
    Case Else
      Truth = Not WholeIsZero(Value.Value)
  End Select
  ValueTruth = True
End Function

'Works out one of the functions #If and #Const may use (Piece: its name; Argument: the first piece of its argument,
'for messages) of Value, into Value, as a program does. Returns False after recording the problem.
Private Function FunctionValue(Directive As DirectiveLine, ByVal Piece As Long, ByVal Argument As Long, Value As ConditionalValue) As Boolean
  Dim Folded As String
  Dim Name As String
  Dim Text As String
  Dim Bits As String
  Dim Overflow As Boolean
  Dim Truth As Boolean
  Dim Order As Long
  Dim Zero As ConditionalValue
  Dim Kind As Long

  Folded = Directive.Pieces(Piece).Folded
  Name = Directive.Pieces(Piece).Value
  'An error value goes only through CStr ("Error 5") and CVar; anything else of it is a Type mismatch, as in a program.
  If ((Value.Kind = KIND_ERROR) And (Folded <> "cstr") And (Folded <> "cvar")) Then
    Call ErrorValueUsed(Directive, Argument, Value, Value)
    Exit Function
  End If
  If ((Folded = "cverr") And (Value.Kind <> KIND_NULL)) Then
    'CVErr(n): an error value of n, a number rounded half to even, from 0 to 65535 (as VB6 measured 2026-12-23).
    If Not MadeNumber(Directive, Argument, Value) Then Exit Function
    If Not MadeWhole(Directive, Argument, Value) Then Exit Function
    If Not WholeIsBetween(Value.Value, "0", "65535") Then
      FunctionValue = ValueProblem(Directive, Argument, "CVErr takes an error number from 0 to 65535 (VB6: Invalid procedure call or argument).")
      Exit Function
    End If
    Value.Kind = KIND_ERROR
    Value.IsVariant = True
    FunctionValue = True
    Exit Function
  End If
  If (Value.Kind = KIND_NULL) Then
    Select Case Folded
      Case "abs", "fix", "int", "len", "lenb", "sgn", "cvar"
        FunctionValue = True
      Case Else
        FunctionValue = ValueProblem(Directive, Argument, Name & " of Null has no value (VB6: Invalid use of Null).")
    End Select
    Exit Function
  End If
  Select Case Folded
    Case "len", "lenb"
      If ((Value.Kind <> KIND_STRING) And (Value.Kind <> KIND_EMPTY) And Not Value.IsVariant) Then
        FunctionValue = ValueProblem(Directive, Argument, Name & " here takes a String or a constant (VB6: Variable required - can't assign to this expression).")
        Exit Function
      End If
      Text = ValueText(Value)
      If (Folded = "lenb") Then Value.Value = WholeFromDecimal(CStr((Len(Text) * 2)), Overflow) Else Value.Value = WholeFromDecimal(CStr(Len(Text)), Overflow)
      Value.Kind = KIND_LONG
      Value.IsVariant = False
    Case "cstr"
      Value.Value = ValueText(Value)
      Value.Kind = KIND_STRING
      Value.IsVariant = False
    Case "cvar"
      Value.IsVariant = True
    Case "cbool"
      If Not ValueTruth(Directive, Value, Argument, Truth) Then Exit Function
      Value.Kind = KIND_BOOLEAN
      Value.Value = WholeFromBoolean(Truth)
      Value.IsVariant = False
    Case "cbyte", "cint", "clng", "clnglng", "clngptr"
      If Not MadeNumber(Directive, Argument, Value) Then Exit Function
      If Not MadeWhole(Directive, Argument, Value) Then Exit Function
      Select Case Folded
        Case "cbyte"
          Kind = KIND_BYTE
          Overflow = Not WholeIsBetween(Value.Value, "0", "255")
        Case "cint"
          Kind = KIND_INTEGER
          Overflow = Not WholeIsBetween(Value.Value, TypeSmallest(TYPE_INTEGER), TypeLargest(TYPE_INTEGER))
        Case "clng"
          Kind = KIND_LONG
          Overflow = Not WholeIsBetween(Value.Value, TypeSmallest(TYPE_LONG), TypeLargest(TYPE_LONG))
        Case Else
          Kind = KIND_LONGLONG
          Overflow = Not WholeIsBetween(Value.Value, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG))
      End Select
      If Overflow Then
        FunctionValue = ValueProblem(Directive, Argument, "This does not fit " & Name & "'s type (VB6: Overflow).")
        Exit Function
      End If
      Value.Kind = Kind
      Value.IsVariant = False
    Case "csng", "cdbl"
      If Not MadeNumber(Directive, Argument, Value) Then Exit Function
      Bits = DoubleBitsOf(Value)
      If (Folded = "csng") Then
        If Not FloatToSingle(Bits, Text) Then
          FunctionValue = ValueProblem(Directive, Argument, "This is too large for a Single (VB6: Overflow).")
          Exit Function
        End If
        Bits = Text
        Value.Kind = KIND_SINGLE
      Else
        Value.Kind = KIND_DOUBLE
      End If
      Value.Value = Bits
      Value.IsVariant = False
    Case "ccur"
      If Not MadeNumber(Directive, Argument, Value) Then Exit Function
      If Not MadeCurrency(Directive, Argument, Value) Then Exit Function
      Value.IsVariant = False
    Case "cdate"
      If (Value.Kind = KIND_STRING) Then
        If DateTextBits(Value.Value, Bits) Then
          Value.Kind = KIND_DATE
          Value.Value = Bits
          Value.IsVariant = False
          FunctionValue = True
          Exit Function
        End If
      End If
      If Not MadeNumber(Directive, Argument, Value) Then Exit Function
      Bits = DoubleBitsOf(Value)
      If Not IsDateInRange(Bits) Then
        FunctionValue = ValueProblem(Directive, Argument, "This is no date: a Date is from 0100-01-01 to 9999-12-31 (VB6: Overflow).")
        Exit Function
      End If
      Value.Kind = KIND_DATE
      Value.Value = Bits
      Value.IsVariant = False
    Case "abs", "sgn", "fix", "int"
      If Not MadeNumber(Directive, Argument, Value) Then Exit Function
      If (Value.Kind = KIND_BOOLEAN) Then Value.Kind = KIND_INTEGER
      Zero.Kind = KIND_INTEGER
      Zero.Value = WholeZero()
      If Not NumberOrder(Directive, Argument, Value, Zero, Order) Then Exit Function
      Select Case Folded
        Case "sgn"
          Value.Kind = KIND_INTEGER
          Value.Value = WholeFromDecimal(CStr(Order), Overflow)
        Case "abs"
          If (Order < 0) Then
            If Not NegateValue(Directive, Argument, Value) Then Exit Function
          End If
        Case Else
          If Not WholePart(Directive, Argument, Value, (Folded = "int")) Then Exit Function
      End Select
  End Select
  FunctionValue = True
End Function

'Cuts a number to its whole part, of its own type: toward 0 (Fix), or down (Int: Int(-2.5) is -3). Returns False after
'recording the problem.
Private Function WholePart(Directive As DirectiveLine, ByVal Piece As Long, Value As ConditionalValue, ByVal Down As Boolean) As Boolean
  Dim Text As String
  Dim Cut As String
  Dim Overflow As Boolean
  Dim Quotient As String
  Dim Remainder As String
  Dim Failed As Boolean

  Select Case Value.Kind
    Case KIND_SINGLE, KIND_DOUBLE, KIND_DATE
      If FloatTruncatedToDecimal(Value.Value, Text) Then
        Cut = FloatFromDecimal(Text, (Value.Kind = KIND_SINGLE))
        If (Down And (FloatCompare(Cut, Value.Value) > 0)) Then
          Cut = FloatFromDecimal(WholeToDecimal(WholeSubtract(WholeFromDecimal(Text, Overflow), WholeFromDecimal("1", Overflow), Overflow)), (Value.Kind = KIND_SINGLE))
        End If
        Value.Value = Cut
      End If
      'Beyond 64 bits a Double is a whole number already.
    Case KIND_CURRENCY
      WholeDivide Value.Value, WholeFromDecimal("10000", Overflow), Quotient, Remainder, Failed, Overflow
      If (Down And WholeIsNegative(Remainder)) Then Quotient = WholeSubtract(Quotient, WholeFromDecimal("1", Overflow), Overflow)
      Value.Value = WholeMultiply(Quotient, WholeFromDecimal("10000", Overflow), Overflow)
  End Select
  WholePart = True
End Function
