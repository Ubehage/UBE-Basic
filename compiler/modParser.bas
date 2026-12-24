Attribute VB_Name = "modParser"
'Builds the tree of a unit from its tokens. Understands only what UBE can compile so far; everything else
'is refused with a message that names its place.
Option Explicit

Private Const MAX_PARENTHESES As Long = 200   'parentheses inside each other; the parser recurses for each

'The Ifs that are open while a procedure is parsed, innermost last. A stack instead of recursion, so Ifs
'can be nested as deeply as the source likes.
Private Type BlockStack
  Nodes() As Long        'If and loop nodes
  Count As Long
  OneLineIfs As Long     'how many of them are one-line Ifs
End Type

'Builds the unit's tree from its tokens. Stops at the first error, which it records in the unit.
Public Sub ParseModule(Unit As SourceUnit)
  Dim AfterProcedure As Boolean

  Unit.Cursor = 1
  Unit.Root = AddNode(Unit, NODE_MODULE, 1, 0)
  SkipEmptyLines Unit
  If TokenIs(Unit, Unit.Cursor, "version") Then
    ParseClassHeader Unit
    If HasError(Unit) Then Exit Sub
  ElseIf Unit.IsClass Then
    SetErrorAt Unit, Unit.Cursor, "A class file starts with VERSION 1.0 CLASS and its BEGIN ... END block, as VB6 writes it."
    Exit Sub
  End If
  Do
    SkipEmptyLines Unit
    If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_FILE) Then Exit Do
    ParseTopLevel Unit, AfterProcedure
    If HasError(Unit) Then Exit Sub
  Loop
End Sub

'Parses the header VB6 writes at the top of a class file: VERSION 1.0 CLASS, then BEGIN, lines of settings
'(MultiUse = -1 and the like, which do not change the program) and END. Only a class (Class= in a project) may
'have it.
Private Sub ParseClassHeader(Unit As SourceUnit)
  If Not Unit.IsClass Then
    SetErrorAt Unit, Unit.Cursor, "VERSION starts a class file; this is a module (Module= in a project, or a single .bas file). Name a class in a project with Class=<name>; <file>."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_FLOAT) Or Not TokenIs(Unit, (Unit.Cursor + 1), "class") Then
    SetErrorAt Unit, Unit.Cursor, "A class file starts with VERSION 1.0 CLASS."
    Exit Sub
  End If
  Unit.Cursor = (Unit.Cursor + 2)
  If Not ExpectLineEnd(Unit) Then Exit Sub
  SkipEmptyLines Unit
  If Not TokenIs(Unit, Unit.Cursor, "begin") Then
    SetErrorAt Unit, Unit.Cursor, "BEGIN was expected here: VB6 writes the class's settings between BEGIN and END after VERSION 1.0 CLASS."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If Not ExpectLineEnd(Unit) Then Exit Sub
  Do
    SkipEmptyLines Unit
    If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_FILE) Then
      SetErrorAt Unit, Unit.Cursor, "The class's BEGIN has no END."
      Exit Sub
    End If
    If TokenIs(Unit, Unit.Cursor, "end") And (Unit.Tokens(Unit.Cursor + 1).Kind <> TOKEN_SYMBOL) Then
      Call TakeToken(Unit)
      Call ExpectLineEnd(Unit)
      Exit Sub
    End If
    Do While (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_LINE) And (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_FILE)
      Unit.Cursor = (Unit.Cursor + 1)
    Loop
  Loop
End Sub

'Moves past line ends.
Private Sub SkipEmptyLines(Unit As SourceUnit)
  Do While (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_LINE)
    Unit.Cursor = (Unit.Cursor + 1)
  Loop
End Sub

'Returns the current token and moves to the next one (never past the end of the file).
Private Function TakeToken(Unit As SourceUnit) As Long
  TakeToken = Unit.Cursor
  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_FILE) Then Unit.Cursor = (Unit.Cursor + 1)
End Function

'Expects the end of the line and moves past it; records an error otherwise.
Private Function ExpectLineEnd(Unit As SourceUnit) As Boolean
  If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_LINE) Then
    Unit.Cursor = (Unit.Cursor + 1)
    ExpectLineEnd = True
  ElseIf (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_FILE) Then
    ExpectLineEnd = True
  Else
    SetErrorAt Unit, Unit.Cursor, "Nothing more was expected on this line."
  End If
End Function

'Expects the end of a declaration outside procedures and moves past it: the end of the line, or a colon (or more)
'with the next declaration after it on the same line (Const C = 1: Const D = C, Dim X: Dim Y; VB6 too, measured
'2026-12-21), which ParseTopLevel parses next. Records an error otherwise.
Private Function ExpectDeclarationEnd(Unit As SourceUnit) As Boolean
  If Not SymbolIs(Unit, Unit.Cursor, ":") Then
    ExpectDeclarationEnd = ExpectLineEnd(Unit)
    Exit Function
  End If
  Do While SymbolIs(Unit, Unit.Cursor, ":")
    Call TakeToken(Unit)
  Loop
  If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_LINE) Then Unit.Cursor = (Unit.Cursor + 1)
  ExpectDeclarationEnd = True
End Function

'Parses one line outside any procedure. AfterProcedure tells whether a procedure came before; it is set
'here when one does.
Private Sub ParseTopLevel(Unit As SourceUnit, ByRef AfterProcedure As Boolean)
  Dim Token As Long
  Dim Words As Long
  Dim ScopeToken As Long
  Dim Index As Long
  Dim Before As Long
  Dim Node As Long

  If SymbolIs(Unit, Unit.Cursor, ":") Then
    'Colons alone on a line, or before a declaration (: Dim X; VB6 too, measured 2026-12-21).
    Do While SymbolIs(Unit, Unit.Cursor, ":")
      Call TakeToken(Unit)
    Loop
    If ((Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_FILE)) Then Exit Sub
  End If
  Token = Unit.Cursor
  Words = ProcedureWords(Unit, Token)
  If (Token > 1) Then
    If SymbolIs(Unit, (Token - 1), ":") Then
      'After a colon (ExpectDeclarationEnd, or at the start of the line): a declaration, but no procedure (VB6,
      'measured 2026-12-21; Friend too, in a class).
      If ((Words >= 0) Or TokenIs(Unit, Token, "declare") Or (IsScopeWord(Unit, Token) And TokenIs(Unit, (Token + 1), "declare")) Or _
          TokenIs(Unit, Token, "friend")) Then
        SetErrorAt Unit, Token, "A Sub, Function, Property or Declare starts a line of its own, not after a colon (VB6: Expected: statement or end of statement)."
        Exit Sub
      End If
    End If
  End If
  If TokenIs(Unit, Token, "attribute") Then
    ParseAttribute Unit
  ElseIf TokenIs(Unit, Token, "option") Then
    ParseOption Unit, AfterProcedure
  ElseIf (Words >= 0) Then
    'A Sub or Function, after Public or Private and Static in either order (VB6). The node starts at Public or
    'Private, which tells whether other modules see it.
    ScopeToken = Token
    Unit.InStaticProcedure = 0
    For Index = Token To (Token + Words - 1)
      If TokenIs(Unit, Index, "static") Then Unit.InStaticProcedure = 1 Else ScopeToken = Index
    Next Index
    If (TokenIs(Unit, ScopeToken, "private") And TokenIs(Unit, (Token + Words + 1), "main")) Then
      SetErrorAt Unit, ScopeToken, "Main cannot be Private: the program could not start in it."
    Else
      AfterProcedure = True
      Unit.Cursor = (Token + Words)
      ParseProcedure Unit, ScopeToken
    End If
    Unit.InStaticProcedure = 0
  ElseIf TokenIs(Unit, Token, "static") Then
    SetErrorAt Unit, Token, "Static can only start a Sub or Function here, once; a Static variable belongs inside a Sub or Function (VB6: Invalid outside procedure)."
  ElseIf (TokenIs(Unit, Token, "type") Or (IsScopeWord(Unit, Token) And TokenIs(Unit, (Token + 1), "type"))) Then
    'A user-defined type: before the first procedure, as in VB6 ("Only comments may appear after End Sub").
    If AfterProcedure Then
      SetErrorAt Unit, Token, "A Type must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    If Not TokenIs(Unit, Token, "type") Then Unit.Cursor = (Unit.Cursor + 1)
    ParseType Unit, Token
  ElseIf (TokenIs(Unit, Token, "enum") Or (IsScopeWord(Unit, Token) And TokenIs(Unit, (Token + 1), "enum"))) Then
    'An Enum: before the first procedure, as in VB6 ("Only comments may appear after End Sub").
    If AfterProcedure Then
      SetErrorAt Unit, Token, "An Enum must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    If Not TokenIs(Unit, Token, "enum") Then Unit.Cursor = (Unit.Cursor + 1)
    ParseEnum Unit, Token
  ElseIf (TokenIs(Unit, Token, "declare") Or ((TokenIs(Unit, Token, "public") Or TokenIs(Unit, Token, "private")) And TokenIs(Unit, (Token + 1), "declare"))) Then
    'A procedure in a DLL: before the first procedure, as in VB6 ("Only comments may appear after End Sub").
    If AfterProcedure Then
      SetErrorAt Unit, Token, "A Declare must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    If Not TokenIs(Unit, Token, "declare") Then Unit.Cursor = (Unit.Cursor + 1)
    ParseDeclare Unit, Token
  ElseIf (TokenIs(Unit, Token, "const") Or (IsScopeWord(Unit, Token) And TokenIs(Unit, (Token + 1), "const"))) Then
    'Constants of the module: before the first procedure, like its variables.
    If AfterProcedure Then
      SetErrorAt Unit, Token, "Constants outside procedures must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    If (TokenIs(Unit, Token, "public") Or TokenIs(Unit, Token, "global")) Then
      Unit.Cursor = (Unit.Cursor + 1)
      ParseConst Unit, Unit.Root, VARIABLE_PUBLIC
    Else
      If TokenIs(Unit, Token, "private") Then Unit.Cursor = (Unit.Cursor + 1)
      ParseConst Unit, Unit.Root, 0
    End If
    If HasError(Unit) Then Exit Sub
    Call ExpectDeclarationEnd(Unit)
  ElseIf (TokenIs(Unit, Token, "dim") Or TokenIs(Unit, Token, "private") Or TokenIs(Unit, Token, "public") Or TokenIs(Unit, Token, "global")) Then
    'Variables of the module: before the first procedure, as in VB6 ("Only comments may appear after End Sub").
    If AfterProcedure Then
      SetErrorAt Unit, Token, "Variables outside procedures must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    Before = Unit.Nodes(Unit.Root).LastChild
    ParseDim Unit, Unit.Root, False
    If HasError(Unit) Then Exit Sub
    If (TokenIs(Unit, Token, "public") Or TokenIs(Unit, Token, "global")) Then
      'Other modules see these (VB6: Global is Public; Dim and Private keep them in their module).
      If (Before = 0) Then Node = Unit.Nodes(Unit.Root).FirstChild Else Node = Unit.Nodes(Before).NextSibling
      Do While (Node <> 0)
        Unit.Nodes(Node).Link = VARIABLE_PUBLIC
        Node = Unit.Nodes(Node).NextSibling
      Loop
    End If
    Call ExpectDeclarationEnd(Unit)
  ElseIf (TokenIs(Unit, Token, "end") And TokenIs(Unit, (Token + 1), "type")) Then
    SetErrorAt Unit, Token, "This End Type has no Type to end (VB6: Statement invalid outside Type block)."
  ElseIf TokenIs(Unit, Token, "end") Then
    SetErrorAt Unit, Token, "This End has no Sub or Function to end."
  ElseIf IsLabelStart(Unit, Token) Then
    SetErrorAt Unit, Token, "A line label can only be inside a Sub or Function (VB6: Invalid outside procedure)."
  ElseIf TokenIs(Unit, Token, "asm") Then
    SetErrorAt Unit, Token, "Asm can stand only inside a Sub, Function or Property."
  Else
    SetErrorAt Unit, Token, "Only a Sub or a Function can be written here; statements belong inside them."
  End If
End Sub

'Records an error and returns True when Token, inside a procedure, starts what belongs at the top of a module:
'a Declare, a Type or an Enum (VB6: Invalid inside procedure).
Private Function RefuseModuleOnly(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If TokenIs(Unit, Token, "declare") Then
    SetErrorAt Unit, Token, "A Declare cannot be inside a procedure; it belongs before the first Sub or Function of the module."
  ElseIf TokenIs(Unit, Token, "type") Then
    SetErrorAt Unit, Token, "A Type cannot be inside a procedure; it belongs before the first Sub or Function of the module (VB6: Invalid inside procedure)."
  ElseIf TokenIs(Unit, Token, "enum") Then
    SetErrorAt Unit, Token, "An Enum cannot be inside a procedure; it belongs before the first Sub or Function of the module (VB6: Invalid inside procedure)."
  Else
    Exit Function
  End If
  RefuseModuleOnly = True
End Function

'Returns how many of the words Public, Private and Static (Public or Private once, Static once) come before
'Sub, Function or Property Get, Let or Set from Token on, or -1 when none of them follows.
Private Function ProcedureWords(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Count As Long
  Dim SeenScope As Boolean
  Dim SeenStatic As Boolean

  Do
    If (TokenIs(Unit, (Token + Count), "sub") Or TokenIs(Unit, (Token + Count), "function") Or IsPropertyStart(Unit, (Token + Count))) Then
      ProcedureWords = Count
      Exit Function
    ElseIf (TokenIs(Unit, (Token + Count), "static") And Not SeenStatic) Then
      SeenStatic = True
    ElseIf ((TokenIs(Unit, (Token + Count), "public") Or TokenIs(Unit, (Token + Count), "private")) And Not SeenScope) Then
      SeenScope = True
    Else
      ProcedureWords = -1
      Exit Function
    End If
    Count = (Count + 1)
  Loop
End Function

'Tells whether a token starts a Property procedure: Property followed by Get, Let or Set.
Private Function IsPropertyStart(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If Not TokenIs(Unit, Token, "property") Then Exit Function
  IsPropertyStart = (TokenIs(Unit, (Token + 1), "get") Or TokenIs(Unit, (Token + 1), "let") Or TokenIs(Unit, (Token + 1), "set"))
End Function

'Parses Attribute <name> = "<text>", the line VB6 writes at the top of a module. The node keeps the name's
'token in Extra and the string's in Flags. VB6 writes Attribute <field>.<name> = <value> after a field's line
'(Attribute M.VB_VarUserMemId = 0 marks the class's default member, kept for the checks; VB6 ignores the others the
'program cannot see): the node keeps the field's token in Qualifier and 0 in Extra.
Private Sub ParseAttribute(Unit As SourceUnit)
  Dim Node As Long
  Dim Key As Long

  Node = AddNode(Unit, NODE_ATTRIBUTE, TakeToken(Unit), Unit.Root)
  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
    SetErrorAt Unit, Unit.Cursor, "The name of the attribute is missing."
    Exit Sub
  End If
  Unit.Nodes(Node).Extra = TakeToken(Unit)
  If SymbolIs(Unit, Unit.Cursor, ".") Then
    Unit.Nodes(Node).Qualifier = Unit.Nodes(Node).Extra
    Unit.Nodes(Node).Extra = 0
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of the attribute is missing."
      Exit Sub
    End If
    Key = TakeToken(Unit)
  End If
  If Not SymbolIs(Unit, Unit.Cursor, "=") Then
    SetErrorAt Unit, Unit.Cursor, "= was expected here."
    Exit Sub
  End If
  Call TakeToken(Unit)
  'A string, or as in a class file True, False or a whole number (VB_Exposed = False, VB_UserMemId = -1).
  If SymbolIs(Unit, Unit.Cursor, "-") And (Unit.Tokens(Unit.Cursor + 1).Kind = TOKEN_NUMBER) Then Call TakeToken(Unit)
  If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_STRING) Or (Unit.Tokens(Unit.Cursor).Kind = TOKEN_NUMBER) Or _
     TokenIs(Unit, Unit.Cursor, "true") Or TokenIs(Unit, Unit.Cursor, "false") Then
    Unit.Nodes(Node).Flags = TakeToken(Unit)
  Else
    SetErrorAt Unit, Unit.Cursor, "The value of the attribute must be a string, True, False or a whole number."
    Exit Sub
  End If
  If (Key <> 0) Then
    If ((TokenFolded(Unit, Key) = "vb_varusermemid") And (TokenText(Unit, Unit.Nodes(Node).Flags) = "0") And Unit.IsClass) Then
      Unit.DefaultMember = Unit.Nodes(Node).Qualifier
    End If
  End If
  Call ExpectLineEnd(Unit)
End Sub

'Parses Option Explicit, which is always on in UBE, Option Console (UBE's own), and Option Base 0 or 1: the lower bound of the module's
'arrays where they leave it out, but not of the arrays in a Type (VB6, measured 2026-12-09). Option Base comes
'once, before the module's first array and its first procedure. Every Option comes before the first procedure
'(VB6: Only comments may appear after End Sub ...); AfterProcedure tells whether a procedure came before. Each Option
'comes once (VB6: Duplicate Option statement).
Private Sub ParseOption(Unit As SourceUnit, ByVal AfterProcedure As Boolean)
  Dim Token As Long
  Dim Node As Long

  Token = TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "base") Then
    If AfterProcedure Then
      SetErrorAt Unit, Token, "Option Base must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    If (Unit.BaseToken <> 0) Then
      SetErrorAt Unit, Token, "This module already has an Option Base, on line " & CStr(Unit.Tokens(Unit.BaseToken).Line) & " (VB6: Duplicate Option statement)."
      Exit Sub
    End If
    If (Unit.FirstArray <> 0) Then
      SetErrorAt Unit, Token, "Option Base must come before the module's first array, " & TokenText(Unit, Unit.FirstArray) & " on line " & _
        CStr(Unit.Tokens(Unit.FirstArray).Line) & ": its bounds are already set (VB6: Array already dimensioned)."
      Exit Sub
    End If
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_NUMBER) Then
      If (TokenText(Unit, Unit.Cursor) = "1") Then Unit.ArrayBase = 1
      If ((TokenText(Unit, Unit.Cursor) = "0") Or (TokenText(Unit, Unit.Cursor) = "1")) Then
        Unit.BaseToken = Token
        Call TakeToken(Unit)
        Call ExpectDeclarationEnd(Unit)
        Exit Sub
      End If
    End If
    SetErrorAt Unit, Unit.Cursor, "Option Base can only be 0 or 1 (VB6: Expected: 0 or 1)."
    Exit Sub
  End If
  'Option Console (owner, 2026-12-15): a single .bas file is made a console program (modCompiler, which refuses
  'it in a project); once, before the first procedure, as VB6 has Option Base.
  If TokenIs(Unit, Unit.Cursor, "console") Then
    If AfterProcedure Then
      SetErrorAt Unit, Token, "Option Console must come before the first Sub or Function; only comments may come after them."
      Exit Sub
    End If
    If (Unit.ConsoleToken <> 0) Then
      SetErrorAt Unit, Token, "This module already has an Option Console, on line " & CStr(Unit.Tokens(Unit.ConsoleToken).Line) & " (VB6: Duplicate Option statement)."
      Exit Sub
    End If
    Unit.ConsoleToken = Token
    Call TakeToken(Unit)
    Call ExpectDeclarationEnd(Unit)
    Exit Sub
  End If
  If Not TokenIs(Unit, Unit.Cursor, "explicit") Then
    SetErrorAt Unit, Unit.Cursor, "Only Option Explicit, Option Base and Option Console are supported yet."
    Exit Sub
  End If
  If AfterProcedure Then
    SetErrorAt Unit, Token, "Option Explicit must come before the first Sub or Function; only comments may come after them."
    Exit Sub
  End If
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_OPTION_EXPLICIT) Then
      SetErrorAt Unit, Token, "This module already has an Option Explicit, on line " & CStr(Unit.Tokens(Unit.Nodes(Node).Token).Line) & " (VB6: Duplicate Option statement)."
      Exit Sub
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Call TakeToken(Unit)
  Call AddNode(Unit, NODE_OPTION_EXPLICIT, Token, Unit.Root)
  Call ExpectDeclarationEnd(Unit)
End Sub

'Parses a Sub, Function or Property procedure, its parameters, its statements and its End. StartToken is its
'first token (Public, Private, Sub, Function or Property); the cursor is on Sub, Function or Property. A
'Property Get is a Function, a Property Let or Set a Sub, with Accessor saying which (PROPERTY_GET, _LET,
'_SET). Main must be Sub Main() or Function Main() As Long.
Private Sub ParseProcedure(Unit As SourceUnit, ByVal StartToken As Long)
  Dim Node As Long
  Dim IsFunction As Boolean
  Dim IsMain As Boolean
  Dim Kind As String
  Dim Title As String
  Dim Result As Long
  Dim Accessor As Long

  If TokenIs(Unit, Unit.Cursor, "property") Then
    Call TakeToken(Unit)
    If TokenIs(Unit, Unit.Cursor, "get") Then
      Accessor = PROPERTY_GET
      IsFunction = True
    ElseIf TokenIs(Unit, Unit.Cursor, "let") Then
      Accessor = PROPERTY_LET
    Else
      Accessor = PROPERTY_SET
    End If
    Kind = "Property"
  Else
    IsFunction = TokenIs(Unit, Unit.Cursor, "function")
    If IsFunction Then Kind = "Function" Else Kind = "Sub"
  End If
  If IsFunction Then
    Node = AddNode(Unit, NODE_FUNCTION, StartToken, Unit.Root)
  Else
    Node = AddNode(Unit, NODE_SUB, StartToken, Unit.Root)
  End If
  Unit.Nodes(Node).Accessor = Accessor
  Call TakeToken(Unit)

  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
    SetErrorAt Unit, Unit.Cursor, "The name of the " & Kind & " was expected here."
    Exit Sub
  End If
  If TokenIsKeyword(Unit, Unit.Cursor) Then
    SetErrorAt Unit, Unit.Cursor, """" & TokenText(Unit, Unit.Cursor) & """ is a keyword; it cannot be the name of a " & Kind & "."
    Exit Sub
  End If
  If RefuseReservedWord(Unit, Unit.Cursor, Kind, "Syntax error") Then Exit Sub
  IsMain = TokenIs(Unit, Unit.Cursor, "main")
  If (IsMain And (Accessor <> 0)) Then
    SetErrorAt Unit, Unit.Cursor, "Main is a Sub or a Function, where the program starts; it cannot be a Property."
    Exit Sub
  End If
  Title = Kind & " " & TokenText(Unit, Unit.Cursor)
  If ((Kind = "Sub") And (TypeCharacterType(Unit, Unit.Cursor) <> TYPE_NONE)) Then
    SetErrorAt Unit, Unit.Cursor, "A Sub gives no value, so its name takes no type character: write " & TokenText(Unit, Unit.Cursor) & _
      " (VB6: Expected: Identifier without type suffix)."
    Exit Sub
  End If
  Unit.Nodes(Node).Extra = TakeToken(Unit)
  If Not SymbolIs(Unit, Unit.Cursor, "(") Then
    SetErrorAt Unit, Unit.Cursor, "( was expected after the name of the " & Kind & "."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If Not SymbolIs(Unit, Unit.Cursor, ")") Then
    If IsMain Then
      SetErrorAt Unit, Unit.Cursor, "Main has no parameters; ) was expected here."
      Exit Sub
    End If
    If Not ParseParameters(Unit, Node) Then Exit Sub
  End If
  Call TakeToken(Unit)
  If IsFunction Then
    If Not TokenIs(Unit, Unit.Cursor, "as") Then
      If (IsMain And (TypeCharacterType(Unit, Unit.Nodes(Node).Extra) <> TYPE_LONG)) Then
        SetErrorAt Unit, Unit.Cursor, "Function Main must be declared As Long: its value is the program's exit code."
        Exit Sub
      End If
      'Without a type its value is a Variant (VB6), or of the type of its name's type character (Function F$()).
      Result = AddNode(Unit, NODE_DIM, Unit.Nodes(Node).Extra, Node)
      Unit.Nodes(Node).Link = Result
      UseDefaultType Unit, Result, Unit.Nodes(Node).Extra
    Else
      If RefuseTypeAndAs(Unit, Unit.Nodes(Node).Extra) Then Exit Sub
      Call TakeToken(Unit)
      If IsMain And Not TokenIs(Unit, Unit.Cursor, "long") Then
        SetErrorAt Unit, Unit.Cursor, "Function Main must return a Long: its value is the program's exit code."
        Exit Sub
      End If
      'The Function's value: a variable with its name, checked and stored like any other.
      Result = AddNode(Unit, NODE_DIM, Unit.Nodes(Node).Extra, Node)
      Unit.Nodes(Node).Link = Result
      If Not ParseTypeName(Unit, Result) Then Exit Sub
      If SymbolIs(Unit, Unit.Cursor, "(") Then
        'As <type>(): the value is a dynamic array, which the caller gets (VB6).
        If IsMain Then
          SetErrorAt Unit, Unit.Cursor, "Function Main must return a Long: its value is the program's exit code."
          Exit Sub
        End If
        If Not SymbolIs(Unit, (Unit.Cursor + 1), ")") Then
          SetErrorAt Unit, (Unit.Cursor + 1), "A Function's array has no bounds: write As " & TokenText(Unit, Unit.Nodes(Result).Extra) & "() (VB6: Expected: ))."
          Exit Sub
        End If
        Unit.Cursor = (Unit.Cursor + 2)
        Unit.Nodes(Result).Bounds = DYNAMIC_BOUNDS
        Unit.Nodes(Result).Size = 8
        If (Unit.FirstArray = 0) Then Unit.FirstArray = Unit.Nodes(Result).Token
      End If
    End If
  End If
  If SymbolIs(Unit, Unit.Cursor, ":") Then
    'Statements may follow the first line after a colon (Sub A(): X = 1: End Sub; VB6, measured 2026-12-17).
    Call TakeToken(Unit)
  Else
    If Not ExpectLineEnd(Unit) Then Exit Sub
    If Not ParseProcedureAttributes(Unit, Node, Title) Then Exit Sub
  End If

  If IsReadWhenNeeded(Unit) Then
    'A library module's statements are read when the program first needs the procedure (ReadLibraryBody).
    SkipStatements Unit, Node, StartToken, Title, Kind
  Else
    ParseStatements Unit, Node, StartToken, Title, Kind
  End If
End Sub

'Parses the Attribute lines right after a procedure's first line (Node; Title "Sub Paint" for messages), where
'VB6 writes a procedure's attributes: Attribute Paint.VB_Description = "...". VB6's own are accepted and change
'nothing (VB6 ignores an attribute it does not know, measured 2026-12-16). UBE's own: UBE_ArgumentNeeded = True
'marks a procedure that needs at least one of its arguments (NeedsArgument; owner, 2026-12-16, for Console.Color:
'"if both are omitted, it is a syntax error. At least one parameter must be set."); it names the procedure it
'stands in. Returns False after recording an error.
Private Function ParseProcedureAttributes(Unit As SourceUnit, ByVal Node As Long, ByVal Title As String) As Boolean
  Dim Name As Long
  Dim Key As Long
  Dim Value As Long

  Do
    SkipEmptyLines Unit
    If Not TokenIs(Unit, Unit.Cursor, "attribute") Then Exit Do
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of the procedure was expected here: Attribute " & TokenText(Unit, Unit.Nodes(Node).Extra) & ".<name> = <value>."
      Exit Function
    End If
    Name = TakeToken(Unit)
    If Not SymbolIs(Unit, Unit.Cursor, ".") Then
      SetErrorAt Unit, Unit.Cursor, ". was expected here: Attribute " & TokenText(Unit, Unit.Nodes(Node).Extra) & ".<name> = <value>."
      Exit Function
    End If
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of the attribute is missing."
      Exit Function
    End If
    Key = TakeToken(Unit)
    If Not SymbolIs(Unit, Unit.Cursor, "=") Then
      SetErrorAt Unit, Unit.Cursor, "= was expected here."
      Exit Function
    End If
    Call TakeToken(Unit)
    If SymbolIs(Unit, Unit.Cursor, "-") And (Unit.Tokens(Unit.Cursor + 1).Kind = TOKEN_NUMBER) Then Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_STRING) Or (Unit.Tokens(Unit.Cursor).Kind = TOKEN_NUMBER) Or _
       TokenIs(Unit, Unit.Cursor, "true") Or TokenIs(Unit, Unit.Cursor, "false") Then
      Value = TakeToken(Unit)
    Else
      SetErrorAt Unit, Unit.Cursor, "The value of the attribute must be a string, True, False or a whole number."
      Exit Function
    End If
    If ((TokenFolded(Unit, Key) = "vb_usermemid") And (TokenText(Unit, Value) = "0") And Unit.IsClass) Then
      'VB6's mark of the class's default member (Attribute Value.VB_UserMemId = 0), for the checks.
      Unit.DefaultMember = Unit.Nodes(Node).Extra
    End If
    If (Left$(TokenFolded(Unit, Key), 4) = "ube_") Then
      If (TokenFolded(Unit, Name) <> TokenFolded(Unit, Unit.Nodes(Node).Extra)) Then
        SetErrorAt Unit, Name, "This Attribute names " & TokenText(Unit, Name) & ", but it stands in " & Title & "; UBE's own attributes name the procedure they stand in."
        Exit Function
      End If
      If (TokenFolded(Unit, Key) <> "ube_argumentneeded") Then
        SetErrorAt Unit, Key, "UBE has no procedure attribute called " & TokenText(Unit, Key) & "; it has UBE_ArgumentNeeded."
        Exit Function
      End If
      If TokenIs(Unit, Value, "true") Then
        Unit.Nodes(Node).NeedsArgument = 1
      ElseIf Not TokenIs(Unit, Value, "false") Then
        SetErrorAt Unit, Value, "UBE_ArgumentNeeded is True or False."
        Exit Function
      End If
    End If
    If Not ExpectLineEnd(Unit) Then Exit Function
  Loop
  ParseProcedureAttributes = True
End Function

'Tells whether the statements of a unit's procedures are read only when the program needs them: in the
'library's modules (not its classes, which are written whole once used), so a program pays only for the part
'of the library it uses, however large the library grows (owner, 2026-12-14).
Private Function IsReadWhenNeeded(Unit As SourceUnit) As Boolean
  If (Unit.FirstLibrary <= 0) Then Exit Function
  If (Unit.Index < Unit.FirstLibrary) Then Exit Function
  If (Unit.IsClass Or Unit.HoldsObject) Then Exit Function
  IsReadWhenNeeded = True
End Function

'Moves past a procedure's statements without reading them (IsReadWhenNeeded): to the line after its End Sub,
'End Function or End Property, which comes at the start of a line or after a colon, as ParseStatements finds
'it; or to a line that starts another procedure, where ParseStatements would stop with an error (it gives that
'error when the statements are read, as it does for an End inside a one-line If). Notes where they start in
'the procedure's node (Body; negative in a Static procedure). A procedure without its End is refused now, as
'when its statements are read.
Private Sub SkipStatements(Unit As SourceUnit, ByVal Node As Long, ByVal StartToken As Long, ByVal Title As String, ByVal Kind As String)
  Dim Token As Long

  If (Unit.InStaticProcedure <> 0) Then Unit.Nodes(Node).Body = -Unit.Cursor Else Unit.Nodes(Node).Body = Unit.Cursor
  Do
    SkipEmptyLines Unit
    Token = Unit.Cursor
    If (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE) Then
      SetErrorAt Unit, StartToken, Title & " has no End " & Kind & "."
      Exit Sub
    ElseIf IsProcedureEnd(Unit, Token) Then
      Unit.Cursor = (Token + 2)
      Call ExpectLineEnd(Unit)
      Exit Sub
    ElseIf (TokenIs(Unit, Token, "sub") Or TokenIs(Unit, Token, "function") Or IsPropertyStart(Unit, Token) Or (ProcedureWords(Unit, Token) > 0)) Then
      Exit Sub
    End If
    Do While ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_LINE) And (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_FILE))
      If SymbolIs(Unit, Unit.Cursor, ":") Then
        If IsProcedureEnd(Unit, (Unit.Cursor + 1)) Then
          Unit.Cursor = (Unit.Cursor + 3)
          Call ExpectLineEnd(Unit)
          Exit Sub
        End If
      End If
      Unit.Cursor = (Unit.Cursor + 1)
    Loop
  Loop
End Sub

'Tells whether End Sub, End Function or End Property starts at Token.
Private Function IsProcedureEnd(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If Not TokenIs(Unit, Token, "end") Then Exit Function
  IsProcedureEnd = (TokenIs(Unit, (Token + 1), "sub") Or TokenIs(Unit, (Token + 1), "function") Or TokenIs(Unit, (Token + 1), "property"))
End Function

'Reads the statements of a library procedure that SkipStatements moved past (its Body), when the program first
'needs it: as ParseProcedure would have, with the module's state as it was there (a Static procedure's Dims are
'Static). Does nothing when they are read already. Returns False after recording an error in the unit.
Public Function ReadLibraryBody(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Kind As String
  Dim Start As Long

  ReadLibraryBody = True
  Start = Unit.Nodes(Node).Body
  If (Start = 0) Then Exit Function
  Unit.Nodes(Node).Body = 0
  If (Start < 0) Then
    Unit.InStaticProcedure = 1
    Start = -Start
  Else
    Unit.InStaticProcedure = 0
  End If
  If (Unit.Nodes(Node).Accessor <> 0) Then
    Kind = "Property"
  ElseIf (Unit.Nodes(Node).Kind = NODE_FUNCTION) Then
    Kind = "Function"
  Else
    Kind = "Sub"
  End If
  Unit.Cursor = Start
  ParseStatements Unit, Node, Unit.Nodes(Node).Token, Kind & " " & TokenText(Unit, Unit.Nodes(Node).Extra), Kind
  Unit.InStaticProcedure = 0
  ReadLibraryBody = Not HasError(Unit)
End Function

'Parses a procedure's statements and its End (ParseProcedure), from the cursor on the line after its first
'line. Node is the procedure's node, StartToken its first token; Title ("Sub Twice") and Kind ("Sub",
'"Function" or "Property") are for messages.
Private Sub ParseStatements(Unit As SourceUnit, ByVal Node As Long, ByVal StartToken As Long, ByVal Title As String, ByVal Kind As String)
  Dim Token As Long
  Dim Blocks As BlockStack

  ReDim Blocks.Nodes(1 To 16) As Long
  Unit.InnermostWith = 0
  Do
    SkipEmptyLines Unit
    Token = Unit.Cursor
    If (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE) Then
      If (Blocks.Count > 0) Then
        ReportOpenBlock Unit, Blocks
      Else
        SetErrorAt Unit, StartToken, Title & " has no End " & Kind & "."
      End If
      Exit Sub
    ElseIf (TokenIs(Unit, Token, "end") And (TokenIs(Unit, (Token + 1), "sub") Or TokenIs(Unit, (Token + 1), "function") Or TokenIs(Unit, (Token + 1), "property"))) Then
      If (Blocks.Count > 0) Then
        ReportOpenBlock Unit, Blocks
      ElseIf TokenIs(Unit, (Token + 1), FoldName(Kind)) Then
        Unit.Cursor = (Token + 2)
        Call ExpectLineEnd(Unit)
      Else
        SetErrorAt Unit, Token, "This End does not match " & Title & "; End " & Kind & " was expected."
      End If
      Exit Sub
    ElseIf (IsScopeWord(Unit, Token) And (ProcedureWords(Unit, Token) < 0)) Then
      'Public, Private or Global in front of what is not a procedure: a Declare, Type or Enum belongs at the
      'module's top, anything else is a declaration of the procedure's own (VB6, measured 2026-12-16).
      If Not RefuseModuleOnly(Unit, (Token + 1)) Then
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " cannot be used inside a procedure: what a procedure declares is its own (VB6: Invalid attribute in Sub or Function)."
      End If
      Exit Sub
    ElseIf (TokenIs(Unit, Token, "sub") Or TokenIs(Unit, Token, "function") Or IsPropertyStart(Unit, Token) Or TokenIs(Unit, Token, "public") Or _
      TokenIs(Unit, Token, "private") Or (ProcedureWords(Unit, Token) > 0)) Then
      SetErrorAt Unit, Token, "A procedure cannot be inside another one; End " & Kind & " is missing above this line."
      Exit Sub
    End If
    ParseLine Unit, Node, Blocks
    If HasError(Unit) Then Exit Sub
  Loop
End Sub

'Parses a procedure in a DLL: Declare [PtrSafe] Sub|Function <name> [CDecl] Lib "<dll>" [Alias "<name>"]
'[(<parameters>)] [As <type>]. StartToken is its first token (Public, Private or Declare); the cursor is on
'Declare. It becomes a Sub or Function without statements, whose last child is a NODE_LIBRARY. CDecl is
'accepted as in VB6; 64-bit Windows has only one way to call.
Private Sub ParseDeclare(Unit As SourceUnit, ByVal StartToken As Long)
  Dim Node As Long
  Dim IsFunction As Boolean
  Dim Kind As String
  Dim LibraryToken As Long
  Dim EntryToken As Long
  Dim AliasToken As Long
  Dim Result As Long

  Call TakeToken(Unit)
  'PtrSafe, as 64-bit Office's VBA writes it (Declare PtrSafe Function), means nothing more: every Declare is 64-bit
  '(owner, 2026-12-23, with VBA7 True: "Yes, let's include VBA7.").
  If TokenIs(Unit, Unit.Cursor, "ptrsafe") Then Call TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "function") Then
    IsFunction = True
    Kind = "Function"
    Node = AddNode(Unit, NODE_FUNCTION, StartToken, Unit.Root)
  ElseIf TokenIs(Unit, Unit.Cursor, "sub") Then
    Kind = "Sub"
    Node = AddNode(Unit, NODE_SUB, StartToken, Unit.Root)
  Else
    SetErrorAt Unit, Unit.Cursor, "Sub or Function was expected after Declare."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
    SetErrorAt Unit, Unit.Cursor, "The name of the " & Kind & " was expected here."
    Exit Sub
  End If
  If TokenIsKeyword(Unit, Unit.Cursor) Then
    SetErrorAt Unit, Unit.Cursor, """" & TokenText(Unit, Unit.Cursor) & """ is a keyword; it cannot be the name of a " & Kind & "."
    Exit Sub
  End If
  If RefuseReservedWord(Unit, Unit.Cursor, Kind, "Expected: identifier") Then Exit Sub
  If TokenIs(Unit, Unit.Cursor, "main") Then
    SetErrorAt Unit, Unit.Cursor, "Main cannot come from a DLL: the program starts in a Main of its own."
    Exit Sub
  End If
  If (Not IsFunction And (TypeCharacterType(Unit, Unit.Cursor) <> TYPE_NONE)) Then
    SetErrorAt Unit, Unit.Cursor, "A Sub gives no value, so its name takes no type character: write " & TokenText(Unit, Unit.Cursor) & _
      " (VB6: Expected: Identifier without type suffix)."
    Exit Sub
  End If
  EntryToken = TakeToken(Unit)
  Unit.Nodes(Node).Extra = EntryToken
  If TokenIs(Unit, Unit.Cursor, "cdecl") Then Call TakeToken(Unit)
  If Not TokenIs(Unit, Unit.Cursor, "lib") Then
    SetErrorAt Unit, Unit.Cursor, "Lib and the name of the DLL in quotes were expected here (VB6: Expected: Lib)."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_STRING) Then
    SetErrorAt Unit, Unit.Cursor, "The name of the DLL was expected here, in quotes (VB6: Expected: string constant)."
    Exit Sub
  End If
  LibraryToken = TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "alias") Then
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_STRING) Then
      SetErrorAt Unit, Unit.Cursor, "The name of the procedure in the DLL was expected here, in quotes (VB6: Expected: string constant)."
      Exit Sub
    End If
    AliasToken = TakeToken(Unit)
    EntryToken = AliasToken
  End If
  If TokenIs(Unit, Unit.Cursor, "cdecl") Then
    SetErrorAt Unit, Unit.Cursor, "CDecl comes before Lib, as in Declare Function F CDecl Lib ""x.dll"" () As Long (VB6: Expected: end of statement)."
    Exit Sub
  End If
  If Not IsAsciiToken(Unit, EntryToken) Then
    SetErrorAt Unit, EntryToken, "The name of a procedure in a DLL can only have ASCII characters; give the name it has in the DLL with Alias."
    Exit Sub
  End If
  If SymbolIs(Unit, Unit.Cursor, "(") Then
    Call TakeToken(Unit)
    If Not SymbolIs(Unit, Unit.Cursor, ")") Then
      If Not ParseParameters(Unit, Node) Then Exit Sub
    End If
    Call TakeToken(Unit)
  End If
  If (IsFunction And Not TokenIs(Unit, Unit.Cursor, "as")) Then
    'Its type from the type character on its name (Declare Function GetTickCount& Lib "kernel32" ()), or the
    'default type: a Variant (since 0.0.274) unless a DefType says otherwise.
    Result = AddNode(Unit, NODE_DIM, Unit.Nodes(Node).Extra, Node)
    UseDefaultType Unit, Result, Unit.Nodes(Node).Extra
    Unit.Nodes(Node).Link = Result
  ElseIf IsFunction Then
    If RefuseTypeAndAs(Unit, Unit.Nodes(Node).Extra) Then Exit Sub
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of a type was expected here."
      Exit Sub
    End If
    Result = AddNode(Unit, NODE_DIM, Unit.Nodes(Node).Extra, Node)
    Unit.Nodes(Result).Extra = TakeToken(Unit)
    Unit.Nodes(Node).Link = Result
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      'VB6 takes As Long() in a Declare, but no DLL gives UBE's arrays.
      SetErrorAt Unit, Unit.Cursor, "A procedure in a DLL cannot give an array; declare it As LongPtr and read the memory it gives with Peek."
      Exit Sub
    End If
  End If
  If Not ExpectDeclarationEnd(Unit) Then Exit Sub
  Result = AddNode(Unit, NODE_LIBRARY, LibraryToken, Node)
  Unit.Nodes(Result).Extra = AliasToken
End Sub

'Parses a user-defined type: [Public | Private | Global] Type <name>, then one member a line (<name> As
'<type>, or an array <name>(<bounds>) As <type>; the name may be a keyword, as in VB6), then End Type. StartToken is its first token; the cursor is
'on Type. Its members become Dims under the NODE_TYPE; the checks find their types.
Private Sub ParseType(Unit As SourceUnit, ByVal StartToken As Long)
  Dim Node As Long
  Dim Member As Long
  Dim Token As Long

  Call TakeToken(Unit)
  If ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Unit.Cursor)) Then
    SetErrorAt Unit, Unit.Cursor, "The name of the Type was expected here."
    Exit Sub
  End If
  If RefuseReservedWord(Unit, Unit.Cursor, "Type", "Expected: identifier") Then Exit Sub
  Node = AddNode(Unit, NODE_TYPE, StartToken, Unit.Root)
  Unit.Nodes(Node).Extra = TakeToken(Unit)
  If Not TokenIs(Unit, StartToken, "private") Then Unit.Nodes(Node).Link = VARIABLE_PUBLIC
  If Not ExpectDeclarationEnd(Unit) Then Exit Sub
  Do
    SkipEmptyLines Unit
    Token = Unit.Cursor
    If (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE) Then
      SetErrorAt Unit, StartToken, "Type " & TokenText(Unit, Unit.Nodes(Node).Extra) & " has no End Type."
      Exit Sub
    End If
    If (TokenIs(Unit, Token, "end") And TokenIs(Unit, (Token + 1), "type")) Then
      Unit.Cursor = (Token + 2)
      If Not ExpectDeclarationEnd(Unit) Then Exit Sub
      If (Unit.Nodes(Node).FirstChild = 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Extra, "Type " & TokenText(Unit, Unit.Nodes(Node).Extra) & " has no members (VB6: User-defined type without members not allowed)."
      End If
      Exit Sub
    End If
    If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then
      ReportInsideType Unit, Token
      Exit Sub
    End If
    If Not (TokenIs(Unit, (Token + 1), "as") Or SymbolIs(Unit, (Token + 1), "(")) Then
      ReportInsideType Unit, Token
      Exit Sub
    End If
    If RefuseBracketedName(Unit, Token, "member of a Type", "Expected: expression or end of statement") Then Exit Sub
    If (TypeCharacterType(Unit, Token) <> TYPE_NONE) Then
      'VB6 takes no type character on a member (X% As Integer, X%: Statement invalid inside Type block).
      SetErrorAt Unit, Token, "A member of a Type takes no type character; write " & TokenText(Unit, Token) & " As " & TypeTitle(TypeCharacterType(Unit, Token), False) & _
        " (VB6: Statement invalid inside Type block)."
      Exit Sub
    End If
    Member = AddNode(Unit, NODE_DIM, Token, Node)
    Unit.Cursor = (Token + 1)
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      'An array as a member: V(1 To 3) As Long.
      If Not ParseBounds(Unit, Member, True) Then Exit Sub
      If Not TokenIs(Unit, Unit.Cursor, "as") Then
        ReportInsideType Unit, Unit.Cursor
        Exit Sub
      End If
    End If
    If TokenIs(Unit, (Unit.Cursor + 1), "new") Then
      'As New <class>: its object is made where it is first used (VB6, measured 2026-12-12).
      Unit.Nodes(Member).MadeAtUse = 1
      Unit.Cursor = (Unit.Cursor + 1)
    End If
    'The type: a name, or <module>.<name> for a Public Type of another module.
    Unit.Cursor = (Unit.Cursor + 1)
    If Not ParseTypeName(Unit, Member) Then Exit Sub
    If RefuseFixedLengthString(Unit, Member) Then Exit Sub
    If SymbolIs(Unit, Unit.Cursor, ":") Then
      'More on the line after a colon (A As Long: B As Long, ... : End Type; VB6 too, measured 2026-12-21).
      Call ExpectDeclarationEnd(Unit)
    ElseIf ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_LINE) And (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_FILE)) Then
      ReportInsideType Unit, Unit.Cursor
      Exit Sub
    End If
  Loop
End Sub

'Records what is wrong with a token inside a Type block.
Private Sub ReportInsideType(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "Only members (<name> As <type>, each on a line of its own or after a colon) and End Type can be inside a Type block (VB6: Statement invalid inside Type block)."
End Sub

'Parses an Enum: [Public | Private | Global] Enum <name>, then one member a line (<name>, or <name> = <value>),
'then End Enum. StartToken is its first token; the cursor is on Enum. The NODE_ENUM goes under the root, and so
'does each member, a NODE_CONST of type Long (as in VB6) with the Enum's visibility (Public unless Private), its
'Enum in Record and the member before it in Member; a member without a value has Extra = 0 (the checks give it
'the one before plus 1).
Private Sub ParseEnum(Unit As SourceUnit, ByVal StartToken As Long)
  Dim Node As Long
  Dim Member As Long
  Dim Previous As Long
  Dim Token As Long

  Call TakeToken(Unit)
  If ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Unit.Cursor)) Then
    SetErrorAt Unit, Unit.Cursor, "The name of the Enum was expected here (VB6: Expected: identifier)."
    Exit Sub
  End If
  If RefuseReservedWord(Unit, Unit.Cursor, "Enum", "Expected: identifier") Then Exit Sub
  Node = AddNode(Unit, NODE_ENUM, StartToken, Unit.Root)
  Unit.Nodes(Node).Extra = TakeToken(Unit)
  If Not TokenIs(Unit, StartToken, "private") Then Unit.Nodes(Node).Link = VARIABLE_PUBLIC
  If Not ExpectEnumLineEnd(Unit) Then Exit Sub
  Do
    SkipEmptyLines Unit
    Token = Unit.Cursor
    If (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE) Then
      SetErrorAt Unit, StartToken, "Enum " & TokenText(Unit, Unit.Nodes(Node).Extra) & " has no End Enum."
      Exit Sub
    End If
    If (TokenIs(Unit, Token, "end") And TokenIs(Unit, (Token + 1), "enum")) Then
      Unit.Cursor = (Token + 2)
      If Not ExpectDeclarationEnd(Unit) Then Exit Sub
      If (Previous = 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Extra, "Enum " & TokenText(Unit, Unit.Nodes(Node).Extra) & " has no members (VB6: Enum without members not allowed)."
      End If
      Exit Sub
    End If
    If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then
      ReportInsideEnum Unit, Token
      Exit Sub
    End If
    If TokenIsKeyword(Unit, Token) Then
      SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is a keyword; it cannot be the name of a member of an Enum (VB6: Invalid inside Enum)."
      Exit Sub
    End If
    If RefuseReservedWord(Unit, Token, "member of an Enum", "Expected: identifier") Then Exit Sub
    If (TypeCharacterType(Unit, Unit.Cursor) <> TYPE_NONE) Then
      'A member is always a Long. VB6 ignores any other type character on a member without a value (A%), but
      'refuses one on a member with a value (A% = 1: Type-declaration character does not match declared data
      'type; measured 2026-12-15).
      If ((TypeCharacterType(Unit, Unit.Cursor) <> TYPE_LONG) And SymbolIs(Unit, (Unit.Cursor + 1), "=")) Then
        SetErrorAt Unit, Unit.Cursor, "A member of an Enum is always a Long; write " & TokenText(Unit, Unit.Cursor) & " without the type character, or with & " & _
          "(VB6: Type-declaration character does not match declared data type)."
        Exit Sub
      End If
      ConfirmTypeCharacter Unit, Unit.Cursor
    End If
    Member = AddNode(Unit, NODE_CONST, TakeToken(Unit), Unit.Root)
    Unit.Nodes(Member).Link = Unit.Nodes(Node).Link
    Unit.Nodes(Member).Flags = TYPE_LONG
    Unit.Nodes(Member).Record = Node
    Unit.Nodes(Member).Member = Previous
    If SymbolIs(Unit, Unit.Cursor, "=") Then
      Call TakeToken(Unit)
      Unit.Nodes(Member).Extra = ParseValue(Unit)
      If HasError(Unit) Then Exit Sub
    End If
    Previous = Member
    If ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_LINE) And (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_END_OF_FILE)) Then
      If Not SymbolIs(Unit, Unit.Cursor, ":") Then
        ReportInsideEnum Unit, Unit.Cursor
        Exit Sub
      End If
      Call TakeToken(Unit)
    End If
  Loop
End Sub

'Expects the end of a line in an Enum block and moves past it. A colon may put more on the line, as VB6 allows
'(Enum Small: One = 1: Two: End Enum; measured 2026-12-17): the cursor then goes past it. Returns False after an
'error.
Private Function ExpectEnumLineEnd(Unit As SourceUnit) As Boolean
  If SymbolIs(Unit, Unit.Cursor, ":") Then
    Call TakeToken(Unit)
    ExpectEnumLineEnd = True
    Exit Function
  End If
  ExpectEnumLineEnd = ExpectLineEnd(Unit)
End Function

'Records what is wrong with a token inside an Enum block.
Private Sub ReportInsideEnum(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "Only members (<name> or <name> = <value>, one on each line) and End Enum can be inside an Enum block (VB6: Invalid inside Enum)."
End Sub

'Tells whether every character of a token is ASCII (1 to 127).
Private Function IsAsciiToken(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Index As Long
  Dim Code As Long

  For Index = Unit.Tokens(Token).Start To ((Unit.Tokens(Token).Start + Unit.Tokens(Token).Length) - 1)
    Code = Unit.Text(Index)
    If ((Code < 1) Or (Code > 127)) Then Exit Function
  Next Index
  IsAsciiToken = True
End Function

'Parses the parameters of a procedure up to its ): [Optional] [ByVal | ByRef] <name>[()] As <type>
'[= <default>], separated by commas. Without ByVal a parameter is ByRef, as in VB6; an array (<name>())
'always is, and gets the caller's array (Bounds = DYNAMIC_BOUNDS). Each becomes a Dim of the procedure marked
'as a parameter; the procedure's Flags counts them. An Optional one gets its default as a NODE_CONST of its
'own (its Member; see there), its value's expression after it; every parameter after it must be Optional
'too (VB6), but for the last of a Property Let or Set, the value it is given (VB6, measured 2026-12-21:
'Property Let P(Optional I As Long = 1, ByVal NewV As Long)). ParamArray <name>() [As Variant] is the last
'parameter, never with Optional ones, ByVal or ByRef
'(VB6, measured 2026-12-12); its Dim gets Length = PASSED_AS_ARGUMENTS (the checks see that it is a Variant).
'The cursor is on the first parameter and ends on the ).
Private Function ParseParameters(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  Dim Node As Long
  Dim Token As Long
  Dim Passing As Long
  Dim IsOptional As Boolean
  Dim SeenOptional As Boolean
  Dim IsArguments As Boolean
  Dim DefaultValue As Long
  Dim ValueAfterOptional As Long

  Do
    If (ValueAfterOptional <> 0) Then
      'A parameter after the one taken as a property's value: that one was no value, so it needed Optional.
      ReportNotOptional Unit, ValueAfterOptional
      Exit Function
    End If
    IsOptional = False
    If TokenIs(Unit, Unit.Cursor, "optional") Then
      IsOptional = True
      SeenOptional = True
      Call TakeToken(Unit)
    End If
    Token = Unit.Cursor
    If TokenIs(Unit, Token, "paramarray") Then
      If SeenOptional Then
        SetErrorAt Unit, Token, "A ParamArray cannot follow Optional parameters (VB6: Can't have paramarrays with optional arguments)."
        Exit Function
      End If
      IsArguments = True
      Call TakeToken(Unit)
      Token = Unit.Cursor
      If (TokenIs(Unit, Token, "byval") Or TokenIs(Unit, Token, "byref")) Then
        ReportParamArrayPassing Unit, Token
        Exit Function
      End If
    ElseIf ((TokenIs(Unit, Token, "byval") Or TokenIs(Unit, Token, "byref")) And TokenIs(Unit, (Token + 1), "paramarray")) Then
      ReportParamArrayPassing Unit, Token
      Exit Function
    End If
    If (SeenOptional And Not IsOptional) Then
      If (Unit.Nodes(Procedure).Accessor <> PROPERTY_LET) And (Unit.Nodes(Procedure).Accessor <> PROPERTY_SET) Then
        ReportNotOptional Unit, Token
        Exit Function
      End If
      'A Property Let's or Set's value, when it is the last.
      ValueAfterOptional = Token
    End If
    Passing = PARAMETER_BYREF
    If TokenIs(Unit, Token, "byval") Then
      Passing = PARAMETER_BYVAL
      Call TakeToken(Unit)
    ElseIf TokenIs(Unit, Token, "byref") Then
      Call TakeToken(Unit)
    ElseIf ((Unit.Tokens(Token).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Token)) Then
      SetErrorAt Unit, Token, "A parameter was expected here."
      Exit Function
    End If
    If ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Unit.Cursor)) Then
      SetErrorAt Unit, Unit.Cursor, "The name of the parameter was expected here."
      Exit Function
    End If
    If RefuseReservedWord(Unit, Unit.Cursor, "parameter", "Syntax error") Then Exit Function
    Node = AddNode(Unit, NODE_DIM, TakeToken(Unit), Procedure)
    Unit.Nodes(Node).Link = Passing
    Unit.Nodes(Procedure).Flags = (Unit.Nodes(Procedure).Flags + 1)
    If (IsArguments And Not SymbolIs(Unit, Unit.Cursor, "(")) Then
      ReportParamArrayType Unit, Unit.Nodes(Node).Token, Unit.Nodes(Node).Token
      Exit Function
    End If
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      If IsOptional Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "An array parameter cannot be Optional (VB6: Optional argument must be Variant or intrinsic type " & _
          "with a default value)."
        Exit Function
      End If
      If (Passing = PARAMETER_BYVAL) Then
        SetErrorAt Unit, Token, "An array parameter is always ByRef; leave out ByVal (VB6: Array argument must be ByRef)."
        Exit Function
      End If
      Call TakeToken(Unit)
      If Not SymbolIs(Unit, Unit.Cursor, ")") Then
        SetErrorAt Unit, Unit.Cursor, "An array parameter has no bounds: write " & TokenText(Unit, Unit.Nodes(Node).Token) & "() (VB6: Expected: ))."
        Exit Function
      End If
      Call TakeToken(Unit)
      Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS
      Unit.Nodes(Node).Size = 8
    End If
    If TokenIs(Unit, Unit.Cursor, "as") Then
      If RefuseTypeAndAs(Unit, Unit.Nodes(Node).Token) Then Exit Function
      Call TakeToken(Unit)
      If Not ParseTypeName(Unit, Node) Then Exit Function
    Else
      'No type: a Variant, also when Optional; or the type of its name's type character (P$).
      UseDefaultType Unit, Node, Unit.Nodes(Node).Token
    End If
    If IsArguments Then
      If ((Unit.Nodes(Node).Qualifier <> 0) Or Not TokenIs(Unit, Unit.Nodes(Node).Extra, "variant")) Then
        ReportParamArrayType Unit, Unit.Nodes(Node).Extra, Unit.Nodes(Node).Token
        Exit Function
      End If
      Unit.Nodes(Node).Length = PASSED_AS_ARGUMENTS
      If Not SymbolIs(Unit, Unit.Cursor, ")") Then
        SetErrorAt Unit, Unit.Cursor, "A ParamArray must be the last parameter (VB6: Expected: ))."
        Exit Function
      End If
    End If
    If IsOptional Then
      'Its default: a constant named like it, not in the tree (Parent is the parameter); without a value
      'written, the checks give it 0, "" or False.
      DefaultValue = AddNode(Unit, NODE_CONST, Unit.Nodes(Node).Token, 0)
      Unit.Nodes(DefaultValue).Parent = Node
      Unit.Nodes(Node).Member = DefaultValue
      If SymbolIs(Unit, Unit.Cursor, "=") Then
        Call TakeToken(Unit)
        Unit.Nodes(DefaultValue).Extra = ParseExpression(Unit, 0)
        If HasError(Unit) Then Exit Function
        If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
      End If
    End If
    If SymbolIs(Unit, Unit.Cursor, ")") Then Exit Do
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then
      SetErrorAt Unit, Unit.Cursor, ", or ) was expected here."
      Exit Function
    End If
    Call TakeToken(Unit)
  Loop
  ParseParameters = True
End Function

'Records that a parameter (Token: its first token) that is not Optional comes after an Optional one (VB6: Expected:
'Optional).
Private Sub ReportNotOptional(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "This parameter comes after an Optional one; every parameter after an Optional one must be Optional too " & _
    "(VB6: Expected: Optional). Only the last parameter of a Property Let or Set, its value, is not."
End Sub

'Records that ByVal or ByRef (Token) is written with ParamArray, which is always ByRef (VB6: Expected: identifier).
Private Sub ReportParamArrayPassing(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "A ParamArray is always ByRef; leave out ByVal and ByRef (VB6: Expected: identifier)."
End Sub

'Records that a ParamArray (its name token, NameToken) is not written as an array of Variant; the message points
'at Token.
Private Sub ReportParamArrayType(Unit As SourceUnit, ByVal Token As Long, ByVal NameToken As Long)
  SetErrorAt Unit, Token, "A ParamArray is an array of Variant: write " & TokenText(Unit, NameToken) & "() As Variant, or " & TokenText(Unit, NameToken) & _
    "() (VB6: ParamArray must be declared as an array of Variant)."
End Sub

'Records that the innermost open block has no end (a procedure or the file ends first).
Private Sub ReportOpenBlock(Unit As SourceUnit, Blocks As BlockStack)
  Dim Node As Long

  Node = Blocks.Nodes(Blocks.Count)
  SetErrorAt Unit, Unit.Nodes(Node).Token, "This " & BlockTitle(Unit, Node) & " has no " & BlockEnd(Unit, Node) & "."
End Sub

'Returns the word that starts a block: If, Do, While, For or Select Case.
Private Function BlockTitle(Unit As SourceUnit, ByVal Node As Long) As String
  If (Unit.Nodes(Node).Kind = NODE_IF) Then
    BlockTitle = "If"
  ElseIf (Unit.Nodes(Node).Kind = NODE_SELECT) Then
    BlockTitle = "Select Case"
  ElseIf (Unit.Nodes(Node).Kind = NODE_WITH) Then
    BlockTitle = "With"
  ElseIf (Unit.Nodes(Node).Flags = LOOP_DO) Then
    BlockTitle = "Do"
  ElseIf (Unit.Nodes(Node).Flags = LOOP_FOR) Then
    BlockTitle = "For"
  Else
    BlockTitle = "While"
  End If
End Function

'Returns the words that end a block: End If, Loop, Next, Wend or End Select.
Private Function BlockEnd(Unit As SourceUnit, ByVal Node As Long) As String
  If (Unit.Nodes(Node).Kind = NODE_IF) Then
    BlockEnd = "End If"
  ElseIf (Unit.Nodes(Node).Kind = NODE_SELECT) Then
    BlockEnd = "End Select"
  ElseIf (Unit.Nodes(Node).Kind = NODE_WITH) Then
    BlockEnd = "End With"
  ElseIf (Unit.Nodes(Node).Flags = LOOP_DO) Then
    BlockEnd = "Loop"
  ElseIf (Unit.Nodes(Node).Flags = LOOP_FOR) Then
    BlockEnd = "Next"
  Else
    BlockEnd = "Wend"
  End If
End Function

'Opens a block: an If or a loop.
Private Sub PushBlock(Unit As SourceUnit, Blocks As BlockStack, ByVal Node As Long)
  If (Blocks.Count = UBound(Blocks.Nodes)) Then ReDim Preserve Blocks.Nodes(1 To (Blocks.Count * 2&)) As Long
  Blocks.Count = (Blocks.Count + 1)
  Blocks.Nodes(Blocks.Count) = Node
  If IsOneLineIf(Unit, Node) Then Blocks.OneLineIfs = (Blocks.OneLineIfs + 1)
End Sub

'Closes the innermost block.
Private Sub PopBlock(Unit As SourceUnit, Blocks As BlockStack)
  If IsOneLineIf(Unit, Blocks.Nodes(Blocks.Count)) Then Blocks.OneLineIfs = (Blocks.OneLineIfs - 1)
  Blocks.Count = (Blocks.Count - 1)
End Sub

'Tells whether a node is a one-line If.
Private Function IsOneLineIf(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_IF) Then IsOneLineIf = (Unit.Nodes(Node).Flags = 1)
End Function

'Tells whether the innermost open block is a loop of the given kind (LOOP_DO or LOOP_WHILE_WEND).
Private Function InLoop(Unit As SourceUnit, Blocks As BlockStack, ByVal LoopKind As Long) As Boolean
  If (Blocks.Count = 0) Then Exit Function
  If (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind <> NODE_LOOP) Then Exit Function
  InLoop = (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Flags = LoopKind)
End Function

'Parses the statements of one line, separated by colons, and moves past the line's end, which also ends
'every one-line If that is open. A loop inside a one-line If must end on the same line. It starts after a
'procedure's first line, or after the colon that ends it (where no label can stand: a label starts its line).
'It stops before End Sub, End Function or End Property after a colon, for ParseStatements (VB6, measured
'2026-12-17), except in a one-line If (VB6: Syntax error).
Private Sub ParseLine(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim Token As Long
  Dim Node As Long

  If Not SymbolIs(Unit, (Unit.Cursor - 1), ":") Then
    If IsLabelStart(Unit, Unit.Cursor) Then
      ParseLabel Unit, Procedure, Blocks
      If HasError(Unit) Then Exit Sub
    End If
  End If
  Do
    Token = Unit.Cursor
    If ((Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE)) Then
      Do While InOneLineIf(Unit, Blocks)
        PopBlock Unit, Blocks
      Loop
      If (Blocks.OneLineIfs > 0) Then
        Node = Blocks.Nodes(Blocks.Count)
        SetErrorAt Unit, Unit.Nodes(Node).Token, "This " & BlockTitle(Unit, Node) & " has no " & BlockEnd(Unit, Node) & _
          " on its line: a loop inside a one-line If must end on the same line."
        Exit Sub
      End If
      Call TakeToken(Unit)
      Exit Sub
    End If
    If SymbolIs(Unit, Token, ":") Then
      Call TakeToken(Unit)
    ElseIf (InSelectBeforeCase(Unit, Blocks) And Not (TokenIs(Unit, Token, "case") Or (TokenIs(Unit, Token, "end") And TokenIs(Unit, (Token + 1), "select")))) Then
      SetErrorAt Unit, Token, "A Case was expected here: nothing can come between Select Case and its first Case."
      Exit Sub
    ElseIf IsProcedureEnd(Unit, Token) Then
      If InOneLineIf(Unit, Blocks) Then
        SetErrorAt Unit, Token, "End " & TokenText(Unit, (Token + 1)) & " cannot be part of a one-line If; give it a line of its own (VB6: Syntax error)."
      End If
      Exit Sub
    ElseIf ((Unit.Tokens(Token).Kind = TOKEN_NUMBER) And (TokenIs(Unit, (Token - 1), "then") Or (TokenIs(Unit, (Token - 1), "else") And Not TokenIs(Unit, (Token - 2), "case")))) Then
      'A line number after Then or Else jumps there, as GoTo does (VB6, measured 2026-12-17).
      If Not IsLineNumber(Unit, Token) Then
        SetErrorAt Unit, Token, "A line number is written with digits only, without &H, &O or a type character."
        Exit Sub
      End If
      Call AddNode(Unit, NODE_GOTO, TakeToken(Unit), CurrentContainer(Unit, Procedure, Blocks))
      CheckStatementEnd Unit, Blocks
      If HasError(Unit) Then Exit Sub
    Else
      If Not MarkWithNames(Unit, Token) Then Exit Sub
      If TokenIs(Unit, Token, "if") Then
        ParseIf Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "elseif") Then
        ParseElseIf Unit, Blocks
      ElseIf TokenIs(Unit, Token, "else") Then
        ParseElse Unit, Blocks
      ElseIf TokenIs(Unit, Token, "end") Then
        ParseEnd Unit, Blocks
      ElseIf TokenIs(Unit, Token, "do") Then
        ParseDo Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "while") Then
        ParseWhile Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "loop") Then
        ParseLoopEnd Unit, Blocks
      ElseIf TokenIs(Unit, Token, "wend") Then
        ParseWend Unit, Blocks
      ElseIf TokenIs(Unit, Token, "select") Then
        ParseSelect Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "case") Then
        ParseCase Unit, Blocks
      ElseIf TokenIs(Unit, Token, "for") Then
        ParseFor Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "next") Then
        ParseNext Unit, Blocks
      ElseIf TokenIs(Unit, Token, "exit") Then
        ParseExit Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "with") Then
        ParseWith Unit, Procedure, Blocks
      ElseIf TokenIs(Unit, Token, "asm") Then
        ParseAsm Unit, Procedure, Blocks
      Else
        ParseStatement Unit, CurrentContainer(Unit, Procedure, Blocks)
        If Not HasError(Unit) Then CheckStatementEnd Unit, Blocks
      End If
      If HasError(Unit) Then Exit Sub
    End If
  Loop
End Sub

'Marks the hidden names (.X, ScanTokens) of the statement that starts at Token, up to the next : or the line's
'end, with the innermost open With block, before the statement is parsed: so With .A belongs to the With
'around it. Outside a With block such a name is an error (VB6: Invalid or unqualified reference). Returns
'False after recording an error.
Private Function MarkWithNames(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Do
    Select Case Unit.Tokens(Token).Kind
      Case TOKEN_END_OF_LINE, TOKEN_END_OF_FILE
        Exit Do
      Case TOKEN_SYMBOL
        If SymbolIs(Unit, Token, ":") Then Exit Do
      Case TOKEN_NAME
        If (Unit.Tokens(Token).Length = 0) Then
          If (Unit.InnermostWith = 0) Then
            ReportDotOutsideWith Unit, Token
            Exit Function
          End If
          Unit.Tokens(Token).WithNode = Unit.InnermostWith
        End If
    End Select
    Token = (Token + 1)
  Loop
  MarkWithNames = True
End Function

'Records that a name starting with a dot (Token: its hidden name) stands outside a With block.
Private Sub ReportDotOutsideWith(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "A name that starts with a dot (.L) can stand only inside a With block (VB6: Invalid or unqualified reference)."
End Sub

'Tells whether a line starts with a line label: a name and a colon (VB6, measured: even where the name is a
'Sub, so Bump: Bump calls it once), or a line number. A reserved word is the statement (Close: X = 1 closes
'the files; VB6 reads Print: and Open: as the statements, measured 2026-12-16).
Private Function IsLabelStart(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
    IsLabelStart = True
  ElseIf ((Unit.Tokens(Token).Kind = TOKEN_NAME) And Not TokenIsKeyword(Unit, Token) And Not IsReservedWord(TokenFolded(Unit, Token))) Then
    IsLabelStart = SymbolIs(Unit, (Token + 1), ":")
  End If
End Function

'Parses the line label at the cursor (IsLabelStart): <name>: or a line number, with or without a colon
'(VB6, measured 2026-12-09). It is a statement of the block it is in; statements may follow on its line.
Private Sub ParseLabel(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim Token As Long

  Token = Unit.Cursor
  If (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
    If Not IsLineNumber(Unit, Token) Then
      SetErrorAt Unit, Token, "A line number is written with digits only, without &H, &O or a type character."
      Exit Sub
    End If
  End If
  If InSelectBeforeCase(Unit, Blocks) Then
    SetErrorAt Unit, Token, "A Case was expected here: nothing can come between Select Case and its first Case."
    Exit Sub
  End If
  Call AddNode(Unit, NODE_LABEL, TakeToken(Unit), CurrentContainer(Unit, Procedure, Blocks))
  If SymbolIs(Unit, Unit.Cursor, ":") Then Call TakeToken(Unit)
End Sub

'Tells whether a number token is a line number: digits only.
Private Function IsLineNumber(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Index As Long
  Dim Text As String

  Text = TokenText(Unit, Token)
  For Index = 1 To Len(Text)
    If ((Mid$(Text, Index, 1) < "0") Or (Mid$(Text, Index, 1) > "9")) Then Exit Function
  Next Index
  IsLineNumber = True
End Function

'Parses GoTo <label>: a name or a line number.
Private Sub ParseGoTo(Unit As SourceUnit, ByVal Container As Long)
  Dim Token As Long

  Call TakeToken(Unit)
  Token = Unit.Cursor
  If (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
    If Not IsLineNumber(Unit, Token) Then
      SetErrorAt Unit, Token, "A line number is written with digits only, without &H, &O or a type character."
      Exit Sub
    End If
  ElseIf ((Unit.Tokens(Token).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Token)) Then
    SetErrorAt Unit, Token, "The name or line number of a label was expected after GoTo."
    Exit Sub
  End If
  Call AddNode(Unit, NODE_GOTO, TakeToken(Unit), Container)
End Sub

'Parses On Error GoTo <label>, On Error GoTo 0, On Error GoTo -1 or On Error Resume Next; anything else is a
'syntax error in VB6 (measured 2026-12-09). On Error Resume Next takes the handler away as On Error GoTo 0 does,
'and an Err.Raise under it goes on (LANGUAGE.md).
'On <value> GoTo, which jumps by a number, is not supported yet.
Private Sub ParseOnError(Unit As SourceUnit, ByVal Container As Long)
  Dim OnToken As Long
  Dim Node As Long
  Dim Token As Long

  OnToken = TakeToken(Unit)
  If Not TokenIs(Unit, Unit.Cursor, "error") Then
    SetErrorAt Unit, OnToken, "On <value> GoTo and On <value> GoSub are not supported yet."
    Exit Sub
  End If
  Call TakeToken(Unit)
  Node = AddNode(Unit, NODE_ON_ERROR, OnToken, Container)
  Unit.Nodes(Node).Flags = ON_ERROR_OFF
  Token = Unit.Cursor
  If TokenIs(Unit, Token, "resume") Then
    If TokenIs(Unit, (Token + 1), "next") Then
      Unit.Nodes(Node).Flags = ON_ERROR_RESUME_NEXT
      Unit.Cursor = (Token + 2)
      Exit Sub
    End If
    Token = (Token + 1)
  ElseIf TokenIs(Unit, Token, "goto") Then
    Token = (Token + 1)
    If SymbolIs(Unit, Token, "-") Then
      If (TokenText(Unit, (Token + 1)) = "1") Then
        Unit.Nodes(Node).Flags = ON_ERROR_RESET
        Unit.Cursor = (Token + 2)
        Exit Sub
      End If
      Token = (Token + 1)
    ElseIf (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
      If IsLineNumber(Unit, Token) Then
        If Not IsZeroNumber(Unit, Token) Then
          Unit.Nodes(Node).Flags = ON_ERROR_GOTO
          Unit.Nodes(Node).Token = Token
        End If
        Unit.Cursor = (Token + 1)
        Exit Sub
      End If
    ElseIf ((Unit.Tokens(Token).Kind = TOKEN_NAME) And Not TokenIsKeyword(Unit, Token)) Then
      Unit.Nodes(Node).Flags = ON_ERROR_GOTO
      Unit.Nodes(Node).Token = Token
      Unit.Cursor = (Token + 1)
      Exit Sub
    End If
  End If
  SetErrorAt Unit, Token, "After On Error, GoTo <label>, GoTo 0, GoTo -1 or Resume Next was expected (VB6: Syntax error)."
End Sub

'Parses Resume, Resume Next, Resume 0 (which is Resume) or Resume <label> (VB6, measured 2026-12-09).
Private Sub ParseResume(Unit As SourceUnit, ByVal Container As Long)
  Dim Node As Long
  Dim Token As Long

  Node = AddNode(Unit, NODE_RESUME, TakeToken(Unit), Container)
  Unit.Nodes(Node).Flags = RESUME_RETRY
  Token = Unit.Cursor
  If TokenIs(Unit, Token, "next") Then
    Unit.Nodes(Node).Flags = RESUME_NEXT
    Unit.Cursor = (Token + 1)
  ElseIf (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
    If Not IsLineNumber(Unit, Token) Then
      SetErrorAt Unit, Token, "A line number is written with digits only, without &H, &O or a type character."
      Exit Sub
    End If
    If Not IsZeroNumber(Unit, Token) Then
      Unit.Nodes(Node).Flags = RESUME_LABEL
      Unit.Nodes(Node).Token = Token
    End If
    Unit.Cursor = (Token + 1)
  ElseIf ((Unit.Tokens(Token).Kind = TOKEN_NAME) And Not TokenIsKeyword(Unit, Token)) Then
    Unit.Nodes(Node).Flags = RESUME_LABEL
    Unit.Nodes(Node).Token = Token
    Unit.Cursor = (Token + 1)
  ElseIf Not IsStatementEnd(Unit, Token) Then
    SetErrorAt Unit, Token, "After Resume, Next, 0, the name or line number of a label, or nothing was expected."
  End If
End Sub

'Tells whether a line number token is 0 (also 00).
Private Function IsZeroNumber(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Index As Long
  Dim Text As String

  Text = TokenText(Unit, Token)
  For Index = 1 To Len(Text)
    If (Mid$(Text, Index, 1) <> "0") Then Exit Function
  Next Index
  IsZeroNumber = True
End Function

'After a statement: the line must end, or a colon must follow, or Else when a one-line If is open.
Private Sub CheckStatementEnd(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long

  Token = Unit.Cursor
  If ((Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE)) Then Exit Sub
  If SymbolIs(Unit, Token, ":") Then Exit Sub
  If TokenIs(Unit, Token, "else") Then
    If InOneLineIf(Unit, Blocks) Then Exit Sub
  End If
  SetErrorAt Unit, Token, "Nothing more was expected on this line."
End Sub

'Tells whether the innermost open block is a one-line If.
Private Function InOneLineIf(Unit As SourceUnit, Blocks As BlockStack) As Boolean
  If (Blocks.Count > 0) Then InOneLineIf = IsOneLineIf(Unit, Blocks.Nodes(Blocks.Count))
End Function

'Tells whether the innermost open block is a Select Case that has no Case yet.
Private Function InSelectBeforeCase(Unit As SourceUnit, Blocks As BlockStack) As Boolean
  If (Blocks.Count = 0) Then Exit Function
  If (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind <> NODE_SELECT) Then Exit Function
  InSelectBeforeCase = (Unit.Nodes(Blocks.Nodes(Blocks.Count)).FirstChild = 0)
End Function

'Parses Select Case <value>, which starts a block of Cases that End Select ends.
Private Sub ParseSelect(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim Token As Long
  Dim Node As Long

  Token = TakeToken(Unit)
  If Not TokenIs(Unit, Unit.Cursor, "case") Then
    SetErrorAt Unit, Unit.Cursor, "Case was expected after Select."
    Exit Sub
  End If
  Call TakeToken(Unit)
  Node = AddNode(Unit, NODE_SELECT, Token, CurrentContainer(Unit, Procedure, Blocks))
  Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
  Unit.Nodes(Node).Extra = ParseValue(Unit)
  If HasError(Unit) Then Exit Sub
  PushBlock Unit, Blocks, Node
  CheckStatementEnd Unit, Blocks
End Sub

'Parses Case Else, or Case and a list of items: <value>, <value> To <value>, or Is <comparison> <value>
'(Is may be left out, as in VB6). Each item becomes a child of the Case.
Private Sub ParseCase(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long
  Dim SelectNode As Long
  Dim CaseNode As Long
  Dim Item As Long
  Dim Comparison As Long

  Token = TakeToken(Unit)
  If (Blocks.Count > 0) Then SelectNode = Blocks.Nodes(Blocks.Count)
  If (SelectNode <> 0) Then
    If (Unit.Nodes(SelectNode).Kind <> NODE_SELECT) Then SelectNode = 0
  End If
  If (SelectNode = 0) Then
    SetErrorAt Unit, Token, "This Case has no Select Case before it."
    Exit Sub
  End If
  If (Unit.Nodes(SelectNode).LastChild <> 0) Then
    If (Unit.Nodes(Unit.Nodes(SelectNode).LastChild).Flags = 1) Then
      SetErrorAt Unit, Token, "Case cannot come after Case Else."
      Exit Sub
    End If
  End If
  CaseNode = AddNode(Unit, NODE_CASE, Token, SelectNode)
  If TokenIs(Unit, Unit.Cursor, "else") Then
    Unit.Nodes(CaseNode).Flags = 1
    Call TakeToken(Unit)
    CheckStatementEnd Unit, Blocks
    Exit Sub
  End If
  Do
    Comparison = 0
    If TokenIs(Unit, Unit.Cursor, "is") Then
      Call TakeToken(Unit)
      Comparison = ComparisonAt(Unit, Unit.Cursor)
      If (Comparison = 0) Then
        SetErrorAt Unit, Unit.Cursor, "A comparison (=, <>, <, >, <= or >=) was expected after Is."
        Exit Sub
      End If
    Else
      Comparison = ComparisonAt(Unit, Unit.Cursor)
    End If
    If (Comparison <> 0) Then
      Call TakeToken(Unit)
      If ((Comparison = COMPARE_NOT_EQUAL) Or (Comparison = COMPARE_LESS_OR_EQUAL) Or (Comparison = COMPARE_GREATER_OR_EQUAL)) Then Call TakeToken(Unit)
      Item = ParseCaseItem(Unit, CaseNode, NODE_CASE_VALUE)
      If HasError(Unit) Then Exit Sub
      Unit.Nodes(Item).Link = Comparison
    Else
      Item = ParseCaseItem(Unit, CaseNode, NODE_CASE_VALUE)
      If HasError(Unit) Then Exit Sub
      If TokenIs(Unit, Unit.Cursor, "to") Then
        Unit.Nodes(Item).Kind = NODE_CASE_LOW
        Call TakeToken(Unit)
        Call ParseCaseItem(Unit, CaseNode, NODE_CASE_HIGH)
        If HasError(Unit) Then Exit Sub
      Else
        Unit.Nodes(Item).Link = COMPARE_EQUAL
      End If
    End If
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
  Loop
  CheckStatementEnd Unit, Blocks
End Sub

'Parses the value of a Case item into a new child of the Case. Returns the item's node.
Private Function ParseCaseItem(Unit As SourceUnit, ByVal CaseNode As Long, ByVal Kind As Long) As Long
  Dim Node As Long

  Node = AddNode(Unit, Kind, Unit.Cursor, CaseNode)
  Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
  Unit.Nodes(Node).Extra = ParseValue(Unit)
  ParseCaseItem = Node
End Function

'Returns the node new statements are added to: the current branch of the innermost open If, the current
'Case of the innermost Select Case, the innermost open loop, or the procedure.
Private Function CurrentContainer(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack) As Long
  If (Blocks.Count = 0) Then
    CurrentContainer = Procedure
  ElseIf ((Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind = NODE_IF) Or (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind = NODE_SELECT)) Then
    CurrentContainer = Unit.Nodes(Blocks.Nodes(Blocks.Count)).LastChild
  Else
    CurrentContainer = Blocks.Nodes(Blocks.Count)
  End If
End Function

'Parses Do [While|Until <condition>], which starts a Do loop.
Private Sub ParseDo(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim LoopNode As Long

  LoopNode = AddNode(Unit, NODE_LOOP, TakeToken(Unit), CurrentContainer(Unit, Procedure, Blocks))
  Unit.Nodes(LoopNode).Flags = LOOP_DO
  PushBlock Unit, Blocks, LoopNode
  If (TokenIs(Unit, Unit.Cursor, "while") Or TokenIs(Unit, Unit.Cursor, "until")) Then
    If Not ParseTest(Unit, LoopNode) Then Exit Sub
  End If
  CheckStatementEnd Unit, Blocks
End Sub

'Parses While <condition>, which starts a While ... Wend loop.
Private Sub ParseWhile(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim LoopNode As Long

  LoopNode = AddNode(Unit, NODE_LOOP, Unit.Cursor, CurrentContainer(Unit, Procedure, Blocks))
  Unit.Nodes(LoopNode).Flags = LOOP_WHILE_WEND
  PushBlock Unit, Blocks, LoopNode
  If Not ParseTest(Unit, LoopNode) Then Exit Sub
  CheckStatementEnd Unit, Blocks
End Sub

'Parses While or Until and a condition into a test node, the loop's next child. Returns False after an error.
Private Function ParseTest(Unit As SourceUnit, ByVal LoopNode As Long) As Boolean
  Dim Test As Long

  If TokenIs(Unit, Unit.Cursor, "until") Then
    Test = AddNode(Unit, NODE_UNTIL_TEST, TakeToken(Unit), LoopNode)
  Else
    Test = AddNode(Unit, NODE_WHILE_TEST, TakeToken(Unit), LoopNode)
  End If
  Unit.Nodes(Test).Flags = (Unit.NodeCount + 1)
  Unit.Nodes(Test).Extra = ParseValue(Unit)
  ParseTest = Not HasError(Unit)
End Function

'Parses Loop [While|Until <condition>], which ends the innermost Do loop.
Private Sub ParseLoopEnd(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long
  Dim LoopNode As Long
  Dim First As Long

  Token = TakeToken(Unit)
  If Not InLoop(Unit, Blocks, LOOP_DO) Then
    SetErrorAt Unit, Token, "This Loop has no Do before it."
    Exit Sub
  End If
  LoopNode = Blocks.Nodes(Blocks.Count)
  If TokenIs(Unit, Unit.Cursor, "else") Then
    'VB6 refuses Else right after a bare Loop (Syntax error, measured 2026-12-17; the owner chose to refuse it).
    SetErrorAt Unit, Unit.Cursor, "Else cannot come right after Loop; write Loop: Else (VB6: Syntax error)."
    Exit Sub
  End If
  If (TokenIs(Unit, Unit.Cursor, "while") Or TokenIs(Unit, Unit.Cursor, "until")) Then
    First = Unit.Nodes(LoopNode).FirstChild
    If (First <> 0) Then
      If ((Unit.Nodes(First).Kind = NODE_WHILE_TEST) Or (Unit.Nodes(First).Kind = NODE_UNTIL_TEST)) Then
        SetErrorAt Unit, Token, "This Do has a condition already; Do and Loop cannot both have one."
        Exit Sub
      End If
    End If
    If Not ParseTest(Unit, LoopNode) Then Exit Sub
  End If
  PopBlock Unit, Blocks
  CheckStatementEnd Unit, Blocks
End Sub

'Parses Wend, which ends the innermost While loop.
Private Sub ParseWend(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long

  Token = TakeToken(Unit)
  If Not InLoop(Unit, Blocks, LOOP_WHILE_WEND) Then
    SetErrorAt Unit, Token, "This Wend has no While before it."
    Exit Sub
  End If
  PopBlock Unit, Blocks
  CheckStatementEnd Unit, Blocks
End Sub

'Parses For <counter> = <start> To <end> [Step <step>], which starts a For loop that Next ends. The counter
'is checked in modCheck; start, end and step become the loop's first children (NODE_FOR_VALUE).
Private Sub ParseFor(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim Token As Long
  Dim Counter As Long
  Dim Member As Long
  Dim LoopNode As Long
  Dim Index As Long
  Dim Other As Long

  Token = TakeToken(Unit)
  Counter = Unit.Cursor
  If TokenIs(Unit, Counter, "each") Then
    SetErrorAt Unit, Counter, "For Each is not supported yet."
    Exit Sub
  End If
  'A member of the With's object or record (For .M = ...; the With's hidden name, of length 0) is checked as one
  'written in full (CheckCounter).
  If (((Unit.Tokens(Counter).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Counter)) And (Unit.Tokens(Counter).Length <> 0)) Then
    SetErrorAt Unit, Counter, "The name of the counter variable was expected here."
    Exit Sub
  End If
  Member = QualifiedEnd(Unit, Counter)
  If (Member = 0) Then Exit Sub
  If SymbolIs(Unit, (Member + 1), "(") Then
    'VB6 compiles For A(1) = ... (an array's element); a property with arguments there (For GH.P2(1)) VB6 refuses.
    SetErrorAt Unit, Counter, "A name with (...) after it as the counter of a For is not supported yet (VB6 takes an array's element there)."
    Exit Sub
  End If
  For Index = 1 To Blocks.Count
    Other = Blocks.Nodes(Index)
    If (Unit.Nodes(Other).Kind = NODE_LOOP) Then
      If (Unit.Nodes(Other).Flags = LOOP_FOR) Then
        If (StrComp(TokenFolded(Unit, Unit.Nodes(Other).Extra), TokenFolded(Unit, Member), vbBinaryCompare) = 0) Then
          SetErrorAt Unit, Member, """" & TokenText(Unit, Member) & """ is already the counter of the For on line " & _
            CStr(Unit.Tokens(Unit.Nodes(Other).Token).Line) & ", which is still open."
          Exit Sub
        End If
      End If
    End If
  Next Index
  Unit.Cursor = (Member + 1)
  If Not SymbolIs(Unit, Unit.Cursor, "=") Then
    SetErrorAt Unit, Unit.Cursor, "= was expected here."
    Exit Sub
  End If
  Call TakeToken(Unit)
  LoopNode = AddNode(Unit, NODE_LOOP, Token, CurrentContainer(Unit, Procedure, Blocks))
  Unit.Nodes(LoopNode).Flags = LOOP_FOR
  Unit.Nodes(LoopNode).Extra = Member
  If (Member <> Counter) Then Unit.Nodes(LoopNode).Qualifier = Counter
  PushBlock Unit, Blocks, LoopNode
  If Not ParseForValue(Unit, LoopNode) Then Exit Sub
  If Not TokenIs(Unit, Unit.Cursor, "to") Then
    SetErrorAt Unit, Unit.Cursor, "To was expected here."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If Not ParseForValue(Unit, LoopNode) Then Exit Sub
  If TokenIs(Unit, Unit.Cursor, "step") Then
    Call TakeToken(Unit)
    If Not ParseForValue(Unit, LoopNode) Then Exit Sub
  End If
  CheckStatementEnd Unit, Blocks
End Sub

'Parses a start, end or step value of a For into the loop's next child. Returns False after an error.
Private Function ParseForValue(Unit As SourceUnit, ByVal LoopNode As Long) As Boolean
  Dim Node As Long

  Node = AddNode(Unit, NODE_FOR_VALUE, Unit.Cursor, LoopNode)
  Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
  Unit.Nodes(Node).Extra = ParseValue(Unit)
  ParseForValue = Not HasError(Unit)
End Function

'Parses Next [<counter> [, <counter>]...]: each name ends the innermost For, which must count it (VB6), with
'the module's name in front when the For has it.
Private Sub ParseNext(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long
  Dim Place As Long
  Dim LoopNode As Long
  Dim Member As Long
  Dim Written As String
  Dim Counted As String

  Token = TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "else") Then
    'VB6 refuses Else right after a bare Next (Syntax error, measured 2026-12-17; the owner chose to refuse it).
    SetErrorAt Unit, Unit.Cursor, "Else cannot come right after Next; write Next: Else, or name the counter (Next N Else) (VB6: Syntax error)."
    Exit Sub
  End If
  Do
    Place = Token
    If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_NAME) Then Place = Unit.Cursor
    If Not InLoop(Unit, Blocks, LOOP_FOR) Then
      SetErrorAt Unit, Place, "This Next has no For before it."
      Exit Sub
    End If
    LoopNode = Blocks.Nodes(Blocks.Count)
    If (Unit.Tokens(Unit.Cursor).Kind = TOKEN_NAME) Then
      Member = QualifiedEnd(Unit, Unit.Cursor)
      If (Member = 0) Then Exit Sub
      Written = TokenText(Unit, Member)
      If (Member <> Unit.Cursor) Then Written = TokenText(Unit, Unit.Cursor) & "." & Written
      Counted = TokenText(Unit, Unit.Nodes(LoopNode).Extra)
      If (Unit.Nodes(LoopNode).Qualifier <> 0) Then Counted = TokenText(Unit, Unit.Nodes(LoopNode).Qualifier) & "." & Counted
      If (StrComp(FoldName(Written), FoldName(Counted), vbBinaryCompare) <> 0) Then
        SetErrorAt Unit, Unit.Cursor, "This Next names """ & Written & """, but the For it ends counts """ & Counted & """."
        Exit Sub
      End If
      If (TypeCharacterType(Unit, Member) <> TYPE_NONE) Then
        'A type character on Next's counter (Next I%) goes onto the For's, which the checks hold against the
        'counter's type (modCheck: CheckTypeCharacters); For I% ... Next I& is refused here.
        If (TypeCharacterType(Unit, Unit.Nodes(LoopNode).Extra) = TYPE_NONE) Then
          Unit.Tokens(Unit.Nodes(LoopNode).Extra).TypeCharacter = TypeCharacterType(Unit, Member)
        ElseIf (TypeCharacterType(Unit, Unit.Nodes(LoopNode).Extra) <> TypeCharacterType(Unit, Member)) Then
          SetErrorAt Unit, Member, "This Next names " & TokenTextWithCharacter(Unit, Member) & ", but the For it ends counts " & _
            TokenTextWithCharacter(Unit, Unit.Nodes(LoopNode).Extra) & "; write the same type character on both, or none on Next."
          Exit Sub
        End If
        ConfirmTypeCharacter Unit, Member
      End If
      Unit.Cursor = (Member + 1)
    End If
    PopBlock Unit, Blocks
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of a For counter was expected here."
      Exit Sub
    End If
  Loop
  CheckStatementEnd Unit, Blocks
End Sub

'Parses Exit Do (leaves the innermost Do loop, also from inside a While loop, as in VB6), Exit For, Exit Loop
'(leaves every loop at once: the outermost one in the procedure), Exit Sub and Exit Function.
Private Sub ParseExit(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim Token As Long
  Dim Index As Long
  Dim Target As Long
  Dim Node As Long

  Token = TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "do") Then
    For Index = Blocks.Count To 1 Step -1
      If (Unit.Nodes(Blocks.Nodes(Index)).Kind = NODE_LOOP) Then
        If (Unit.Nodes(Blocks.Nodes(Index)).Flags = LOOP_DO) Then
          Target = Blocks.Nodes(Index)
          Exit For
        End If
      End If
    Next Index
    If (Target = 0) Then
      SetErrorAt Unit, Token, "Exit Do can only be inside a Do loop."
      Exit Sub
    End If
  ElseIf TokenIs(Unit, Unit.Cursor, "loop") Then
    For Index = 1 To Blocks.Count
      If (Unit.Nodes(Blocks.Nodes(Index)).Kind = NODE_LOOP) Then
        Target = Blocks.Nodes(Index)
        Exit For
      End If
    Next Index
    If (Target = 0) Then
      SetErrorAt Unit, Token, "Exit Loop can only be inside a loop."
      Exit Sub
    End If
  ElseIf TokenIs(Unit, Unit.Cursor, "for") Then
    For Index = Blocks.Count To 1 Step -1
      If (Unit.Nodes(Blocks.Nodes(Index)).Kind = NODE_LOOP) Then
        If (Unit.Nodes(Blocks.Nodes(Index)).Flags = LOOP_FOR) Then
          Target = Blocks.Nodes(Index)
          Exit For
        End If
      End If
    Next Index
    If (Target = 0) Then
      SetErrorAt Unit, Token, "Exit For can only be inside a For loop."
      Exit Sub
    End If
  ElseIf (TokenIs(Unit, Unit.Cursor, "sub") Or TokenIs(Unit, Unit.Cursor, "function") Or TokenIs(Unit, Unit.Cursor, "property")) Then
    'Exit Sub, Exit Function or Exit Property: the one the procedure is.
    If (Unit.Nodes(Procedure).Accessor <> 0) Then
      Target = Procedure
      If Not TokenIs(Unit, Unit.Cursor, "property") Then Target = 0
    ElseIf (Unit.Nodes(Procedure).Kind = NODE_SUB) Then
      If TokenIs(Unit, Unit.Cursor, "sub") Then Target = Procedure
    ElseIf TokenIs(Unit, Unit.Cursor, "function") Then
      Target = Procedure
    End If
    If (Target = 0) Then
      SetErrorAt Unit, Token, "Exit " & TokenText(Unit, Unit.Cursor) & " cannot leave this procedure: it is a " & ProcedureWord(Unit, Procedure) & _
        " (Exit " & ProcedureWord(Unit, Procedure) & " leaves it)."
      Exit Sub
    End If
  Else
    SetErrorAt Unit, Unit.Cursor, "Do, For, Loop, Sub, Function or Property was expected after Exit."
    Exit Sub
  End If
  Call TakeToken(Unit)
  Node = AddNode(Unit, NODE_EXIT, Token, CurrentContainer(Unit, Procedure, Blocks))
  Unit.Nodes(Node).Link = Target
  CheckStatementEnd Unit, Blocks
End Sub

'Returns the word a procedure's kind is written with: Sub, Function or Property.
Private Function ProcedureWord(Unit As SourceUnit, ByVal Procedure As Long) As String
  If (Unit.Nodes(Procedure).Accessor <> 0) Then
    ProcedureWord = "Property"
  ElseIf (Unit.Nodes(Procedure).Kind = NODE_SUB) Then
    ProcedureWord = "Sub"
  Else
    ProcedureWord = "Function"
  End If
End Function

'Parses If <condition> Then. When the line ends after Then, it starts a block If that End If ends; anything
'else after Then makes a one-line If, which ends with its line (VB6, measured: also "Then:").
Private Sub ParseIf(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim Token As Long
  Dim IfNode As Long

  Token = TakeToken(Unit)
  IfNode = AddNode(Unit, NODE_IF, Token, CurrentContainer(Unit, Procedure, Blocks))
  If Not ParseCondition(Unit, IfNode, Token) Then Exit Sub
  If ((Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_FILE)) Then
    If (Blocks.OneLineIfs > 0) Then
      SetErrorAt Unit, Token, "A block If cannot start inside a one-line If; give it a line of its own."
      Exit Sub
    End If
  Else
    Unit.Nodes(IfNode).Flags = 1
  End If
  PushBlock Unit, Blocks, IfNode
End Sub

'Returns the innermost open block when it is an If, otherwise 0.
Private Function InnermostIf(Unit As SourceUnit, Blocks As BlockStack) As Long
  If (Blocks.Count = 0) Then Exit Function
  If (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind = NODE_IF) Then InnermostIf = Blocks.Nodes(Blocks.Count)
End Function

'Parses a condition and Then into a new branch of an If; Token is the If or ElseIf. Returns False after an
'error.
Private Function ParseCondition(Unit As SourceUnit, ByVal IfNode As Long, ByVal Token As Long) As Boolean
  Dim Branch As Long

  Branch = AddNode(Unit, NODE_BRANCH, Token, IfNode)
  Unit.Nodes(Branch).Flags = (Unit.NodeCount + 1)
  Unit.Nodes(Branch).Extra = ParseValue(Unit)
  If HasError(Unit) Then Exit Function
  If Not TokenIs(Unit, Unit.Cursor, "then") Then
    SetErrorAt Unit, Unit.Cursor, "Then was expected here."
    Exit Function
  End If
  Call TakeToken(Unit)
  ParseCondition = True
End Function

'Parses ElseIf <condition> Then: a new branch of the innermost block If.
Private Sub ParseElseIf(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long
  Dim IfNode As Long

  Token = Unit.Cursor
  IfNode = InnermostIf(Unit, Blocks)
  If (IfNode = 0) Then
    SetErrorAt Unit, Token, "This ElseIf has no If before it."
    Exit Sub
  End If
  If (Unit.Nodes(IfNode).Flags = 1) Then
    SetErrorAt Unit, Token, "ElseIf cannot be part of a one-line If; write a block If (If ... Then at the end of its line)."
    Exit Sub
  End If
  If HasElse(Unit, IfNode) Then
    SetErrorAt Unit, Token, "ElseIf cannot come after Else."
    Exit Sub
  End If
  Call TakeToken(Unit)
  Call ParseCondition(Unit, IfNode, Token)
End Sub

'Parses Else: the last branch of the innermost If. When that one-line If has its Else already, the Else
'belongs to the one-line If around it (VB6, measured).
Private Sub ParseElse(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long
  Dim IfNode As Long
  Dim Closed As Boolean

  Token = TakeToken(Unit)
  Do
    IfNode = InnermostIf(Unit, Blocks)
    If Closed Then
      If Not InOneLineIf(Unit, Blocks) Then
        SetErrorAt Unit, Token, "This Else has no one-line If left on its line to belong to."
        Exit Sub
      End If
    End If
    If (IfNode = 0) Then
      SetErrorAt Unit, Token, "This Else has no If before it."
      Exit Sub
    End If
    If Not HasElse(Unit, IfNode) Then Exit Do
    If (Unit.Nodes(IfNode).Flags = 0) Then
      SetErrorAt Unit, Token, "This If already has an Else."
      Exit Sub
    End If
    PopBlock Unit, Blocks
    Closed = True
  Loop
  Call AddNode(Unit, NODE_BRANCH, Token, IfNode)
End Sub

'Tells whether an If's last branch is its Else (the only branch without a condition).
Private Function HasElse(Unit As SourceUnit, ByVal IfNode As Long) As Boolean
  HasElse = (Unit.Nodes(Unit.Nodes(IfNode).LastChild).Flags = 0)
End Function

'Parses End If, End Select or End With, which end the innermost block. End Sub, End Function and End Property
'end the procedure (ParseLine stops before them, for ParseStatements).
Private Sub ParseEnd(Unit As SourceUnit, Blocks As BlockStack)
  Dim Token As Long

  Token = Unit.Cursor
  If TokenIs(Unit, (Token + 1), "if") Then
    If (InnermostIf(Unit, Blocks) = 0) Then
      SetErrorAt Unit, Token, "This End If has no block If before it."
      Exit Sub
    End If
    If InOneLineIf(Unit, Blocks) Then
      SetErrorAt Unit, Token, "This End If has no block If before it; a one-line If needs no End If."
      Exit Sub
    End If
    PopBlock Unit, Blocks
    Unit.Cursor = (Token + 2)
    CheckStatementEnd Unit, Blocks
  ElseIf TokenIs(Unit, (Token + 1), "select") Then
    If (Blocks.Count = 0) Then
      SetErrorAt Unit, Token, "This End Select has no Select Case before it."
      Exit Sub
    End If
    If (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind <> NODE_SELECT) Then
      SetErrorAt Unit, Token, "This End Select has no Select Case before it."
      Exit Sub
    End If
    PopBlock Unit, Blocks
    Unit.Cursor = (Token + 2)
    CheckStatementEnd Unit, Blocks
  ElseIf TokenIs(Unit, (Token + 1), "with") Then
    If (Blocks.Count = 0) Then
      SetErrorAt Unit, Token, "This End With has no With before it."
      Exit Sub
    End If
    If (Unit.Nodes(Blocks.Nodes(Blocks.Count)).Kind <> NODE_WITH) Then
      SetErrorAt Unit, Token, "This End With has no With before it."
      Exit Sub
    End If
    Unit.InnermostWith = Unit.Nodes(Blocks.Nodes(Blocks.Count)).Origin
    PopBlock Unit, Blocks
    Unit.Cursor = (Token + 2)
    CheckStatementEnd Unit, Blocks
  Else
    SetErrorAt Unit, Token, "End without Sub or Function is not supported yet."
  End If
End Sub

'Parses an expression and checks what follows it for operators that are not supported yet and a ) too many.
'Returns its top node.
Private Function ParseValue(Unit As SourceUnit) As Long
  ParseValue = ParseExpression(Unit, 0)
  If HasError(Unit) Then Exit Function
  If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
  If SymbolIs(Unit, Unit.Cursor, ")") Then SetErrorAt Unit, Unit.Cursor, "This ) has no ( before it."
End Function

'Parses one statement inside a procedure: Dim, [Let] <name> = <expression>, [Let] <name>(<indexes>) =
'<expression>, or a call: <name> or Call <name>[()]. Container is the procedure or the block that the statement belongs to.
Private Sub ParseStatement(Unit As SourceUnit, ByVal Container As Long)
  Dim Token As Long
  Dim Node As Long
  Dim Member As Long
  Dim Closing As Long

  If TokenIs(Unit, Unit.Cursor, "dim") Then
    ParseDim Unit, Container, False
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "static") Then
    ParseDim Unit, Container, True
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "const") Then
    ParseConst Unit, Container, 0
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "redim") Then
    ParseReDim Unit, Container
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "erase") Then
    ParseErase Unit, Container
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "then") Then
    SetErrorAt Unit, Unit.Cursor, "This Then has no If before it."
    Exit Sub
  End If
  If RefuseModuleOnly(Unit, Unit.Cursor) Then Exit Sub
  If TokenIs(Unit, Unit.Cursor, "goto") Then
    ParseGoTo Unit, Container
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "on") Then
    ParseOnError Unit, Container
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "resume") Then
    ParseResume Unit, Container
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "call") Then
    Call TakeToken(Unit)
    Token = Unit.Cursor
    If (TokenIs(Unit, Token, "error") And SymbolIs(Unit, (Token + 1), "(")) Then
      'Call Error(n): the library's Error(n), its text thrown away, as VB6 takes it (measured 2026-12-16).
    ElseIf ((Unit.Tokens(Token).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Token)) Then
      SetErrorAt Unit, Token, "The name of a Sub or Function was expected after Call."
      Exit Sub
    End If
    Member = QualifiedEnd(Unit, Token)
    If (Member = 0) Then Exit Sub
    If SymbolIs(Unit, (Member + 1), "(") Then
      Closing = ClosingParenthesis(Unit, (Member + 1))
      If (Closing <> 0) Then
        If SymbolIs(Unit, (Closing + 1), ".") Then
          'A procedure of the object an element or a call gives (Call A(1).Run, Call Make().Twice(2)).
          ParseCalledHeldCall Unit, Container, Token
          Exit Sub
        End If
      End If
    End If
    ParseCallStatement Unit, Container, True
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "set") Then
    ParseSet Unit, Container
    Exit Sub
  End If
  If TokenIs(Unit, Unit.Cursor, "property") Then
    'Property is a name (VB6), but a statement that starts with it only gives it a value (Property = 5,
    'Property.L = 5); Property 7 and Property(1) = 5 are VB6 syntax errors (measured 2026-12-14).
    If Not (SymbolIs(Unit, (Unit.Cursor + 1), "=") Or SymbolIs(Unit, (Unit.Cursor + 1), ".")) Then
      SetErrorAt Unit, Unit.Cursor, "A statement that starts with Property can only give it a value (Property = ..., Property.Member = ...); " & _
        "call a Sub named Property with Call Property(...) (VB6: Syntax error)."
      Exit Sub
    End If
  End If
  If (TokenIs(Unit, Unit.Cursor, "name") And SymbolIs(Unit, (Unit.Cursor + 1), "(")) Then
    'Name starts VB6's statement that renames a file, so Name(1) = 5 is a syntax error there, although an array
    'may be named Name and Name = 5 is taken (measured 2026-12-16).
    SetErrorAt Unit, Unit.Cursor, "A statement cannot start with Name( (Name starts the statement that renames a file); " & _
      "give an element of an array named Name a value with Let Name(...) = ... (VB6: Syntax error)."
    Exit Sub
  End If
  If ParseFileStatement(Unit, Container) Then Exit Sub
  If IsUnsupportedStatement(Unit, Unit.Cursor) Then Exit Sub
  If (TokenIs(Unit, Unit.Cursor, "let") And (Unit.Tokens(Unit.Cursor + 1).Kind = TOKEN_NAME)) Then Call TakeToken(Unit)
  If (TokenIs(Unit, Unit.Cursor, "nothing") And SymbolIs(Unit, (Unit.Cursor + 1), ".")) Then
    'Nothing.X = 1, Nothing.X (VB6, measured 2026-12-21: Syntax error, as Empty.X and Null.X in QualifiedEnd).
    ReportValueBeforeDot Unit, Unit.Cursor
    Exit Sub
  End If
  Token = Unit.Cursor
  Member = Token
  If StartsName(Unit, Token) Then
    Member = QualifiedEnd(Unit, Token)
    If (Member = 0) Then Exit Sub
    If SymbolIs(Unit, (Member + 1), "(") Then
      'An element, maybe with members and more elements after it (T(1).L = 5, T(1).V(2) = 5).
      Closing = ReferenceEnd(Unit, Member)
      If HasError(Unit) Then Exit Sub
      If (Closing <> 0) Then
        If SymbolIs(Unit, (Closing + 1), "=") Then
          ParseElementAssignment Unit, Container, Token, NODE_ASSIGNMENT, 0
          Exit Sub
        End If
        If (Unit.Tokens(Closing).Kind = TOKEN_NAME) Then
          'A procedure of the object an element or a call gives (A(1).Run 5, Make().Run).
          ParseHeldCallStatement Unit, Container, Token, Closing
          Exit Sub
        End If
        If SymbolIs(Unit, (ClosingParenthesis(Unit, (Member + 1)) + 1), "(") Then
          'An element of the array a call gives, alone (F()(2)).
          SetErrorAt Unit, (ClosingParenthesis(Unit, (Member + 1)) + 1), "An element of the array " & TokenText(Unit, Member) & _
            " gives is a value, not a statement (VB6: Syntax error)."
          Exit Sub
        End If
      End If
    End If
  End If
  If ((Unit.Tokens(Token).Kind = TOKEN_NAME) And SymbolIs(Unit, (Member + 1), "=")) Then
    If (TokenIsKeyword(Unit, Token) And Not TokenIs(Unit, Token, "date") And Not ((Member <> Token) And StartsName(Unit, Token))) Then
      SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is a keyword; it cannot be given a value."
      Exit Sub
    End If
    Node = AddNode(Unit, NODE_ASSIGNMENT, Member, Container)
    If (Member <> Token) Then Unit.Nodes(Node).Qualifier = Token
    Unit.Cursor = (Member + 2)
    Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
    If (Member <> Token) Then ReserveChain Unit, Node, (DotCount(Token, Member) + 1)
    Unit.Nodes(Node).Extra = ParseValue(Unit)
    If Not HasError(Unit) Then ReserveStoreCall Unit, Node
  ElseIf StartsName(Unit, Token) Then
    'A call without Call: the name, then its arguments without parentheses (VB6).
    If Unit.Tokens(Token).Bracketed Then
      'VB6 gives a syntax error for [Go] and [Go] 1, and takes Call [Go] (measured 2026-12-17).
      SetErrorAt Unit, Token, "A statement cannot start with a call of a name in brackets ([" & TokenText(Unit, Token) & "]); write Call [" & _
        TokenText(Unit, Token) & "] (VB6: Syntax error)."
      Exit Sub
    End If
    ParseCallStatement Unit, Container, False
  ElseIf (TokenIs(Unit, Token, "len") Or TokenIs(Unit, Token, "lenb")) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " gives a value; it cannot be a statement or be set (VB6: Syntax error)."
  ElseIf TokenIs(Unit, Token, "date") Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " gives a value; it cannot be a statement (VB6: Invalid use of property). Use its value, as in X = " & _
      TokenText(Unit, Token) & "."
  ElseIf (Unit.Tokens(Token).Kind = TOKEN_NAME) Then
    SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is not supported yet."
  Else
    SetErrorAt Unit, Token, "A statement was expected here."
  End If
End Sub

'Parses Set <name> = <object>, which stores a reference to an object (or Nothing); the name may have members
'before it (X.Other). The node is a NODE_SET. An element (Set A(1) = X), maybe with members after it (Set
'A(1).Other = X), is parsed as ParseElementAssignment parses one.
Private Sub ParseSet(Unit As SourceUnit, ByVal Container As Long)
  Dim Token As Long
  Dim Member As Long
  Dim Node As Long
  Dim Closing As Long

  Call TakeToken(Unit)
  Token = Unit.Cursor
  If (TokenIs(Unit, Token, "nothing") And SymbolIs(Unit, (Token + 1), ".")) Then
    ReportValueBeforeDot Unit, Token
    Exit Sub
  End If
  If Not StartsName(Unit, Token) Then
    SetErrorAt Unit, Token, "The name of an object variable was expected after Set."
    Exit Sub
  End If
  Member = QualifiedEnd(Unit, Token)
  If (Member = 0) Then Exit Sub
  If SymbolIs(Unit, (Member + 1), "(") Then
    Closing = ReferenceEnd(Unit, Member)
    If HasError(Unit) Then Exit Sub
    If (Closing <> 0) Then
      If SymbolIs(Unit, (Closing + 1), "=") Then
        ParseElementAssignment Unit, Container, Token, NODE_SET, 0
        Exit Sub
      End If
    End If
    SetErrorAt Unit, (Member + 1), "= was expected after the element: Set <element> = <object>."
    Exit Sub
  End If
  If Not SymbolIs(Unit, (Member + 1), "=") Then
    SetErrorAt Unit, (Member + 1), "= was expected here: Set <variable> = <object>."
    Exit Sub
  End If
  Node = AddNode(Unit, NODE_SET, Member, Container)
  If (Member <> Token) Then Unit.Nodes(Node).Qualifier = Token
  Unit.Cursor = (Member + 2)
  Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
  If (Member <> Token) Then ReserveChain Unit, Node, (DotCount(Token, Member) + 1)
  Unit.Nodes(Node).Extra = ParseValue(Unit)
  If Not HasError(Unit) Then ReserveStoreCall Unit, Node
End Sub

'Reserves Count nodes (NODE_UNUSED) for a reference written with dots (Owner): when objects stand in the middle
'of it (X.Other.Name, Holder.Value), the checks make them its steps (LowerChain). They are added where the
'steps are worked out: before the owner, its arguments or a store's value.
Private Sub ReserveChain(Unit As SourceUnit, ByVal Owner As Long, ByVal Count As Long)
  Dim Node As Long
  Dim Index As Long

  For Index = 1 To Count
    Node = AddNode(Unit, NODE_UNUSED, Unit.Nodes(Owner).Token, 0)
    Unit.Nodes(Node).Holder = Owner
    If (Index = 1) Then Unit.Nodes(Owner).Chain = Node
  Next Index
End Sub

'Returns how many names follow the first one in a reference written with dots from First to Last.
Private Function DotCount(ByVal First As Long, ByVal Last As Long) As Long
  DotCount = ((Last - First) \ 2)
End Function

'Adds, after the value of a store (Statement: an assignment or a Set), the two nodes that make it a call, as a
'call statement would have them (a NODE_ARGUMENT with the value, then the NODE_CALL): NODE_UNUSED until the
'checks find that the target is a Property (its Let or Set is called: CheckPropertyStore) or the PC's clock
'(Date = <value>, Time, Date$, Time$: CheckClockSetting). The statement's Bounds is the call.
Private Sub ReserveStoreCall(Unit As SourceUnit, ByVal Statement As Long)
  Dim Argument As Long
  Dim CallNode As Long

  Argument = MakeNode(Unit, NODE_UNUSED, Unit.Nodes(Statement).Token, Unit.Nodes(Statement).Extra, 0)
  CallNode = AddNode(Unit, NODE_UNUSED, Unit.Nodes(Statement).Token, 0)
  Unit.Nodes(CallNode).Flags = 1
  Unit.Nodes(CallNode).FirstChild = Argument
  Unit.Nodes(CallNode).LastChild = Argument
  Unit.Nodes(Statement).Bounds = CallNode
End Sub

'Parses <element> = <expression>, the value of an array's element (A(1, 2) = 5), maybe with members and
'elements after it (T(1).L = 5, R.V(2) = 5, .V(2) = 5, T(1).A(2).L = 5); First is its first token (a name, or
'the dot of a name inside a With). The target is parsed as in a value (ParseCall), before the value, so its
'indexes are worked out first (VB6, measured); each call and member of it gets Flags = CALL_TARGET (the
'checks make the calls NODE_INDEX). The assignment's expression starts at the target's first node; Index =
'the target's top node. Kind: NODE_ASSIGNMENT, or NODE_SET for Set <element> = <object> (ParseSet, which has
'taken Set). LineToken: 0, or the Line of Line Input #<number>, <element> (ParseLineInput), whose value is the
'call LineInputValue makes, with no = after the target.
Private Sub ParseElementAssignment(Unit As SourceUnit, ByVal Container As Long, ByVal First As Long, ByVal Kind As Long, ByVal LineToken As Long)
  Dim Node As Long
  Dim Target As Long
  Dim Part As Long

  Node = AddNode(Unit, Kind, First, Container)
  Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
  Unit.Cursor = First
  Target = ParseCall(Unit, First, QualifiedEnd(Unit, First), 0)
  If HasError(Unit) Then Exit Sub
  Part = Target
  Do While (Part <> 0)
    Unit.Nodes(Part).Flags = CALL_TARGET
    If (Unit.Nodes(Part).Kind = NODE_MEMBER) Then
      Part = Unit.Nodes(Part).FirstChild
    ElseIf (Unit.Nodes(Part).Extra = 0) Then
      Exit Do
    ElseIf (Unit.Nodes(Unit.Nodes(Part).Extra).Kind = NODE_CALL) Then
      'An element of the array a call gives (Items()(1).Name = "a"): the call is a value.
      Exit Do
    Else
      Part = Unit.Nodes(Part).Extra
    End If
  Loop
  Unit.Nodes(Node).Index = Target
  If (LineToken <> 0) Then
    Unit.Nodes(Node).Extra = LineInputValue(Unit, LineToken, Unit.Cursor)
  Else
    'The = after the target (ParseStatement found it).
    Call TakeToken(Unit)
    Unit.Nodes(Node).Extra = ParseValue(Unit)
  End If
  If Not HasError(Unit) Then ReserveStoreCall Unit, Node
End Sub

'Returns the last token of a reference whose name ends at Last and is followed by parentheses: the ) of its
'last element, or the last name of members after it (T(1).A(2).L), also of an element of the array a call
'gives (F()(2)). Returns 0 when a ( is not closed on the line, or after recording an error.
Private Function ReferenceEnd(Unit As SourceUnit, ByVal Last As Long) As Long
  Dim Closing As Long

  Do While SymbolIs(Unit, (Last + 1), "(")
    Closing = ClosingParenthesis(Unit, (Last + 1))
    If (Closing = 0) Then Exit Function
    Last = Closing
    If SymbolIs(Unit, (Last + 1), ".") Then
      Last = QualifiedEnd(Unit, Last)
      If (Last = 0) Then Exit Function
    ElseIf Not SymbolIs(Unit, (Last + 1), "(") Then
      Exit Do
    End If
  Loop
  ReferenceEnd = Last
End Function

'Returns the ) that closes the ( at Token, or 0 when the line ends first.
Private Function ClosingParenthesis(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Depth As Long

  Do
    If SymbolIs(Unit, Token, "(") Then
      Depth = (Depth + 1)
    ElseIf SymbolIs(Unit, Token, ")") Then
      Depth = (Depth - 1)
      If (Depth = 0) Then
        ClosingParenthesis = Token
        Exit Function
      End If
    ElseIf ((Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE)) Then
      Exit Function
    End If
    Token = (Token + 1)
  Loop
End Function

'Parses a call or an array's element: the name First to Last (maybe written with dots; First may be a
'With's hidden name), then its arguments in parentheses (the ( follows Last); the arguments come before the
'NODE_CALL. Members and further elements may follow (ParseMembers). Returns the top node.
Private Function ParseCall(Unit As SourceUnit, ByVal First As Long, ByVal Last As Long, ByVal Depth As Long) As Long
  Dim Node As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long
  Dim Reserved As Long
  Dim Index As Long

  If (Depth >= MAX_PARENTHESES) Then
    SetErrorAt Unit, (Last + 1), "Calls are nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
    Exit Function
  End If
  Unit.Cursor = (Last + 2)
  'Room for the steps of X.Kid.Item(2), worked out before the arguments (ReserveChain); the call is their owner.
  If (Last <> First) Then Reserved = (Unit.NodeCount + 1)
  If (Reserved <> 0) Then
    For Index = 0 To DotCount(First, Last)
      Call AddNode(Unit, NODE_UNUSED, Last, 0)
    Next Index
  End If
  If Not ParseArguments(Unit, (Depth + 1), True, True, FirstArgument, LastArgument) Then Exit Function
  Node = AddNode(Unit, NODE_CALL, Last, 0)
  Unit.Nodes(Node).FirstChild = FirstArgument
  Unit.Nodes(Node).LastChild = LastArgument
  If (Last <> First) Then Unit.Nodes(Node).Qualifier = First
  If (Reserved <> 0) Then
    Unit.Nodes(Node).Chain = Reserved
    For Index = Reserved To (Reserved + DotCount(First, Last))
      Unit.Nodes(Index).Holder = Node
    Next Index
  End If
  ParseCall =ParseMembers(Unit, Node, Depth)
End Function

'Parses what may follow a call (Node): members of the record it gives (Make(7).A.L, T(1).L; the dots touch the
'names, as in a name), each run of them a NODE_MEMBER over what comes before it; and when an array ends such
'a run, its element (T(1).V(2)): a NODE_CALL whose Extra is that NODE_MEMBER (and the member's Index the
'call). An element of the array a call gives (F()(2), F(4)(1, 2), Items()(2).Name; VB6, measured 2026-12-13)
'is a NODE_CALL whose Extra is that call (the checks find out whether it gives an array). Returns the top node.
Private Function ParseMembers(Unit As SourceUnit, ByVal Node As Long, ByVal Depth As Long) As Long
  Dim Last As Long
  Dim Member As Long
  Dim CallNode As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long
  Dim Reserved As Long
  Dim Index As Long

  Do
    Do While (SymbolIs(Unit, Unit.Cursor, "(") And (Unit.Nodes(Node).Kind = NODE_CALL) And (Unit.ReferenceStop = 0))
      If (Depth >= MAX_PARENTHESES) Then
        SetErrorAt Unit, Unit.Cursor, "Calls are nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
        Exit Function
      End If
      'Its token is the ( (no name, so it is never taken for a built-in one).
      Last = TakeToken(Unit)
      FirstArgument = 0
      LastArgument = 0
      If Not ParseArguments(Unit, (Depth + 1), True, True, FirstArgument, LastArgument) Then Exit Function
      CallNode = AddNode(Unit, NODE_CALL, Last, 0)
      Unit.Nodes(CallNode).FirstChild = FirstArgument
      Unit.Nodes(CallNode).LastChild = LastArgument
      Unit.Nodes(CallNode).Extra = Node
      Node = CallNode
    Loop
    If Not SymbolIs(Unit, Unit.Cursor, ".") Then Exit Do
    Last = QualifiedEnd(Unit, (Unit.Cursor - 1))
    If (Last = 0) Then Exit Function
    'Room for the steps of Make().Kid.Name (ReserveChain), after the call they start from.
    Reserved = 0
    If (DotCount((Unit.Cursor + 1), Last) > 0) Then
      Reserved = (Unit.NodeCount + 1)
      For Index = 1 To DotCount((Unit.Cursor + 1), Last)
        Call AddNode(Unit, NODE_UNUSED, Last, 0)
      Next Index
    End If
    Member = AddNode(Unit, NODE_MEMBER, (Unit.Cursor + 1), 0)
    Unit.Nodes(Member).Extra = Last
    If (Reserved <> 0) Then
      Unit.Nodes(Member).Chain = Reserved
      For Index = Reserved To (Member - 1)
        Unit.Nodes(Index).Holder = Member
      Next Index
    End If
    SetChildren Unit, Member, Node, 0
    Unit.Cursor = (Last + 1)
    Node = Member
    If (SymbolIs(Unit, Unit.Cursor, "(") And (Last <> Unit.ReferenceStop)) Then
      If (Depth >= MAX_PARENTHESES) Then
        SetErrorAt Unit, Unit.Cursor, "Calls are nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
        Exit Function
      End If
      Call TakeToken(Unit)
      'Each element's own list (ParseArguments adds to the one it is given: T(1).A(2).B(3) has three).
      FirstArgument = 0
      LastArgument = 0
      If Not ParseArguments(Unit, (Depth + 1), True, True, FirstArgument, LastArgument) Then Exit Function
      CallNode = AddNode(Unit, NODE_CALL, Last, 0)
      Unit.Nodes(CallNode).FirstChild = FirstArgument
      Unit.Nodes(CallNode).LastChild = LastArgument
      Unit.Nodes(CallNode).Extra = Member
      Unit.Nodes(Member).Index = CallNode
      Node = CallNode
    End If
  Loop
  ParseMembers = Node
End Function

'Parses With <object or record>, which starts a With block. Its first child is the With's place, which the
'names inside that start with a dot read (their hidden name, MarkWithNames); the value's own nodes come after
'it, so a dot in it (With .A) belongs to the With around this one.
Private Sub ParseWith(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim WithNode As Long

  WithNode = AddNode(Unit, NODE_WITH, TakeToken(Unit), CurrentContainer(Unit, Procedure, Blocks))
  Call AddNode(Unit, NODE_DIM, Unit.Nodes(WithNode).Token, WithNode)
  Unit.Nodes(WithNode).Flags = (Unit.NodeCount + 1)
  Unit.Nodes(WithNode).Extra = ParseValue(Unit)
  If HasError(Unit) Then Exit Sub
  Unit.Nodes(WithNode).Origin = Unit.InnermostWith
  Unit.InnermostWith = WithNode
  PushBlock Unit, Blocks, WithNode
  CheckStatementEnd Unit, Blocks
End Sub

'Parses an Asm block (T40; LANGUAGE.md), the cursor on Asm, which stands alone on its line; its lines (TOKEN_ASM_LINE,
'modLexer) follow up to End Asm. It becomes a call statement of a NODE_CALL at Asm, which the checks make a NODE_ASM.
'The names its instructions use are that call's arguments, each a NODE_NAME (written with dots too: Module2.N,
'R.B) and a NODE_ARGUMENT above it, in the order they are written; a name of one of the block's labels is that label
'(its token becomes a TOKEN_ASM_LABEL), a register or a word of the assembler is neither (modAsm, IsAsmReserved).
Private Sub ParseAsm(Unit As SourceUnit, ByVal Procedure As Long, Blocks As BlockStack)
  Dim AsmToken As Long
  Dim Statement As Long
  Dim CallNode As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long
  Dim Token As Long
  Dim Last As Long
  Dim Labels As String
  Dim Top As Long
  Dim Start As Long
  Dim Body As Long

  AsmToken = Unit.Cursor
  If (AsmToken > 1) Then
    If (Unit.Tokens(AsmToken - 1).Kind <> TOKEN_END_OF_LINE) Then
      SetErrorAt Unit, AsmToken, "Asm starts a line of its own (Uses or SaveAll may follow it there); its instructions follow on the lines after it, up to End Asm on a line of its own."
      Exit Sub
    End If
  End If
  If Not ParseAsmLine(Unit, AsmToken) Then Exit Sub
  Body = AsmBodyStart(Unit, AsmToken)
  'The block's labels, which its names may use before they are defined.
  Token = Body
  Do While Not IsAsmBlockEnd(Unit, Token)
    If (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE) Then
      SetErrorAt Unit, AsmToken, "This Asm block has no End Asm; End Asm stands on a line of its own after the block's last instruction."
      Exit Sub
    End If
    If (Unit.Tokens(Token).Kind = TOKEN_ASM_LABEL) Then Labels = Labels & "|" & TokenFolded(Unit, Token) & "|"
    Token = (Token + 1)
  Loop
  Last = Token
  Statement = AddNode(Unit, NODE_CALL_STATEMENT, AsmToken, CurrentContainer(Unit, Procedure, Blocks))
  Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
  Token = Body
  Do While (Token < Last)
    If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then
      Token = (Token + 1)
    ElseIf SymbolIs(Unit, (Token + 1), ".") Then
      Start = Token
      Top = ParseAsmName(Unit, Token)
      If HasError(Unit) Then Exit Sub
      AddArgumentNode Unit, MakeNode(Unit, NODE_ARGUMENT, Start, Top, 0), FirstArgument, LastArgument
    ElseIf (InStr(Labels, "|" & TokenFolded(Unit, Token) & "|") > 0) Then
      Unit.Tokens(Token).Kind = TOKEN_ASM_LABEL
      Token = (Token + 1)
    ElseIf IsAsmReserved(TokenFolded(Unit, Token)) Then
      Token = (Token + 1)
    Else
      Start = Token
      Top = ParseAsmName(Unit, Token)
      If HasError(Unit) Then Exit Sub
      AddArgumentNode Unit, MakeNode(Unit, NODE_ARGUMENT, Start, Top, 0), FirstArgument, LastArgument
    End If
  Loop
  CallNode = AddNode(Unit, NODE_CALL, AsmToken, 0)
  Unit.Nodes(CallNode).Flags = 1
  Unit.Nodes(CallNode).FirstChild = FirstArgument
  Unit.Nodes(CallNode).LastChild = LastArgument
  Unit.Nodes(Statement).Extra = CallNode
  Unit.Cursor = (Last + 2)
  CheckStatementEnd Unit, Blocks
End Sub

'Checks what follows Asm on its line (T44): nothing; Uses and the registers the block changes besides the system's
'volatile ones, whole registers separated by commas (modAsm, AsmUsesProblem); or SaveAll alone. Returns False
'after recording an error.
Private Function ParseAsmLine(Unit As SourceUnit, ByVal AsmToken As Long) As Boolean
  Dim Token As Long
  Dim Problem As String

  Token = (AsmToken + 1)
  Select Case Unit.Tokens(Token).Kind
    Case TOKEN_END_OF_LINE, TOKEN_END_OF_FILE
      ParseAsmLine = True
      Exit Function
  End Select
  If TokenIs(Unit, Token, "saveall") Then
    If (Unit.Tokens(Token + 1).Kind <> TOKEN_END_OF_LINE) Then
      SetErrorAt Unit, (Token + 1), "SaveAll stands alone after Asm: it saves every register the block can change, so it names none."
      Exit Function
    End If
    ParseAsmLine = True
    Exit Function
  End If
  If Not TokenIs(Unit, Token, "uses") Then
    SetErrorAt Unit, Token, "After Asm its line holds nothing, Uses with the registers the block changes (Asm Uses rbx, r12), or SaveAll; the instructions follow on the lines after it."
    Exit Function
  End If
  Do
    Token = (Token + 1)
    If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Token, "After Uses come the registers the block changes, separated by commas (Asm Uses rbx, r12, xmm6)."
      Exit Function
    End If
    Problem = AsmUsesProblem(TokenFolded(Unit, Token), TokenText(Unit, Token))
    If (Len(Problem) > 0) Then
      SetErrorAt Unit, Token, Problem
      Exit Function
    End If
    Token = (Token + 1)
    If (Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Then Exit Do
    If Not SymbolIs(Unit, Token, ",") Then
      SetErrorAt Unit, Token, "After Uses the registers are separated by commas (Asm Uses rbx, r12, xmm6)."
      Exit Function
    End If
  Loop
  ParseAsmLine = True
End Function

'Tells whether End Asm starts at Token, at the start of its line.
Private Function IsAsmBlockEnd(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If Not TokenIs(Unit, Token, "end") Then Exit Function
  If Not TokenIs(Unit, (Token + 1), "asm") Then Exit Function
  IsAsmBlockEnd = (Unit.Tokens(Token - 1).Kind = TOKEN_END_OF_LINE)
End Function

'Parses a name in an Asm block's instruction (ParseAsm), Token on it, maybe written with dots (Module2.N, R.B), as
'ParsePrimary parses a name: the checks find out what it is. Moves Token past it. Returns its NODE_NAME, or 0 after
'recording an error.
Private Function ParseAsmName(Unit As SourceUnit, ByRef Token As Long) As Long
  Dim Member As Long
  Dim Reserved As Long
  Dim Node As Long
  Dim Index As Long

  If Not StartsName(Unit, Token) Then
    SetErrorAt Unit, Token, "In Asm, " & TokenText(Unit, Token) & " is a keyword, not the name of a variable or constant."
    Exit Function
  End If
  Member = QualifiedEnd(Unit, Token)
  If (Member = 0) Then Exit Function
  'Room for the steps of X.Other.Name (ReserveChain), right before it.
  Reserved = 0
  If (Member <> Token) Then
    Reserved = (Unit.NodeCount + 1)
    For Index = 1 To DotCount(Token, Member)
      Call AddNode(Unit, NODE_UNUSED, Member, 0)
    Next Index
  End If
  Node = AddNode(Unit, NODE_NAME, Member, 0)
  If (Member <> Token) Then Unit.Nodes(Node).Qualifier = Token
  If (Reserved <> 0) Then
    Unit.Nodes(Node).Chain = Reserved
    For Index = Reserved To (Node - 1)
      Unit.Nodes(Index).Holder = Node
    Next Index
  End If
  Token = (Member + 1)
  ParseAsmName = Node
End Function

'Adds the value nodes of a name written with dots, First to Last (its first token, maybe a With's hidden name, and
'its last name), as ParsePrimary parses one: the room for its steps (ReserveChain), then its NODE_NAME. The checks
'use it to read, as a value, the member a ReDim or Erase reaches through an object bound late (ReadArrayCopy), after
'the statement's own nodes. Returns the NODE_NAME; the nodes from (Unit.NodeCount + 1) before the call to it are
'the value's.
Public Function ParseReferenceName(Unit As SourceUnit, ByVal First As Long, ByVal Last As Long) As Long
  Dim Reserved As Long
  Dim Node As Long
  Dim Index As Long

  Reserved = 0
  If (Last <> First) Then
    Reserved = (Unit.NodeCount + 1)
    For Index = 1 To DotCount(First, Last)
      Call AddNode(Unit, NODE_UNUSED, Last, 0)
    Next Index
  End If
  Node = AddNode(Unit, NODE_NAME, Last, 0)
  If (Last <> First) Then Unit.Nodes(Node).Qualifier = First
  If (Reserved <> 0) Then
    Unit.Nodes(Node).Chain = Reserved
    For Index = Reserved To (Node - 1)
      Unit.Nodes(Index).Holder = Node
    Next Index
  End If
  ParseReferenceName = Node
End Function

'Returns the token of the name a reference ends in: the name token itself, or the last name of a reference
'written with dots: <module>.<name>, <record>.<member>, Module2.N.A.L. The names are every second token
'from the first; the checks find out what each is. As in VB6 (measured 2026-12-08), each dot touches both
'names; a member may have the name of a keyword (VB6: Long As Long). A With's hidden name (.X) may have a space
'after its dot (VB6, measured). Returns 0 after recording an error. The cursor does not move.
Private Function QualifiedEnd(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Member As Long
  Dim Dot As Long

  Member = Token
  If SymbolIs(Unit, (Token + 1), ".") Then
    If (TokenIs(Unit, Token, "empty") Or TokenIs(Unit, Token, "null") Or TokenIs(Unit, Token, "nothing")) Then
      ReportValueBeforeDot Unit, Token
      Exit Function
    End If
  End If
  Do While SymbolIs(Unit, (Member + 1), ".")
    Dot = (Member + 1)
    If (Unit.Tokens(Dot + 1).Kind <> TOKEN_NAME) Then
      If (Unit.Tokens(Member).Length = 0) Then
        SetErrorAt Unit, (Dot + 1), "A name was expected after the dot: a member of the With's object or record."
      ElseIf (Unit.Tokens(Member).Kind <> TOKEN_NAME) Then
        'After an element or a call (R(1)..K = 1, MakeH(). = 1; VB6, measured 2026-12-21: Syntax error).
        SetErrorAt Unit, (Dot + 1), "A name was expected after the dot: a member of the object or record before it (VB6: Syntax error)."
      Else
        SetErrorAt Unit, (Dot + 1), "A name was expected after the dot: a member of " & TokenText(Unit, Member) & _
          ", or a Sub, Function or variable when " & TokenText(Unit, Member) & " is a module."
      End If
      Exit Function
    End If
    If (Unit.Tokens(Member).Length = 0) Then
      'The With's hidden name and its dot.
    ElseIf ((Unit.Tokens(Dot).Start <> TokenSourceEnd(Unit, Member)) Or (TokenSourceStart(Unit, (Dot + 1)) <> (Unit.Tokens(Dot).Start + 1))) Then
      SetErrorAt Unit, Dot, "No spaces may stand around the . between two names: " & TokenText(Unit, Member) & ".<name>."
      Exit Function
    End If
    Member = (Dot + 1)
  Loop
  QualifiedEnd = Member
End Function

'Tells whether a token starts a name: a name that is no keyword, or Me with a dot after it (Me.Count, in a
'class; the checks find what it means).
Private Function StartsName(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  If Not TokenIsKeyword(Unit, Token) Then
    StartsName = True
  ElseIf TokenIs(Unit, Token, "me") Then
    StartsName = SymbolIs(Unit, (Token + 1), ".")
  End If
End Function

'Tells whether the statement at Token is one of VB6's that UBE does not have yet, recording that it is not
'supported yet: the file statements UBE does not have yet (Put #, Seek #, Lock #, Unlock #, Write #, Input #,
'Width #, Name ... As; ParseFileStatement takes the others) and the drawing methods of a form (Line (...),
'PSet (...), Circle (...), Print; VB6 in a module: Method not valid without suitable object, measured
'2026-12-13). These words are no keywords (Line and Name are names in many programs), so only these shapes
'are taken.
Private Function IsUnsupportedStatement(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Word As String
  Dim Other As Long

  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  Word = FoldName(TokenText(Unit, Token))
  Select Case Word
    Case "put", "seek", "lock", "unlock", "write", "input", "width"
      If SymbolIs(Unit, (Token + 1), "#") Then
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " # (a statement for files) is not supported yet."
        IsUnsupportedStatement = True
        Exit Function
      End If
    Case "name"
      'Name <old> As <new>: a For or As in the statement.
      If (SymbolIs(Unit, (Token + 1), "=") Or SymbolIs(Unit, (Token + 1), ".") Or SymbolIs(Unit, (Token + 1), "(")) Then Exit Function
      Other = (Token + 1)
      Do While Not IsStatementEnd(Unit, Other)
        If (TokenIs(Unit, Other, "for") Or TokenIs(Unit, Other, "as")) Then
          SetErrorAt Unit, Token, "Name ... As (renaming a file) is not supported yet."
          IsUnsupportedStatement = True
          Exit Function
        End If
        Other = (Other + 1)
      Loop
  End Select
  Select Case Word
    Case "line", "pset", "circle", "print"
      If (Word = "print") Then
        If (SymbolIs(Unit, (Token + 1), "=") Or SymbolIs(Unit, (Token + 1), ".")) Then Exit Function
      Else
        'Line (0, 0)-(9, 9), PSet (1, 1), Circle (1, 1), 5; not a store into the program's array (Line(2) = 5).
        If Not SymbolIs(Unit, (Token + 1), "(") Then Exit Function
        Other = ClosingParenthesis(Unit, (Token + 1))
        If (Other = 0) Then Exit Function
        If (SymbolIs(Unit, (Other + 1), "=") Or SymbolIs(Unit, (Other + 1), ".") Or SymbolIs(Unit, (Other + 1), "(")) Then Exit Function
        If IsStatementEnd(Unit, (Other + 1)) Then
          '(1, 1) alone: a point, as no call takes its arguments in parentheses without Call.
          If Not HasOuterComma(Unit, (Token + 1), Other) Then Exit Function
        End If
      End If
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " draws on a form or a picture box, which UBE does not have yet (VB6 in a module: Method not valid " & _
        "without suitable object); Console.WriteLine writes text."
      IsUnsupportedStatement = True
  End Select
End Function

'Parses a statement for files that UBE has and returns True when the statement at the cursor is one (also
'when it records an error in it): Open ... For Input|Output|Append ... As ..., Close, Print #, Line Input # and
'UBE's Flush #. Each becomes a call of a procedure of the library's module Files (FileOpen, FileClose, FilePrint,
'FileLineInput, Flush), whose NODE_CALL has minus its FILE_ number as Bounds; the checks find the procedure there
'(CheckCall). Open, Close and Print are VB6's keywords (measured 2026-12-15), so Close at the start of a
'statement always closes files, as in VB6: a procedure of the program named Close is called with Call Close.
'Line is a name, Line Input # a statement. Flush is a name too: only Flush # is the statement (owner, 2026-12-17),
'so Flush alone or Flush 1 calls a procedure named Flush, the program's own before the library's.
Private Function ParseFileStatement(Unit As SourceUnit, ByVal Container As Long) As Boolean
  Dim Token As Long
  Dim Other As Long

  Token = Unit.Cursor
  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  Select Case FoldName(TokenText(Unit, Token))
    Case "open"
      'Open <file> For <mode> As #<n>: a For or As in the statement; not a store into a variable named Open.
      If (SymbolIs(Unit, (Token + 1), "=") Or SymbolIs(Unit, (Token + 1), ".")) Then Exit Function
      Other = (Token + 1)
      Do
        If IsStatementEnd(Unit, Other) Then Exit Function
        If (TokenIs(Unit, Other, "for") Or TokenIs(Unit, Other, "as")) Then Exit Do
        Other = (Other + 1)
      Loop
      ParseOpen Unit, Container
    Case "close"
      'Not a store into a variable or element named Close (Close = 1, Close(1) = 1, Close.X = 1).
      If (SymbolIs(Unit, (Token + 1), "=") Or SymbolIs(Unit, (Token + 1), ".")) Then Exit Function
      If SymbolIs(Unit, (Token + 1), "(") Then
        Other = ClosingParenthesis(Unit, (Token + 1))
        If (Other <> 0) Then
          If (SymbolIs(Unit, (Other + 1), "=") Or SymbolIs(Unit, (Other + 1), ".") Or SymbolIs(Unit, (Other + 1), "(")) Then Exit Function
        End If
      End If
      ParseClose Unit, Container, FILE_CLOSE
    Case "flush"
      If Not SymbolIs(Unit, (Token + 1), "#") Then Exit Function
      ParseClose Unit, Container, FILE_FLUSH
    Case "print"
      If Not SymbolIs(Unit, (Token + 1), "#") Then Exit Function
      ParsePrintFile Unit, Container
    Case "line"
      If Not (TokenIs(Unit, (Token + 1), "input") And SymbolIs(Unit, (Token + 2), "#")) Then Exit Function
      ParseLineInput Unit, Container
    Case Else
      Exit Function
  End Select
  ParseFileStatement = True
End Function

'Parses Open <path> For <mode> [Access <access>] [<lock>] As [#]<number> into a call FileOpen(<path>, <mode>,
'<share>, <number>) (ParseFileStatement): mode 1 Input, 2 Output, 3 Append; share 0 with no lock written, 1
'Shared, 2 Lock Read, 3 Lock Write, 4 Lock Read Write. Access must fit the mode, as VB6 wants (Input: Read;
'Output: Write; Append: Write or Read Write; any other is VB6's Syntax error, measured 2026-12-15). Binary and
'Random files and Len = are not supported yet.
Private Sub ParseOpen(Unit As SourceUnit, ByVal Container As Long)
  Dim OpenToken As Long
  Dim Statement As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long
  Dim Mode As Long
  Dim Share As Long
  Dim Word As Long
  Dim Fits As Boolean

  OpenToken = TakeToken(Unit)
  Statement = AddNode(Unit, NODE_CALL_STATEMENT, OpenToken, Container)
  Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
  If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Sub
  If Not TokenIs(Unit, Unit.Cursor, "for") Then
    SetErrorAt Unit, Unit.Cursor, "For was expected here: Open <file> For Input|Output|Append As #<number>."
    Exit Sub
  End If
  Call TakeToken(Unit)
  Word = Unit.Cursor
  If TokenIs(Unit, Word, "input") Then
    Mode = 1
  ElseIf TokenIs(Unit, Word, "output") Then
    Mode = 2
  ElseIf TokenIs(Unit, Word, "append") Then
    Mode = 3
  ElseIf (TokenIs(Unit, Word, "binary") Or TokenIs(Unit, Word, "random")) Then
    SetErrorAt Unit, Word, "Open For " & TokenText(Unit, Word) & " is not supported yet; For Input, Output and Append are."
    Exit Sub
  Else
    SetErrorAt Unit, Word, "Input, Output or Append was expected after For."
    Exit Sub
  End If
  Call TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "access") Then
    Word = TakeToken(Unit)
    If TokenIs(Unit, Unit.Cursor, "read") Then
      Call TakeToken(Unit)
      If TokenIs(Unit, Unit.Cursor, "write") Then
        Call TakeToken(Unit)
        Fits = (Mode = 3)
      Else
        Fits = (Mode = 1)
      End If
    ElseIf TokenIs(Unit, Unit.Cursor, "write") Then
      Call TakeToken(Unit)
      Fits = (Mode <> 1)
    Else
      SetErrorAt Unit, Unit.Cursor, "Read, Write or Read Write was expected after Access."
      Exit Sub
    End If
    If Not Fits Then
      SetErrorAt Unit, Word, "This Access does not fit the mode: Input takes Access Read, Output Access Write, Append Access Write or " & _
        "Access Read Write (VB6: Syntax error)."
      Exit Sub
    End If
  End If
  If TokenIs(Unit, Unit.Cursor, "shared") Then
    Call TakeToken(Unit)
    Share = 1
  ElseIf TokenIs(Unit, Unit.Cursor, "lock") Then
    Call TakeToken(Unit)
    If TokenIs(Unit, Unit.Cursor, "read") Then
      Call TakeToken(Unit)
      Share = 2
      If TokenIs(Unit, Unit.Cursor, "write") Then
        Call TakeToken(Unit)
        Share = 4
      End If
    ElseIf TokenIs(Unit, Unit.Cursor, "write") Then
      Call TakeToken(Unit)
      Share = 3
    Else
      SetErrorAt Unit, Unit.Cursor, "Read, Write or Read Write was expected after Lock."
      Exit Sub
    End If
  End If
  If Not TokenIs(Unit, Unit.Cursor, "as") Then
    SetErrorAt Unit, Unit.Cursor, "As was expected here: Open <file> For <mode> As #<number>."
    Exit Sub
  End If
  Call TakeToken(Unit)
  AddCodeArgument Unit, OpenToken, Mode, FirstArgument, LastArgument
  AddCodeArgument Unit, OpenToken, Share, FirstArgument, LastArgument
  If SymbolIs(Unit, Unit.Cursor, "#") Then Call TakeToken(Unit)
  If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Sub
  If TokenIs(Unit, Unit.Cursor, "len") Then
    SetErrorAt Unit, Unit.Cursor, "Len = (the length of a record or buffer) in Open is not supported yet."
    Exit Sub
  End If
  Unit.Nodes(Statement).Extra = AddFileCall(Unit, OpenToken, FILE_OPEN, True, FirstArgument, LastArgument)
End Sub

'Parses Close [[#]<number>[, [#]<number>]...] into calls of FileClose (ParseFileStatement): FileClose() for a
'Close alone, else a statement FileClose(<number>) for each number, in order. So each number is closed as if it
'were a Close of its own, as in VB6 (measured 2026-12-17: Close #1, "abc", 2 closes 1, fails with 13, and under
'Resume Next closes 2 too; owner, 2026-12-17: "People expect it to functionally work like 3 separate calls.").
'Flush #<number>[, ...] is parsed the same way into calls of Flush (Which: FILE_FLUSH; FILE_CLOSE for Close).
Private Sub ParseClose(Unit As SourceUnit, ByVal Container As Long, ByVal Which As Long)
  Dim CloseToken As Long
  Dim Statement As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long

  CloseToken = TakeToken(Unit)
  If IsStatementEnd(Unit, Unit.Cursor) Then
    Statement = AddNode(Unit, NODE_CALL_STATEMENT, CloseToken, Container)
    Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
    Unit.Nodes(Statement).Extra = AddFileCall(Unit, CloseToken, Which, True, 0, 0)
    Exit Sub
  End If
  Do
    Statement = AddNode(Unit, NODE_CALL_STATEMENT, CloseToken, Container)
    Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
    FirstArgument = 0
    LastArgument = 0
    If SymbolIs(Unit, Unit.Cursor, "#") Then Call TakeToken(Unit)
    If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Sub
    Unit.Nodes(Statement).Extra = AddFileCall(Unit, CloseToken, Which, True, FirstArgument, LastArgument)
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
  Loop
End Sub

'Parses Print #<number>[, <items>] into a call FilePrint(<number>, <codes and values>) (ParseFileStatement; the
'library's FilePrint says what each code does): a value is 1 and the value, Spc(<count>) 2 and the count,
'Tab(<column>) 3 and the column, Tab alone or a comma 4; a semicolon, or nothing between two items, adds
'nothing; 5, the line end, comes last unless the list ends in a semicolon or a comma (VB6, measured
'2026-12-15).
Private Sub ParsePrintFile(Unit As SourceUnit, ByVal Container As Long)
  Dim PrintToken As Long
  Dim Statement As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long
  Dim Word As Long
  Dim Ends As Boolean

  PrintToken = TakeToken(Unit)
  'The #.
  Call TakeToken(Unit)
  Statement = AddNode(Unit, NODE_CALL_STATEMENT, PrintToken, Container)
  Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
  If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Sub
  Ends = True
  If SymbolIs(Unit, Unit.Cursor, ",") Then
    Call TakeToken(Unit)
    Do While Not IsStatementEnd(Unit, Unit.Cursor)
      Ends = True
      If SymbolIs(Unit, Unit.Cursor, ",") Then
        AddCodeArgument Unit, Unit.Cursor, 4, FirstArgument, LastArgument
        Call TakeToken(Unit)
        Ends = False
      ElseIf SymbolIs(Unit, Unit.Cursor, ";") Then
        Call TakeToken(Unit)
        Ends = False
      ElseIf ((TokenIs(Unit, Unit.Cursor, "spc") Or TokenIs(Unit, Unit.Cursor, "tab")) And SymbolIs(Unit, (Unit.Cursor + 1), "(")) Then
        Word = TakeToken(Unit)
        Call TakeToken(Unit)
        If TokenIs(Unit, Word, "spc") Then
          AddCodeArgument Unit, Word, 2, FirstArgument, LastArgument
        Else
          AddCodeArgument Unit, Word, 3, FirstArgument, LastArgument
        End If
        If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Sub
        If Not SymbolIs(Unit, Unit.Cursor, ")") Then
          SetErrorAt Unit, Unit.Cursor, "A ) was expected here: " & TokenText(Unit, Word) & "(<number>)."
          Exit Sub
        End If
        Call TakeToken(Unit)
      ElseIf TokenIs(Unit, Unit.Cursor, "tab") Then
        AddCodeArgument Unit, Unit.Cursor, 4, FirstArgument, LastArgument
        Call TakeToken(Unit)
      Else
        AddCodeArgument Unit, Unit.Cursor, 1, FirstArgument, LastArgument
        If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Sub
      End If
    Loop
  ElseIf Not IsStatementEnd(Unit, Unit.Cursor) Then
    SetErrorAt Unit, Unit.Cursor, "A comma was expected after the file's number: Print #<number>, <values>."
    Exit Sub
  End If
  If Ends Then AddCodeArgument Unit, PrintToken, 5, FirstArgument, LastArgument
  Unit.Nodes(Statement).Extra = AddFileCall(Unit, PrintToken, FILE_PRINT, True, FirstArgument, LastArgument)
End Sub

'Parses Line Input #<number>, <target> into the store <target> = FileLineInput(<number>) (ParseFileStatement),
'as a store with = is parsed: the target is a variable, maybe with members (R.S, .S in a With), or an element
'(A(1), T(1).S). The checks want a String or a Variant there (VB6: Type mismatch).
Private Sub ParseLineInput(Unit As SourceUnit, ByVal Container As Long)
  Dim LineToken As Long
  Dim Token As Long
  Dim Member As Long
  Dim Closing As Long
  Dim Node As Long

  LineToken = Unit.Cursor
  'The target: after the comma that ends the file's number.
  Token = ListCommaAfter(Unit, (LineToken + 3))
  If (Token = 0) Then
    SetErrorAt Unit, (LineToken + 3), "Line Input # reads into a variable: Line Input #<number>, <variable>."
    Exit Sub
  End If
  Token = (Token + 1)
  If Not StartsName(Unit, Token) Then
    SetErrorAt Unit, Token, "A String or Variant variable was expected here: Line Input #<number>, <variable>."
    Exit Sub
  End If
  Member = QualifiedEnd(Unit, Token)
  If (Member = 0) Then Exit Sub
  If SymbolIs(Unit, (Member + 1), "(") Then
    Closing = ReferenceEnd(Unit, Member)
    If HasError(Unit) Then Exit Sub
    If (Closing = 0) Then
      SetErrorAt Unit, (Member + 1), "A ) is missing here."
      Exit Sub
    End If
    ParseElementAssignment Unit, Container, Token, NODE_ASSIGNMENT, LineToken
    Exit Sub
  End If
  Node = AddNode(Unit, NODE_ASSIGNMENT, Member, Container)
  If (Member <> Token) Then Unit.Nodes(Node).Qualifier = Token
  Unit.Nodes(Node).Flags = (Unit.NodeCount + 1)
  If (Member <> Token) Then ReserveChain Unit, Node, (DotCount(Token, Member) + 1)
  Unit.Nodes(Node).Extra = LineInputValue(Unit, LineToken, (Member + 1))
  If Not HasError(Unit) Then ReserveStoreCall Unit, Node
End Sub

'Adds the value of a Line Input # statement that starts at LineToken: the call FileLineInput(<number>), its
'number parsed after Line Input #; the cursor then goes to AfterTarget, after the statement's target (parsed
'already). Returns the NODE_CALL (0 after recording an error).
Private Function LineInputValue(Unit As SourceUnit, ByVal LineToken As Long, ByVal AfterTarget As Long) As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long

  Unit.Cursor = (LineToken + 3)
  If Not AddFileArgument(Unit, FirstArgument, LastArgument) Then Exit Function
  If Not SymbolIs(Unit, Unit.Cursor, ",") Then
    SetErrorAt Unit, Unit.Cursor, "A comma was expected after the file's number: Line Input #<number>, <variable>."
    Exit Function
  End If
  LineInputValue = AddFileCall(Unit, LineToken, FILE_LINE_INPUT, False, FirstArgument, LastArgument)
  Unit.Cursor = AfterTarget
End Function

'Returns the first comma from Token on that stands outside parentheses, before the statement ends; 0 for none.
Private Function ListCommaAfter(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Depth As Long

  Do While Not IsStatementEnd(Unit, Token)
    If SymbolIs(Unit, Token, "(") Then
      Depth = (Depth + 1)
    ElseIf SymbolIs(Unit, Token, ")") Then
      Depth = (Depth - 1)
    ElseIf (SymbolIs(Unit, Token, ",") And (Depth = 0)) Then
      ListCommaAfter = Token
      Exit Function
    End If
    Token = (Token + 1)
  Loop
End Function

'Parses an argument of a file statement at the cursor (its expression, then a NODE_ARGUMENT above it) and adds
'it to the list First to Last. Returns False after recording an error.
Private Function AddFileArgument(Unit As SourceUnit, ByRef FirstArgument As Long, ByRef LastArgument As Long) As Boolean
  Dim StartToken As Long
  Dim Top As Long

  StartToken = Unit.Cursor
  Top = ParseExpression(Unit, 0)
  If HasError(Unit) Then Exit Function
  If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
  AddArgumentNode Unit, MakeNode(Unit, NODE_ARGUMENT, StartToken, Top, 0), FirstArgument, LastArgument
  AddFileArgument = True
End Function

'Adds an argument that the compiler makes, the whole number Code (0 or more) at Token, to the list First to
'Last: a NODE_NUMBER without a token of its own (NumberText), then a NODE_ARGUMENT above it.
Private Sub AddCodeArgument(Unit As SourceUnit, ByVal Token As Long, ByVal Code As Long, ByRef FirstArgument As Long, ByRef LastArgument As Long)
  Dim Node As Long

  Node = AddNode(Unit, NODE_NUMBER, Token, 0)
  Unit.Nodes(Node).Value = CStr(Code)
  AddArgumentNode Unit, MakeNode(Unit, NODE_ARGUMENT, Token, Node, 0), FirstArgument, LastArgument
End Sub

'Adds a NODE_ARGUMENT at the end of the list First to Last.
Private Sub AddArgumentNode(Unit As SourceUnit, ByVal Argument As Long, ByRef FirstArgument As Long, ByRef LastArgument As Long)
  If (FirstArgument = 0) Then FirstArgument = Argument Else Unit.Nodes(LastArgument).NextSibling = Argument
  LastArgument = Argument
End Sub

'Adds the NODE_CALL of a file statement at Token, with the arguments First to Last, for the library's procedure
'Which (FILE_OPEN ...; Bounds is minus it until the checks find the procedure). IsStatement: the statement's
'call (Flags 1), not a value. Returns the call.
Private Function AddFileCall(Unit As SourceUnit, ByVal Token As Long, ByVal Which As Long, ByVal IsStatement As Boolean, ByVal FirstArgument As Long, ByVal LastArgument As Long) As Long
  Dim CallNode As Long

  CallNode = AddNode(Unit, NODE_CALL, Token, 0)
  If IsStatement Then Unit.Nodes(CallNode).Flags = 1
  Unit.Nodes(CallNode).FirstChild = FirstArgument
  Unit.Nodes(CallNode).LastChild = LastArgument
  Unit.Nodes(CallNode).Bounds = -Which
  AddFileCall = CallNode
End Function

'Tells whether a comma stands directly inside the parentheses from Opening to Closing (not in inner ones).
Private Function HasOuterComma(Unit As SourceUnit, ByVal Opening As Long, ByVal Closing As Long) As Boolean
  Dim Token As Long
  Dim Depth As Long

  For Token = (Opening + 1) To (Closing - 1)
    If SymbolIs(Unit, Token, "(") Then
      Depth = (Depth + 1)
    ElseIf SymbolIs(Unit, Token, ")") Then
      Depth = (Depth - 1)
    ElseIf (SymbolIs(Unit, Token, ",") And (Depth = 0)) Then
      HasOuterComma = True
      Exit Function
    End If
  Next Token
End Function

'Tells whether a statement ends at a token: the line ends, a colon follows, or Else (of a one-line If).
Private Function IsStatementEnd(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If ((Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE)) Then
    IsStatementEnd = True
  Else
    IsStatementEnd = (SymbolIs(Unit, Token, ":") Or TokenIs(Unit, Token, "else"))
  End If
End Function

'Parses a call statement; the cursor is on the name (or the module's name in front of it). With Call:
'Call <name>[(<arguments>)]; without: <name> [<arguments>], with no parentheses around the list (VB6; one
'argument may be in parentheses, as any value may). The call becomes the statement's expression.
Private Sub ParseCallStatement(Unit As SourceUnit, ByVal Container As Long, ByVal WithCall As Boolean)
  Dim Statement As Long
  Dim NameToken As Long
  Dim Qualifier As Long
  Dim CallNode As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long
  Dim LeavesOut As Boolean
  Dim Reserved As Long
  Dim Index As Long

  NameToken = QualifiedEnd(Unit, Unit.Cursor)
  If (NameToken = 0) Then Exit Sub
  If (NameToken <> Unit.Cursor) Then Qualifier = Unit.Cursor
  'An argument may be left out (Err.Raise 5, , "text", or for an Optional parameter); the checks refuse it
  'anywhere else.
  LeavesOut = True
  Statement = AddNode(Unit, NODE_CALL_STATEMENT, NameToken, Container)
  If WithCall Then Unit.Nodes(Statement).Length = 1
  Unit.Cursor = (NameToken + 1)
  Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
  'Room for the steps of X.Kid.Run (ReserveChain), before the arguments; the call is their owner.
  Reserved = 0
  If (Qualifier <> 0) Then
    Reserved = (Unit.NodeCount + 1)
    For Index = 0 To DotCount(Qualifier, NameToken)
      Call AddNode(Unit, NODE_UNUSED, NameToken, 0)
    Next Index
  End If
  If WithCall Then
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      Call TakeToken(Unit)
      If Not ParseArguments(Unit, 1, True, LeavesOut, FirstArgument, LastArgument) Then Exit Sub
    ElseIf Not IsStatementEnd(Unit, Unit.Cursor) Then
      SetErrorAt Unit, Unit.Cursor, "After Call, the arguments are written in parentheses: Call " & TokenText(Unit, NameToken) & "(...)."
      Exit Sub
    End If
  Else
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      If SymbolIs(Unit, (Unit.Cursor + 1), ")") Then
        SetErrorAt Unit, Unit.Cursor, "Without Call, a Sub or Function is called without parentheses: write " & TokenText(Unit, NameToken) & _
          " or Call " & TokenText(Unit, NameToken) & "()."
        Exit Sub
      End If
      If HasListInParentheses(Unit, Unit.Cursor) Then
        SetErrorAt Unit, Unit.Cursor, "Without Call, the arguments are written without parentheses: " & TokenText(Unit, NameToken) & _
          " 1, 2 or Call " & TokenText(Unit, NameToken) & "(1, 2)."
        Exit Sub
      End If
    End If
    If Not IsStatementEnd(Unit, Unit.Cursor) Then
      If Not ParseArguments(Unit, 0, False, LeavesOut, FirstArgument, LastArgument) Then Exit Sub
    End If
  End If
  CallNode = AddNode(Unit, NODE_CALL, NameToken, 0)
  Unit.Nodes(CallNode).Qualifier = Qualifier
  Unit.Nodes(CallNode).Flags = 1
  If (Reserved <> 0) Then
    Unit.Nodes(CallNode).Chain = Reserved
    For Index = Reserved To (Reserved + DotCount(Qualifier, NameToken))
      Unit.Nodes(Index).Holder = CallNode
    Next Index
  End If
  Unit.Nodes(CallNode).FirstChild = FirstArgument
  Unit.Nodes(CallNode).LastChild = LastArgument
  Unit.Nodes(Statement).Extra = CallNode
End Sub

'Parses a call statement of a procedure after an element or a call (A(1).Run 5, Make().Run): First is the
'statement's first token, Last the procedure's name, after which its arguments follow without parentheses.
'What comes before the name is parsed as in a value (ParseCall), the name becoming a NODE_MEMBER over it; the
'NODE_CALL after the arguments has that member as Extra (and the member's Index is the call), as ParseMembers
'makes Make().Twice(2). The call becomes the statement's expression.
Private Sub ParseHeldCallStatement(Unit As SourceUnit, ByVal Container As Long, ByVal First As Long, ByVal Last As Long)
  Dim Statement As Long
  Dim Target As Long
  Dim CallNode As Long
  Dim FirstArgument As Long
  Dim LastArgument As Long

  Statement = AddNode(Unit, NODE_CALL_STATEMENT, Last, Container)
  Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
  Unit.Cursor = First
  Target = ParseCall(Unit, First, QualifiedEnd(Unit, First), 0)
  If HasError(Unit) Then Exit Sub
  If (Unit.Nodes(Target).Kind <> NODE_MEMBER) Then
    SetErrorAt Unit, Unit.Cursor, "Nothing more was expected on this line."
    Exit Sub
  End If
  If Not IsStatementEnd(Unit, Unit.Cursor) Then
    If Not ParseArguments(Unit, 0, False, True, FirstArgument, LastArgument) Then Exit Sub
  End If
  CallNode = AddNode(Unit, NODE_CALL, Last, 0)
  Unit.Nodes(CallNode).Flags = 1
  Unit.Nodes(CallNode).FirstChild = FirstArgument
  Unit.Nodes(CallNode).LastChild = LastArgument
  Unit.Nodes(CallNode).Extra = Target
  Unit.Nodes(Target).Index = CallNode
  Unit.Nodes(Statement).Extra = CallNode
End Sub

'Parses Call with a procedure of the object an element or a call gives (Call A(1).Run, Call A(1).Twice(3),
'Call Make().Kid.Run): First is the token after Call. The whole reference is parsed as in a value (ParseCall):
'a member without arguments becomes a NODE_CALL over it, as ParseHeldCallStatement makes it; one with its
'arguments in parentheses is that call already. The call becomes the statement's expression.
Private Sub ParseCalledHeldCall(Unit As SourceUnit, ByVal Container As Long, ByVal First As Long)
  Dim Statement As Long
  Dim Target As Long
  Dim CallNode As Long

  Statement = AddNode(Unit, NODE_CALL_STATEMENT, First, Container)
  Unit.Nodes(Statement).Flags = (Unit.NodeCount + 1)
  Unit.Cursor = First
  Target = ParseCall(Unit, First, QualifiedEnd(Unit, First), 0)
  If HasError(Unit) Then Exit Sub
  If (Unit.Nodes(Target).Kind = NODE_MEMBER) Then
    CallNode = AddNode(Unit, NODE_CALL, Unit.Nodes(Target).Extra, 0)
    Unit.Nodes(CallNode).Extra = Target
    Unit.Nodes(Target).Index = CallNode
  ElseIf (Unit.Nodes(Target).Kind = NODE_CALL) And (Unit.Nodes(Target).Extra <> 0) Then
    CallNode = Target
  Else
    SetErrorAt Unit, First, "After Call, a Sub or Function was expected, not an element of an array."
    Exit Sub
  End If
  If Not IsStatementEnd(Unit, Unit.Cursor) Then
    SetErrorAt Unit, Unit.Cursor, "After Call, the arguments are written in parentheses: Call " & TokenText(Unit, First) & "(...)." & _
      TokenText(Unit, Unit.Nodes(CallNode).Token) & "(...)."
    Exit Sub
  End If
  Unit.Nodes(CallNode).Flags = 1
  Unit.Nodes(Statement).Extra = CallNode
End Sub

'Tells whether the parentheses that open at Token hold a list (a comma outside any inner parentheses)
'before they close or the line ends.
Private Function HasListInParentheses(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Depth As Long

  Do
    If SymbolIs(Unit, Token, "(") Then
      Depth = (Depth + 1)
    ElseIf SymbolIs(Unit, Token, ")") Then
      Depth = (Depth - 1)
      If (Depth = 0) Then Exit Function
    ElseIf ((Depth = 1) And SymbolIs(Unit, Token, ",")) Then
      HasListInParentheses = True
      Exit Function
    ElseIf ((Unit.Tokens(Token).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Token).Kind = TOKEN_END_OF_FILE)) Then
      Exit Function
    End If
    Token = (Token + 1)
  Loop
End Function

'Parses the arguments of a call, separated by commas: each one's expression, then a NODE_ARGUMENT above it,
'so they are worked out left to right. InParentheses: the cursor is after the ( and the list ends with ),
'which is taken; otherwise it ends where the statement ends. With LeavesOut (Err.Raise 5, , "text"; an
'Optional parameter) an argument may be left out before a comma: its NODE_ARGUMENT has no child (the checks
'refuse it where it cannot be). A named argument (B:=5) keeps its name's token in Qualifier (its Token is its
'value's first, as for any argument); after one, every
'argument must be named. ByVal written before an argument puts its token in Extra (the checks make it negative once
'they took it). Returns the first and last NODE_ARGUMENT (0 for none), linked as siblings.
Private Function ParseArguments(Unit As SourceUnit, ByVal Depth As Long, ByVal InParentheses As Boolean, ByVal LeavesOut As Boolean, ByRef FirstArgument As Long, ByRef LastArgument As Long) As Boolean
  Dim StartToken As Long
  Dim NameToken As Long
  Dim SeenNamed As Boolean
  Dim Top As Long
  Dim Argument As Long
  Dim ByValToken As Long

  If InParentheses Then
    If SymbolIs(Unit, Unit.Cursor, ")") Then
      Call TakeToken(Unit)
      ParseArguments = True
      Exit Function
    End If
  End If
  Do
    StartToken = Unit.Cursor
    NameToken = 0
    If ((Unit.Tokens(Unit.Cursor).Kind = TOKEN_NAME) And SymbolIs(Unit, (Unit.Cursor + 1), ":") And SymbolIs(Unit, (Unit.Cursor + 2), "=")) Then
      'A named argument (B:=5; VB6 takes B :=5 and B: =5 too): its parameter is found by the checks (CheckCall).
      NameToken = Unit.Cursor
      Unit.Cursor = (Unit.Cursor + 3)
      StartToken = Unit.Cursor
      SeenNamed = True
    ElseIf SeenNamed Then
      SetErrorAt Unit, Unit.Cursor, "After a named argument (B:=5) every argument must be named; none can be left out (VB6: Syntax error)."
      Exit Function
    End If
    ByValToken = 0
    If TokenIs(Unit, Unit.Cursor, "byval") Then
      'ByVal written before an argument (VB6): only for a DLL's procedure (Declare); the checks take it there
      '(CheckDeclareArgument) and refuse it anywhere else (CheckWrittenByVal).
      ByValToken = Unit.Cursor
      Call TakeToken(Unit)
      StartToken = Unit.Cursor
    End If
    If ((NameToken = 0) And LeavesOut And SymbolIs(Unit, Unit.Cursor, ",")) Then
      Top = 0
    Else
      Top = ParseExpression(Unit, Depth)
      If HasError(Unit) Then Exit Function
      If (SymbolIs(Unit, Unit.Cursor, ":") And SymbolIs(Unit, (Unit.Cursor + 1), "=")) Then
        SetErrorAt Unit, StartToken, "Only a name can come before := (the name of a parameter, as in B:=5)."
        Exit Function
      End If
      If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
    End If
    Argument = MakeNode(Unit, NODE_ARGUMENT, StartToken, Top, 0)
    Unit.Nodes(Argument).Qualifier = NameToken
    Unit.Nodes(Argument).Extra = ByValToken
    If (FirstArgument = 0) Then FirstArgument = Argument Else Unit.Nodes(LastArgument).NextSibling = Argument
    LastArgument = Argument
    If SymbolIs(Unit, Unit.Cursor, ",") Then
      Call TakeToken(Unit)
    ElseIf InParentheses Then
      If SymbolIs(Unit, Unit.Cursor, ")") Then
        Call TakeToken(Unit)
        Exit Do
      ElseIf ((Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_LINE) Or (Unit.Tokens(Unit.Cursor).Kind = TOKEN_END_OF_FILE)) Then
        SetErrorAt Unit, Unit.Cursor, "A ) is missing here."
        Exit Function
      Else
        SetErrorAt Unit, Unit.Cursor, ", or ) was expected here."
        Exit Function
      End If
    Else
      Exit Do
    End If
  Loop
  ParseArguments = True
End Function

'Parses Dim (or Static, Private, Public, Global) <name> As <type> [, <name> As <type>]...; each variable
'becomes a Dim node of Procedure (the module, a procedure or a block in one). A Static one, or any of a Static
'Sub or Function, keeps its value between calls (VARIABLE_STATIC). The types are checked later (modCheck).
Private Sub ParseDim(Unit As SourceUnit, ByVal Procedure As Long, ByVal IsStatic As Boolean)
  Dim Node As Long
  Dim PerThread As Boolean

  Call TakeToken(Unit)
  'PerThread (UBE's own, T43; owner, 2026-12-18): each thread has its own copy of the module's variables on this
  'line. It is the word only when a name follows it; Private PerThread As Long names a variable PerThread.
  If TokenIs(Unit, Unit.Cursor, "perthread") Then
    If ((Unit.Tokens(Unit.Cursor + 1).Kind = TOKEN_NAME) And Not TokenIs(Unit, (Unit.Cursor + 1), "as")) Then
      If ((Procedure <> Unit.Root) Or IsStatic) Then
        SetErrorAt Unit, Unit.Cursor, "PerThread is only for the variables of a standard module, written before its first Sub or Function; a procedure's own variables already belong to the thread that runs it."
        Exit Sub
      End If
      If Unit.IsClass Then
        SetErrorAt Unit, Unit.Cursor, "PerThread is only for the variables of a standard module; a class's variables belong to each of its objects."
        Exit Sub
      End If
      PerThread = True
      Call TakeToken(Unit)
    End If
  End If
  Do
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of a variable was expected here."
      Exit Sub
    End If
    If TokenIsKeyword(Unit, Unit.Cursor) Then
      SetErrorAt Unit, Unit.Cursor, """" & TokenText(Unit, Unit.Cursor) & """ is a keyword; it cannot be the name of a variable."
      Exit Sub
    End If
    If (Procedure = Unit.Root) Then
      If RefuseReservedWord(Unit, Unit.Cursor, "variable", "Expected: identifier") Then Exit Sub
    ElseIf RefuseReservedWord(Unit, Unit.Cursor, "variable", "Syntax error") Then
      Exit Sub
    End If
    Node = AddNode(Unit, NODE_DIM, TakeToken(Unit), Procedure)
    If (IsStatic Or (Unit.InStaticProcedure <> 0)) Then Unit.Nodes(Node).Link = VARIABLE_STATIC
    If PerThread Then Unit.Nodes(Node).PerThread = 1
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      If Not ParseBounds(Unit, Node, False) Then Exit Sub
    End If
    If TokenIs(Unit, Unit.Cursor, "as") Then
      If RefuseTypeAndAs(Unit, Unit.Nodes(Node).Token) Then Exit Sub
      Call TakeToken(Unit)
      If TokenIs(Unit, Unit.Cursor, "new") Then
        'As New <class>: its object is made where it is first used (the checks make sure it is a class).
        Call TakeToken(Unit)
        Unit.Nodes(Node).MadeAtUse = 1
      End If
      If Not ParseTypeName(Unit, Node) Then Exit Sub
      If RefuseFixedLengthString(Unit, Node) Then Exit Sub
    Else
      UseDefaultType Unit, Node, Unit.Nodes(Node).Token
    End If
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
  Loop
End Sub

'Parses ReDim [Preserve] <name>(<bounds>) [As <type>], ...: one NODE_REDIM for each array, its bounds parsed
'as a Dim's (ParseBounds) and worked out when it runs. The name may have a module's name or records before it
'(R.V), or start with a With's dot (.V). An array named alone without Preserve gets a declaration reserved
'before it (ReserveReDimDeclaration).
Private Sub ParseReDim(Unit As SourceUnit, ByVal Container As Long)
  Dim Keeps As Boolean
  Dim Token As Long
  Dim Last As Long
  Dim Node As Long
  Dim Declaration As Long

  Call TakeToken(Unit)
  If TokenIs(Unit, Unit.Cursor, "preserve") Then
    Keeps = True
    Call TakeToken(Unit)
  End If
  Do
    Token = Unit.Cursor
    Declaration = 0
    If Not Keeps Then Declaration = ReserveReDimDeclaration(Unit, Container)
    Node = ParseArrayName(Unit, NODE_REDIM, "ReDim", Container)
    If (Node = 0) Then Exit Sub
    If (Declaration <> 0) Then Unit.Nodes(Declaration).Holder = Node
    Last = Unit.Nodes(Node).Token
    If Keeps Then Unit.Nodes(Node).Flags = 1
    Unit.Cursor = (Last + 1)
    If Not SymbolIs(Unit, Unit.Cursor, "(") Then
      SetErrorAt Unit, Unit.Cursor, "ReDim needs the array's new bounds in parentheses here, as in ReDim " & TokenText(Unit, Last) & "(10)."
      Exit Sub
    End If
    If Not ParseBounds(Unit, Node, False) Then Exit Sub
    If TokenIs(Unit, Unit.Cursor, "as") Then
      Call TakeToken(Unit)
      If TokenIs(Unit, Unit.Cursor, "new") Then
        'As New, as the array was declared (the checks compare them).
        Call TakeToken(Unit)
        Unit.Nodes(Node).MadeAtUse = 1
      End If
      If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
        SetErrorAt Unit, Unit.Cursor, "A type was expected here, after As."
        Exit Sub
      End If
      Unit.Nodes(Node).Extra = Unit.Cursor
      Call TakeToken(Unit)
    End If
    If (Declaration <> 0) Then
      Unit.Nodes(Declaration).Extra = Unit.Nodes(Node).Extra
      Unit.Nodes(Declaration).MadeAtUse = Unit.Nodes(Node).MadeAtUse
    End If
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
  Loop
End Sub

'Reserves, before the array of a ReDim (the cursor on its name), the Dim that declares it when no variable of
'that name is known there (VB6, measured 2026-12-18: ReDim Q(3) As Long declares a local dynamic array, also
'with Option Explicit; ReDim Preserve does not). Only an array named alone gets one: Q(...), not R.V(...),
'.V(...) or X(2).V(...). The node is a NODE_UNUSED child of Container (Holder: the NODE_REDIM, set by
'ParseReDim; Extra and MadeAtUse: the ReDim's type after As; Flags 1 in a Static procedure); the checks make
'it the NODE_DIM (DeclareReDimArray) or leave it unused. Returns the node, or 0 for none.
Private Function ReserveReDimDeclaration(Unit As SourceUnit, ByVal Container As Long) As Long
  Dim Token As Long
  Dim Closing As Long
  Dim Node As Long

  Token = Unit.Cursor
  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  If (Unit.Tokens(Token).Length = 0) Then Exit Function
  If TokenIsKeyword(Unit, Token) Then Exit Function
  If Not SymbolIs(Unit, (Token + 1), "(") Then Exit Function
  Closing = ClosingParenthesis(Unit, (Token + 1))
  If (Closing = 0) Then Exit Function
  If SymbolIs(Unit, (Closing + 1), ".") Then Exit Function
  Node = AddNode(Unit, NODE_UNUSED, Token, Container)
  If (Unit.InStaticProcedure <> 0) Then Unit.Nodes(Node).Flags = 1
  ReserveReDimDeclaration = Node
End Function

'Parses Erase <name>, ...: one NODE_ERASE for each array (names as for ReDim).
Private Sub ParseErase(Unit As SourceUnit, ByVal Container As Long)
  Dim Node As Long

  Call TakeToken(Unit)
  Do
    Node = ParseArrayName(Unit, NODE_ERASE, "Erase", Container)
    If (Node = 0) Then Exit Sub
    Unit.Cursor = (Unit.Nodes(Node).Token + 1)
    If SymbolIs(Unit, Unit.Cursor, "(") Then
      SetErrorAt Unit, Unit.Cursor, "Erase needs the name of an array, not one of its elements: Erase " & TokenText(Unit, Unit.Nodes(Node).Token) & _
        " (VB6: Expected array)."
      Exit Sub
    End If
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
  Loop
End Sub

'Parses the name of an array of a ReDim or an Erase (Kind; Statement: its word), the cursor on its first
'token: a name, maybe with a module's name or records before it (R.V), or a With's members (.V, after the
'With's hidden name). Adds the node (Token: the last name; Qualifier: the first token, when there are more).
'An array in a record that an element gives (X(2).Arr, O(1).Items(3).Arr, .Items(1).Arr; VB6, measured
'2026-12-13) is parsed as in a value (ParseCall), right after the node, which gets its top (a NODE_MEMBER) as
'Index; a ReDim's bounds after it stay for ParseReDim (ReferenceStop). Returns the node, or 0 after recording
'an error.
Private Function ParseArrayName(Unit As SourceUnit, ByVal Kind As Long, ByVal Statement As String, ByVal Container As Long) As Long
  Dim Token As Long
  Dim Last As Long
  Dim Held As Long
  Dim Node As Long
  Dim Top As Long

  Token = Unit.Cursor
  If (TokenIs(Unit, Token, "me") And SymbolIs(Unit, (Token + 1), ".")) Then
    'A member of Me (ReDim Me.V(2)): the checker gives VB6's reason (FindArrayStatement).
  ElseIf ((Unit.Tokens(Token).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, Token)) Then
    SetErrorAt Unit, Token, "The name of an array was expected here, after " & Statement & "."
    Exit Function
  ElseIf Not Unit.Tokens(Token).Bracketed Then
    'VB6 takes ReDim [A](3) and Erase [A] (measured 2026-12-17).
    If RefuseReservedWord(Unit, Token, "variable", "Syntax error") Then Exit Function
  End If
  Last = QualifiedEnd(Unit, Token)
  If (Last = 0) Then Exit Function
  Held = HeldArrayEnd(Unit, Last)
  If HasError(Unit) Then Exit Function
  If (Held = 0) Then
    Node = AddNode(Unit, Kind, Last, Container)
    If (Last <> Token) Then Unit.Nodes(Node).Qualifier = Token
    ParseArrayName = Node
    Exit Function
  End If
  Node = AddNode(Unit, Kind, Held, Container)
  Unit.ReferenceStop = Held
  Top = ParseCall(Unit, Token, Last, 0)
  Unit.ReferenceStop = 0
  If HasError(Unit) Then Exit Function
  Unit.Nodes(Node).Index = Top
  ParseArrayName = Node
End Function

'Returns the last name of a reference to an array in a record that an element gives (X(2).Arr: Arr), where
'Last is the end of its first name (X); 0 when no element with a member after it follows Last, or after
'recording an error. The cursor does not move.
Private Function HeldArrayEnd(Unit As SourceUnit, ByVal Last As Long) As Long
  Dim Closing As Long

  Do While SymbolIs(Unit, (Last + 1), "(")
    Closing = ClosingParenthesis(Unit, (Last + 1))
    If (Closing = 0) Then Exit Do
    If Not SymbolIs(Unit, (Closing + 1), ".") Then Exit Do
    Last = QualifiedEnd(Unit, Closing)
    If (Last = 0) Then
      HeldArrayEnd = 0
      Exit Function
    End If
    HeldArrayEnd = Last
  Loop
End Function

'Parses an array's bounds after its name, the cursor at the (: ([<lower> To] <upper>, ...). Each dimension
'gives two NODE_BOUNDs in the Dim's Bounds list, the lower one without an expression when it is left out: its
'value is then 0 (modCheck), or 1 after Option Base 1, set here, unless the array is a member of a Type
'(InType). Empty parentheses make a Dim's array dynamic (DYNAMIC_BOUNDS, Size 8: the address of its memory).
'DimNode may also be a NODE_REDIM, whose bounds are its new ones. Returns False after recording an error.
Private Function ParseBounds(Unit As SourceUnit, ByVal DimNode As Long, ByVal InType As Boolean) As Boolean
  Dim Lower As Long
  Dim Upper As Long
  Dim Last As Long
  Dim Count As Long
  Dim Overflow As Boolean

  If (Unit.FirstArray = 0) Then Unit.FirstArray = Unit.Nodes(DimNode).Token
  Call TakeToken(Unit)
  If SymbolIs(Unit, Unit.Cursor, ")") Then
    If (Unit.Nodes(DimNode).Kind = NODE_REDIM) Then
      SetErrorAt Unit, Unit.Cursor, "ReDim needs the array's new bounds here, as in ReDim " & TokenText(Unit, Unit.Nodes(DimNode).Token) & "(10)."
      Exit Function
    End If
    Call TakeToken(Unit)
    Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS
    Unit.Nodes(DimNode).Size = 8
    ParseBounds = True
    Exit Function
  End If
  Do
    Count = (Count + 1)
    If (Count > MAX_DIMENSIONS) Then
      SetErrorAt Unit, Unit.Cursor, "An array can have at most " & CStr(MAX_DIMENSIONS) & " dimensions (VB6: Syntax error)."
      Exit Function
    End If
    Lower = AddNode(Unit, NODE_BOUND, Unit.Cursor, 0)
    Unit.Nodes(Lower).Extra = ParseExpression(Unit, 0)
    If HasError(Unit) Then Exit Function
    If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
    If TokenIs(Unit, Unit.Cursor, "to") Then
      Call TakeToken(Unit)
      Upper = AddNode(Unit, NODE_BOUND, Unit.Cursor, 0)
      Unit.Nodes(Upper).Extra = ParseExpression(Unit, 0)
      If HasError(Unit) Then Exit Function
      If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
    Else
      'Only the upper bound was given: its expression is the one just parsed, so the lower bound has none.
      Upper = Lower
      Lower = AddNode(Unit, NODE_BOUND, Unit.Nodes(Upper).Token, 0)
      If ((Unit.ArrayBase = 1) And (Not InType)) Then Unit.Nodes(Lower).Value = WholeFromDecimal("1", Overflow)
    End If
    Unit.Nodes(Lower).Flags = TYPE_LONGLONG
    Unit.Nodes(Upper).Flags = TYPE_LONGLONG
    Unit.Nodes(Lower).Parent = DimNode
    Unit.Nodes(Upper).Parent = DimNode
    If (Last = 0) Then Unit.Nodes(DimNode).Bounds = Lower Else Unit.Nodes(Last).NextSibling = Lower
    Unit.Nodes(Lower).NextSibling = Upper
    Last = Upper
    If SymbolIs(Unit, Unit.Cursor, ")") Then
      Call TakeToken(Unit)
      Exit Do
    End If
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then
      SetErrorAt Unit, Unit.Cursor, ", or ) was expected here."
      Exit Function
    End If
    Call TakeToken(Unit)
  Loop
  ParseBounds = True
End Function

'Gives a Dim, parameter or Function value written without As and a type (Node) its type, as VB6 does: the
'type of the type character on its name (NameToken: Dim A%, P$, Function F!()), else Variant. A name token
'of the type is made for it (AddNameToken), at the place of the token before the cursor.
Private Sub UseDefaultType(Unit As SourceUnit, ByVal Node As Long, ByVal NameToken As Long)
  Dim Before As Long
  Dim Title As String

  Before = (Unit.Cursor - 1)
  If (TypeCharacterType(Unit, NameToken) <> TYPE_NONE) Then
    Title = TypeTitle(TypeCharacterType(Unit, NameToken), False)
    ConfirmTypeCharacter Unit, NameToken
  Else
    Title = "Variant"
  End If
  Unit.Nodes(Node).Extra = AddNameToken(Unit, Title, Unit.Tokens(Before).Line, Unit.Tokens(Before).Column)
End Sub

'Refuses As (at the cursor) after a name that has a type character (Dim A% As Integer), as VB6 does; returns
'True after recording the error.
Private Function RefuseTypeAndAs(Unit As SourceUnit, ByVal NameToken As Long) As Boolean
  If (TypeCharacterType(Unit, NameToken) = TYPE_NONE) Then Exit Function
  SetErrorAt Unit, Unit.Cursor, TokenTextWithCharacter(Unit, NameToken) & " already has a type from its type character; write either the type " & _
    "character or As and a type, not both (VB6: Expected: end of statement)."
  RefuseTypeAndAs = True
End Function

'Parses the type after As of a Dim, parameter or Function value: a name, or <module>.<name> for a Type of
'another module (the dot touching both). The name's token goes into the Dim's Extra, the module's into its
'Qualifier. Returns False after recording an error.
Private Function ParseTypeName(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Last As Long

  If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
    SetErrorAt Unit, Unit.Cursor, "The name of a type was expected here."
    Exit Function
  End If
  If TokenIs(Unit, Unit.Cursor, "new") Then
    'Dims take As New (ParseDim, ParseType); parameters and Function values do not.
    SetErrorAt Unit, Unit.Cursor, "As New is for a variable, a field or a Type's member, whose object is made where it is first used; a parameter " & _
      "or a Function's value is declared As <class> (VB6: Expected: type name)."
    Exit Function
  End If
  Last = QualifiedEnd(Unit, Unit.Cursor)
  If (Last = 0) Then Exit Function
  If (Last > (Unit.Cursor + 2)) Then
    SetErrorAt Unit, (Unit.Cursor + 3), "Only a module's name can stand in front of a type's name (Module2.TP)."
    Exit Function
  End If
  If (Last <> Unit.Cursor) Then Unit.Nodes(Node).Qualifier = Unit.Cursor
  Unit.Nodes(Node).Extra = Last
  Unit.Cursor = (Last + 1)
  ParseTypeName = True
End Function

'Records an error and returns True when a Dim's or Type member's type (just parsed into Node) is String followed
'by *: a fixed-length String, which VB6 has there and UBE not yet.
Private Function RefuseFixedLengthString(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Qualifier <> 0) Then Exit Function
  If Not TokenIs(Unit, Unit.Nodes(Node).Extra, "string") Then Exit Function
  If Not SymbolIs(Unit, Unit.Cursor, "*") Then Exit Function
  SetErrorAt Unit, Unit.Cursor, "A fixed-length String (String * 10) is not supported yet."
  RefuseFixedLengthString = True
End Function

'Records an error and returns True when a name the program gives its own thing (Kind: "variable", "Sub") is one
'of the language's reserved words (IsReservedWord: Open, Print, CLng), as VB6 refuses it (its message is
'VB6Message). The library's modules may use them: the library gives some of these names (Abs, Array).
Private Function RefuseReservedWord(Unit As SourceUnit, ByVal Token As Long, ByVal Kind As String, ByVal VB6Message As String) As Boolean
  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  If Unit.Tokens(Token).Bracketed Then
    RefuseReservedWord = RefuseBracketedName(Unit, Token, Kind, VB6Message)
    Exit Function
  End If
  If Not IsReservedWord(TokenFolded(Unit, Token)) Then Exit Function
  If ((Unit.FirstLibrary > 0) And (Unit.Index >= Unit.FirstLibrary)) Then Exit Function
  If (InStr(1, "AEIOU", UCase$(Left$(Kind, 1))) > 0) Then Kind = "an " & Kind Else Kind = "a " & Kind
  SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is a reserved word of the language; it cannot be the name of " & _
    Kind & " (VB6: " & VB6Message & ")."
  RefuseReservedWord = True
End Function

'Records an error and returns True when a name in brackets ([X]) is given to what the program declares (Kind:
'"variable", "Sub"), as VB6 refuses it: only an Enum, its members and line labels may be declared with one (measured
'2026-12-17). VB6 says Syntax error for a local variable or constant and Expected: identifier for the others (the
'callers' VB6Message for variables and constants); for a Type it refuses the line after it.
Private Function RefuseBracketedName(Unit As SourceUnit, ByVal Token As Long, ByVal Kind As String, ByVal VB6Message As String) As Boolean
  Dim Note As String

  If Not Unit.Tokens(Token).Bracketed Then Exit Function
  If ((Kind = "Enum") Or (Kind = "member of an Enum")) Then Exit Function
  If (Kind = "Type") Then
    Note = "VB6 refuses it too"
  ElseIf ((Kind = "variable") Or (Kind = "constant") Or (Kind = "member of a Type")) Then
    Note = "VB6: " & VB6Message
  Else
    Note = "VB6: Expected: identifier"
  End If
  If (InStr(1, "AEIOU", UCase$(Left$(Kind, 1))) > 0) Then Kind = "an " & Kind Else Kind = "a " & Kind
  SetErrorAt Unit, Token, "A name in brackets ([" & TokenText(Unit, Token) & "]) cannot be the name of " & Kind & _
    "; only an Enum, its members and line labels can be declared with one (" & Note & ")."
  RefuseBracketedName = True
End Function

'Parses Const <name> [As <type>] = <expression> [, ...]; the cursor is on Const. Each constant becomes a
'NODE_CONST of Container with Link = Visibility, its value's nodes right after it. The values and types are
'checked later (modCheck).
Private Sub ParseConst(Unit As SourceUnit, ByVal Container As Long, ByVal Visibility As Long)
  Dim Node As Long

  Call TakeToken(Unit)
  Do
    If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
      SetErrorAt Unit, Unit.Cursor, "The name of a constant was expected here."
      Exit Sub
    End If
    If TokenIsKeyword(Unit, Unit.Cursor) Then
      SetErrorAt Unit, Unit.Cursor, """" & TokenText(Unit, Unit.Cursor) & """ is a keyword; it cannot be the name of a constant."
      Exit Sub
    End If
    If (Container = Unit.Root) Then
      If RefuseReservedWord(Unit, Unit.Cursor, "constant", "Expected: identifier") Then Exit Sub
    ElseIf RefuseReservedWord(Unit, Unit.Cursor, "constant", "Syntax error") Then
      Exit Sub
    End If
    Node = AddNode(Unit, NODE_CONST, TakeToken(Unit), Container)
    Unit.Nodes(Node).Link = Visibility
    If (TypeCharacterType(Unit, Unit.Nodes(Node).Token) <> TYPE_NONE) Then
      'A type character gives the type (modCheck: CheckDim); As as well is refused (owner, 2026-12-10).
      ConfirmTypeCharacter Unit, Unit.Nodes(Node).Token
      If TokenIs(Unit, Unit.Cursor, "as") Then
        SetErrorAt Unit, Unit.Cursor, TokenTextWithCharacter(Unit, Unit.Nodes(Node).Token) & " already has a type from its type character; write " & _
          "either the type character or As and a type, not both (VB6: Expected: =)."
        Exit Sub
      End If
    ElseIf TokenIs(Unit, Unit.Cursor, "as") Then
      Call TakeToken(Unit)
      If (Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Then
        SetErrorAt Unit, Unit.Cursor, "The name of a type was expected here."
        Exit Sub
      End If
      Call TakeToken(Unit)
    End If
    If Not SymbolIs(Unit, Unit.Cursor, "=") Then
      SetErrorAt Unit, Unit.Cursor, "= and the constant's value were expected here."
      Exit Sub
    End If
    Call TakeToken(Unit)
    Unit.Nodes(Node).Extra = ParseValue(Unit)
    If HasError(Unit) Then Exit Sub
    If Not SymbolIs(Unit, Unit.Cursor, ",") Then Exit Do
    Call TakeToken(Unit)
  Loop
End Sub

'Tells whether a token is Public, Private or Global.
Private Function IsScopeWord(Unit As SourceUnit, ByVal Token As Long) As Boolean
  IsScopeWord = (TokenIs(Unit, Token, "public") Or TokenIs(Unit, Token, "private") Or TokenIs(Unit, Token, "global"))
End Function

'Parses an expression. Returns its top node; the nodes are made bottom-up (modUnit). Depth counts the
'parentheses (and the Nots after an operator) around it. VB6's order, measured with real VB6: arithmetic,
'then comparisons, then Not, And, Or, Xor, Eqv, Imp; each level is worked out left to right.
Private Function ParseExpression(Unit As SourceUnit, ByVal Depth As Long) As Long
  ParseExpression = ParseLogic(Unit, Depth, 1)
End Function

'Parses one level of the logic operators: Level 1 Imp, 2 Eqv, 3 Xor, 4 Or, 5 And; above 5 comes Not.
Private Function ParseLogic(Unit As SourceUnit, ByVal Depth As Long, ByVal Level As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long
  Dim Word As String
  Dim Kind As Long

  If (Level > 5) Then
    ParseLogic = ParseNot(Unit, Depth)
    Exit Function
  End If
  Select Case Level
    Case 1
      Word = "imp"
      Kind = NODE_IMP
    Case 2
      Word = "eqv"
      Kind = NODE_EQV
    Case 3
      Word = "xor"
      Kind = NODE_XOR
    Case 4
      Word = "or"
      Kind = NODE_OR
    Case Else
      Word = "and"
      Kind = NODE_AND
  End Select
  LeftNode = ParseLogic(Unit, Depth, (Level + 1))
  If HasError(Unit) Then Exit Function
  Do While TokenIs(Unit, Unit.Cursor, Word)
    Operator = TakeToken(Unit)
    RightNode = ParseLogic(Unit, Depth, (Level + 1))
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, Kind, Operator, LeftNode, RightNode)
  Loop
  ParseLogic = LeftNode
End Function

'Parses any number of Not before a comparison. Each Not counts, the last one first, as in VB6 (measured 2026-12-24,
'scratchpad t301\fix2\vb6\n1: Not Not "5" is the Long 5, Not Not 2.5 the Long 2, Not Not Empty the Integer 0,
'Not Not "abc" a Type mismatch; until 0.0.301's fix round 2 two Nots cancelled, so Not Not "5" stayed a String).
'The Nots are read in a loop and made after the value, so a long row needs no recursion. After the first Not the value
'is a whole number, a Boolean or Null, whose type Not keeps and which two Nots give back (the bits turned over twice),
'so of a longer row only the last one (odd) or two (even) are made, with the same type and
'value as each Not would give; an error can only come at the first. Returns its top node.
Private Function ParseNot(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim Last As Long
  Dim Count As Long
  Dim Kept As Long
  Dim Made As Long
  Dim Value As Long

  Do While TokenIs(Unit, Unit.Cursor, "not")
    Count = (Count + 1)
    Call TakeToken(Unit)
  Loop
  Last = (Unit.Cursor - 1)
  Kept = Count
  If (Kept > 2) Then Kept = (2 - (Count Mod 2))
  Value = ParseComparison(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do While (Made < Kept)
    Value = MakeNode(Unit, NODE_NOT, (Last - Made), Value, 0)
    Made = (Made + 1)
  Loop
  ParseNot = Value
End Function

'Parses sums joined by comparisons (= <> < > <= >=) and Is (the same object, VB6: as high as they), worked
'out left to right.
Private Function ParseComparison(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long
  Dim Comparison As Long

  LeftNode = ParseConcat(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do
    Operator = Unit.Cursor
    If TokenIs(Unit, Operator, "is") Then
      Call TakeToken(Unit)
      RightNode = ParseConcat(Unit, Depth)
      If HasError(Unit) Then Exit Function
      LeftNode = MakeNode(Unit, NODE_IS, Operator, LeftNode, RightNode)
    Else
      Comparison = ComparisonAt(Unit, Operator)
      If (Comparison = 0) Then Exit Do
      Call TakeToken(Unit)
      If ((Comparison = COMPARE_NOT_EQUAL) Or (Comparison = COMPARE_LESS_OR_EQUAL) Or (Comparison = COMPARE_GREATER_OR_EQUAL)) Then Call TakeToken(Unit)
      RightNode = ParseConcat(Unit, Depth)
      If HasError(Unit) Then Exit Function
      LeftNode = MakeNode(Unit, NODE_COMPARE, Operator, LeftNode, RightNode)
      Unit.Nodes(LeftNode).Flags = Comparison
    End If
  Loop
  ParseComparison = LeftNode
End Function

'Returns the comparison at a token (0 for none). <>, <= and >= are two symbols written together.
Private Function ComparisonAt(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Joined As Boolean

  If (Token >= Unit.TokenCount) Then Exit Function
  If (Unit.Tokens(Token + 1).Kind = TOKEN_SYMBOL) Then Joined = (Unit.Tokens(Token + 1).Start = (Unit.Tokens(Token).Start + 1))
  If SymbolIs(Unit, Token, "=") Then
    ComparisonAt = COMPARE_EQUAL
  ElseIf SymbolIs(Unit, Token, "<") Then
    If (Joined And SymbolIs(Unit, (Token + 1), ">")) Then
      ComparisonAt = COMPARE_NOT_EQUAL
    ElseIf (Joined And SymbolIs(Unit, (Token + 1), "=")) Then
      ComparisonAt = COMPARE_LESS_OR_EQUAL
    Else
      ComparisonAt = COMPARE_LESS
    End If
  ElseIf SymbolIs(Unit, Token, ">") Then
    If (Joined And SymbolIs(Unit, (Token + 1), "=")) Then
      ComparisonAt = COMPARE_GREATER_OR_EQUAL
    Else
      ComparisonAt = COMPARE_GREATER
    End If
  End If
End Function

'Parses sums joined by &, worked out left to right (VB6: & comes after + and - and before the comparisons).
'Returns its top node.
Private Function ParseConcat(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long

  LeftNode = ParseSum(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do While SymbolIs(Unit, Unit.Cursor, "&")
    Operator = TakeToken(Unit)
    RightNode = ParseSum(Unit, Depth)
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, NODE_CONCAT, Operator, LeftNode, RightNode)
  Loop
  ParseConcat = LeftNode
End Function

'Parses terms joined by + and -, worked out left to right.
Private Function ParseSum(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long
  Dim Kind As Long

  LeftNode = ParseModulo(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do
    If SymbolIs(Unit, Unit.Cursor, "+") Then
      Kind = NODE_ADD
    ElseIf SymbolIs(Unit, Unit.Cursor, "-") Then
      Kind = NODE_SUBTRACT
    Else
      Exit Do
    End If
    Operator = TakeToken(Unit)
    RightNode = ParseModulo(Unit, Depth)
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, Kind, Operator, LeftNode, RightNode)
  Loop
  ParseSum = LeftNode
End Function

'Parses whole-number divisions joined by Mod, worked out left to right (VB6: Mod comes after \ and before
'+ and -). Returns its top node.
Private Function ParseModulo(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long

  LeftNode = ParseIntDivide(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do While TokenIs(Unit, Unit.Cursor, "mod")
    Operator = TakeToken(Unit)
    RightNode = ParseIntDivide(Unit, Depth)
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, NODE_MOD, Operator, LeftNode, RightNode)
  Loop
  ParseModulo = LeftNode
End Function

'Parses terms joined by \, worked out left to right (VB6: \ comes after *). Returns its top node.
Private Function ParseIntDivide(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long

  LeftNode = ParseTerm(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do While SymbolIs(Unit, Unit.Cursor, "\")
    Operator = TakeToken(Unit)
    RightNode = ParseTerm(Unit, Depth)
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, NODE_INT_DIVIDE, Operator, LeftNode, RightNode)
  Loop
  ParseIntDivide = LeftNode
End Function

'Parses a term: signed values joined by * and /, worked out left to right. Returns its top node.
Private Function ParseTerm(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long
  Dim Kind As Long

  LeftNode = ParseSigned(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do
    If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
    If SymbolIs(Unit, Unit.Cursor, "*") Then
      Kind = NODE_MULTIPLY
    ElseIf SymbolIs(Unit, Unit.Cursor, "/") Then
      Kind = NODE_DIVIDE
    Else
      Exit Do
    End If
    Operator = TakeToken(Unit)
    RightNode = ParseSigned(Unit, Depth)
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, Kind, Operator, LeftNode, RightNode)
  Loop
  ParseTerm = LeftNode
End Function

'Parses a value with any number of + and - signs before it. Each - negates on its own, the last one first, as in VB6
'(measured 2026-12-24: - - "5" is the Double 5, - - "abc" a Type mismatch, - - True the Integer -1), and a + does
'nothing (+"5" is the String "5", +True a Boolean). The signs are read in a loop and their negations made after the
'value, so a long row of signs needs no recursion here. From four minus signs on, two more change nothing: after two
'negations the value is a number whose type the next ones keep (a Byte, Boolean or String has become an Integer or a
'Double, an Integer that grew has grown), so -(-X) of it is X again, and an error comes at the first two or not at all;
'so only the last two or three are made (as many as the row has, odd or even), and a row of any length means what VB6
'makes of it (VB6, measured 2026-12-24: 201 minus signs before True give the Integer 1, 800 give -1). The signs count
'toward no limit: MAX_PARENTHESES is on parentheses (and the other levels the parser reads inside each other), and a
'row adds at most three negations to each of those levels, so the checks after the parser stay within what case
'sign-row-most-negations proves (200 parentheses with three negations in each). Returns its top node.
Private Function ParseSigned(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim Last As Long
  Dim Token As Long
  Dim Minuses As Long
  Dim Kept As Long
  Dim Made As Long
  Dim Value As Long

  Do
    If SymbolIs(Unit, Unit.Cursor, "-") Then
      Minuses = (Minuses + 1)
    ElseIf Not SymbolIs(Unit, Unit.Cursor, "+") Then
      Exit Do
    End If
    Call TakeToken(Unit)
  Loop
  Last = (Unit.Cursor - 1)
  Kept = Minuses
  If (Kept >= 4) Then Kept = (2 + (Minuses Mod 2))
  Value = ParsePower(Unit, Depth)
  If HasError(Unit) Then Exit Function
  'The minus sign nearest the value negates first.
  Token = Last
  Do While (Made < Kept)
    If SymbolIs(Unit, Token, "-") Then
      Value = MakeNode(Unit, NODE_NEGATE, Token, Value, 0)
      Made = (Made + 1)
    End If
    Token = (Token - 1)
  Loop
  ParseSigned = Value
End Function

'Parses values joined by ^, worked out left to right (VB6, measured 2026-12-10: 2 ^ 3 ^ 2 is 64, and a sign
'before them takes the whole power: -3 ^ 2 is -9). A sign after ^ takes the rest of the powers, as in VB6
'(2 ^ -1 ^ 2 is 2 ^ -(1 ^ 2)); that nesting is counted in Depth. Returns its top node.
Private Function ParsePower(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim Operator As Long

  LeftNode = ParsePrimary(Unit, Depth)
  If HasError(Unit) Then Exit Function
  Do While SymbolIs(Unit, Unit.Cursor, "^")
    Operator = TakeToken(Unit)
    If (SymbolIs(Unit, Unit.Cursor, "-") Or SymbolIs(Unit, Unit.Cursor, "+")) Then
      If (Depth >= MAX_PARENTHESES) Then
        SetErrorAt Unit, Unit.Cursor, "A sign after ^ is nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
        Exit Function
      End If
      RightNode = ParseSigned(Unit, (Depth + 1))
    Else
      RightNode = ParsePrimary(Unit, Depth)
    End If
    If HasError(Unit) Then Exit Function
    LeftNode = MakeNode(Unit, NODE_POWER, Operator, LeftNode, RightNode)
  Loop
  ParsePower = LeftNode
End Function

'Records that a dot follows Empty, Null or Nothing (Token), which are values, not objects or modules (Empty.X;
'VB6, measured 2026-12-21: Syntax error).
Private Sub ReportValueBeforeDot(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, (Token + 1), TokenText(Unit, Token) & " is a value, not an object or a module's name, so no name can follow it after a dot (VB6: Syntax error)."
End Sub

'Parses a number or an expression in parentheses. Returns its top node.
Private Function ParsePrimary(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim Token As Long
  Dim Node As Long
  Dim Member As Long
  Dim Reserved As Long
  Dim Index As Long

  Token = Unit.Cursor
  Select Case Unit.Tokens(Token).Kind
    Case TOKEN_NUMBER
      Node = AddNode(Unit, NODE_NUMBER, Token, 0)
      Unit.Nodes(Node).Extra = TakeToken(Unit)
      ParsePrimary = Node
    Case TOKEN_FLOAT
      ParsePrimary = AddNode(Unit, NODE_FLOAT, TakeToken(Unit), 0)
    Case TOKEN_SYMBOL
      If SymbolIs(Unit, Token, "(") Then
        If (Depth >= MAX_PARENTHESES) Then
          SetErrorAt Unit, Token, "Parentheses are nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
          Exit Function
        End If
        Call TakeToken(Unit)
        Node = ParseExpression(Unit, (Depth + 1))
        If HasError(Unit) Then Exit Function
        If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
        If Not SymbolIs(Unit, Unit.Cursor, ")") Then
          SetErrorAt Unit, Unit.Cursor, "A ) is missing here."
          Exit Function
        End If
        Call TakeToken(Unit)
        ParsePrimary = Node
      ElseIf (SymbolIs(Unit, Token, "#") And (Len(DateProblem(Unit, Unit.Tokens(Token).Start)) > 0)) Then
        'A # where a value goes starts a date that is wrong (modLexer: ScanDate left the # alone).
        SetErrorAt Unit, Token, DateProblem(Unit, Unit.Tokens(Token).Start)
      Else
        SetErrorAt Unit, Token, "A value was expected here."
      End If
    Case TOKEN_NAME
      If (TokenIs(Unit, Token, "true") Or TokenIs(Unit, Token, "false")) Then
        Node = AddNode(Unit, NODE_BOOLEAN, TakeToken(Unit), 0)
        If TokenIs(Unit, Token, "true") Then Unit.Nodes(Node).Flags = -1
        ParsePrimary = Node
      ElseIf TokenIs(Unit, Token, "not") Then
        'VB6 (measured): a Not after an operator takes what follows up to the next And, Or, Xor, Eqv or Imp.
        If (Depth >= MAX_PARENTHESES) Then
          SetErrorAt Unit, Token, "Not after an operator is nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
          Exit Function
        End If
        ParsePrimary = ParseNot(Unit, (Depth + 1))
      ElseIf (TokenNameIs(Unit, Token, "len") Or TokenNameIs(Unit, Token, "lenb")) Then
        'Len and LenB are functions in VB6, so [Len] is Len too (measured 2026-12-17).
        ParsePrimary = ParseLen(Unit, Depth)
      ElseIf ((TokenIs(Unit, Token, "empty") Or TokenIs(Unit, Token, "null") Or TokenIs(Unit, Token, "nothing")) And SymbolIs(Unit, (Token + 1), ".")) Then
        ReportValueBeforeDot Unit, Token
      ElseIf TokenIs(Unit, Token, "nothing") Then
        ParsePrimary = AddNode(Unit, NODE_NOTHING, TakeToken(Unit), 0)
      ElseIf (TokenIs(Unit, Token, "me") And Not SymbolIs(Unit, (Token + 1), ".")) Then
        'Me alone: the object (the checks allow it only in a class).
        ParsePrimary = AddNode(Unit, NODE_ME, TakeToken(Unit), 0)
      ElseIf TokenIs(Unit, Token, "new") Then
        'New <class>: a new object (the checks find the class).
        If ((Unit.Tokens(Token + 1).Kind <> TOKEN_NAME) Or TokenIsKeyword(Unit, (Token + 1))) Then
          SetErrorAt Unit, (Token + 1), "The name of a class was expected after New."
          Exit Function
        End If
        Node = AddNode(Unit, NODE_NEW, TakeToken(Unit), 0)
        Unit.Nodes(Node).Extra = TakeToken(Unit)
        ParsePrimary = Node
      ElseIf TokenIs(Unit, Token, "typeof") Then
        ParsePrimary = ParseTypeOf(Unit, Depth)
      ElseIf (TokenIs(Unit, Token, "addressof") And (Unit.Tokens(Token + 1).Kind = TOKEN_NAME)) Then
        'AddressOf <procedure> or AddressOf <module>.<procedure> (T42): the address of a routine the system can
        'call; anywhere a LongPtr fits (owner, 2026-12-18), where VB6 allows it only as an argument.
        ParsePrimary = ParseAddressOf(Unit)
      ElseIf TokenIs(Unit, Token, "addressof") Then
        SetErrorAt Unit, Token, "AddressOf needs the name of a Sub or Function after it, as in AddressOf MyProc."
      ElseIf (TokenIs(Unit, Token, "string") And SymbolIs(Unit, (Token + 1), "(")) Then
        'VB6's String(n, S): a call (the checks make it UBE's string function), although String is a keyword.
        ParsePrimary = ParseCall(Unit, Token, Token, Depth)
      ElseIf (TokenIs(Unit, Token, "error") Or TokenIs(Unit, Token, "error$")) Then
        'VB6's Error (also Error() and Error$), the text of the current error, and Error(n), the text of error n:
        'a name or a call (the checks make them Err.Description and the library's), although Error is a keyword.
        If (SymbolIs(Unit, (Token + 1), "(") And SymbolIs(Unit, (Token + 2), ")")) Then
          ParsePrimary = AddNode(Unit, NODE_NAME, TakeToken(Unit), 0)
          Call TakeToken(Unit)
          Call TakeToken(Unit)
        ElseIf SymbolIs(Unit, (Token + 1), "(") Then
          ParsePrimary = ParseCall(Unit, Token, Token, Depth)
        Else
          ParsePrimary = AddNode(Unit, NODE_NAME, TakeToken(Unit), 0)
        End If
      ElseIf (TokenIs(Unit, Token, "date") And Not SymbolIs(Unit, (Token + 1), "(")) Then
        'VB6's Date, today's date: a name (the checks make it the library's), although Date is a keyword.
        ParsePrimary = AddNode(Unit, NODE_NAME, TakeToken(Unit), 0)
      ElseIf Not StartsName(Unit, Token) Then
        SetErrorAt Unit, Token, "A value was expected here, not the keyword """ & TokenText(Unit, Token) & """."
      Else
        'A name, maybe with a module's name in front (Module2.S); the checks find out what it is.
        Member = QualifiedEnd(Unit, Token)
        If (Member = 0) Then Exit Function
        If SymbolIs(Unit, (Member + 1), "(") Then
          'A call of a Function or an array's element; members may follow (Make(7).L, T(1).V(2)).
          ParsePrimary = ParseCall(Unit, Token, Member, Depth)
          Exit Function
        End If
        Unit.Cursor = (Member + 1)
        'Room for the steps of X.Other.Name (ReserveChain), right before it.
        Reserved = 0
        If (Member <> Token) Then
          Reserved = (Unit.NodeCount + 1)
          For Index = 1 To DotCount(Token, Member)
            Call AddNode(Unit, NODE_UNUSED, Member, 0)
          Next Index
        End If
        Node = AddNode(Unit, NODE_NAME, Member, 0)
        If (Member <> Token) Then Unit.Nodes(Node).Qualifier = Token
        If (Reserved <> 0) Then
          Unit.Nodes(Node).Chain = Reserved
          For Index = Reserved To (Node - 1)
            Unit.Nodes(Index).Holder = Node
          Next Index
        End If
        ParsePrimary = Node
      End If
    Case TOKEN_END_OF_LINE, TOKEN_END_OF_FILE
      SetErrorAt Unit, Token, "A value is missing here."
    Case TOKEN_STRING
      ParsePrimary = AddNode(Unit, NODE_STRING, TakeToken(Unit), 0)
    Case Else
      SetErrorAt Unit, Token, "A value was expected here."
  End Select
End Function

'Parses AddressOf <procedure> or AddressOf <module>.<procedure>, the cursor on AddressOf (a name follows). Returns
'its NODE_ADDRESS_OF; the checks find the procedure.
Private Function ParseAddressOf(Unit As SourceUnit) As Long
  Dim Token As Long
  Dim Member As Long
  Dim Node As Long

  Token = TakeToken(Unit)
  Member = QualifiedEnd(Unit, Unit.Cursor)
  If (Member = 0) Then Exit Function
  If (Member > (Unit.Cursor + 2)) Then
    SetErrorAt Unit, (Unit.Cursor + 2), "AddressOf takes a Sub or Function, or one of a module written Module1.Name; " & _
      "a procedure of a class or an object has no address the system can call."
    Exit Function
  End If
  If SymbolIs(Unit, (Member + 1), "(") Then
    SetErrorAt Unit, (Member + 1), "AddressOf takes the name of a Sub or Function alone, without parentheses or arguments."
    Exit Function
  End If
  Node = AddNode(Unit, NODE_ADDRESS_OF, Token, 0)
  Unit.Nodes(Node).Extra = Member
  If (Member <> Unit.Cursor) Then Unit.Nodes(Node).Qualifier = Unit.Cursor
  Unit.Cursor = (Member + 1)
  ParseAddressOf = Node
End Function

'Parses Len(X) or LenB(X), the cursor on Len: X is parsed as any expression (the checks say what it may be)
'and comes before the NODE_LEN, whose Extra is X's first node. Returns the NODE_LEN.
Private Function ParseLen(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim Token As Long
  Dim First As Long
  Dim Argument As Long
  Dim Node As Long

  Token = TakeToken(Unit)
  If Not SymbolIs(Unit, Unit.Cursor, "(") Then
    SetErrorAt Unit, Unit.Cursor, TokenText(Unit, Token) & " needs its variable in parentheses here: " & TokenText(Unit, Token) & "(X) (VB6: Syntax error)."
    Exit Function
  End If
  If (Depth >= MAX_PARENTHESES) Then
    SetErrorAt Unit, Unit.Cursor, "Parentheses are nested too deeply (more than " & CStr(MAX_PARENTHESES) & " inside each other)."
    Exit Function
  End If
  Call TakeToken(Unit)
  If ((Unit.Tokens(Unit.Cursor).Kind = TOKEN_NAME) And SymbolIs(Unit, (Unit.Cursor + 1), ":") And SymbolIs(Unit, (Unit.Cursor + 2), "=")) Then
    SetErrorAt Unit, Unit.Cursor, TokenText(Unit, Token) & " takes its argument only in order; VB6 does not let it be named (VB6: Syntax error). " & _
      "Write " & TokenText(Unit, Token) & "(X)."
    Exit Function
  End If
  First = (Unit.NodeCount + 1)
  Argument = ParseExpression(Unit, (Depth + 1))
  If HasError(Unit) Then Exit Function
  If IsUnsupportedOperator(Unit, Unit.Cursor) Then Exit Function
  If Not SymbolIs(Unit, Unit.Cursor, ")") Then
    SetErrorAt Unit, Unit.Cursor, "A ) is missing here."
    Exit Function
  End If
  Call TakeToken(Unit)
  Node = MakeNode(Unit, NODE_LEN, Token, Argument, 0)
  Unit.Nodes(Node).Extra = First
  If TokenNameIs(Unit, Token, "lenb") Then Unit.Nodes(Node).Flags = 1
  ParseLen = Node
End Function

'Parses TypeOf <object> Is <class>, the cursor on TypeOf, into a NODE_TYPEOF over the object's nodes. The object
'is written as a reference: a name, members, an element, a call or Me; anything else, (X) too, is a syntax error
'in VB6 (measured 2026-12-12). It binds as a value: TypeOf X Is C = True compares its result, Not TypeOf X Is C
'turns it. Returns the node.
Private Function ParseTypeOf(Unit As SourceUnit, ByVal Depth As Long) As Long
  Dim TypeOfToken As Long
  Dim Operand As Long
  Dim Node As Long

  TypeOfToken = TakeToken(Unit)
  If Not (StartsName(Unit, Unit.Cursor) Or TokenIs(Unit, Unit.Cursor, "me")) Then
    SetErrorAt Unit, Unit.Cursor, "An object was expected after TypeOf: a variable, an element, members or a Function's value, as in TypeOf X Is Class1 " & _
      "(VB6: Syntax error)."
    Exit Function
  End If
  Operand = ParsePrimary(Unit, Depth)
  If HasError(Unit) Then Exit Function
  If Not TokenIs(Unit, Unit.Cursor, "is") Then
    SetErrorAt Unit, Unit.Cursor, "Is and the name of a class were expected here, as in TypeOf X Is Class1."
    Exit Function
  End If
  Call TakeToken(Unit)
  If ((Unit.Tokens(Unit.Cursor).Kind <> TOKEN_NAME) Or (TokenIsKeyword(Unit, Unit.Cursor) And Not TokenIs(Unit, Unit.Cursor, "object"))) Then
    SetErrorAt Unit, Unit.Cursor, "The name of a class (or Object) was expected after Is, as in TypeOf X Is Class1 (VB6: Syntax error)."
    Exit Function
  End If
  Node = MakeNode(Unit, NODE_TYPEOF, TypeOfToken, Operand, 0)
  Unit.Nodes(Node).Extra = TakeToken(Unit)
  ParseTypeOf = Node
End Function

'Makes an operator node above the nodes of its operands (Other is 0 for one operand).
Private Function MakeNode(Unit As SourceUnit, ByVal Kind As Long, ByVal Token As Long, ByVal First As Long, ByVal Other As Long) As Long
  Dim Node As Long

  Node = AddNode(Unit, Kind, Token, 0)
  SetChildren Unit, Node, First, Other
  MakeNode = Node
End Function

'Records an error and returns True when the token is an operator that is not supported yet.
Private Function IsUnsupportedOperator(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Text As String

  If TokenIs(Unit, Token, "like") Then
    Text = "The operator " & TokenText(Unit, Token) & " is not supported yet."
  Else
    Exit Function
  End If
  SetErrorAt Unit, Token, Text
  IsUnsupportedOperator = True
End Function
