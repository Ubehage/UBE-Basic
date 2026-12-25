Attribute VB_Name = "modCheck"
'Checks that a parsed unit makes a program: a Main, procedures with names of their own, every name declared
'before it is used, and values that fit where they are stored. Links every name to its Dim or procedure.
Option Explicit

Private Const MAX_RECORD_SIZE As Long = 2147483632  'the most bytes a record may have: 2 GB less 16 (VB6: 64K)
'The most characters a String constant can have yet (JoinConstantText; not built yet, T45 item 9): the compiler counts
'them in a Long, and LLVM 18 (Linux Mint's) takes no constant of 4 GB (8 bytes of length, 2 a character and 2 more):
'2147483642 compiled, 2147483643 did not (measured 2026-12-21; LLVM 23 took both).
Private Const MAX_CONSTANT_CHARACTERS As Long = 2147483642
'A lower limit than MAX_CONSTANT_CHARACTERS, set by the compiler's -string-constant-limit (SetStringConstantLimit; 0:
'none): how the tests reach the refusal without the 4 GB its operands take, which the 32-bit seed cannot have.
Private StringConstantLimit As Long
Private Const NULL_VALUE_ALIAS As String = "#null"  'Variants.VariantNull's name in Scope.Foreign (AddLibraryAliases)
Private Const ADDRESS_VARIABLE As Long = 1          'AddressKind: a variable, an element or a member of one
Private Const ADDRESS_CONSTANT As Long = 2          'AddressKind: a constant
Private Const HELD_BY_CLASS As Long = 1             'PathObjectKind: the object is declared As <class> (Me too)
Private Const HELD_BY_OBJECT As Long = 2            'PathObjectKind: the object is declared As Object
Private Const HELD_LATE As Long = 3                 'PathObjectKind: a Variant's object, or one a late-bound member gives
'Why a String is refused where it stands (CheckStringUses), a guarded catch-all: since 0.0.282 text is read as a
'number wherever a number is needed (the owner, 2026-12-20: text works as in VB6; operators, stores, conditions,
'indexes, bounds, For values, Err, Case items, arguments of built-in functions, Enum members, LANGUAGE.md "Strings"),
'and the places that take no number (Set, With, a record store) have messages of their own; no known program gets
'this one (some 130 statements and expressions tried after the review of 0.0.282). A
'ByRef parameter of a number type is refused by a rule, with its own message. The text names no document: users do
'not have LANGUAGE.md.
Private Const STRING_USES As String = "UBE does not take a String in this place. Text is read as a number wherever VB6 reads " & _
  "it (S + 0, N = S, If S, A(S), Left$(X, S)), so this message points at a fault in UBE; please report it with this line."
'What AddressOf's procedure may take and give (CheckAddressOf).
Private Const CALLBACK_TYPES As String = "A procedure the system calls takes numbers (Byte, Integer, Long, LongLong, LongPtr, Boolean, " & _
  "Single, Double, Currency, Date) ByVal or ByRef, and Long128s and records of numbers ByRef; a Function gives one of those numbers."

'The variables a procedure has declared so far, found by name: an open-addressing hash table.
Private Type NameTable
  Keys() As String     'folded names; "" = free
  Nodes() As Long      'their Dim nodes
  Size As Long         'a power of 2
  Count As Long
End Type

'The names a statement can see, in VB6's order (measured 2026-12-08): the variables of its procedure, those
'of its module, the procedures of its module (Private ones too), then the Public procedures and variables of
'the other modules. A name that two other modules make Public is ambiguous there.
Private Type NameScope
  Locals As NameTable      'the variables the procedure has declared so far
  Module As NameTable      'the module's variables
  Procedures As NameTable
  Foreign As NameTable     'the Public names of the other modules (their copies under the NODE_FOREIGNs)
  Ambiguous As NameTable   'names that more than one other module makes Public (the second copy)
  Hidden As NameTable      'the Private names of the other modules, only to say why they cannot be used
  Modules As NameTable     'the modules' names: the unit's root for its own, the NODE_FOREIGN of each other
  Members As NameTable     '"module.name" of the other modules' Public names, for Module2.S
  HiddenMembers As NameTable '"module.name" of their Private names, only to say why they cannot be used
  Labels As NameTable      'the line labels of the procedure being checked (LabelKey)
  Fields As NameTable      'the members of every record this unit knows, by "<NODE_TYPE>:<member>" (MemberKey), and
                           'of every Enum, by "<NODE_ENUM>:<member>"
  Enums As NameTable       'the Enums the unit can see by name: its own, then the Public ones of other modules
  AmbiguousEnums As NameTable 'Enum names that more than one other module makes Public (the second copy)
  Twins As NameTable       'names of the module that are members of two of its Enums: alone they are ambiguous
  RecordValue As Long      'the expression node that may be a whole record: the value of a record's assignment
  StringValue As Long      'the expression node that may be a String: the value of a String's assignment
  ArrayValue As Long       'the expression node that may be a whole array: the value of an array's assignment
  VariantValue As Long     'the expression node stored into a Variant (CheckVariantStore), for messages
  StringTarget As Long     'the element of a String array an assignment stores into (A(1) = S), 0 for others
  ArrayTarget As Long      'the target of an assignment that may be a whole array in a record an element gives (T(1).V = A)
  TopKind As Long          'what the top node of the expression checked last gives (a VALUE_)
  VariantRead As Long      'what a Variant that is the whole expression is read as (a TYPE_ or READ_VARIANT_), 0 for none
  TakesObject As Boolean   'the whole expression may be an object: the value of a Set (CheckExpression clears it)
  HasStrings As Boolean    'the library's String routines are found (RequireStrings)
  Procedure As Long        'the procedure being checked
End Type

'The declarations (procedures, variables, constants) of a module of the program, in order, with their folded
'names and those names' hashes, worked out once (CollectUsedNames) for CopyDeclarations.
Private Type DeclarationList
  Nodes() As Long
  Folded() As String
  Hashes() As Long
  Count As Long
End Type

'The names a module writes, as a set of their hashes (HashOf of the folded name): bit (Hash And USED_NAME_MASK).
'Two names may share a bit; then a declaration is copied that the module does not need, which does no harm.
Private Type NameBits
  Bits() As Long
End Type
Private Const USED_NAME_MASK As Long = 262143
Private BitValues(0 To 31) As Long

'By unit number (CollectUsedNames): the names each one writes, and its declarations. CopyDeclarations copies a
'declaration into a module only when that module writes its name (NamesFiltered): nothing can use a name it
'does not write, and a module of the Windows API declarations has tens of thousands; the library's modules
'too, so a program does not pay for the library's size (owner, 2026-12-14). Not from the library's modules
'that the compiler calls itself by name (FindLibraryProcedure, IsCalledByCompiler).
Private UsedNames() As NameBits
Private Declarations() As DeclarationList
Private NamesFiltered() As Boolean
Private UsedNamesCount As Long

'The scope of each unit (Units(1 To ScopesCount)), built once all copies are made (EvaluateAllConstants) and used
'for its constants, its Optional defaults and its procedures (EvaluateDefaults, CheckModule).
Private Scopes() As NameScope
Private ScopesCount As Long

'By unit number (1 To CopyIndexCount): its copies of other modules' Types and Enums by CopyKey (the module and
'node they come from), so RecordInTarget and EnumCopyOf find one without looking through them all.
Private CopyIndex() As NameTable
Private CopyIndexCount As Long
'By unit number too: its own Types and Enums and its copies of other modules' by TypeNameKey (the root or the
'NODE_FOREIGN they are under, and their folded name), the first of a name only (FindOwnType, FindTypeIn).
Private TypeNames() As NameTable

'Checks what other modules may see of a unit: its procedures have names of their own and known types, and
'so do its module variables. Returns False after recording an error in the unit.
Public Function CheckDeclarations(Unit As SourceUnit) As Boolean
  Dim Procedures As NameTable
  Dim Module As NameTable
  Dim Node As Long
  Dim Found As Long
  Dim Folded As String

  NewNameTable Procedures
  NewNameTable Module
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If IsProcedure(Unit, Node) Then
      Folded = ProcedureKey(Unit, Node)
      Found = LookUp(Procedures, Folded)
      If (Found <> 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Extra) & " is already declared on line " & _
          CStr(Unit.Tokens(Unit.Nodes(Found).Token).Line) & "."
        Exit Function
      End If
      AddName Procedures, Folded, Node
      If Not CheckSignature(Unit, Node) Then Exit Function
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If IsProcedure(Unit, Node) Then
      If (Unit.Nodes(Node).Accessor > PROPERTY_GET) Then
        If Not CheckPropertyStoreSignature(Unit, Procedures, Node) Then Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_DIM) Or (Unit.Nodes(Node).Kind = NODE_CONST)) Then
      If Not CheckDim(Unit, Module, 0, Node) Then Exit Function
      Found = LookUp(Procedures, TokenFolded(Unit, Unit.Nodes(Node).Token))
      If (Found <> 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " is already the name of the " & _
          ProcedureKind(Unit, Found) & " on line " & CStr(Unit.Tokens(Unit.Nodes(Found).Token).Line) & "."
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckDeclarations = True
End Function

'Checks a Property Let or Set (Procedure; Procedures: the unit's procedures by ProcedureKey): its last
'parameter takes the value (for a Set an object or a Variant) and is not Optional, the others may be (VB6,
'measured 2026-12-21), and with a Property Get of the name it goes together, as VB6 wants: the Get has the
'other parameters, of the same types (Optional or not, with the same default or another: VB6 too), and gives
'the value's type. A Sub or Function of the name is refused (VB6: Ambiguous name detected). Returns False after
'recording an error.
Private Function CheckPropertyStoreSignature(Unit As SourceUnit, Procedures As NameTable, ByVal Procedure As Long) As Boolean
  Const INCONSISTENT As String = " (VB6: Definitions of property procedures for the same property are inconsistent, or property procedure has " & _
    "an optional parameter, a ParamArray, or an invalid Set final parameter)."
  Dim Getter As Long
  Dim Value As Long
  Dim Node As Long
  Dim Other As Long
  Dim Name As String

  Name = TokenText(Unit, Unit.Nodes(Procedure).Extra)
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then
      If IsParamArray(Unit, Node) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "A " & ProcedureKind(Unit, Procedure) & " takes no ParamArray" & INCONSISTENT
        Exit Function
      End If
      Value = Node
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If (Value = 0) Then
    SetErrorAt Unit, Unit.Nodes(Procedure).Extra, "The " & ProcedureKind(Unit, Procedure) & " " & Name & " needs a parameter for the value it is given; " & _
      "it is the last one" & INCONSISTENT
    Exit Function
  End If
  If (Unit.Nodes(Value).Member <> 0) Then
    SetErrorAt Unit, Unit.Nodes(Value).Token, TokenText(Unit, Unit.Nodes(Value).Token) & " takes the value the " & ProcedureKind(Unit, Procedure) & " " & Name & _
      " is given, which is never left out, so it cannot be Optional; the parameters before it can (VB6: Argument not optional)."
    Exit Function
  End If
  If (Unit.Nodes(Procedure).Accessor = PROPERTY_SET) Then
    If Not (IsObjectDim(Unit, Value) Or IsVariantDim(Unit, Value)) Then
      SetErrorAt Unit, Unit.Nodes(Value).Token, "The value of a Property Set is an object: its last parameter is declared As <class> or As Variant" & INCONSISTENT
      Exit Function
    End If
  End If
  Getter = LookUp(Procedures, TokenFolded(Unit, Unit.Nodes(Procedure).Extra))
  If (Getter = 0) Then
    CheckPropertyStoreSignature = True
    Exit Function
  End If
  If (Unit.Nodes(Getter).Accessor <> PROPERTY_GET) Then
    SetErrorAt Unit, Unit.Nodes(Procedure).Extra, Name & " is already the name of the " & ProcedureKind(Unit, Getter) & " on line " & _
      CStr(Unit.Tokens(Unit.Nodes(Getter).Token).Line) & " (VB6: Ambiguous name detected)."
    Exit Function
  End If
  If Not IsSameDeclaredType(Unit, Unit.Nodes(Getter).Link, Value) Then
    SetErrorAt Unit, Unit.Nodes(Value).Token, "The value of the " & ProcedureKind(Unit, Procedure) & " " & Name & " has another type than its Property Get gives" & INCONSISTENT
    Exit Function
  End If
  'The other parameters, one for one.
  Node = Unit.Nodes(Procedure).FirstChild
  Other = Unit.Nodes(Getter).FirstChild
  Do
    Do While (Node <> 0)
      If IsParameter(Unit, Node) Then Exit Do
      Node = Unit.Nodes(Node).NextSibling
    Loop
    Do While (Other <> 0)
      If IsParameter(Unit, Other) Then Exit Do
      Other = Unit.Nodes(Other).NextSibling
    Loop
    If (Node = Value) Then
      If (Other = 0) Then Exit Do
      SetErrorAt Unit, Unit.Nodes(Other).Token, "The Property Get " & Name & " has more parameters than its " & ProcedureKind(Unit, Procedure) & " before the value" & INCONSISTENT
      Exit Function
    End If
    If (Other = 0) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, "The " & ProcedureKind(Unit, Procedure) & " " & Name & " has more parameters before the value than its Property Get" & INCONSISTENT
      Exit Function
    End If
    If Not IsSameDeclaredType(Unit, Node, Other) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " has another type than the Property Get's parameter " & _
        TokenText(Unit, Unit.Nodes(Other).Token) & INCONSISTENT
      Exit Function
    End If
    Node = Unit.Nodes(Node).NextSibling
    Other = Unit.Nodes(Other).NextSibling
  Loop
  CheckPropertyStoreSignature = True
End Function

'Tells whether two declarations (Dims: parameters or a Function's value) have the same type.
Private Function IsSameDeclaredType(Unit As SourceUnit, ByVal First As Long, ByVal Other As Long) As Boolean
  If (Unit.Nodes(First).Flags <> Unit.Nodes(Other).Flags) Then Exit Function
  If ((Unit.Nodes(First).Bounds = 0) <> (Unit.Nodes(Other).Bounds = 0)) Then Exit Function
  Select Case Unit.Nodes(First).Flags
    Case TYPE_OBJECT
      IsSameDeclaredType = IsSameClass(Unit, Unit.Nodes(First).Record, Unit.Nodes(Other).Record)
    Case TYPE_RECORD
      IsSameDeclaredType = (Unit.Nodes(First).Record = Unit.Nodes(Other).Record)
    Case Else
      IsSameDeclaredType = True
  End Select
End Function

'Returns a unit's procedure called Main, or 0.
Public Function FindMain(Unit As SourceUnit) As Long
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If IsProcedure(Unit, Node) Then
      If TokenNameIs(Unit, Unit.Nodes(Node).Extra, "main") Then
        FindMain = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Copies the procedures and module variables of the module Source into Target, so Target's checks and IR can
'use them: names, types and parameters, each with its node number in Source (Origin). The Public ones go
'under one NODE_FOREIGN; the Private ones under a second (Link = FOREIGN_PRIVATE), only to tell why Target
'cannot use them. Source's declarations are checked (CheckDeclarations); Source itself is only read.
Public Sub CopyDeclarations(Target As SourceUnit, Source As SourceUnit)
  Dim PublicGroup As Long
  Dim PrivateGroup As Long
  Dim Node As Long
  Dim IsPublic As Boolean
  Dim Index As Long

  PublicGroup = ForeignGroup(Target, Source, False)
  PrivateGroup = ForeignGroup(Target, Source, True)
  If ((Source.Index <= UsedNamesCount) And (Target.Index <= UsedNamesCount)) Then
    'Only what Target writes the name of (CollectUsedNames).
    If ((Declarations(Source.Index).Count > 0) And NamesFiltered(Target.Index) And Not IsCalledByCompiler(Source)) Then
      For Index = 1 To Declarations(Source.Index).Count
        If WritesName(Target.Index, Declarations(Source.Index).Hashes(Index)) Then
          CopyOneDeclaration Target, Source, Declarations(Source.Index).Nodes(Index), PublicGroup, PrivateGroup
        End If
      Next Index
      Exit Sub
    End If
  End If
  Node = Source.Nodes(Source.Root).FirstChild
  Do While (Node <> 0)
    CopyOneDeclaration Target, Source, Node, PublicGroup, PrivateGroup
    Node = Source.Nodes(Node).NextSibling
  Loop
End Sub

'Tells whether a unit is one of the library's modules whose procedures the compiler calls itself by name
'(FindLibraryProcedure: Strings, Variants, Math, Dates and Files), so every module gets all of their
'declarations.
Private Function IsCalledByCompiler(Unit As SourceUnit) As Boolean
  If (Unit.FirstLibrary <= 0) Then Exit Function
  If (Unit.Index < Unit.FirstLibrary) Then Exit Function
  Select Case FoldName(Unit.ModuleName)
    Case "strings", "variants", "math", "dates", "files"
      IsCalledByCompiler = True
  End Select
End Function

'Copies a node under Source's root into Target (CopyDeclarations) when it is a procedure or module variable or
'constant: under PublicGroup when it is Public, else under PrivateGroup.
Private Sub CopyOneDeclaration(Target As SourceUnit, Source As SourceUnit, ByVal Node As Long, ByVal PublicGroup As Long, ByVal PrivateGroup As Long)
  Dim IsPublic As Boolean

  If IsProcedure(Source, Node) Then
    IsPublic = Not TokenIs(Source, Source.Nodes(Node).Token, "private")
  ElseIf IsDataDeclaration(Source, Node) Then
    IsPublic = (Source.Nodes(Node).Link = VARIABLE_PUBLIC)
  Else
    Exit Sub
  End If
  If IsPublic Then
    Call CopyDeclaration(Target, Source, Node, PublicGroup)
  Else
    Call CopyDeclaration(Target, Source, Node, PrivateGroup)
  End If
End Sub

'Works out, before any module gets copies of another's names, which names each module writes (its name
'tokens, folded) and the list of its declarations with their folded names (CopyDeclarations): each module of
'the program, and the library's modules except its classes and the hidden modules of predeclared objects, which
'get every declaration copied. Units(1 To Count).
Public Sub CollectUsedNames(Units() As SourceUnit, ByVal Count As Long)
  Dim Index As Long
  Dim Token As Long
  Dim Node As Long

  UsedNamesCount = 0
  ScopesCount = 0
  CopyIndexCount = 0
  If (Count < 1) Then Exit Sub
  'Where each unit's own nodes end (FirstAddedNode), and the index of the copies it gets (RecordInTarget).
  ReDim CopyIndex(1 To Count) As NameTable
  ReDim TypeNames(1 To Count) As NameTable
  CopyIndexCount = Count
  For Index = 1 To Count
    StartFoldedNames Units(Index)
    Units(Index).OwnLast = Units(Index).Nodes(Units(Index).Root).LastChild
    NewNameTable CopyIndex(Index)
    NewNameTable TypeNames(Index)
    Node = Units(Index).Nodes(Units(Index).Root).FirstChild
    Do While (Node <> 0)
      If ((Units(Index).Nodes(Node).Kind = NODE_TYPE) Or (Units(Index).Nodes(Node).Kind = NODE_ENUM)) Then
        AddTypeName Units(Index), Units(Index).Root, Node
      End If
      Node = Units(Index).Nodes(Node).NextSibling
    Loop
  Next Index
  CopyIndexCount = Count
  BitValues(0) = 1
  For Index = 1 To 30
    BitValues(Index) = (BitValues(Index - 1) * 2&)
  Next Index
  BitValues(31) = (-2147483647 - 1)
  UsedNamesCount = Count
  ReDim UsedNames(1 To UsedNamesCount) As NameBits
  ReDim Declarations(1 To UsedNamesCount) As DeclarationList
  ReDim NamesFiltered(1 To UsedNamesCount) As Boolean
  For Index = 1 To UsedNamesCount
    If ((Index < Units(Index).FirstLibrary) Or (Units(Index).FirstLibrary <= 0)) Then
      NamesFiltered(Index) = True
    Else
      NamesFiltered(Index) = Not (Units(Index).IsClass Or Units(Index).HoldsObject)
    End If
    If NamesFiltered(Index) Then
      ReDim UsedNames(Index).Bits(0 To (USED_NAME_MASK \ 32)) As Long
      For Token = 1 To Units(Index).TokenCount
        If (Units(Index).Tokens(Token).Kind = TOKEN_NAME) Then NoteWrittenName Units(Index), Token
      Next Token
    End If
    Declarations(Index).Count = 0
    If Not (Units(Index).IsClass Or Units(Index).HoldsObject) Then ListDeclarations Units(Index), Declarations(Index)
  Next Index
End Sub

'Notes a name token of a unit in its set of names written (UsedNames): the hash of its folded text (HashOf of
'TokenFolded), worked out from its code points without making a String, as there are a hundred thousand of
'them in the library. A name that ends in $ counts without it too (Format$ is the library's Format).
Private Sub NoteWrittenName(Unit As SourceUnit, ByVal Token As Long)
  Dim Position As Long
  Dim Code As Long
  Dim Hash As Long
  Dim Before As Long

  Hash = 5381
  Before = Hash
  For Position = Unit.Tokens(Token).Start To ((Unit.Tokens(Token).Start + Unit.Tokens(Token).Length) - 1)
    Code = Unit.Text(Position)
    If ((Code < 0) Or (Code > 65535)) Then
      'Two UTF-16 units in a String: HashOf counts those.
      Hash = HashOf(TokenFolded(Unit, Token))
      Before = Hash
      Code = 0
      Exit For
    End If
    If ((Code >= 65) And (Code <= 90)) Then Code = (Code + 32)
    Before = Hash
    Hash = (((Hash * 31&) + Code) Mod 16777213)
  Next Position
  AddWrittenName Unit.Index, Hash
  If (Code = 36) Then AddWrittenName Unit.Index, Before
End Sub

'Adds a hash to the set of names a unit (Index) writes (UsedNames).
Private Sub AddWrittenName(ByVal Index As Long, ByVal Hash As Long)
  Dim Bit As Long

  Bit = (Hash And USED_NAME_MASK)
  UsedNames(Index).Bits(Bit \ 32) = (UsedNames(Index).Bits(Bit \ 32) Or BitValues(Bit And 31))
End Sub

'Tells whether a unit (Index) writes a name with this hash (or one that shares its bit, UsedNames).
Private Function WritesName(ByVal Index As Long, ByVal Hash As Long) As Boolean
  Dim Bit As Long

  Bit = (Hash And USED_NAME_MASK)
  WritesName = ((UsedNames(Index).Bits(Bit \ 32) And BitValues(Bit And 31)) <> 0)
End Function

'Fills List with the unit's declarations (procedures, variables, constants) in order, with their folded names
'and hashes (CollectUsedNames).
Private Sub ListDeclarations(Unit As SourceUnit, List As DeclarationList)
  Dim Node As Long
  Dim Last As Long
  Dim Folded As String

  List.Count = 0
  ReDim List.Nodes(1 To 16) As Long
  ReDim List.Folded(1 To 16) As String
  ReDim List.Hashes(1 To 16) As Long
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (IsProcedure(Unit, Node) Or IsDataDeclaration(Unit, Node)) Then
      Last = (List.Count + 1)
      If (Last > UBound(List.Nodes)) Then
        ReDim Preserve List.Nodes(1 To (Last * 2)) As Long
        ReDim Preserve List.Folded(1 To (Last * 2)) As String
        ReDim Preserve List.Hashes(1 To (Last * 2)) As Long
      End If
      Folded = TokenFolded(Unit, DeclarationName(Unit, Node))
      List.Nodes(Last) = Node
      List.Folded(Last) = Folded
      List.Hashes(Last) = HashOf(Folded)
      List.Count = Last
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Sub

'Adds a NODE_FOREIGN for the module Source to Target and returns it: Flags = Source's unit number, Extra =
'a token with Source's name.
Private Function AddForeignGroup(Target As SourceUnit, Source As SourceUnit) As Long
  Dim Group As Long

  Group = AddNode(Target, NODE_FOREIGN, 1, Target.Root)
  Target.Nodes(Group).Flags = Source.Index
  Target.Nodes(Group).Extra = AddNameToken(Target, Source.ModuleName, 0, 0)
  If Source.HoldsObject Then Target.Nodes(Group).Link = FOREIGN_OBJECT
  AddForeignGroup = Group
End Function

'Copies one declaration of Source (a procedure with its parameters and value, or a module variable) under
'Parent in Target; names and type names get tokens of their own in Target. Returns the copy. Recurses once,
'for the parameters of a procedure.
Private Function CopyDeclaration(Target As SourceUnit, Source As SourceUnit, ByVal Node As Long, ByVal Parent As Long) As Long
  Dim NameToken As Long
  Dim Copy As Long
  Dim Child As Long
  Dim ChildCopy As Long

  NameToken = DeclarationName(Source, Node)
  Copy = AddNode(Target, Source.Nodes(Node).Kind, CopyToken(Target, Source, NameToken), Parent)
  Target.Nodes(Copy).Flags = Source.Nodes(Node).Flags
  Target.Nodes(Copy).Origin = Node
  If (Source.Nodes(Node).Kind = NODE_DIM) Then
    Target.Nodes(Copy).Link = Source.Nodes(Node).Link
    Target.Nodes(Copy).Length = Source.Nodes(Node).Length
    Target.Nodes(Copy).MadeAtUse = Source.Nodes(Node).MadeAtUse
    Target.Nodes(Copy).PerThread = Source.Nodes(Node).PerThread
    Target.Nodes(Copy).Extra = CopyToken(Target, Source, Source.Nodes(Node).Extra)
    If (Source.Nodes(Node).Flags = TYPE_RECORD) Then Target.Nodes(Copy).Record = RecordInTarget(Target, Source, Source.Nodes(Node).Record)
    'An object variable: Target's own NODE_CLASS of its class; a class's field: its place in the object.
    If (Source.Nodes(Node).Flags = TYPE_OBJECT) Then Target.Nodes(Copy).Record = ClassInTarget(Target, Source, Source.Nodes(Node).Record)
    If (Source.IsClass And (Source.Nodes(Node).Parent = Source.Root)) Then Target.Nodes(Copy).Offset = Source.Nodes(Node).Offset
    If (Source.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
      'A dynamic array: the address of its memory.
      Target.Nodes(Copy).Bounds = DYNAMIC_BOUNDS
      Target.Nodes(Copy).Size = 8
    ElseIf (Source.Nodes(Node).Bounds <> 0) Then
      CopyBounds Target, Source, Node, Copy
    End If
    If (Source.Nodes(Node).Member <> 0) Then
      'An Optional parameter: its default, outside the tree as in Source; its value is copied once worked
      'out (EvaluateDefaults).
      ChildCopy = AddNode(Target, NODE_CONST, Target.Nodes(Copy).Token, 0)
      Target.Nodes(ChildCopy).Parent = Copy
      Target.Nodes(ChildCopy).Origin = Source.Nodes(Node).Member
      Target.Nodes(ChildCopy).Flags = Source.Nodes(Source.Nodes(Node).Member).Flags
      Target.Nodes(ChildCopy).Value = Source.Nodes(Source.Nodes(Node).Member).Value
      Target.Nodes(ChildCopy).Length = Source.Nodes(Source.Nodes(Node).Member).Length
      Target.Nodes(Copy).Member = ChildCopy
    End If
  ElseIf (Source.Nodes(Node).Kind = NODE_CONST) Then
    'Its value is copied once it is worked out (CopyConstantValues).
    Target.Nodes(Copy).Link = Source.Nodes(Node).Link
    Target.Nodes(Copy).Value = Source.Nodes(Node).Value
    Target.Nodes(Copy).Length = Source.Nodes(Node).Length
    'A member of an Enum: the copy of its Enum (CopyEnums).
    If (Source.Nodes(Node).Record <> 0) Then Target.Nodes(Copy).Record = EnumCopyOf(Target, Source, Source.Nodes(Node).Record)
  Else
    Target.Nodes(Copy).Extra = Target.Nodes(Copy).Token
    Target.Nodes(Copy).Accessor = Source.Nodes(Node).Accessor
    Target.Nodes(Copy).NeedsArgument = Source.Nodes(Node).NeedsArgument
    Child = Source.Nodes(Node).FirstChild
    Do While (Child <> 0)
      If (IsParameter(Source, Child) Or (Child = Source.Nodes(Node).Link)) Then
        ChildCopy = CopyDeclaration(Target, Source, Child, Copy)
        If (Child = Source.Nodes(Node).Link) Then Target.Nodes(Copy).Link = ChildCopy
      End If
      Child = Source.Nodes(Child).NextSibling
    Loop
  End If
  CopyDeclaration = Copy
End Function

'Gives the copy (in Target) of an array of Source the list of its bounds: one NODE_BOUND for each, with
'Origin = the bound in Source. Their values, and the array's size, are copied once worked out
'(CopyConstantValues).
Private Sub CopyBounds(Target As SourceUnit, Source As SourceUnit, ByVal Node As Long, ByVal Copy As Long)
  Dim Bound As Long
  Dim BoundCopy As Long
  Dim Last As Long

  Bound = Source.Nodes(Node).Bounds
  Do While (Bound <> 0)
    BoundCopy = AddNode(Target, NODE_BOUND, Target.Nodes(Copy).Token, 0)
    Target.Nodes(BoundCopy).Flags = TYPE_LONGLONG
    Target.Nodes(BoundCopy).Parent = Copy
    Target.Nodes(BoundCopy).Origin = Bound
    If (Last = 0) Then Target.Nodes(Copy).Bounds = BoundCopy Else Target.Nodes(Last).NextSibling = BoundCopy
    Last = BoundCopy
    Bound = Source.Nodes(Bound).NextSibling
  Loop
End Sub

'Returns what a procedure's name is followed by in the tables of names: nothing for a Sub, a Function or a
'Property Get, "=" for a Property Let and "=set" for a Property Set, so the three procedures of one property
'have names of their own and a read of the name finds its Get.
Private Function AccessorSuffix(ByVal Accessor As Long) As String
  If (Accessor = PROPERTY_LET) Then
    AccessorSuffix = "="
  ElseIf (Accessor = PROPERTY_SET) Then
    AccessorSuffix = "=set"
  End If
End Function

'Returns the key of a procedure (a NODE_SUB or NODE_FUNCTION) in the tables of names (AccessorSuffix).
Private Function ProcedureKey(Unit As SourceUnit, ByVal Node As Long) As String
  ProcedureKey = TokenFolded(Unit, Unit.Nodes(Node).Extra) & AccessorSuffix(Unit.Nodes(Node).Accessor)
End Function

'Tells whether a node declares data: a variable (Dim) or a constant.
Private Function IsDataDeclaration(Unit As SourceUnit, ByVal Node As Long) As Boolean
  IsDataDeclaration = ((Unit.Nodes(Node).Kind = NODE_DIM) Or (Unit.Nodes(Node).Kind = NODE_CONST))
End Function

'Returns the name token of a declaration: a variable's or constant's Token, a procedure's Extra.
Private Function DeclarationName(Unit As SourceUnit, ByVal Node As Long) As Long
  If IsDataDeclaration(Unit, Node) Then DeclarationName = Unit.Nodes(Node).Token Else DeclarationName = Unit.Nodes(Node).Extra
End Function

'Copies the values of the constants of the module Source, once worked out, to their copies in Target
'(CopyDeclarations), the bounds of its arrays and the layout of its Types (CopyTypes). Returns how many it
'copied. Without memory for a copy (a String constant has no fixed limit, T45 item 9), or on any other run-time error,
'records the error (CopyFault): EvaluateAllConstants finds it in Source or Target.
Private Function CopyConstantValues(Target As SourceUnit, Source As SourceUnit) As Long
  Dim Group As Long
  Dim Copy As Long
  Dim Bound As Long

  On Error GoTo Failed
  Group = FirstAddedNode(Target)
  Do While (Group <> 0)
    If (Target.Nodes(Group).Kind = NODE_FOREIGN) Then
      If (Target.Nodes(Group).Flags = Source.Index) Then
        Copy = Target.Nodes(Group).FirstChild
        Do While (Copy <> 0)
          If (Target.Nodes(Copy).Kind = NODE_CONST) Then
            If ((Len(Target.Nodes(Copy).Value) = 0) And (Len(Source.Nodes(Target.Nodes(Copy).Origin).Value) > 0)) Then
              Target.Nodes(Copy).Value = Source.Nodes(Target.Nodes(Copy).Origin).Value
              Target.Nodes(Copy).Flags = Source.Nodes(Target.Nodes(Copy).Origin).Flags
              Target.Nodes(Copy).Length = Source.Nodes(Target.Nodes(Copy).Origin).Length
              CopyConstantValues = (CopyConstantValues + 1)
            End If
          ElseIf (Target.Nodes(Copy).Kind = NODE_DIM) Then
            'An array: its bounds and size, once its module has worked them all out (Size is set then).
            If ((Target.Nodes(Copy).Bounds <> 0) And (Target.Nodes(Copy).Size = 0)) Then
              If (Source.Nodes(Target.Nodes(Copy).Origin).Size > 0) Then
                Bound = Target.Nodes(Copy).Bounds
                Do While (Bound <> 0)
                  Target.Nodes(Bound).Value = Source.Nodes(Target.Nodes(Bound).Origin).Value
                  Bound = Target.Nodes(Bound).NextSibling
                Loop
                Target.Nodes(Copy).Size = Source.Nodes(Target.Nodes(Copy).Origin).Size
                CopyConstantValues = (CopyConstantValues + 1)
              End If
            End If
          ElseIf (Target.Nodes(Copy).Kind = NODE_TYPE) Then
            'A Type: its layout, once its module has worked it out.
            If ((Target.Nodes(Copy).Size = 0) And (Source.Nodes(Target.Nodes(Copy).Origin).Size > 0)) Then
              CopyLayout Target, Source, Copy
              CopyConstantValues = (CopyConstantValues + 1)
            End If
          End If
          Copy = Target.Nodes(Copy).NextSibling
        Loop
      End If
    End If
    Group = Target.Nodes(Group).NextSibling
  Loop
  Exit Function

Failed:
  CopyFault Target, Source, Copy, Err.Number, Err.Description
End Function

'Records the run-time error (Number, Description) that stopped CopyConstantValues while it gave Copy (a node of Target:
'a constant, an array or a Type; 0 before the first) its value from Source: at the constant, array or Type in Source,
'or, before the first, in Target without a place.
Private Sub CopyFault(Target As SourceUnit, Source As SourceUnit, ByVal Copy As Long, ByVal Number As Long, ByVal Description As String)
  Dim Origin As Long
  Dim Token As Long
  Dim What As String

  If (Copy = 0) Then
    SetError Target, CaughtErrorText(Number, Description, "give the constants of module " & Source.ModuleName & " to module " & Target.ModuleName), 0, 0
    Exit Sub
  End If
  Origin = Target.Nodes(Copy).Origin
  Select Case Target.Nodes(Copy).Kind
    Case NODE_CONST
      Token = Source.Nodes(Origin).Token
      What = "the value of " & TokenText(Source, Token)
      If (Source.Nodes(Origin).Flags = TYPE_STRING) Then What = What & " (" & CStr(Len(Source.Nodes(Origin).Value) - 1) & " characters)"
    Case NODE_DIM
      Token = Source.Nodes(Origin).Token
      What = "the bounds of the array " & TokenText(Source, Token)
    Case Else
      'A Type: its name is its Extra.
      Token = Source.Nodes(Origin).Extra
      What = "the layout of the Type " & TokenText(Source, Token)
  End Select
  SetErrorAt Source, Token, CaughtErrorText(Number, Description, "give " & What & " to module " & Target.ModuleName)
End Sub

'Copies the layout of a Type of Source, worked out (LayoutType), to its copy in Target (CopyTypes): its size
'and alignment, and each member's offset, with an array's size and bounds.
Private Sub CopyLayout(Target As SourceUnit, Source As SourceUnit, ByVal Copy As Long)
  Dim Node As Long
  Dim Member As Long
  Dim Bound As Long

  Node = Target.Nodes(Copy).Origin
  Target.Nodes(Copy).Size = Source.Nodes(Node).Size
  Target.Nodes(Copy).Offset = Source.Nodes(Node).Offset
  Member = Target.Nodes(Copy).FirstChild
  Do While (Member <> 0)
    Target.Nodes(Member).Offset = Source.Nodes(Target.Nodes(Member).Origin).Offset
    Target.Nodes(Member).Size = Source.Nodes(Target.Nodes(Member).Origin).Size
    Bound = Target.Nodes(Member).Bounds
    If (Bound = DYNAMIC_BOUNDS) Then Bound = 0   'a dynamic array has no bounds to copy
    Do While (Bound <> 0)
      Target.Nodes(Bound).Value = Source.Nodes(Target.Nodes(Bound).Origin).Value
      Bound = Target.Nodes(Bound).NextSibling
    Loop
    Member = Target.Nodes(Member).NextSibling
  Loop
End Sub

'Returns a new name token in Target with the text and place of a token of Source.
Private Function CopyToken(Target As SourceUnit, Source As SourceUnit, ByVal Token As Long) As Long
  CopyToken = CopyNameToken(Target, Source, Token)
End Function

'Checks a unit's procedures, after CopyDeclarations has given it the other modules' names. Returns False
'after recording an error in the unit. The procedures and variables are known by name before any procedure
'is checked, so procedures may be written in any order.
Public Function CheckModule(Unit As SourceUnit) As Boolean
  Dim Scope As NameScope

  If ((Unit.Index >= 1) And (Unit.Index <= ScopesCount)) Then
    If Not CheckProcedures(Unit, Scopes(Unit.Index)) Then Exit Function
  Else
    BuildScope Unit, Scope
    If Not CheckProcedures(Unit, Scope) Then Exit Function
  End If
  If Not CheckWrittenByVal(Unit) Then Exit Function
  CheckModule = CheckTypeCharacters(Unit)
End Function

'Checks the type characters written on names (A%, F$; VB6), after the checks have found what each name stands
'for. On the program's own variable, constant, record member, Function or For counter it must be the character
'of its type (Dim A As Integer: A% fits, A& does not; VB6: Type-declaration character does not match declared
'data type); a declaration that took its type from one has marked it already (modParser: UseDefaultType).
'Elsewhere VB6 takes it and ignores it, and so does UBE (owner, 2026-12-10, for constants: "UBE should accept
'those too. But refuse double typing."; 2026-12-15: "UBE should accept those suffix-characters."): on a Sub
'(S%), a label (L&:), a keyword (Dim% A: the lexer drops it). On the built-in functions VB6 takes only some
'(CheckBuiltInTypeCharacter; the owner chose to refuse the others like VB6, 2026-12-17), and $ only on one that
'gives a String (Asc$ and Now$ are refused). Returns False after recording an error.
Private Function CheckTypeCharacters(Unit As SourceUnit) As Boolean
  Dim Node As Long
  Dim Token As Long
  Dim Found As Long
  Dim Has As Long
  Dim Wanted As Long
  Dim IsCompared As Boolean
  Dim OnBuiltIn As Boolean

  For Node = 1 To Unit.NodeCount
    Token = Unit.Nodes(Node).Token
    'A For's counter is its Extra (its Next's type character is on it too: modParser, ParseNext).
    If (Unit.Nodes(Node).Kind = NODE_LOOP) Then
      If (Unit.Nodes(Node).Flags = LOOP_FOR) Then Token = Unit.Nodes(Node).Extra
    End If
    If ((Token >= 1) And (Token <= Unit.TokenCount)) Then
      If (Unit.Tokens(Token).TypeCharacter > 0) Then
        'Has: the type it must be the character of; Wanted when it is taken without comparing. A node that
        'stands for nothing (Link 0) is no use of a name: a call statement (its NODE_CALL decides), the rest of
        'a name the checks rewrote (NODE_UNUSED); only a name or call of the language itself is held to $.
        Wanted = TypeCharacterType(Unit, Token)
        Has = Wanted
        IsCompared = False
        OnBuiltIn = False
        Select Case Unit.Nodes(Node).Kind
          Case NODE_STRING_FUNCTION, NODE_LEN, NODE_ARRAY_BOUND, NODE_VARPTR, NODE_STRPTR, NODE_PEEK, NODE_POKE, NODE_LOCK, NODE_ERR, NODE_WAS_ERROR, NODE_LAST_DLL_ERROR, NODE_LAST_ERROR
            'The compiler's own built-ins: those that give a String keep $ in their name (Mid$), so $ on one of
            'these is on one that gives a number (Asc$, InStrRev$; VB6: Type-declaration character does not match
            'declared data type).
            OnBuiltIn = True
            If (Wanted = TYPE_STRING) Then Has = TYPE_NONE
          Case NODE_LOOP
            Found = Unit.Nodes(Node).Link
            If ((Found > 0) And (Found <= Unit.NodeCount)) Then
              If IsOwnDeclaration(Unit, Found) Then
                Has = Unit.Nodes(Found).Flags
                IsCompared = True
              End If
            End If
          Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_ASSIGNMENT, NODE_SET, NODE_REDIM, NODE_ERASE, NODE_UNUSED, _
            NODE_ARRAY_SET, NODE_BYTES_SET, NODE_ARRAY_TAKE
            Found = Unit.Nodes(Node).Link
            If ((Found < 0) Or (Found > Unit.NodeCount)) Then Found = 0
            If (Found <> 0) Then
              Select Case Unit.Nodes(Found).Kind
                Case NODE_DIM, NODE_CONST, NODE_FUNCTION, NODE_SUB
                Case Else
                  Found = 0
              End Select
            End If
            If (Unit.Nodes(Node).Member <> 0) Then
              Has = ReferenceType(Unit, Node)
              IsCompared = True
            ElseIf (Found = 0) Then
              'One of the language's own procedures or names (Len%, Now$).
              OnBuiltIn = True
              If ((Wanted = TYPE_STRING) And ((Unit.Nodes(Node).Kind = NODE_NAME) Or (Unit.Nodes(Node).Kind = NODE_CALL))) Then Has = TYPE_NONE
            ElseIf (Unit.Nodes(Found).Kind = NODE_SUB) Then
              'A Sub (S%): VB6 ignores it.
            ElseIf IsOwnDeclaration(Unit, Found) Then
              Has = ReferenceType(Unit, Node)
              IsCompared = True
            Else
              OnBuiltIn = True
              If (Wanted = TYPE_STRING) Then
                'The library's: $ only on one that gives a String, not an array of them (Split$: VB6 has none).
                If ((ReferenceType(Unit, Node) <> TYPE_STRING) Or (ArrayCallValue(Unit, Node) <> 0)) Then Has = TYPE_NONE
              End If
            End If
        End Select
        If (Has <> Wanted) Then
          ReportTypeCharacter Unit, Token, Has
          Exit Function
        End If
        If (OnBuiltIn And (Wanted <> TYPE_STRING)) Then
          If Not CheckBuiltInTypeCharacter(Unit, Token) Then Exit Function
        End If
        'Marked only once compared with a declaration: another node of the same token is checked as well.
        If IsCompared Then ConfirmTypeCharacter Unit, Token
      End If
    End If
  Next Node
  CheckTypeCharacters = True
End Function

'Checks a type character other than $ on one of the built-in functions (Token, its name): VB6 takes any on those
'the language handles itself (Len@, CInt@), only the character of its declared type on the others (Asc%, Val#),
'none on those declared As Variant (Now, Day), and only $ on those whose name with $ is a function of its own
'(Mid: VB6 says Sub or Function not defined). Measured in VB6 on 2026-12-17 for 122 built-ins
'(BuiltInTypeCharacters); refused like VB6 (the owner, the same day). UBE's own built-ins (Peek, ChrA, CLngLng)
'take any, as before. Returns False after recording an error.
Private Function CheckBuiltInTypeCharacter(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Allowed As String
  Dim Written As String
  Dim Name As String

  Allowed = BuiltInTypeCharacters(TokenFolded(Unit, Token))
  Written = TypeCharacterText(TypeCharacterType(Unit, Token))
  Name = TokenText(Unit, Token)
  If ((Allowed = "*") Or (Allowed = "?")) Then
    CheckBuiltInTypeCharacter = True
  ElseIf (Allowed = "-") Then
    SetErrorAt Unit, Token, Name & " takes no type character other than $ (" & Name & "$) (VB6: Sub or Function not defined)."
  ElseIf (Len(Allowed) = 0) Then
    SetErrorAt Unit, Token, Name & " takes no type character (VB6: Type-declaration character does not match declared data type)."
  ElseIf (Allowed <> Written) Then
    SetErrorAt Unit, Token, Name & " takes only the type character " & Allowed & " (VB6: Type-declaration character does not match declared data type)."
  Else
    CheckBuiltInTypeCharacter = True
  End If
End Function

'Returns the type character other than $ that VB6 takes on one of its built-in functions (Name, folded), as
'measured on 2026-12-17: "*" for any, the character of its declared type ("%" for Asc), "" for none, "-" for
'only $, and "?" for a name that is no built-in function of VB6.
Private Function BuiltInTypeCharacters(ByVal Name As String) As String
  Select Case Name
    Case "abs", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cint", "clng", "csng", "cstr", "cvar", "cverr", "fix", "input", "instr", "instrb", _
      "int", "len", "lenb", "sgn", "strcomp", "string", "ubound", "lbound"
      BuiltInTypeCharacters = "*"
    Case "asc", "ascw", "doevents", "freefile"
      BuiltInTypeCharacters = "%"
    Case "atn", "cos", "exp", "log", "sin", "sqr", "tan", "val", "shell"
      BuiltInTypeCharacters = "#"
    Case "fileattr", "filelen", "instrrev", "loc", "lof", "rgb", "qbcolor", "strptr", "varptr", "objptr", "seek"
      BuiltInTypeCharacters = "&"
    Case "rnd", "timer"
      BuiltInTypeCharacters = "!"
    Case "array", "ascb", "cdec", "dateadd", "datediff", "datepart", "dateserial", "datevalue", "day", "dir", "eof", "filedatetime", "filter", _
      "formatcurrency", "formatdatetime", "formatnumber", "formatpercent", "hour", "iif", "isarray", "isdate", "isempty", "iserror", "isnull", _
      "isnumeric", "isobject", "join", "minute", "month", "monthname", "now", "replace", "round", "second", "split", "strreverse", "switch", _
      "choose", "timeserial", "timevalue", "typename", "vartype", "weekday", "weekdayname", "year", "partition"
      BuiltInTypeCharacters = ""
    Case "chr", "chrb", "chrw", "command", "curdir", "date", "environ", "error", "format", "hex", "lcase", "left", "leftb", "ltrim", "mid", "midb", _
      "oct", "right", "rightb", "rtrim", "space", "str", "strconv", "time", "trim", "ucase"
      BuiltInTypeCharacters = "-"
    Case Else
      BuiltInTypeCharacters = "?"
  End Select
End Function

'Tells whether a declaration (a Dim, constant or Function the checks found for a name) is the program's own:
'not the library's (in a library module, or copied from one: FirstLibrary) and not one of the language's
'constants (vbCrLf: under no node).
Private Function IsOwnDeclaration(Unit As SourceUnit, ByVal Found As Long) As Boolean
  Dim Node As Long

  If ((Unit.FirstLibrary > 0) And (Unit.Index >= Unit.FirstLibrary)) Then Exit Function
  Node = Found
  Do While (Node <> 0)
    If (Node = Unit.Root) Then
      IsOwnDeclaration = True
      Exit Function
    End If
    If (Unit.Nodes(Node).Kind = NODE_FOREIGN) Then
      IsOwnDeclaration = ((Unit.FirstLibrary <= 0) Or (Unit.Nodes(Node).Flags < Unit.FirstLibrary))
      Exit Function
    End If
    Node = Unit.Nodes(Node).Parent
  Loop
End Function
'Records the error for a type character on a name (Token) that does not fit: Has is the type of what the name
'stands for, or TYPE_NONE for one of the language's procedures that gives no String, under $.
Private Sub ReportTypeCharacter(Unit As SourceUnit, ByVal Token As Long, ByVal Has As Long)
  Dim Name As String
  Dim Wanted As Long
  Dim Text As String

  Name = TokenText(Unit, Token)
  Wanted = TypeCharacterType(Unit, Token)
  Select Case Has
    Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_LONG128, TYPE_LONGPTR, TYPE_BOOLEAN, TYPE_STRING, TYPE_SINGLE, TYPE_DOUBLE, TYPE_CURRENCY, TYPE_DATE
      Text = Name & " is " & TypeTitle(Has, True) & ", and " & TypeCharacterText(Wanted) & " is the type character of " & TypeTitle(Wanted, True) & "; write " & Name
      If (Len(TypeCharacterText(Has)) > 0) Then Text = Text & " or " & Name & TypeCharacterText(Has)
      Text = Text & " (VB6: Type-declaration character does not match declared data type)."
    Case TYPE_NONE
      Text = Name & " gives no String, so it takes no " & TypeCharacterText(Wanted) & "; write " & Name & " without it."
      If (Wanted = TYPE_STRING) Then
        Text = Text & " Of the built-in functions, these take $: Mid$, Left$, Right$, Chr$, ChrW$, ChrA$, String$, Hex$, Oct$, Str$, UCase$, LCase$, " & _
          "Trim$, LTrim$, RTrim$, Space$, StrReverse$, Replace$, Environ$, Command$, Format$, Error$, Date$ and Time$."
      End If
    Case Else
      Text = Name & " is not " & TypeTitle(Wanted, True) & ", so it takes no " & TypeCharacterText(Wanted) & "; write " & Name & _
        " (VB6: Type-declaration character does not match declared data type)."
  End Select
  SetErrorAt Unit, Token, Text
End Sub

'Checks each procedure of a unit (CheckModule) with the unit's Scope; a library procedure whose statements are
'not read yet waits until the program needs it (CheckLibraryBody). First the module's variables, constants and
'Enums do not have a function's name (CheckFunctionName). Returns False after recording an error.
Private Function CheckProcedures(Unit As SourceUnit, Scope As NameScope) As Boolean
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    Select Case Unit.Nodes(Node).Kind
      Case NODE_DIM, NODE_CONST, NODE_ENUM
        If Not CheckFunctionName(Unit, Scope, 0, Node) Then Exit Function
    End Select
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If IsProcedure(Unit, Node) Then
      If (Unit.Nodes(Node).Body = 0) Then
        If Not CheckProcedure(Unit, Scope, Node) Then Exit Function
      End If
      If Not CheckDeclareStrings(Unit, Node) Then Exit Function
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckProcedures = True
End Function

'Checks that UBE's library has what a Declare's Strings need (Procedure: any procedure; the owner's choices,
'2026-12-18): StringFromUnits for one that gives a String (the UTF-16 text at the address it gives is copied
'with it), StringTakeUnits for a ByRef String parameter (the text the DLL points the variable at is copied);
'modEmit: EmitCall. A ByVal String goes as the address of its UTF-16 characters (the owner's decision,
'2026-12-11). The library is there only once the procedures are checked, not when their types are read.
'Returns False after recording an error.
Private Function CheckDeclareStrings(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  Dim Node As Long
  Dim Token As Long

  CheckDeclareStrings = True
  If Not IsDeclareProcedure(Unit, Procedure) Then Exit Function
  If (Unit.Nodes(Procedure).Kind = NODE_FUNCTION) Then
    Node = Unit.Nodes(Procedure).Link
    If (Node <> 0) Then
      If (Unit.Nodes(Node).Flags = TYPE_STRING) Then
        If (FindLibraryProcedure(Unit, "strings", "stringfromunits") = 0) Then
          Token = Unit.Nodes(Node).Extra
          If (Token = 0) Then Token = Unit.Nodes(Procedure).Token
          SetErrorAt Unit, Token, "A Declare that gives a String needs StringFromUnits in the module Strings of UBE's library " & _
            "(std-lib\Strings.bas), and the library has none or an older one. Use the library that comes with this version of UBE."
          CheckDeclareStrings = False
          Exit Function
        End If
      End If
    End If
  End If
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then
      If Not CheckStringTaking(Unit, Node, Unit.Nodes(Node).Token) Then
        CheckDeclareStrings = False
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckDeclareStrings = CheckDeclareVariants(Unit, Procedure)
End Function

'Checks that UBE's library has what a Declare's Variants need (0.0.277; Procedure: a Declare): VariantFromDeclare
'for one that gives a Variant (a String the DLL gives in it is copied), VariantForDeclare for a ParamArray (a
'Currency or a Decimal given to it goes as a Double); modEmit: EmitCall. Returns False after recording an error.
Private Function CheckDeclareVariants(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  Dim Node As Long
  Dim Needed As String

  If (Unit.Nodes(Procedure).Kind = NODE_FUNCTION) Then
    Node = Unit.Nodes(Procedure).Link
    If (Node <> 0) Then
      If (Unit.Nodes(Node).Flags = TYPE_RECORD) Then
        If IsVariantRecord(Unit, Unit.Nodes(Node).Record) Then
          If (FindLibraryProcedure(Unit, "variants", "variantfromdeclare") = 0) Then Needed = "A Declare that gives a Variant needs VariantFromDeclare"
        End If
      End If
    End If
  End If
  Node = Unit.Nodes(Procedure).FirstChild
  Do While ((Node <> 0) And (Len(Needed) = 0))
    If IsParameter(Unit, Node) Then
      If (Unit.Nodes(Node).Length = PASSED_AS_ARGUMENTS) Then
        If (FindLibraryProcedure(Unit, "variants", "variantfordeclare") = 0) Then Needed = "A ParamArray in a Declare needs VariantForDeclare"
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If (Len(Needed) > 0) Then
    SetErrorAt Unit, Unit.Nodes(Procedure).Token, Needed & " in the module Variants of UBE's library (std-lib\Variants.bas), and the " & _
      "library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  CheckDeclareVariants = True
End Function

'Checks that UBE's library has StringTakeUnits when a parameter of a Declare (Parameter: its Dim, or the one an
'As Any argument gets) is a ByRef String, a Variant or a record with Strings: the text the DLL points one at is copied with
'it after the call (modEmit: EmitCall). Token is where a message goes. Returns False after recording an error.
Private Function CheckStringTaking(Unit As SourceUnit, ByVal Parameter As Long, ByVal Token As Long) As Boolean
  CheckStringTaking = True
  If (Unit.Nodes(Parameter).Flags = TYPE_STRING) Then
    If (Unit.Nodes(Parameter).Link <> PARAMETER_BYREF) Then Exit Function
  ElseIf (Unit.Nodes(Parameter).Flags = TYPE_RECORD) Then
    'A Variant's String is taken back with it too (0.0.288).
    If Not IsVariantRecord(Unit, Unit.Nodes(Parameter).Record) Then
      If Not RecordHasStrings(Unit, Unit.Nodes(Parameter).Record) Then Exit Function
    End If
  Else
    Exit Function
  End If
  If HasStringTaking(Unit) Then Exit Function
  SetErrorAt Unit, Token, "A ByRef String or a record with Strings in a Declare needs StringTakeUnits in the module Strings of UBE's library " & _
    "(std-lib\Strings.bas), and the library has none or an older one. Use the library that comes with this version of UBE."
  CheckStringTaking = False
End Function

'Tells whether UBE's library has the StringTakeUnits of this version (0.0.288: a Function that returns the new String).
Private Function HasStringTaking(Unit As SourceUnit) As Boolean
  Dim Found As Long

  Found = FindLibraryProcedure(Unit, "strings", "stringtakeunits")
  If (Found = 0) Then Exit Function
  HasStringTaking = (Unit.Nodes(Found).Kind = NODE_FUNCTION)
End Function

'Reads and checks the statements of a library procedure (Node, in Unit) that waited until the program needs
'it (modParser: ReadLibraryBody), when the IR first calls it (modEmit), with the unit's scope as CheckModule
'had it; nothing when they are read already. Returns False after recording an error in the unit.
Public Function CheckLibraryBody(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Scope As NameScope

  If (Unit.Nodes(Node).Body = 0) Then
    CheckLibraryBody = True
    Exit Function
  End If
  If Not ReadLibraryBody(Unit, Node) Then Exit Function
  If ((Unit.Index >= 1) And (Unit.Index <= ScopesCount)) Then
    CheckLibraryBody = CheckProcedure(Unit, Scopes(Unit.Index), Node)
  Else
    BuildScope Unit, Scope
    CheckLibraryBody = CheckProcedure(Unit, Scope, Node)
  End If
End Function

'Works out the values of the module constants of all units (Units(1 To Count)), after CopyDeclarations. A
'constant may use other modules' constants, so this goes in rounds: each unit works out what it can, in the
'order of its source (a constant that uses one without a value yet waits), then the values go to the other
'units' copies; again until all are known. The layout of Types and the sizes of arrays are worked out the
'same way. When a round works out and copies nothing new, the rest depend on themselves. Each step of a
'round writes only its own unit. Returns 0, or the unit where an error was recorded.
Public Function EvaluateAllConstants(Units() As SourceUnit, ByVal Count As Long) As Long
  Dim Index As Long
  Dim Other As Long
  Dim Waiting As Long
  Dim Copied As Long
  Dim Done As Long

  'Each unit's scope, kept for its Optional defaults and procedures (EvaluateDefaults, CheckModule): no names
  'are added after this.
  ReDim Scopes(1 To Count) As NameScope
  For Index = 1 To Count
    BuildScope Units(Index), Scopes(Index)
  Next Index
  ScopesCount = Count
  Do
    Waiting = 0
    Done = 0
    For Index = 1 To Count
      If Not EvaluateConstants(Units(Index), Scopes(Index), Waiting, Done) Then
        EvaluateAllConstants = Index
        Exit Function
      End If
    Next Index
    Copied = 0
    For Index = 1 To Count
      For Other = 1 To Count
        If (Other <> Index) Then Copied = (Copied + CopyConstantValues(Units(Index), Units(Other)))
        'A copy that failed (CopyFault): its error is at the constant in Other, or in Index.
        If HasError(Units(Other)) Then
          EvaluateAllConstants = Other
          Exit Function
        End If
        If HasError(Units(Index)) Then
          EvaluateAllConstants = Index
          Exit Function
        End If
      Next Other
    Next Index
    If (Waiting = 0) Then Exit Function
    If ((Copied = 0) And (Done = 0)) Then
      For Index = 1 To Count
        ReportCircularConstant Units(Index)
        If HasError(Units(Index)) Then
          EvaluateAllConstants = Index
          Exit Function
        End If
      Next Index
    End If
  Loop
End Function

'Works out the defaults of the Optional parameters of all units (Units(1 To Count)), after
'EvaluateAllConstants: each is a constant of its procedure's module, so it may use that module's constants,
'Private ones too, and the ones it sees of other modules, all known by now. Then each default goes to its
'copies in the other units (CopyDeclaration). Returns 0, or the unit where an error was recorded. Without memory (a
'String constant has no fixed limit, T45 item 9), or on any other run-time error, records the error: at the default
'being copied (in its own module), else at the default being worked out, else in the unit without a place.
Public Function EvaluateDefaults(Units() As SourceUnit, ByVal Count As Long) As Long
  Dim Scope As NameScope
  Dim Index As Long
  Dim Node As Long
  Dim Group As Long
  Dim Parameter As Long
  Dim DefaultValue As Long
  Dim Source As Long
  Dim Evaluated As Boolean
  Dim Copying As Boolean

  On Error GoTo Failed
  For Index = 1 To Count
    'The unit's scope from EvaluateAllConstants (Scopes), else one of its own.
    If (Index > ScopesCount) Then BuildScope Units(Index), Scope
    Node = Units(Index).Nodes(Units(Index).Root).FirstChild
    Do While (Node <> 0)
      If IsProcedure(Units(Index), Node) Then
        Parameter = NextParameter(Units(Index), Units(Index).Nodes(Node).FirstChild)
        Do While (Parameter <> 0)
          DefaultValue = Units(Index).Nodes(Parameter).Member
          If (DefaultValue <> 0) Then
            If (Len(Units(Index).Nodes(DefaultValue).Value) = 0) Then
              If (Index <= ScopesCount) Then
                Evaluated = EvaluateConstant(Units(Index), Scopes(Index), DefaultValue)
              Else
                Evaluated = EvaluateConstant(Units(Index), Scope, DefaultValue)
              End If
              If Not Evaluated Then
                EvaluateDefaults = Index
                Exit Function
              End If
              If (Len(Units(Index).Nodes(DefaultValue).Value) = 0) Then
                SetErrorAt Units(Index), Units(Index).Nodes(DefaultValue).Token, "The default of " & TokenText(Units(Index), Units(Index).Nodes(DefaultValue).Token) & _
                  " cannot be worked out."
                EvaluateDefaults = Index
                Exit Function
              End If
            End If
          End If
          Parameter = NextParameter(Units(Index), Units(Index).Nodes(Parameter).NextSibling)
        Loop
      End If
      Node = Units(Index).Nodes(Node).NextSibling
    Loop
  Next Index
  'The copies: under each NODE_FOREIGN (and NODE_CLASS), the procedures of the unit numbered by its Flags.
  DefaultValue = 0
  Copying = True
  For Index = 1 To Count
    Group = FirstAddedNode(Units(Index))
    Do While (Group <> 0)
      If ((Units(Index).Nodes(Group).Kind = NODE_FOREIGN) Or (Units(Index).Nodes(Group).Kind = NODE_CLASS)) Then
        Source = Units(Index).Nodes(Group).Flags
        Node = Units(Index).Nodes(Group).FirstChild
        Do While (Node <> 0)
          If IsProcedure(Units(Index), Node) Then
            Parameter = NextParameter(Units(Index), Units(Index).Nodes(Node).FirstChild)
            Do While (Parameter <> 0)
              DefaultValue = Units(Index).Nodes(Parameter).Member
              If (DefaultValue <> 0) Then
                Units(Index).Nodes(DefaultValue).Value = Units(Source).Nodes(Units(Index).Nodes(DefaultValue).Origin).Value
                Units(Index).Nodes(DefaultValue).Flags = Units(Source).Nodes(Units(Index).Nodes(DefaultValue).Origin).Flags
                Units(Index).Nodes(DefaultValue).Length = Units(Source).Nodes(Units(Index).Nodes(DefaultValue).Origin).Length
              End If
              Parameter = NextParameter(Units(Index), Units(Index).Nodes(Parameter).NextSibling)
            Loop
          End If
          Node = Units(Index).Nodes(Node).NextSibling
        Loop
      End If
      Group = Units(Index).Nodes(Group).NextSibling
    Loop
  Next Index
  Exit Function

Failed:
  EvaluateDefaults = DefaultsFault(Units, Count, Index, Source, DefaultValue, Copying, Err.Number, Err.Description)
End Function

'Records the run-time error (Number, Description) that stopped EvaluateDefaults and returns the unit it is in. Copying:
'it was giving the defaults to their copies, DefaultValue (0: none yet) a copy in Units(Index) of a default of
'Units(Source); else it was working out DefaultValue (0: none yet) of Units(Index).
Private Function DefaultsFault(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, ByVal Source As Long, ByVal DefaultValue As Long, _
  ByVal Copying As Boolean, ByVal Number As Long, ByVal Description As String) As Long
  Dim Node As Long
  Dim What As String

  If ((Index < 1) Or (Index > Count)) Then Index = 1
  If (DefaultValue = 0) Then
    SetError Units(Index), CaughtErrorText(Number, Description, "work out the defaults of the Optional parameters"), 0, 0
    DefaultsFault = Index
  ElseIf Copying Then
    Node = Units(Index).Nodes(DefaultValue).Origin
    What = "give the default of " & TokenText(Units(Source), Units(Source).Nodes(Node).Token)
    If (Units(Source).Nodes(Node).Flags = TYPE_STRING) Then What = What & " (" & CStr(Len(Units(Source).Nodes(Node).Value) - 1) & " characters)"
    SetErrorAt Units(Source), Units(Source).Nodes(Node).Token, CaughtErrorText(Number, Description, What & " to module " & Units(Index).ModuleName)
    DefaultsFault = Source
  Else
    SetErrorAt Units(Index), Units(Index).Nodes(DefaultValue).Token, CaughtErrorText(Number, Description, "work out the default of " & _
      TokenText(Units(Index), Units(Index).Nodes(DefaultValue).Token))
    DefaultsFault = Index
  End If
End Function

'Works out the values of a unit's module constants as far as it can, in the order of the source. A constant
'that waited before is tried again only once what it waited for has a value. Arrays get their sizes and
'Types their layout (LayoutType) the same way. Adds to Waiting how many still wait, and to Done how many got
'their value, size or layout now. Returns False after recording an error.
Private Function EvaluateConstants(Unit As SourceUnit, Scope As NameScope, ByRef Waiting As Long, ByRef Done As Long) As Boolean
  Dim Node As Long
  Dim Awaited As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_CONST) Then
      If (Len(Unit.Nodes(Node).Value) = 0) Then
        Awaited = Unit.Nodes(Node).Origin
        If (Awaited <> 0) Then
          If (Len(Unit.Nodes(Awaited).Value) > 0) Then Awaited = 0
        End If
        If (Awaited = 0) Then
          If Not EvaluateConstant(Unit, Scope, Node) Then Exit Function
        End If
        If (Len(Unit.Nodes(Node).Value) = 0) Then Waiting = (Waiting + 1) Else Done = (Done + 1)
      End If
    ElseIf (Unit.Nodes(Node).Kind = NODE_DIM) Then
      'An array's bounds are constants too (its Size is set once they are all known).
      If ((Unit.Nodes(Node).Bounds <> 0) And (Unit.Nodes(Node).Size = 0)) Then
        If Not EvaluateBounds(Unit, Scope, Node) Then Exit Function
        If (Unit.Nodes(Node).Size = 0) Then Waiting = (Waiting + 1) Else Done = (Done + 1)
      End If
    ElseIf (Unit.Nodes(Node).Kind = NODE_TYPE) Then
      If (Unit.Nodes(Node).Size = 0) Then
        If Not LayoutType(Unit, Scope, Node) Then Exit Function
        If (Unit.Nodes(Node).Size = 0) Then Waiting = (Waiting + 1) Else Done = (Done + 1)
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  EvaluateConstants = True
End Function

'Records why a unit's first constant without a value has none: it depends on itself through constants of
'other modules (EvaluateAllConstants found nothing more to work out).
Private Sub ReportCircularConstant(Unit As SourceUnit)
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_CONST) Then
      If (Len(Unit.Nodes(Node).Value) = 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "The value of " & TokenText(Unit, Unit.Nodes(Node).Token) & _
          " depends on itself through constants of other modules (VB6: Constant expression required)."
        Exit Sub
      End If
    ElseIf (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If ((Unit.Nodes(Node).Bounds <> 0) And (Unit.Nodes(Node).Size = 0)) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "The bounds of " & TokenText(Unit, Unit.Nodes(Node).Token) & _
          " depend on constants of other modules that depend on themselves (VB6: Constant expression required)."
        Exit Sub
      End If
    ElseIf (Unit.Nodes(Node).Kind = NODE_TYPE) Then
      If (Unit.Nodes(Node).Size = 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Extra, "The size of " & TokenText(Unit, Unit.Nodes(Node).Extra) & _
          " depends on constants of other modules that depend on themselves (VB6: Constant expression required)."
        Exit Sub
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Sub

'Fills the tables of the names a unit's statements can see (NameScope); Locals starts empty.
Private Sub BuildScope(Unit As SourceUnit, Scope As NameScope)
  Dim Node As Long

  NewNameTable Scope.Locals
  NewNameTable Scope.Procedures
  NewNameTable Scope.Module
  NewNameTable Scope.Foreign
  NewNameTable Scope.Ambiguous
  NewNameTable Scope.Hidden
  NewNameTable Scope.Modules
  NewNameTable Scope.Members
  NewNameTable Scope.HiddenMembers
  NewNameTable Scope.Fields
  NewNameTable Scope.Enums
  NewNameTable Scope.AmbiguousEnums
  NewNameTable Scope.Twins
  If (Len(Unit.ModuleName) > 0) Then AddName Scope.Modules, FoldName(Unit.ModuleName), Unit.Root
  'The objects of predeclared classes first: their names win over other modules' (FOREIGN_OBJECT).
  Node = FirstAddedNode(Unit)
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_FOREIGN) Then
      If (Unit.Nodes(Node).Link = FOREIGN_OBJECT) Then
        If Not IsBelowProgram(Unit, Node) Then AddForeignNames Unit, Scope, Node, False
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    Select Case Unit.Nodes(Node).Kind
      Case NODE_SUB, NODE_FUNCTION
        AddName Scope.Procedures, ProcedureKey(Unit, Node), Node
      Case NODE_DIM, NODE_CONST
        'Two Enums of the module may have a member of one name (CheckDim); alone it is ambiguous then (VB6).
        If (LookUp(Scope.Module, TokenFolded(Unit, Unit.Nodes(Node).Token)) <> 0) Then AddName Scope.Twins, TokenFolded(Unit, Unit.Nodes(Node).Token), Node
        AddName Scope.Module, TokenFolded(Unit, Unit.Nodes(Node).Token), Node
        If (Unit.Nodes(Node).Kind = NODE_CONST) Then
          If (Unit.Nodes(Node).Record <> 0) Then AddName Scope.Fields, MemberKey(Unit, Unit.Nodes(Node).Record, Unit.Nodes(Node).Token), Node
        End If
      Case NODE_ENUM
        AddName Scope.Enums, TokenFolded(Unit, Unit.Nodes(Node).Extra), Node
      Case NODE_TYPE
        AddFields Unit, Scope, Node
      Case NODE_FOREIGN
        If (Unit.Nodes(Node).Link <> FOREIGN_OBJECT) Then
          If Not IsBelowProgram(Unit, Node) Then AddForeignNames Unit, Scope, Node, False
        End If
    End Select
    Node = Unit.Nodes(Node).NextSibling
  Loop
  'The library's names, after all of the program's: a program's name always wins (LANGUAGE.md).
  Node = FirstAddedNode(Unit)
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_FOREIGN) Then
      If IsBelowProgram(Unit, Node) Then AddForeignNames Unit, Scope, Node, True
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Sub

'Tells whether a NODE_FOREIGN holds a module of the library seen from a module of the program: its names come
'only where the program has none of its own.
Private Function IsBelowProgram(Unit As SourceUnit, ByVal Group As Long) As Boolean
  If (Unit.FirstLibrary = 0) Then Exit Function
  IsBelowProgram = ((Unit.Index < Unit.FirstLibrary) And (Unit.Nodes(Group).Flags >= Unit.FirstLibrary))
End Function

'Adds to Scope the library's Private procedures that stand for VB6 names the library cannot declare (Group:
'the copies of a library module's Private names, seen from the program): Date (a keyword) is
'Dates.DateToday, Date$ Dates.DateTodayText and Time$ Dates.DateClockText (a String, where Time is a Date);
'and the procedures that set the clock, under the name with = after it (Date = X is DateSetToday, Time = X
'DateSetClock, Date$ = X DateSetTodayText, Time$ = X DateSetClockText; CheckClockSetting); Error(n) and
'Error$(n) are Strings.StringErrorOf (Error alone is Err.Description);
'Empty, where no Variant takes it directly, is Variants.VariantEmpty, and Null in an expression (IsNullAsVariant)
'Variants.VariantNull. No program can declare those names, so they clash with none; the procedures' own names stay
'unseen.
Private Sub AddLibraryAliases(Unit As SourceUnit, Scope As NameScope, ByVal Group As Long)
  Dim Copy As Long
  Dim Alias As String
  Dim ModuleFolded As String

  ModuleFolded = TokenFolded(Unit, Unit.Nodes(Group).Extra)
  If ((ModuleFolded <> "dates") And (ModuleFolded <> "strings") And (ModuleFolded <> "variants")) Then Exit Sub
  Copy = Unit.Nodes(Group).FirstChild
  Do While (Copy <> 0)
    Alias = ""
    Select Case TokenFolded(Unit, DeclarationName(Unit, Copy))
      Case "stringerrorof"
        Alias = "error"
      Case "datetoday"
        Alias = "date"
      Case "datetodaytext"
        Alias = "date$"
      Case "dateclocktext"
        Alias = "time$"
      Case "datesettoday"
        Alias = "date="
      Case "datesetclock"
        Alias = "time="
      Case "datesettodaytext"
        Alias = "date$="
      Case "datesetclocktext"
        Alias = "time$="
      Case "variantempty"
        'Empty where no Variant takes it directly (CheckVariantStore and the others take it as a plain 0).
        Alias = "empty"
      Case "variantnull"
        'Null in an expression (IsNullAsVariant), under a name no program can write: Null alone stays a plain 0
        'where a Variant takes it, and refused where VB6 can only fail.
        Alias = NULL_VALUE_ALIAS
    End Select
    If (Len(Alias) > 0) Then
      If IsProcedure(Unit, Copy) Then
        If (LookUp(Scope.Foreign, Alias) = 0) Then AddName Scope.Foreign, Alias, Copy
        If (Alias = "error") Then
          If (LookUp(Scope.Foreign, "error$") = 0) Then AddName Scope.Foreign, "error$", Copy
        End If
      End If
    End If
    Copy = Unit.Nodes(Copy).NextSibling
  Loop
End Sub

'Adds the names of another module's copies (a NODE_FOREIGN) to Scope. Below: the module is the library's and
'the unit the program's, so a name or module name the program already has is left out, the library's Private
'names are not mentioned, and no name of it is ambiguous with the program's.
Private Sub AddForeignNames(Unit As SourceUnit, Scope As NameScope, ByVal Group As Long, ByVal Below As Boolean)
  Dim Copy As Long
  Dim Folded As String
  Dim ModuleFolded As String
  Dim IsPrivate As Boolean

  ModuleFolded = TokenFolded(Unit, Unit.Nodes(Group).Extra)
  IsPrivate = (Unit.Nodes(Group).Link = FOREIGN_PRIVATE)
  If Below Then
    If IsPrivate Then
      AddLibraryAliases Unit, Scope, Group
      Exit Sub
    End If
    If (LookUp(Scope.Modules, ModuleFolded) <> 0) Then
      'A module of the program with that name wins; the library module's names are still found without it.
      ModuleFolded = ""
    Else
      AddName Scope.Modules, ModuleFolded, Group
    End If
  ElseIf Not IsPrivate Then
    AddName Scope.Modules, ModuleFolded, Group
  End If
  Copy = Unit.Nodes(Group).FirstChild
  Do While (Copy <> 0)
    Folded = TokenFolded(Unit, DeclarationName(Unit, Copy)) & AccessorSuffix(Unit.Nodes(Copy).Accessor)
    If (Unit.Nodes(Copy).Kind = NODE_CONST) Then
      'A member of an Enum is found with its Enum in front too (E.A).
      If (Unit.Nodes(Copy).Record <> 0) Then AddName Scope.Fields, MemberKey(Unit, Unit.Nodes(Copy).Record, Unit.Nodes(Copy).Token), Copy
    End If
    If (Unit.Nodes(Copy).Kind = NODE_TYPE) Then
      'Types have names of their own, apart from variables and procedures (VB6, measured 2026-12-09).
      AddFields Unit, Scope, Copy
    ElseIf (Unit.Nodes(Copy).Kind = NODE_ENUM) Then
      'So do Enums (VB6, measured 2026-12-10): the module's own come first, a program's before the library's.
      If Not IsPrivate Then
        If (LookUp(Scope.Enums, Folded) = 0) Then
          AddName Scope.Enums, Folded, Copy
        ElseIf Not Below Then
          If (Unit.Nodes(LookUp(Scope.Enums, Folded)).Parent <> Unit.Root) Then
            If (LookUp(Scope.AmbiguousEnums, Folded) = 0) Then AddName Scope.AmbiguousEnums, Folded, Copy
          End If
        End If
      End If
    ElseIf IsPrivate Then
      If (LookUp(Scope.Hidden, Folded) = 0) Then AddName Scope.Hidden, Folded, Copy
      AddName Scope.HiddenMembers, ModuleFolded & "." & Folded, Copy
    Else
      If (Len(ModuleFolded) > 0) Then AddName Scope.Members, ModuleFolded & "." & Folded, Copy
      If (LookUp(Scope.Foreign, Folded) = 0) Then
        If Not Below Then
          AddName Scope.Foreign, Folded, Copy
        ElseIf ((LookUp(Scope.Procedures, Folded) = 0) And (LookUp(Scope.Module, Folded) = 0)) Then
          AddName Scope.Foreign, Folded, Copy
        End If
      ElseIf Not Below Then
        If (Unit.Nodes(Unit.Nodes(LookUp(Scope.Foreign, Folded)).Parent).Link <> FOREIGN_OBJECT) Then
          If (LookUp(Scope.Ambiguous, Folded) = 0) Then AddName Scope.Ambiguous, Folded, Copy
        End If
      End If
    End If
    Copy = Unit.Nodes(Copy).NextSibling
  Loop
End Sub

'Adds the members of a record (a NODE_TYPE of the unit or a copy of one) to Scope.Fields.
Private Sub AddFields(Unit As SourceUnit, Scope As NameScope, ByVal TypeNode As Long)
  Dim Member As Long

  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    AddName Scope.Fields, MemberKey(Unit, TypeNode, Unit.Nodes(Member).Token), Member
    Member = Unit.Nodes(Member).NextSibling
  Loop
End Sub

'Returns the key of a member's name in a record for Scope.Fields.
Private Function MemberKey(Unit As SourceUnit, ByVal TypeNode As Long, ByVal Token As Long) As String
  MemberKey = CStr(TypeNode) & ":" & TokenFolded(Unit, Token)
End Function

'Checks the unit's own user-defined types in the order of the source, before any module's declarations (a
'variable or parameter may have the Type of another module): names of their own, and members with names of
'their own and known types (whole numbers, or a Type of this module declared above, as in VB6; another
'module's Types follow, ResolveForeignMembers). Their layout waits for the constant rounds (LayoutType), as
'the bounds of an array in a Type may use constants of other modules. Returns False after recording an error.
Public Function CheckTypes(Unit As SourceUnit) As Boolean
  Dim Types As NameTable
  Dim Members As NameTable
  Dim Node As Long
  Dim Member As Long
  Dim Found As Long
  Dim Folded As String

  NewNameTable Types
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_TYPE) Or (Unit.Nodes(Node).Kind = NODE_ENUM)) Then
      'Types and Enums share their names (VB6, measured 2026-12-10).
      Folded = TokenFolded(Unit, Unit.Nodes(Node).Extra)
      Found = LookUp(Types, Folded)
      If (Found <> 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Extra, TokenText(Unit, Unit.Nodes(Node).Extra) & " is already the name of the " & TypeKindTitle(Unit, Found) & " on line " & _
          CStr(Unit.Tokens(Unit.Nodes(Found).Extra).Line) & " (VB6: Ambiguous name detected)."
        Exit Function
      End If
    End If
    If (Unit.Nodes(Node).Kind = NODE_ENUM) Then
      AddName Types, Folded, Node
    ElseIf (Unit.Nodes(Node).Kind = NODE_TYPE) Then
      NewNameTable Members
      Member = Unit.Nodes(Node).FirstChild
      Do While (Member <> 0)
        Found = LookUp(Members, TokenFolded(Unit, Unit.Nodes(Member).Token))
        If (Found <> 0) Then
          SetErrorAt Unit, Unit.Nodes(Member).Token, TokenText(Unit, Unit.Nodes(Member).Token) & " is already a member of " & _
            TokenText(Unit, Unit.Nodes(Node).Extra) & ", on line " & CStr(Unit.Tokens(Unit.Nodes(Found).Token).Line) & " (VB6: Ambiguous name detected)."
          Exit Function
        End If
        AddName Members, TokenFolded(Unit, Unit.Nodes(Member).Token), Member
        If Not ResolveMemberType(Unit, Types, Node, Member) Then Exit Function
        Member = Unit.Nodes(Member).NextSibling
      Loop
      AddName Types, Folded, Node
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckTypes = True
End Function

'Returns Value rounded up to a multiple of Alignment (1, 2, 4 or 8).
Private Function RoundUp(ByVal Value As Long, ByVal Alignment As Long) As Long
  RoundUp = (((Value + Alignment) - 1) \ Alignment) * Alignment
End Function

'Lays out one of the unit's own Types (checked by CheckTypes) once the bounds of its arrays are known and the
'Types of its record members are laid out; until then its Size stays 0 (the constant rounds try again). The
'layout is as on 64-bit Windows: each member at a multiple of its own alignment (an array's is its
'element's), the record's alignment that of its largest member, its size a multiple of that. This size is also
'its Len (owner, 2026-12-20: "The 64-bit size"; VB6 adds its members' 32-bit sizes). Returns False after
'recording an error.
Private Function LayoutType(Unit As SourceUnit, Scope As NameScope, ByVal TypeNode As Long) As Boolean
  Dim Member As Long
  Dim Size As Long
  Dim Alignment As Long
  Dim Total As Long
  Dim Largest As Long

  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    If ((Unit.Nodes(Member).Bounds <> 0) And (Unit.Nodes(Member).Size = 0)) Then
      If Not EvaluateBounds(Unit, Scope, Member) Then Exit Function
      If (Unit.Nodes(Member).Size = 0) Then
        LayoutType = True
        Exit Function
      End If
    ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
      If (Unit.Nodes(Unit.Nodes(Member).Record).Size = 0) Then
        LayoutType = True
        Exit Function
      End If
    End If
    Member = Unit.Nodes(Member).NextSibling
  Loop
  Largest = 1
  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
      Size = Unit.Nodes(Unit.Nodes(Member).Record).Size
      Alignment = Unit.Nodes(Unit.Nodes(Member).Record).Offset
    Else
      Size = (TypeBits(Unit.Nodes(Member).Flags) \ 8)
      Alignment = Size
    End If
    If (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
      'A dynamic array: the address of its block.
      Size = 8
      Alignment = 8
    ElseIf (Unit.Nodes(Member).Bounds <> 0) Then
      'An array: its elements side by side (at most 2 GB, EvaluateBounds).
      Size = Unit.Nodes(Member).Size
    End If
    'Total never passes MAX_RECORD_SIZE, a multiple of 16, so rounding it up fits a Long, and so does the
    'record's own size at the end.
    Unit.Nodes(Member).Offset = RoundUp(Total, Alignment)
    If (Size > (MAX_RECORD_SIZE - Unit.Nodes(Member).Offset)) Then
      'VB6 stops at 64 KB, a 32-bit limit (owner, 2026-12-09); UBE at 2 GB, as for an array (EvaluateBounds).
      SetErrorAt Unit, Unit.Nodes(Member).Token, "With " & TokenText(Unit, Unit.Nodes(Member).Token) & ", " & TokenText(Unit, Unit.Nodes(TypeNode).Extra) & _
        " would have more than 2 GB; a record that large is not supported yet."
      Exit Function
    End If
    Total = (Unit.Nodes(Member).Offset + Size)
    If (Alignment > Largest) Then Largest = Alignment
    Member = Unit.Nodes(Member).NextSibling
  Loop
  Unit.Nodes(TypeNode).Offset = Largest
  Unit.Nodes(TypeNode).Size = RoundUp(Total, Largest)
  LayoutType = True
End Function

'Finds the type of a member of the Type TypeNode: a whole-number type, or a Type of this module declared
'above it (Types holds those); any other name (and Module2.TP) is marked FOREIGN_RECORD_PENDING, a Type of
'another module found once the Types are copied (ResolveForeignMembers). Returns False after recording an
'error.
Private Function ResolveMemberType(Unit As SourceUnit, Types As NameTable, ByVal TypeNode As Long, ByVal Member As Long) As Boolean
  Dim TypeToken As Long
  Dim Found As Long

  TypeToken = Unit.Nodes(Member).Extra
  If (Unit.Nodes(Member).Qualifier <> 0) Then
    If (StrComp(TokenFolded(Unit, Unit.Nodes(Member).Qualifier), FoldName(Unit.ModuleName), vbBinaryCompare) <> 0) Then
      'Module2.TP: a Type (or Enum) of another module, known once the Types are copied (ResolveForeignMembers).
      Unit.Nodes(Member).Flags = TYPE_RECORD
      Unit.Nodes(Member).Record = FOREIGN_RECORD_PENDING
      ResolveMemberType = True
      Exit Function
    End If
  End If
  If ((TypeFromName(TokenFolded(Unit, TypeToken)) <> TYPE_NONE) Or (Unit.Nodes(Member).MadeAtUse <> 0)) Then
    'As New takes only a class (ResolveType makes sure).
    ResolveMemberType = ResolveType(Unit, Member, TypeToken)
    Exit Function
  End If
  'An Enum of this module, also one declared below (VB6, measured 2026-12-10), or of another (copied before
  'the Types are checked, CopyEnums): a Long.
  Found = FindOwnType(Unit, TypeToken)
  If (Found = 0) Then
    If HasForeignEnum(Unit, TypeToken) Then
      Found = FindRecordType(Unit, 0, TypeToken)
      If (Found = 0) Then Exit Function
    End If
  End If
  If (Found <> 0) Then
    If (Unit.Nodes(Found).Kind = NODE_ENUM) Then
      Unit.Nodes(Member).Flags = TYPE_LONG
      ResolveMemberType = True
      Exit Function
    End If
  End If
  Found = LookUp(Types, TokenFolded(Unit, TypeToken))
  If (Found <> 0) Then
    Unit.Nodes(Member).Flags = TYPE_RECORD
    Unit.Nodes(Member).Record = Found
    ResolveMemberType = True
    Exit Function
  End If
  If TokenNameIs(Unit, TypeToken, TokenFolded(Unit, Unit.Nodes(TypeNode).Extra)) Then
    SetErrorAt Unit, TypeToken, "A Type cannot contain itself: " & TokenText(Unit, Unit.Nodes(TypeNode).Extra) & " would never end (VB6: Circular dependencies between modules)."
    Exit Function
  End If
  Found = FindOwnType(Unit, TypeToken)
  If (Found <> 0) Then
    SetErrorAt Unit, TypeToken, "The Type " & TokenText(Unit, TypeToken) & " is declared below " & TokenText(Unit, Unit.Nodes(TypeNode).Extra) & _
      "; a member can only have a Type declared above it (VB6: Forward reference to user-defined type)."
    Exit Function
  End If
  If ((Unit.Nodes(Member).Qualifier = 0) And TokenNameIs(Unit, TypeToken, "variant")) Then
    'A Variant: the library's record, known once the Types are copied (ResolveVariantMembers).
    Unit.Nodes(Member).Flags = TYPE_RECORD
    Unit.Nodes(Member).Record = VARIANT_RECORD_PENDING
    ResolveMemberType = True
    Exit Function
  End If
  If (TokenNameIs(Unit, TypeToken, "any") Or IsTypeNotSupportedYet(TokenFolded(Unit, TypeToken))) Then
    ResolveMemberType = ResolveType(Unit, Member, TypeToken)
    Exit Function
  End If
  'A class of the program (CopyClass came first), or Object: the member holds a reference to an object of it.
  If (Unit.Nodes(Member).Qualifier = 0) Then
    If ((FindClassNode(Unit, TypeToken) <> 0) Or TokenNameIs(Unit, TypeToken, "object")) Then
      ResolveMemberType = ResolveType(Unit, Member, TypeToken)
      Exit Function
    End If
  End If
  'The other modules' Types are not known yet here (CheckTypes comes before CopyTypes): a Public Type of
  'another module, found once they are copied (ResolveForeignMembers, which also tells when there is none).
  Unit.Nodes(Member).Flags = TYPE_RECORD
  Unit.Nodes(Member).Record = FOREIGN_RECORD_PENDING
  ResolveMemberType = True
End Function

'Returns the unit's own Type or Enum that a token names, or 0.
Private Function FindOwnType(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Node As Long

  If ((Unit.Index >= 1) And (Unit.Index <= CopyIndexCount)) Then
    FindOwnType = LookUp(TypeNames(Unit.Index), TypeNameKey(Unit.Root, TokenFolded(Unit, Token)))
    Exit Function
  End If
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_TYPE) Or (Unit.Nodes(Node).Kind = NODE_ENUM)) Then
      If (StrComp(TokenFolded(Unit, Unit.Nodes(Node).Extra), TokenFolded(Unit, Token), vbBinaryCompare) = 0) Then
        FindOwnType = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Returns the Type or Enum copy under a NODE_FOREIGN that a token names, or 0.
Private Function FindTypeIn(Unit As SourceUnit, ByVal Group As Long, ByVal Token As Long) As Long
  Dim Copy As Long

  If ((Unit.Index >= 1) And (Unit.Index <= CopyIndexCount)) Then
    FindTypeIn = LookUp(TypeNames(Unit.Index), TypeNameKey(Group, TokenFolded(Unit, Token)))
    Exit Function
  End If
  Copy = Unit.Nodes(Group).FirstChild
  Do While (Copy <> 0)
    If ((Unit.Nodes(Copy).Kind = NODE_TYPE) Or (Unit.Nodes(Copy).Kind = NODE_ENUM)) Then
      If (StrComp(TokenFolded(Unit, Unit.Nodes(Copy).Extra), TokenFolded(Unit, Token), vbBinaryCompare) = 0) Then
        FindTypeIn = Copy
        Exit Function
      End If
    End If
    Copy = Unit.Nodes(Copy).NextSibling
  Loop
End Function

'Returns "Type" or "Enum" for a NODE_TYPE or NODE_ENUM (or a copy), for messages.
Private Function TypeKindTitle(Unit As SourceUnit, ByVal Node As Long) As String
  If (Unit.Nodes(Node).Kind = NODE_ENUM) Then TypeKindTitle = "Enum" Else TypeKindTitle = "Type"
End Function

'Tells whether another module has an Enum (copied under a NODE_FOREIGN) that a token names.
Private Function HasForeignEnum(Unit As SourceUnit, ByVal Token As Long) As Boolean
  Dim Group As Long
  Dim Found As Long

  Group = FirstAddedNode(Unit)
  Do While (Group <> 0)
    If (Unit.Nodes(Group).Kind = NODE_FOREIGN) Then
      Found = FindTypeIn(Unit, Group, Token)
      If (Found <> 0) Then
        If (Unit.Nodes(Found).Kind = NODE_ENUM) Then
          HasForeignEnum = True
          Exit Function
        End If
      End If
    End If
    Group = Unit.Nodes(Group).NextSibling
  Loop
End Function

'Copies the Enums of the module Source into Target, before any Type is checked (CheckTypes), so Target's Types
'and declarations can use them as types: the Public ones under Target's NODE_FOREIGN for Source's Public
'declarations, the Private ones under the other (only to tell why Target cannot use them). A copy keeps the
'name (Token and Extra) and Link, and Origin = the Enum in Source; its members are copied with the
'declarations (CopyDeclarations).
Public Sub CopyEnums(Target As SourceUnit, Source As SourceUnit)
  Dim Node As Long
  Dim Copy As Long

  Node = Source.Nodes(Source.Root).FirstChild
  Do While (Node <> 0)
    If (Source.Nodes(Node).Kind = NODE_ENUM) Then
      Copy = AddNode(Target, NODE_ENUM, CopyToken(Target, Source, Source.Nodes(Node).Extra), ForeignGroup(Target, Source, (Source.Nodes(Node).Link <> VARIABLE_PUBLIC)))
      Target.Nodes(Copy).Extra = Target.Nodes(Copy).Token
      Target.Nodes(Copy).Link = Source.Nodes(Node).Link
      Target.Nodes(Copy).Origin = Node
      AddCopyIndex Target, Source.Index, Node, Copy
      AddTypeName Target, Target.Nodes(Copy).Parent, Copy
    End If
    Node = Source.Nodes(Node).NextSibling
  Loop
End Sub

'Returns the key of a Type or Enum in CopyIndex: the unit it is declared in and its node there.
Private Function CopyKey(ByVal Home As Long, ByVal HomeNode As Long) As String
  CopyKey = CStr(Home) & ":" & CStr(HomeNode)
End Function

'Notes in CopyIndex that Copy is Target's copy of the Type or Enum HomeNode of the unit Home.
Private Sub AddCopyIndex(Target As SourceUnit, ByVal Home As Long, ByVal HomeNode As Long, ByVal Copy As Long)
  If ((Target.Index < 1) Or (Target.Index > CopyIndexCount)) Then Exit Sub
  AddName CopyIndex(Target.Index), CopyKey(Home, HomeNode), Copy
End Sub

'Returns the key of a Type's or Enum's name in TypeNames: the root or NODE_FOREIGN it is under, and the name.
Private Function TypeNameKey(ByVal Group As Long, ByVal Folded As String) As String
  TypeNameKey = CStr(Group) & ":" & Folded
End Function

'Notes in TypeNames the Type or Enum Node of the unit (its own, or a copy) under Group, unless one of that name
'is there already.
Private Sub AddTypeName(Unit As SourceUnit, ByVal Group As Long, ByVal Node As Long)
  Dim Key As String

  If ((Unit.Index < 1) Or (Unit.Index > CopyIndexCount)) Then Exit Sub
  Key = TypeNameKey(Group, TokenFolded(Unit, Unit.Nodes(Node).Extra))
  If (LookUp(TypeNames(Unit.Index), Key) = 0) Then AddName TypeNames(Unit.Index), Key, Node
End Sub

'Returns Target's copy of the Enum EnumNode of the module Source (CopyEnums), or 0.
Private Function EnumCopyOf(Target As SourceUnit, Source As SourceUnit, ByVal EnumNode As Long) As Long
  Dim Group As Long
  Dim Copy As Long

  If ((Target.Index >= 1) And (Target.Index <= CopyIndexCount)) Then
    EnumCopyOf = LookUp(CopyIndex(Target.Index), CopyKey(Source.Index, EnumNode))
    Exit Function
  End If
  Group = FirstAddedNode(Target)
  Do While (Group <> 0)
    If (Target.Nodes(Group).Kind = NODE_FOREIGN) Then
      If (Target.Nodes(Group).Flags = Source.Index) Then
        Copy = Target.Nodes(Group).FirstChild
        Do While (Copy <> 0)
          If (Target.Nodes(Copy).Kind = NODE_ENUM) Then
            If (Target.Nodes(Copy).Origin = EnumNode) Then
              EnumCopyOf = Copy
              Exit Function
            End If
          End If
          Copy = Target.Nodes(Copy).NextSibling
        Loop
      End If
    End If
    Group = Target.Nodes(Group).NextSibling
  Loop
End Function

'Returns the Enum a token names where a statement can see it (the module's own, else a Public one of another
'module), or 0; records an error when two other modules have a Public Enum of that name.
Private Function FindEnum(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Folded As String
  Dim Other As Long

  Folded = TokenFolded(Unit, Token)
  Other = LookUp(Scope.AmbiguousEnums, Folded)
  If (Other <> 0) Then
    SetErrorAt Unit, Token, "Ambiguous name: " & TokenText(Unit, Token) & " is a Public Enum in " & ModuleOf(Unit, LookUp(Scope.Enums, Folded)) & _
      " and in " & ModuleOf(Unit, Other) & "; write the module's name in front (" & ModuleOf(Unit, Other) & "." & TokenText(Unit, Token) & ")."
    Exit Function
  End If
  FindEnum = LookUp(Scope.Enums, Folded)
End Function

'Returns the member of an Enum (EnumNode, the unit's own or a copy) that a token names, or 0 after recording
'that it has none (VB6: Method or data member not found).
Private Function FindEnumMember(Unit As SourceUnit, Scope As NameScope, ByVal EnumNode As Long, ByVal Token As Long) As Long
  FindEnumMember = LookUp(Scope.Fields, MemberKey(Unit, EnumNode, Token))
  If (FindEnumMember = 0) Then
    SetErrorAt Unit, Token, "The Enum " & TokenText(Unit, Unit.Nodes(EnumNode).Extra) & " has no member called " & TokenText(Unit, Token) & _
      " (VB6: Method or data member not found)."
  End If
End Function

'Tells whether a name before a dot (Token) that FindVariable found as Found means an Enum instead: Found is a
'constant (which has no members) and an Enum of that name can be seen. An ambiguous Enum is recorded.
Private Function IsEnumBeforeDot(Unit As SourceUnit, Scope As NameScope, ByVal Found As Long, ByVal Token As Long) As Boolean
  If (Unit.Nodes(Found).Kind <> NODE_CONST) Then Exit Function
  IsEnumBeforeDot = (FindEnum(Unit, Scope, Token) <> 0)
End Function

'Returns the Enum of a module (Group: the unit's root for its own, else the module's NODE_FOREIGN of Public
'declarations) that a token names, or 0.
Private Function FindModuleEnum(Unit As SourceUnit, ByVal Group As Long, ByVal Token As Long) As Long
  Dim Node As Long

  If (Group = Unit.Root) Then
    Node = FindOwnType(Unit, Token)
  Else
    Node = FindTypeIn(Unit, Group, Token)
  End If
  If (Node <> 0) Then
    If (Unit.Nodes(Node).Kind = NODE_ENUM) Then FindModuleEnum = Node
  End If
End Function

'Returns the record type a Variant is (LANGUAGE.md: Variant is library code): the Private Type VariantData of the
'library's module Variants, the unit's own in that module, else its copy (CopyTypes); 0 when there is none.
Public Function FindVariantRecord(Unit As SourceUnit) As Long
  Dim Group As Long
  Dim Node As Long

  If (Unit.FirstLibrary = 0) Then Exit Function
  If ((Unit.Index >= Unit.FirstLibrary) And (FoldName(Unit.ModuleName) = "variants")) Then
    Group = Unit.Root
  Else
    Group = FirstAddedNode(Unit)
    Do While (Group <> 0)
      If (Unit.Nodes(Group).Kind = NODE_FOREIGN) Then
        If ((Unit.Nodes(Group).Flags >= Unit.FirstLibrary) And (Unit.Nodes(Group).Link = FOREIGN_PRIVATE)) Then
          If TokenNameIs(Unit, Unit.Nodes(Group).Extra, "variants") Then Exit Do
        End If
      End If
      Group = Unit.Nodes(Group).NextSibling
    Loop
    If (Group = 0) Then Exit Function
  End If
  Node = Unit.Nodes(Group).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_TYPE) Then
      If TokenNameIs(Unit, Unit.Nodes(Node).Extra, "variantdata") Then
        FindVariantRecord = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Tells whether a record type (a NODE_TYPE or a copy) is the Variant (FindVariantRecord).
Public Function IsVariantRecord(Unit As SourceUnit, ByVal TypeNode As Long) As Boolean
  Dim VariantType As Long

  If (TypeNode = 0) Then Exit Function
  VariantType = FindVariantRecord(Unit)
  If (VariantType = 0) Then Exit Function
  IsVariantRecord = IsSameRecord(Unit, TypeNode, VariantType)
End Function

'Records that a Variant (Token) needs the library's module Variants.
Private Sub ReportNoVariant(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "A Variant needs the module Variants of UBE's library (with its Type VariantData), and the library has none or an " & _
    "older one."
End Sub

'Returns the user-defined type a Dim's type names (Token; Qualifier: the module's name written in front, or
'0): the unit's own Type, else the Public Type of exactly one other module. Returns 0 after recording why
'there is none.
Private Function FindRecordType(Unit As SourceUnit, ByVal Qualifier As Long, ByVal Token As Long) As Long
  Dim Group As Long
  Dim Found As Long
  Dim Other As Long
  Dim Pass As Long
  Dim Below As Boolean
  Dim IsProgramModule As Boolean

  If (Qualifier = 0) Then
    Found = FindOwnType(Unit, Token)
    If (Found <> 0) Then
      FindRecordType = Found
      Exit Function
    End If
  ElseIf (StrComp(TokenFolded(Unit, Qualifier), FoldName(Unit.ModuleName), vbBinaryCompare) = 0) Then
    Found = FindOwnType(Unit, Token)
    If (Found = 0) Then SetErrorAt Unit, Token, Unit.ModuleName & " has no Type called """ & TokenText(Unit, Token) & """."
    FindRecordType = Found
    Exit Function
  End If
  'The other modules of the program first; the library's only when they have no such Type (and, with a
  'module's name in front, when no module of the program has that name).
  For Pass = 1 To 2
    If ((Found <> 0) Or IsProgramModule) Then Exit For
    Group = FirstAddedNode(Unit)
    Do While (Group <> 0)
      Other = 0
      If (Unit.Nodes(Group).Kind = NODE_FOREIGN) Then
        Below = IsBelowProgram(Unit, Group)
        If (Below = (Pass = 2)) Then
          If (Below And (Unit.Nodes(Group).Link = FOREIGN_PRIVATE)) Then
            Other = 0
          ElseIf (Qualifier = 0) Then
            Other = FindTypeIn(Unit, Group, Token)
          ElseIf (StrComp(TokenFolded(Unit, Unit.Nodes(Group).Extra), TokenFolded(Unit, Qualifier), vbBinaryCompare) = 0) Then
            If Not Below Then IsProgramModule = True
            Other = FindTypeIn(Unit, Group, Token)
          End If
        End If
        If (Other <> 0) Then
          If (Unit.Nodes(Group).Link = FOREIGN_PRIVATE) Then
            If (Found = 0) Then
              SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Private " & TypeKindTitle(Unit, Other) & " of " & ModuleOf(Unit, Other) & _
                ": only that module can use it. Declare it Public there to use it here (VB6: User-defined type not defined)."
              Exit Function
            End If
          ElseIf (Found <> 0) Then
            SetErrorAt Unit, Token, "Ambiguous name: " & TokenText(Unit, Token) & " is a Public " & TypeKindTitle(Unit, Found) & " in " & ModuleOf(Unit, Found) & _
              " and in " & ModuleOf(Unit, Other) & "; write the module's name in front (" & ModuleOf(Unit, Found) & "." & TokenText(Unit, Token) & ")."
            Exit Function
          Else
            Found = Other
          End If
        End If
      End If
      Group = Unit.Nodes(Group).NextSibling
    Loop
  Next Pass
  If (Found = 0) Then
    If ReportVB6ClassNotSupportedYet(Unit, Qualifier, Token) Then
      'Recorded.
    ElseIf (Qualifier <> 0) Then
      SetErrorAt Unit, Token, "There is no Public Type """ & TokenText(Unit, Token) & """ in a module called " & TokenText(Unit, Qualifier) & "."
    ElseIf IsTypeNotSupportedYet(TokenFolded(Unit, Token)) Then
      SetErrorAt Unit, Token, "The type " & TokenText(Unit, Token) & " is not supported yet."
    Else
      SetErrorAt Unit, Token, "There is no type called """ & TokenText(Unit, Token) & """."
    End If
  End If
  FindRecordType = Found
End Function

'Copies the Types of the module Source into Target, after CheckTypes(Source): the Public ones under Target's
'NODE_FOREIGN for Source's Public declarations, the Private ones under the other (only to tell why Target
'cannot use them). Each copy keeps its members (with an array's bounds); a member's record is the copy of its
'Type, copied before it. The layout follows once worked out (CopyConstantValues).
Public Sub CopyTypes(Target As SourceUnit, Source As SourceUnit)
  Dim Node As Long
  Dim Group As Long
  Dim Copy As Long
  Dim Member As Long
  Dim MemberCopy As Long

  Node = Source.Nodes(Source.Root).FirstChild
  Do While (Node <> 0)
    If (Source.Nodes(Node).Kind = NODE_TYPE) Then
      Group = ForeignGroup(Target, Source, (Source.Nodes(Node).Link <> VARIABLE_PUBLIC))
      Copy = AddNode(Target, NODE_TYPE, CopyToken(Target, Source, Source.Nodes(Node).Extra), Group)
      Target.Nodes(Copy).Extra = Target.Nodes(Copy).Token
      Target.Nodes(Copy).Link = Source.Nodes(Node).Link
      Target.Nodes(Copy).Origin = Node
      AddCopyIndex Target, Source.Index, Node, Copy
      AddTypeName Target, Group, Copy
      Member = Source.Nodes(Node).FirstChild
      Do While (Member <> 0)
        MemberCopy = AddNode(Target, NODE_DIM, CopyToken(Target, Source, Source.Nodes(Member).Token), Copy)
        Target.Nodes(MemberCopy).Extra = CopyToken(Target, Source, Source.Nodes(Member).Extra)
        Target.Nodes(MemberCopy).Flags = Source.Nodes(Member).Flags
        Target.Nodes(MemberCopy).MadeAtUse = Source.Nodes(Member).MadeAtUse
        Target.Nodes(MemberCopy).Origin = Member
        If (Source.Nodes(Member).Flags = TYPE_OBJECT) Then
          'An object: Target's own NODE_CLASS of its class.
          Target.Nodes(MemberCopy).Record = ClassInTarget(Target, Source, Source.Nodes(Member).Record)
        ElseIf (Source.Nodes(Member).Flags <> TYPE_RECORD) Then
          'Not a record.
        ElseIf ((Source.Nodes(Member).Record = VARIANT_RECORD_PENDING) Or (Source.Nodes(Member).Record = FOREIGN_RECORD_PENDING)) Then
          'Known later: the Variant (ResolveVariantMembers), another module's Type (ResolveForeignCopies).
          Target.Nodes(MemberCopy).Record = Source.Nodes(Member).Record
        Else
          Target.Nodes(MemberCopy).Record = RecordInTarget(Target, Source, Source.Nodes(Member).Record)
        End If
        If (Source.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
          Target.Nodes(MemberCopy).Bounds = DYNAMIC_BOUNDS
        ElseIf (Source.Nodes(Member).Bounds > 0) Then
          CopyBounds Target, Source, Member, MemberCopy
        End If
        Member = Source.Nodes(Member).NextSibling
      Loop
    End If
    Node = Source.Nodes(Node).NextSibling
  Loop
End Sub

'Gives each Variant member of the unit's Types and of its copies of other modules' Types (CheckTypes marked
'them VARIANT_RECORD_PENDING) the unit's Variant record, after CopyTypes. Returns False after recording an
'error.
Public Function ResolveVariantMembers(Unit As SourceUnit) As Boolean
  Dim Group As Long
  Dim Node As Long
  Dim Member As Long
  Dim Record As Long

  Group = Unit.Root
  Do While (Group <> 0)
    If ((Group = Unit.Root) Or (Unit.Nodes(Group).Kind = NODE_FOREIGN)) Then
      Node = Unit.Nodes(Group).FirstChild
      Do While (Node <> 0)
        If (Unit.Nodes(Node).Kind = NODE_TYPE) Then
          Member = Unit.Nodes(Node).FirstChild
          Do While (Member <> 0)
            If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
              If (Unit.Nodes(Member).Record = VARIANT_RECORD_PENDING) Then
                If (Record = 0) Then Record = FindVariantRecord(Unit)
                If (Record = 0) Then
                  ReportNoVariant Unit, Unit.Nodes(Member).Extra
                  Exit Function
                End If
                Unit.Nodes(Member).Record = Record
              End If
            End If
            Member = Unit.Nodes(Member).NextSibling
          Loop
        End If
        Node = Unit.Nodes(Node).NextSibling
      Loop
    End If
    If (Group = Unit.Root) Then Group = FirstAddedNode(Unit) Else Group = Unit.Nodes(Group).NextSibling
  Loop
  ResolveVariantMembers = True
End Function

'Gives each member of the unit's own Types whose type is a Type (or Enum) of another module (ResolveMemberType
'marked it FOREIGN_RECORD_PENDING) that Type's copy in this unit, after CopyTypes: a Public one of the
'program's other modules, else of the library (FindRecordType, which also tells when there is none, when it
'is Private and when two modules have one). An Enum makes the member a Long. Returns False after recording an
'error.
Public Function ResolveForeignMembers(Unit As SourceUnit) As Boolean
  Dim Node As Long
  Dim Member As Long
  Dim Found As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_TYPE) Then
      Member = Unit.Nodes(Node).FirstChild
      Do While (Member <> 0)
        If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
          If (Unit.Nodes(Member).Record = FOREIGN_RECORD_PENDING) Then
            Found = FindRecordType(Unit, Unit.Nodes(Member).Qualifier, Unit.Nodes(Member).Extra)
            If (Found = 0) Then Exit Function
            If (Unit.Nodes(Found).Kind = NODE_ENUM) Then
              Unit.Nodes(Member).Flags = TYPE_LONG
              Unit.Nodes(Member).Record = 0
            Else
              Unit.Nodes(Member).Record = Found
            End If
          End If
        End If
        Member = Unit.Nodes(Member).NextSibling
      Loop
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  ResolveForeignMembers = True
End Function

'Gives the members of Target's copies of Source's Types that waited for another module's Type (CopyTypes kept
'FOREIGN_RECORD_PENDING) the type their origin got (ResolveForeignMembers): Target's own Type, or Target's
'copy of it.
Public Sub ResolveForeignCopies(Target As SourceUnit, Source As SourceUnit)
  Dim Group As Long
  Dim Copy As Long
  Dim Member As Long
  Dim Origin As Long

  Group = FirstAddedNode(Target)
  Do While (Group <> 0)
    If (Target.Nodes(Group).Kind = NODE_FOREIGN) Then
      If (Target.Nodes(Group).Flags = Source.Index) Then
        Copy = Target.Nodes(Group).FirstChild
        Do While (Copy <> 0)
          If (Target.Nodes(Copy).Kind = NODE_TYPE) Then
            Member = Target.Nodes(Copy).FirstChild
            Do While (Member <> 0)
              If (Target.Nodes(Member).Record = FOREIGN_RECORD_PENDING) Then
                Origin = Target.Nodes(Member).Origin
                Target.Nodes(Member).Flags = Source.Nodes(Origin).Flags
                If (Source.Nodes(Origin).Flags = TYPE_RECORD) Then
                  Target.Nodes(Member).Record = RecordInTarget(Target, Source, Source.Nodes(Origin).Record)
                Else
                  Target.Nodes(Member).Record = 0
                End If
              End If
              Member = Target.Nodes(Member).NextSibling
            Loop
          End If
          Copy = Target.Nodes(Copy).NextSibling
        Loop
      End If
    End If
    Group = Target.Nodes(Group).NextSibling
  Loop
End Sub

'Finds a record that would contain itself through the Types of other modules (inside one module a member can
'only have a Type declared above it, CheckTypes), after ResolveForeignMembers. Each Type of each unit is walked
'once (WalkRecord). Returns 0, or the unit where an error was recorded.
Public Function CheckRecordCycles(Units() As SourceUnit, ByVal Count As Long) As Long
  Dim Done As NameTable
  Dim PathHomes() As Long
  Dim PathNodes() As Long
  Dim Index As Long
  Dim Node As Long

  NewNameTable Done
  ReDim PathHomes(1 To 64) As Long
  ReDim PathNodes(1 To 64) As Long
  For Index = 1 To Count
    Node = Units(Index).Nodes(Units(Index).Root).FirstChild
    Do While (Node <> 0)
      If (Units(Index).Nodes(Node).Kind = NODE_TYPE) Then
        CheckRecordCycles = WalkRecord(Units, Index, Node, Done, PathHomes, PathNodes, 0)
        If (CheckRecordCycles <> 0) Then Exit Function
      End If
      Node = Units(Index).Nodes(Node).NextSibling
    Loop
  Next Index
End Function

'Walks the Type Node of Units(Home) and the Types of its record members, in their own modules, unless walked
'before (Done holds "<unit>:<node>" of those). PathHomes and PathNodes (1 To Depth) hold the Types that
'contain this one. Returns 0, or the unit where an error was recorded: a member whose Type is on that path.
Private Function WalkRecord(Units() As SourceUnit, ByVal Home As Long, ByVal Node As Long, Done As NameTable, PathHomes() As Long, PathNodes() As Long, _
    ByVal Depth As Long) As Long
  Dim Key As String
  Dim Member As Long
  Dim Record As Long
  Dim RecordHome As Long
  Dim Index As Long
  Dim Chain As String

  Key = CStr(Home) & ":" & CStr(Node)
  If (LookUp(Done, Key) <> 0) Then Exit Function
  Depth = (Depth + 1)
  If (Depth > UBound(PathHomes)) Then
    ReDim Preserve PathHomes(1 To (Depth * 2)) As Long
    ReDim Preserve PathNodes(1 To (Depth * 2)) As Long
  End If
  PathHomes(Depth) = Home
  PathNodes(Depth) = Node
  Member = Units(Home).Nodes(Node).FirstChild
  Do While (Member <> 0)
    If (Units(Home).Nodes(Member).Flags = TYPE_RECORD) Then
      Record = Units(Home).Nodes(Member).Record
      If (Record > 0) Then
        RecordHome = Home
        If (Units(Home).Nodes(Units(Home).Nodes(Record).Parent).Kind = NODE_FOREIGN) Then
          RecordHome = Units(Home).Nodes(Units(Home).Nodes(Record).Parent).Flags
          Record = Units(Home).Nodes(Record).Origin
        End If
        For Index = 1 To Depth
          If ((PathHomes(Index) = RecordHome) And (PathNodes(Index) = Record)) Then
            'Not a rule of UBE's own but VB6's: such a record would never end.
            Chain = RecordTitle(Units(RecordHome), Record)
            Do While (Index < Depth)
              Index = (Index + 1)
              Chain = Chain & " holds " & RecordTitle(Units(PathHomes(Index)), PathNodes(Index)) & ", which"
            Loop
            SetErrorAt Units(Home), Units(Home).Nodes(Member).Extra, "A Type cannot contain itself: " & Chain & " holds " & RecordTitle(Units(RecordHome), Record) & _
              " again, without end (VB6: Circular dependencies between modules)."
            WalkRecord = Home
            Exit Function
          End If
        Next Index
        WalkRecord = WalkRecord(Units, RecordHome, Record, Done, PathHomes, PathNodes, Depth)
        If (WalkRecord <> 0) Then Exit Function
      End If
    End If
    Member = Units(Home).Nodes(Member).NextSibling
  Loop
  AddName Done, Key, 1
End Function

'Returns "<module>.<name>" of a unit's own Type, for messages.
Private Function RecordTitle(Unit As SourceUnit, ByVal TypeNode As Long) As String
  RecordTitle = Unit.ModuleName & "." & TokenText(Unit, Unit.Nodes(TypeNode).Extra)
End Function

'Returns Target's NODE_FOREIGN for Source's Public (or, with IsPrivate, Private) declarations, made the first
'time it is needed.
Private Function ForeignGroup(Target As SourceUnit, Source As SourceUnit, ByVal IsPrivate As Boolean) As Long
  Dim Group As Long

  Group = FirstAddedNode(Target)
  Do While (Group <> 0)
    If (Target.Nodes(Group).Kind = NODE_FOREIGN) Then
      If ((Target.Nodes(Group).Flags = Source.Index) And ((Target.Nodes(Group).Link = FOREIGN_PRIVATE) = IsPrivate)) Then
        ForeignGroup = Group
        Exit Function
      End If
    End If
    Group = Target.Nodes(Group).NextSibling
  Loop
  Group = AddForeignGroup(Target, Source)
  If IsPrivate Then Target.Nodes(Group).Link = FOREIGN_PRIVATE
  ForeignGroup = Group
End Function

'Returns the node in Target for a user-defined type that Source knows as TypeNode (its own Type, or a copy
'of another module's): the Type itself when it is Target's own, else Target's copy of it.
Private Function RecordInTarget(Target As SourceUnit, Source As SourceUnit, ByVal TypeNode As Long) As Long
  Dim Home As Long
  Dim HomeNode As Long
  Dim Group As Long
  Dim Copy As Long

  If (Source.Nodes(Source.Nodes(TypeNode).Parent).Kind = NODE_FOREIGN) Then
    Home = Source.Nodes(Source.Nodes(TypeNode).Parent).Flags
    HomeNode = Source.Nodes(TypeNode).Origin
  Else
    Home = Source.Index
    HomeNode = TypeNode
  End If
  If (Home = Target.Index) Then
    RecordInTarget = HomeNode
    Exit Function
  End If
  If ((Target.Index >= 1) And (Target.Index <= CopyIndexCount)) Then
    RecordInTarget = LookUp(CopyIndex(Target.Index), CopyKey(Home, HomeNode))
    If (RecordInTarget <> 0) Then
      If (Target.Nodes(RecordInTarget).Kind <> NODE_TYPE) Then RecordInTarget = 0
    End If
    Exit Function
  End If
  Group = FirstAddedNode(Target)
  Do While (Group <> 0)
    If (Target.Nodes(Group).Kind = NODE_FOREIGN) Then
      If (Target.Nodes(Group).Flags = Home) Then
        Copy = Target.Nodes(Group).FirstChild
        Do While (Copy <> 0)
          If (Target.Nodes(Copy).Kind = NODE_TYPE) Then
            If (Target.Nodes(Copy).Origin = HomeNode) Then
              RecordInTarget = Copy
              Exit Function
            End If
          End If
          Copy = Target.Nodes(Copy).NextSibling
        Loop
      End If
    End If
    Group = Target.Nodes(Group).NextSibling
  Loop
End Function

'Tells whether two record types are the same Type (a Type and its copies are).
Private Function IsSameRecord(Unit As SourceUnit, ByVal TypeA As Long, ByVal TypeB As Long) As Boolean
  IsSameRecord = (HomeKey(Unit, TypeA) = HomeKey(Unit, TypeB))
End Function

'Returns "<unit>:<node>" for the module and node where a record type is declared.
Private Function HomeKey(Unit As SourceUnit, ByVal TypeNode As Long) As String
  If (Unit.Nodes(Unit.Nodes(TypeNode).Parent).Kind = NODE_FOREIGN) Then
    HomeKey = CStr(Unit.Nodes(Unit.Nodes(TypeNode).Parent).Flags) & ":" & CStr(Unit.Nodes(TypeNode).Origin)
  Else
    HomeKey = CStr(Unit.Index) & ":" & CStr(TypeNode)
  End If
End Function

'Finds what a name written with dots means (First to Last; the names are every second token): a variable
'(also <module>.<variable>) followed by members of records, or <module>.<name>. Returns the declaration the
'name starts from (a Dim, constant or procedure) with Member and Offset set when members follow it (Member:
'the last member's Dim, Offset: its place in the variable), or 0 after recording why there is nothing.
Private Function FindPath(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Last As Long, ByRef Member As Long, ByRef Offset As Long) As Long
  Dim Base As Long
  Dim Part As Long

  Member = 0
  Offset = 0
  If TokenIs(Unit, First, "me") Then
    If Unit.IsClass Then
      FindPath = FindOwnMember(Unit, Scope, First, Last)
    Else
      SetErrorAt Unit, First, "Me is the object a class's procedure runs for; a module has none (VB6: Invalid use of Me keyword)."
    End If
    Exit Function
  End If
  Base = FindVariable(Unit, Scope, First)
  If HasError(Unit) Then Exit Function
  If (Base <> 0) Then
    'A constant with an Enum's name: the Enum (FindQualified).
    If IsEnumBeforeDot(Unit, Scope, Base, First) Then Base = 0
    If HasError(Unit) Then Exit Function
  End If
  Part = (First + 2)
  If (Base <> 0) Then
    If (IsObjectDim(Unit, Base) Or IsLateVariant(Unit, Base)) Then
      'A member of the variable's object: Member is its copy under the class's NODE_CLASS (a late member for an
      'object As Object or a Variant's).
      Member = FindObjectMember(Unit, Base, First, Last)
      If (Member <> 0) Then FindPath = Base
      Exit Function
    End If
    If ((Unit.Nodes(Base).Kind <> NODE_DIM) Or (Unit.Nodes(Base).Flags <> TYPE_RECORD)) Then
      SetErrorAt Unit, First, TokenText(Unit, First) & " is a variable here, not a module or a record, so no name can follow it after a dot (VB6: Invalid qualifier)."
      Exit Function
    End If
  Else
    If (Part <> Last) Then
      If (LookUpProcedure(Unit, Scope, First) = 0) Then
        If HasError(Unit) Then Exit Function
        'A module's Enum and its member: Module2.E.A.
        If (FindEnum(Unit, Scope, First) = 0) Then
          If HasError(Unit) Then Exit Function
          If (LookUp(Scope.Modules, TokenFolded(Unit, First)) <> 0) Then
            Base = FindModuleEnum(Unit, LookUp(Scope.Modules, TokenFolded(Unit, First)), Part)
            If (Base <> 0) Then
              Base = FindEnumMember(Unit, Scope, Base, (Part + 2))
              If (Base = 0) Then Exit Function
              If ((Part + 2) <> Last) Then
                SetErrorAt Unit, (Part + 4), TokenText(Unit, (Part + 2)) & " is a member of an Enum, a whole number; it has no members."
                Exit Function
              End If
              FindPath = Base
              Exit Function
            End If
          End If
        End If
        If ((LookUp(Scope.Modules, TokenFolded(Unit, Part)) <> 0) And (LookUp(Scope.Modules, TokenFolded(Unit, First)) <> 0)) Then
          SetErrorAt Unit, (Part + 1), "Only one module's name can stand in front of a name (Module.Name)."
          Exit Function
        ElseIf (LookUp(Scope.Modules, TokenFolded(Unit, Part)) <> 0) Then
          SetErrorAt Unit, First, TokenText(Unit, First) & " is not this program's name: only the program's name (its project's Name=, else its " & _
            "file's name) and one module's name can stand in front of a name (RF.Module.Name), and the program's name only when the program " & _
            "uses it for nothing else (VB6: Variable not defined)."
          Exit Function
        End If
      End If
    End If
    Base = FindQualified(Unit, Scope, First, Part)
    If (Base = 0) Then Exit Function
    If (Part = Last) Then
      FindPath = Base
      Exit Function
    End If
    Part = (Part + 2)
  End If
  If (IsObjectDim(Unit, Base) Or IsLateVariant(Unit, Base)) Then
    'A member of the object a module's variable holds (Module1.Kept.Name).
    Member = FindObjectMember(Unit, Base, (Part - 2), Last)
    If (Member <> 0) Then FindPath = Base
    Exit Function
  End If
  If (Unit.Nodes(Base).Kind = NODE_DIM) Then
    If (Unit.Nodes(Base).Bounds <> 0) Then
      ReportArrayMembers Unit, (Part - 2), Base, Part
      Exit Function
    End If
  End If
  If Not WalkMembers(Unit, Scope, Base, Part, Last, Member, Offset) Then Exit Function
  FindPath = Base
End Function

'Finds the member of an object variable's class (Base, the variable written First) that the token after the
'dot names: its copy under the class's NODE_CLASS (CopyClassMembers), or for an object As Object or a Variant
'(Base) a late member read as a value (LateMember; a call or store finds its own after). Returns 0 after
'recording why there is none.
Private Function FindObjectMember(Unit As SourceUnit, ByVal Base As Long, ByVal First As Long, ByVal Last As Long) As Long
  Dim Part As Long
  Dim Found As Long
  Dim ClassNode As Long

  Part = (First + 2)
  If IsObjectDim(Unit, Base) Then ClassNode = MemberGroup(Unit, Unit.Nodes(Base).Record) Else ClassNode = LateGroup(Unit)
  Found = FindClassMember(Unit, ClassNode, Part)
  If (Found = 0) Then
    ReportNoClassMember Unit, ClassNode, Part
    Exit Function
  End If
  If (Part <> Last) Then
    'Objects in the middle were made steps (LowerChain): one of the names gives none, or is no member.
    If (MemberClass(Unit, Found) = 0) Then
      SetErrorAt Unit, (Part + 2), TokenText(Unit, Part) & " is no object, so no name can follow it after a dot " & _
        "(VB6: Invalid qualifier)."
    Else
      ReportPathRun Unit, MemberClass(Unit, Found), (Part + 2), Last
    End If
    Exit Function
  End If
  FindObjectMember = Found
End Function

'Records why the names Part to Last (every second token) after an object of the class ClassNode were not made steps
'(LowerChain): the first name that is no member of its object's class (VB6: Method or data member not found), or the
'first one before Last that gives no object (VB6: Invalid qualifier).
Private Sub ReportPathRun(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Part As Long, ByVal Last As Long)
  Dim Found As Long

  Do While (Part < Last)
    Found = FindClassMember(Unit, ClassNode, Part)
    If (Found = 0) Then
      ReportNoClassMember Unit, ClassNode, Part
      Exit Sub
    End If
    ClassNode = MemberClass(Unit, Found)
    If (ClassNode = 0) Then
      SetErrorAt Unit, (Part + 1), TokenText(Unit, Part) & " is no object, so no name can follow it after a dot (VB6: Invalid qualifier)."
      Exit Sub
    End If
    Part = (Part + 2)
  Loop
  'Every name before Last gives an object: the statement takes no names through more than one object here (For, ReDim).
  SetErrorAt Unit, Part, TokenText(Unit, Part) & " is reached through more than one object; that cannot be used here yet (not supported yet)."
End Sub

'Records that the class ClassNode (a NODE_CLASS) has no Public member that Token names.
'A property with only a Let or a Set (GH.W("a").M = 1, GH.Q2.M = 1) can only be stored into (VB6, measured 2026-12-21:
'Invalid use of property).
Private Sub ReportNoClassMember(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Token As Long)
  If IsLateGroup(Unit, ClassNode) Then
    SetErrorAt Unit, Token, TokenText(Unit, Unit.Nodes(ClassNode).Extra) & " has no Public member called " & TokenText(Unit, Token) & _
      " (VB6: Method or data member not found)."
  ElseIf (FindClassAccessor(Unit, ClassNode, Token, PROPERTY_LET) <> 0) Then
    ReportStoreOnlyProperty Unit, Token, PROPERTY_LET
  ElseIf (FindClassAccessor(Unit, ClassNode, Token, PROPERTY_SET) <> 0) Then
    ReportStoreOnlyProperty Unit, Token, PROPERTY_SET
  Else
    SetErrorAt Unit, Token, TokenText(Unit, Unit.Nodes(ClassNode).Extra) & " has no Public member called " & TokenText(Unit, Token) & _
      " (VB6: Method or data member not found)."
  End If
End Sub

'When the name Token (after Qualifier if not 0: Me or a module's name; LookUpStoreName) is a property with only a
'Property Let or only a Property Set, records that it can only be stored into (ReportStoreOnlyProperty; VB6, measured
'2026-12-21: Invalid use of property) and returns True.
Private Function ReportedStoreOnly(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long, ByVal Qualifier As Long) As Boolean
  Dim Found As Long

  If (LookUpStoreName(Unit, Scope, Token, Qualifier, "") <> 0) Then Exit Function
  Found = LookUpStoreName(Unit, Scope, Token, Qualifier, AccessorSuffix(PROPERTY_LET))
  If (Found <> 0) Then
    If (Unit.Nodes(Found).Accessor = PROPERTY_LET) Then
      ReportStoreOnlyProperty Unit, Token, PROPERTY_LET
      ReportedStoreOnly = True
      Exit Function
    End If
  End If
  Found = LookUpStoreName(Unit, Scope, Token, Qualifier, AccessorSuffix(PROPERTY_SET))
  If (Found <> 0) Then
    If (Unit.Nodes(Found).Accessor = PROPERTY_SET) Then
      ReportStoreOnlyProperty Unit, Token, PROPERTY_SET
      ReportedStoreOnly = True
    End If
  End If
End Function

'Records that a property with only a Property Let or only a Property Set (Accessor: the one it has; Token: its name) is
'used as something else than the store it takes (VB6: Invalid use of property).
Private Sub ReportStoreOnlyProperty(Unit As SourceUnit, ByVal Token As Long, ByVal Accessor As Long)
  Dim Name As String

  Name = TokenText(Unit, Token)
  If (Accessor = PROPERTY_LET) Then
    SetErrorAt Unit, Token, Name & " is a property with a Property Let and no Property Get: it can only be given a value, as " & Name & " = <value> " & _
      "(VB6: Invalid use of property)."
  Else
    SetErrorAt Unit, Token, Name & " is a property with a Property Set and no Property Get: it can only be given an object, as Set " & Name & " = <object> " & _
      "(VB6: Invalid use of property)."
  End If
End Sub

'Records why names after the object a call or an element gives (Node: a NODE_MEMBER with more than one name, its
'child checked, A(1).Nope.Name) were not made steps (LowerMemberRun): the first name that is no member of its
'object's class (VB6: Method or data member not found), or the first one that gives no object (VB6: Invalid
'qualifier).
Private Sub ReportMemberRun(Unit As SourceUnit, ByVal Node As Long)
  Dim ClassNode As Long

  ClassNode = ObjectClass(Unit, Unit.Nodes(Node).FirstChild)
  If (ClassNode <> 0) Then ClassNode = MemberGroup(Unit, ClassNode) Else ClassNode = LateGroup(Unit)
  ReportPathRun Unit, ClassNode, Unit.Nodes(Node).Token, Unit.Nodes(Node).Extra
End Sub

'Tells whether a token is Me in a class (Me.<name>, FindOwnMember).
Private Function IsMe(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If Not Unit.IsClass Then Exit Function
  IsMe = TokenIs(Unit, Token, "me")
End Function

'Records that a member of an object that is a procedure (Token: its name) is given a value: only a field or a
'property with a Let (or for Set, a Set) can be (ResolveStoreTarget).
Private Sub ReportMemberNoVariable(Unit As SourceUnit, ByVal Token As Long, ByVal Procedure As Long)
  If (Unit.Nodes(Procedure).Accessor = PROPERTY_GET) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a property without the procedure this store calls: a Property Let for " & TokenText(Unit, Token) & _
      " = <value>, a Property Set for Set " & TokenText(Unit, Token) & " = <object> (VB6: Can't assign to read-only property)."
  ElseIf (Unit.Nodes(Procedure).Kind = NODE_SUB) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Sub, not a field or a property; it cannot be given a value (VB6: Expected Function or variable)."
  Else
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a " & ProcedureKind(Unit, Procedure) & ", not a field or a property; it cannot be given a value."
  End If
End Sub

'Finds Me.<name> in a class: one of the class's own Public procedures or fields (VB6, measured 2026-12-12: Me
'reaches no Private member), whatever a local variable of that name hides. Returns its node, or 0 after
'recording why there is none.
Private Function FindOwnMember(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Last As Long) As Long
  Dim Part As Long
  Dim Found As Long

  Part = (First + 2)
  Found = LookUp(Scope.Module, TokenFolded(Unit, Part))
  If (Found <> 0) Then
    If (Unit.Nodes(Found).Kind <> NODE_DIM) Then
      Found = 0
    ElseIf (Unit.Nodes(Found).Link <> VARIABLE_PUBLIC) Then
      Found = 0
    End If
  End If
  If (Found = 0) Then
    Found = LookUp(Scope.Procedures, TokenFolded(Unit, Part))
    If (Found <> 0) Then
      If TokenIs(Unit, Unit.Nodes(Found).Token, "private") Then Found = 0
    End If
  End If
  If (Found = 0) Then
    If ReportedStoreOnly(Unit, Scope, Part, First) Then Exit Function
    SetErrorAt Unit, Part, Unit.ModuleName & " has no Public member called " & TokenText(Unit, Part) & "; Me reaches only those, as in VB6 " & _
      "(VB6: Method or data member not found)."
    Exit Function
  End If
  If (Part <> Last) Then
    'Objects in the middle were made steps (LowerChain): one of the names gives none, or is no member.
    If (MemberClass(Unit, Found) = 0) Then
      SetErrorAt Unit, (Part + 2), TokenText(Unit, Part) & " is no object, so no name can follow it after a dot (VB6: Invalid qualifier)."
    Else
      ReportPathRun Unit, MemberClass(Unit, Found), (Part + 2), Last
    End If
    Exit Function
  End If
  FindOwnMember = Found
End Function

'Records that members follow the name of an array (Token; Part: the member) instead of one of its elements
'(VB6: Invalid qualifier).
Private Sub ReportArrayMembers(Unit As SourceUnit, ByVal Token As Long, ByVal DimNode As Long, ByVal Part As Long)
  SetErrorAt Unit, Token, TokenText(Unit, Token) & " is an array; only its elements have members, as in " & _
    FirstElement(Unit, DimNode, Token) & "." & TokenText(Unit, Part) & " (VB6: Invalid qualifier)."
End Sub

'Follows the members Part to Last (every second token) from the declaration Base. Sets Member to the last
'one's Dim and Offset to its place in Base. Returns False after recording an error.
Private Function WalkMembers(Unit As SourceUnit, Scope As NameScope, ByVal Base As Long, ByVal Part As Long, ByVal Last As Long, ByRef Member As Long, ByRef Offset As Long) As Boolean
  Dim Current As Long
  Dim Found As Long

  Current = Base
  Do
    If (Unit.Nodes(Current).Kind <> NODE_DIM) Then
      SetErrorAt Unit, Part, TokenText(Unit, (Part - 2)) & " is not a record; it has no members (VB6: Invalid qualifier)."
      Exit Function
    End If
    If (Unit.Nodes(Current).Flags <> TYPE_RECORD) Then
      SetErrorAt Unit, Part, TokenText(Unit, (Part - 2)) & " is " & TypeTitle(Unit.Nodes(Current).Flags, True) & ", not a record; it has no members (VB6: Invalid qualifier)."
      Exit Function
    End If
    If IsLateVariant(Unit, Current) Then
      'A member of the object a Variant holds (R.V.Name; late binding): Offset stays the Variant's place. Only
      'the library's module Variants reads a Variant's own parts.
      Current = FindObjectMember(Unit, Current, (Part - 2), Last)
      If (Current = 0) Then Exit Function
      Exit Do
    End If
    Found = LookUp(Scope.Fields, MemberKey(Unit, Unit.Nodes(Current).Record, Part))
    If (Found = 0) Then
      SetErrorAt Unit, Part, TokenText(Unit, Unit.Nodes(Unit.Nodes(Current).Record).Extra) & " has no member called " & TokenText(Unit, Part) & _
        " (VB6: Method or data member not found)."
      Exit Function
    End If
    Offset = (Offset + Unit.Nodes(Found).Offset)
    Current = Found
    If (Part >= Last) Then Exit Do
    If (Unit.Nodes(Current).Bounds <> 0) Then
      ReportArrayMembers Unit, Part, Current, (Part + 2)
      Exit Function
    End If
    If (Unit.Nodes(Current).Flags = TYPE_OBJECT) Then
      'A member of the object the record holds (R.First.Name): Member is its copy under the class's NODE_CLASS,
      'Offset stays the object's place in the record.
      Current = FindObjectMember(Unit, Current, Part, Last)
      If (Current = 0) Then Exit Function
      Exit Do
    End If
    Part = (Part + 2)
  Loop
  Member = Current
  WalkMembers = True
End Function

'Checks an argument where a record is involved: a record parameter takes only a record of its own Type,
'written as a name alone, and gets the record itself (VB6: records are passed ByRef only); a record cannot be
'passed to a parameter of another type. Returns False after recording an error.
Private Function CheckRecordArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim Wanted As String

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  If (Unit.Nodes(Parameter).Flags <> TYPE_RECORD) Then
    ReportRecordValue Unit, FirstToken(Unit, Top), ReferenceRecord(Unit, Top)
    Exit Function
  End If
  If IsVariantRecord(Unit, Unit.Nodes(Parameter).Record) Then
    CheckRecordArgument = CheckVariantArgument(Unit, Argument, Procedure)
    Exit Function
  End If
  Wanted =TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & " is a record (" & _
    TokenText(Unit, Unit.Nodes(Unit.Nodes(Parameter).Record).Extra) & ")"
  If ((Unit.Nodes(Top).Kind <> NODE_NAME) And (Unit.Nodes(Top).Kind <> NODE_CALL) And (Unit.Nodes(Top).Kind <> NODE_MEMBER) And _
      (Unit.Nodes(Top).Kind <> NODE_INDEX)) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, "ByRef argument type mismatch: " & Wanted & "; only a record of that Type can be passed to it."
    Exit Function
  End If
  If (ReferenceType(Unit, Top) <> TYPE_RECORD) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, "ByRef argument type mismatch: " & Wanted & "; only a record of that Type can be passed to it."
    Exit Function
  End If
  If Not IsSameRecord(Unit, ReferenceRecord(Unit, Top), Unit.Nodes(Parameter).Record) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, "ByRef argument type mismatch: " & TokenText(Unit, Unit.Nodes(Argument).Token) & " is a record (" & _
      TokenText(Unit, Unit.Nodes(ReferenceRecord(Unit, Top)).Extra) & "), but " & Wanted & "."
    Exit Function
  End If
  'A variable's record is passed itself; a Function's record is passed as it is (the callee may change it).
  If (Unit.Nodes(Top).Kind = NODE_NAME) Then
    If (Unit.Nodes(Unit.Nodes(Top).Link).Kind = NODE_DIM) Then Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
  ElseIf IsElement(Unit, Top) Then
    Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
  End If
  CheckRecordArgument = True
End Function

'Checks an argument for a Variant parameter (VB6 takes any value there): a Variant variable or element for a
'ByRef parameter is passed itself (not a field of an object), a Function's Variant as it is; anything else gets a Variant of the call's
'own: a copy of a Variant (CONVERT_VARIANT_COPY; always for a ByVal parameter), or a number, Boolean or String
'stored into it (CONVERT_TO_VARIANT, its VarType in Length); such a variable for a ByRef parameter is passed
'itself (ARGUMENT_LINKED, IsLinkedArgument). An argument for a ParamArray is stored into its element of the
'array the call makes; for the program's own ParamArray a variable (a Variant too, IsLinkedVariant) is linked
'to its element, as for a ByRef parameter (VB6, measured 2026-12-15). An element of the procedure's own
'ParamArray is passed ByRef itself, with its link. A record of another Type is refused. Returns False after
'recording an error.
Private Function CheckVariantArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim Kind As Long

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  'A whole array, or the array a Function gives: a Variant of the call's own holds a copy of it, or that array;
  'an array variable passed itself to a ByRef parameter is the caller's array (ARGUMENT_LINKED, IsLinkedArray).
  Kind = VariantArrayKind(Unit, Top)
  If (Kind < 0) Then Exit Function
  If (Kind > 0) Then
    Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
    Unit.Nodes(Argument).Length = Kind
    If IsLinkedArray(Unit, Argument) Then Unit.Nodes(Argument).Flags = ARGUMENT_LINKED
    CheckVariantArgument = True
    Exit Function
  End If
  'An element of the array a Variant variable holds, passed itself to a ByRef parameter, is the element itself
  'while the array is locked (VB6, measured 2026-12-15): ARGUMENT_LINKED, its VarType known only when it runs.
  If (Unit.Nodes(Top).Kind = NODE_VARIANT_OPERATION) Then
    If (Unit.Nodes(Top).Extra = VARIANT_ITEM) Then
      If TakesLinks(Unit, Parameter) Then
        If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
          'Not one of an object's Variant field (X.V(1), Bounds): a field of an object is passed as a copy.
          If ((Unit.Nodes(Unit.Nodes(Top).Holder).Kind = NODE_DIM) And (Unit.Nodes(Top).Bounds = 0)) Then
            Unit.Nodes(Top).Extra = VARIANT_ITEM_LINK
            Unit.Nodes(Argument).Flags = ARGUMENT_LINKED
            Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
            Unit.Nodes(Argument).Length = LINKED_ITEM
            CheckVariantArgument = True
            Exit Function
          End If
        End If
      End If
    End If
  End If
  If (ReferenceType(Unit, Top) = TYPE_RECORD) Then
    If Not IsVariantRecord(Unit, ReferenceRecord(Unit, Top)) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "A record (" & TokenText(Unit, Unit.Nodes(ReferenceRecord(Unit, Top)).Extra) & _
        ") cannot be passed as a Variant (VB6: Only user-defined types defined in public object modules can be coerced to or from a variant)."
      Exit Function
    End If
    If IsLinkedVariant(Unit, Argument) Then
      'A Variant passed itself to a ParamArray: its element is a copy linked to it (VB6's VT_BYREF).
      Unit.Nodes(Argument).Flags = ARGUMENT_LINKED
      Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
      Unit.Nodes(Argument).Length = LINKED_VARIANT
    ElseIf ((Unit.Nodes(Parameter).Length = PASSED_AS_COPY) Or (Unit.Nodes(Parameter).Length = PASSED_AS_ARGUMENTS)) Then
      Unit.Nodes(Argument).Size = CONVERT_VARIANT_COPY
    ElseIf (FirstToken(Unit, Top) <> Unit.Nodes(Argument).Token) Then
      'In parentheses, (V): a copy of its value (VB6, measured 2026-12-14).
      Unit.Nodes(Argument).Size = CONVERT_VARIANT_COPY
    ElseIf IsParamArrayElement(Unit, Top) Then
      'Passed itself, to the library (which only reads it: IsMissing, VarType) or with its link to a procedure of
      'the program (VB6, measured 2026-12-15: a store there reaches the caller's variable; modEmit ArgumentLink).
      Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
    ElseIf IsClassMember(Unit, Unit.Nodes(Top).Member) Then
      'A field of an object (X.Value, A(1).Value) is passed as a copy, as a property is (VB6, measured 2026-12-12).
      Unit.Nodes(Argument).Size = CONVERT_VARIANT_COPY
    ElseIf (Unit.Nodes(Top).Kind = NODE_NAME) Then
      If (Unit.Nodes(Unit.Nodes(Top).Link).Kind = NODE_DIM) Then Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
    ElseIf IsElement(Unit, Top) Then
      Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
    End If
  Else
    Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
    If ((Unit.Nodes(Top).Kind = NODE_BOOLEAN) And (Unit.Nodes(Top).Extra <> 0)) Then
      'Null or Empty (CheckExpression).
      Unit.Nodes(Argument).Length = (Unit.Nodes(Top).Extra - 1)
    Else
      Unit.Nodes(Argument).Length = VariantKindOf(Unit, ExpressionFirst(Unit, Top), Top)
    End If
    Select Case Unit.Nodes(Argument).Length
      Case VARIANT_SINGLE, VARIANT_DOUBLE, VARIANT_CURRENCY, VARIANT_DATE
        Unit.Nodes(Top).Wanted = Unit.Nodes(Top).Numeric
    End Select
    If IsLinkedArgument(Unit, Argument) Then
      'The variable itself (its value is not read here: the library reads it into the call's Variant).
      Unit.Nodes(Argument).Flags = ARGUMENT_LINKED
      Unit.Nodes(Argument).Length = LinkedKind(ReferenceType(Unit, Top))
    End If
  End If
  CheckVariantArgument = True
End Function

'Tells whether an argument that is no Variant, for a Variant parameter, is a variable passed itself
'(ARGUMENT_LINKED; VB6, measured 2026-12-12): the parameter is ByRef (not ByVal) or a ParamArray, of one of
'the program's own procedures (not the library's, which only reads it, nor a Declare's), and the argument is
'only the name of a variable, an element of an array or a member of a record, of a type a Variant holds. A
'field of an object goes as a copy, as for a typed parameter (CheckByReference); so do a variable in
'parentheses and a Property Let's value (VB6).
Private Function IsLinkedArgument(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Top As Long
  Dim Variable As Long

  Top = Unit.Nodes(Argument).FirstChild
  If Not TakesLinks(Unit, Unit.Nodes(Argument).Link) Then Exit Function
  If (FirstToken(Unit, Top) <> Unit.Nodes(Argument).Token) Then Exit Function
  If IsElement(Unit, Top) Then
    If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
      If (Unit.Nodes(Top).Holder <> 0) Then Exit Function
      If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
    End If
  Else
    If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
    Variable = Unit.Nodes(Top).Link
    If (Unit.Nodes(Variable).Kind <> NODE_DIM) Then Exit Function
    If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
    If (Unit.Nodes(Top).Member <> 0) Then Variable = Unit.Nodes(Top).Member
    'A whole array is no value a Variant holds here.
    If (Unit.Nodes(Variable).Bounds <> 0) Then Exit Function
  End If
  Select Case ReferenceType(Unit, Top)
    Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_LONGPTR, TYPE_LONG128, TYPE_BOOLEAN, TYPE_SINGLE, TYPE_DOUBLE, TYPE_CURRENCY, TYPE_DATE, TYPE_STRING, TYPE_OBJECT
      IsLinkedArgument = True
  End Select
End Function

'Tells whether a Variant argument for a ParamArray of the program's own (IsLinkedParamArray) is a Variant passed
'itself (ARGUMENT_LINKED, Length LINKED_VARIANT; VB6, measured 2026-12-15): the name of a Variant variable or
'parameter, an element of a Variant array (of this procedure's ParamArray too) or a member of a record, not in
'parentheses and not a field of an object (a copy, as for a typed variable).
Private Function IsLinkedVariant(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Top As Long

  Top = Unit.Nodes(Argument).FirstChild
  If Not IsLinkedParamArray(Unit, Unit.Nodes(Argument).Link) Then Exit Function
  If (FirstToken(Unit, Top) <> Unit.Nodes(Argument).Token) Then Exit Function
  If IsElement(Unit, Top) Then
    If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
      If (Unit.Nodes(Top).Holder <> 0) Then Exit Function
      If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
    End If
  Else
    If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
    If (Unit.Nodes(Unit.Nodes(Top).Link).Kind <> NODE_DIM) Then Exit Function
    If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
  End If
  IsLinkedVariant = True
End Function

'Tells whether an argument that is a whole array, for a Variant parameter, is the array passed itself
'(ARGUMENT_LINKED, its VarType VARIANT_ARRAY plus the elements' in Length; VB6, measured 2026-12-14): the
'parameter takes a variable passed itself (IsLinkedParameter), and the argument is only the name of an array
'variable or of a record's array member (not in parentheses, not a Function's array, not a field of an object,
'not a ParamArray, which VB6 refuses there). The callee then works on the caller's array (modEmit:
'EmitLinkedArgument, VARIANT_BYREF).
Private Function IsLinkedArray(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Top As Long
  Dim Variable As Long

  Top = Unit.Nodes(Argument).FirstChild
  If Not TakesLinks(Unit, Unit.Nodes(Argument).Link) Then Exit Function
  If (FirstToken(Unit, Top) <> Unit.Nodes(Argument).Token) Then Exit Function
  If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
  Variable = Unit.Nodes(Top).Link
  If (Unit.Nodes(Variable).Kind <> NODE_DIM) Then Exit Function
  If IsParamArray(Unit, Variable) Then Exit Function
  If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
  If (Unit.Nodes(Top).Member <> 0) Then Variable = Unit.Nodes(Top).Member
  IsLinkedArray = (Unit.Nodes(Variable).Bounds <> 0)
End Function

'Tells whether a parameter (its Dim) takes a variable of a type passed itself (IsLinkedArgument): a ByRef
'Variant (not ByVal, not a ParamArray) of one of the program's own procedures. Such a parameter gets a link to
'the variable besides its Variant (modEmit: EmitLinkedStore); the library's procedures only read theirs, and a
'DLL's procedure (Declare) gets a Variant passed As Any as its address alone (CheckDeclareArgument).
Public Function IsLinkedParameter(Unit As SourceUnit, ByVal Parameter As Long) As Boolean
  If (Parameter = 0) Then Exit Function
  If (Unit.Nodes(Parameter).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Parameter).Link <> PARAMETER_BYREF) Then Exit Function
  If (Unit.Nodes(Parameter).Flags <> TYPE_RECORD) Then Exit Function
  If (Unit.Nodes(Parameter).Bounds <> 0) Then Exit Function
  If (Unit.Nodes(Parameter).Length <> 0) Then Exit Function
  If Not IsVariantRecord(Unit, Unit.Nodes(Parameter).Record) Then Exit Function
  If IsLibraryProcedure(Unit, Unit.Nodes(Parameter).Parent) Then Exit Function
  If IsDeclareProcedure(Unit, Unit.Nodes(Parameter).Parent) Then Exit Function
  IsLinkedParameter = True
End Function

'Tells whether a parameter (its Dim) is a ParamArray of one of the program's own procedures: its elements are
'the variables its caller passes themselves (VB6, measured 2026-12-15), each element with a link to its variable
'(modEmit: EmitLinkedArgument, ParamArrayPlace). The library's ParamArrays (Array) only read theirs, and a
'Declare's gives the DLL values (0.0.275).
Public Function IsLinkedParamArray(Unit As SourceUnit, ByVal Parameter As Long) As Boolean
  Dim Procedure As Long

  If (Parameter = 0) Then Exit Function
  If Not IsParamArray(Unit, Parameter) Then Exit Function
  Procedure = Unit.Nodes(Parameter).Parent
  If IsLibraryProcedure(Unit, Procedure) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) Then Exit Function
  End If
  IsLinkedParamArray = True
End Function

'Tells whether an argument for a parameter (its Dim) may be a variable passed itself: a ByRef Variant parameter
'of the program's own (IsLinkedParameter) or its ParamArray (IsLinkedParamArray).
Private Function TakesLinks(Unit As SourceUnit, ByVal Parameter As Long) As Boolean
  TakesLinks = (IsLinkedParameter(Unit, Parameter) Or IsLinkedParamArray(Unit, Parameter))
End Function

'Returns the VarType a Variant gets for a variable of a type (TypeCode) passed to it itself (IsLinkedArgument).
Private Function LinkedKind(ByVal TypeCode As Long) As Long
  Select Case TypeCode
    Case TYPE_STRING
      LinkedKind = VARIANT_STRING
    Case TYPE_OBJECT
      LinkedKind = VARIANT_OBJECT
    Case TYPE_SINGLE
      LinkedKind = VARIANT_SINGLE
    Case TYPE_DOUBLE
      LinkedKind = VARIANT_DOUBLE
    Case TYPE_CURRENCY
      LinkedKind = VARIANT_CURRENCY
    Case TYPE_DATE
      LinkedKind = VARIANT_DATE
    Case Else
      LinkedKind = VariantKindOfType(TypeCode)
  End Select
End Function

'Returns the first node of a checked expression whose top node is Top: its children come before it, the
'first child's first.
Private Function ExpressionFirst(Unit As SourceUnit, ByVal Top As Long) As Long
  Dim Node As Long

  Node = Top
  Do While (Unit.Nodes(Node).FirstChild <> 0)
    If (Unit.Nodes(Node).FirstChild >= Node) Then Exit Do
    Node = Unit.Nodes(Node).FirstChild
  Loop
  ExpressionFirst = Node
End Function

'Checks where an expression node whose value is a whole record stands (a name, a call of a Function that
'returns a record, or members after such a call): a record is no value, so it may only be a whole argument
'(CheckRecordArgument checks the parameter), the whole value stored into a record (Scope.RecordValue) or, as
'a whole array of records, into an array (Scope.ArrayValue), or followed by its members. Returns False after
'recording an error.
Private Function CheckRecordUse(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  CheckRecordUse = True
  If (ReferenceType(Unit, Node) <> TYPE_RECORD) Then Exit Function
  If ((Node = Scope.RecordValue) Or (Node = Scope.ArrayValue) Or IsWholeArgument(Unit, Node, Top)) Then Exit Function
  'The target of an assignment (T(1).A = X), checked by CheckElementAssignment; an array of records whose
  'element follows (T(1).A(2)).
  If (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
    If ((Unit.Nodes(Node).Flags = CALL_TARGET) Or (Unit.Nodes(Node).Index <> 0)) Then Exit Function
  End If
  If (Node < Top) Then
    'Members after it (Make(7).A), past the nodes reserved for them (ReserveChain).
    If (Unit.Nodes(NodeAfter(Unit, Node)).Kind = NODE_MEMBER) Then
      If (Unit.Nodes(NodeAfter(Unit, Node)).FirstChild = Node) Then Exit Function
    End If
  End If
  If IsVariantRecord(Unit, ReferenceRecord(Unit, Node)) Then
    'A Variant's value is read: as what the whole expression needs (Scope.VariantRead), or as its user (& or
    'a parameter) needs, worked out when that is checked (READ_VARIANT_PENDING).
    If ((Node = Top) And (Scope.VariantRead <> 0)) Then
      Unit.Nodes(Node).Length = Scope.VariantRead
    ElseIf (Node < Top) Then
      'Also in Len, which makes a Variant operation of it (Len of Null is Null, VB6).
      Unit.Nodes(Node).Length = READ_VARIANT_PENDING
    Else
      Unit.Nodes(Node).Length = READ_VARIANT_PENDING
    End If
    Exit Function
  End If
  If (Node < Top) Then
    If (Unit.Nodes(Node + 1).Kind = NODE_LEN) Then
      If (Unit.Nodes(Node + 1).FirstChild = Node) Then Exit Function
    End If
  End If
  'A call statement of the Function (MakeS 1000, Call MakeS(5), MakeR): it runs and its record is dropped
  '(VB6, measured 2026-12-18).
  If ((Node = Top) And (Unit.Nodes(Node).Flags = 1) And ((Unit.Nodes(Node).Kind = NODE_CALL) Or (Unit.Nodes(Node).Kind = NODE_NAME))) Then
    If (Unit.Nodes(Node).Link <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_FUNCTION) Then Exit Function
    End If
  End If
  If (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
    ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Node).FirstChild), ReferenceRecord(Unit, Node)
  Else
    ReportRecordValue Unit, FirstToken(Unit, Node), ReferenceRecord(Unit, Node)
  End If
  CheckRecordUse = False
End Function

'Checks where a call of a Function that returns an array (Node; ArrayCallValue) stands: the whole value of
'A = F() (Scope.ArrayValue), a call statement, whose value is given back unused, before an element of it
'(F()(2): a NODE_CALL whose Extra is the call comes after it), or alone as the first argument of LBound,
'UBound or Join, or as an argument for an array parameter (VB6, measured 2026-12-13). Returns False after
'recording an error.
Private Function CheckArrayCallUse(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim Value As Long
  Dim Name As String
  Dim After As Long

  CheckArrayCallUse = True
  If (Node = Scope.ArrayValue) Then Exit Function
  If ((Node = Top) And (Unit.Nodes(Node).Flags = 1)) Then Exit Function
  For After = (Node + 1) To Top
    If (Unit.Nodes(After).Kind = NODE_CALL) Then
      If (Unit.Nodes(After).Extra = Node) Then Exit Function
    End If
  Next After
  If IsArrayArgument(Unit, Scope, Node, Top) Then Exit Function
  If HasError(Unit) Then
    CheckArrayCallUse = False
    Exit Function
  End If
  Name = TokenText(Unit, Unit.Nodes(Node).Token)
  'Passed to a Variant parameter or a ParamArray: held in a Variant (CheckVariantArgument).
  If IsVariantParameterArgument(Unit, Scope, Node, Top) Then Exit Function
  If HasError(Unit) Then
    CheckArrayCallUse = False
    Exit Function
  End If
  If IsArrayParameterArgument(Unit, Scope, Node, Top) Then
    'VB6's Split gives a Variant that holds the array, which an array parameter does not take.
    If Not IsLibrarySplit(Unit, Unit.Nodes(Node).Link) Then Exit Function
    SetErrorAt Unit, FirstToken(Unit, Node), Name & " cannot be passed to an array parameter (VB6: Type mismatch: array or user-defined type expected); " & _
      "store its array in a dynamic array of Strings first, as in A = " & Name & "(...), and pass that."
    CheckArrayCallUse = False
    Exit Function
  End If
  If HasError(Unit) Then
    CheckArrayCallUse = False
    Exit Function
  End If
  Value = ArrayCallValue(Unit, Node)
  SetErrorAt Unit, FirstToken(Unit, Node), Name & " gives an array of " & ElementTitle(Unit, Value) & "; it can be stored only in a dynamic array of " & _
    ElementTitle(Unit, Value) & " or a Variant, as in A = " & Name & "() (VB6: Type mismatch)."
  CheckArrayCallUse = False
End Function

'Tells whether a procedure (Procedure: a NODE_SUB or NODE_FUNCTION, or 0) is the library's Split.
Private Function IsLibrarySplit(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If (Procedure = 0) Then Exit Function
  If Not TokenNameIs(Unit, Unit.Nodes(Procedure).Extra, "split") Then Exit Function
  IsLibrarySplit = (Procedure = FindLibraryProcedure(Unit, "strings", "split"))
End Function

'Checks the members after a call (Make(7).A.L): the Function returns a record that has them. Sets the
'node's Member and Offset. Returns False after recording an error.
Private Function CheckCallMembers(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim CallNode As Long
  Dim Value As Long
  Dim Member As Long
  Dim Offset As Long

  CallNode = Unit.Nodes(Node).FirstChild
  If (Unit.Nodes(CallNode).Kind = NODE_INDEX) Then
    'An array's element: the array's Dim has the type.
    Value = ArrayOf(Unit, CallNode)
    If (Unit.Nodes(Value).Flags <> TYPE_RECORD) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(CallNode).Token) & " is an array of " & TypeTitle(Unit.Nodes(Value).Flags, False) & _
        ", not of records; its elements have no members (VB6: Invalid qualifier)."
      Exit Function
    End If
  Else
    'A call of a Function: its Dim has the type. A built-in function (Left$, AscW) has no Link and gives no
    'record.
    Value = 0
    If (Unit.Nodes(CallNode).Kind = NODE_CALL) And (Unit.Nodes(CallNode).Link <> 0) Then Value = Unit.Nodes(Unit.Nodes(CallNode).Link).Link
  End If
  If (Value = 0) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(CallNode).Token) & " gives no record; it has no members."
    Exit Function
  End If
  If (Unit.Nodes(Value).Flags <> TYPE_RECORD) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(CallNode).Token) & " gives " & TypeTitle(Unit.Nodes(Value).Flags, True) & _
      ", not an object or a record, so no name can follow it after a dot (VB6: Invalid qualifier)."
    Exit Function
  End If
  If Not WalkMembers(Unit, Scope, Value, Unit.Nodes(Node).Token, Unit.Nodes(Node).Extra, Member, Offset) Then Exit Function
  If IsClassMember(Unit, Member) Then
    'A field of the object a record member holds (R(1).First.Name): Offset is the object's place in the record.
    If (Unit.Nodes(Member).Kind <> NODE_DIM) Then
      SetErrorAt Unit, Unit.Nodes(Node).Extra, "A procedure of an object in an element's or a Function's record (" & TokenText(Unit, Unit.Nodes(Node).Extra) & _
        ") cannot be called yet (not supported yet); store the object first (Set X = ...) and call X." & TokenText(Unit, Unit.Nodes(Node).Extra) & "."
      Exit Function
    End If
  End If
  Unit.Nodes(Node).Member = Member
  Unit.Nodes(Node).Offset = Offset
  CheckCallMembers = True
End Function

'Tells whether an expression node is a whole argument of a call: the expression of its NODE_ARGUMENT, which
'comes right after it (Top: the top node of the expression being checked).
Private Function IsWholeArgument(Unit As SourceUnit, ByVal Node As Long, ByVal Top As Long) As Boolean
  If (Node < Top) Then
    If (Unit.Nodes(Node + 1).Kind = NODE_ARGUMENT) Then IsWholeArgument = (Unit.Nodes(Node + 1).FirstChild = Node)
  End If
End Function

'Returns the first token of a name, also of one written with dots, and of members or an element after a call
'or an element (Make(7).L, T(1).V(2): the first token of Make or T).
Private Function FirstToken(Unit As SourceUnit, ByVal Node As Long) As Long
  Do
    If (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
      Node = Unit.Nodes(Node).FirstChild
    ElseIf (((Unit.Nodes(Node).Kind = NODE_CALL) Or (Unit.Nodes(Node).Kind = NODE_INDEX)) And (Unit.Nodes(Node).Extra <> 0)) Then
      Node = Unit.Nodes(Node).Extra
    Else
      Exit Do
    End If
  Loop
  If (Unit.Nodes(Node).Qualifier <> 0) Then FirstToken = Unit.Nodes(Node).Qualifier Else FirstToken = Unit.Nodes(Node).Token
End Function

'Returns the text of the first name of a reference that starts at Token: the name, or .<name> after a With's
'hidden name.
Private Function FirstName(Unit As SourceUnit, ByVal Token As Long) As String
  If (Unit.Tokens(Token).Length = 0) Then FirstName = ("." & TokenText(Unit, (Token + 2))) Else FirstName = TokenText(Unit, Token)
End Function

'Records that a Variant's value cannot be used where Token (the first token of its name, or the operator of a
'Variant operation) stands yet.
Private Sub ReportVariantValue(Unit As SourceUnit, ByVal Token As Long)
  If ((Unit.Tokens(Token).Kind <> TOKEN_NAME) Or TokenIs(Unit, Token, "not") Or TokenIs(Unit, Token, "and") Or _
    TokenIs(Unit, Token, "or") Or TokenIs(Unit, Token, "xor") Or TokenIs(Unit, Token, "eqv") Or TokenIs(Unit, Token, "imp") Or TokenIs(Unit, Token, "mod")) Then
    SetErrorAt Unit, Token, "This " & TokenText(Unit, Token) & " has a Variant, so it gives a Variant; using that here is not supported yet " & _
      "(so far it can be stored, passed, calculated with, compared, given to string functions and Select Case, and used as a condition)."
    Exit Sub
  End If
  SetErrorAt Unit, Token, FirstName(Unit, Token) & " is a Variant; using its value here is not supported yet (so far a Variant's value " & _
    "can be stored, passed, calculated with, compared, given to string functions and Select Case, and used as a condition)."
End Sub

'Records that a record cannot be used as a value where Token (the first token of its name) stands.
Private Sub ReportRecordValue(Unit As SourceUnit, ByVal Token As Long, ByVal TypeNode As Long)
  If IsVariantRecord(Unit, TypeNode) Then
    ReportVariantValue Unit, Token
    Exit Sub
  End If
  SetErrorAt Unit, Token, FirstName(Unit, Token) & " is a record (" & TokenText(Unit, Unit.Nodes(TypeNode).Extra) & _
    "); a record is no value: use its members (VB6: Type mismatch)."
End Sub

'Returns the copy of another module's Public name (a procedure or a variable) that a token names, or 0. A
'name that the module itself declares is never looked up here (its own names win). A name that two other
'modules make Public is ambiguous: that is recorded as an error and 0 returned.
Private Function FindForeign(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Folded As String
  Dim Other As Long

  Folded = TokenFolded(Unit, Token)
  Other = LookUp(Scope.Ambiguous, Folded)
  If (Other <> 0) Then
    SetErrorAt Unit, Token, "Ambiguous name: " & TokenText(Unit, Token) & " is Public in " & ModuleOf(Unit, LookUp(Scope.Foreign, Folded)) & _
      " and in " & ModuleOf(Unit, Other) & ", so this module cannot tell which one is meant (VB6: Ambiguous name detected)."
    Exit Function
  End If
  FindForeign = LookUp(Scope.Foreign, Folded)
End Function

'Returns the name of the module a copied declaration comes from.
Private Function ModuleOf(Unit As SourceUnit, ByVal Copy As Long) As String
  Dim Group As Long

  Group = Unit.Nodes(Copy).Parent
  ModuleOf = TokenText(Unit, Unit.Nodes(Group).Extra)
End Function

'Tells whether a name in brackets names no built-in: one with a keyword's text ([Date], [Not]) names only what the program
'declares (an Enum's member), and so does one of the built-in functions VB6 has under another name, those with a r
'form and Input, UBound and LBound ([Mid], [Left], [UBound]; External name not defined in VB6, measured for 122
'built-ins 2026-12-17: the other 92 work in brackets, [Len] and [CInt] too).
Private Function IsUnknownInBrackets(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If Not Unit.Tokens(Token).Bracketed Then Exit Function
  Select Case TokenFolded(Unit, Token)
    Case "len", "lenb"
    Case "chr", "chrb", "chrw", "command", "curdir", "date", "environ", "error", "format", "hex", "input", "lbound", "lcase", "left", _
         "leftb", "ltrim", "mid", "midb", "oct", "right", "rightb", "rtrim", "space", "str", "strconv", "string", "time", "trim", _
         "ubound", "ucase"
      IsUnknownInBrackets = True
    Case Else
      IsUnknownInBrackets = IsKeyword(TokenFolded(Unit, Token))
  End Select
End Function

'Returns the procedure a token names: one of the module's own, else a Public one of another module; 0 when
'there is none (nothing recorded) or the name is ambiguous (recorded). A name with the type character $ (only
'those IsDollarName in modLexer lets through) names the library's procedure of the name without it, as Str$
'is Str, unless the module has a procedure of that name itself.
Private Function LookUpProcedure(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Found As Long
  Dim Folded As String

  If IsUnknownInBrackets(Unit, Token) Then Exit Function
  Folded = TokenFolded(Unit, Token)
  Found = LookUp(Scope.Procedures, Folded)
  If (Found = 0) Then
    Found = FindForeign(Unit, Scope, Token)
    If (Found <> 0) Then
      If Not IsProcedure(Unit, Found) Then Found = 0
    End If
  End If
  If ((Found = 0) And (Right$(Folded, 1) = "$") And Not HasError(Unit)) Then
    Folded = Left$(Folded, (Len(Folded) - 1))
    If (LookUp(Scope.Procedures, Folded) = 0) Then
      Found = LookUp(Scope.Foreign, Folded)
      If (Found <> 0) Then
        If Not (IsProcedure(Unit, Found) And IsLibraryProcedure(Unit, Found)) Then Found = 0
      End If
    End If
  End If
  'A module of the program named like the library's procedure hides it, as it hides VB6's (Format in a module
  'named Format; HidingModule).
  If (Found <> 0) Then
    If IsLibraryProcedure(Unit, Found) Then
      If (HidingModule(Unit, Scope, Token) <> 0) Then Found = 0
    End If
  End If
  LookUpProcedure = Found
End Function

'Records why a name cannot be used when another module has it as Private, or when it is a module's name;
'returns True when it did.
Private Function ReportHidden(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Boolean
  Dim Found As Long

  Found = LookUp(Scope.Hidden, TokenFolded(Unit, Token))
  If (Found <> 0) Then
    ReportPrivateCopy Unit, Token, Found
    ReportHidden = True
  ElseIf (HidingModule(Unit, Scope, Token) <> 0) Then
    ReportHidingModule Unit, Token, HidingModule(Unit, Scope, Token)
    ReportHidden = True
  ElseIf (LookUp(Scope.Modules, TokenFolded(Unit, Token)) <> 0) Then
    If (IsVB6LibraryName(TokenFolded(Unit, Token)) Or (BuiltInConstantKind(TokenFolded(Unit, Token)) <> 0)) Then
      'One of the names VB6 compiles itself (IsNeverHiddenByModule) that UBE did not find otherwise.
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is the name of a module of the program here; give the module another name (VB6: Expected variable or procedure, not module)."
    Else
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a module; write " & TokenText(Unit, Token) & _
        ".<name> to use a name in it (VB6: Expected variable or procedure, not module)."
    End If
    ReportHidden = True
  End If
End Function

'Returns the module of the program that hides one of VB6's names a token writes (Left, Left$, Format, vbSunday),
'or 0. Where a program has a module of such a name, VB6 takes the name for the module and refuses it ("Expected
'variable or procedure, not module"; measured 2026-12-13 and 2026-12-16), with or without the type character $,
'except for the names it compiles itself (IsNeverHiddenByModule). A Sub or Function of the program's own of the
'name still wins (LookUpProcedure looks there first).
Private Function HidingModule(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Bare As String

  'The library's own modules see none of the program's.
  If (Unit.FirstLibrary > 0) Then
    If (Unit.Index >= Unit.FirstLibrary) Then Exit Function
  End If
  Bare = TokenFolded(Unit, Token)
  If (Right$(Bare, 1) = "$") Then Bare = Left$(Bare, (Len(Bare) - 1))
  If Not (IsVB6LibraryName(Bare) Or (BuiltInConstantKind(Bare) <> 0)) Then Exit Function
  If IsNeverHiddenByModule(Bare) Then Exit Function
  HidingModule = LookUp(Scope.Modules, Bare)
End Function

'Tells whether VB6 compiles a name (lower case, without $) itself, so that a module of that name does not hide it
'(measured 2026-12-16 for each of VB6's functions UBE has: Len("abc") works in a module named Len, and so do the
'others here; every other one is refused there).
Private Function IsNeverHiddenByModule(ByVal Bare As String) As Boolean
  Select Case Bare
    Case "len", "lenb", "lbound", "ubound", "instr", "instrb", "strcomp", "sgn", "abs", "fix", "int", "cstr", "cint", "clng", _
         "cdbl", "cbool", "cbyte", "ccur", "cdate", "csng", "cvar", "cverr", "close"
      IsNeverHiddenByModule = True
  End Select
End Function

'Records that a module of the program (Group; Unit.Root for this one) hides one of VB6's names (Token), saying
'where the module's name comes from and what to change.
Private Sub ReportHidingModule(Unit As SourceUnit, ByVal Token As Long, ByVal Group As Long)
  Dim Written As String
  Dim Change As String

  Written = TokenText(Unit, Token)
  If (Group = Unit.Root) Then
    Select Case Unit.ModuleNamedBy
      Case "file"
        Change = "This module is named " & Unit.ModuleName & " after its file, " & FileNameOfPath(Unit.Path) & " (it has no Attribute VB_Name), so it hides VB6's " & _
          Written & " here; rename the file, or give the module another name with Attribute VB_Name = ""..."" as its first line"
      Case "project"
        Change = "This module is named " & Unit.ModuleName & " by its Module= line in the project, so it hides VB6's " & Written & _
          " here; give it another name there"
      Case Else
        Change = "This module is named " & Unit.ModuleName & " by its Attribute VB_Name, so it hides VB6's " & Written & _
          " here; give it another name there"
    End Select
  Else
    Change = "The program's module " & TokenText(Unit, Unit.Nodes(Group).Extra) & " hides VB6's " & Written & _
      " here; give that module another name (in its Attribute VB_Name, or in the project's Module= line when it has none)"
  End If
  SetErrorAt Unit, Token, Change & " (VB6: Expected variable or procedure, not module)."
End Sub

'Returns a path's last part: the file's name with its extension.
Private Function FileNameOfPath(ByVal Path As String) As String
  Dim Index As Long

  For Index = Len(Path) To 1 Step -1
    If ((Mid$(Path, Index, 1) = "\") Or (Mid$(Path, Index, 1) = "/")) Then Exit For
  Next Index
  FileNameOfPath = Mid$(Path, (Index + 1))
End Function

'Records that a token names a Private declaration of another module (Copy is its copy).
Private Sub ReportPrivateCopy(Unit As SourceUnit, ByVal Token As Long, ByVal Copy As Long)
  If (Unit.Nodes(Copy).Kind = NODE_DIM) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Private variable of " & ModuleOf(Unit, Copy) & _
      " (declared with Dim or Private): only that module can use it. Declare it Public there to use it here."
  ElseIf ((Unit.Nodes(Copy).Kind = NODE_CONST) And (Unit.Nodes(Copy).Record <> 0)) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a member of the Private Enum " & TokenText(Unit, Unit.Nodes(Unit.Nodes(Copy).Record).Extra) & " of " & _
      ModuleOf(Unit, Copy) & ": only that module can use it. Make the Enum Public there to use it here (VB6: Variable not defined)."
  ElseIf (Unit.Nodes(Copy).Kind = NODE_CONST) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Private constant of " & ModuleOf(Unit, Copy) & _
      " (declared with Const or Private Const): only that module can use it. Declare it Public Const there to use it here."
  Else
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Private " & ProcedureKind(Unit, Copy) & " of " & ModuleOf(Unit, Copy) & _
      ": only that module can call it. Make it Public there to call it from here."
  End If
End Sub

'Returns what <Qualifier>.<Token> names: a module variable or procedure of the module the qualifier names
'(its own module: Private ones too, never a procedure's local; another module: its Public ones). As in VB6
'(measured 2026-12-08), a variable or procedure with the module's name hides the module. Returns 0 after
'recording why there is nothing.
Private Function FindQualified(Unit As SourceUnit, Scope As NameScope, ByVal Qualifier As Long, ByVal Token As Long) As Long
  Dim Found As Long
  Dim Group As Long
  Dim Key As String

  Found = FindVariable(Unit, Scope, Qualifier)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    If Not IsEnumBeforeDot(Unit, Scope, Found, Qualifier) Then
      If Not HasError(Unit) Then SetErrorAt Unit, Qualifier, TokenText(Unit, Qualifier) & " is a variable here, not a module, so no name can follow it after a dot (VB6: Invalid qualifier)."
      Exit Function
    End If
  End If
  'An Enum's member: E.A. The Enum wins over a constant (which has no members; VB6, measured 2026-12-10: E.E
  'is the member E of the Enum E) and over a procedure (a program's Enum Color over the library's Color).
  Found = FindEnum(Unit, Scope, Qualifier)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    FindQualified = FindEnumMember(Unit, Scope, Found, Token)
    Exit Function
  End If
  Found = LookUpProcedure(Unit, Scope, Qualifier)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    If IsObjectFunction(Unit, Found) Then
      'Make.Name reads the object Make gives (LowerChain); it comes here only when a name after it is wrong.
      Group = ObjectGroupOf(Unit, Unit.Nodes(Found).Link)
      If (FindClassMember(Unit, Group, Token) = 0) Then
        ReportNoClassMember Unit, Group, Token
      ElseIf SymbolIs(Unit, (Token + 1), ".") Then
        SetErrorAt Unit, (Token + 1), TokenText(Unit, Token) & " is no object, so no name can follow it after a dot " & _
          "(VB6: Invalid qualifier)."
      Else
        SetErrorAt Unit, Qualifier, TokenText(Unit, Qualifier) & " is a Function that gives an object; a member after it without the call's " & _
          "parentheses is not supported yet here: write " & TokenText(Unit, Qualifier) & "()." & TokenText(Unit, Token) & ", or store the object " & _
          "first (Set X = " & TokenText(Unit, Qualifier) & "())."
      End If
      Exit Function
    End If
    SetErrorAt Unit, Qualifier, TokenText(Unit, Qualifier) & " is a " & ProcedureKind(Unit, Found) & " here, not a module, so no name can follow it after a dot."
    Exit Function
  End If
  Group = LookUp(Scope.Modules, TokenFolded(Unit, Qualifier))
  If (Group = 0) Then
    If (FindClassNode(Unit, Qualifier) <> 0) Then
      SetErrorAt Unit, Qualifier, TokenText(Unit, Qualifier) & " is a class, not an object: make one (Dim X As New " & TokenText(Unit, Qualifier) & _
        "), or give the class Attribute VB_PredeclaredId = True for an object under its own name (VB6: Variable not defined)."
      Exit Function
    End If
    If TokenNameIs(Unit, Qualifier, "debug") Then
      'VB6's Debug object (Debug.Print, Debug.Assert) writes to the IDE's Immediate window.
      SetErrorAt Unit, Qualifier, "Debug." & TokenText(Unit, Token) & " is part of VB6 but not supported by UBE yet; Console.WriteLine writes text."
    ElseIf ReportedStoreOnly(Unit, Scope, Qualifier, 0) Then
      'A property with only a Let or a Set before the dot (PS.M = 1 in its class).
    Else
      SetErrorAt Unit, Qualifier, "There is no module called """ & TokenText(Unit, Qualifier) & """."
    End If
    Exit Function
  End If
  If (Group = Unit.Root) Then
    Found = LookUp(Scope.Module, TokenFolded(Unit, Token))
    If (Found = 0) Then Found = LookUp(Scope.Procedures, TokenFolded(Unit, Token))
  Else
    Key = TokenFolded(Unit, Qualifier) & "." & TokenFolded(Unit, Token)
    Found = LookUp(Scope.Members, Key)
    If (Found = 0) Then
      If (LookUp(Scope.HiddenMembers, Key) <> 0) Then
        ReportPrivateCopy Unit, Token, LookUp(Scope.HiddenMembers, Key)
        Exit Function
      End If
    End If
  End If
  If (Found = 0) Then
    If (HidingModule(Unit, Scope, Qualifier) <> 0) Then
      'Err.Number in a module named Err: the module hides VB6's Err (VB6 says the same, measured 2026-12-16).
      SetErrorAt Unit, Token, "The module " & TokenText(Unit, Qualifier) & " has no Sub, Function or module variable called """ & TokenText(Unit, Token) & _
        """: here " & TokenText(Unit, Qualifier) & " is the program's module, which hides VB6's " & TokenText(Unit, Qualifier) & _
        "; give the module another name (VB6: Method or data member not found)."
      Exit Function
    End If
    'A property with only a Let or a Set (Set Mod2.PS.K = X; VB6, measured 2026-12-21: Invalid use of property).
    If ReportedStoreOnly(Unit, Scope, Token, Qualifier) Then Exit Function
    SetErrorAt Unit, Token, TokenText(Unit, Qualifier) & " has no Sub, Function or module variable called """ & TokenText(Unit, Token) & _
      """ (VB6: Method or data member not found)."
    Exit Function
  End If
  FindQualified = Found
End Function

'Returns the Dim of <Qualifier>.<Token> where only a variable can stand (a value given, a For's counter), or 0
'after recording why not. A Function's name with its module in front is a call, never its value (VB6,
'measured 2026-12-08).
Private Function FindQualifiedVariable(Unit As SourceUnit, Scope As NameScope, ByVal Qualifier As Long, ByVal Token As Long) As Long
  Dim Found As Long

  Found = FindQualified(Unit, Scope, Qualifier, Token)
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Kind = NODE_SUB) Then
    SetErrorAt Unit, Token, TokenText(Unit, Qualifier) & "." & TokenText(Unit, Token) & " is a Sub, not a variable; it has no value."
    Exit Function
  ElseIf (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then
    SetErrorAt Unit, Token, TokenText(Unit, Qualifier) & "." & TokenText(Unit, Token) & _
      " is a Function, not a variable; with its module in front it can only be called. Inside the Function, write " & _
      TokenText(Unit, Token) & " alone to set its value."
    Exit Function
  ElseIf (Unit.Nodes(Found).Kind = NODE_CONST) Then
    ReportConstantChanged Unit, Token
    Exit Function
  End If
  FindQualifiedVariable = Found
End Function

'Finds the types of a procedure's parameters and value, so calls can be checked before the procedure
'itself is. Returns False after recording an error.
Private Function CheckSignature(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  Dim Node As Long

  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If (IsParameter(Unit, Node) Or (Node = Unit.Nodes(Procedure).Link)) Then
        If Not ResolveType(Unit, Node, Unit.Nodes(Node).Extra) Then Exit Function
        If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
          'In a Declare, an array parameter (0.0.270): the address of the array variable, as VB6 passes it; the array
          'goes locked and is taken back after the call as a record's arrays are (modEmit: EmitCall,
          'IsDeclareArrayTake). A ParamArray (0.0.275): each argument as its value (modEmit: EmitDeclareParamArray).
        End If
        If ((Unit.Nodes(Node).Flags = TYPE_LONG128) And (Node = Unit.Nodes(Procedure).Link)) Then
          If ((Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) And (Unit.Target <> TARGET_LINUX)) Then
            'Windows x64 has no rule for giving back 128 bits (Microsoft's C has no such type), so no DLL can be
            'relied on to give one; a parameter (ByRef) can. Linux has one (rax and rdx, System V), so a program for Linux
            'may (LANGUAGE.md "Linux").
            SetErrorAt Unit, Unit.Nodes(Node).Extra, "A Declare that gives a Long128 is not supported in a program for Windows: Windows has no rule for giving one back; let the DLL write it to a ByRef Long128 parameter."
            Exit Function
          End If
        End If
        If (Unit.Nodes(Node).Flags = TYPE_RECORD) Then
          If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) Then
            'A record ByRef goes to Windows as its address, laid out as C lays it out (LANGUAGE.md, 64-bit and
            'native); its Strings as the addresses of their UTF-16 text, taken back after the call (the owner's
            'choice, 2026-12-18; VB6 turns them into ANSI copies), its dynamic arrays as UBE's 64-bit SAFEARRAYs,
            'locked during the call (0.0.265; of Strings and records 0.0.266), its Variants as their 24 bytes (0.0.269,
            'nothing taken back; modEmit: EmitRecordTakeWalk). Not yet: a Declare's record value.
            If IsVariantRecord(Unit, Unit.Nodes(Node).Record) Then
              'A Variant parameter (0.0.270): its 24 bytes, ByVal a copy's; nothing taken back (the owner's "Simple
              'meaning", 2026-12-19). A Declare that gives one (0.0.274, the owner's choice of 2026-12-19): the DLL
              'fills 24 bytes UBE provides (modEmit: EmitLibraryProcedure).
            ElseIf (Node = Unit.Nodes(Procedure).Link) Then
              SetErrorAt Unit, Unit.Nodes(Node).Extra, "A Declare that gives a record is not supported."
              Exit Function
            ElseIf RecordHasObjects(Unit, Unit.Nodes(Node).Record) Then
              SetErrorAt Unit, Unit.Nodes(Node).Extra, TokenText(Unit, Unit.Nodes(Node).Extra) & " holds objects of the program's classes; a DLL (Declare) cannot take or give them."
              Exit Function
            End If
          End If
          If (Unit.Nodes(Node).Link = PARAMETER_BYVAL) Then
            If Not IsVariantRecord(Unit, Unit.Nodes(Node).Record) Then
              SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " is a record; a record can only be passed ByRef (VB6: User-defined type may not be passed ByVal)."
              Exit Function
            End If
            'A ByVal Variant: the address of a copy the caller makes.
            Unit.Nodes(Node).Link = PARAMETER_BYREF
            Unit.Nodes(Node).Length = PASSED_AS_COPY
          End If
        End If
        If (Unit.Nodes(Node).Member <> 0) Then
          If Not CheckOptional(Unit, Node) Then Exit Function
        End If
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckSignature = True
End Function

'Tells whether a node is the Dim of a ParamArray parameter (PASSED_AS_ARGUMENTS).
Private Function IsParamArray(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Node).Bounds <> DYNAMIC_BOUNDS) Then Exit Function
  IsParamArray = ((Unit.Nodes(Node).Link = PARAMETER_BYREF) And (Unit.Nodes(Node).Length = PASSED_AS_ARGUMENTS))
End Function

'Tells whether an expression node is an element of a ParamArray (A(0)).
Private Function IsParamArrayElement(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_INDEX) Then Exit Function
  If (Unit.Nodes(Node).Member <> 0) Then Exit Function
  IsParamArrayElement = IsParamArray(Unit, Unit.Nodes(Node).Link)
End Function

'Records that a ParamArray (Token: its name) is used as a whole where VB6 refuses it (Invalid ParamArray use,
'measured 2026-12-12): ReDim, Erase, and storing another array into it.
Private Sub ReportParamArrayChanged(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a ParamArray: it cannot be given new bounds, erased, or given another array (VB6: Invalid ParamArray use)."
End Sub

'Tells whether a procedure's last parameter is a ParamArray.
Private Function HasParamArray(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  Dim Parameter As Long
  Dim Last As Long

  Parameter = NextParameter(Unit, Unit.Nodes(Procedure).FirstChild)
  Do While (Parameter <> 0)
    Last = Parameter
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  HasParamArray = IsParamArray(Unit, Last)
End Function

'Checks an Optional parameter (Parameter, its type resolved): a record cannot be Optional (VB6). Its default
'(a NODE_CONST, its Member) gets the parameter's type; one without a value written is 0, "" or False now,
'one with a value gets it with the module's constants (EvaluateDefaults). The words Null and Empty written alone
'are no constants: a Variant's default is then Null or Empty, a typed one's Empty is 0, "" or False and its Null
'is refused (VB6, measured 2026-12-21). Returns False after recording an error.
Private Function CheckOptional(Unit As SourceUnit, ByVal Parameter As Long) As Boolean
  Dim DefaultValue As Long
  Dim Word As Long
  Dim Overflow As Boolean

  DefaultValue = Unit.Nodes(Parameter).Member
  Word = DefaultWord(Unit, DefaultValue)
  If (Unit.Nodes(Parameter).Flags = TYPE_RECORD) Then
    If IsVariantRecord(Unit, Unit.Nodes(Parameter).Record) Then
      'A Variant: its default has the type of its value, as a constant without a type; without one written, a
      'left-out argument is "missing" (VB6: a Variant of VarType 10, vbError, holding 448; IsMissing): 448 as
      'a Long here, marked VARIANT_ERROR in its Length, made that Variant by FillDefault. Null or Empty: 0 here,
      'marked DEFAULT_NULL or DEFAULT_EMPTY (VB6: IsNull or IsEmpty True, IsMissing False). The mark goes with the
      'default to its copies in the other modules (CopyDeclaration, EvaluateDefaults), which have no expression.
      If (Unit.Nodes(DefaultValue).Extra = 0) Then
        Unit.Nodes(DefaultValue).Flags = TYPE_LONG
        Unit.Nodes(DefaultValue).Value = WholeFromDecimal("448", Overflow)
        Unit.Nodes(DefaultValue).Length = VARIANT_ERROR
      ElseIf (Word <> 0) Then
        Unit.Nodes(DefaultValue).Flags = TYPE_LONG
        Unit.Nodes(DefaultValue).Value = WholeZero()
        Unit.Nodes(DefaultValue).Length = Word
      Else
        Unit.Nodes(DefaultValue).Flags = TYPE_NONE
      End If
      CheckOptional = True
      Exit Function
    End If
    SetErrorAt Unit, Unit.Nodes(Parameter).Extra, "A record parameter cannot be Optional (VB6: Invalid optional parameter type)."
    Exit Function
  End If
  If (Word = DEFAULT_NULL) Then
    SetErrorAt Unit, Unit.Nodes(Unit.Nodes(DefaultValue).Extra).Token, "Null can only be the default of an Optional Variant; " & _
      TokenText(Unit, Unit.Nodes(Parameter).Token) & " is no Variant (VB6: Invalid use of Null)."
    Exit Function
  End If
  Unit.Nodes(DefaultValue).Flags = Unit.Nodes(Parameter).Flags
  If ((Unit.Nodes(DefaultValue).Extra = 0) Or (Word = DEFAULT_EMPTY)) Then
    'None written, or Empty (VB6: read as the type reads an empty Variant, 0, "" or False).
    If (Unit.Nodes(Parameter).Flags = TYPE_STRING) Then
      'The empty String: "$" and no characters (StringTokenValue).
      Unit.Nodes(DefaultValue).Value = "$"
    ElseIf IsFloatType(Unit.Nodes(Parameter).Flags) Then
      'A Single or Double constant's value is its bits (FloatBits).
      Unit.Nodes(DefaultValue).Value = "0x0000000000000000"
    Else
      Unit.Nodes(DefaultValue).Value = WholeZero()
    End If
  End If
  CheckOptional = True
End Function

'Returns what the default of an Optional parameter (DefaultValue: its NODE_CONST) is written as: DEFAULT_NULL for
'the word Null alone, DEFAULT_EMPTY for Empty alone (words no program can declare: IsReservedWord), else 0.
Private Function DefaultWord(Unit As SourceUnit, ByVal DefaultValue As Long) As Long
  Dim Top As Long

  Top = Unit.Nodes(DefaultValue).Extra
  If (Top = 0) Then Exit Function
  If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
  If (Unit.Nodes(Top).Qualifier <> 0) Then Exit Function
  If TokenIs(Unit, Unit.Nodes(Top).Token, "null") Then
    DefaultWord = DEFAULT_NULL
  ElseIf TokenIs(Unit, Unit.Nodes(Top).Token, "empty") Then
    DefaultWord = DEFAULT_EMPTY
  End If
End Function

'Sets a Dim's or constant's Flags to the type that TypeToken names. Returns False after recording an error.
Private Function ResolveType(Unit As SourceUnit, ByVal Node As Long, ByVal TypeToken As Long) As Boolean
  Dim TypeCode As Long
  Dim Record As Long

  If (Unit.Nodes(Node).MadeAtUse <> 0) Then
    'As New makes an object of a class of the program (VB6, measured 2026-12-12: Syntax error for a number type
    'or String, Invalid use of New keyword for Object, A module is not a valid type).
    If (Unit.Nodes(Node).Qualifier = 0) Then Record = FindClassNode(Unit, TypeToken)
    If (Record = 0) Then
      If ReportVB6ClassNotSupportedYet(Unit, Unit.Nodes(Node).Qualifier, TypeToken) Then Exit Function
      SetErrorAt Unit, TypeToken, "As New makes an object of a class of the program (Class= in its project); " & TokenText(Unit, TypeToken) & " is no such class."
      Exit Function
    End If
  End If
  If (Unit.Nodes(Node).Qualifier = 0) Then TypeCode = TypeFromName(TokenFolded(Unit, TypeToken))
  If (TypeCode = TYPE_NONE) Then
    If TokenNameIs(Unit, TypeToken, "any") Then
      ResolveType = ResolveAny(Unit, Node, TypeToken)
      Exit Function
    End If
    If ((Unit.Nodes(Node).Qualifier = 0) And TokenNameIs(Unit, TypeToken, "variant")) Then
      'A Variant: the library's record VariantData (std-lib\Variants.bas), which programs cannot name.
      Record = FindVariantRecord(Unit)
      If (Record = 0) Then
        ReportNoVariant Unit, TypeToken
        Exit Function
      End If
      If (Unit.Nodes(Node).Kind = NODE_CONST) Then
        SetErrorAt Unit, TypeToken, "A constant As Variant is not supported yet; leave As Variant out, and the constant gets the type of its value."
        Exit Function
      End If
      Unit.Nodes(Node).Record = Record
      Unit.Nodes(Node).Flags = TYPE_RECORD
      ResolveType = True
      Exit Function
    End If
    'Object: a reference to an object of any class (Record 0), whose class is checked when the program runs.
    If ((Unit.Nodes(Node).Qualifier = 0) And TokenNameIs(Unit, TypeToken, "object")) Then
      If Not IsObjectAllowed(Unit, Node, TypeToken) Then Exit Function
      Unit.Nodes(Node).Record = 0
      Unit.Nodes(Node).Flags = TYPE_OBJECT
      ResolveType = True
      Exit Function
    End If
    'A class of the program: a reference to an object of it.
    If (Unit.Nodes(Node).Qualifier = 0) Then
      Record = FindClassNode(Unit, TypeToken)
      If (Record <> 0) Then
        If Not IsObjectAllowed(Unit, Node, TypeToken) Then Exit Function
        Unit.Nodes(Node).Record = Record
        Unit.Nodes(Node).Flags = TYPE_OBJECT
        ResolveType = True
        Exit Function
      End If
    End If
    'A user-defined type.
    Record = FindRecordType(Unit, Unit.Nodes(Node).Qualifier, TypeToken)
    If (Record = 0) Then Exit Function
    If (Unit.Nodes(Record).Kind = NODE_ENUM) Then
      'An Enum's name stands for Long (VB6, measured 2026-12-10); a constant cannot be declared with it.
      If (Unit.Nodes(Node).Kind = NODE_CONST) Then
        SetErrorAt Unit, TypeToken, TokenText(Unit, TypeToken) & " is an Enum; a constant of it is written As Long (VB6: Expected: type name)."
        Exit Function
      End If
      Unit.Nodes(Node).Flags = TYPE_LONG
      ResolveType = True
      Exit Function
    End If
    If (Unit.Nodes(Node).Kind = NODE_CONST) Then
      SetErrorAt Unit, TypeToken, TokenText(Unit, TypeToken) & " is a record type; a constant is a whole number or a Boolean (VB6: Expected: type name)."
      Exit Function
    End If
    Unit.Nodes(Node).Record = Record
    TypeCode = TYPE_RECORD
  End If
  Unit.Nodes(Node).Flags = TypeCode
  ResolveType = True
End Function

'Sets the type of a Dim declared As Any (TypeToken): only a parameter of a DLL's procedure (Declare) may be, as in
'VB6 (measured 2026-12-18): it becomes a LongPtr's place marked PASSED_AS_ANY, which takes the address of what
'the caller passes, or ByVal a whole number or a String's characters (CheckDeclareArgument). Returns False after
'recording an error.
Private Function ResolveAny(Unit As SourceUnit, ByVal Node As Long, ByVal TypeToken As Long) As Boolean
  Dim Parent As Long
  Dim IsDeclare As Boolean

  Parent = Unit.Nodes(Node).Parent
  If (Parent <> 0) Then
    If IsProcedure(Unit, Parent) Then
      If (Unit.Nodes(Parent).LastChild <> 0) Then IsDeclare = (Unit.Nodes(Unit.Nodes(Parent).LastChild).Kind = NODE_LIBRARY)
    End If
    If (Unit.Nodes(Parent).Kind = NODE_TYPE) Then
      SetErrorAt Unit, TypeToken, "As Any is only for a parameter of a DLL's procedure (Declare); a Type's member needs a type (VB6: Expected: New or type name)."
      Exit Function
    End If
  End If
  If (IsDeclare And (Unit.Nodes(Node).Kind = NODE_DIM) And IsParameter(Unit, Node)) Then
    If (Unit.Nodes(Node).Bounds <> 0) Then
      SetErrorAt Unit, TypeToken, "As Any is a place for one address or value; it cannot be an array."
      Exit Function
    End If
    Unit.Nodes(Node).Flags = TYPE_LONGPTR
    Unit.Nodes(Node).Length = PASSED_AS_ANY
    ResolveAny = True
    Exit Function
  End If
  If IsDeclare Then
    If (Unit.Nodes(Parent).Link = Node) Then
      SetErrorAt Unit, TypeToken, "As Any is only for a parameter of a DLL's procedure; what it gives needs a type, such as As Long or As LongPtr (VB6: Expected: type name)."
      Exit Function
    End If
  End If
  SetErrorAt Unit, TypeToken, "As Any is only for a parameter of a DLL's procedure (Declare); here it names no type (VB6: Syntax error)."
End Function

'Tells whether a node is the Dim of a parameter of a DLL's procedure declared As Any (PASSED_AS_ANY).
Private Function IsAnyParameter(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  IsAnyParameter = (IsParameter(Unit, Node) And (Unit.Nodes(Node).Length = PASSED_AS_ANY))
End Function

'Tells whether an object variable (As <class>) may be declared here: a variable or array of a procedure or
'module, a parameter (not Optional; also an array parameter) or a Function's value, not in a Declare. Otherwise
'records why not.
Private Function IsObjectAllowed(Unit As SourceUnit, ByVal Node As Long, ByVal TypeToken As Long) As Boolean
  Dim Parent As Long

  If (Unit.Nodes(Node).Kind = NODE_CONST) Then
    SetErrorAt Unit, TypeToken, ObjectTypeTitle(Unit, TypeToken) & "; a constant cannot hold an object (VB6: Expected: type name)."
    Exit Function
  End If
  Parent = Unit.Nodes(Node).Parent
  If (Parent <> 0) Then
    If IsProcedure(Unit, Parent) Then
      If (IsParameter(Unit, Node) Or (Unit.Nodes(Parent).Link = Node)) Then
        If (Unit.Nodes(Unit.Nodes(Parent).LastChild).Kind = NODE_LIBRARY) Then
          SetErrorAt Unit, TypeToken, ObjectTypeTitle(Unit, TypeToken) & " of the program; a DLL (Declare) cannot take or give its objects."
          Exit Function
        End If
      End If
      If IsParameter(Unit, Node) Then
        If (Unit.Nodes(Node).Member <> 0) Then
          SetErrorAt Unit, TypeToken, "Optional object parameters are not supported yet."
          Exit Function
        End If
      End If
    End If
    IsObjectAllowed = True
  Else
    IsObjectAllowed = True
  End If
End Function

'Returns what an object type's name (TypeToken: a class or Object) stands for, for messages: "<class> is a
'class", "Object stands for an object".
Private Function ObjectTypeTitle(Unit As SourceUnit, ByVal TypeToken As Long) As String
  If TokenNameIs(Unit, TypeToken, "object") Then
    ObjectTypeTitle = TokenText(Unit, TypeToken) & " stands for an object"
  Else
    ObjectTypeTitle = TokenText(Unit, TypeToken) & " is a class"
  End If
End Function

'Returns "Sub", "Function", "Property Get", "Property Let" or "Property Set", for messages.
Private Function ProcedureKind(Unit As SourceUnit, ByVal Procedure As Long) As String
  Select Case Unit.Nodes(Procedure).Accessor
    Case PROPERTY_GET
      ProcedureKind = "Property Get"
    Case PROPERTY_LET
      ProcedureKind = "Property Let"
    Case PROPERTY_SET
      ProcedureKind = "Property Set"
    Case Else
      If (Unit.Nodes(Procedure).Kind = NODE_FUNCTION) Then ProcedureKind = "Function" Else ProcedureKind = "Sub"
  End Select
End Function

'Returns the Dim of a variable the procedure can see (its own first, then the module's, then a Public one of
'another module unless the module has a procedure of that name), or 0. An ambiguous name is recorded.
Private Function FindVariable(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Found As Long

  If (Unit.Tokens(Token).Length = 0) Then
    'A With's hidden name (.X): the With's place, which holds its object, record address or copy (CheckWith).
    If (Unit.Tokens(Token).WithNode = 0) Then
      SetErrorAt Unit, Token, "A name that starts with a dot (.L) can stand only inside a With block (VB6: Invalid or unqualified reference)."
    Else
      FindVariable = Unit.Nodes(Unit.Tokens(Token).WithNode).FirstChild
    End If
    Exit Function
  End If
  Found = LookUp(Scope.Locals, TokenFolded(Unit, Token))
  If (Found = 0) Then
    Found = LookUp(Scope.Module, TokenFolded(Unit, Token))
    If (Found <> 0) Then
      If (LookUp(Scope.Twins, TokenFolded(Unit, Token)) <> 0) Then
        SetErrorAt Unit, Token, "Ambiguous name: " & TokenText(Unit, Token) & " is a member of the Enums " & TokenText(Unit, Unit.Nodes(Unit.Nodes(Found).Record).Extra) & _
          " and " & TokenText(Unit, Unit.Nodes(Unit.Nodes(LookUp(Scope.Twins, TokenFolded(Unit, Token))).Record).Extra) & "; write the Enum's name in front (" & _
          TokenText(Unit, Unit.Nodes(Unit.Nodes(Found).Record).Extra) & "." & TokenText(Unit, Token) & ") (VB6: Ambiguous name detected)."
        FindVariable = 0
        Exit Function
      End If
    End If
  End If
  If (Found = 0) Then
    If (LookUp(Scope.Procedures, TokenFolded(Unit, Token)) = 0) Then
      Found = FindForeign(Unit, Scope, Token)
      If (Found <> 0) Then
        If Not IsDataDeclaration(Unit, Found) Then Found = 0
      End If
    End If
  End If
  FindVariable = Found
End Function

'Tells whether a node is a Sub or a Function.
Private Function IsProcedure(Unit As SourceUnit, ByVal Node As Long) As Boolean
  IsProcedure = ((Unit.Nodes(Node).Kind = NODE_SUB) Or (Unit.Nodes(Node).Kind = NODE_FUNCTION))
End Function

'Checks one variable a procedure declares (Statement: its NODE_DIM, written as a Dim or made from a ReDim:
'DeclareReDimArray) and adds it to the procedure's names; finds the library's routines it needs. Returns False
'after recording an error.
Private Function CheckLocalDim(Unit As SourceUnit, Scope As NameScope, ByVal Procedure As Long, ByVal Statement As Long) As Boolean
  If Not CheckDim(Unit, Scope.Locals, Procedure, Statement) Then Exit Function
  If Not CheckFunctionName(Unit, Scope, Procedure, Statement) Then Exit Function
  If (Unit.Nodes(Statement).Flags = TYPE_STRING) Then
    'Its characters are given back when the procedure ends.
    If Not RequireStrings(Unit, Scope, Unit.Nodes(Statement).Extra) Then Exit Function
  ElseIf (Unit.Nodes(Statement).Flags = TYPE_RECORD) Then
    'So are those of a record's Strings (also a parameter's or a Function's record: copied, freed).
    If RecordHasStrings(Unit, Unit.Nodes(Statement).Record) Then
      If Not RequireStrings(Unit, Scope, Unit.Nodes(Statement).Extra) Then Exit Function
    End If
    'A ByRef Variant parameter that may hold a variable passed itself (EmitLinkedStore).
    If IsLinkedParameter(Unit, Statement) Then
      If ((FindLibraryProcedure(Unit, "variants", "variantloadlinked") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantstorelinked") = 0) Or _
          (FindLibraryProcedure(Unit, "variants", "variantreadlinked") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantmidlinked") = 0)) Then
        SetErrorAt Unit, Unit.Nodes(Statement).Token, "A ByRef Variant parameter needs VariantLoadLinked, VariantReadLinked, VariantStoreLinked and VariantMidLinked in the module " & _
          "Variants of UBE's library, and the library has none or an older one. Use the library that comes with this version of UBE."
        Exit Function
      End If
    ElseIf IsLinkedParamArray(Unit, Statement) Then
      'A ParamArray whose elements may be variables passed themselves (EmitLinkedArgument).
      If ((FindLibraryProcedure(Unit, "variants", "variantloadlinked") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantstorelinked") = 0) Or _
          (FindLibraryProcedure(Unit, "variants", "variantreadlinked") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantmidlinked") = 0) Or _
          (FindLibraryProcedure(Unit, "variants", "variantpasslink") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantitemheld") = 0) Or _
          (FindLibraryProcedure(Unit, "variants", "variantmidheld") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantmiddone") = 0)) Then
        SetErrorAt Unit, Unit.Nodes(Statement).Token, "A ParamArray needs VariantLoadLinked, VariantReadLinked, VariantStoreLinked, VariantMidLinked, VariantPassLink, VariantItemHeld, " & _
          "VariantMidHeld and VariantMidDone in the module Variants of UBE's library, and the library has none or an older one. Use the library that comes with this version of UBE."
        Exit Function
      End If
    End If
  End If
  If (Unit.Nodes(Statement).Bounds > 0) Then
    If Not EvaluateBounds(Unit, Scope, Statement) Then Exit Function
    If (Unit.Nodes(Statement).Size = 0) Then
      'Only a module's arrays can wait for another module's constants; theirs are all known by now.
      SetErrorAt Unit, Unit.Nodes(Statement).Token, "The bounds of " & TokenText(Unit, Unit.Nodes(Statement).Token) & " cannot be worked out."
      Exit Function
    End If
  End If
  CheckLocalDim = True
End Function

'Makes the node ParseReDim reserved before a ReDim (Node: its NODE_REDIM, of a name no variable has there) the
'Dim of a new local dynamic array, as VB6 declares one (measured 2026-12-18, also with Option Explicit): of the
'type after As, else of the type character on the name (ReDim A%(3): Integer), else Variant; Static in a Static
'procedure. It keeps the ReDim as Holder, which fixes its number of dimensions (IsReDimDeclared). Returns the
'Dim, or 0 when the ReDim has none reserved (ReDim Preserve, R.V(3)) or after recording an error.
Private Function DeclareReDimArray(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Long
  Dim Declaration As Long
  Dim Token As Long
  Dim TypeCode As Long
  Dim Title As String

  Declaration = (Node - 1)
  If (Declaration < 1) Then Exit Function
  If (Unit.Nodes(Declaration).Kind <> NODE_UNUSED) Then Exit Function
  If (Unit.Nodes(Declaration).Holder <> Node) Then Exit Function
  Token = Unit.Nodes(Node).Token
  If (Unit.Nodes(Declaration).Extra = 0) Then
    TypeCode = TypeCharacterType(Unit, Token)
    If (TypeCode <> TYPE_NONE) Then
      Title = TypeTitle(TypeCode, False)
      ConfirmTypeCharacter Unit, Token
    Else
      Title = "Variant"
    End If
    Unit.Nodes(Declaration).Extra = AddNameToken(Unit, Title, Unit.Tokens(Token).Line, Unit.Tokens(Token).Column)
  End If
  If (Unit.Nodes(Declaration).Flags = 1) Then Unit.Nodes(Declaration).Link = VARIABLE_STATIC
  Unit.Nodes(Declaration).Flags = 0
  Unit.Nodes(Declaration).Kind = NODE_DIM
  Unit.Nodes(Declaration).Bounds = DYNAMIC_BOUNDS
  Unit.Nodes(Declaration).Size = 8
  If Not CheckLocalDim(Unit, Scope, Scope.Procedure, Declaration) Then Exit Function
  DeclareReDimArray = Declaration
End Function

'Tells whether an array's Dim (Found) was made from a ReDim (DeclareReDimArray): its Holder is that ReDim.
Private Function IsReDimDeclared(Unit As SourceUnit, ByVal Found As Long) As Boolean
  Dim Holder As Long

  If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
  Holder = Unit.Nodes(Found).Holder
  If (Holder <> (Found + 1)) Then Exit Function
  IsReDimDeclared = (Unit.Nodes(Holder).Kind = NODE_REDIM)
End Function

'Checks a procedure's statements in the order of the source, those inside blocks included (a Dim inside an
'If counts from there on, as in VB6). Returns False after recording an error.
Private Function CheckProcedure(Unit As SourceUnit, Scope As NameScope, ByVal Procedure As Long) As Boolean
  Dim Statement As Long
  Dim CallNode As Long
  Dim Ok As Boolean
  Dim IsLineInput As Boolean

  NewNameTable Scope.Locals
  Scope.Procedure = Procedure
  If Not CollectLabels(Unit, Scope, Procedure) Then Exit Function
  Statement = Unit.Nodes(Procedure).FirstChild
  Do While (Statement <> 0)
    Select Case Unit.Nodes(Statement).Kind
      Case NODE_DIM
        'A With's place for a Function's record has no name (CheckWith).
        If (Unit.Nodes(Unit.Nodes(Statement).Parent).Kind <> NODE_WITH) Then
          If Not CheckLocalDim(Unit, Scope, Procedure, Statement) Then Exit Function
        End If
      Case NODE_WITH
        If Not CheckWith(Unit, Scope, Statement) Then Exit Function
      Case NODE_REDIM
        If Not CheckReDim(Unit, Scope, Statement) Then Exit Function
      Case NODE_ERASE
        If Not CheckErase(Unit, Scope, Statement) Then Exit Function
      Case NODE_CONST
        'Its type, then its value, made that type (until 0.0.282 the type was found after the value, so a local
        'Const M As Long = "3" kept the text, Internal error 5, and = "3" + 1 the Double's bits, which hung the
        'compiler); the name last: the constant is declared from the end of its line on (VB6, measured 2026-12-09).
        If Not ResolveConstantType(Unit, Statement) Then Exit Function
        If Not EvaluateConstant(Unit, Scope, Statement) Then Exit Function
        If (Len(Unit.Nodes(Statement).Value) = 0) Then
          'Only a module's constants can wait for another module's; theirs are all known by now.
          SetErrorAt Unit, Unit.Nodes(Statement).Token, "The value of " & TokenText(Unit, Unit.Nodes(Statement).Token) & " cannot be worked out."
          Exit Function
        End If
        If Not CheckDim(Unit, Scope.Locals, Procedure, Statement) Then Exit Function
        If Not CheckFunctionName(Unit, Scope, Procedure, Statement) Then Exit Function
      Case NODE_ASSIGNMENT
        IsLineInput = IsLineInputStore(Unit, Statement)
        If Not CheckAssignment(Unit, Scope, Statement) Then Exit Function
        If IsLineInput Then
          If Not CheckLineInputTarget(Unit, Statement) Then Exit Function
        End If
      Case NODE_SET
        If Not CheckSet(Unit, Scope, Statement) Then Exit Function
      Case NODE_CALL_STATEMENT
        CallNode = Unit.Nodes(Statement).Extra
        If (Unit.Nodes(CallNode).Qualifier <> 0) Then
          If IsBuiltIn(Unit, Scope, Unit.Nodes(CallNode).Qualifier, "err") Then
            If Not CheckErrStatement(Unit, Scope, Statement) Then Exit Function
          ElseIf IsBuiltIn(Unit, Scope, Unit.Nodes(CallNode).Qualifier, "lasterror") Then
            'LastError.Clear, LastError.Raise: nothing can change it (owner, 2026-12-16).
            ReportLastErrorReadOnly Unit, Unit.Nodes(CallNode).Qualifier
            Exit Function
          End If
        ElseIf IsBuiltIn(Unit, Scope, Unit.Nodes(CallNode).Token, "err") Then
          SetErrorAt Unit, Unit.Nodes(CallNode).Token, "Err is a value, not a statement; write Err.Clear to clear it or Err = <value> to set it."
          Exit Function
        ElseIf IsBuiltIn(Unit, Scope, Unit.Nodes(CallNode).Token, "lasterror") Then
          SetErrorAt Unit, Unit.Nodes(CallNode).Token, "LastError is a value, not a statement; read LastError.Number or LastError.Description."
          Exit Function
        ElseIf IsBuiltIn(Unit, Scope, Unit.Nodes(CallNode).Token, "waserror") Then
          SetErrorAt Unit, Unit.Nodes(CallNode).Token, "WasError is a value (True once per error), not a statement; use it as in If WasError Then."
          Exit Function
        ElseIf (Unit.Nodes(Statement).Length <> 1) Then
          'Mid S, 1 without Call (VB6: Syntax error, measured 2026-12-13); Call Mid(S, 1) is a statement.
          If (StringFunctionOf(Unit, Scope, CallNode) = STRING_FUNCTION_MID) Then
            SetErrorAt Unit, Unit.Nodes(CallNode).Token, TokenText(Unit, Unit.Nodes(CallNode).Token) & " without Call cannot be a statement (VB6: Syntax " & _
              "error). Change characters with " & TokenText(Unit, Unit.Nodes(CallNode).Token) & "(S, Start) = ..., or use its value, as in T = " & _
              TokenText(Unit, Unit.Nodes(CallNode).Token) & "(S, Start)."
            Exit Function
          End If
        End If
        If HasError(Unit) Then Exit Function
        If (Unit.Nodes(Statement).Kind = NODE_CALL_STATEMENT) Then
          'A String Function's value is not used (EmitCallStatement frees it).
          Scope.StringValue = Unit.Nodes(Statement).Extra
          Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra)
          Scope.StringValue = 0
          If Not Ok Then Exit Function
          If IsPropertyGetCall(Unit, Unit.Nodes(Statement).Extra) Then
            'A property alone as a statement (H.K.W "a", Call H.K.W("a"), H.K.W 1 = 2, P 1; VB6, measured 2026-12-21:
            'Invalid use of property), as a Function's value can be left unused but a property's cannot.
            SetErrorAt Unit, Unit.Nodes(Unit.Nodes(Statement).Extra).Token, TokenText(Unit, Unit.Nodes(Unit.Nodes(Statement).Extra).Token) & _
              " is a property: it gives a value or is given one, and cannot be a statement (VB6: Invalid use of property)."
            Exit Function
          End If
          'Its value is not used: a Single or Double is not made a whole number (which could fail).
          Unit.Nodes(Unit.Nodes(Statement).Extra).Wanted = Unit.Nodes(Unit.Nodes(Statement).Extra).Numeric
        End If
      Case NODE_ON_ERROR
        If (Unit.Nodes(Statement).Flags = ON_ERROR_GOTO) Then
          Unit.Nodes(Statement).Link = FindLabel(Unit, Scope, Unit.Nodes(Statement).Token)
          If (Unit.Nodes(Statement).Link = 0) Then Exit Function
        End If
      Case NODE_RESUME
        If (Unit.Nodes(Statement).Flags = RESUME_LABEL) Then
          Unit.Nodes(Statement).Link = FindLabel(Unit, Scope, Unit.Nodes(Statement).Token)
          If (Unit.Nodes(Statement).Link = 0) Then Exit Function
        End If
      Case NODE_GOTO
        Unit.Nodes(Statement).Link = FindLabel(Unit, Scope, Unit.Nodes(Statement).Token)
        If (Unit.Nodes(Statement).Link = 0) Then Exit Function
        If Not CheckJumpIntoWith(Unit, Statement) Then Exit Function
      Case NODE_LOOP
        If (Unit.Nodes(Statement).Flags = LOOP_FOR) Then
          If Not CheckCounter(Unit, Scope, Statement) Then Exit Function
        End If
      Case NODE_SELECT, NODE_CASE_VALUE, NODE_CASE_LOW, NODE_CASE_HIGH
        If Not CheckSelectValue(Unit, Scope, Statement) Then Exit Function
      Case NODE_BRANCH, NODE_WHILE_TEST, NODE_UNTIL_TEST, NODE_FOR_VALUE
        If (Unit.Nodes(Statement).Flags <> 0) Then
          'A Variant condition is read as VB6 reads it (Null counts as False); a For's value as the counter's type.
          If (Unit.Nodes(Statement).Kind <> NODE_FOR_VALUE) Then
            Scope.VariantRead = READ_VARIANT_CONDITION
          Else
            Scope.VariantRead = Unit.Nodes(Unit.Nodes(Unit.Nodes(Statement).Parent).Link).Flags
          End If
          If Not CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra) Then Exit Function
          'A condition is True for any value but 0 (VB6: If 0.4 Then is True); a For's value is of its counter's
          'type: a whole number, or a Single or Double for such a counter (VB6, measured 2026-12-10).
          If (Unit.Nodes(Statement).Kind <> NODE_FOR_VALUE) Then
            Unit.Nodes(Unit.Nodes(Statement).Extra).Wanted = TYPE_BOOLEAN
          Else
            SetStoreWanted Unit, Unit.Nodes(Statement).Extra, Unit.Nodes(Unit.Nodes(Unit.Nodes(Statement).Parent).Link).Flags, Scope.TopKind
          End If
        End If
    End Select
    Statement = NextInSource(Unit, Statement, Procedure)
  Loop
  CheckProcedure = True
End Function

'Checks that a call that is no call of a Sub or Function (an array's element, UBE's string functions, VarPtr
'and the like; CallNode: its NODE_CALL) leaves no argument out: the parser lets any call leave one out, but only
'an Optional parameter (CheckCall) and UBE's Err.Raise (CheckErrStatement) can take that. Nor does it name an
'argument (B:=5): only a Sub or Function of the program or a Declare takes that so far. Returns False after
'recording an error.
Private Function CheckNoneLeftOut(Unit As SourceUnit, ByVal CallNode As Long) As Boolean
  Dim Argument As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      ReportNamedArgument Unit, Argument, CallNode
      Exit Function
    End If
    If (Unit.Nodes(Argument).FirstChild = 0) Then
      ReportLeftOut Unit, Argument, CallNode
      Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckNoneLeftOut = True
End Function

'Checks a call of one of UBE's string functions (CallNode; Which: its STRING_FUNCTION_ value) as
'CheckNoneLeftOut does, except that InStrRev's Start and Replace's Start and Count may be left out, as in VB6
'(InStrRev(S, P, , vbBinaryCompare), or a named Compare); the emitter gives them VB6's defaults. Returns False
'after recording an error.
Private Function CheckStringLeftOut(Unit As SourceUnit, ByVal CallNode As Long, ByVal Which As Long) As Boolean
  Dim Argument As Long
  Dim Position As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Position = (Position + 1)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      ReportNamedArgument Unit, Argument, CallNode
      Exit Function
    End If
    If (Unit.Nodes(Argument).FirstChild = 0) Then
      If (Which = STRING_FUNCTION_INSTRREV) And (Position = 3) Then
        'Start: -1.
      ElseIf (Which = STRING_FUNCTION_REPLACE) And ((Position = 4) Or (Position = 5)) Then
        'Start: 1; Count: -1.
      Else
        ReportLeftOut Unit, Argument, CallNode
        Exit Function
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckStringLeftOut = True
End Function

'Records that an argument (Argument, of CallNode) is left out where no parameter can be left out.
Private Sub ReportLeftOut(Unit As SourceUnit, ByVal Argument As Long, ByVal CallNode As Long)
  SetErrorAt Unit, Unit.Nodes(Argument).Token, "An argument can be left out only for an Optional parameter of a Sub or Function; give every " & _
    "argument of " & TokenText(Unit, Unit.Nodes(CallNode).Token) & " (VB6: Argument not optional, or Syntax error for an array)."
End Sub

'Records that a named argument (Argument, Qualifier: its name) is given where only a Sub or Function of the
'program, a Declare or one of VB6's library functions takes one (CallNode: the call): an array's element,
'UBE's own functions (ChrA, Peek and the like) and the library's procedures that are not VB6's.
Private Sub ReportNamedArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal CallNode As Long)
  SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, "A named argument (" & TokenText(Unit, Unit.Nodes(Argument).Qualifier) & ":=) can be given only to a Sub or " & _
    "Function of the program, a Declare or one of VB6's library functions, not to " & TokenText(Unit, Unit.Nodes(CallNode).Token) & "; give the arguments in order " & _
    "(VB6: Named arguments not allowed for an array; UBE's own functions do not take them yet)."
End Sub

'Puts the arguments of a call of one of VB6's library functions that names them (Mid(Start:=2, String:=S),
'Format(1.5, Format:="0.00")) in their parameters' places by VB6's names (VB6ParameterNames), so the checks
'after it see the call as if written in order: a parameter left out before a given one gets an argument left
'out, and the names are dropped. The arguments are still worked out in the order they are written, as for
'the program's own procedures (owner, 2026-12-10; VB6 works them out in the parameters' order, measured
'2026-12-13). A program's own name wins; a call through a module's name or a call's value is left as it is.
'Returns False after recording an error (VB6's: Named argument not found, already specified, Argument not
'optional, and Syntax error for the functions VB6 parses itself).
Private Function ArrangeLibraryArguments(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Token As Long
  Dim Folded As String
  Dim Names As String
  Dim Found As Long
  Dim Argument As Long
  Dim Named As Long
  Dim Count As Long
  Dim Position As Long
  Dim Last As Long
  Dim Previous As Long
  Dim Slots() As Long

  ArrangeLibraryArguments = True
  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  If (Unit.Nodes(CallNode).Extra <> 0) Then Exit Function
  If (Unit.Nodes(CallNode).Bounds <> 0) Then Exit Function
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      Named = Argument
      Exit Do
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If (Named = 0) Then Exit Function
  Token = Unit.Nodes(CallNode).Token
  Folded = TokenFolded(Unit, Token)
  If (Right$(Folded, 1) = "$") Then Folded = Left$(Folded, (Len(Folded) - 1))
  Names = VB6ParameterNames(Folded)
  If (Len(Names) = 0) Then Exit Function
  'The program's own variable, procedure or module of that name wins.
  ArrangeLibraryArguments = False
  If (FindVariable(Unit, Scope, Token) <> 0) Then
    ArrangeLibraryArguments = True
    Exit Function
  End If
  If HasError(Unit) Then Exit Function
  Found = LookUpProcedure(Unit, Scope, Token)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    If Not IsLibraryProcedure(Unit, Found) Then
      ArrangeLibraryArguments = True
      Exit Function
    End If
  End If
  If (LookUp(Scope.Modules, TokenFolded(Unit, Token)) <> 0) Then
    ArrangeLibraryArguments = True
    Exit Function
  End If
  If (Names = "-") Then
    SetErrorAt Unit, Unit.Nodes(Named).Qualifier, TokenText(Unit, Token) & " takes its arguments only in order; VB6 does not let them be named (VB6: " & _
      "Syntax error). Write them in order, as in " & TokenText(Unit, Token) & "(X)."
    Exit Function
  End If
  Count = ParameterNameCount(Names)
  If (CountArguments(Unit, CallNode) > Count) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " takes at most " & CStr(Count) & " arguments (" & ParameterNameList(Names) & "); " & _
      CStr(CountArguments(Unit, CallNode)) & " are given here (VB6: Wrong number of arguments or invalid property assignment)."
    Exit Function
  End If
  ReDim Slots(1 To Count) As Long
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> Named)
    Position = (Position + 1)
    Slots(Position) = Argument
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  Do While (Argument <> 0)
    Position = ParameterNamePlace(Names, TokenText(Unit, Unit.Nodes(Argument).Qualifier))
    If (Position = 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, TokenText(Unit, Token) & " has no parameter called " & TokenText(Unit, Unit.Nodes(Argument).Qualifier) & _
        "; its parameters are " & ParameterNameList(Names) & " (VB6: Named argument not found)."
      Exit Function
    End If
    If (Slots(Position) <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, "The argument for " & ParameterTitle(Names, Position) & " of " & TokenText(Unit, Token) & _
        " is given twice (VB6: Named argument already specified)."
      Exit Function
    End If
    Slots(Position) = Argument
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  'Every parameter that is not Optional must have its argument (VB6: Argument not optional).
  For Position = 1 To Count
    If ((Slots(Position) = 0) And (Right$(ParameterNameAt(Names, Position), 1) <> "?")) Then
      SetErrorAt Unit, Unit.Nodes(Named).Qualifier, TokenText(Unit, Token) & " needs an argument for " & ParameterTitle(Names, Position) & _
        ", which is not Optional (VB6: Argument not optional)."
      Exit Function
    End If
    If (Slots(Position) <> 0) Then Last = Position
  Next Position
  'The arguments in the parameters' order, an argument left out where none is given before the last.
  For Position = 1 To Last
    If (Slots(Position) = 0) Then Slots(Position) = AddNode(Unit, NODE_ARGUMENT, Unit.Nodes(Named).Qualifier, 0)
    Unit.Nodes(Slots(Position)).Qualifier = 0
    Unit.Nodes(Slots(Position)).NextSibling = 0
    If (Previous = 0) Then Unit.Nodes(CallNode).FirstChild = Slots(Position) Else Unit.Nodes(Previous).NextSibling = Slots(Position)
    Previous = Slots(Position)
  Next Position
  Unit.Nodes(CallNode).LastChild = Previous
  ArrangeLibraryArguments = True
End Function

'Returns how many parameters a list of VB6ParameterNames has.
Private Function ParameterNameCount(ByVal Names As String) As Long
  Dim Position As Long

  For Position = 2 To Len(Names)
    If (Mid$(Names, Position, 1) = " ") Then ParameterNameCount = (ParameterNameCount + 1)
  Next Position
End Function

'Returns the names of a list of VB6ParameterNames as text: "String, Start, Length".
Private Function ParameterNameList(ByVal Names As String) As String
  Dim Place As Long

  For Place = 1 To ParameterNameCount(Names)
    If (Place > 1) Then ParameterNameList = ParameterNameList & ", "
    ParameterNameList = ParameterNameList & ParameterTitle(Names, Place)
  Next Place
End Function

'Returns the name of parameter Place (1 is the first) of a list of VB6ParameterNames, without its ?.
Private Function ParameterTitle(ByVal Names As String, ByVal Place As Long) As String
  ParameterTitle = ParameterNameAt(Names, Place)
  If (Right$(ParameterTitle, 1) = "?") Then ParameterTitle = Left$(ParameterTitle, (Len(ParameterTitle) - 1))
End Function

'Returns parameter Place (1 is the first) of a list of VB6ParameterNames, with its ? when it is Optional.
Private Function ParameterNameAt(ByVal Names As String, ByVal Place As Long) As String
  Dim Start As Long
  Dim Index As Long

  Start = 2
  For Index = 2 To Place
    Start = (InStr(Start, Names, " ") + 1)
  Next Index
  ParameterNameAt = Mid$(Names, Start, (InStr(Start, Names, " ") - Start))
End Function

'Returns the place (1 is the first) of the parameter called Name (any case) in a list of VB6ParameterNames,
'or 0 when it has none of that name.
Private Function ParameterNamePlace(ByVal Names As String, ByVal Name As String) As Long
  Dim Place As Long
  Dim Count As Long
  Dim Wanted As String

  Wanted = FoldName(Name)
  Count = ParameterNameCount(Names)
  For Place = 1 To Count
    If (FoldName(ParameterTitle(Names, Place)) = Wanted) Then
      ParameterNamePlace = Place
      Exit Function
    End If
  Next Place
End Function

'Returns the parameters of one of VB6's library functions (Folded: its name in lower case, without $) as VB6's
'type library names them (msvbvm60.dll, read 2026-12-13), each with a space before and after, an Optional one
'ending in ?: " String Start Length? " for Mid. "-" for those whose arguments VB6 never lets be named (it
'parses them itself: Syntax error, measured 2026-12-13), "" for any other name. Every function here took
'named arguments in VB6 (measured 2026-12-13), also the ones UBE does not have yet.
Private Function VB6ParameterNames(ByVal Folded As String) As String
  Select Case Folded
    Case "getallsettings"
      VB6ParameterNames = " AppName Section "
    Case "getsetting"
      VB6ParameterNames = " AppName Section Key Default? "
    Case "savesetting"
      VB6ParameterNames = " AppName Section Key Setting "
    Case "deletesetting"
      VB6ParameterNames = " AppName Section? Key? "
    Case "ismissing"
      VB6ParameterNames = " ArgName "
    Case "chr", "chrb", "chrw"
      VB6ParameterNames = " CharCode "
    Case "createobject"
      VB6ParameterNames = " Class ServerName? "
    Case "qbcolor"
      VB6ParameterNames = " Color "
    Case "macid"
      VB6ParameterNames = " Constant "
    Case "datevalue", "day", "month", "year"
      VB6ParameterNames = " Date "
    Case "weekday"
      VB6ParameterNames = " Date FirstDayOfWeek? "
    Case "error"
      VB6ParameterNames = " ErrorNumber? "
    Case "cvdate", "environ", "isdate", "isempty", "iserror", "isnull", "isnumeric", "isobject", "strreverse"
      VB6ParameterNames = " Expression "
    Case "split"
      VB6ParameterNames = " Expression Delimiter? Limit? Compare? "
    Case "replace"
      VB6ParameterNames = " Expression Find Replace Start? Count? Compare? "
    Case "format"
      VB6ParameterNames = " Expression Format? FirstDayOfWeek? FirstWeekOfYear? "
    Case "formatdatetime"
      VB6ParameterNames = " Expression NamedFormat? "
    Case "formatcurrency", "formatnumber", "formatpercent"
      VB6ParameterNames = " Expression NumDigitsAfterDecimal? IncludeLeadingDigit? UseParensForNegativeNumbers? GroupDigits? "
    Case "iif"
      VB6ParameterNames = " Expression TruePart FalsePart "
    Case "cdec"
      VB6ParameterNames = " Expression pvar "
    Case "timeserial"
      VB6ParameterNames = " Hour Minute Second "
    Case "datepart"
      VB6ParameterNames = " Interval Date FirstDayOfWeek? FirstWeekOfYear? "
    Case "datediff"
      VB6ParameterNames = " Interval Date1 Date2 FirstDayOfWeek? FirstWeekOfYear? "
    Case "dateadd"
      VB6ParameterNames = " Interval Number Date "
    Case "monthname"
      VB6ParameterNames = " Month Abbreviate? "
    Case "atn", "cos", "exp", "hex", "log", "oct", "sin", "space", "sqr", "str", "tan"
      VB6ParameterNames = " Number "
    Case "string"
      VB6ParameterNames = " Number Character "
    Case "round"
      VB6ParameterNames = " Number NumDigitsAfterDecimal? "
    Case "partition"
      VB6ParameterNames = " Number Start Stop Interval "
    Case "randomize", "rnd"
      VB6ParameterNames = " Number? "
    Case "shell"
      VB6ParameterNames = " PathName WindowStyle? "
    Case "getobject"
      VB6ParameterNames = " PathName? Class? "
    Case "msgbox"
      VB6ParameterNames = " Prompt Buttons? Title? HelpFile? Context? "
    Case "inputbox"
      VB6ParameterNames = " Prompt Title? Default? XPos? YPos? HelpFile? Context? "
    Case "rgb"
      VB6ParameterNames = " Red Green Blue "
    Case "macscript"
      VB6ParameterNames = " Script "
    Case "join"
      VB6ParameterNames = " SourceArray Delimiter? "
    Case "filter"
      VB6ParameterNames = " SourceArray Match Include? Compare? "
    Case "asc", "ascb", "ascw", "lcase", "ltrim", "rtrim", "trim", "ucase", "val"
      VB6ParameterNames = " String "
    Case "strconv"
      VB6ParameterNames = " String Conversion LocaleID? "
    Case "left", "leftb", "right", "rightb"
      VB6ParameterNames = " String Length "
    Case "mid", "midb"
      VB6ParameterNames = " String Start Length? "
    Case "sendkeys"
      VB6ParameterNames = " String Wait? "
    Case "instrrev"
      VB6ParameterNames = " StringCheck StringMatch Start? Compare? "
    Case "hour", "minute", "second", "timevalue"
      VB6ParameterNames = " Time "
    Case "appactivate"
      VB6ParameterNames = " Title Wait? "
    Case "isarray", "typename", "vartype"
      VB6ParameterNames = " VarName "
    Case "weekdayname"
      VB6ParameterNames = " Weekday Abbreviate? FirstDayOfWeek? "
    Case "dateserial"
      VB6ParameterNames = " Year Month Day "
    Case "abs", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cint", "clng", "csng", "cstr", "cvar", "cverr", _
         "fix", "instr", "instrb", "int", "len", "lenb", "sgn", "strcomp"
      VB6ParameterNames = "-"
  End Select
End Function


'Checks the value of a Select Case (Node: NODE_SELECT) or of one of its Case items. A Select Case on a String
'(its Size set to 1) compares Strings: a number or Boolean item becomes its text, as a store into a String makes
'it (MarkToString; 0.0.281). On a number, a String item is read as the Select's type where it stands
'(MarkTextRead, SelectReadType; 0.0.281), as a Variant Case is. VB6 does both (measured 2026-12-20: the Select's
'value decides; until 0.0.281 refused). A Select Case on a Variant (Size 2) takes any Case, Null and Empty too:
'each is marked as passed to the library's comparison (Size 1: a Variant itself; else Length: its VarType).
'Returns False after recording an error.
Private Function CheckSelectValue(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim SelectNode As Long
  Dim Top As Long
  Dim Ok As Boolean

  CheckSelectValue = True
  If (Unit.Nodes(Node).Flags = 0) Then Exit Function
  CheckSelectValue = False
  Top = Unit.Nodes(Node).Extra
  If (Unit.Nodes(Node).Kind = NODE_SELECT) Then
    'A Variant stays one (a Select Case on a Variant, Size 2).
    Scope.VariantRead = READ_VARIANT_PENDING
  Else
    SelectNode = Unit.Nodes(Unit.Nodes(Node).Parent).Parent
    If (Unit.Nodes(SelectNode).Size = 2) Then
      Scope.VariantRead = READ_VARIANT_PENDING
      If IsEmptyOrNull(Unit, Scope, Top) Then
        'Case Null or Case Empty: that Variant, as a plain 0 (VB6: Case Null matches nothing).
        If TokenIs(Unit, Unit.Nodes(Top).Token, "null") Then Unit.Nodes(Node).Length = VARIANT_NULL Else Unit.Nodes(Node).Length = VARIANT_EMPTY
        Unit.Nodes(Top).Kind = NODE_BOOLEAN
        Unit.Nodes(Top).Flags = 0
        CheckSelectValue = CheckExpression(Unit, Scope, Unit.Nodes(Node).Flags, Top)
        Exit Function
      ElseIf HasError(Unit) Then
        Exit Function
      End If
    ElseIf (Unit.Nodes(SelectNode).Size = 1) Then
      'A Variant Case of a typed Select Case is read as its type (VB6, measured 2026-12-11: Long 2 matches 2.4).
      Scope.VariantRead = TYPE_STRING
    Else
      Scope.VariantRead = SelectReadType(Unit, Unit.Nodes(SelectNode).Extra)
    End If
  End If
  Scope.StringValue = Top
  Ok = CheckExpression(Unit, Scope, Unit.Nodes(Node).Flags, Top)
  Scope.StringValue = 0
  If Not Ok Then Exit Function
  If (Unit.Nodes(Node).Kind = NODE_SELECT) Then
    If IsUnreadVariant(Unit, Top) Then
      'Each Case is compared with the Variant as = < > would (EmitCaseVariant), so Null matches none.
      Unit.Nodes(Node).Size = 2
      Unit.Nodes(Top).Length = 0
      If (FindLibraryProcedure(Unit, "variants", "variantistrue") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantarithmetic") = 0) Or (FindLibraryProcedure(Unit, "variants", "variantcomparecurrency") = 0) Then
        SetErrorAt Unit, ExpressionStart(Unit, Top), "UBE's library has no VariantArithmetic, VariantCompareCurrency or VariantIsTrue in its module Variants (std-lib\Variants.bas), " & _
          "which compare a Variant; the library is damaged or too old."
        Exit Function
      End If
      CheckSelectValue = RequireStrings(Unit, Scope, Unit.Nodes(Node).Token)
      Exit Function
    End If
    If IsStringNode(Unit, Top) Then Unit.Nodes(Node).Size = 1
    'A Single or Double stays one; each Case item is made its type, as a store would (VB6, measured
    '2026-12-10: Select Case of a Long 2 matches Case 2.4, of a Single 0.1 a Double 0.1). A whole number's
    'items are rounded (half to even), as they are for any whole-number use. A Currency the same (VB6, measured
    '2026-12-11: Select Case 2.5@ matches Case 2.5).
    If (IsFloatType(Unit.Nodes(Top).Numeric) Or (Unit.Nodes(Top).Numeric = TYPE_CURRENCY)) Then Unit.Nodes(Top).Wanted = Unit.Nodes(Top).Numeric
  ElseIf (Unit.Nodes(SelectNode).Size = 2) Then
    'Passed as a Variant: itself (Size 1), or one of its own with the VarType VB6 gives it (Length).
    If IsUnreadVariant(Unit, Top) Then
      Unit.Nodes(Node).Size = 1
      Unit.Nodes(Top).Length = 0
    Else
      Unit.Nodes(Node).Length = VariantOperandKind(Unit, Top)
    End If
  Else
    If (Unit.Nodes(SelectNode).Size = 1) Then
      'A number or Boolean: its text, compared as text (VB6, measured 2026-12-20: "12" matches 12 and Is < 5, not 5
      'To 20). The item's Size says so (CONVERT_TO_STRING; modEmit: EmitCaseOrder).
      If Not IsStringNode(Unit, Top) Then
        If Not MarkToString(Unit, Scope, Node, Top) Then Exit Function
      End If
    ElseIf IsStringNode(Unit, Top) Then
      'Read as the Select's type (VB6, measured 2026-12-20: Long 2 matches "2,4", Currency 0 "0,00004", a Date
      '"36527", a Boolean "5"); text that is no number fails the item, which counts as no match.
      If Not MarkTextRead(Unit, Top, SelectReadType(Unit, Unit.Nodes(SelectNode).Extra)) Then Exit Function
    End If
    If (IsFloatType(Unit.Nodes(Unit.Nodes(SelectNode).Extra).Numeric) Or (Unit.Nodes(Unit.Nodes(SelectNode).Extra).Numeric = TYPE_CURRENCY)) Then
      Unit.Nodes(Top).Wanted = Unit.Nodes(Unit.Nodes(SelectNode).Extra).Numeric
    End If
  End If
  CheckSelectValue = True
End Function

'Returns the type a Variant or String Case of a Select Case on numbers (Top: the checked top node of the Select's
'value) is read as, the Select's own type as VB6 gives it (VB6 converts the Case to it, measured 2026-12-11 and
'2026-12-20): a Single, Double, Currency, Date or Long128 as such; else the type VariantKindOf gives the value, so
'a Boolean for True, a comparison, Not, And, Or, Xor, Eqv or Imp of Booleans, CBool or a Boolean variable,
'element, member or Function (VB6, measured 2026-12-20: Select Case (Not C) matches Case "True"), an Integer for
'CInt or I + 1 of an Integer I, a Long for L + 1 of a Long L; a LongLong for any other.
Private Function SelectReadType(Unit As SourceUnit, ByVal Top As Long) As Long
  If (IsFloatType(Unit.Nodes(Top).Numeric) Or (Unit.Nodes(Top).Numeric = TYPE_CURRENCY) Or (Unit.Nodes(Top).Numeric = TYPE_DATE) Or _
      (Unit.Nodes(Top).Numeric = TYPE_LONG128)) Then
    SelectReadType = Unit.Nodes(Top).Numeric
    Exit Function
  End If
  Select Case VariantKindOf(Unit, ExpressionFirst(Unit, Top), Top)
    Case VARIANT_BYTE
      SelectReadType = TYPE_BYTE
    Case VARIANT_INTEGER
      SelectReadType = TYPE_INTEGER
    Case VARIANT_LONG
      SelectReadType = TYPE_LONG
    Case VARIANT_BOOLEAN
      SelectReadType = TYPE_BOOLEAN
    Case VARIANT_LONG128
      SelectReadType = TYPE_LONG128
    Case Else
      SelectReadType = TYPE_LONGLONG
  End Select
End Function

'Tells whether a name token means one of UBE's own names (Name: "err", "waserror" or "lasterror"): it does when the
'program has no variable, constant, procedure or module of that name, which would win (VB6: Dim Err As Long
'hides Err, measured 2026-12-09). An ambiguous name of the program is recorded.
Private Function IsBuiltIn(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long, ByVal Name As String) As Boolean
  Dim Bare As String

  If Not TokenNameIs(Unit, Token, Name) Then Exit Function
  If IsUnknownInBrackets(Unit, Token) Then Exit Function
  If (FindVariable(Unit, Scope, Token) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  If (LookUpProcedure(Unit, Scope, Token) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  'A module of the name hides it, with or without $ (Left$ in a module named Left), unless VB6 compiles the
  'name itself (HidingModule).
  Bare = TokenFolded(Unit, Token)
  If (Right$(Bare, 1) = "$") Then Bare = Left$(Bare, (Len(Bare) - 1))
  If (LookUp(Scope.Modules, Bare) <> 0) Then
    If Not IsNeverHiddenByModule(Bare) Then Exit Function
  End If
  IsBuiltIn = True
End Function

'Returns the constant a name stands for when it is one of UBE's built-in constants (VB6's vbCr, vbLf, vbCrLf,
'vbNullChar, ChrW$(9), vbBinaryCompare and vbTextCompare, measured 2026-12-10; vbNewLine, vbBack, vbFormFeed,
'vbVerticalTab, vbNullString (the empty String, a null pointer as VB6's) and vbObjectError, measured 2026-12-13; the days of the week vbSunday to
'vbSaturday 1 to 7, vbUseSystem and vbUseSystemDayOfWeek 0, vbFirstJan1, vbFirstFourDays and vbFirstFullWeek 1
'to 3, VarType's vbEmpty to vbArray (VarTypeConstantValue), all Long, as VB6's) and the program has nothing of that name (its own names win, as in VB6), else 0.
'The module gets the constant, a NODE_CONST under no node, the first time it uses it.
Private Function FindBuiltInConstant(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Which As Long
  Dim Node As Long
  Dim Overflow As Boolean
  Dim Power As Long
  Dim Doubling As Long

  Which = BuiltInConstantKind(TokenFolded(Unit, Token))
  If (Which = 0) Then Exit Function
  If Not IsBuiltIn(Unit, Scope, Token, TokenFolded(Unit, Token)) Then Exit Function
  If (Unit.BuiltInConstants(Which) = 0) Then
    Node = AddNode(Unit, NODE_CONST, Token, 0)
    Unit.Nodes(Node).Flags = TYPE_STRING
    Select Case Which
      Case BUILT_IN_VBCR
        Unit.Nodes(Node).Value = "$" & ChrW$(13)
      Case BUILT_IN_VBLF
        Unit.Nodes(Node).Value = "$" & ChrW$(10)
      Case BUILT_IN_VBCRLF
        Unit.Nodes(Node).Value = "$" & ChrW$(13) & ChrW$(10)
      Case BUILT_IN_VBNULLCHAR
        Unit.Nodes(Node).Value = "$" & ChrW$(0)
      Case BUILT_IN_VBTAB
        Unit.Nodes(Node).Value = "$" & ChrW$(9)
      Case BUILT_IN_VBNEWLINE
        Unit.Nodes(Node).Value = "$" & ChrW$(13) & ChrW$(10)
      Case BUILT_IN_VBBACK
        Unit.Nodes(Node).Value = "$" & ChrW$(8)
      Case BUILT_IN_VBFORMFEED
        Unit.Nodes(Node).Value = "$" & ChrW$(12)
      Case BUILT_IN_VBVERTICALTAB
        Unit.Nodes(Node).Value = "$" & ChrW$(11)
      Case BUILT_IN_VBNULLSTRING
        Unit.Nodes(Node).Value = "$"
        'The null String (Length marks it, as a constant made from it alone; T45 item 8).
        Unit.Nodes(Node).Length = 1
      Case BUILT_IN_VBOBJECTERROR
        Unit.Nodes(Node).Flags = TYPE_LONG
        Unit.Nodes(Node).Value = WholeFromDecimal("-2147221504", Overflow)
      Case BUILT_IN_VBBINARYCOMPARE
        Unit.Nodes(Node).Flags = TYPE_LONG
        Unit.Nodes(Node).Value = WholeFromDecimal("0", Overflow)
      Case BUILT_IN_VBTEXTCOMPARE
        Unit.Nodes(Node).Flags = TYPE_LONG
        Unit.Nodes(Node).Value = WholeFromDecimal("1", Overflow)
      Case BUILT_IN_VBUSESYSTEM, BUILT_IN_VBUSESYSTEMDAYOFWEEK
        Unit.Nodes(Node).Flags = TYPE_LONG
        Unit.Nodes(Node).Value = WholeFromDecimal("0", Overflow)
      Case BUILT_IN_VBLONG128
        'VarType of a Long128 (UBE's own).
        Unit.Nodes(Node).Flags = TYPE_LONG
        Unit.Nodes(Node).Value = WholeFromDecimal(CStr(VARIANT_LONG128), Overflow)
      Case Else
        'vbSunday to vbSaturday, vbFirstJan1 to vbFirstFullWeek, or StrConv's vbUpperCase to vbFromUnicode (1, 2,
        '3, then the powers of 2 from 4 to 128, as VB6's).
        Unit.Nodes(Node).Flags = TYPE_LONG
        If (Which >= BUILT_IN_VBEMPTY) Then
          'VarType's values (VB6's VbVarType).
          Unit.Nodes(Node).Value = WholeFromDecimal(VarTypeConstantValue(Which - BUILT_IN_VBEMPTY), Overflow)
        ElseIf (Which >= BUILT_IN_VBUPPERCASE) Then
          If (Which <= (BUILT_IN_VBUPPERCASE + 2)) Then
            Unit.Nodes(Node).Value = WholeFromDecimal(CStr((Which - BUILT_IN_VBUPPERCASE) + 1), Overflow)
          Else
            Power = 4
            For Doubling = (BUILT_IN_VBUPPERCASE + 4) To Which
              Power = (Power * 2)
            Next Doubling
            Unit.Nodes(Node).Value = WholeFromDecimal(CStr(Power), Overflow)
          End If
        ElseIf (Which >= BUILT_IN_VBFIRSTJAN1) Then
          Unit.Nodes(Node).Value = WholeFromDecimal(CStr((Which - BUILT_IN_VBFIRSTJAN1) + 1), Overflow)
        Else
          Unit.Nodes(Node).Value = WholeFromDecimal(CStr((Which - BUILT_IN_VBSUNDAY) + 1), Overflow)
        End If
    End Select
    Unit.BuiltInConstants(Which) = Node
  End If
  FindBuiltInConstant = Unit.BuiltInConstants(Which)
End Function

'Returns the value (decimal) of VarType's constant at a place after vbEmpty's (Place: 0 for vbEmpty): vbEmpty
'to vbDecimal 0 to 14, then vbByte 17, vbLongLong 20, vbUserDefinedType 36, vbArray 8192 (VB6's).
Private Function VarTypeConstantValue(ByVal Place As Long) As String
  Select Case Place
    Case 15
      VarTypeConstantValue = "17"
    Case 16
      VarTypeConstantValue = "20"
    Case 17
      VarTypeConstantValue = "36"
    Case 18
      VarTypeConstantValue = "8192"
    Case Else
      VarTypeConstantValue = CStr(Place)
  End Select
End Function

'Returns which built-in constant a name (lower case) is, as a BUILT_IN_ value, or 0.
Private Function BuiltInConstantKind(ByVal Folded As String) As Long
  Select Case Folded
    Case "vbcr"
      BuiltInConstantKind = BUILT_IN_VBCR
    Case "vblf"
      BuiltInConstantKind = BUILT_IN_VBLF
    Case "vbcrlf"
      BuiltInConstantKind = BUILT_IN_VBCRLF
    Case "vbnullchar"
      BuiltInConstantKind = BUILT_IN_VBNULLCHAR
    Case "vbtab"
      BuiltInConstantKind = BUILT_IN_VBTAB
    Case "vbnewline"
      BuiltInConstantKind = BUILT_IN_VBNEWLINE
    Case "vbback"
      BuiltInConstantKind = BUILT_IN_VBBACK
    Case "vbformfeed"
      BuiltInConstantKind = BUILT_IN_VBFORMFEED
    Case "vbverticaltab"
      BuiltInConstantKind = BUILT_IN_VBVERTICALTAB
    Case "vbnullstring"
      BuiltInConstantKind = BUILT_IN_VBNULLSTRING
    Case "vbobjecterror"
      BuiltInConstantKind = BUILT_IN_VBOBJECTERROR
    Case "vbbinarycompare"
      BuiltInConstantKind = BUILT_IN_VBBINARYCOMPARE
    Case "vbtextcompare"
      BuiltInConstantKind = BUILT_IN_VBTEXTCOMPARE
    Case "vbusesystem"
      BuiltInConstantKind = BUILT_IN_VBUSESYSTEM
    Case "vbusesystemdayofweek"
      BuiltInConstantKind = BUILT_IN_VBUSESYSTEMDAYOFWEEK
    Case "vbsunday"
      BuiltInConstantKind = BUILT_IN_VBSUNDAY
    Case "vbmonday"
      BuiltInConstantKind = (BUILT_IN_VBSUNDAY + 1)
    Case "vbtuesday"
      BuiltInConstantKind = (BUILT_IN_VBSUNDAY + 2)
    Case "vbwednesday"
      BuiltInConstantKind = (BUILT_IN_VBSUNDAY + 3)
    Case "vbthursday"
      BuiltInConstantKind = (BUILT_IN_VBSUNDAY + 4)
    Case "vbfriday"
      BuiltInConstantKind = (BUILT_IN_VBSUNDAY + 5)
    Case "vbsaturday"
      BuiltInConstantKind = (BUILT_IN_VBSUNDAY + 6)
    Case "vbfirstjan1"
      BuiltInConstantKind = BUILT_IN_VBFIRSTJAN1
    Case "vbfirstfourdays"
      BuiltInConstantKind = (BUILT_IN_VBFIRSTJAN1 + 1)
    Case "vbfirstfullweek"
      BuiltInConstantKind = (BUILT_IN_VBFIRSTJAN1 + 2)
    Case "vbuppercase"
      BuiltInConstantKind = BUILT_IN_VBUPPERCASE
    Case "vblowercase"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 1)
    Case "vbpropercase"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 2)
    Case "vbwide"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 3)
    Case "vbnarrow"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 4)
    Case "vbkatakana"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 5)
    Case "vbhiragana"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 6)
    Case "vbunicode"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 7)
    Case "vbfromunicode"
      BuiltInConstantKind = (BUILT_IN_VBUPPERCASE + 8)
    Case "vbempty"
      BuiltInConstantKind = BUILT_IN_VBEMPTY
    Case "vbnull"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 1)
    Case "vbinteger"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 2)
    Case "vblong"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 3)
    Case "vbsingle"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 4)
    Case "vbdouble"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 5)
    Case "vbcurrency"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 6)
    Case "vbdate"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 7)
    Case "vbstring"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 8)
    Case "vbobject"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 9)
    Case "vberror"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 10)
    Case "vbboolean"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 11)
    Case "vbvariant"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 12)
    Case "vbdataobject"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 13)
    Case "vbdecimal"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 14)
    Case "vbbyte"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 15)
    Case "vblonglong"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 16)
    Case "vbuserdefinedtype"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 17)
    Case "vbarray"
      BuiltInConstantKind = (BUILT_IN_VBEMPTY + 18)
    Case "vblong128"
      BuiltInConstantKind = BUILT_IN_VBLONG128
  End Select
End Function

'Tells whether the member after Err. is Wanted ("number" or "clear"); otherwise records why it cannot be
'used where it is (Usage: "value", "statement" or "assignment").
Private Function IsErrMember(Unit As SourceUnit, ByVal Token As Long, ByVal Wanted As String, ByVal Usage As String) As Boolean
  Dim Name As String

  If TokenNameIs(Unit, Token, Wanted) Then
    IsErrMember = True
    Exit Function
  End If
  Name = "Err." & TokenText(Unit, Token)
  Select Case TokenFolded(Unit, Token)
    Case "number", "description", "source", "helpfile", "helpcontext"
      If (Usage = "statement") Then
        SetErrorAt Unit, Token, Name & " is a value, not a statement; write " & Name & " = <value> to set it."
      Else
        SetErrorAt Unit, Token, Name & " cannot be used here."
      End If
    Case "clear", "raise"
      If (Usage = "value") Then
        SetErrorAt Unit, Token, Name & " has no value; it is a statement of its own."
      Else
        SetErrorAt Unit, Token, Name & " cannot be given a value; it is a statement of its own."
      End If
    Case "lastdllerror"
      SetErrorAt Unit, Token, Name & " can only be read: it is the error the last call of a DLL procedure left. Err.Clear sets it to 0."
    Case Else
      SetErrorAt Unit, Token, "Err has no member called " & TokenText(Unit, Token) & "; it has Number, Description, Source, HelpFile, HelpContext, " & _
        "LastDllError, Clear and Raise (VB6: Method or data member not found)."
  End Select
End Function

'Checks a description of the program's own (Err.Description = <value>, Err.Raise's third argument): the
'expression from First to Top, a String, or a number or Boolean that becomes one (marked on Holder, the
'statement or the argument; any store converts, owner 2026-12-09), or a Variant read as a String (VB6, measured
'2026-12-16: Null is error 94). Returns False after recording an error.
Private Function CheckErrText(Unit As SourceUnit, Scope As NameScope, ByVal Holder As Long, ByVal First As Long, ByVal Top As Long) As Boolean
  Dim Ok As Boolean

  Scope.StringValue = Top
  Scope.VariantRead = TYPE_STRING
  Ok = CheckExpression(Unit, Scope, First, Top)
  Scope.StringValue = 0
  If Not Ok Then Exit Function
  If IsStringNode(Unit, Top) Then
    CheckErrText = RequireStrings(Unit, Scope, ExpressionStart(Unit, Top))
  Else
    CheckErrText = MarkToString(Unit, Scope, Holder, Top)
  End If
End Function

'Checks Err.Description as a value (Node: its name): the standard text of Err.Number (owner, 2026-12-10,
'LANGUAGE.md), which the library's StringErrorText gives. Makes it a NODE_STRING_FUNCTION without arguments.
'Returns False after recording an error.
Private Function CheckErrDescription(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (FindLibraryProcedure(Unit, "strings", "stringerrortext") = 0) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "Err.Description needs StringErrorText in the module Strings of UBE's library, and the library " & _
      "has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  Unit.Nodes(Node).Kind = NODE_STRING_FUNCTION
  Unit.Nodes(Node).Extra = STRING_FUNCTION_ERR_TEXT
  Unit.Nodes(Node).Link = 0
  CheckErrDescription = True
End Function

'Checks Err.Source or Err.HelpFile as a value (Node: its name; Which: STRING_FUNCTION_ERR_SOURCE or
'STRING_FUNCTION_ERR_HELP_FILE): a copy of what Err holds (owner, 2026-12-18, LANGUAGE.md), which the
'library's StringCopy makes. Makes it a NODE_STRING_FUNCTION without arguments. Returns False after recording an
'error.
Private Function CheckErrSource(Unit As SourceUnit, ByVal Node As Long, ByVal Which As Long) As Boolean
  If (FindLibraryProcedure(Unit, "strings", "stringcopy") = 0) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "Err." & TokenText(Unit, Unit.Nodes(Node).Token) & " needs StringCopy in the module Strings of UBE's library, " & _
      "and the library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  Unit.Nodes(Node).Kind = NODE_STRING_FUNCTION
  Unit.Nodes(Node).Extra = Which
  Unit.Nodes(Node).Link = 0
  CheckErrSource = True
End Function

'Checks an argument of Err.Raise that is a whole number (Argument: its NODE_ARGUMENT; First: its expression's
'first node): the number, or the help context. A Variant is read as a Long (VB6, measured 2026-12-11: "1000"
'1000, 5.5 6, Null error 94, Empty 0). Returns False after recording an error.
Private Function CheckErrRaiseNumber(Unit As SourceUnit, Scope As NameScope, ByVal Argument As Long, ByVal First As Long) As Boolean
  Scope.VariantRead = TYPE_LONG
  If Not CheckExpression(Unit, Scope, First, Unit.Nodes(Argument).FirstChild) Then Exit Function
  CheckErrRaiseNumber = CheckLoneNumber(Unit, Unit.Nodes(Argument).FirstChild, TYPE_LONG)
End Function

'Checks LastError.Description as a value (Node: its name): as Err.Description (CheckErrDescription), the
'description of the program's own LastError has, else the standard text of its number (T39).
Private Function CheckLastErrorDescription(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (FindLibraryProcedure(Unit, "strings", "stringerrortext") = 0) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "LastError.Description needs StringErrorText in the module Strings of UBE's library, and the library " & _
      "has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  Unit.Nodes(Node).Kind = NODE_STRING_FUNCTION
  Unit.Nodes(Node).Extra = STRING_FUNCTION_LAST_ERROR_TEXT
  Unit.Nodes(Node).Link = 0
  CheckLastErrorDescription = True
End Function

'Records that LastError cannot be changed (Token: the name LastError in the statement that would change it):
'only a run-time error that reaches the program does (owner, 2026-12-16).
Private Sub ReportLastErrorReadOnly(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, "LastError is read-only: it changes only when a run-time error reaches the program."
End Sub

'Checks a call statement of UBE's Err (Err.Clear, Err.Raise <number>[, <source>, <description>, <help file>,
'<help context>], its arguments also named as in VB6) and turns it into its statement. Returns False after
'recording an error.
Private Function CheckErrStatement(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim CallNode As Long
  Dim Token As Long
  Dim Argument As Long
  Dim Source As Long
  Dim Described As Long
  Dim HelpFile As Long
  Dim HelpContext As Long
  Dim Names As String
  Dim Position As Long
  Dim Place As Long
  Dim Previous As Long
  Dim Slots(1 To 5) As Long
  Dim Starts(1 To 5) As Long

  CallNode = Unit.Nodes(Statement).Extra
  Token = Unit.Nodes(CallNode).Token
  If TokenNameIs(Unit, Token, "raise") Then
    'Each argument's place, in order or by VB6's names (Err.Raise Description:="x", Number:=5), and where its
    'expression starts: where the statement's does, or after the argument written before it. VB6 works named
    'arguments out in the parameters' order (measured 2026-12-13), and so does Err.Raise in UBE: the number,
    'the source, the description, the help file, the help context.
    Names = " Number Source? Description? HelpFile? HelpContext? "
    Argument = Unit.Nodes(CallNode).FirstChild
    Do While (Argument <> 0)
      Position = (Position + 1)
      If (Unit.Nodes(Argument).Qualifier <> 0) Then
        Place = ParameterNamePlace(Names, TokenText(Unit, Unit.Nodes(Argument).Qualifier))
        If (Place = 0) Then
          SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, "Err.Raise has no parameter called " & TokenText(Unit, Unit.Nodes(Argument).Qualifier) & _
            "; its parameters are " & ParameterNameList(Names) & " (VB6: Named argument not found)."
          Exit Function
        End If
      Else
        Place = Position
        If (Place > 5) Then
          SetErrorAt Unit, Token, "Err.Raise takes at most 5 arguments (" & ParameterNameList(Names) & ") (VB6: Wrong number of arguments or " & _
            "invalid property assignment)."
          Exit Function
        End If
      End If
      If (Slots(Place) <> 0) Then
        SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, "The argument for " & ParameterTitle(Names, Place) & " of Err.Raise is given twice " & _
          "(VB6: Named argument already specified)."
        Exit Function
      End If
      Slots(Place) = Argument
      If (Previous = 0) Then Starts(Place) = Unit.Nodes(Statement).Flags Else Starts(Place) = (Previous + 1)
      Previous = Argument
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
    Argument = Slots(1)
    If (Argument <> 0) Then
      If (Unit.Nodes(Argument).FirstChild = 0) Then Argument = 0
    End If
    If (Argument = 0) Then
      SetErrorAt Unit, Token, "Err.Raise needs the number of the error (VB6: Argument not optional)."
      Exit Function
    End If
    'An argument left out (Err.Raise 5, , "text") is as none.
    For Place = 2 To 5
      If (Slots(Place) <> 0) Then
        If (Unit.Nodes(Slots(Place)).FirstChild = 0) Then Slots(Place) = 0
      End If
    Next Place
    Source = Slots(2)
    Described = Slots(3)
    HelpFile = Slots(4)
    HelpContext = Slots(5)
    'The number's expression starts at Starts(1) and ends below its NODE_ARGUMENT; each other argument's starts
    'at its Starts and ends below its own NODE_ARGUMENT, and the argument keeps where it starts in its Member.
    Unit.Nodes(Statement).Kind = NODE_ERR_RAISE
    Unit.Nodes(Statement).Flags = Starts(1)
    Unit.Nodes(Statement).Extra = Unit.Nodes(Argument).FirstChild
    Unit.Nodes(Statement).Record = Source
    Unit.Nodes(Statement).Length = HelpFile
    Unit.Nodes(Statement).Size = HelpContext
    If Not CheckErrRaiseNumber(Unit, Scope, Argument, Starts(1)) Then Exit Function
    If (Source <> 0) Then
      'A source, read as a String as a description is (VB6, measured 2026-12-18: 123 is "123", Null error 94).
      Unit.Nodes(Source).Member = Starts(2)
      If Not CheckErrText(Unit, Scope, Source, Starts(2), Unit.Nodes(Source).FirstChild) Then Exit Function
    End If
    If (Described <> 0) Then
      Unit.Nodes(Statement).Member = Starts(3)
      Unit.Nodes(Statement).Offset = Described
      If Not CheckErrText(Unit, Scope, Described, Starts(3), Unit.Nodes(Described).FirstChild) Then Exit Function
    End If
    If (HelpFile <> 0) Then
      Unit.Nodes(HelpFile).Member = Starts(4)
      If Not CheckErrText(Unit, Scope, HelpFile, Starts(4), Unit.Nodes(HelpFile).FirstChild) Then Exit Function
    End If
    If (HelpContext <> 0) Then
      Unit.Nodes(HelpContext).Member = Starts(5)
      If Not CheckErrRaiseNumber(Unit, Scope, HelpContext, Starts(5)) Then Exit Function
    End If
    CheckErrStatement = True
    Exit Function
  End If
  If Not IsErrMember(Unit, Token, "clear", "statement") Then Exit Function
  If (Unit.Nodes(CallNode).FirstChild <> 0) Then
    SetErrorAt Unit, Token, "Err.Clear takes no arguments."
    Exit Function
  End If
  Unit.Nodes(Statement).Kind = NODE_ERR_CLEAR
  CheckErrStatement = True
End Function

'Checks Set <target> = <value>: the target is an object variable the procedure can see; the value New of the
'same class, Nothing, or an object variable of the same class (the class is the type, as in VB6). Links the
'statement to the variable and a name in the value to its Dim. A field of an object (X.Other) is linked as a
'record's member is: Link = the object variable, Member = the field's copy (FindSetPath); a record's member
'(R.First) as a record's member, Offset its place; a field of a record member's object (R.First.Other): Link =
'the record, Member = the field's copy, Offset = the object's place. An element (CheckElementSet) is linked
'as for an element assignment. Returns False after recording an error.
Private Function CheckSet(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim Token As Long
  Dim Target As Long
  Dim Value As Long
  Dim Holds As Long
  Dim Offset As Long
  Dim Handled As Boolean
  Dim Ok As Boolean

  If Not ResolveStoreTarget(Unit, Scope, Statement, PROPERTY_SET, Handled) Then Exit Function
  If Handled Then
    CheckSet = True
    Exit Function
  End If
  If (Unit.Nodes(Statement).Index <> 0) Then
    CheckSet = CheckElementSet(Unit, Scope, Statement)
    Exit Function
  End If
  Token = Unit.Nodes(Statement).Token
  If (Unit.Nodes(Statement).Qualifier <> 0) Then
    'A field of an object (Set X.Other = Y, Set .Other = Y) or of Me.
    Target = FindSetPath(Unit, Scope, Unit.Nodes(Statement).Qualifier, Token, Holds, Offset)
    If (Target = 0) Then Exit Function
    If (Holds <> Target) Then Unit.Nodes(Statement).Member = Holds
    Unit.Nodes(Statement).Offset = Offset
  Else
    Target = FindVariable(Unit, Scope, Token)
    If (Target = 0) Then
      If Not HasError(Unit) Then ReportNotVariable Unit, Scope, Token
      Exit Function
    End If
    Holds = Target
  End If
  If IsVariantDim(Unit, Holds) Then
    'A Variant takes any object (VarType 9).
    Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT
    Unit.Nodes(Statement).Length = VARIANT_OBJECT
  ElseIf Not IsObjectDim(Unit, Holds) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is no object variable; Set stores an object, into a variable, field or record member declared " & _
      "As <class> or As Variant (VB6: Object required)."
    Exit Function
  End If
  Unit.Nodes(Statement).Link = Target
  'The value: any expression that gives an object of the variable's class, or Nothing; a Variant gives the
  'object it holds.
  Value = Unit.Nodes(Statement).Extra
  Scope.TakesObject = True
  Scope.VariantRead = READ_VARIANT_OBJECT
  'A String is let through to CheckSetValue, which says it is no object.
  Scope.StringValue = Value
  Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
  Scope.StringValue = 0
  If Not Ok Then Exit Function
  CheckSet = CheckSetValue(Unit, Scope, Value, Holds)
End Function

'Checks the value of a Set (Value: its top node, checked; Holds: the Dim or field copy whose class the target
'holds, or a Variant's, which takes any): an object of that class, or Nothing. A Variant read as an object
'has its class checked when the program runs. Returns False after recording an error.
Private Function CheckSetValue(Unit As SourceUnit, Scope As NameScope, ByVal Value As Long, ByVal Holds As Long) As Boolean
  Dim Found As Long

  If (Scope.TopKind <> VALUE_OBJECT) Then
    If (Unit.Nodes(Holds).Flags = TYPE_RECORD) Then
      ReportSetNoObject Unit, Scope, Value, "Object required"
    Else
      ReportSetNoObject Unit, Scope, Value, "Type mismatch"
    End If
    Exit Function
  End If
  If (Unit.Nodes(Holds).Flags = TYPE_RECORD) Then
    CheckSetValue = True
    Exit Function
  End If
  'As Object takes an object of any class.
  If (Unit.Nodes(Holds).Record = 0) Then
    CheckSetValue = True
    Exit Function
  End If
  Found = ObjectClass(Unit, Value)
  If (Found <> 0) Then
    If Not IsSameClass(Unit, Found, Unit.Nodes(Holds).Record) Then
      'New's message names the class (Class2 is a Class2), any other the value's first name.
      If (Unit.Nodes(Value).Kind = NODE_NEW) Then
        ReportOtherClass Unit, Unit.Nodes(Value).Extra, Found, Holds
      Else
        ReportOtherClass Unit, ExpressionStart(Unit, Value), Found, Holds
      End If
      Exit Function
    End If
  End If
  CheckSetValue = True
End Function

'Reports a Set whose value (Value: its top node, checked; Scope.TopKind its kind) is no object, a String or a number,
'with what VB6 says (Said; measured 2026-12-20: Type mismatch into an object variable or element, Set O = S, = "x",
'= 5, Set GOA(1) = 5; Object required into a Variant, Set V = S; error 424 when the program runs into an element of
'the array a Variant holds, Set V(0) = "x"). Until 0.0.282 a String got the message for a String where a number is
'needed.
Private Sub ReportSetNoObject(Unit As SourceUnit, Scope As NameScope, ByVal Value As Long, ByVal Said As String)
  Dim What As String

  If (Scope.TopKind = VALUE_STRING) Then What = "this is a String, no object" Else What = "this is no object"
  SetErrorAt Unit, ExpressionStart(Unit, Value), "Set stores an object: New <class>, Nothing, an object variable, element or field, Me, a Function " & _
    "that returns an object, or a Variant that holds one; " & What & " (VB6: " & Said & ")."
End Sub

'Checks Set <element> = <value> (a NODE_SET whose Index is the target: an element of an array of objects,
'A(1), or a field of the object one holds, A(1).Other): the expression holds the indexes, the target and the
'value, in that order, as for an element assignment (CheckElementAssignment), and so it is linked: Link = the
'array's Dim, Member = the target's. Returns False after recording an error.
Private Function CheckElementSet(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim Target As Long
  Dim Element As Long
  Dim Value As Long
  Dim Holds As Long
  Dim Ok As Boolean

  Value = Unit.Nodes(Statement).Extra
  'The target may be a String field here (Set A(1).Name = X); that it holds no object is reported below. A String
  'value is let through too: that it is no object is reported below (ReportSetNoObject).
  Scope.TakesObject = True
  Scope.VariantRead = READ_VARIANT_OBJECT
  Scope.StringTarget = Unit.Nodes(Statement).Index
  Scope.StringValue = Value
  Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
  Scope.StringTarget = 0
  Scope.StringValue = 0
  If Not Ok Then Exit Function
  Target = Unit.Nodes(Statement).Index
  If (Unit.Nodes(Target).Kind = NODE_VARIANT_OPERATION) Then
    'An element of the array a Variant holds (Set V(0) = X): any object; the library checks the element takes
    'one (an Object or Variant array; else error 13, VB6).
    If (Scope.TopKind <> VALUE_OBJECT) Then
      'VB6 compiles it and gives error 424 when the program runs (measured 2026-12-20: Set V(0) = "x" and = 5).
      ReportSetNoObject Unit, Scope, Value, "Object required when the program runs, error 424"
      Exit Function
    End If
    Unit.Nodes(Statement).Link = 0
    Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT
    Unit.Nodes(Statement).Length = VARIANT_OBJECT
    CheckElementSet = True
    Exit Function
  End If
  If (Unit.Nodes(Target).Kind = NODE_MEMBER) Then
    Element = Unit.Nodes(Target).FirstChild
    Holds = Unit.Nodes(Target).Member
  ElseIf (Unit.Nodes(Target).Kind = NODE_INDEX) Then
    Element = Target
    Holds = ArrayOf(Unit, Target)
  End If
  If (Holds <> 0) Then
    If ((Unit.Nodes(Holds).Flags = TYPE_RECORD) And IsVariantRecord(Unit, Unit.Nodes(Holds).Record)) Then
      'An element or member that is a Variant takes any object (VarType 9).
      Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT
      Unit.Nodes(Statement).Length = VARIANT_OBJECT
    ElseIf Not IsObjectValue(Unit, Target) Then
      Holds = 0
    End If
  End If
  If (Holds = 0) Then
    SetErrorAt Unit, FirstToken(Unit, Target), "This is no element or field that holds an object; Set stores an object, into a variable, an element of an " & _
      "array or a field declared As <class> or As Variant (VB6: Object required)."
    Exit Function
  End If
  Unit.Nodes(Statement).Link = Unit.Nodes(Element).Link
  Unit.Nodes(Statement).Member = Unit.Nodes(Target).Member
  CheckElementSet = CheckSetValue(Unit, Scope, Value, Holds)
End Function

'Records that an element, or a field after one, that holds an object (Target: an assignment's target, a
'NODE_INDEX or NODE_MEMBER) is given a value without Set (VB6 would use the object's default member).
Private Sub ReportSetNeeded(Unit As SourceUnit, ByVal Target As Long)
  Dim Described As String

  If (Unit.Nodes(Target).Kind = NODE_MEMBER) Then
    Described = TokenText(Unit, Unit.Nodes(Target).Extra) & " is an object field"
  Else
    Described = "An element of " & TokenText(Unit, Unit.Nodes(Target).Token) & " holds an object"
  End If
  SetErrorAt Unit, FirstToken(Unit, Target), Described & ": it is given an object with Set (Set <target> = <object>), as in VB6."
End Sub

'Returns the NODE_CLASS of the object a checked expression node gives (VALUE_OBJECT): New's class, Me's, or the
'class of the variable, field or Function value it reads; 0 for Nothing, which fits any class, and for a Variant
'read as an object, whose class is checked when the program runs.
Private Function ObjectClass(Unit As SourceUnit, ByVal Node As Long) As Long
  If (VariantReadType(Unit, Node) = READ_VARIANT_OBJECT) Then Exit Function
  Select Case Unit.Nodes(Node).Kind
    Case NODE_NEW
      ObjectClass = Unit.Nodes(Node).Record
    Case NODE_ME
      ObjectClass = ClassNodeOf(Unit, Unit.Index)
    Case NODE_NOTHING
      ObjectClass = 0
    Case Else
      ObjectClass = ReferenceRecord(Unit, Node)
  End Select
End Function

'Tells whether the object a checked expression node gives (Value) must have its class checked when the program
'runs before it is stored into or passed for an object of the class TargetClass (a NODE_CLASS; 0 for As Object,
'which takes any): a Variant's object, or one As Object (its class is not known before).
Public Function NeedsClassCheck(Unit As SourceUnit, ByVal Value As Long, ByVal TargetClass As Long) As Boolean
  If (TargetClass = 0) Then Exit Function
  If (Unit.Nodes(Value).Kind = NODE_NOTHING) Then Exit Function
  NeedsClassCheck = (ObjectClass(Unit, Value) = 0)
End Function

'Tells whether a checked expression node gives an object: New, Nothing, Me, a name, call or members whose
'variable, field or Function value is declared As <class> (not an array of them), or an element of an array
'of objects, or a Variant read as an object (READ_VARIANT_OBJECT).
Private Function IsObjectValue(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Found As Long

  If (VariantReadType(Unit, Node) = READ_VARIANT_OBJECT) Then
    IsObjectValue = True
    Exit Function
  End If
  Select Case Unit.Nodes(Node).Kind
    Case NODE_NEW, NODE_NOTHING, NODE_ME
      IsObjectValue = True
    Case NODE_INDEX
      IsObjectValue = (Unit.Nodes(ArrayOf(Unit, Node)).Flags = TYPE_OBJECT)
    Case NODE_MEMBER
      Found = Unit.Nodes(Node).Member
      If (Found = 0) Then Exit Function
      If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
      IsObjectValue = ((Unit.Nodes(Found).Flags = TYPE_OBJECT) And (Unit.Nodes(Found).Bounds = 0))
    Case NODE_NAME, NODE_CALL
      If (Unit.Nodes(Node).Flags = CALL_TARGET) And (Unit.Nodes(Node).Kind = NODE_CALL) Then Exit Function
      If (Unit.Nodes(Node).Member <> 0) Then
        Found = Unit.Nodes(Node).Member
      Else
        Found = Unit.Nodes(Node).Link
        If (Found = 0) Then Exit Function
        If ((Unit.Nodes(Found).Kind = NODE_SUB) Or (Unit.Nodes(Found).Kind = NODE_FUNCTION)) Then Found = Unit.Nodes(Found).Link
      End If
      If (Found = 0) Then Exit Function
      If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
      IsObjectValue = ((Unit.Nodes(Found).Flags = TYPE_OBJECT) And (Unit.Nodes(Found).Bounds = 0))
  End Select
End Function

'Checks where the objects among a checked node's operands go (Node; its operands' Kinds are set): only Is, an
'argument for an object parameter (its class is checked with the call, CheckObjectArgument) and a call
'through the object (Make().Twice(2): a NODE_MEMBER with Holder) take one; an Asm block names places, not values. Returns False after recording an
'error.
Private Function CheckObjectOperands(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long) As Boolean
  Dim Operand As Long
  Dim Inner As Long
  Dim Parameter As Long

  CheckObjectOperands = True
  Select Case Unit.Nodes(Node).Kind
    Case NODE_IS, NODE_ARGUMENT, NODE_TYPEOF, NODE_ASM
      Exit Function
    Case NODE_MEMBER
      If (Unit.Nodes(Node).Holder <> 0) Then Exit Function
  End Select
  Operand = Unit.Nodes(Node).FirstChild
  Do While ((Operand <> 0) And (Operand < Node))
    If (Unit.Nodes(Operand).Kind = NODE_ARGUMENT) Then
      'An argument: an object only for an object parameter (a built-in function's has none).
      Inner = Unit.Nodes(Operand).FirstChild
      If ((Inner <> 0) And (Inner < Operand)) Then
        If (Kinds(Inner) = VALUE_OBJECT) Then
          Parameter = Unit.Nodes(Operand).Link
          If (Parameter <> 0) Then
            If (Unit.Nodes(Parameter).Kind <> NODE_DIM) Then Parameter = 0
          End If
          If (Parameter = 0) Then
            ReportObjectValue Unit, Inner
            CheckObjectOperands = False
            Exit Function
          ElseIf (Unit.Nodes(Operand).Size = CONVERT_TO_VARIANT) Then
            'Stored into a Variant of the call's own (CheckVariantArgument).
          ElseIf (Unit.Nodes(Parameter).Flags <> TYPE_OBJECT) Then
            ReportObjectValue Unit, Inner
            CheckObjectOperands = False
            Exit Function
          End If
        End If
      End If
    ElseIf (Kinds(Operand) = VALUE_OBJECT) Then
      ReportObjectValue Unit, Operand
      CheckObjectOperands = False
      Exit Function
    End If
    If (Operand = Unit.Nodes(Node).LastChild) Then Exit Do
    Operand = Unit.Nodes(Operand).NextSibling
  Loop
End Function

'Checks a member without arguments after the object an expression gives (Node: a NODE_MEMBER, Holder = that
'expression: a call, Make().Size, or an element, A(1).Name): a field of the object's class stays a member
'(Member = the field's copy, whose Offset is its place in the object); a Function becomes a call of it
'(NODE_CALL, Link = the Function's copy, no arguments written; those left out are its defaults). Returns False
'after recording an error.
Private Function CheckHeldMember(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim ClassNode As Long
  Dim Found As Long
  Dim Token As Long

  Token = Unit.Nodes(Node).Extra
  ClassNode = MemberGroup(Unit, ObjectClass(Unit, Unit.Nodes(Node).Holder))
  Found = FindClassMember(Unit, ClassNode, Token)
  If (Found = 0) Then
    ReportNoClassMember Unit, ClassNode, Token
    Exit Function
  End If
  If (Unit.Nodes(Found).Kind = NODE_DIM) Then
    Unit.Nodes(Node).Member = Found
    CheckHeldMember = True
    Exit Function
  End If
  If (Unit.Nodes(Node).Flags = CALL_TARGET) Then
    'A store into a procedure (a property's Let or Set is called by ResolveStoreTarget).
    ReportMemberNoVariable Unit, Token, Found
    Exit Function
  End If
  If (Unit.Nodes(Found).Kind = NODE_SUB) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Sub; it has no value. Only a Function gives a value."
    Exit Function
  End If
  If (RequiredCount(Unit, Found) > 0) Then
    ReportArgumentCount Unit, Token, Found, 0
    Exit Function
  End If
  Unit.Nodes(Node).Kind = NODE_CALL
  Unit.Nodes(Node).Token = Token
  Unit.Nodes(Node).Extra = 0
  Unit.Nodes(Node).FirstChild = 0
  Unit.Nodes(Node).LastChild = 0
  Unit.Nodes(Node).Link = Found
  If (Unit.Nodes(Found).Flags <> 0) Then AddDefaultArguments Unit, Node, NextParameter(Unit, Unit.Nodes(Found).FirstChild)
  If Not CheckArgumentGiven(Unit, Node, Found) Then Exit Function
  CheckHeldMember = True
End Function

'Checks that no argument of a built-in function (CallNode: its NODE_CALL, the arguments checked) is an object:
'none takes one. Returns False after recording an error.
Private Function CheckNoObjectArgument(Unit As SourceUnit, ByVal CallNode As Long, Kinds() As Long) As Boolean
  Dim Argument As Long
  Dim Inner As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Inner = Unit.Nodes(Argument).FirstChild
    If ((Inner <> 0) And (Inner < Argument)) Then
      If (Kinds(Inner) = VALUE_OBJECT) Then
        ReportObjectValue Unit, Inner
        Exit Function
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckNoObjectArgument = True
End Function

'Checks Is (Node: NODE_IS, its operands checked): both are objects; a Variant is read as the object it holds
'(error 424 when it holds none, VB6). Returns False after recording an error.
Private Function CheckIs(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long) As Boolean
  Dim LeftNode As Long
  Dim RightNode As Long

  LeftNode = Unit.Nodes(Node).FirstChild
  RightNode = Unit.Nodes(Node).LastChild
  ReadAsObject Unit, LeftNode, Kinds
  ReadAsObject Unit, RightNode, Kinds
  If (Kinds(LeftNode) <> VALUE_OBJECT) Then
    SetErrorAt Unit, ExpressionStart(Unit, LeftNode), "Is compares two objects (X Is Y, X Is Nothing); this is no object (VB6: Type mismatch)."
    Exit Function
  End If
  If (Kinds(RightNode) <> VALUE_OBJECT) Then
    SetErrorAt Unit, ExpressionStart(Unit, RightNode), "Is compares two objects (X Is Y, X Is Nothing); this is no object (VB6: Type mismatch)."
    Exit Function
  End If
  CheckIs = True
End Function

'Checks TypeOf <object> Is <class> (Node: NODE_TYPEOF, its object checked): the object is an object (Nothing
'fails it with error 91 when it runs, VB6) or a Variant, read for TypeOf (READ_VARIANT_TYPEOF: any other value
'than an object makes it False, VB6); the class is one of the program's, or Object (any object; Record 0).
'Returns False after recording an error.
Private Function CheckTypeOf(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long) As Boolean
  Dim Operand As Long
  Dim Found As Long

  Operand = Unit.Nodes(Node).FirstChild
  If IsUnreadVariant(Unit, Operand) Then
    Unit.Nodes(Operand).Length = READ_VARIANT_TYPEOF
  ElseIf (Kinds(Operand) <> VALUE_OBJECT) Then
    SetErrorAt Unit, ExpressionStart(Unit, Operand), "TypeOf tells the class of an object (TypeOf X Is Class1); this is no object (VB6: Type mismatch)."
    Exit Function
  End If
  If Not TokenNameIs(Unit, Unit.Nodes(Node).Extra, "object") Then
    Found = FindClassNode(Unit, Unit.Nodes(Node).Extra)
    If (Found = 0) Then
      If ReportVB6ClassNotSupportedYet(Unit, 0, Unit.Nodes(Node).Extra) Then Exit Function
      SetErrorAt Unit, Unit.Nodes(Node).Extra, "There is no class called """ & TokenText(Unit, Unit.Nodes(Node).Extra) & """; TypeOf ... Is names a class " & _
        "of the program (Class= in its project) or Object."
      Exit Function
    End If
    Unit.Nodes(Node).Record = Found
  End If
  CheckTypeOf = True
End Function

'Checks AddressOf <procedure> (Node: NODE_ADDRESS_OF, T42): the name is a Sub or Function of a module of the
'program (Module1.Name for another module's), not a class's, a Property, a Declare or the library's, and the
'system can pass its parameters and result: each parameter a number (Byte, Integer, Long, LongLong, LongPtr,
'Boolean, Single, Double, Currency, Date) ByVal or ByRef, a Long128 ByRef, or a record of numbers ByRef; the
'result one of those numbers. Links the node to the procedure (Link). Returns False after recording an error.
Private Function CheckAddressOf(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Token As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Parameter As Long
  Dim Problem As String

  Token = Unit.Nodes(Node).Extra
  If (Unit.Nodes(Node).Qualifier <> 0) Then
    Found = FindPath(Unit, Scope, Unit.Nodes(Node).Qualifier, Token, Member, Offset)
    If HasError(Unit) Then Exit Function
    If ((Found <> 0) And (Member <> 0)) Then
      SetErrorAt Unit, Token, "AddressOf takes a Sub or Function of a module; " & TokenText(Unit, Unit.Nodes(Node).Qualifier) & "." & TokenText(Unit, Token) & _
        " is a member of an object or record, which has no address the system can call."
      Exit Function
    End If
  Else
    Found = LookUpProcedure(Unit, Scope, Token)
    If HasError(Unit) Then Exit Function
    If (Found = 0) Then
      If (FindVariable(Unit, Scope, Token) <> 0) Then
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a variable or constant here; AddressOf takes a Sub or Function."
      ElseIf Not HasError(Unit) Then
        Call FindProcedure(Unit, Scope, Token)
      End If
      Exit Function
    End If
  End If
  If (Found = 0) Then Exit Function
  If Not IsProcedure(Unit, Found) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is no Sub or Function; AddressOf takes a Sub or Function of a module."
    Exit Function
  End If
  If (Unit.Nodes(Unit.Nodes(Found).Parent).Kind = NODE_CLASS) Or (Unit.IsClass And (Unit.Nodes(Found).Parent = Unit.Root)) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a procedure of a class: it works on an object, so the system cannot call it. " & _
      "AddressOf takes a Sub or Function of a module."
    Exit Function
  End If
  If (Unit.Nodes(Found).Accessor <> 0) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Property; AddressOf takes a Sub or Function of a module."
    Exit Function
  End If
  If (Unit.Nodes(Found).LastChild <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Found).LastChild).Kind = NODE_LIBRARY) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a procedure of a DLL (Declare); AddressOf takes a Sub or Function of the program's own " & _
        "(VB6: Invalid use of AddressOf operator)."
      Exit Function
    End If
  End If
  If IsLibraryProcedure(Unit, Found) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is part of UBE's library; AddressOf takes a Sub or Function of the program's own."
    Exit Function
  End If
  Parameter = NextParameter(Unit, Unit.Nodes(Found).FirstChild)
  Do While (Parameter <> 0)
    If (Unit.Nodes(Parameter).Member <> 0) Then
      Problem = "its parameter " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " is Optional, and the system passes every parameter"
    ElseIf IsParamArray(Unit, Parameter) Then
      Problem = "it takes a ParamArray, which the system cannot pass"
    Else
      Problem = CallbackTypeProblem(Unit, Parameter, (Unit.Nodes(Parameter).Link = PARAMETER_BYREF))
      If (Len(Problem) > 0) Then Problem = "its parameter " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " is " & Problem
    End If
    If (Len(Problem) > 0) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " cannot be called by the system: " & Problem & ". " & CALLBACK_TYPES
      Exit Function
    End If
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  If (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then
    Problem = CallbackTypeProblem(Unit, Unit.Nodes(Found).Link, False)
    If (Len(Problem) > 0) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " cannot be called by the system: its result is " & Problem & ". " & CALLBACK_TYPES
      Exit Function
    End If
  End If
  Unit.Nodes(Node).Link = Found
  CheckAddressOf = True
End Function

'Returns why the system cannot pass a callback's parameter or result (Dim: its Dim; ByReference: passed by
'address), as "a String" and so on, or "" when it can (CheckAddressOf).
Private Function CallbackTypeProblem(Unit As SourceUnit, ByVal Declared As Long, ByVal ByReference As Boolean) As String
  Dim TypeCode As Long

  If (Unit.Nodes(Declared).Bounds <> 0) Then
    CallbackTypeProblem = "an array"
    Exit Function
  End If
  TypeCode = Unit.Nodes(Declared).Flags
  Select Case TypeCode
    Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_LONGPTR, TYPE_BOOLEAN, TYPE_SINGLE, TYPE_DOUBLE, TYPE_CURRENCY, TYPE_DATE
      'A number: as the system passes it.
    Case TYPE_LONG128
      If Not ByReference Then CallbackTypeProblem = "a Long128 passed ByVal (only ByRef, as its address)"
    Case TYPE_RECORD
      If IsVariantRecord(Unit, Unit.Nodes(Declared).Record) Then
        CallbackTypeProblem = "a Variant"
      ElseIf Not ByReference Then
        CallbackTypeProblem = "a record passed ByVal (only ByRef, as its address)"
      ElseIf RecordNeedsRoutines(Unit, Unit.Nodes(Declared).Record) Then
        CallbackTypeProblem = "a record that holds a String, an object or a dynamic array"
      End If
    Case TYPE_STRING
      CallbackTypeProblem = "a String"
    Case TYPE_OBJECT
      CallbackTypeProblem = "an object"
    Case Else
      CallbackTypeProblem = "of a type the system cannot pass"
  End Select
End Function

'Reads a checked expression node that is a Variant whose value is not read yet (IsUnreadVariant) as an object
'(READ_VARIANT_OBJECT): what it gives becomes VALUE_OBJECT in Kinds. Any other node stays as it is.
Private Sub ReadAsObject(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long)
  If Not IsUnreadVariant(Unit, Node) Then Exit Sub
  Unit.Nodes(Node).Length = READ_VARIANT_OBJECT
  Kinds(Node) = VALUE_OBJECT
End Sub

'Tells whether a node is a variable, member, element or Function value of a single Variant (not an array).
Private Function IsVariantDim(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Node).Bounds <> 0) Then Exit Function
  If (Unit.Nodes(Node).Flags <> TYPE_RECORD) Then Exit Function
  IsVariantDim = IsVariantRecord(Unit, Unit.Nodes(Node).Record)
End Function

'Checks an object passed for a parameter, or anything passed for an object parameter (Argument: its
'expression checked): an object of the parameter's class, or Nothing, for an object parameter, or a Variant
'read as the object it holds (its class checked when the program runs; a ByRef parameter takes it only in
'parentheses, as for any type); an object for a Variant parameter is stored into a Variant of the call's own
'(CheckVariantArgument, VarType 9); never an object for another. Returns False after recording an error.
Private Function CheckObjectArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long, Kinds() As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim Found As Long

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  If IsVariantDim(Unit, Parameter) Then
    CheckObjectArgument = True
    Exit Function
  End If
  If ((Unit.Nodes(Parameter).Flags = TYPE_OBJECT) And IsUnreadVariant(Unit, Top)) Then
    If (Unit.Nodes(Parameter).Link = PARAMETER_BYREF) Then
      If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
        SetErrorAt Unit, ExpressionStart(Unit, Top), "ByRef argument type mismatch: " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & _
          TokenText(Unit, Unit.Nodes(Procedure).Extra) & " is a ByRef " & TokenText(Unit, Unit.Nodes(Parameter).Extra) & _
          ", and this is a Variant. Pass the object it holds in parentheses: (" & TokenText(Unit, FirstToken(Unit, Top)) & ")."
        Exit Function
      End If
    End If
    ReadAsObject Unit, Top, Kinds
  End If
  If (Unit.Nodes(Parameter).Flags <> TYPE_OBJECT) Then
    ReportObjectValue Unit, Top
    Exit Function
  End If
  If (Kinds(Top) <> VALUE_OBJECT) Then
    SetErrorAt Unit, ExpressionStart(Unit, Top), TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & _
      " takes " & ClassTitle(Unit, Unit.Nodes(Parameter).Record) & "; this is no object (VB6: Type mismatch)."
    Exit Function
  End If
  Found = ObjectClass(Unit, Top)
  If ((Found <> 0) And (Unit.Nodes(Parameter).Record <> 0)) Then
    If Not IsSameClass(Unit, Found, Unit.Nodes(Parameter).Record) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), "This is " & ClassTitle(Unit, Found) & "; " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & _
        TokenText(Unit, Unit.Nodes(Procedure).Extra) & " takes " & ClassTitle(Unit, Unit.Nodes(Parameter).Record) & " (VB6: Type mismatch)."
      Exit Function
    End If
  End If
  CheckObjectArgument = True
End Function

'Finds a name with a dot that Set stores into or reads (First: its first token, Last: its name): a field of the
'object a variable holds (X.Other: the variable is returned, the field's copy goes into Holds; R.First.Other:
'the record, Offset the object's place in it), one of the class's own fields (Me.Other: the field, returned and
'in Holds), a module's variable (Module2.O: returned and in Holds), or a member of a record (R.First: the record, the
'member in Holds, Offset its place). Returns 0 after recording an error.
Private Function FindSetPath(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Last As Long, ByRef Holds As Long, ByRef Offset As Long) As Long
  Dim Found As Long
  Dim Member As Long

  Found = FindPath(Unit, Scope, First, Last, Member, Offset)
  If (Found = 0) Then Exit Function
  If (Member <> 0) Then
    Holds = Member
  ElseIf IsMe(Unit, First) Then
    Holds = Found
  Else
    '<module>.<variable> (Set Module2.O = X; VB6 too): the variable itself, as an assignment finds it.
    Found = FindQualifiedVariable(Unit, Scope, First, Last)
    If (Found = 0) Then Exit Function
    Holds = Found
  End If
  If (Unit.Nodes(Holds).Kind <> NODE_DIM) Then
    ReportMemberNoVariable Unit, Last, Holds
    Exit Function
  End If
  FindSetPath = Found
End Function

'Tells whether a procedure is a Function that returns an object.
Private Function IsObjectFunction(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If (Unit.Nodes(Procedure).Kind <> NODE_FUNCTION) Then Exit Function
  If (Unit.Nodes(Procedure).Link = 0) Then Exit Function
  IsObjectFunction = (Unit.Nodes(Unit.Nodes(Procedure).Link).Flags = TYPE_OBJECT)
End Function

'Tells whether a node is a variable (not an array) that holds a reference to an object.
Private Function IsObjectDim(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Node).Bounds <> 0) Then Exit Function
  IsObjectDim = (Unit.Nodes(Node).Flags = TYPE_OBJECT)
End Function

'Tells whether two NODE_CLASS nodes of a unit stand for the same class; two 0s (As Object) are the same.
Private Function IsSameClass(Unit As SourceUnit, ByVal First As Long, ByVal Other As Long) As Boolean
  If ((First = 0) And (Other = 0)) Then
    IsSameClass = True
    Exit Function
  End If
  If ((First = 0) Or (Other = 0)) Then Exit Function
  IsSameClass = (Unit.Nodes(First).Flags = Unit.Nodes(Other).Flags)
End Function

'Records that an object of the class Given (a NODE_CLASS; Token names it or the variable that holds it) cannot
'be stored into Target, a variable of another class.
Private Sub ReportOtherClass(Unit As SourceUnit, ByVal Token As Long, ByVal Given As Long, ByVal Target As Long)
  SetErrorAt Unit, Token, TokenText(Unit, Token) & " is " & ClassTitle(Unit, Given) & "; " & TokenText(Unit, Unit.Nodes(Target).Token) & " holds " & _
    ClassTitle(Unit, Unit.Nodes(Target).Record) & " (VB6: Type mismatch)."
End Sub

'Returns "a <class>" for a NODE_CLASS, "an object" for 0 (As Object), for messages.
Private Function ClassTitle(Unit As SourceUnit, ByVal ClassNode As Long) As String
  If (ClassNode = 0) Then
    ClassTitle = "an object"
    Exit Function
  End If
  ClassTitle = "a " & TokenText(Unit, Unit.Nodes(ClassNode).Extra)
End Function

'Records that an object (Node: the expression node that gives it) stands where no object can: it can be stored
'with Set, passed for an object parameter, compared with Is, or used through its members.
Private Sub ReportObjectValue(Unit As SourceUnit, ByVal Node As Long)
  Dim Token As Long

  Token = ExpressionStart(Unit, Node)
  If ((Unit.Nodes(Node).Kind = NODE_NAME) And (Unit.Nodes(Node).Qualifier = Token)) Then
    'A name with dots (R.First): all of it.
    SetErrorAt Unit, Token, WrittenName(Unit, Node) & " gives an object; an object can only be stored with Set (Set Y = ...), passed for an " & _
      "object parameter, compared with Is, or used through its members (X.Name) (VB6: Type mismatch)."
    Exit Sub
  End If
  SetErrorAt Unit, Token, TokenText(Unit, Token) & " gives an object; an object can only be stored with Set (Set Y = ...), passed for an " & _
    "object parameter, compared with Is, or used through its members (X.Name) (VB6: Type mismatch)."
End Sub

'Returns a name as written, with the names before it and their dots (R.Inner.First), for messages: from the
'node's Qualifier (when it has one) to its Token, every second token.
Private Function WrittenName(Unit As SourceUnit, ByVal Node As Long) As String
  Dim Part As Long
  Dim Text As String

  Part = Unit.Nodes(Node).Qualifier
  If (Part = 0) Then
    WrittenName = TokenText(Unit, Unit.Nodes(Node).Token)
    Exit Function
  End If
  Text = TokenText(Unit, Part)
  Do While (Part < Unit.Nodes(Node).Token)
    Part = (Part + 2)
    Text = Text & "." & TokenText(Unit, Part)
  Loop
  WrittenName = Text
End Function

'Returns the NODE_CLASS of the unit that a token names (a class of the program, CopyClass), or 0.
Private Function FindClassNode(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Node As Long

  Node = FirstAddedNode(Unit)
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_CLASS) And (Unit.Nodes(Node).Flags <> 0)) Then
      If (StrComp(TokenFolded(Unit, Unit.Nodes(Node).Extra), TokenFolded(Unit, Token), vbBinaryCompare) = 0) Then
        FindClassNode = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Records "not supported yet" and returns True when a type's name that the program does not have is a class VB6
'has built in: Collection, also as VBA.Collection (Qualifier is the token in front of it, or 0).
Private Function ReportVB6ClassNotSupportedYet(Unit As SourceUnit, ByVal Qualifier As Long, ByVal Token As Long) As Boolean
  If Not TokenNameIs(Unit, Token, "collection") Then Exit Function
  If (Qualifier <> 0) Then
    If Not TokenNameIs(Unit, Qualifier, "vba") Then Exit Function
  End If
  SetErrorAt Unit, Token, "VB6's Collection is not supported yet."
  ReportVB6ClassNotSupportedYet = True
End Function

'Gives Target a NODE_CLASS for the class Source (a class of the program, Source may be Target itself), so
'Target can declare variables of it (Dim X As Class1). Its members are copied later (CopyClassMembers).
Public Sub CopyClass(Target As SourceUnit, Source As SourceUnit)
  Dim Node As Long

  Node = AddNode(Target, NODE_CLASS, 1, Target.Root)
  Target.Nodes(Node).Flags = Source.Index
  Target.Nodes(Node).Extra = AddNameToken(Target, Source.ModuleName, 0, 0)
  Target.Nodes(Node).Origin = Source.Root
End Sub

'Returns Target's NODE_CLASS of the class Source's NODE_CLASS ClassNode stands for, or 0 for 0 (As Object).
Private Function ClassInTarget(Target As SourceUnit, Source As SourceUnit, ByVal ClassNode As Long) As Long
  If (ClassNode = 0) Then Exit Function
  ClassInTarget = ClassNodeOf(Target, Source.Nodes(ClassNode).Flags)
End Function

'Returns Target's NODE_CLASS of the class in the unit numbered ClassUnit (CopyClass), or 0.
Private Function ClassNodeOf(Target As SourceUnit, ByVal ClassUnit As Long) As Long
  Dim Node As Long

  Node = FirstAddedNode(Target)
  Do While (Node <> 0)
    If (Target.Nodes(Node).Kind = NODE_CLASS) Then
      If (Target.Nodes(Node).Flags = ClassUnit) Then
        ClassNodeOf = Node
        Exit Function
      End If
    End If
    Node = Target.Nodes(Node).NextSibling
  Loop
End Function

'Copies the Public members of the class Source (its procedures and fields, declarations checked and fields
'laid out: CheckClassFields) under Target's NODE_CLASS of it, so Target reaches them through objects (X.Name,
'X.Run). Its Private members are not copied: they are no members of its objects (VB6: Method or data member
'not found).
Public Sub CopyClassMembers(Target As SourceUnit, Source As SourceUnit)
  Dim Group As Long
  Dim Node As Long
  Dim Copy As Long
  Dim IsPublic As Boolean

  Group = ClassNodeOf(Target, Source.Index)
  If (Group = 0) Then Exit Sub
  Node = Source.Nodes(Source.Root).FirstChild
  Do While (Node <> 0)
    IsPublic = False
    If IsProcedure(Source, Node) Then
      IsPublic = Not TokenIs(Source, Source.Nodes(Node).Token, "private")
    ElseIf (Source.Nodes(Node).Kind = NODE_DIM) Then
      IsPublic = (Source.Nodes(Node).Link = VARIABLE_PUBLIC)
    End If
    If IsPublic Then
      Copy = CopyDeclaration(Target, Source, Node, Group)
      If (Source.DefaultMember <> 0) Then
        'The class's default member (Attribute <name>.VB_UserMemId = 0): its first copy of the name, in the group's
        'Member (DefaultMemberOf).
        If (Target.Nodes(Group).Member = 0) Then
          If (StrComp(TokenFolded(Source, DeclarationName(Source, Node)), TokenFolded(Source, Source.DefaultMember), vbBinaryCompare) = 0) Then Target.Nodes(Group).Member = Copy
        End If
      End If
    End If
    Node = Source.Nodes(Node).NextSibling
  Loop
End Sub

'Returns the default member of the class ClassNode (a NODE_CLASS; its copy of the member VB6 marks with
'Attribute <name>.VB_UserMemId = 0, CopyClassMembers), or 0 for a class without one and for an object whose class is
'known only when the program runs.
Private Function DefaultMemberOf(Unit As SourceUnit, ByVal ClassNode As Long) As Long
  If (ClassNode = 0) Then Exit Function
  If (Unit.Nodes(ClassNode).Kind <> NODE_CLASS) Then Exit Function
  DefaultMemberOf = Unit.Nodes(ClassNode).Member
End Function

'Returns the copy under a NODE_CLASS of the member a token names (CopyClassMembers), or 0: a variable, a
'Sub, a Function or a Property Get, never a Property Let or Set (FindClassAccessor).
Private Function FindClassMember(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Token As Long) As Long
  FindClassMember = FindClassAccessor(Unit, ClassNode, Token, 0)
End Function

'Returns the copy under a NODE_CLASS of the member a token names whose Accessor is the one given
'(PROPERTY_LET, PROPERTY_SET; 0 or PROPERTY_GET for any other member), or 0.
Private Function FindClassAccessor(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Token As Long, ByVal Accessor As Long) As Long
  Dim Node As Long
  Dim Folded As String

  If (ClassNode = 0) Then Exit Function
  If IsLateGroup(Unit, ClassNode) Then
    'An object whose class is known only when the program runs: a member found by name then; a store's Let or Set
    'takes the value (ResolveStoreTarget counts the arguments again).
    If (Accessor = PROPERTY_LET) Then
      FindClassAccessor = LateMember(Unit, Token, LATE_LET, 1)
    ElseIf (Accessor = PROPERTY_SET) Then
      FindClassAccessor = LateMember(Unit, Token, LATE_SET, 1)
    Else
      FindClassAccessor = LateMember(Unit, Token, LATE_VALUE, 0)
    End If
    Exit Function
  End If
  Folded = TokenFolded(Unit, Token)
  Node = Unit.Nodes(ClassNode).FirstChild
  Do While (Node <> 0)
    If (StrComp(AccessorSuffix(Unit.Nodes(Node).Accessor), AccessorSuffix(Accessor), vbBinaryCompare) = 0) Then
      If (StrComp(TokenFolded(Unit, DeclarationName(Unit, Node)), Folded, vbBinaryCompare) = 0) Then
        FindClassAccessor = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Returns the unit's NODE_CLASS for the objects whose class is known only when the program runs (an object As
'Object, a Variant's object): Flags 0 (no class module), made the first time. Its members are made as they are
'used (LateMember).
Public Function LateGroup(Unit As SourceUnit) As Long
  Dim Node As Long

  Node = FirstAddedNode(Unit)
  Do While (Node <> 0)
    If IsLateGroup(Unit, Node) Then
      LateGroup = Node
      Exit Function
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Node = AddNode(Unit, NODE_CLASS, 1, Unit.Root)
  Unit.Nodes(Node).Extra = AddNameToken(Unit, "Object", 0, 0)
  LateGroup = Node
End Function

'Tells whether a node is the unit's NODE_CLASS of late binding (LateGroup).
Public Function IsLateGroup(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_CLASS) Then Exit Function
  IsLateGroup = (Unit.Nodes(Node).Flags = 0)
End Function

'Returns the NODE_CLASS whose members an object of the class ClassNode has: the class's, or for 0 (As Object)
'the group of late binding.
Private Function MemberGroup(Unit As SourceUnit, ByVal ClassNode As Long) As Long
  If (ClassNode = 0) Then MemberGroup = LateGroup(Unit) Else MemberGroup = ClassNode
End Function

'Tells whether a node is a member reached by late binding (LateMember).
Public Function IsLateMember(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  IsLateMember = IsLateGroup(Unit, Unit.Nodes(Node).Parent)
End Function

'Returns how a late member (LateMember) reaches its object's member: LATE_VALUE, LATE_CALL, LATE_LET or LATE_SET.
Public Function LateRequest(Unit As SourceUnit, ByVal Node As Long) As Long
  LateRequest = CLng(Unit.Nodes(Node).Value)
End Function

'Returns the member, found by its name (Token) when the program runs, of an object whose class is not known
'before (late binding), reached in the way Request says with Count arguments: a procedure under the unit's
'LateGroup that takes each argument as a ByRef Variant (a variable passed itself is linked, so the member can
'change it, as in VB6) and gives a Variant (LATE_VALUE, LATE_CALL; a Function), or that takes the value as its
'last argument (LATE_LET, LATE_SET; a Property Let or Set). One node for each name, request and count
'(modEmit writes the procedure: it passes the arguments on to the object's class, modLate).
Public Function LateMember(Unit As SourceUnit, ByVal Token As Long, ByVal Request As Long, ByVal Count As Long) As Long
  Dim Group As Long
  Dim Node As Long
  Dim Child As Long
  Dim Index As Long
  Dim Folded As String
  Dim VariantRecord As Long

  Group = LateGroup(Unit)
  Folded = TokenFolded(Unit, Token)
  Node = Unit.Nodes(Group).FirstChild
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Flags = Count) And (LateRequest(Unit, Node) = Request)) Then
      If (StrComp(TokenFolded(Unit, Unit.Nodes(Node).Extra), Folded, vbBinaryCompare) = 0) Then
        LateMember = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  VariantRecord = FindVariantRecord(Unit)
  If ((Request = LATE_LET) Or (Request = LATE_SET)) Then
    Node = AddNode(Unit, NODE_SUB, Token, Group)
    If (Request = LATE_LET) Then Unit.Nodes(Node).Accessor = PROPERTY_LET Else Unit.Nodes(Node).Accessor = PROPERTY_SET
  Else
    Node = AddNode(Unit, NODE_FUNCTION, Token, Group)
  End If
  Unit.Nodes(Node).Extra = Token
  Unit.Nodes(Node).Flags = Count
  Unit.Nodes(Node).Value = CStr(Request)
  For Index = 1 To Count
    Child = AddNode(Unit, NODE_DIM, AddNameToken(Unit, "Argument" & CStr(Index), 0, 0), Node)
    Unit.Nodes(Child).Flags = TYPE_RECORD
    Unit.Nodes(Child).Record = VariantRecord
    Unit.Nodes(Child).Link = PARAMETER_BYREF
    Unit.Nodes(Child).Extra = AddNameToken(Unit, "Variant", 0, 0)
  Next Index
  If (Unit.Nodes(Node).Kind = NODE_FUNCTION) Then
    Child = AddNode(Unit, NODE_DIM, Token, Node)
    Unit.Nodes(Child).Flags = TYPE_RECORD
    Unit.Nodes(Child).Record = VariantRecord
    Unit.Nodes(Child).Extra = AddNameToken(Unit, "Variant", 0, 0)
    Unit.Nodes(Node).Link = Child
  End If
  LateMember = Node
End Function

'Returns the late member (LateMember) a call through an object As Object or a Variant (CallNode; Token: the
'member's name) reaches: called as a statement, or read as a value, with as many arguments as it has. Returns
'0 after recording that an argument is named or left out before others (not supported yet).
Private Function LateCallMember(Unit As SourceUnit, ByVal CallNode As Long, ByVal Token As Long) As Long
  Dim Request As Long

  If Not CheckLateArguments(Unit, CallNode, Token) Then Exit Function
  If (Unit.Nodes(CallNode).Flags = 1) Then Request = LATE_CALL Else Request = LATE_VALUE
  LateCallMember = LateMember(Unit, Token, Request, CountArguments(Unit, CallNode))
End Function

'Checks the arguments of a call or store through an object As Object or a Variant (CallNode; Token: the
'member's name): none named, none left out before others (not supported yet). Returns False after recording
'an error.
Private Function CheckLateArguments(Unit As SourceUnit, ByVal CallNode As Long, ByVal Token As Long) As Boolean
  Dim Argument As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, "Named arguments in a call through an object As Object or a Variant (late binding, ." & TokenText(Unit, Token) & _
        ") are not supported yet."
      Exit Function
    End If
    If (Unit.Nodes(Argument).FirstChild = 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "Leaving out an argument before others in a call through an object As Object or a Variant (late binding, ." & _
        TokenText(Unit, Token) & ") is not supported yet."
      Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckLateArguments = True
End Function

'Tells whether the object a call of a late member (LateMember) is made with is held in a Variant (V.Name,
'R.V.Name, Module1.V.Name; not an object As Object): Found is the Dim FindPath returned for the call's name,
'written from First to Last (the member).
Private Function IsHeldInVariant(Unit As SourceUnit, Scope As NameScope, ByVal Found As Long, ByVal First As Long, ByVal Last As Long) As Boolean
  Dim Member As Long
  Dim Offset As Long
  Dim Holder As Long

  If ((Last - 2) = First) Then
    IsHeldInVariant = IsVariantDim(Unit, Found)
    Exit Function
  End If
  Holder = FindPath(Unit, Scope, First, (Last - 2), Member, Offset)
  If (Member <> 0) Then Holder = Member
  If (Holder = 0) Then Exit Function
  IsHeldInVariant = IsVariantDim(Unit, Holder)
End Function

'Tells whether a node is a single Variant (not an array) whose object's members a program reaches by late
'binding: any but the library's module Variants, which reads a Variant's own parts (Kind, Number, Text).
Private Function IsLateVariant(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If Not IsVariantDim(Unit, Node) Then Exit Function
  IsLateVariant = Not ((Unit.Index >= Unit.FirstLibrary) And (FoldName(Unit.ModuleName) = "variants"))
End Function

'Tells whether a node is a member of a class reached through an object (a copy under a NODE_CLASS).
Public Function IsClassMember(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Parent = 0) Then Exit Function
  IsClassMember = (Unit.Nodes(Unit.Nodes(Node).Parent).Kind = NODE_CLASS)
End Function

'Checks what a class may declare (Unit.IsClass), as VB6 allows it in a class module: Class_Initialize and
'Class_Terminate are Subs without parameters; no Public constant, array, Declare or Type (VB6: Constants,
'fixed-length strings, arrays, user-defined types and Declare statements not allowed as Public members of
'object modules); no Main. Returns False after recording an error.
Public Function CheckClassRules(Unit As SourceUnit) As Boolean
  Dim Node As Long
  Dim Name As String

  If Not Unit.IsClass Then
    CheckClassRules = True
    Exit Function
  End If
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If IsProcedure(Unit, Node) Then
      Name = TokenFolded(Unit, Unit.Nodes(Node).Extra)
      If ((Name = "class_initialize") Or (Name = "class_terminate")) Then
        If ((Unit.Nodes(Node).Kind <> NODE_SUB) Or (Unit.Nodes(Node).Flags <> 0)) Then
          SetErrorAt Unit, Unit.Nodes(Node).Extra, TokenText(Unit, Unit.Nodes(Node).Extra) & " is a Sub without parameters (VB6: Procedure declaration does not match description of event or procedure having the same name)."
          Exit Function
        End If
      ElseIf (Name = "main") Then
        SetErrorAt Unit, Unit.Nodes(Node).Extra, "A class cannot have the program's Main; Main belongs in a module (Module= in the project)."
        Exit Function
      End If
      If (Unit.Nodes(Unit.Nodes(Node).LastChild).Kind = NODE_LIBRARY) And Not TokenIs(Unit, Unit.Nodes(Node).Token, "private") Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "A Declare in a class must be Private (VB6: Declare statements not allowed as Public members of object modules)."
        Exit Function
      End If
    ElseIf (Unit.Nodes(Node).Kind = NODE_CONST) And (Unit.Nodes(Node).Link = VARIABLE_PUBLIC) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, "A constant in a class must be Private (VB6: Constants ... not allowed as Public members of object modules)."
      Exit Function
    ElseIf (Unit.Nodes(Node).Kind = NODE_DIM) And (Unit.Nodes(Node).Link = VARIABLE_PUBLIC) And (Unit.Nodes(Node).Bounds <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, "An array in a class must be Private (VB6: Arrays ... not allowed as Public members of object modules)."
      Exit Function
    ElseIf (Unit.Nodes(Node).Kind = NODE_TYPE) And (Unit.Nodes(Node).Link = VARIABLE_PUBLIC) Then
      SetErrorAt Unit, Unit.Nodes(Node).Extra, "A Type in a class must be Private (VB6: Cannot define a Public user-defined type within a private object module)."
      Exit Function
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckClassRules = True
End Function

'Checks what an object of a class can hold so far (Unit.IsClass, after its types are known): a variable of a
'user-defined type is Private (a Variant may be Public). Its fields, and the Static variables of its
'procedures (each object has its own, as in VB6), are laid out once the sizes of arrays and records are known
'(LayoutClasses). Returns False after recording an error.
Public Function CheckClassFields(Unit As SourceUnit) As Boolean
  If Unit.IsClass Then
    CheckClassFields = CheckClassFieldTypes(Unit)
  Else
    CheckClassFields = True
  End If
End Function

'Lays out the fields of every class (LayoutClass), after the constants, array bounds and Types are worked out
'(EvaluateAllConstants), and gives each copy of a Public field in another module (CopyClassMembers) its place.
Public Sub LayoutClasses(Units() As SourceUnit, ByVal Count As Long)
  Dim Index As Long
  Dim Other As Long
  Dim Group As Long
  Dim Node As Long

  For Index = 1 To Count
    If Units(Index).IsClass Then LayoutClass Units(Index), False
  Next Index
  For Index = 1 To Count
    For Other = 1 To Count
      If Units(Other).IsClass Then
        Group = ClassNodeOf(Units(Index), Units(Other).Index)
        If (Group <> 0) Then
          Node = Units(Index).Nodes(Group).FirstChild
          Do While (Node <> 0)
            If (Units(Index).Nodes(Node).Kind = NODE_DIM) Then Units(Index).Nodes(Node).Offset = Units(Other).Nodes(Units(Index).Nodes(Node).Origin).Offset
            Node = Units(Index).Nodes(Node).NextSibling
          Loop
        End If
      End If
    Next Other
  Next Index
End Sub

'Lays out the Static variables of every class's procedures after its fields (LayoutClass), once the procedures
'are checked and the types of their variables are known (CheckModule). Each object has its own (VB6).
Public Sub LayoutClassStatics(Units() As SourceUnit, ByVal Count As Long)
  Dim Index As Long

  For Index = 1 To Count
    If Units(Index).IsClass Then LayoutClass Units(Index), True
  Next Index
End Sub

'Lays out the PerThread variables of every standard module (T43) in each thread's context, after the
'context's own fields (CONTEXT_FIXED bytes, modEmit), as LayoutClass lays out fields: each at a multiple of its
'alignment. Its place goes in its Dim's PerThread, and in the copies other modules have of it. Returns the
'size of a thread's context, a multiple of 16.
Public Function LayoutPerThread(Units() As SourceUnit, ByVal Count As Long) As Long
  Dim Index As Long
  Dim Node As Long
  Dim Group As Long
  Dim Size As Long
  Dim Alignment As Long
  Dim Total As Long

  Total = CONTEXT_FIXED
  For Index = 1 To Count
    If Not Units(Index).IsClass Then
      Node = Units(Index).Nodes(Units(Index).Root).FirstChild
      Do While (Node <> 0)
        If (Units(Index).Nodes(Node).Kind = NODE_DIM) Then
          If (Units(Index).Nodes(Node).PerThread <> 0) Then
            If (Units(Index).Nodes(Node).Flags = TYPE_RECORD) Then
              Alignment = Units(Index).Nodes(Units(Index).Nodes(Node).Record).Offset
              Size = Units(Index).Nodes(Units(Index).Nodes(Node).Record).Size
            Else
              Alignment = (TypeBits(Units(Index).Nodes(Node).Flags) \ 8)
              Size = Alignment
            End If
            If (Units(Index).Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
              Alignment = 8
              Size = 8
            ElseIf (Units(Index).Nodes(Node).Bounds <> 0) Then
              'A fixed array, aligned as a module's (EmitLastingVariable: 16).
              Alignment = 16
              Size = Units(Index).Nodes(Node).Size
            End If
            If (Alignment < 1) Then Alignment = 1
            Total = RoundUp(Total, Alignment)
            Units(Index).Nodes(Node).PerThread = Total
            Total = (Total + Size)
          End If
        End If
        Node = Units(Index).Nodes(Node).NextSibling
      Loop
    End If
  Next Index
  For Index = 1 To Count
    Group = FirstAddedNode(Units(Index))
    Do While (Group <> 0)
      If (Units(Index).Nodes(Group).Kind = NODE_FOREIGN) Then
        Node = Units(Index).Nodes(Group).FirstChild
        Do While (Node <> 0)
          If (Units(Index).Nodes(Node).Kind = NODE_DIM) Then
            If (Units(Index).Nodes(Node).PerThread <> 0) Then
              Units(Index).Nodes(Node).PerThread = Units(Units(Index).Nodes(Group).Flags).Nodes(Units(Index).Nodes(Node).Origin).PerThread
            End If
          End If
          Node = Units(Index).Nodes(Node).NextSibling
        Loop
      End If
      Group = Units(Index).Nodes(Group).NextSibling
    Loop
  Next Index
  LayoutPerThread = RoundUp(Total, 16)
End Function

'Lays out the fields of a class (its module variables; with Statics, the Static variables of its procedures
'after them: NextClassField) after the object's header (OBJECT_HEADER bytes: its class's table, its count and
'two links, modEmit), each at a multiple of its alignment: a single value its size, a record (also a Variant)
'its Type's, a fixed array its element's (it takes all its bytes), a dynamic array 8 (the address of its block).
'Its offset goes in its Dim's Offset, the object's size in the root's Size.
Private Sub LayoutClass(Unit As SourceUnit, ByVal Statics As Boolean)
  Dim Node As Long
  Dim Size As Long
  Dim Alignment As Long
  Dim Total As Long
  Dim IsStatic As Boolean

  If Statics Then
    Total = Unit.Nodes(Unit.Root).Size
  Else
    Total = OBJECT_HEADER
  End If
  Node = NextClassField(Unit, 0)
  Do While (Node <> 0)
    IsStatic = (Unit.Nodes(Node).Parent <> Unit.Root)
    If (IsStatic = Statics) Then
      If (Unit.Nodes(Node).Flags = TYPE_RECORD) Then
        Alignment = Unit.Nodes(Unit.Nodes(Node).Record).Offset
        Size = Unit.Nodes(Unit.Nodes(Node).Record).Size
      Else
        Alignment = (TypeBits(Unit.Nodes(Node).Flags) \ 8)
        Size = Alignment
      End If
      If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
        Alignment = 8
        Size = 8
      ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
        Size = Unit.Nodes(Node).Size
      End If
      Total = RoundUp(Total, Alignment)
      Unit.Nodes(Node).Offset = Total
      Total = (Total + Size)
    End If
    Node = NextClassField(Unit, Node)
  Loop
  Unit.Nodes(Unit.Root).Size = RoundUp(Total, 8)
End Sub

'Checks the fields of a class (CheckClassFields). Returns False after recording an error.
Private Function CheckClassFieldTypes(Unit As SourceUnit) As Boolean
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If ((Unit.Nodes(Node).Flags = TYPE_RECORD) And (Unit.Nodes(Node).Link = VARIABLE_PUBLIC)) Then
        If Not IsVariantRecord(Unit, Unit.Nodes(Node).Record) Then
          SetErrorAt Unit, Unit.Nodes(Node).Token, "A variable of a user-defined type in a class must be Private (VB6: Constants, fixed-length strings, arrays, user-defined types ... not allowed as Public members of object modules)."
          Exit Function
        End If
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  CheckClassFieldTypes = True
End Function

'Tells whether a store (a NODE_ASSIGNMENT not checked yet) is a Line Input # statement: its value is the call
'of the library's FileLineInput that modParser's ParseLineInput made.
Private Function IsLineInputStore(Unit As SourceUnit, ByVal Statement As Long) As Boolean
  Dim Value As Long

  Value = Unit.Nodes(Statement).Extra
  If (Value = 0) Then Exit Function
  If (Unit.Nodes(Value).Kind <> NODE_CALL) Then Exit Function
  IsLineInputStore = (Unit.Nodes(Value).Bounds = -FILE_LINE_INPUT)
End Function

'Checks the target of a Line Input # statement (Statement, checked as a store): a String or a Variant, as VB6
'wants (else it refuses the program: Type mismatch, measured 2026-12-15); a Property's Let takes the line as
'any store gives it a String. Returns False after recording an error.
Private Function CheckLineInputTarget(Unit As SourceUnit, ByVal Statement As Long) As Boolean
  Dim Target As Long
  Dim TargetType As Long

  If (Unit.Nodes(Statement).Kind = NODE_CALL_STATEMENT) Then
    CheckLineInputTarget = True
    Exit Function
  End If
  If (Unit.Nodes(Statement).Index <> 0) Then Target = Unit.Nodes(Statement).Index Else Target = Statement
  TargetType = ReferenceType(Unit, Target)
  If (TargetType = TYPE_STRING) Then
    CheckLineInputTarget = True
  ElseIf (TargetType = TYPE_RECORD) Then
    CheckLineInputTarget = IsVariantRecord(Unit, ReferenceRecord(Unit, Target))
  End If
  If Not CheckLineInputTarget Then
    SetErrorAt Unit, FirstToken(Unit, Statement), "Line Input # reads a line of text into a String or a Variant, not into this variable's type " & _
      "(VB6: Type mismatch)."
  End If
End Function

'Checks <target> = <value>: the target is a variable the procedure can see (not a constant), or UBE's Err
'(Err = n, Err.Number = n; the statement becomes a NODE_ERR_SET). Links the statement to the variable and
'checks the value. Returns False after recording an error.
Private Function CheckAssignment(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim Target As Long
  Dim Token As Long
  Dim TargetType As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Value As Long
  Dim Ok As Boolean
  Dim Handled As Boolean

  If Not ResolveStoreTarget(Unit, Scope, Statement, PROPERTY_LET, Handled) Then Exit Function
  If Handled Then
    CheckAssignment = True
    Exit Function
  End If
  If (Unit.Nodes(Statement).Index <> 0) Then
    CheckAssignment = CheckElementAssignment(Unit, Scope, Statement)
    Exit Function
  End If
  Token = Unit.Nodes(Statement).Token
  If (Unit.Nodes(Statement).Qualifier <> 0) Then
    If IsBuiltIn(Unit, Scope, Unit.Nodes(Statement).Qualifier, "err") Then
      If (TokenNameIs(Unit, Token, "description") Or TokenNameIs(Unit, Token, "source") Or TokenNameIs(Unit, Token, "helpfile")) Then
        'A description of the program's own (owner, 2026-12-10: "allow for full customization"), a source or
        'a help file (owner, 2026-12-18).
        Unit.Nodes(Statement).Kind = NODE_ERR_TEXT_SET
        If TokenNameIs(Unit, Token, "source") Then
          Unit.Nodes(Statement).Link = ERR_MEMBER_SOURCE
        ElseIf TokenNameIs(Unit, Token, "helpfile") Then
          Unit.Nodes(Statement).Link = ERR_MEMBER_HELP_FILE
        Else
          Unit.Nodes(Statement).Link = ERR_MEMBER_DESCRIPTION
        End If
        CheckAssignment = CheckErrText(Unit, Scope, Statement, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra)
        Exit Function
      End If
      If TokenNameIs(Unit, Token, "helpcontext") Then
        Unit.Nodes(Statement).Link = ERR_MEMBER_HELP_CONTEXT
      Else
        If Not IsErrMember(Unit, Token, "number", "assignment") Then Exit Function
        Unit.Nodes(Statement).Link = ERR_MEMBER_NUMBER
      End If
      Unit.Nodes(Statement).Kind = NODE_ERR_SET
    ElseIf IsBuiltIn(Unit, Scope, Unit.Nodes(Statement).Qualifier, "lasterror") Then
      ReportLastErrorReadOnly Unit, Unit.Nodes(Statement).Qualifier
      Exit Function
    Else
      If HasError(Unit) Then Exit Function
      Target = FindPath(Unit, Scope, Unit.Nodes(Statement).Qualifier, Token, Member, Offset)
      If (Target = 0) Then Exit Function
      If (Member = 0) And IsMe(Unit, Unit.Nodes(Statement).Qualifier) Then
        'Me.<field>: the field itself.
        If (Unit.Nodes(Target).Kind <> NODE_DIM) Then
          ReportMemberNoVariable Unit, Token, Target
          Exit Function
        End If
      ElseIf (Member = 0) Then
        '<module>.<name>: only a variable can be given a value.
        Target = FindQualifiedVariable(Unit, Scope, Unit.Nodes(Statement).Qualifier, Token)
        If (Target = 0) Then Exit Function
      ElseIf (Unit.Nodes(Member).Kind <> NODE_DIM) Then
        ReportMemberNoVariable Unit, Token, Member
        Exit Function
      Else
        Unit.Nodes(Statement).Member = Member
        Unit.Nodes(Statement).Offset = Offset
      End If
    End If
  Else
    Target = FindVariable(Unit, Scope, Token)
    If (Target = 0) Then
      If HasError(Unit) Then Exit Function
      If IsBuiltIn(Unit, Scope, Token, "err") Then
        Unit.Nodes(Statement).Kind = NODE_ERR_SET
      ElseIf IsBuiltIn(Unit, Scope, Token, "waserror") Then
        SetErrorAt Unit, Token, "WasError can only be read; it cannot be given a value. Err.Clear clears it."
        Exit Function
      ElseIf IsBuiltIn(Unit, Scope, Token, "lasterror") Then
        ReportLastErrorReadOnly Unit, Token
        Exit Function
      ElseIf (Unit.Nodes(Statement).Bounds <> 0) Then
        'Date = X, Time = X, Date$ = X, Time$ = X: the PC's clock, when the name is the library's.
        CheckAssignment = CheckClockSetting(Unit, Scope, Statement)
        Exit Function
      Else
        If Not HasError(Unit) Then ReportNotVariable Unit, Scope, Token
        Exit Function
      End If
    ElseIf (Unit.Nodes(Target).Kind = NODE_CONST) Then
      ReportConstantChanged Unit, Token
      Exit Function
    End If
  End If
  If (Target = 0) Then
    TargetType = TYPE_LONG
  Else
    'A whole array, also one in a record (R.V = X.V).
    If (Unit.Nodes(Statement).Member <> 0) Then Member = Unit.Nodes(Statement).Member Else Member = Target
    If (Unit.Nodes(Member).Bounds <> 0) Then
      CheckAssignment = CheckArrayAssignment(Unit, Scope, Statement, Target, Member)
      Exit Function
    End If
    If (Unit.Nodes(Member).Flags = TYPE_OBJECT) Then
      If (DefaultMemberOf(Unit, ObjectGroupOf(Unit, Member)) <> 0) Then
        'Its class has a default member, which VB6 gives the value (H.K = 5; measured 2026-12-21).
        ReportDefaultStore Unit, Token, WrittenName(Unit, Statement) & " holds an object", ObjectGroupOf(Unit, Member), PROPERTY_LET, 0, "it holds"
        Exit Function
      End If
      SetErrorAt Unit, Token, WrittenName(Unit, Statement) & " holds an object: it is given one with Set (Set " & WrittenName(Unit, Statement) & _
        " = <object>), as in VB6."
      Exit Function
    End If
    Unit.Nodes(Statement).Link = Target
    TargetType = ReferenceType(Unit, Statement)
    If (TargetType = TYPE_STRING) Then
      'A String takes a String; a number or a Boolean becomes one (any store converts, owner 2026-12-09).
      Value = Unit.Nodes(Statement).Extra
      Scope.StringValue = Value
      Scope.VariantRead = TYPE_STRING
      CheckAssignment = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
      Scope.StringValue = 0
      If Not CheckAssignment Then Exit Function
      If Not IsStringNode(Unit, Value) Then CheckAssignment = MarkToString(Unit, Scope, Statement, Value)
      Exit Function
    ElseIf (TargetType = TYPE_RECORD) Then
      If IsVariantRecord(Unit, ReferenceRecord(Unit, Statement)) Then
        CheckAssignment = CheckVariantStore(Unit, Scope, Statement)
        Exit Function
      End If
      'A whole record: the value must be a record of the same Type (a name, a Function's record, members). A String
      'is let through, to get the message below (until 0.0.282 it got the one for a String where a number is needed).
      Value = Unit.Nodes(Statement).Extra
      Scope.RecordValue = Value
      Scope.StringValue = Value
      CheckAssignment = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
      Scope.RecordValue = 0
      Scope.StringValue = 0
      If Not CheckAssignment Then Exit Function
      If (ReferenceType(Unit, Value) = TYPE_RECORD) Then
        If IsSameRecord(Unit, ReferenceRecord(Unit, Value), ReferenceRecord(Unit, Statement)) Then
          'A record's Strings are copied with it.
          If RecordHasStrings(Unit, ReferenceRecord(Unit, Statement)) Then CheckAssignment = RequireStrings(Unit, Scope, FirstToken(Unit, Statement))
          Exit Function
        End If
      End If
      SetErrorAt Unit, FirstToken(Unit, Statement), FirstName(Unit, FirstToken(Unit, Statement)) & " is a record (" & _
        TokenText(Unit, Unit.Nodes(ReferenceRecord(Unit, Statement)).Extra) & "); only a record of that Type can be stored in it (VB6: Type mismatch)."
      CheckAssignment = False
      Exit Function
    End If
  End If
  'A number variable takes a String too: it is read as a number (any store converts, owner 2026-12-09).
  If (Target <> 0) Then Scope.StringValue = Unit.Nodes(Statement).Extra
  Scope.VariantRead = TargetType
  Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra)
  Scope.StringValue = 0
  If Not Ok Then Exit Function
  If (Target <> 0) Then
    If (Scope.TopKind = VALUE_STRING) Then
      Unit.Nodes(Statement).Size = CONVERT_TO_NUMBER
      CheckAssignment = CheckNumberStore(Unit, Statement, Unit.Nodes(Statement).Extra, TargetType, Scope.TopKind)
      Exit Function
    End If
  End If
  CheckAssignment = CheckNumberStore(Unit, Statement, Unit.Nodes(Statement).Extra, TargetType, Scope.TopKind)
End Function

'Checks <array> = <value> (Statement; Target: its variable, Member: the array's Dim or member). A dynamic array
'takes the name of a whole array of the same type: it gets a copy of its own (VB6, measured 2026-12-10), the
'statement becomes a NODE_ARRAY_SET. A dynamic Byte array takes a String: its characters' bytes become its
'elements, from 0 (VB6: Bytes = Text, measured 2026-12-10); the statement becomes a NODE_BYTES_SET.
'Anything else is refused (VB6: Can't assign to array). Returns False after recording an error.
Private Function CheckArrayAssignment(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long, ByVal Target As Long, ByVal Member As Long) As Boolean
  Dim Value As Long
  Dim Token As Long
  Dim Ok As Boolean

  Token = Unit.Nodes(Statement).Token
  If IsParamArray(Unit, Member) Then
    ReportParamArrayChanged Unit, Token
    Exit Function
  End If
  Value = Unit.Nodes(Statement).Extra
  If (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
    Unit.Nodes(Statement).Link = Target
    Scope.StringValue = Value
    Scope.ArrayValue = Value
    Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
    Scope.StringValue = 0
    Scope.ArrayValue = 0
    If Not Ok Then Exit Function
  End If
  CheckArrayAssignment = FinishArraySet(Unit, Scope, Statement, Token, Member, Value)
End Function

'Finishes the check of <array> = <value> (Statement; Token: the array's name; Member: its Dim or member; Value:
'the value's top node, checked when the array is dynamic) as CheckArrayAssignment says; the statement becomes a
'NODE_ARRAY_SET or NODE_BYTES_SET. Returns False after recording an error.
Private Function FinishArraySet(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long, ByVal Token As Long, ByVal Member As Long, ByVal Value As Long) As Boolean
  Dim Source As Long

  If (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
    Source = ArrayCallValue(Unit, Value)
    If (Source <> 0) Then
      'A call of a Function that returns an array: the array takes the block it gives (VB6, measured
      '2026-12-13: A keeps its elements when the call fails).
      If Not IsSameElement(Unit, Source, Member) Then
        SetErrorAt Unit, FirstToken(Unit, Statement), TokenText(Unit, Token) & " is an array of " & ElementTitle(Unit, Member) & "; only an array of " & _
          ElementTitle(Unit, Member) & " can be stored in it; " & TokenText(Unit, Unit.Nodes(Value).Token) & " gives an array of " & _
          ElementTitle(Unit, Source) & " (VB6: Can't assign to array)."
        Exit Function
      End If
      Unit.Nodes(Statement).Kind = NODE_ARRAY_TAKE
      FinishArraySet = True
      Exit Function
    End If
    Source = WholeArrayOf(Unit, Value)
    If (Source <> 0) Then
      If Not IsSameElement(Unit, Source, Member) Then
        SetErrorAt Unit, FirstToken(Unit, Statement), TokenText(Unit, Token) & " is an array of " & ElementTitle(Unit, Member) & "; only an array of " & _
          ElementTitle(Unit, Member) & " can be stored in it; " & TokenText(Unit, Unit.Nodes(Value).Token) & " is an array of " & _
          ElementTitle(Unit, Source) & ArrayCopyNote(Unit, Member)
        Exit Function
      End If
      If (Unit.Nodes(Member).Flags = TYPE_STRING) Then
        If Not RequireStrings(Unit, Scope, FirstToken(Unit, Statement)) Then Exit Function
      ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
        If RecordHasStrings(Unit, Unit.Nodes(Member).Record) Then
          If Not RequireStrings(Unit, Scope, FirstToken(Unit, Statement)) Then Exit Function
        End If
      End If
      Unit.Nodes(Statement).Kind = NODE_ARRAY_SET
      FinishArraySet = True
      Exit Function
    End If
    If IsUnreadVariant(Unit, Value) Then
      'A Variant (L = V, L = Array(1, 2)): a copy of the array it holds, when that has the same type (VB6,
      'measured 2026-12-14: else error 13 and L is kept). Size: the VarType it must have.
      Unit.Nodes(Statement).Size = ArrayVarType(Unit, Member, FirstToken(Unit, Statement))
      If (Unit.Nodes(Statement).Size < 0) Then Exit Function
      If Not RequireStrings(Unit, Scope, FirstToken(Unit, Statement)) Then Exit Function
      Unit.Nodes(Statement).Kind = NODE_ARRAY_SET
      FinishArraySet = True
      Exit Function
    End If
    If ((Unit.Nodes(Member).Flags = TYPE_BYTE) And IsStringNode(Unit, Value)) Then
      If Not RequireStrings(Unit, Scope, FirstToken(Unit, Statement)) Then Exit Function
      Unit.Nodes(Statement).Kind = NODE_BYTES_SET
      FinishArraySet = True
      Exit Function
    End If
    If IsFunctionValue(Unit, Member) Then
      SetErrorAt Unit, FirstToken(Unit, Statement), TokenText(Unit, Token) & " gives an array; its value is given with ReDim " & TokenText(Unit, Token) & _
        "(...) or a whole array, as in " & TokenText(Unit, Token) & " = A (VB6: Can't assign to array)."
      Exit Function
    End If
  End If
  SetErrorAt Unit, FirstToken(Unit, Statement), TokenText(Unit, Token) & " is an array; only its elements can be given a value, as in " & _
    FirstElement(Unit, Member, Token) & " = 1 (VB6: Can't assign to array). Only a dynamic Byte array takes a whole value: a String's bytes, as in B = S."
End Function

'Returns the array (its Dim, or its member in a record) that a checked expression node (Top) names as a whole,
'or 0 when it is no whole array: a name, or members whose last one is an array (T(1).V).
Private Function WholeArrayOf(Unit As SourceUnit, ByVal Top As Long) As Long
  If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
    If ((Unit.Nodes(Top).Holder = 0) And (Unit.Nodes(Top).Index = 0) And (Unit.Nodes(Top).Member <> 0)) Then
      If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then WholeArrayOf = Unit.Nodes(Top).Member
    End If
    Exit Function
  End If
  If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
  If (Unit.Nodes(Top).Member <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then WholeArrayOf = Unit.Nodes(Top).Member
  ElseIf (Unit.Nodes(Top).Link <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Top).Link).Kind = NODE_DIM) Then
      If (Unit.Nodes(Unit.Nodes(Top).Link).Bounds <> 0) Then WholeArrayOf = Unit.Nodes(Top).Link
    End If
  End If
End Function

'Tells whether the elements of two arrays (their Dims or members) have the same type: the same records or
'classes too.
Private Function IsSameElement(Unit As SourceUnit, ByVal First As Long, ByVal Other As Long) As Boolean
  If (Unit.Nodes(First).Flags <> Unit.Nodes(Other).Flags) Then Exit Function
  If (Unit.Nodes(First).Flags = TYPE_RECORD) Then
    IsSameElement = IsSameRecord(Unit, Unit.Nodes(First).Record, Unit.Nodes(Other).Record)
  ElseIf (Unit.Nodes(First).Flags = TYPE_OBJECT) Then
    IsSameElement = IsSameClass(Unit, Unit.Nodes(First).Record, Unit.Nodes(Other).Record)
  Else
    IsSameElement = True
  End If
End Function

'Ends the message for B = A with arrays of different element types (Member: B's Dim or member). VB6 (measured
'2026-12-16) refuses it ("Can't assign to array") for numbers, Strings and classes; with records of different
'Types it compiles it, and the program crashes.
Private Function ArrayCopyNote(Unit As SourceUnit, ByVal Member As Long) As String
  If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    ArrayCopyNote = " (VB6 compiles it, and the program crashes when it runs)."
  Else
    ArrayCopyNote = " (VB6: Can't assign to array)."
  End If
End Function

'Returns the name of the type of an array's elements (its Dim or member), for messages.
Private Function ElementTitle(Unit As SourceUnit, ByVal Copied As Long) As String
  If (Unit.Nodes(Copied).Flags = TYPE_OBJECT) Then
    'An object's class, or Object.
    If (Unit.Nodes(Copied).Record = 0) Then
      ElementTitle = "Object"
    Else
      ElementTitle = TokenText(Unit, Unit.Nodes(Unit.Nodes(Copied).Record).Extra)
    End If
  ElseIf (Unit.Nodes(Copied).Flags = TYPE_RECORD) Then
    If IsVariantRecord(Unit, Unit.Nodes(Copied).Record) Then
      ElementTitle = "Variant"
      Exit Function
    End If
    ElementTitle = TokenText(Unit, Unit.Nodes(Unit.Nodes(Copied).Record).Extra)
  Else
    ElementTitle = TypeTitle(Unit.Nodes(Copied).Flags, False)
  End If
End Function

'Marks a store of a number or Boolean (Value, just checked: Scope.TopKind) into a String (Statement: an
'assignment or an argument) as converting it, and checks the library has StringFromWhole (StringFromDouble and
'StringFromSingle for a Single or Double, StringFromCurrency for a Currency, which stays as it is: KeepAsText).
'Returns False after recording an error.
Private Function MarkToString(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long, ByVal Value As Long) As Boolean
  If (ValueType(Unit, Value) = TYPE_RECORD) Then
    If (Unit.Nodes(Value).Kind = NODE_MEMBER) Then
      ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Value).FirstChild), ReferenceRecord(Unit, Value)
    Else
      ReportRecordValue Unit, FirstToken(Unit, Value), ReferenceRecord(Unit, Value)
    End If
    Exit Function
  End If
  If Not RequireStrings(Unit, Scope, ExpressionStart(Unit, Value)) Then Exit Function
  If Not KeepAsText(Unit, Value) Then Exit Function
  If (Scope.TopKind = VALUE_BOOLEAN) Then
    Unit.Nodes(Statement).Size = CONVERT_BOOLEAN_TO_STRING
  Else
    Unit.Nodes(Statement).Size = CONVERT_TO_STRING
  End If
  MarkToString = True
End Function

'Checks the store of a number (the expression whose top node is Value, checked) into a number variable or element
'of type TargetType by an assignment (Statement): a lone number that cannot fit is refused (CheckLoneNumber), a
'String read as a Single or Double needs StringToDouble and StringToSingle; sets what the value is stored as
'(SetStoreWanted; Kind: the value's VALUE_). Returns False after recording an error.
Private Function CheckNumberStore(Unit As SourceUnit, ByVal Statement As Long, ByVal Value As Long, ByVal TargetType As Long, ByVal Kind As Long) As Boolean
  If (Unit.Nodes(Statement).Size = CONVERT_TO_NUMBER) Then
    If (TargetType = TYPE_DATE) Then
      If Not RequireDateText(Unit, ExpressionStart(Unit, Value)) Then Exit Function
    ElseIf IsFloatType(TargetType) Then
      If Not RequireFloatText(Unit, ExpressionStart(Unit, Value)) Then Exit Function
    ElseIf (TargetType = TYPE_CURRENCY) Then
      If Not RequireCurrencyText(Unit, ExpressionStart(Unit, Value)) Then Exit Function
    ElseIf (TargetType = TYPE_LONG128) Then
      If Not RequireLong128Text(Unit, ExpressionStart(Unit, Value)) Then Exit Function
    End If
    CheckNumberStore = True
    Exit Function
  End If
  SetStoreWanted Unit, Value, TargetType, Kind
  CheckNumberStore = CheckLoneNumber(Unit, Value, TargetType)
End Function

'Checks <Variant> = <value> (Statement, its target checked): another Variant is copied as a record is; Empty
'or Null alone makes it Empty or Null; any other value (a number, a Boolean, a String) is checked and the
'statement is marked CONVERT_TO_VARIANT, with the VarType the value gets in its Length (VariantKindOf). A
'record of another Type is refused. Returns False after recording an error.
Private Function CheckVariantStore(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim First As Long
  Dim Value As Long
  Dim Word As Long
  Dim Ok As Boolean

  First = Unit.Nodes(Statement).Flags
  Value = Unit.Nodes(Statement).Extra
  Word = VARIANT_LONG
  If IsEmptyOrNull(Unit, Scope, Value) Then
    'Nothing to work out: the value node becomes a plain 0.
    If TokenIs(Unit, Unit.Nodes(Value).Token, "null") Then Word = VARIANT_NULL Else Word = VARIANT_EMPTY
    Unit.Nodes(Value).Kind = NODE_BOOLEAN
    Unit.Nodes(Value).Flags = 0
  ElseIf HasError(Unit) Then
    Exit Function
  End If
  Scope.RecordValue = Value
  Scope.StringValue = Value
  Scope.VariantValue = Value
  'A whole array, or the array a Function gives, too (MarkVariantStore).
  Scope.ArrayValue = Value
  Ok = CheckExpression(Unit, Scope, First, Value)
  Scope.RecordValue = 0
  Scope.StringValue = 0
  Scope.VariantValue = 0
  Scope.ArrayValue = 0
  If Not Ok Then Exit Function
  CheckVariantStore = MarkVariantStore(Unit, Scope, Statement, Value, Word)
End Function

'Marks the store of a checked value (Value: its top node) into a Variant (Statement: an assignment to a
'variable or an element) as CheckVariantStore says; Word is VARIANT_EMPTY or VARIANT_NULL when the value is
'that word alone (made a plain 0), else VARIANT_LONG. Returns False after recording an error.
Private Function MarkVariantStore(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long, ByVal Value As Long, ByVal Word As Long) As Boolean
  Dim Kind As Long

  If (Word = VARIANT_LONG) Then Kind = VariantArrayKind(Unit, Value)
  If (Kind < 0) Then Exit Function
  If (Kind > 0) Then
    'A whole array, or the array a Function gives: the Variant holds a copy of its own, or that array.
    Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT
    Unit.Nodes(Statement).Length = Kind
  ElseIf (Word <> VARIANT_LONG) Then
    Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT
    Unit.Nodes(Statement).Length = Word
  ElseIf (ReferenceType(Unit, Value) = TYPE_RECORD) Then
    If Not IsVariantRecord(Unit, ReferenceRecord(Unit, Value)) Then
      SetErrorAt Unit, ExpressionStart(Unit, Value), FirstName(Unit, FirstToken(Unit, Statement)) & " is a Variant; a record (" & _
        TokenText(Unit, Unit.Nodes(ReferenceRecord(Unit, Value)).Extra) & ") cannot be stored in it (VB6: Only user-defined types defined in " & _
        "public object modules can be coerced to or from a variant)."
      Exit Function
    End If
  Else
    Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT
    Unit.Nodes(Statement).Length = VariantKindOf(Unit, ExpressionFirst(Unit, Value), Value)
    Select Case Unit.Nodes(Statement).Length
      Case VARIANT_SINGLE, VARIANT_DOUBLE, VARIANT_CURRENCY, VARIANT_DATE
        'Kept as it is, not rounded to a whole number.
        Unit.Nodes(Value).Wanted = Unit.Nodes(Value).Numeric
    End Select
  End If
  MarkVariantStore = RequireStrings(Unit, Scope, FirstToken(Unit, Statement))
End Function

'Returns the VarType a Variant gets from a value (Top: its top node, checked) that is a whole array or the
'array a Function call gives (VB6, measured 2026-12-14: V = A is a copy of A, of its type): VARIANT_ARRAY plus
'the VarType of its elements (a Variant array's VARIANT_VARIANT). 0 when it is no array; -1 after recording
'that it is an array of records (VB6: Only user-defined types defined in public object modules can be coerced
'to or from a variant).
Private Function VariantArrayKind(Unit As SourceUnit, ByVal Top As Long) As Long
  Dim Source As Long

  Source = ArrayCallValue(Unit, Top)
  If (Source = 0) Then Source = WholeArrayOf(Unit, Top)
  If (Source = 0) Then Exit Function
  VariantArrayKind = ArrayVarType(Unit, Source, ExpressionStart(Unit, Top))
End Function

'Returns the VarType of an array (Source: its Dim, member or Function) in a Variant: VARIANT_ARRAY plus the
'VarType of its elements (a Variant array's VARIANT_VARIANT). -1 after recording at Token that it is an array of
'records (VB6: Only user-defined types defined in public object modules can be coerced to or from a variant).
Private Function ArrayVarType(Unit As SourceUnit, ByVal Source As Long, ByVal Token As Long) As Long
  Select Case Unit.Nodes(Source).Flags
    Case TYPE_STRING
      ArrayVarType = VARIANT_STRING
    Case TYPE_OBJECT
      ArrayVarType = VARIANT_OBJECT
    Case TYPE_SINGLE
      ArrayVarType = VARIANT_SINGLE
    Case TYPE_DOUBLE
      ArrayVarType = VARIANT_DOUBLE
    Case TYPE_CURRENCY
      ArrayVarType = VARIANT_CURRENCY
    Case TYPE_DATE
      ArrayVarType = VARIANT_DATE
    Case TYPE_RECORD
      If Not IsVariantRecord(Unit, Unit.Nodes(Source).Record) Then
        SetErrorAt Unit, Token, "An array of records (" & TokenText(Unit, Unit.Nodes(Unit.Nodes(Source).Record).Extra) & _
          ") cannot be stored in a Variant or taken from one (VB6: Only user-defined types defined in public object modules can be coerced to or from a variant)."
        ArrayVarType = -1
        Exit Function
      End If
      ArrayVarType = VARIANT_VARIANT
    Case Else
      ArrayVarType = VariantKindOfType(Unit.Nodes(Source).Flags)
  End Select
  ArrayVarType = (ArrayVarType + VARIANT_ARRAY)
End Function

'Records that Empty or Null (Node, made a plain 0) stands alone where no Variant takes it. Null is refused there: VB6
'can only fail on it when the program runs (owner, 2026-12-15, LANGUAGE.md); in an expression it is a Variant holding
'Null (IsNullAsVariant). Empty is the library's empty Variant there (Variants.VariantEmpty, AddLibraryAliases), so
'it comes here only with a library that has none.
Private Sub ReportEmptyOrNull(Unit As SourceUnit, ByVal Node As Long)
  If TokenIs(Unit, Unit.Nodes(Node).Token, "null") Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "Null can only be stored into a Variant or passed for a Variant parameter; written alone where VB6 needs a value of another " & _
      "type it is refused, because VB6 can only fail there (Invalid use of Null, error 94). In an expression (Null + 1) it is Null, as in VB6."
  Else
    SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " needs VariantEmpty in the module Variants of UBE's " & _
      "library, and the library has none or an older one. Use the library that comes with this version of UBE."
  End If
End Sub

'Tells whether an expression node is the word Empty or Null alone (not a name the program declared).
Private Function IsEmptyOrNull(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Token As Long

  If (Unit.Nodes(Node).Kind <> NODE_NAME) Then Exit Function
  If (Unit.Nodes(Node).Qualifier <> 0) Then Exit Function
  Token = Unit.Nodes(Node).Token
  If Not (TokenIs(Unit, Token, "empty") Or TokenIs(Unit, Token, "null")) Then Exit Function
  If (FindVariable(Unit, Scope, Token) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  IsEmptyOrNull = True
End Function

'Checks that no argument of a call that takes no Variant (CallNode: UBE's string function, Which its STRING_FUNCTION_
'value) is Null or Empty (IsEmptyOrNullArgument), except Null for a text of InStr or StrComp: VB6 gives Null there
'(measured 2026-12-22: InStr(1, Null, "b"), InStr("abc", Null), StrComp(Null, "b"), StrComp("a", Null, 1)), so the call
'becomes the Variant form (HasVariantArgument, MarkVariantFunction). Null for InStr's start or the compare value of
'either is error 94 there, and anywhere in InStrRev, Replace and Split, so it stays refused. Returns False after
'recording an error.
Private Function CheckNoEmptyOrNull(Unit As SourceUnit, ByVal CallNode As Long, ByVal Which As Long) As Boolean
  Dim Argument As Long
  Dim Top As Long
  Dim Position As Long
  Dim FirstText As Long
  Dim LastText As Long

  If (Which = STRING_FUNCTION_INSTR) Then
    If (CountArguments(Unit, CallNode) >= 3) Then FirstText = 2 Else FirstText = 1
    LastText = (FirstText + 1)
  ElseIf IsStrCompFunction(Which) Then
    FirstText = 1
    LastText = 2
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Position = (Position + 1)
    Top = Unit.Nodes(Argument).FirstChild
    If (Top <> 0) Then
      If ((Unit.Nodes(Top).Kind = NODE_BOOLEAN) And (Unit.Nodes(Top).Extra <> 0)) Then
        If Not ((Unit.Nodes(Top).Extra = (VARIANT_NULL + 1)) And (Position >= FirstText) And (Position <= LastText) And (FirstText > 0)) Then
          ReportEmptyOrNull Unit, Top
          Exit Function
        End If
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckNoEmptyOrNull = True
End Function

'Tells whether the word Null (Node, a name the program has not declared, in the expression that ends at Top, and not
'alone as an argument) is a Variant holding Null, as VB6 reads it (the lead's decision under the owner's authority,
'2026-12-24, audit item O7: "V = 5 + Null gives Null"; VB6 measured 2026-12-24): inside an expression (-Null, Not
'Null, Null + 1, Null & "x", Null And 0), and alone as the condition of If or Do (False) or the value of a Select Case
'(it matches no Case). Alone anywhere else (L = Null, a typed argument) VB6 can only fail with Invalid use of Null, so
'it stays refused there (ReportEmptyOrNull).
Private Function IsNullAsVariant(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  If (Node <> Top) Then
    IsNullAsVariant = True
  Else
    'Scope.VariantRead is the whole expression's read here (CheckExpression): a condition, or a Select Case's value.
    IsNullAsVariant = ((Scope.VariantRead = READ_VARIANT_CONDITION) Or (Scope.VariantRead = READ_VARIANT_PENDING))
  End If
End Function

'Tells whether the word Null alone as an argument (Node; IsEmptyOrNullArgument) is the text of one of VB6's functions
'that give Null for Null (VB6, measured 2026-12-24: UCase, LCase, Left, Right, Mid, Trim, LTrim, RTrim, Len, LenB,
'Abs, Int, Fix, Hex, Oct, Str, Round and StrConv of Null are Null, String(2, Null) too, and Format(Null) is ""; since
'0.0.301's fix round 2 also Year, Month, Day, Hour, Minute, Second and Weekday, scratchpad t301\fix2\vb6\u1), and
'not of a procedure of the program named so: it is then a Variant holding Null (IsNullAsVariant), which those
'functions take as VB6 does. Their forms with $ and the others (CStr, Sgn, Chr, Space, Sqr) fail on Null every time
'(error 94), so there it stays refused.
Private Function IsNullGivingArgument(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim CallNode As Long
  Dim Argument As Long
  Dim Position As Long
  Dim Wanted As Long
  Dim Found As Long

  If Not TokenIs(Unit, Unit.Nodes(Node).Token, "null") Then Exit Function
  CallNode = ArgumentCall(Unit, Node, Top)
  If (CallNode = 0) Then Exit Function
  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  Select Case TokenFolded(Unit, Unit.Nodes(CallNode).Token)
    Case "ucase", "lcase", "left", "right", "mid", "trim", "ltrim", "rtrim", "len", "lenb", "abs", "int", "fix", "hex", "oct", _
         "str", "round", "strconv", "format", "year", "month", "day", "hour", "minute", "second", "weekday"
      Wanted = 1
    Case "string"
      Wanted = 2
    Case Else
      Exit Function
  End Select
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Position = (Position + 1)
    If (Argument = (Node + 1)) Then Exit Do
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If ((Argument = 0) Or (Position <> Wanted)) Then Exit Function
  'The library's function of that name (Abs, Round) or UBE's own (UCase, Len), not one of the program.
  Found = LookUpProcedure(Unit, Scope, Unit.Nodes(CallNode).Token)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    IsNullGivingArgument = IsLibraryProcedure(Unit, Found)
  Else
    IsNullGivingArgument = IsBuiltIn(Unit, Scope, Unit.Nodes(CallNode).Token, TokenFolded(Unit, Unit.Nodes(CallNode).Token))
  End If
End Function

'Tells whether the word Null alone as an argument (Node; IsEmptyOrNullArgument) is the value of one of VB6's functions
'that take a Variant but fail on Null every time (VB6, measured 2026-12-24, scratchpad t301\fix2\vb6\u1: CDec(Null) is
'error 94), and not of a procedure of the program named so: it is then refused, as Null for a typed parameter is (CLng,
'CDbl and the rest take a typed value). Until 0.0.301's fix round 2 CDec(Null) was built and failed when it ran.
Private Function IsNullFailingArgument(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim CallNode As Long
  Dim Found As Long

  If Not TokenIs(Unit, Unit.Nodes(Node).Token, "null") Then Exit Function
  CallNode = ArgumentCall(Unit, Node, Top)
  If (CallNode = 0) Then Exit Function
  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  If (TokenFolded(Unit, Unit.Nodes(CallNode).Token) <> "cdec") Then Exit Function
  If (Unit.Nodes(CallNode).FirstChild <> (Node + 1)) Then Exit Function
  Found = LookUpProcedure(Unit, Scope, Unit.Nodes(CallNode).Token)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then IsNullFailingArgument = IsLibraryProcedure(Unit, Found)
End Function

'Returns the library's Variants.VariantNull, which the word Null (Node) stands for where it is a Variant holding Null
'(IsNullAsVariant, IsNullGivingArgument), or 0 after recording that the library has none.
Private Function WrittenNullValue(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Long
  WrittenNullValue = LookUp(Scope.Foreign, NULL_VALUE_ALIAS)
  If (WrittenNullValue = 0) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "Null in an expression needs VariantNull in the module Variants of UBE's library, and the library has none " & _
      "or an older one. Use the library that comes with this version of UBE."
  End If
End Function

'Tells whether an expression node is Null written alone where only a Variant takes it (CheckExpression marks it).
Private Function IsWrittenNull(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_BOOLEAN) Then Exit Function
  IsWrittenNull = (Unit.Nodes(Node).Extra = (VARIANT_NULL + 1))
End Function

'Tells whether a name node not found among the program's names is Empty or Null standing alone as an
'argument (the NODE_ARGUMENT right after it has it as its only child).
Private Function IsEmptyOrNullArgument(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Token As Long

  If (Unit.Nodes(Node).Qualifier <> 0) Then Exit Function
  If (Node >= Unit.NodeCount) Then Exit Function
  If (Unit.Nodes(Node + 1).Kind <> NODE_ARGUMENT) Then Exit Function
  If (Unit.Nodes(Node + 1).FirstChild <> Node) Then Exit Function
  Token = Unit.Nodes(Node).Token
  IsEmptyOrNullArgument = (TokenIs(Unit, Token, "empty") Or TokenIs(Unit, Token, "null"))
End Function

'Returns the VarType a value (the checked expression First to Top, no Variant) gets in a Variant, as VB6 types
'it (measured 2026-12-11): a String 8, a Single 4, a Double 5, a Currency 6, a Date 7, a Boolean 11 (True, False,
'a comparison, Is, TypeOf, Booleans joined by Not, And, Or, Xor, Eqv or Imp); a whole number the type of its operands, the
'largest of them (Byte 17, Integer 2, Long 3, LongLong 20, Long128 128; a Boolean counts as an Integer, - of a Byte is an
'Integer), a number written in the source the smallest of Integer, Long and LongLong that holds it. A whole value
'that does not fit its type becomes the next larger one when it is stored (VB6 widens in a Variant too).
Private Function VariantKindOf(Unit As SourceUnit, ByVal First As Long, ByVal Top As Long) As Long
  Dim Kinds() As Long
  Dim Node As Long
  Dim LeftKind As Long
  Dim RightKind As Long
  Dim Kind As Long
  Dim Found As Long
  Dim Value As String
  Dim TypeCode As Long

  If IsStringNode(Unit, Top) Then
    VariantKindOf = VARIANT_STRING
    Exit Function
  End If
  If IsObjectValue(Unit, Top) Then
    VariantKindOf = VARIANT_OBJECT
    Exit Function
  End If
  Select Case Unit.Nodes(Top).Numeric
    Case TYPE_SINGLE
      VariantKindOf = VARIANT_SINGLE
      Exit Function
    Case TYPE_DOUBLE
      VariantKindOf = VARIANT_DOUBLE
      Exit Function
    Case TYPE_CURRENCY
      VariantKindOf = VARIANT_CURRENCY
      Exit Function
    Case TYPE_DATE
      VariantKindOf = VARIANT_DATE
      Exit Function
    Case TYPE_LONG128
      VariantKindOf = VARIANT_LONG128
      Exit Function
  End Select
  ReDim Kinds(First To Top) As Long
  For Node = First To Top
    LeftKind = VARIANT_LONG
    RightKind = VARIANT_LONG
    If ((Unit.Nodes(Node).FirstChild >= First) And (Unit.Nodes(Node).FirstChild < Node)) Then LeftKind = Kinds(Unit.Nodes(Node).FirstChild)
    If ((Unit.Nodes(Node).LastChild >= First) And (Unit.Nodes(Node).LastChild < Node)) Then RightKind = Kinds(Unit.Nodes(Node).LastChild)
    Kind = VARIANT_LONG
    Select Case Unit.Nodes(Node).Kind
      Case NODE_NUMBER
        Call ReadNumber(NumberText(Unit, Node), Value, TypeCode)
        Kind = VariantKindOfType(TypeCode)
      Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER
        If (Unit.Nodes(Node).Member <> 0) Then Found = Unit.Nodes(Node).Member Else Found = Unit.Nodes(Node).Link
        If (Found <> 0) Then
          If (Unit.Nodes(Found).Kind = NODE_CONST) Then
            Kind = VariantKindOfType(Unit.Nodes(Found).Flags)
          ElseIf IsWholeKeepingCall(Unit, Node, Found, First) Then
            'Abs, Fix, Int and Round of a whole number: its type, a Boolean's an Integer (VB6, measured 2026-12-18
            'and 2026-12-20; the library's take and give a LongLong).
            Kind = LargerWholeKind(Kinds(Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild), VARIANT_BYTE)
          Else
            Kind = VariantKindOfType(ReferenceType(Unit, Node))
          End If
        End If
      Case NODE_BOOLEAN, NODE_WAS_ERROR, NODE_COMPARE
        Kind = VARIANT_BOOLEAN
      Case NODE_IS, NODE_TYPEOF
        'Is and TypeOf give a Boolean (VB6, measured 2026-12-20: VarType(O Is Nothing) is 11; until 0.0.281 a Long).
        Kind = VARIANT_BOOLEAN
      Case NODE_ADDRESS_OF
        'A LongPtr (T42; VB6's 32-bit address is a Long).
        Kind = VARIANT_LONGLONG
      Case NODE_STRING_FUNCTION
        'StrComp gives an Integer (VB6, measured 2026-12-22; a Long until 0.0.296).
        If IsStrCompFunction(Unit.Nodes(Node).Extra) Then Kind = VARIANT_INTEGER
      Case NODE_ARRAY_BOUND
        'IsArray of a whole array is a Boolean.
        If (Unit.Nodes(Node).Flags = 2) Then Kind = VARIANT_BOOLEAN
      Case NODE_NOT
        Kind = LeftKind
      Case NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        If ((LeftKind = VARIANT_BOOLEAN) And (RightKind = VARIANT_BOOLEAN)) Then
          Kind = VARIANT_BOOLEAN
        Else
          Kind = LargerWholeKind(LeftKind, RightKind)
        End If
      Case NODE_NEGATE
        Kind = LargerWholeKind(LeftKind, VARIANT_INTEGER)
      Case NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_INT_DIVIDE, NODE_MOD
        Kind = LargerWholeKind(LeftKind, RightKind)
    End Select
    Kinds(Node) = Kind
  Next Node
  VariantKindOf = Kinds(Top)
End Function

'Tells whether a call (Node, its procedure Found) is the library's Abs, Fix, Int or Round of a whole number (the
'versions for other types give their own type), with its argument among the nodes First to Node. Round since
'0.0.284 (VB6, measured 2026-12-20; T45 item 4).
Private Function IsWholeKeepingCall(Unit As SourceUnit, ByVal Node As Long, ByVal Found As Long, ByVal First As Long) As Boolean
  Dim Argument As Long
  Dim Top As Long

  If (Unit.Nodes(Node).Kind <> NODE_CALL) Then Exit Function
  If ((Found <> FindLibraryProcedure(Unit, "math", "abs")) And (Found <> FindLibraryProcedure(Unit, "math", "fix")) And _
    (Found <> FindLibraryProcedure(Unit, "math", "int")) And (Found <> FindLibraryProcedure(Unit, "math", "round"))) Then Exit Function
  Argument = Unit.Nodes(Node).FirstChild
  If ((Argument < First) Or (Argument >= Node)) Then Exit Function
  Top = Unit.Nodes(Argument).FirstChild
  If ((Top < First) Or (Top >= Node)) Then Exit Function
  IsWholeKeepingCall = True
End Function

'Returns the VarType of a whole number or Boolean of a type (TYPE_): Long for any other.
Private Function VariantKindOfType(ByVal TypeCode As Long) As Long
  Select Case TypeCode
    Case TYPE_BYTE
      VariantKindOfType = VARIANT_BYTE
    Case TYPE_INTEGER
      VariantKindOfType = VARIANT_INTEGER
    Case TYPE_LONGLONG, TYPE_LONGPTR
      VariantKindOfType = VARIANT_LONGLONG
    Case TYPE_LONG128
      VariantKindOfType = VARIANT_LONG128
    Case TYPE_BOOLEAN
      VariantKindOfType = VARIANT_BOOLEAN
    Case Else
      VariantKindOfType = VARIANT_LONG
  End Select
End Function

'Returns the VarType of an operator on two whole numbers of these VarTypes (VariantKindOf): the larger, a
'Boolean counted as an Integer; two Bytes stay a Byte.
Private Function LargerWholeKind(ByVal LeftKind As Long, ByVal RightKind As Long) As Long
  If (LeftKind = VARIANT_BOOLEAN) Then LeftKind = VARIANT_INTEGER
  If (RightKind = VARIANT_BOOLEAN) Then RightKind = VARIANT_INTEGER
  If ((LeftKind = VARIANT_LONG128) Or (RightKind = VARIANT_LONG128)) Then
    LargerWholeKind = VARIANT_LONG128
  ElseIf ((LeftKind = VARIANT_LONGLONG) Or (RightKind = VARIANT_LONGLONG)) Then
    LargerWholeKind = VARIANT_LONGLONG
  ElseIf ((LeftKind = VARIANT_LONG) Or (RightKind = VARIANT_LONG)) Then
    LargerWholeKind = VARIANT_LONG
  ElseIf ((LeftKind = VARIANT_INTEGER) Or (RightKind = VARIANT_INTEGER)) Then
    LargerWholeKind = VARIANT_INTEGER
  Else
    LargerWholeKind = VARIANT_BYTE
  End If
End Function

'Checks <element> = <value>, where the element is an array's (A(I), or members of one: T(I).L): the
'expression holds the indexes, the target (CheckTarget) and the value, in that order. A record element or
'member takes only a record of its own Type. Links the statement to the array's Dim (and its Member).
'Returns False after recording an error.
Private Function CheckElementAssignment(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim Target As Long
  Dim Value As Long
  Dim Element As Long
  Dim Whole As Long
  Dim Word As Long
  Dim Ok As Boolean

  Target = Unit.Nodes(Statement).Index
  If (Unit.Nodes(Target).Kind = NODE_CALL) Then
    If (StringFunctionOf(Unit, Scope, Target) = STRING_FUNCTION_MID) Then
      CheckElementAssignment = CheckMidStatement(Unit, Scope, Statement)
      Exit Function
    End If
    If HasError(Unit) Then Exit Function
  End If
  Value = Unit.Nodes(Statement).Extra
  'Null alone, for a Variant element (checked below): a plain 0 to work out. Empty is the library's empty Variant
  'here (AddLibraryAliases), which an element of any type takes, as VB6 reads it (0, "" or False).
  Word = VARIANT_LONG
  If IsEmptyOrNull(Unit, Scope, Value) Then
    If TokenIs(Unit, Unit.Nodes(Value).Token, "null") Then
      Word = VARIANT_NULL
      Unit.Nodes(Value).Kind = NODE_BOOLEAN
      Unit.Nodes(Value).Flags = 0
    End If
  ElseIf HasError(Unit) Then
    Exit Function
  End If
  'The value may be a whole record or a String here, and the target an element of a String array; whether
  'they go together is checked below.
  Scope.RecordValue = Value
  Scope.StringValue = Value
  Scope.StringTarget = Target
  'The target may be a whole array in a record (T(1).V = A), and so may the value (VB6, measured 2026-12-13).
  Scope.ArrayTarget = Target
  Scope.ArrayValue = Value
  Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
  Scope.RecordValue = 0
  Scope.StringValue = 0
  Scope.StringTarget = 0
  Scope.ArrayTarget = 0
  Scope.ArrayValue = 0
  If Not Ok Then Exit Function
  Target = Unit.Nodes(Statement).Index
  If (Unit.Nodes(Target).Kind = NODE_VARIANT_OPERATION) Then
    'An element of the array a Variant holds (V(1) = 5): the value goes as a Variant (MarkVariantStore), the
    'library converts it to the element's type (VariantItemStore).
    Unit.Nodes(Statement).Link = 0
    CheckElementAssignment = MarkVariantStore(Unit, Scope, Statement, Value, Word)
    Exit Function
  End If
  Element = Target
  If (Unit.Nodes(Target).Kind = NODE_MEMBER) Then Element = Unit.Nodes(Target).FirstChild
  Unit.Nodes(Statement).Link = Unit.Nodes(Element).Link
  Unit.Nodes(Statement).Member = Unit.Nodes(Target).Member
  If (Unit.Nodes(Target).Kind = NODE_MEMBER) Then
    If ((Unit.Nodes(Target).Holder = 0) And (Unit.Nodes(Target).Member <> 0)) Then
      If (Unit.Nodes(Unit.Nodes(Target).Member).Bounds <> 0) Then
        'A whole array in a record an element gives: as <array> = <value> (FinishArraySet).
        Unit.Nodes(Statement).Link = 0
        CheckElementAssignment = FinishArraySet(Unit, Scope, Statement, Unit.Nodes(Target).Extra, Unit.Nodes(Target).Member, Value)
        Exit Function
      End If
    End If
  End If
  'A whole array in a record, or of records, as the value of anything else (L(1) = T(2).V, R(1) = A): refused
  'as CheckExpression refuses them without Scope.ArrayValue; another whole array is refused below.
  Whole = WholeArrayOf(Unit, Value)
  If (Whole <> 0) Then
    If ((Unit.Nodes(Value).Kind = NODE_MEMBER) Or (Unit.Nodes(Whole).Flags = TYPE_RECORD)) Then
      ReportWholeArray Unit, Value, Whole
      Exit Function
    End If
  End If
  If (ReferenceType(Unit, Statement) = TYPE_OBJECT) Then
    ReportSetNeeded Unit, Target
    Exit Function
  End If
  If (ReferenceType(Unit, Statement) = TYPE_RECORD) Then
    If IsVariantRecord(Unit, ReferenceRecord(Unit, Statement)) Then
      CheckElementAssignment = MarkVariantStore(Unit, Scope, Statement, Value, Word)
      Exit Function
    End If
  End If
  If (Word <> VARIANT_LONG) Then
    ReportEmptyOrNull Unit, Value
    Exit Function
  End If
  If (ReferenceType(Unit, Statement) <> TYPE_RECORD) Then
    'A Variant's value, read as the element's type.
    If (ReferenceType(Unit, Value) = TYPE_RECORD) Then
      If IsVariantRecord(Unit, ReferenceRecord(Unit, Value)) Then
        Unit.Nodes(Value).Length = ReferenceType(Unit, Statement)
        If Not SetNumeric(Unit, Value) Then Exit Function
        If Not RequireVariantRead(Unit, Scope, Value) Then Exit Function
      End If
    End If
    'A whole array as the value (L(1) = A): the checks let it stand where a record may (Scope.RecordValue).
    If (Unit.Nodes(Value).Kind = NODE_NAME) Then
      If (Unit.Nodes(Value).Member <> 0) Then Whole = Unit.Nodes(Value).Member Else Whole = Unit.Nodes(Value).Link
      If (Whole <> 0) Then
        If ((Unit.Nodes(Whole).Kind = NODE_DIM) And (Unit.Nodes(Whole).Bounds <> 0)) Then
          ReportWholeArray Unit, Value, Whole
          Exit Function
        End If
      End If
    End If
  End If
  If (ReferenceType(Unit, Statement) = TYPE_STRING) Then
    'A String takes a String; a number or a Boolean becomes one (any store converts, owner 2026-12-09).
    If IsStringNode(Unit, Value) Then
      CheckElementAssignment = True
    Else
      CheckElementAssignment = MarkToString(Unit, Scope, Statement, Value)
    End If
    Exit Function
  End If
  If (ReferenceType(Unit, Statement) = TYPE_RECORD) Then
    If (ReferenceType(Unit, Value) = TYPE_RECORD) Then
      If IsSameRecord(Unit, ReferenceRecord(Unit, Value), ReferenceRecord(Unit, Statement)) Then
        'A record's Strings are copied with it.
        CheckElementAssignment = True
        If RecordHasStrings(Unit, ReferenceRecord(Unit, Statement)) Then CheckElementAssignment = RequireStrings(Unit, Scope, FirstToken(Unit, Element))
        Exit Function
      End If
    End If
    SetErrorAt Unit, FirstToken(Unit, Element), "This element is a record (" & TokenText(Unit, Unit.Nodes(ReferenceRecord(Unit, Statement)).Extra) & _
      "); only a record of that Type can be stored in it (VB6: Type mismatch)."
    Exit Function
  End If
  If (ValueType(Unit, Value) = TYPE_RECORD) Then
    If (Unit.Nodes(Value).Kind = NODE_MEMBER) Then
      ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Value).FirstChild), ReferenceRecord(Unit, Value)
    Else
      ReportRecordValue Unit, FirstToken(Unit, Value), ReferenceRecord(Unit, Value)
    End If
    Exit Function
  End If
  If IsStringNode(Unit, Value) Then
    'A String stored in a number element is read as a number (any store converts, owner 2026-12-09).
    Unit.Nodes(Statement).Size = CONVERT_TO_NUMBER
    CheckElementAssignment = CheckNumberStore(Unit, Statement, Value, ReferenceType(Unit, Statement), Scope.TopKind)
    Exit Function
  End If
  CheckElementAssignment = CheckNumberStore(Unit, Statement, Value, ReferenceType(Unit, Statement), Scope.TopKind)
End Function

'Puts the line labels of a procedure into Scope.Labels, so a GoTo may jump forward. Labels have names of
'their own: a variable or procedure may share one (VB6, measured 2026-12-09). Returns False after recording
'a label that is there twice.
Private Function CollectLabels(Unit As SourceUnit, Scope As NameScope, ByVal Procedure As Long) As Boolean
  Dim Node As Long
  Dim Found As Long
  Dim Key As String

  NewNameTable Scope.Labels
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_LABEL) Then
      Key = LabelKey(Unit, Unit.Nodes(Node).Token)
      Found = LookUp(Scope.Labels, Key)
      If (Found <> 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "The label " & TokenText(Unit, Unit.Nodes(Node).Token) & " is already on line " & _
          CStr(Unit.Tokens(Unit.Nodes(Found).Token).Line) & " of this procedure (VB6: Duplicate declaration in current scope)."
        Exit Function
      End If
      AddName Scope.Labels, Key, Node
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
  CollectLabels = True
End Function

'Returns the key of a label's name or line number in Scope.Labels: the folded name, or # and the number
'without leading zeros.
Private Function LabelKey(Unit As SourceUnit, ByVal Token As Long) As String
  Dim Text As String
  Dim First As Long

  If (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
    Text = TokenText(Unit, Token)
    'The leading zeros, found first and taken off at once (until 0.0.295 one at a time, a copy of the rest for each).
    First = 1
    Do While (First < Len(Text))
      If (Mid$(Text, First, 1) <> "0") Then Exit Do
      First = (First + 1)
    Loop
    LabelKey = "#" & Mid$(Text, First)
  Else
    LabelKey = TokenFolded(Unit, Token)
  End If
End Function

'Checks that a GoTo (Statement) does not jump from outside a With block to a label inside it, where the With
'is not set: refused when compiling (the owner, 2026-12-17; VB6 compiles it and gives error 91 at the first
'member, measured the same day). Returns False after recording an error.
Private Function CheckJumpIntoWith(Unit As SourceUnit, ByVal Statement As Long) As Boolean
  Dim Block As Long
  Dim Inside As Long

  Block = Unit.Nodes(Unit.Nodes(Statement).Link).Parent
  Do While (Block <> 0)
    If (Unit.Nodes(Block).Kind = NODE_WITH) Then
      Inside = Unit.Nodes(Statement).Parent
      Do While ((Inside <> 0) And (Inside <> Block))
        Inside = Unit.Nodes(Inside).Parent
      Loop
      If (Inside = 0) Then
        SetErrorAt Unit, Unit.Nodes(Statement).Token, "This GoTo jumps into a With block from outside it, where the With is not set; jump to the With line instead (VB6: error 91 when it runs)."
        Exit Function
      End If
    End If
    Block = Unit.Nodes(Block).Parent
  Loop
  CheckJumpIntoWith = True
End Function

'Returns the NODE_LABEL a GoTo (or later On Error GoTo, Resume) names, or 0 after recording that the
'procedure has none of that name.
Private Function FindLabel(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  FindLabel = LookUp(Scope.Labels, LabelKey(Unit, Token))
  If (FindLabel = 0) Then
    If (Unit.Tokens(Token).Kind = TOKEN_NUMBER) Then
      SetErrorAt Unit, Token, "This procedure has no line number " & TokenText(Unit, Token) & " (VB6: Label not defined)."
    Else
      SetErrorAt Unit, Token, "This procedure has no label called " & TokenText(Unit, Token) & " (VB6: Label not defined)."
    End If
  End If
End Function

'Records that a constant cannot be given a value.
Private Sub ReportConstantChanged(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a constant; its value cannot be changed (VB6: Assignment to constant not permitted)."
End Sub

'Records why a name that is not a variable the procedure can see cannot be given a value.
Private Sub ReportNotVariable(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long)
  Dim Found As Long

  Found = LookUpProcedure(Unit, Scope, Token)
  If (Found = 0) Then
    If Not HasError(Unit) Then
      If (FindBuiltInConstant(Unit, Scope, Token) <> 0) Then
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a constant; its value cannot be changed (VB6: Assignment to constant not permitted)."
        Exit Sub
      End If
    End If
    Call FindName(Unit, Scope, Token)
  ElseIf (Unit.Nodes(Found).Accessor = PROPERTY_GET) Then
    ReportMemberNoVariable Unit, Token, Found
  ElseIf (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Function; its value can only be set inside it."
  ElseIf TokenNameIs(Unit, Token, "main") Then
    SetErrorAt Unit, Token, "Sub Main has no value; write Function Main() As Long to give the program an exit code."
  Else
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Sub; it has no value."
  End If
End Sub

'Works out the target of a store (Statement: an assignment, Accessor = PROPERTY_LET, or a Set, PROPERTY_SET) name by
'name, as VB6 does (early bound). First the names written with dots that give objects become steps (LowerChain,
'LowerStoreTarget), each read as a value; the last name is then a member of the object they give (X.K.Name = 5,
'A(1).K.Item(2) = 5, Make().Item(2) = 5: a NODE_MEMBER, or a call over one, worked out from the names alone:
'StaticObjectClass). Else it is a member of the object a variable, a record's member, a module's variable or Me holds,
'or With's object (X.Name, R.First.Item(2), Module2.O.Name, Me.Name, .Name: FindNamedStore), or a name of the
'module's own (Name = 5, Item(2) = 5). When it is a property, or the object is reached late (As Object, a Variant),
'the statement becomes a call of its Let or Set: the call the parser reserved (ReserveStoreCall), given the target's
'arguments and then the value, worked out left to right (the object, the arguments, the value; VB6, measured
'2026-12-21, works out the value before the arguments). A name that is no member of its object's class is an error
'(VB6: Method or data member not found), and so is a member that cannot take the store (FindStoreMember). A field,
'an element and every other target are left to the statement's own checks, which read the steps as values; Handled
'tells whether the statement became a call. Returns False after recording an error.
Private Function ResolveStoreTarget(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long, ByVal Accessor As Long, Handled As Boolean) As Boolean
  Dim Target As Long
  Dim Member As Long
  Dim Token As Long
  Dim Found As Long
  Dim Holder As Long
  Dim Offset As Long
  Dim ClassNode As Long
  Dim CallNode As Long
  Dim Argument As Long
  Dim Value As Long
  Dim InVariant As Boolean

  Handled = False
  If Not LowerChain(Unit, Scope, Statement) Then Exit Function
  Target = Unit.Nodes(Statement).Index
  If (Target <> 0) Then
    If Not LowerStoreTarget(Unit, Scope, Target) Then Exit Function
  End If
  ResolveStoreTarget = True
  CallNode = Unit.Nodes(Statement).Bounds
  If (CallNode = 0) Then Exit Function
  If (Target = 0) Then
    Token = Unit.Nodes(Statement).Token
    Found = FindNamedStore(Unit, Scope, Unit.Nodes(Statement).Qualifier, Token, Accessor, False, Holder, Offset, InVariant)
  ElseIf (Unit.Nodes(Target).Kind = NODE_MEMBER) Then
    'One name after the object a call, an element or the steps give (Pick(X).Count = 5, A(1).Name = 5, X.K.Name = 5).
    'A run of names (T(1).A.L = 5, R(1).First.Name = 5) is a walk through records, which the statement's own checks
    'follow and report.
    If (Unit.Nodes(Target).Token <> Unit.Nodes(Target).Extra) Then Exit Function
    Member = Target
  ElseIf (Unit.Nodes(Target).Kind = NODE_CALL) Then
    If (Unit.Nodes(Target).Extra <> 0) Then
      'A name with arguments after such an object (A(1).Item(2) = 5, X.K.Item(2) = 5, Make().Item(2) = 5); not an element
      'of the array a call gives (F()(1) = 5), nor of an array in a record (T(1).V(2) = 5).
      Member = Unit.Nodes(Target).Extra
      If (Unit.Nodes(Member).Kind <> NODE_MEMBER) Then Exit Function
      If (Unit.Nodes(Member).Token <> Unit.Nodes(Member).Extra) Then Exit Function
    Else
      Token = Unit.Nodes(Target).Token
      Found = FindNamedStore(Unit, Scope, Unit.Nodes(Target).Qualifier, Token, Accessor, True, Holder, Offset, InVariant)
    End If
  Else
    Exit Function
  End If
  If (Member <> 0) Then
    Token = Unit.Nodes(Member).Extra
    Holder = Unit.Nodes(Member).FirstChild
    ClassNode = StaticObjectClass(Unit, Scope, Holder)
    If (ClassNode <> 0) Then Found = FindStoreMember(Unit, ClassNode, Token, Accessor, (Unit.Nodes(Target).Kind = NODE_CALL))
  End If
  If HasError(Unit) Then
    ResolveStoreTarget = False
    Exit Function
  End If
  If (Found = 0) Then Exit Function
  ResolveStoreTarget = False
  If IsLateMember(Unit, Found) Then
    'Late binding: the Let or Set with the target's arguments and the value; the object a Variant holds.
    If InVariant Then Unit.Nodes(CallNode).HeldInVariant = 1
    If (Unit.Nodes(Target).Kind = NODE_CALL) Then
      If Not CheckLateArguments(Unit, Target, Token) Then Exit Function
      Found = LateMember(Unit, Token, LateRequest(Unit, Found), (CountArguments(Unit, Target) + 1))
    End If
  End If
  'Offset: the object's place in a record (R.First.Item(2) = 5), else 0.
  Unit.Nodes(CallNode).Offset = Offset
  Value = Unit.Nodes(CallNode).FirstChild
  Unit.Nodes(Value).Kind = NODE_ARGUMENT
  Unit.Nodes(Value).Parent = CallNode
  If (Member <> 0) Then
    'A member after an object: the object (Holder, the member's child) is read as a value, and the member goes with
    'the call, as in Make().Twice(2), so the object is kept while the arguments and the value are worked out
    '(EmitKeepHolder).
    ClearTargetFlags Unit, Holder
    Unit.Nodes(Member).Flags = 0
    Unit.Nodes(Member).Index = CallNode
    Unit.Nodes(CallNode).Extra = Member
  End If
  If (Target <> 0) Then
    If (Unit.Nodes(Target).Kind = NODE_CALL) Then
      'The target's arguments go in front of the value; the target itself is no longer used.
      Argument = Unit.Nodes(Target).FirstChild
      If (Argument <> 0) Then
        Unit.Nodes(Unit.Nodes(Target).LastChild).NextSibling = Value
        Unit.Nodes(CallNode).FirstChild = Argument
        Do While (Argument <> Value)
          Unit.Nodes(Argument).Parent = CallNode
          Argument = Unit.Nodes(Argument).NextSibling
        Loop
      End If
      Unit.Nodes(Target).Kind = NODE_UNUSED
      Unit.Nodes(Target).Extra = 0
      Unit.Nodes(Target).Flags = 0
      Unit.Nodes(Target).FirstChild = 0
      Unit.Nodes(Target).LastChild = 0
    End If
  End If
  If Not CheckPropertyArguments(Unit, CallNode, Found, Token) Then Exit Function
  Unit.Nodes(CallNode).Kind = NODE_CALL
  Unit.Nodes(CallNode).Token = Token
  Unit.Nodes(CallNode).Bounds = Found
  Unit.Nodes(CallNode).Holder = Holder
  Unit.Nodes(Statement).Kind = NODE_CALL_STATEMENT
  Unit.Nodes(Statement).Extra = CallNode
  Unit.Nodes(Statement).Index = 0
  Unit.Nodes(Statement).Bounds = 0
  If Not CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, CallNode) Then Exit Function
  Handled = True
  ResolveStoreTarget = True
End Function

'Makes the names written with dots in a store's target with parentheses (Target: the statement's Index) steps where
'objects stand in them (LowerChain), before the target is worked out (ResolveStoreTarget): X.K.Item(2) (the call's
'own names), A(1).K.Item(2) and A(1).K.Name (the names after an element or a call). Returns False after recording an
'error.
Private Function LowerStoreTarget(Unit As SourceUnit, Scope As NameScope, ByVal Target As Long) As Boolean
  Dim Member As Long

  If (Unit.Nodes(Target).Kind = NODE_CALL) Then
    If (Unit.Nodes(Target).Chain <> 0) Then
      If Not LowerChain(Unit, Scope, Target) Then Exit Function
    End If
    Member = Unit.Nodes(Target).Extra
    If (Member <> 0) Then
      If (Unit.Nodes(Member).Kind = NODE_MEMBER) Then
        If (Unit.Nodes(Member).Chain <> 0) Then
          If Not LowerChain(Unit, Scope, Member) Then Exit Function
        End If
      End If
    End If
  ElseIf (Unit.Nodes(Target).Kind = NODE_MEMBER) Then
    If (Unit.Nodes(Target).Chain <> 0) Then
      If Not LowerChain(Unit, Scope, Target) Then Exit Function
    End If
  End If
  LowerStoreTarget = True
End Function

'Clears the mark of a store's target (CALL_TARGET) on the nodes that give the object a store through a property goes
'to (Node: the member's child, then down its elements and members: A(1).K in A(1).K.Item(2) = 5), which are read as
'values.
Private Sub ClearTargetFlags(Unit As SourceUnit, ByVal Node As Long)
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_CALL) Or (Unit.Nodes(Node).Kind = NODE_MEMBER)) Then
      If (Unit.Nodes(Node).Flags = CALL_TARGET) Then Unit.Nodes(Node).Flags = 0
    End If
    If (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
      Node = Unit.Nodes(Node).FirstChild
    ElseIf (Unit.Nodes(Node).Kind = NODE_CALL) Then
      Node = Unit.Nodes(Node).Extra
    Else
      Exit Do
    End If
  Loop
End Sub

'Finds the Let or Set (Accessor: PROPERTY_LET or PROPERTY_SET) a store's target written as names (Token, after
'Qualifier when not 0; WithArguments: written with parentheses) goes to: of the object a variable holds (X.Name, .Name
'in With, V.Name for a Variant's: late), of the object a record's member or a module's variable holds (R.First.Name,
'Module2.O.Name, R.V.Name: Holder = the variable, Offset = the object's place in it, InVariant when that is a
'Variant), of Me, or a module's property (Module1.Name, Name). Names with objects between them were made steps
'(LowerChain); when one of them is no member or gives no object, they are left as written, and FindPath reports it
'(H.Nope.Name = 5: VB6, Method or data member not found). Returns 0 when the target is no such property (a field, a
'variable, an element: the statement's own checks), or after recording an error.
Private Function FindNamedStore(Unit As SourceUnit, Scope As NameScope, ByVal Qualifier As Long, ByVal Token As Long, ByVal Accessor As Long, ByVal WithArguments As Boolean, Holder As Long, Offset As Long, InVariant As Boolean) As Long
  Dim Base As Long
  Dim ClassNode As Long
  Dim BaseEnd As Long
  Dim BaseKind As Long
  Dim Member As Long

  Holder = 0
  Offset = 0
  InVariant = False
  If (Qualifier = 0) Then
    FindNamedStore = FindPropertyStore(Unit, Scope, Token, 0, Accessor)
    Exit Function
  End If
  If SymbolIs(Unit, Qualifier, ".") Then Exit Function
  If ((Token - Qualifier) = 2) Then
    'One name in front: a variable that holds an object (or Me, or a module: FindPropertyStore).
    If IsMe(Unit, Qualifier) Then
      FindNamedStore = FindPropertyStore(Unit, Scope, Token, Qualifier, Accessor)
      Exit Function
    End If
    Base = FindVariable(Unit, Scope, Qualifier)
    If HasError(Unit) Then Exit Function
    If (Base = 0) Then
      FindNamedStore = FindPropertyStore(Unit, Scope, Token, Qualifier, Accessor)
      Exit Function
    End If
    ClassNode = ObjectGroupOf(Unit, Base)
    If (ClassNode = 0) Then Exit Function
    Holder = Base
    InVariant = IsVariantDim(Unit, Base)
    FindNamedStore = FindStoreMember(Unit, ClassNode, Token, Accessor, WithArguments)
    Exit Function
  End If
  'More names in front: the object is the last of them (R.First.Name, Module2.O.Name).
  ClassNode = FindChainBase(Unit, Scope, Qualifier, Token, BaseEnd, BaseKind)
  If HasError(Unit) Then Exit Function
  If ((BaseEnd = 0) Or (BaseEnd >= Token)) Then Exit Function
  If ((BaseEnd < (Token - 2)) Or (BaseKind <> NODE_NAME)) Then
    Call FindPath(Unit, Scope, Qualifier, Token, Member, Offset)
    If Not HasError(Unit) Then SetErrorAt Unit, Token, "Internal error: the names before " & TokenText(Unit, Token) & " were not made steps (FindNamedStore)."
    Exit Function
  End If
  Base = FindPath(Unit, Scope, Qualifier, BaseEnd, Member, Offset)
  If (Base = 0) Then Exit Function
  Holder = Base
  If (Member <> 0) Then InVariant = IsVariantDim(Unit, Member) Else InVariant = IsVariantDim(Unit, Base)
  FindNamedStore = FindStoreMember(Unit, ClassNode, Token, Accessor, WithArguments)
End Function

'Finds the Let or Set (Accessor) a store goes to in the class ClassNode (Token: the member's name; WithArguments: the
'target has parentheses): its copy, or for an object reached late a late member (FindClassAccessor). Returns 0 for
'a field that takes the store itself (X.Name = 5, Set X.Other = Y, and an element of the array a Variant field holds,
'X.V(1) = 5), and records why any other member cannot take it (ReportStoreMember).
Private Function FindStoreMember(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Token As Long, ByVal Accessor As Long, ByVal WithArguments As Boolean) As Long
  Dim Found As Long

  Found = FindClassAccessor(Unit, ClassNode, Token, Accessor)
  If (Found <> 0) Then
    If (IsLateGroup(Unit, ClassNode) Or (Unit.Nodes(Found).Accessor = Accessor)) Then
      FindStoreMember = Found
      Exit Function
    End If
  End If
  Found = FindClassMember(Unit, ClassNode, Token)
  If (Found <> 0) Then
    If (Unit.Nodes(Found).Kind = NODE_DIM) Then
      If Not WithArguments Then Exit Function
      If IsVariantDim(Unit, Found) Then Exit Function
    End If
  End If
  ReportStoreMember Unit, ClassNode, Token, Accessor, Found
End Function

'Records why the member Token of the class ClassNode (Found: its field, Sub, Function or Property Get, or 0) cannot
'take a store (Accessor: PROPERTY_LET or PROPERTY_SET) VB6 makes there (measured 2026-12-21).
Private Sub ReportStoreMember(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Token As Long, ByVal Accessor As Long, ByVal Found As Long)
  Dim Name As String
  Dim Other As Long
  Dim GivesObject As Boolean

  Name = TokenText(Unit, Token)
  If (Accessor = PROPERTY_LET) Then Other = FindClassAccessor(Unit, ClassNode, Token, PROPERTY_SET) Else Other = FindClassAccessor(Unit, ClassNode, Token, PROPERTY_LET)
  If ((Found = 0) And (Other = 0)) Then
    ReportNoClassMember Unit, ClassNode, Token
  ElseIf (Found = 0) Then
    'Only the other store's procedure, no Get (VB6: Invalid use of property).
    ReportOtherAccessor Unit, Token, Accessor
  ElseIf (Unit.Nodes(Found).Kind = NODE_DIM) Then
    ReportFieldArguments Unit, Token, Found, Accessor
  ElseIf (Unit.Nodes(Found).Accessor = PROPERTY_GET) Then
    'A Get that gives an object As <class> or As Object, or a Variant (VB6, measured 2026-12-21: a store VB6 sends to
    'the default member of what a Variant Get gives compiles, and fails when the program runs with error 424 when the
    'Variant holds no object).
    GivesObject = (ObjectGroupOf(Unit, Unit.Nodes(Found).Link) <> 0)
    If IsLateVariant(Unit, Unit.Nodes(Found).Link) Then
      If (Other <> 0) Then
        If (Accessor = PROPERTY_SET) Then Name = Name & " is a property with a Property Let and no Property Set" Else Name = Name & " is a property with a Property Set and no Property Let"
        Name = Name & ": VB6 sends this store to the default member of the object its Property Get gives"
      Else
        Name = Name & " is a property with only a Property Get: VB6 sends this store to the default member of the object it gives"
      End If
      SetErrorAt Unit, Token, Name & ", a Variant, when the program runs (error 424 when it holds no object); default members are not built yet."
      Exit Sub
    End If
    If (Other <> 0) Then
      If ((Accessor = PROPERTY_SET) And GivesObject) Then
        'VB6 sets the default member of the object the Get gives.
        ReportDefaultStore Unit, Token, Name & " is a property with a Property Let and no Property Set", ObjectGroupOf(Unit, Unit.Nodes(Found).Link), _
          Accessor, 0, "its Property Get gives"
      ElseIf (Accessor = PROPERTY_SET) Then
        SetErrorAt Unit, Token, Name & " is a property with a Property Let and no Property Set: it is given a value as " & Name & " = <value>, not an object " & _
          "with Set (VB6: Type mismatch)."
      Else
        'VB6 stores the value into the default member of the object the Get gives.
        ReportDefaultStore Unit, Token, Name & " is a property with a Property Set and no Property Let", ObjectGroupOf(Unit, Unit.Nodes(Found).Link), _
          Accessor, 0, "its Property Get gives"
      End If
    ElseIf GivesObject Then
      'VB6 stores into the default member of the object the Get gives, for Set too.
      ReportDefaultStore Unit, Token, Name & " is a property with only a Property Get", ObjectGroupOf(Unit, Unit.Nodes(Found).Link), Accessor, 0, "it gives"
    ElseIf (Accessor = PROPERTY_SET) Then
      SetErrorAt Unit, Token, Name & " is a property with only a Property Get; Set cannot store into it (VB6: Invalid use of property)."
    Else
      ReportMemberNoVariable Unit, Token, Found
    End If
  ElseIf (Unit.Nodes(Found).Kind = NODE_SUB) Then
    SetErrorAt Unit, Token, Name & " is a Sub, not a field or a property; it cannot be given a value (VB6: Expected Function or variable)."
  Else
    SetErrorAt Unit, Token, Name & " is a Function, not a field or a property; it cannot be given a value."
  End If
End Sub

'Records that a store gives arguments to a field of an object (Token; Field: its Dim; Accessor: the store's,
'PROPERTY_LET or PROPERTY_SET; VB6, measured 2026-12-21). A value given so is always refused (Wrong number of
'arguments or invalid property assignment, also when the object the field holds has a default member that takes
'them); Set K(...) goes to the default member of the object K holds.
Private Sub ReportFieldArguments(Unit As SourceUnit, ByVal Token As Long, ByVal Field As Long, ByVal Accessor As Long)
  Dim Name As String

  Name = TokenText(Unit, Token)
  If ((Unit.Nodes(Field).Flags = TYPE_OBJECT) And (Accessor = PROPERTY_SET)) Then
    ReportDefaultStore Unit, Token, Name & " is a field that holds an object; it takes no arguments", ObjectGroupOf(Unit, Field), Accessor, _
      ArgumentsWritten(Unit, Token), "it holds"
  ElseIf (Unit.Nodes(Field).Flags = TYPE_OBJECT) Then
    SetErrorAt Unit, Token, Name & " is a field that holds an object; it takes no arguments, and a value is given to it with Set " & Name & _
      " = <object> (VB6: Wrong number of arguments or invalid property assignment)."
  Else
    SetErrorAt Unit, Token, Name & " is a field of the object, not an array or a property with arguments; it is given a value as " & Name & _
      " = <value> (VB6: Can't assign to read-only property)."
  End If
End Sub

'Records why a store VB6 sends to the default member of an object cannot be made (Lead: the start of the message,
'naming the member that gives the object and what it lacks; ClassNode: the object's class, or the group of late
'binding (0 too) when its class is known only when the program runs; Accessor: the store's, PROPERTY_LET or
'PROPERTY_SET; Given: the arguments the default member gets; Gives: "it gives" or "it holds", for the object).
'VB6, measured 2026-12-21: a class without a default member compiles and fails when the program runs (error 438;
'91 for Nothing), which UBE refuses when compiling as an obvious error; a default member that cannot take the store
'is refused when compiling (DefaultStoreRefusal); one that can takes it. Default members are not built yet.
Private Sub ReportDefaultStore(Unit As SourceUnit, ByVal Token As Long, ByVal Lead As String, ByVal ClassNode As Long, ByVal Accessor As Long, ByVal Given As Long, ByVal Gives As String)
  Dim DefaultNode As Long
  Dim Title As String
  Dim Reason As String

  If ((ClassNode = 0) Or IsLateGroup(Unit, ClassNode)) Then
    SetErrorAt Unit, Token, Lead & ": VB6 sends this store to the default member of the object " & Gives & " when the program runs; default members " & _
      "are not built yet."
    Exit Sub
  End If
  Title = TokenText(Unit, Unit.Nodes(ClassNode).Extra)
  DefaultNode = DefaultMemberOf(Unit, ClassNode)
  If (DefaultNode = 0) Then
    SetErrorAt Unit, Token, Lead & ": VB6 sends this store to the default member of the " & Title & " " & Gives & ", and " & Title & " has none " & _
      "(VB6: error 438 when the program runs, 91 when it is Nothing)."
    Exit Sub
  End If
  Reason = DefaultStoreRefusal(Unit, ClassNode, DefaultNode, Accessor, Given)
  If (Len(Reason) > 0) Then
    SetErrorAt Unit, Token, Lead & ": VB6 sends this store to " & TokenText(Unit, DeclarationName(Unit, DefaultNode)) & ", the default member of the " & Title & " " & _
      Gives & ", which cannot take it (VB6: " & Reason & ")."
  Else
    SetErrorAt Unit, Token, Lead & ": VB6 sends this store to " & TokenText(Unit, DeclarationName(Unit, DefaultNode)) & ", the default member of the " & Title & " " & _
      Gives & "; default members are not built yet."
  End If
End Sub

'Returns VB6's reason why the default member DefaultNode of the class ClassNode cannot take a store (Accessor:
'PROPERTY_LET or PROPERTY_SET; Given: its arguments), or "" when it can (VB6, measured 2026-12-21): a field takes
'no arguments (Wrong number of arguments or invalid property assignment) and Set only when it holds an object or a
'Variant (Invalid use of property); a property needs the store's procedure (Invalid use of property; for Set with
'arguments: Wrong number of arguments or invalid property assignment when its other procedures take fewer, else
'Type mismatch) and the arguments it takes (Argument not optional; Wrong number of arguments or invalid property
'assignment).
Private Function DefaultStoreRefusal(Unit As SourceUnit, ByVal ClassNode As Long, ByVal DefaultNode As Long, ByVal Accessor As Long, ByVal Given As Long) As String
  Dim Store As Long
  Dim Required As Long
  Dim Total As Long

  If (Unit.Nodes(DefaultNode).Kind = NODE_DIM) Then
    If (Given > 0) Then
      DefaultStoreRefusal = "Wrong number of arguments or invalid property assignment"
    ElseIf ((Accessor = PROPERTY_SET) And (Unit.Nodes(DefaultNode).Flags <> TYPE_OBJECT) And Not IsVariantDim(Unit, DefaultNode)) Then
      DefaultStoreRefusal = "Invalid use of property"
    End If
    Exit Function
  End If
  Store = FindClassAccessor(Unit, ClassNode, DeclarationName(Unit, DefaultNode), Accessor)
  If (Store = 0) Then
    If (Given = 0) Then
      DefaultStoreRefusal = "Invalid use of property"
    Else
      CountStoreArguments Unit, DefaultNode, Required, Total
      If (Given > Total) Then DefaultStoreRefusal = "Wrong number of arguments or invalid property assignment" Else DefaultStoreRefusal = "Type mismatch"
    End If
    Exit Function
  End If
  CountStoreArguments Unit, Store, Required, Total
  If (Given < Required) Then
    DefaultStoreRefusal = "Argument not optional"
  ElseIf (Given > Total) Then
    DefaultStoreRefusal = "Wrong number of arguments or invalid property assignment"
  End If
End Function

'Counts the arguments a member of a class (Member: its copy) takes, without the value a Property Let or Set gets:
'all of them (Total) and those that are not Optional (Required). A ParamArray takes any number.
Private Sub CountStoreArguments(Unit As SourceUnit, ByVal Member As Long, ByRef Required As Long, ByRef Total As Long)
  Dim Child As Long

  Required = 0
  Total = 0
  Child = Unit.Nodes(Member).FirstChild
  Do While (Child <> 0)
    If IsParameter(Unit, Child) Then
      If IsParamArray(Unit, Child) Then
        Total = 1000000
      Else
        Total = (Total + 1)
        If (Unit.Nodes(Child).Member = 0) Then Required = (Required + 1)
      End If
    End If
    Child = Unit.Nodes(Child).NextSibling
  Loop
  If ((Unit.Nodes(Member).Accessor = PROPERTY_LET) Or (Unit.Nodes(Member).Accessor = PROPERTY_SET)) Then
    If (Total > 0) Then Total = (Total - 1)
    If (Required > 0) Then Required = (Required - 1)
  End If
End Sub

'Returns how many arguments are written in parentheses right after the name Token (K(1, 2): 2), 0 without them.
Private Function ArgumentsWritten(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Index As Long
  Dim Depth As Long

  Index = (Token + 1)
  If Not SymbolIs(Unit, Index, "(") Then Exit Function
  If SymbolIs(Unit, (Index + 1), ")") Then Exit Function
  ArgumentsWritten = 1
  Do While ((Unit.Tokens(Index).Kind <> TOKEN_END_OF_LINE) And (Unit.Tokens(Index).Kind <> TOKEN_END_OF_FILE))
    If SymbolIs(Unit, Index, "(") Then
      Depth = (Depth + 1)
    ElseIf SymbolIs(Unit, Index, ")") Then
      Depth = (Depth - 1)
      If (Depth = 0) Then Exit Function
    ElseIf (SymbolIs(Unit, Index, ",") And (Depth = 1)) Then
      ArgumentsWritten = (ArgumentsWritten + 1)
    End If
    Index = (Index + 1)
  Loop
End Function

'Tells whether an expression node (a statement's call) calls a Property Get bound early: of the module or of an
'object whose class is known when compiling.
Private Function IsPropertyGetCall(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Called As Long

  If ((Unit.Nodes(Node).Kind <> NODE_CALL) And (Unit.Nodes(Node).Kind <> NODE_NAME)) Then Exit Function
  Called = Unit.Nodes(Node).Link
  If (Called = 0) Then Exit Function
  If (Unit.Nodes(Called).Accessor <> PROPERTY_GET) Then Exit Function
  If IsLateGroup(Unit, Unit.Nodes(Called).Parent) Then Exit Function
  IsPropertyGetCall = True
End Function

'Returns PROPERTY_SET when Node is part of a Set statement's target, else PROPERTY_LET (its parents up to the statement).
Private Function StoreAccessor(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Steps As Long

  StoreAccessor = PROPERTY_LET
  Do While ((Node <> 0) And (Steps < 1000))
    If (Unit.Nodes(Node).Kind = NODE_SET) Then
      StoreAccessor = PROPERTY_SET
      Exit Function
    End If
    If (Unit.Nodes(Node).Kind = NODE_ASSIGNMENT) Then Exit Function
    Node = Unit.Nodes(Node).Parent
    Steps = (Steps + 1)
  Loop
End Function

'Finds the Let or Set (Accessor: PROPERTY_LET or PROPERTY_SET) of the property a store names (Token, after Qualifier
'if not 0): of Me, of a module by name, or without a qualifier one the procedure can see, unless a variable of that
'name hides it (in the Property Get of a name, the name is its value). Returns 0 when the target is no such
'property, or after recording an error.
Private Function FindPropertyStore(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long, ByVal Qualifier As Long, ByVal Accessor As Long) As Long
  Dim Found As Long
  Dim Other As Long

  If (Qualifier = 0) Then
    If (FindVariable(Unit, Scope, Token) <> 0) Then Exit Function
    If HasError(Unit) Then Exit Function
  End If
  Found = LookUpStoreName(Unit, Scope, Token, Qualifier, AccessorSuffix(Accessor))
  If (Found = 0) Then
    'Only the other store's procedure and no Get (Me.PO(1) = 1, PO a Property Set; VB6, measured 2026-12-21: Invalid use
    'of property).
    If (LookUpStoreName(Unit, Scope, Token, Qualifier, "") <> 0) Then Exit Function
    If (Accessor = PROPERTY_LET) Then Other = PROPERTY_SET Else Other = PROPERTY_LET
    Found = LookUpStoreName(Unit, Scope, Token, Qualifier, AccessorSuffix(Other))
    If (Found = 0) Then Exit Function
    If (Unit.Nodes(Found).Accessor <> Other) Then Exit Function
    ReportOtherAccessor Unit, Token, Accessor
    Exit Function
  End If
  'The library's names for setting the clock (Date=, AddLibraryAliases) are Subs of their own.
  If (Unit.Nodes(Found).Accessor <> Accessor) Then Exit Function
  FindPropertyStore = Found
End Function

'Looks up the procedure of the name a store names (Token, after Qualifier if not 0) with Suffix (AccessorSuffix: "" for
'a Sub, Function or Property Get): of Me (Public only, FindOwnMember), of a module by name, or without a qualifier one
'the procedure can see. Returns 0 when there is none.
Private Function LookUpStoreName(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long, ByVal Qualifier As Long, ByVal Suffix As String) As Long
  Dim Key As String
  Dim Module As Long
  Dim Found As Long

  Key = TokenFolded(Unit, Token) & Suffix
  If (Qualifier = 0) Then
    Found = LookUp(Scope.Procedures, Key)
    If (Found = 0) Then Found = LookUp(Scope.Foreign, Key)
  ElseIf IsMe(Unit, Qualifier) Then
    Found = LookUp(Scope.Procedures, Key)
    If (Found <> 0) Then
      If TokenIs(Unit, Unit.Nodes(Found).Token, "private") Then Found = 0
    End If
  Else
    Module = LookUp(Scope.Modules, TokenFolded(Unit, Qualifier))
    If (Module = Unit.Root) Then
      Found = LookUp(Scope.Procedures, Key)
    ElseIf (Module <> 0) Then
      Found = LookUp(Scope.Members, TokenFolded(Unit, Qualifier) & "." & Key)
    End If
  End If
  LookUpStoreName = Found
End Function

'Records that a store goes into a property (Token) that has only the other store's procedure and no Get (Accessor: the
'store's, PROPERTY_LET or PROPERTY_SET; VB6: Invalid use of property).
Private Sub ReportOtherAccessor(Unit As SourceUnit, ByVal Token As Long, ByVal Accessor As Long)
  Dim Name As String

  Name = TokenText(Unit, Token)
  If (Accessor = PROPERTY_SET) Then
    SetErrorAt Unit, Token, Name & " is a property with a Property Let and no Property Set: it is given a value as " & Name & " = <value>, not an object " & _
      "with Set (VB6: Invalid use of property)."
  Else
    SetErrorAt Unit, Token, Name & " is a property with a Property Set and no Property Let: it is given an object with Set " & Name & " = <object> " & _
      "(VB6: Invalid use of property)."
  End If
End Sub

'Checks that a store through a property (CallNode: its call, the value the last argument) gives its Let or Set
'(Procedure) as many arguments as it has parameters before the value. Optional ones left out at the end, before
'the value, get an argument left out (no child, as between commas) in front of the value, which the call's checks
'give the default (FillDefault; VB6, measured 2026-12-21: P = 5 for Property Let P(Optional I As Long = 1, ByVal
'NewV As Long) is P(1) = 5). With named arguments (P(J:=3) = 5; VB6 too) the value is linked to its parameter
'here, and the call's checks link the others by name and give the rest their defaults (ArrangeNamedArguments).
'Returns False after recording an error.
Private Function CheckPropertyArguments(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long, ByVal Token As Long) As Boolean
  Dim Node As Long
  Dim Given As Long
  Dim Wanted As Long
  Dim Named As Boolean
  Dim Before As Long
  Dim Position As Long
  Dim Citation As String
  Dim Argument As Long
  Dim Value As Long

  Node = Unit.Nodes(CallNode).FirstChild
  Do While (Node <> 0)
    Given = (Given + 1)
    If (Unit.Nodes(Node).Qualifier <> 0) Then Named = True
    If (Unit.Nodes(Node).NextSibling <> 0) Then Before = Node
    Node = Unit.Nodes(Node).NextSibling
  Loop
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then
      Wanted = (Wanted + 1)
      'A parameter before the value that no argument is given for (Given counts the value too).
      If (Wanted >= Given) And (Unit.Nodes(Node).Member <> 0) Then Position = (Position + 1)
      Value = Node
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If Named Then
    'The value, the last argument, goes to the last parameter; the others are linked by name or in order, and
    'a name given twice, one that is no parameter or too many arguments are reported there, as in other calls.
    If (Before = 0) Then
      Unit.Nodes(Unit.Nodes(CallNode).FirstChild).Link = Value
    Else
      Unit.Nodes(Unit.Nodes(Before).NextSibling).Link = Value
    End If
    CheckPropertyArguments = True
    Exit Function
  End If
  If ((Given < Wanted) And Not Named And (Position = (Wanted - Given))) Then
    'Every parameter left out before the value is Optional: an argument left out for each.
    For Position = 1 To (Wanted - Given)
      Argument = AddNode(Unit, NODE_ARGUMENT, Token, 0)
      Unit.Nodes(Argument).Parent = CallNode
      If (Before = 0) Then
        Unit.Nodes(Argument).NextSibling = Unit.Nodes(CallNode).FirstChild
        Unit.Nodes(CallNode).FirstChild = Argument
      Else
        Unit.Nodes(Argument).NextSibling = Unit.Nodes(Before).NextSibling
        Unit.Nodes(Before).NextSibling = Argument
      End If
      Before = Argument
    Next Position
    Given = Wanted
  End If
  If (Given <> Wanted) Then
    If (Given < Wanted) Then Citation = " (VB6: Argument not optional)" Else Citation = " (VB6: Wrong number of arguments or invalid property assignment)"
    If (Wanted = 1) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a property without arguments; it is given a value as " & TokenText(Unit, Token) & " = <value> (VB6: Invalid use of property)."
    ElseIf (Wanted = 2) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a property with 1 argument before the value (" & TokenText(Unit, Token) & "(...) = <value>); " & _
        CStr(Given - 1) & " are given here" & Citation & "."
    Else
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a property with " & CStr(Wanted - 1) & " arguments before the value (" & TokenText(Unit, Token) & _
        "(...) = <value>); " & CStr(Given - 1) & " are given here" & Citation & "."
    End If
    Exit Function
  End If
  CheckPropertyArguments = True
End Function

'Makes a reference written with dots (Owner: a NODE_NAME, NODE_CALL, NODE_MEMBER after a call or element, or an
'assignment or Set) into steps when objects stand in the middle of it, using the nodes the parser reserved
'(ReserveChain): the first object (a variable or member, Me, or a Function or Property Get without arguments:
'Holder.Value) becomes a node of its own, each name after it but the last a NODE_MEMBER over the one before
'(X.Other.Name, X.Kid.Name, Make().Kid.Name), and the reference the last member over them; a call becomes one
'after its member (X.Kid.Twice(2), as Make().Twice(2)); a store's target that member (Index). A reference
'without such objects is left as it is. Returns False after recording an error.
Private Function LowerChain(Unit As SourceUnit, Scope As NameScope, ByVal Owner As Long) As Boolean
  Dim Chain As Long
  Dim First As Long
  Dim Last As Long
  Dim BaseEnd As Long
  Dim BaseKind As Long
  Dim Place As Long
  Dim Previous As Long
  Dim Part As Long
  Dim ClassNode As Long

  LowerChain = True
  Chain = Unit.Nodes(Owner).Chain
  If (Chain = 0) Then Exit Function
  Unit.Nodes(Owner).Chain = 0
  If (Unit.Nodes(Owner).Kind = NODE_MEMBER) Then
    LowerMemberRun Unit, Scope, Owner, Chain
    LowerChain = Not HasError(Unit)
    Exit Function
  End If
  First = Unit.Nodes(Owner).Qualifier
  Last = Unit.Nodes(Owner).Token
  If (First = 0) Then Exit Function
  If SymbolIs(Unit, First, ".") Then Exit Function
  If (Unit.Nodes(Owner).Kind = NODE_CALL) Then
    If (Unit.Nodes(Owner).Extra <> 0) Then Exit Function
  End If
  ClassNode = FindChainBase(Unit, Scope, First, Last, BaseEnd, BaseKind)
  If HasError(Unit) Then
    LowerChain = False
    Exit Function
  End If
  If (BaseEnd = 0) Then
    'No object in front: maybe a Function that returns a record, without parentheses (MakeR.L).
    LowerChain = LowerRecordCall(Unit, Scope, Owner, Chain, First, Last)
    Exit Function
  End If
  If (BaseEnd >= Last) Then Exit Function
  'A variable's object with one member after it (X.Name, R.First.Name) needs no steps.
  If ((BaseKind <> NODE_CALL) And ((BaseEnd + 2) >= Last)) Then Exit Function
  'Each member before the last gives an object; else the reference's own checks say what is wrong.
  For Part = (BaseEnd + 2) To (Last - 2) Step 2
    If (ClassNode = 0) Then Exit Function
    ClassNode = MemberClass(Unit, FindClassMember(Unit, ClassNode, Part))
  Next Part
  If (ClassNode = 0) Then Exit Function
  Place = Chain
  Unit.Nodes(Place).Holder = 0
  Unit.Nodes(Place).Kind = BaseKind
  Unit.Nodes(Place).Token = BaseEnd
  If (BaseEnd <> First) Then Unit.Nodes(Place).Qualifier = First
  Previous = Place
  For Part = (BaseEnd + 2) To (Last - 2) Step 2
    Place = (Place + 1)
    MakeChainStep Unit, Place, Part, Previous
    Previous = Place
  Next Part
  If (Unit.Nodes(Owner).Kind = NODE_NAME) Then
    Unit.Nodes(Owner).Kind = NODE_MEMBER
    Unit.Nodes(Owner).Extra = Last
    Unit.Nodes(Owner).Qualifier = 0
    SetChildren Unit, Owner, Previous, 0
    Exit Function
  End If
  Place = (Place + 1)
  MakeChainStep Unit, Place, Last, Previous
  Unit.Nodes(Owner).Qualifier = 0
  If (Unit.Nodes(Owner).Kind = NODE_CALL) Then
    Unit.Nodes(Place).Index = Owner
    Unit.Nodes(Owner).Extra = Place
  Else
    Unit.Nodes(Place).Flags = CALL_TARGET
    Unit.Nodes(Owner).Index = Place
  End If
End Function

'Makes a reference written with dots that starts with a Function that returns a record, without parentheses
'(Owner: a NODE_NAME, MakeB.Inner.L, a NODE_CALL, MakeB.A(2), or a store, MakeB.Inner.L = 5; First to Last
'its names), what the parser makes of MakeB().Inner.L, MakeB().A(2) and MakeB().Inner.L = 5, as VB6 reads it
'(measured 2026-12-18): the first reserved node (Chain on, ReserveChain) the call, and the members after it a
'NODE_MEMBER over the call (the name itself, or for an element or a store the last reserved node, with the
'element after it or as the store's target). The reserved nodes between are left for
'the member's own steps (LowerMemberRun), when an object stands in the record. A reference that does not start
'so is left as it is. Returns False after recording an error.
Private Function LowerRecordCall(Unit As SourceUnit, Scope As NameScope, ByVal Owner As Long, ByVal Chain As Long, ByVal First As Long, ByVal Last As Long) As Boolean
  Dim BaseEnd As Long
  Dim Reserved As Long
  Dim Member As Long
  Dim Index As Long

  If ((Unit.Nodes(Owner).Kind <> NODE_NAME) And (Unit.Nodes(Owner).Kind <> NODE_CALL) And (Unit.Nodes(Owner).Kind <> NODE_ASSIGNMENT) And _
      (Unit.Nodes(Owner).Kind <> NODE_SET)) Then
    LowerRecordCall = True
    Exit Function
  End If
  If (FindRecordFunctionBase(Unit, Scope, First, Last, BaseEnd) = 0) Then
    LowerRecordCall = Not HasError(Unit)
    Exit Function
  End If
  'The nodes reserved for it, from Chain on (before a name or call, after a store's node).
  Reserved = 0
  Do While ((Chain + Reserved) <= Unit.NodeCount)
    If ((Chain + Reserved) = Owner) Then Exit Do
    If (Unit.Nodes(Chain + Reserved).Kind <> NODE_UNUSED) Then Exit Do
    If (Unit.Nodes(Chain + Reserved).Holder <> Owner) Then Exit Do
    Reserved = (Reserved + 1)
  Loop
  If ((Reserved < 1) Or ((Unit.Nodes(Owner).Kind <> NODE_NAME) And (Reserved < 2))) Then
    SetErrorAt Unit, First, "Internal error: no room for the call of " & TokenText(Unit, BaseEnd) & " (LowerRecordCall)."
    Exit Function
  End If
  'The call, without arguments (CheckCall adds the Optional ones left out, or says which are missing).
  Unit.Nodes(Chain).Kind = NODE_CALL
  Unit.Nodes(Chain).Token = BaseEnd
  If (BaseEnd <> First) Then Unit.Nodes(Chain).Qualifier = First Else Unit.Nodes(Chain).Qualifier = 0
  Unit.Nodes(Chain).Holder = 0
  Unit.Nodes(Chain).Flags = 0
  Unit.Nodes(Chain).Extra = 0
  SetChildren Unit, Chain, 0, 0
  If (Unit.Nodes(Owner).Kind = NODE_NAME) Then
    Member = Owner
  ElseIf (Unit.Nodes(Owner).Kind = NODE_CALL) Then
    'The element after the members (MakeB.A(2)): the last reserved node is the members, the element its Index.
    Member = (Chain + Reserved - 1)
    Unit.Nodes(Member).Holder = 0
    Unit.Nodes(Member).Flags = 0
    Unit.Nodes(Member).Index = Owner
    Unit.Nodes(Owner).Extra = Member
    Reserved = (Reserved - 1)
  Else
    'A store's target (MakeR.L = 5, Set MakeQ.O = X): the last reserved node is the members, the store's target (Index), as an
    'element's member is (T(1).L = 5); the store goes into the call's record, which is dropped (VB6, measured
    '2026-12-18).
    Member = (Chain + Reserved - 1)
    Unit.Nodes(Member).Holder = 0
    Unit.Nodes(Member).Flags = CALL_TARGET
    Unit.Nodes(Member).Index = 0
    Unit.Nodes(Owner).Index = Member
    Reserved = (Reserved - 1)
  End If
  Unit.Nodes(Member).Kind = NODE_MEMBER
  Unit.Nodes(Member).Token = (BaseEnd + 2)
  Unit.Nodes(Member).Extra = Last
  Unit.Nodes(Member).Qualifier = 0
  Unit.Nodes(Owner).Qualifier = 0
  SetChildren Unit, Member, Chain, 0
  Unit.Nodes(Chain).Parent = Member
  'The nodes between, for the member's own steps.
  If (Reserved > 1) Then
    For Index = (Chain + 1) To (Chain + Reserved - 1)
      Unit.Nodes(Index).Holder = Member
    Next Index
    Unit.Nodes(Member).Chain = (Chain + 1)
  End If
  LowerRecordCall = True
End Function

'Finds a Function that returns a record (not a Variant) at the start of a reference written with dots (First to
'Last, the names every second token), maybe after a module's name (Module2.MakeR.L), with members after it:
'BaseEnd = its name. A variable of that name wins (VB6: inside MakeR, MakeR.L is its own value). Returns the
'Function, or 0.
Private Function FindRecordFunctionBase(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Last As Long, ByRef BaseEnd As Long) As Long
  Dim Found As Long
  Dim Group As Long
  Dim Part As Long
  Dim Value As Long

  BaseEnd = 0
  If TokenIs(Unit, First, "me") Then Exit Function
  If (FindVariable(Unit, Scope, First) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  Part = First
  Found = LookUpProcedure(Unit, Scope, First)
  If HasError(Unit) Then Exit Function
  If (Found = 0) Then
    Group = LookUp(Scope.Modules, TokenFolded(Unit, First))
    If (Group = 0) Then Exit Function
    Part = (First + 2)
    If (Part >= Last) Then Exit Function
    If (Group = Unit.Root) Then
      Found = LookUp(Scope.Procedures, TokenFolded(Unit, Part))
    Else
      Found = LookUp(Scope.Members, TokenFolded(Unit, First) & "." & TokenFolded(Unit, Part))
    End If
    If (Found = 0) Then Exit Function
  End If
  If (Part >= Last) Then Exit Function
  If Not IsProcedure(Unit, Found) Then Exit Function
  If (Unit.Nodes(Found).Kind <> NODE_FUNCTION) Then Exit Function
  Value = Unit.Nodes(Found).Link
  If (Value = 0) Then Exit Function
  If (Unit.Nodes(Value).Flags <> TYPE_RECORD) Then Exit Function
  If IsVariantRecord(Unit, Unit.Nodes(Value).Record) Then Exit Function
  BaseEnd = Part
  FindRecordFunctionBase = Found
End Function

'Makes a reserved node (Place) the member Part (a name token) of the object Previous gives.
Private Sub MakeChainStep(Unit As SourceUnit, ByVal Place As Long, ByVal Part As Long, ByVal Previous As Long)
  Unit.Nodes(Place).Kind = NODE_MEMBER
  Unit.Nodes(Place).Token = Part
  Unit.Nodes(Place).Extra = Part
  Unit.Nodes(Place).Holder = 0
  Unit.Nodes(Place).Flags = 0
  SetChildren Unit, Place, Previous, 0
  Unit.Nodes(Previous).Parent = Place
End Sub

'Makes the members after a call or element (Owner: a NODE_MEMBER with more than one name, Make().Kid.Name) one
'NODE_MEMBER each (in the nodes reserved from Chain on) when the call or element gives an object and each
'member but the last gives one too: a field or a Function without arguments of the class. When it gives a record
'instead (R(1).First.Run, MakePair().First.Twice(2)), the record's members up to the first object are one step
'(R(1).First) and the members after it are lowered the same way. Members of a record alone are left as they are.
Private Sub LowerMemberRun(Unit As SourceUnit, Scope As NameScope, ByVal Owner As Long, ByVal Chain As Long)
  Dim Inner As Long
  Dim ClassNode As Long
  Dim Part As Long
  Dim Place As Long
  Dim Previous As Long
  Dim RecordEnd As Long
  Dim Member As Long

  Inner = Unit.Nodes(Owner).FirstChild
  If IsObjectValue(Unit, Inner) Then
    ClassNode = MemberGroup(Unit, ObjectClass(Unit, Inner))
  ElseIf IsCheckedLateVariant(Unit, Inner) Then
    'A checked Variant element (A(0).Inner.X, V(0).Inner.X read: the steps come after the element): the object
    'it holds (late binding).
    ClassNode = LateGroup(Unit)
  Else
    ClassNode = StaticObjectClass(Unit, Scope, Inner)
  End If
  If HasError(Unit) Then Exit Sub
  If (ClassNode = 0) Then
    ClassNode = RecordObjectClass(Unit, Scope, Inner, Unit.Nodes(Owner).Token, Unit.Nodes(Owner).Extra, RecordEnd)
    If HasError(Unit) Then Exit Sub
    If (ClassNode = 0) Then Exit Sub
  Else
    RecordEnd = (Unit.Nodes(Owner).Token - 2)
  End If
  For Part = (RecordEnd + 2) To (Unit.Nodes(Owner).Extra - 2) Step 2
    If (ClassNode = 0) Then Exit Sub
    ClassNode = MemberClass(Unit, FindClassMember(Unit, ClassNode, Part))
  Next Part
  If (ClassNode = 0) Then Exit Sub
  If ((RecordEnd >= Unit.Nodes(Owner).Token) And ((RecordEnd + 2) = Unit.Nodes(Owner).Extra)) Then
    'A field of the record's object (R(1).First.Name) stays a walk through the record (CheckCallMembers), which
    'reads the object only where it is used: a store into it reads it after the value (VB6: the value may let
    'go of it, class-record-ends).
    Member = FindClassMember(Unit, ClassNode, Unit.Nodes(Owner).Extra)
    If (Member <> 0) Then
      If (Unit.Nodes(Member).Kind = NODE_DIM) Then Exit Sub
    End If
  End If
  If ((RecordEnd < Unit.Nodes(Owner).Token) And (Unit.Nodes(Inner).Kind = NODE_CALL) And (Unit.Nodes(Inner).Flags = CALL_TARGET)) Then
    'In a store's target, the call or element gives the object the members go through (V(0).Inner.X = 13,
    'A(1)(0).Inner.X = 8): it is read, not stored into, as ResolveStoreTarget reads the one before a single member.
    Unit.Nodes(Inner).Flags = 0
  End If
  Previous = Inner
  Place = Chain
  If (RecordEnd >= Unit.Nodes(Owner).Token) Then
    'The record's members up to the object: one member run over the call or element (R(1).First).
    MakeChainStep Unit, Place, RecordEnd, Previous
    Unit.Nodes(Place).Token = Unit.Nodes(Owner).Token
    Previous = Place
    Place = (Place + 1)
  End If
  For Part = (RecordEnd + 2) To (Unit.Nodes(Owner).Extra - 2) Step 2
    MakeChainStep Unit, Place, Part, Previous
    Previous = Place
    Place = (Place + 1)
  Next Part
  Unit.Nodes(Owner).Token = Unit.Nodes(Owner).Extra
  SetChildren Unit, Owner, Previous, 0
End Sub

'Tells whether Node is a checked Variant element whose value is not read yet, outside the library's module
'Variants: an element of an array of Variants (A(0): a NODE_INDEX) or of the array a Variant holds (V(0),
'A(0)(1), F()(0): a NODE_VARIANT_OPERATION). Its members are late-bound.
Private Function IsCheckedLateVariant(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If ((Unit.Nodes(Node).Kind <> NODE_VARIANT_OPERATION) And (Unit.Nodes(Node).Kind <> NODE_INDEX)) Then Exit Function
  If ((Unit.Index >= Unit.FirstLibrary) And (FoldName(Unit.ModuleName) = "variants")) Then Exit Function
  IsCheckedLateVariant = IsUnreadVariant(Unit, Node)
End Function

'For the members First to Last after a call or element that gives a record (Inner: an element of an array of
'records, or a call of a Function that returns one), finds the first member that holds an object of a class,
'through records inside records: RecordEnd = its name, and returns its class (a NODE_CLASS). Returns 0 when
'there is none before Last, or when Inner gives no record that is known from the names alone.
Private Function RecordObjectClass(Unit As SourceUnit, Scope As NameScope, ByVal Inner As Long, ByVal First As Long, ByVal Last As Long, ByRef RecordEnd As Long) As Long
  Dim Found As Long
  Dim TypeNode As Long
  Dim Part As Long
  Dim Element As Boolean
  Dim ClassNode As Long

  RecordEnd = 0
  If ((Unit.Nodes(Inner).Kind <> NODE_INDEX) And (Unit.Nodes(Inner).Kind <> NODE_CALL)) Then Exit Function
  'The record the element or call gives, from its names (StaticDeclaration): also through records, modules and With
  '(S.I(1), Program.GT(1), .I(1), MakeR().I(1)), before the store's own checks have read them.
  Found = StaticDeclaration(Unit, Scope, Inner, Element)
  If HasError(Unit) Then Exit Function
  StaticGiven Unit, Found, Element, ClassNode, TypeNode
  If (TypeNode = 0) Then Exit Function
  For Part = First To (Last - 2) Step 2
    If IsVariantRecord(Unit, TypeNode) Then Exit Function
    Found = LookUp(Scope.Fields, MemberKey(Unit, TypeNode, Part))
    If (Found = 0) Then Exit Function
    If (ObjectGroupOf(Unit, Found) <> 0) Then
      If (Unit.Nodes(Found).Bounds <> 0) Then Exit Function
      RecordEnd = Part
      RecordObjectClass = ObjectGroupOf(Unit, Found)
      Exit Function
    End If
    If (Unit.Nodes(Found).Flags <> TYPE_RECORD) Then Exit Function
    If (Unit.Nodes(Found).Bounds <> 0) Then Exit Function
    TypeNode = Unit.Nodes(Found).Record
  Next Part
End Function

'Returns the class (its NODE_CLASS) of the object a member of a class gives (Member: its copy, or 0): a field
'declared As <class>, or a Function or Property Get that returns one; else 0.
Private Function MemberClass(Unit As SourceUnit, ByVal Member As Long) As Long
  If (Member = 0) Then Exit Function
  If (Unit.Nodes(Member).Kind = NODE_FUNCTION) Then Member = Unit.Nodes(Member).Link
  If (Member = 0) Then Exit Function
  MemberClass = ObjectGroupOf(Unit, Member)
End Function

'Returns the NODE_CLASS whose members the object a Dim holds has (a variable, field or Function value): its
'class's, or the group of late binding (LateGroup) for one As Object or a Variant; 0 for any other Dim.
Private Function ObjectGroupOf(Unit As SourceUnit, ByVal Node As Long) As Long
  If (Node = 0) Then Exit Function
  If IsObjectDim(Unit, Node) Then
    ObjectGroupOf = MemberGroup(Unit, Unit.Nodes(Node).Record)
  ElseIf IsLateVariant(Unit, Node) Then
    ObjectGroupOf = LateGroup(Unit)
  End If
End Function

'Finds where the first object stands in a reference written with dots (First to Last, the names every second
'token), from the names alone: BaseEnd = the name that gives it, BaseKind = NODE_NAME (a variable, a record's
'member or a module's variable: R.First), NODE_CALL (a Function or Property Get without arguments, maybe after
'a module's name: Module2.Holder) or NODE_ME. Returns its class (a NODE_CLASS), or 0 with BaseEnd = 0 when
'there is none; what is wrong with the reference is left to its own checks.
Private Function FindChainBase(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Last As Long, ByRef BaseEnd As Long, ByRef BaseKind As Long) As Long
  Dim Found As Long
  Dim Group As Long
  Dim Part As Long

  BaseEnd = 0
  BaseKind = 0
  If TokenIs(Unit, First, "me") Then
    If Not Unit.IsClass Then Exit Function
    BaseEnd = First
    BaseKind = NODE_ME
    FindChainBase = ClassNodeOf(Unit, Unit.Index)
    Exit Function
  End If
  Part = First
  Found = FindVariable(Unit, Scope, First)
  If HasError(Unit) Then Exit Function
  If (Found = 0) Then
    Found = LookUpProcedure(Unit, Scope, First)
    If HasError(Unit) Then Exit Function
    If (Found = 0) Then
      'A module's name in front: Module2.Holder.Value.
      Group = LookUp(Scope.Modules, TokenFolded(Unit, First))
      If (Group = 0) Then Exit Function
      Part = (First + 2)
      If (Part > Last) Then Exit Function
      If (Group = Unit.Root) Then
        Found = LookUp(Scope.Module, TokenFolded(Unit, Part))
        If (Found = 0) Then Found = LookUp(Scope.Procedures, TokenFolded(Unit, Part))
      Else
        Found = LookUp(Scope.Members, TokenFolded(Unit, First) & "." & TokenFolded(Unit, Part))
      End If
      If (Found = 0) Then Exit Function
    End If
  End If
  Do
    If IsProcedure(Unit, Found) Then
      If (Unit.Nodes(Found).Kind <> NODE_FUNCTION) Then Exit Function
      If (RequiredCount(Unit, Found) <> 0) Then Exit Function
      If (ObjectGroupOf(Unit, Unit.Nodes(Found).Link) = 0) Then Exit Function
      BaseEnd = Part
      BaseKind = NODE_CALL
      FindChainBase = ObjectGroupOf(Unit, Unit.Nodes(Found).Link)
      Exit Function
    End If
    If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
    If (Unit.Nodes(Found).Bounds <> 0) Then Exit Function
    If (ObjectGroupOf(Unit, Found) <> 0) Then
      BaseEnd = Part
      BaseKind = NODE_NAME
      FindChainBase = ObjectGroupOf(Unit, Found)
      Exit Function
    End If
    If (Unit.Nodes(Found).Flags <> TYPE_RECORD) Then Exit Function
    If IsVariantRecord(Unit, Unit.Nodes(Found).Record) Then Exit Function
    If (Part >= Last) Then Exit Function
    Part = (Part + 2)
    Found = LookUp(Scope.Fields, MemberKey(Unit, Unit.Nodes(Found).Record, Part))
    If (Found = 0) Then Exit Function
  Loop
End Function

'Returns the class (a NODE_CLASS) of the object an expression node gives, worked out from its names before it
'is checked (StaticDeclaration: a variable, a call of a Function, an element of an array of objects or Variants,
'names written with dots through modules, records and objects, members after a call or an element, Me), the group
'of late binding (LateGroup) for an object As Object or a Variant's, or 0 when it gives none or that is not known so.
Private Function StaticObjectClass(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Long
  Dim Declaration As Long
  Dim Element As Boolean
  Dim RecordNode As Long

  If (Unit.Nodes(Node).Kind = NODE_ME) Then
    If Unit.IsClass Then StaticObjectClass = ClassNodeOf(Unit, Unit.Index)
    Exit Function
  End If
  Declaration = StaticDeclaration(Unit, Scope, Node, Element)
  If HasError(Unit) Then Exit Function
  StaticGiven Unit, Declaration, Element, StaticObjectClass, RecordNode
End Function

'Works out what a declaration gives (Declaration: a Dim, or 0; Element: an element of it is meant, of its array or
'of the array the Variant holds): ClassNode = the class of its object (the group of late binding for As Object or a
'Variant, but in the library's module Variants, which reads a Variant's own parts), or RecordNode = the NODE_TYPE of
'its record; both 0 for anything else (a number, a String, a whole array).
Private Sub StaticGiven(Unit As SourceUnit, ByVal Declaration As Long, ByVal Element As Boolean, ByRef ClassNode As Long, ByRef RecordNode As Long)
  Dim InVariants As Boolean

  ClassNode = 0
  RecordNode = 0
  If (Declaration = 0) Then Exit Sub
  If (Unit.Nodes(Declaration).Kind <> NODE_DIM) Then Exit Sub
  InVariants = ((Unit.Index >= Unit.FirstLibrary) And (FoldName(Unit.ModuleName) = "variants"))
  If (Unit.Nodes(Declaration).Bounds <> 0) Then
    'A whole array gives nothing here.
    If Not Element Then Exit Sub
  ElseIf Element Then
    'An element of the array a Variant holds: a Variant.
    If (IsVariantDim(Unit, Declaration) And Not InVariants) Then ClassNode = LateGroup(Unit)
    Exit Sub
  End If
  If (Unit.Nodes(Declaration).Flags = TYPE_OBJECT) Then
    ClassNode = MemberGroup(Unit, Unit.Nodes(Declaration).Record)
  ElseIf (Unit.Nodes(Declaration).Flags = TYPE_RECORD) Then
    If IsVariantRecord(Unit, Unit.Nodes(Declaration).Record) Then
      If Not InVariants Then ClassNode = LateGroup(Unit)
    Else
      RecordNode = Unit.Nodes(Declaration).Record
    End If
  End If
End Sub

'Returns the declaration whose type the value of an expression node has, worked out from its names before it is
'checked (a variable, record member or field: its Dim; a call of a Function or Property Get: the Dim of its value),
'with Element = True when the node is an element of it (A(1), R.KA(1), T(1).V(2), Program.A(1): of its array; V(0),
'X.V(1): of the array a Variant holds). Returns 0 when that is not known so.
Private Function StaticDeclaration(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByRef Element As Boolean) As Long
  Dim Found As Long
  Dim Inner As Boolean
  Dim ClassNode As Long
  Dim RecordNode As Long
  Dim Part As Long

  Element = False
  Select Case Unit.Nodes(Node).Kind
    Case NODE_NAME
      If (Unit.Nodes(Node).Qualifier = 0) Then
        StaticDeclaration = StaticNameDeclaration(Unit, Scope, Unit.Nodes(Node).Token)
      ElseIf Not SymbolIs(Unit, Unit.Nodes(Node).Qualifier, ".") Then
        StaticDeclaration = StaticPathDeclaration(Unit, Scope, Unit.Nodes(Node).Qualifier, Unit.Nodes(Node).Token)
      End If
    Case NODE_CALL
      If (Unit.Nodes(Node).Extra <> 0) Then
        Found = StaticDeclaration(Unit, Scope, Unit.Nodes(Node).Extra, Inner)
        If (Found = 0) Then Exit Function
        If (Unit.Nodes(Unit.Nodes(Node).Extra).Kind = NODE_MEMBER) Then
          'The member's arguments: a Function or Property Get called with them, or an element of an array or of the
          'array a Variant holds.
          Element = Not IsFunctionValue(Unit, Found)
        Else
          'An element of the array a call or an element gives (F()(2), A(1)(2), V(0)(1)).
          Element = True
        End If
        StaticDeclaration = Found
      Else
        If (Unit.Nodes(Node).Qualifier = 0) Then
          Found = FindVariable(Unit, Scope, Unit.Nodes(Node).Token)
          If HasError(Unit) Then Exit Function
          If (Found <> 0) Then
            If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
            'Inside a Function of that name, F(...) calls it (CheckCall).
            If IsFunctionValue(Unit, Found) Then Exit Function
            Element = True
            StaticDeclaration = Found
            Exit Function
          End If
          Found = StaticNameDeclaration(Unit, Scope, Unit.Nodes(Node).Token)
        ElseIf Not SymbolIs(Unit, Unit.Nodes(Node).Qualifier, ".") Then
          Found = StaticPathDeclaration(Unit, Scope, Unit.Nodes(Node).Qualifier, Unit.Nodes(Node).Token)
        End If
        If (Found = 0) Then Exit Function
        Element = Not IsFunctionValue(Unit, Found)
        StaticDeclaration = Found
      End If
    Case NODE_INDEX
      'An element, checked already.
      Element = True
      StaticDeclaration = ArrayOf(Unit, Node)
    Case NODE_MEMBER
      'Its names, from what the node before them gives (an object's members or a record's).
      If (Unit.Nodes(Unit.Nodes(Node).FirstChild).Kind = NODE_ME) Then
        If Unit.IsClass Then ClassNode = ClassNodeOf(Unit, Unit.Index)
      Else
        Found = StaticDeclaration(Unit, Scope, Unit.Nodes(Node).FirstChild, Inner)
        StaticGiven Unit, Found, Inner, ClassNode, RecordNode
      End If
      For Part = Unit.Nodes(Node).Token To Unit.Nodes(Node).Extra Step 2
        Found = StaticMemberDeclaration(Unit, Scope, ClassNode, RecordNode, Part)
        If (Found = 0) Then Exit Function
        If (Part = Unit.Nodes(Node).Extra) Then Exit For
        StaticGiven Unit, Found, False, ClassNode, RecordNode
      Next Part
      StaticDeclaration = Found
  End Select
End Function

'Returns the declaration a name alone stands for, from the names the procedure can see: a variable's Dim, or the Dim
'of the value of a Function or Property Get of that name; else 0.
Private Function StaticNameDeclaration(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  Dim Found As Long

  Found = FindVariable(Unit, Scope, Token)
  If HasError(Unit) Then Exit Function
  If (Found = 0) Then
    Found = LookUpProcedure(Unit, Scope, Token)
    If HasError(Unit) Then Exit Function
  End If
  StaticNameDeclaration = ValueDeclaration(Unit, Found)
End Function

'Returns the Dim a found name gives its value from (Found: a Dim, or a Function or Property Get whose value's Dim is
'returned), or 0 for anything else (a constant, a Sub, 0).
Private Function ValueDeclaration(Unit As SourceUnit, ByVal Found As Long) As Long
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then Found = Unit.Nodes(Found).Link
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Kind = NODE_DIM) Then ValueDeclaration = Found
End Function

'Returns the declaration of the member Part of what ClassNode or RecordNode is (StaticGiven): a field's or record
'member's Dim, or the Dim of the value of a Function or Property Get of the class; a member of an object reached late
'is a Variant. Returns 0 when there is no such member.
Private Function StaticMemberDeclaration(Unit As SourceUnit, Scope As NameScope, ByVal ClassNode As Long, ByVal RecordNode As Long, ByVal Part As Long) As Long
  If (ClassNode <> 0) Then
    StaticMemberDeclaration = ValueDeclaration(Unit, FindClassMember(Unit, ClassNode, Part))
  ElseIf (RecordNode <> 0) Then
    StaticMemberDeclaration = ValueDeclaration(Unit, LookUp(Scope.Fields, MemberKey(Unit, RecordNode, Part)))
  End If
End Function

'Returns the declaration a name written with dots stands for (First to Last, the names every second token), from
'the names alone: Me's members, a variable, a Function or Property Get without arguments, or a module's name in front
'(Module2.O, Program.A), then each name after it a member of the record or object the one before gives
'(StaticMemberDeclaration). Returns 0 when that is not known so.
Private Function StaticPathDeclaration(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Last As Long) As Long
  Dim Found As Long
  Dim Group As Long
  Dim Part As Long
  Dim ClassNode As Long
  Dim RecordNode As Long

  Part = First
  If TokenIs(Unit, First, "me") Then
    If Not Unit.IsClass Then Exit Function
    If (First = Last) Then Exit Function
    ClassNode = ClassNodeOf(Unit, Unit.Index)
  Else
    Found = FindVariable(Unit, Scope, First)
    If HasError(Unit) Then Exit Function
    If (Found = 0) Then
      Found = LookUpProcedure(Unit, Scope, First)
      If HasError(Unit) Then Exit Function
    End If
    If (Found = 0) Then
      'A module's name in front (Module2.O, Program.A).
      Group = LookUp(Scope.Modules, TokenFolded(Unit, First))
      If (Group = 0) Then Exit Function
      Part = (First + 2)
      If (Part > Last) Then Exit Function
      If (Group = Unit.Root) Then
        Found = LookUp(Scope.Module, TokenFolded(Unit, Part))
        If (Found = 0) Then Found = LookUp(Scope.Procedures, TokenFolded(Unit, Part))
      Else
        Found = LookUp(Scope.Members, TokenFolded(Unit, First) & "." & TokenFolded(Unit, Part))
      End If
    End If
    Found = ValueDeclaration(Unit, Found)
    If (Found = 0) Then Exit Function
    If (Part = Last) Then
      StaticPathDeclaration = Found
      Exit Function
    End If
    StaticGiven Unit, Found, False, ClassNode, RecordNode
  End If
  Do While (Part < Last)
    Part = (Part + 2)
    Found = StaticMemberDeclaration(Unit, Scope, ClassNode, RecordNode, Part)
    If (Found = 0) Then Exit Function
    If (Part = Last) Then Exit Do
    StaticGiven Unit, Found, False, ClassNode, RecordNode
  Loop
  StaticPathDeclaration = Found
End Function

'Tells whether a call in a store's target (Node: Flags = CALL_TARGET) gives the object whose member the store
'goes into (Make().Name = "a", X.Kid().Name = "a"), rather than being an array's element (A(1).Name = "a").
Private Function IsHeldTargetCall(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim BaseEnd As Long
  Dim BaseKind As Long
  Dim ClassNode As Long
  Dim After As Long

  'Only a call a member follows (the target itself, Set R.A(1) = X, is the element stored into).
  After = NodeAfter(Unit, Node)
  If (After = 0) Then Exit Function
  If (Unit.Nodes(After).Kind <> NODE_MEMBER) Then Exit Function
  If (Unit.Nodes(After).FirstChild <> Node) Then Exit Function
  If ((Unit.Nodes(Node).Qualifier = 0) And (Unit.Nodes(Node).Extra = 0)) Then
    Found = FindVariable(Unit, Scope, Unit.Nodes(Node).Token)
    If (Found <> 0) Then Exit Function
  ElseIf ((Unit.Nodes(Node).Qualifier <> 0) And (Unit.Nodes(Node).Extra = 0)) Then
    If Not SymbolIs(Unit, Unit.Nodes(Node).Qualifier, ".") Then
      'A Variant the names reach (R.V(2) = 5, Module2.V(1) = 5): an element of the array it holds, not the
      'object a late call gives.
      ClassNode = FindChainBase(Unit, Scope, Unit.Nodes(Node).Qualifier, Unit.Nodes(Node).Token, BaseEnd, BaseKind)
      If HasError(Unit) Then Exit Function
      If ((BaseEnd = (Unit.Nodes(Node).Token - 2)) And (BaseKind = NODE_NAME) And (ClassNode <> 0)) Then
        'A Variant field of the object a variable holds (X.V(1) = 5): an element of the array it holds (CheckCall).
        If Not IsLateGroup(Unit, ClassNode) Then
          Member = FindClassMember(Unit, ClassNode, Unit.Nodes(Node).Token)
          If (Member <> 0) Then
            If (Unit.Nodes(Member).Kind = NODE_DIM) Then
              If (IsVariantDim(Unit, Member) And (Unit.Nodes(Member).Bounds = 0)) Then Exit Function
            End If
          End If
        End If
      End If
      If ((BaseEnd = Unit.Nodes(Node).Token) And (BaseKind = NODE_NAME)) Then
        Found = FindPath(Unit, Scope, Unit.Nodes(Node).Qualifier, Unit.Nodes(Node).Token, Member, Offset)
        If HasError(Unit) Then Exit Function
        If (Member <> 0) Then Found = Member
        If (Found <> 0) Then
          If IsVariantDim(Unit, Found) Then Exit Function
        End If
      End If
    End If
  ElseIf (Unit.Nodes(Node).Extra <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Node).Extra).Kind <> NODE_MEMBER) Then
      'An element of the array a call gives, or the Variant a call gives holds (Items()(1).Name = "a", Gives()(1) = 5):
      'the element is the place the store goes through (CheckCallElement), the call is checked.
      Exit Function
    ElseIf (HeldVariantField(Unit, Node) <> 0) Then
      'A Variant field of the object a call or an element gives (Make().V(1) = 5): an element of its array.
      Exit Function
    End If
  End If
  IsHeldTargetCall = (StaticObjectClass(Unit, Scope, Node) <> 0)
End Function

'Tells whether a call in a store's target (Node: Flags = CALL_TARGET) is a call of a Function that returns a
'record, with members of that record after it (MakeS(5).L = 6, MakeR().A(1) = 5), rather than an array's
'element (T(1).L = 5): an array or variable of the name wins, as in a value.
Private Function IsRecordTargetCall(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Found As Long
  Dim After As Long

  If (Unit.Nodes(Node).Extra <> 0) Then Exit Function
  If (Unit.Nodes(Node).Qualifier <> 0) Then
    If SymbolIs(Unit, Unit.Nodes(Node).Qualifier, ".") Then Exit Function
    'Module2.MakeS(5).L = 6: the module's Function.
    If (LookUp(Scope.Modules, TokenFolded(Unit, Unit.Nodes(Node).Qualifier)) = 0) Then Exit Function
    If ((Unit.Nodes(Node).Token - 2) <> Unit.Nodes(Node).Qualifier) Then Exit Function
  Else
    If (FindVariable(Unit, Scope, Unit.Nodes(Node).Token) <> 0) Then Exit Function
    If HasError(Unit) Then Exit Function
  End If
  If (FindRecordFunctionBase(Unit, Scope, FirstOfCall(Unit, Node), (Unit.Nodes(Node).Token + 2), Found) = 0) Then Exit Function
  'Members of its record follow it.
  After = NodeAfter(Unit, Node)
  If (After = 0) Then Exit Function
  If (Unit.Nodes(After).Kind <> NODE_MEMBER) Then Exit Function
  IsRecordTargetCall = (Unit.Nodes(After).FirstChild = Node)
End Function

'Returns the first token of a call's name: its module's name in front, or the name itself.
Private Function FirstOfCall(Unit As SourceUnit, ByVal Node As Long) As Long
  If (Unit.Nodes(Node).Qualifier <> 0) Then FirstOfCall = Unit.Nodes(Node).Qualifier Else FirstOfCall = Unit.Nodes(Node).Token
End Function

'Checks Date = X, Time = X, Date$ = X or Time$ = X (Statement, a NODE_ASSIGNMENT whose name is no variable;
'the parser reserved a call after the value, its Bounds): when the name is the library's (a Function Time of
'the program's own wins, as any name of its own), the statement becomes a call of the library procedure that
'sets the PC's clock (AddLibraryAliases), with the value as its argument. Date and Time take a Date or a
'String (read as a Date); a number is refused, where VB6 gives error 13 (Type mismatch) when the program runs.
'Returns False after recording an error.
Private Function CheckClockSetting(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim Token As Long
  Dim Found As Long
  Dim Setter As Long
  Dim CallNode As Long
  Dim Argument As Long
  Dim Top As Long

  Token = Unit.Nodes(Statement).Token
  Found = LookUpProcedure(Unit, Scope, Token)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    If IsLibraryProcedure(Unit, Found) Then Setter = LookUp(Scope.Foreign, TokenFolded(Unit, Token) & "=")
  End If
  If (Setter = 0) Then
    ReportNotVariable Unit, Scope, Token
    Exit Function
  End If
  CallNode = Unit.Nodes(Statement).Bounds
  Argument = Unit.Nodes(CallNode).FirstChild
  Unit.Nodes(Argument).Kind = NODE_ARGUMENT
  Unit.Nodes(CallNode).Kind = NODE_CALL
  Unit.Nodes(CallNode).Bounds = Setter
  Unit.Nodes(Statement).Kind = NODE_CALL_STATEMENT
  Unit.Nodes(Statement).Extra = CallNode
  Unit.Nodes(Statement).Bounds = 0
  If Not CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, CallNode) Then Exit Function
  If (TokenIs(Unit, Token, "date") Or TokenIs(Unit, Token, "time")) Then
    Top = Unit.Nodes(Argument).FirstChild
    'A String is read as a Date (the argument's Size says so); any number but a Date is refused.
    If ((Unit.Nodes(Argument).Size <> CONVERT_TO_NUMBER) And (Unit.Nodes(Top).Numeric <> TYPE_DATE)) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), TokenText(Unit, Token) & " is set from a Date or a String, not a number (VB6: Type mismatch)."
      Exit Function
    End If
  End If
  CheckClockSetting = True
End Function

'Returns the procedure of the library's module Files that a file statement's call stands for (Which:
'FILE_OPEN, FILE_CLOSE, FILE_PRINT, FILE_LINE_INPUT or FILE_FLUSH; modParser's ParseFileStatement), or 0 when the library
'has none.
Private Function FileProcedure(Unit As SourceUnit, ByVal Which As Long) As Long
  Select Case Which
    Case FILE_OPEN
      FileProcedure = FindLibraryProcedure(Unit, "files", "fileopen")
    Case FILE_CLOSE
      FileProcedure = FindLibraryProcedure(Unit, "files", "fileclose")
    Case FILE_PRINT
      FileProcedure = FindLibraryProcedure(Unit, "files", "fileprint")
    Case FILE_LINE_INPUT
      FileProcedure = FindLibraryProcedure(Unit, "files", "filelineinput")
    Case FILE_FLUSH
      FileProcedure = FindLibraryProcedure(Unit, "files", "flush")
  End Select
End Function

'Checks a call (NODE_CALL): the name is a procedure, not a variable (only the value of the Function the call
'is in may share its name: with () or as a statement it calls the Function again); a Sub only as a
'statement; as many arguments as parameters. Links the call to the procedure and each argument to its
'parameter. The name of an array makes it an element instead (CheckIndex). Returns False after recording an
'error.
Private Function CheckCall(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long, Kinds() As Long) As Boolean
  Dim Token As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Argument As Long
  Dim Parameter As Long
  Dim Resolved As Boolean
  Dim ClassNode As Long

  Token = Unit.Nodes(CallNode).Token
  If (Unit.Nodes(CallNode).Extra <> 0) Then
    If (Unit.Nodes(Unit.Nodes(CallNode).Extra).Kind <> NODE_MEMBER) Then
      'An element of the array a call gives (F()(2)).
      CheckCall = CheckCallElement(Unit, CallNode)
      Exit Function
    End If
  End If
  If (Unit.Nodes(CallNode).Bounds < 0) Then
    'A file statement's call (modParser's ParseFileStatement): its procedure is the library's, in Files.
    Found = FileProcedure(Unit, -Unit.Nodes(CallNode).Bounds)
    If (Found = 0) Then
      SetErrorAt Unit, Token, "A statement for files needs the module Files of UBE's library, and the library has none or an older one. " & _
        "Use the library that comes with this version of UBE."
      Exit Function
    End If
    Unit.Nodes(CallNode).Bounds = Found
  End If
  If (Unit.Nodes(CallNode).Bounds <> 0) Then
    'A store through a property (ResolveStoreTarget), a setting of the clock (CheckClockSetting) or a file
    'statement: the procedure is found already, and the object's variable is in Holder.
    Found = Unit.Nodes(CallNode).Bounds
    Resolved = True
  ElseIf (Unit.Nodes(CallNode).Extra <> 0) Then
    If (Unit.Nodes(Unit.Nodes(CallNode).Extra).Holder <> 0) Then
      'A procedure of the object a call gives (Make().Twice(2)): called with that object.
      Unit.Nodes(CallNode).Holder = Unit.Nodes(Unit.Nodes(CallNode).Extra).Holder
      ClassNode = MemberGroup(Unit, ObjectClass(Unit, Unit.Nodes(CallNode).Holder))
      If IsLateGroup(Unit, ClassNode) Then
        Found = LateCallMember(Unit, CallNode, Token)
        If (Found = 0) Then Exit Function
      Else
        Found = FindClassMember(Unit, ClassNode, Token)
      End If
      If (Found = 0) Then
        ReportNoClassMember Unit, ClassNode, Token
        Exit Function
      End If
      If (Unit.Nodes(Found).Kind = NODE_DIM) Then
        If (IsVariantDim(Unit, Found) And (Unit.Nodes(Found).Bounds = 0) And (Unit.Nodes(CallNode).Flags <> 1) And (Not IsLateGroup(Unit, ClassNode))) Then
          'An element of the array the Variant field of the object a call or an element gives holds (Make().V(1)).
          CheckCall = MakeFieldVariantItem(Unit, CallNode, Unit.Nodes(CallNode).Holder, 0, Found)
          Exit Function
        End If
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a field of the object; it cannot be called."
        Exit Function
      End If
      Resolved = True
    End If
  End If
  If Resolved Then
    'Found above.
  ElseIf (Unit.Nodes(CallNode).Extra <> 0) Then
    If Not CheckNoneLeftOut(Unit, CallNode) Then Exit Function
    CheckCall = CheckMemberElement(Unit, Scope, CallNode)
    Exit Function
  ElseIf (Unit.Nodes(CallNode).Qualifier <> 0) Then
    Found = FindPath(Unit, Scope, Unit.Nodes(CallNode).Qualifier, Token, Member, Offset)
    If (Found = 0) Then Exit Function
    If IsClassMember(Unit, Member) Then
      'A procedure of the object a variable holds (X.Run, X.Twice(3)): called with that object.
      If (Unit.Nodes(Member).Kind = NODE_DIM) Then
        If (IsVariantDim(Unit, Member) And (Unit.Nodes(Member).Bounds = 0) And (Unit.Nodes(CallNode).Flags <> 1)) Then
          'An element of the array an object's Variant field holds (X.V(1)), read or stored there (owner, 2026-12-15:
          'VB6 loses such a store): the variable holding the object (at Offset in it) is the Holder, the Variant
          'field in Bounds; the object is read when the field's place is needed (modEmit: EmitFieldVariantPlace).
          CheckCall = MakeFieldVariantItem(Unit, CallNode, Found, Offset, Member)
          Exit Function
        End If
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a field of " & TokenText(Unit, Unit.Nodes(CallNode).Qualifier) & "'s object; it cannot be called."
        Exit Function
      End If
      'Offset: the object's place in a record (R.First.Run), else 0.
      Unit.Nodes(CallNode).Holder = Found
      Unit.Nodes(CallNode).Offset = Offset
      Found = Member
      Member = 0
      If IsLateMember(Unit, Found) Then
        'Late binding: the member called with its arguments, as a statement or for its value.
        If IsHeldInVariant(Unit, Scope, Unit.Nodes(CallNode).Holder, Unit.Nodes(CallNode).Qualifier, Token) Then Unit.Nodes(CallNode).HeldInVariant = 1
        Found = LateCallMember(Unit, CallNode, Token)
        If (Found = 0) Then Exit Function
      End If
    End If
    If (Member <> 0) Then
      If (Unit.Nodes(Member).Bounds <> 0) Then
        'An element of an array in a record (R.V(2)).
        If Not CheckNoStatement(Unit, CallNode) Then Exit Function
        If Not CheckNoneLeftOut(Unit, CallNode) Then Exit Function
        CheckCall = CheckIndex(Unit, CallNode, Found, Member, Offset)
        Exit Function
      End If
      If (IsVariantDim(Unit, Member) And (Unit.Nodes(CallNode).Flags <> 1)) Then
        'An element of the array a record's Variant holds (R.V(1)): the Variant is at Offset in the variable.
        CheckCall = MakeVariantItem(Unit, CallNode, Found)
        Unit.Nodes(CallNode).Offset = Offset
        Exit Function
      End If
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a member of the record " & TokenText(Unit, Unit.Nodes(CallNode).Qualifier) & "; it cannot be called."
      Exit Function
    End If
  Else
    Found = FindVariable(Unit, Scope, Token)
  End If
  If (Found <> 0) Then
    'A qualified name may already have found its procedure; a variable it found is never a Function's value.
    If (Unit.Nodes(Found).Kind = NODE_CONST) Then
      If (Unit.Nodes(CallNode).Flags = 1) Then
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a constant; it cannot be called."
      Else
        SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a constant, not a Function."
      End If
      Exit Function
    ElseIf (Unit.Nodes(Found).Kind = NODE_DIM) Then
      If ((Unit.Nodes(Found).Bounds <> 0) And IsFunctionValue(Unit, Found)) Then
        'Inside a Function that returns an array, F(...) calls it (VB6, measured 2026-12-13).
      ElseIf (Unit.Nodes(Found).Bounds <> 0) Then
        'An array's element.
        If Not CheckNoStatement(Unit, CallNode) Then Exit Function
        If Not CheckNoneLeftOut(Unit, CallNode) Then Exit Function
        CheckCall = CheckIndex(Unit, CallNode, Found, 0, 0)
        Exit Function
      End If
      If (IsVariantDim(Unit, Found) And (Not IsFunctionValue(Unit, Found)) And (Unit.Nodes(CallNode).Flags <> 1)) Then
        'An element of the array a Variant holds (VB6: V(1)).
        CheckCall = MakeVariantItem(Unit, CallNode, Found)
        Exit Function
      End If
      If Not IsFunctionValue(Unit, Found) Then
        If (Unit.Nodes(CallNode).Flags = 1) Then
          SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a variable; it cannot be called."
        Else
          SetErrorAt Unit, Token, TokenText(Unit, Token) & " is no array: it is a variable, not a Function."
        End If
        Exit Function
      End If
    End If
  End If
  If HasError(Unit) Then Exit Function
  If Resolved Then
    'Found above.
  ElseIf (Unit.Nodes(CallNode).Qualifier = 0) Then
    Found = FindProcedure(Unit, Scope, Token)
  End If
  If (Found = 0) Then Exit Function
  If ((Unit.Nodes(Found).Kind = NODE_SUB) And (Unit.Nodes(CallNode).Flags <> 1)) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Sub; it has no value. Only a Function gives a value."
    Exit Function
  End If
  If IsLibraryProcedure(Unit, Found) Then
    If (Unit.Nodes(CallNode).Flags = 1) Then
      If Not CheckLibraryStatement(Unit, Token, Found) Then Exit Function
    End If
    Found = FloatVersion(Unit, CallNode, Found, Kinds)
    If (Found = 0) Then Exit Function
    Found = BaseVersion(Unit, CallNode, Found)
    If (Found = 0) Then Exit Function
  End If
  Unit.Nodes(CallNode).Link = Found
  If HasParamArray(Unit, Found) Then
    'VB6 refuses every named argument then (measured 2026-12-12).
    Argument = Unit.Nodes(CallNode).FirstChild
    Do While (Argument <> 0)
      If (Unit.Nodes(Argument).Qualifier <> 0) Then
        SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, TokenText(Unit, Unit.Nodes(Found).Extra) & " has a ParamArray, so its arguments cannot be named " & _
          "(VB6: Argument in ParamArray may not be named)."
        Exit Function
      End If
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Parameter = NextParameter(Unit, Unit.Nodes(Found).FirstChild)
  Do While ((Argument <> 0) And (Parameter <> 0))
    If (Unit.Nodes(Argument).Qualifier <> 0) Then Exit Do
    If IsParamArray(Unit, Parameter) Then
      'This argument and all after it go into the array the call makes, in order from 0.
      Offset = 0
      Do While (Argument <> 0)
        Unit.Nodes(Argument).Link = Parameter
        Unit.Nodes(Argument).Index = CallNode
        Unit.Nodes(Argument).Offset = Offset
        Offset = (Offset + 1)
        Argument = Unit.Nodes(Argument).NextSibling
      Loop
      Parameter = 0
      Exit Do
    End If
    Unit.Nodes(Argument).Link = Parameter
    If ((Unit.Nodes(Argument).FirstChild = 0) And (Unit.Nodes(Parameter).Member = 0)) Then
      'Left out for a parameter that is not Optional: reported at its place, before the count.
      Call FillDefault(Unit, Argument, Found)
      Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  If (Argument <> 0) Then
    If (Unit.Nodes(Argument).Qualifier = 0) Then
      ReportArgumentCount Unit, Token, Found, CountArguments(Unit, CallNode)
      Exit Function
    End If
    'Named arguments from here on: linked by name, and every argument put in the parameters' order.
    If IsLibraryProcedure(Unit, Found) Then
      ReportNamedArgument Unit, Argument, CallNode
      Exit Function
    End If
    If Not ArrangeNamedArguments(Unit, CallNode, Found, Argument) Then Exit Function
    Parameter = 0
  ElseIf IsParamArray(Unit, Parameter) Then
    'No arguments for the ParamArray: an empty array.
    Parameter = 0
  ElseIf (Parameter <> 0) Then
    'The arguments left out at the end: allowed when their parameters are all Optional.
    If (Unit.Nodes(Parameter).Member = 0) Then
      ReportArgumentCount Unit, Token, Found, CountArguments(Unit, CallNode)
      Exit Function
    End If
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If IsParamArray(Unit, Unit.Nodes(Argument).Link) Then
      If (Unit.Nodes(Argument).FirstChild = 0) Then
        'Left out between commas: a missing value (VB6, as an Optional Variant without a default).
        FillMissing Unit, Argument
      ElseIf (Unit.Nodes(Argument).FirstChild < Argument) Then
        'An object too (VarType 9, CheckVariantArgument).
        If Not CheckVariantArgument(Unit, Argument, Found) Then Exit Function
      End If
    ElseIf (Unit.Nodes(Argument).FirstChild = 0) Then
      'Left out between commas: its parameter's default.
      If Not FillDefault(Unit, Argument, Found) Then Exit Function
    ElseIf (Unit.Nodes(Argument).FirstChild > Argument) Then
      'A default given already (the call is checked again).
    Else
      If Not CheckDeclareArgument(Unit, Argument, Found, Kinds) Then Exit Function
      If Not CheckArgumentKind(Unit, Scope, Argument, Found, Kinds) Then Exit Function
      If Not CheckByReference(Unit, Argument, Found) Then Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  AddDefaultArguments Unit, CallNode, Parameter
  If Not CheckAnyGiven(Unit, CallNode, Found) Then Exit Function
  If Not CheckArgumentGiven(Unit, CallNode, Found) Then Exit Function
  CheckCall = True
End Function

'Records an error when a call (CallNode, its arguments linked and the left-out ones given their defaults) of a
'procedure that needs at least one argument (Procedure, NeedsArgument: Attribute <name>.UBE_ArgumentNeeded)
'gives none of its own: each one it has is a default, made after it. Returns False then (owner, 2026-12-16).
Private Function CheckArgumentGiven(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long) As Boolean
  Dim Argument As Long
  Dim Parameter As Long
  Dim Names As String

  CheckArgumentGiven = True
  If (Unit.Nodes(Procedure).NeedsArgument = 0) Then Exit Function
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If ((Unit.Nodes(Argument).FirstChild <> 0) And (Unit.Nodes(Argument).FirstChild < Argument)) Then Exit Function
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  Parameter = NextParameter(Unit, Unit.Nodes(Procedure).FirstChild)
  Do While (Parameter <> 0)
    If (Len(Names) > 0) Then Names = (Names & ", ")
    Names = (Names & TokenText(Unit, Unit.Nodes(Parameter).Token))
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  SetErrorAt Unit, Unit.Nodes(CallNode).Token, TokenText(Unit, Unit.Nodes(Procedure).Extra) & " needs at least one of its arguments (" & Names & _
    "): it is marked Attribute " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & ".UBE_ArgumentNeeded = True."
  CheckArgumentGiven = False
End Function

'Gives an argument left out between commas (Argument, linked to its parameter, no child) a NODE_NAME of its
'parameter's default as its child, made after it (the emitter works it out first: EmitExpression). Returns
'False after recording that the parameter is not Optional (VB6: Argument not optional).
Private Function FillDefault(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long) As Boolean
  Dim Parameter As Long
  Dim Name As Long
  Dim TypeCode As Long

  Parameter = Unit.Nodes(Argument).Link
  If (Unit.Nodes(Parameter).Member = 0) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & _
      " is not Optional, so it cannot be left out; give an argument for it (VB6: Argument not optional)."
    Exit Function
  End If
  Name = AddNode(Unit, NODE_NAME, Unit.Nodes(Argument).Token, 0)
  Unit.Nodes(Name).Link = Unit.Nodes(Parameter).Member
  If (Unit.Nodes(Parameter).Flags = TYPE_RECORD) Then
    'An Optional Variant (CheckOptional): its default stored into a Variant of the call's own, of the type of
    'the default's value, or "missing" (VarType 10 holding 448) when none was written (its Length is VARIANT_ERROR
    'then, in the procedure's own module and in the copies other modules call: CheckOptional), Null or Empty for
    'those words (DEFAULT_NULL, DEFAULT_EMPTY).
    TypeCode = Unit.Nodes(Unit.Nodes(Parameter).Member).Flags
    Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
    If (Unit.Nodes(Unit.Nodes(Parameter).Member).Length = VARIANT_ERROR) Then
      Unit.Nodes(Argument).Length = VARIANT_ERROR
    ElseIf (Unit.Nodes(Unit.Nodes(Parameter).Member).Length = DEFAULT_NULL) Then
      Unit.Nodes(Argument).Length = VARIANT_NULL
    ElseIf (Unit.Nodes(Unit.Nodes(Parameter).Member).Length = DEFAULT_EMPTY) Then
      Unit.Nodes(Argument).Length = VARIANT_EMPTY
    ElseIf (TypeCode = TYPE_STRING) Then
      Unit.Nodes(Argument).Length = VARIANT_STRING
    ElseIf (TypeCode = TYPE_SINGLE) Then
      Unit.Nodes(Argument).Length = VARIANT_SINGLE
    ElseIf (TypeCode = TYPE_DOUBLE) Then
      Unit.Nodes(Argument).Length = VARIANT_DOUBLE
    ElseIf (TypeCode = TYPE_CURRENCY) Then
      Unit.Nodes(Argument).Length = VARIANT_CURRENCY
    ElseIf (TypeCode = TYPE_DATE) Then
      Unit.Nodes(Argument).Length = VARIANT_DATE
    Else
      Unit.Nodes(Argument).Length = VariantKindOfType(TypeCode)
    End If
  Else
    TypeCode = Unit.Nodes(Parameter).Flags
  End If
  'Its value has the parameter's type: a Single's or Double's is already one (its bits, FloatBits), a Currency's
  'is in 1/10000ths, a Long128's is worked out in 128 bits (without it, in 64: the upper bits were lost).
  If (IsFloatType(TypeCode) Or (TypeCode = TYPE_CURRENCY) Or (TypeCode = TYPE_LONG128)) Then Unit.Nodes(Name).Numeric = TypeCode
  If ((Unit.Nodes(Parameter).Flags <> TYPE_RECORD) Or (TypeCode <> TYPE_STRING)) Then SetStoreWanted Unit, Name, TypeCode, VALUE_NUMBER
  Unit.Nodes(Argument).FirstChild = Name
  Unit.Nodes(Argument).LastChild = Name
  FillDefault = True
End Function

'Gives an argument for a ParamArray that is left out between commas (Argument, no child) the missing value as
'its child, made after it: VarType 10 (vbError) holding 448, as a left-out Optional Variant gets (FillDefault;
'VB6, measured 2026-12-11). The 448 is a constant of its own, outside the tree like an Optional's default.
Private Sub FillMissing(Unit As SourceUnit, ByVal Argument As Long)
  Dim Missing As Long
  Dim Name As Long
  Dim Overflow As Boolean

  Missing = AddNode(Unit, NODE_CONST, Unit.Nodes(Argument).Token, 0)
  Unit.Nodes(Missing).Parent = Unit.Nodes(Argument).Link
  Unit.Nodes(Missing).Flags = TYPE_LONG
  Unit.Nodes(Missing).Value = WholeFromDecimal("448", Overflow)
  Name = AddNode(Unit, NODE_NAME, Unit.Nodes(Argument).Token, 0)
  Unit.Nodes(Name).Link = Missing
  SetStoreWanted Unit, Name, TYPE_LONG, VALUE_NUMBER
  Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
  Unit.Nodes(Argument).Length = VARIANT_ERROR
  Unit.Nodes(Argument).FirstChild = Name
  Unit.Nodes(Argument).LastChild = Name
End Sub

'Adds to a call (CallNode: a NODE_CALL, or a NODE_NAME of a Function called without parentheses) the
'arguments it leaves out at the end, from Parameter on (all Optional; 0 for none): each a NODE_ARGUMENT
'after the call, with a NODE_NAME of its parameter's default after it as its child (EmitCall works them out).
'A ParamArray gets none: it is an empty array then (EmitCall).
Private Sub AddDefaultArguments(Unit As SourceUnit, ByVal CallNode As Long, ByVal Parameter As Long)
  Dim Argument As Long

  Do While (Parameter <> 0)
    If IsParamArray(Unit, Parameter) Then Exit Do
    Argument = AddNode(Unit, NODE_ARGUMENT, Unit.Nodes(CallNode).Token, 0)
    Unit.Nodes(Argument).Link = Parameter
    If (Unit.Nodes(CallNode).FirstChild = 0) Then
      Unit.Nodes(CallNode).FirstChild = Argument
    Else
      Unit.Nodes(Unit.Nodes(CallNode).LastChild).NextSibling = Argument
    End If
    Unit.Nodes(CallNode).LastChild = Argument
    Call FillDefault(Unit, Argument, 0)
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
End Sub

'Links the named arguments of a call (CallNode, of Procedure; FirstNamed: its first named argument, those
'before it already linked in order) to their parameters by name (VB6: names without case), gives every
'Optional parameter without an argument its default (a NODE_ARGUMENT after the call, AddDefaultArguments),
'and puts the arguments in the parameters' order, so the call passes them where they belong. They are still
'worked out in the order they are written: their expressions come before the call in that order. An argument
'linked by an earlier check of the same call (no name, or a default) keeps its parameter. Returns False after
'recording an error.
Private Function ArrangeNamedArguments(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long, ByVal FirstNamed As Long) As Boolean
  Dim Argument As Long
  Dim Other As Long
  Dim Parameter As Long
  Dim Count As Long
  Dim Index As Long
  Dim Ordered() As Long

  Argument = FirstNamed
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      Parameter = NextParameter(Unit, Unit.Nodes(Procedure).FirstChild)
      Do While (Parameter <> 0)
        If (FoldName(TokenText(Unit, Unit.Nodes(Parameter).Token)) = FoldName(TokenText(Unit, Unit.Nodes(Argument).Qualifier))) Then Exit Do
        Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
      Loop
      If (Parameter = 0) Then
        SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, TokenText(Unit, Unit.Nodes(Procedure).Extra) & " has no parameter called " & _
          TokenText(Unit, Unit.Nodes(Argument).Qualifier) & " (VB6: Named argument not found)."
        Exit Function
      End If
      Other = Unit.Nodes(CallNode).FirstChild
      Do While (Other <> 0)
        If ((Other <> Argument) And (Unit.Nodes(Other).Link = Parameter)) Then
          SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, "The argument for " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & _
            TokenText(Unit, Unit.Nodes(Procedure).Extra) & " is given twice (VB6: Named argument already specified)."
          Exit Function
        End If
        Other = Unit.Nodes(Other).NextSibling
      Loop
      Unit.Nodes(Argument).Link = Parameter
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  'Each parameter's argument, in the parameters' order.
  Parameter = NextParameter(Unit, Unit.Nodes(Procedure).FirstChild)
  Do While (Parameter <> 0)
    Count = (Count + 1)
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  ReDim Ordered(0 To Count) As Long
  Index = 0
  Parameter = NextParameter(Unit, Unit.Nodes(Procedure).FirstChild)
  Do While (Parameter <> 0)
    Index = (Index + 1)
    Argument = Unit.Nodes(CallNode).FirstChild
    Do While (Argument <> 0)
      If (Unit.Nodes(Argument).Link = Parameter) Then Exit Do
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
    If (Argument = 0) Then
      If (Unit.Nodes(Parameter).Member = 0) Then
        SetErrorAt Unit, Unit.Nodes(CallNode).Token, TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & _
          " is not Optional; give an argument for it (VB6: Argument not optional)."
        Exit Function
      End If
      Argument = AddNode(Unit, NODE_ARGUMENT, Unit.Nodes(CallNode).Token, 0)
      Unit.Nodes(Argument).Link = Parameter
      Call FillDefault(Unit, Argument, 0)
    End If
    Ordered(Index) = Argument
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  For Index = 1 To Count
    If (Index < Count) Then Unit.Nodes(Ordered(Index)).NextSibling = Ordered(Index + 1) Else Unit.Nodes(Ordered(Index)).NextSibling = 0
  Next Index
  Unit.Nodes(CallNode).FirstChild = Ordered(1)
  Unit.Nodes(CallNode).LastChild = Ordered(Count)
  ArrangeNamedArguments = True
End Function

'Tells whether a call statement (Token: its name) of a library procedure (Procedure) may stand: VB6's intrinsic
'conversions and Abs, Sgn, Int, Fix cannot (Syntax error), nor Now, Time and Timer (Invalid use of property;
'VB6 measured 2026-12-13, with and without Call; owner: "I think UBE should keep the same rule"); since
'2026-12-16 also Array (Syntax error), Date$ and Time$ (Invalid use of property; VB6 measured that day; Call
'Date$() is a Syntax error there) and UBE's CLng128 with the other conversions. The library's procedure has its
'own name (DateTodayText for Date$, AddLibraryAliases); the message names what the program wrote. Returns
'False after recording an error.
Private Function CheckLibraryStatement(Unit As SourceUnit, ByVal Token As Long, ByVal Procedure As Long) As Boolean
  Dim Name As String

  Name = TokenText(Unit, Token)
  Select Case TokenFolded(Unit, Unit.Nodes(Procedure).Extra)
    Case "cbool", "cbyte", "ccur", "cdate", "cdbl", "cint", "csng", "cvar", "clnglng", "clng128", "abs", "sgn", "int", "fix", "array"
      SetErrorAt Unit, Token, Name & " gives a value; it cannot be a statement (VB6: Syntax error). Use its value, as in X = " & Name & "(...)."
      Exit Function
    Case "now", "time", "timer", "datetodaytext", "dateclocktext"
      SetErrorAt Unit, Token, Name & " gives a value; it cannot be a statement (VB6: Invalid use of property). Use its value, as in X = " & Name & "."
      Exit Function
  End Select
  CheckLibraryStatement = True
End Function

'Returns the procedure a call (CallNode; its arguments checked, what they give in Kinds) of a procedure of the
'library (Procedure) calls. The library's Abs, Sgn, Int, Fix and Round take whole numbers; with a Single or
'Double as the first argument, or a String (VB6 reads it as a Double), the call goes to the version for that
'type instead, which keeps the fraction and gives that type, as VB6 does (Sgn an Integer): AbsDouble and the
'like in Math, StringRoundDouble and StringRoundSingle in Strings. The library's Str (in Strings) goes the same
'way to StringStrDouble and StringStrSingle, with a Boolean to StringStrBoolean ("True", as VB6). A Currency
'goes to AbsCurrency and the like in Math (RoundCurrency too), and Str of one to StringStrCurrency; a
'Long128 goes to AbsLong128 and the like in Math (RoundLong128 too), and Str of one to StringStrLong128. A Date goes
'to AbsDate, SgnDate, IntDate and FixDate in Math and StringRoundDate in Strings. A Variant goes to
'VariantAbs, VariantSgn, VariantInt, VariantFix, VariantRound and VariantStr in Variants (since 0.0.108),
'which give VB6's type and Null for Null; so do Year, Month, Day, Hour, Minute, Second, Weekday and StrConv
'of a Variant, to VariantYear and the like (since 0.0.109; Null gives Null there). Every other call keeps Procedure. Returns 0 after recording that the
'library has no such version, or an error.
Private Function FloatVersion(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long, Kinds() As Long) As Long
  Dim Name As String
  Dim Argument As Long
  Dim Top As Long
  Dim Numeric As Long
  Dim Home As String
  Dim Module As String
  Dim Version As String

  FloatVersion = Procedure
  Name = TokenText(Unit, Unit.Nodes(Procedure).Extra)
  'Home: the module of the library's procedure; Module: the module of its versions.
  Select Case FoldName(Name)
    Case "abs", "sgn", "int", "fix"
      Home = "math"
      Module = "Math"
      Version = Name
    Case "round"
      Home = "math"
      Module = "Strings"
      Version = "StringRound"
    Case "str"
      Home = "strings"
      Module = "Strings"
      Version = "StringStr"
    Case "year", "month", "day", "hour", "minute", "second", "weekday"
      'Only a Variant has a version of its own (Module stays "").
      Home = "dates"
    Case "strconv"
      Home = "strings"
    Case Else
      Exit Function
  End Select
  If (Procedure <> FindLibraryProcedure(Unit, Home, FoldName(Name))) Then Exit Function
  Argument = Unit.Nodes(CallNode).FirstChild
  If (Argument = 0) Then Exit Function
  If (Unit.Nodes(Argument).Qualifier <> 0) Then Exit Function
  Top = Unit.Nodes(Argument).FirstChild
  If ((Top = 0) Or (Top > Argument)) Then Exit Function
  If IsUnreadVariant(Unit, Top) Then
    'A Variant: the Variants module's version keeps its type, Null gives Null (VariantFix and the like); Str$ gives a
    'String, and error 94 for Null, as VB6's $ functions do (VariantStrText; VB6, measured 2026-12-24).
    Version = "Variant" & Name
    If ((Version = "VariantStr") And (Right$(TokenText(Unit, Unit.Nodes(CallNode).Token), 1) = "$")) Then Version = "VariantStrText"
    FloatVersion = FindLibraryProcedure(Unit, "variants", FoldName(Version))
    If (FloatVersion = 0) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " of a Variant needs " & Version & " in the module Variants of UBE's library, and the library " & _
        "has none or an older one. Use the library that comes with this version of UBE."
    End If
    Exit Function
  End If
  If (Len(Module) = 0) Then Exit Function
  If (Kinds(Top) = VALUE_STRING) Then Numeric = TYPE_DOUBLE Else Numeric = Unit.Nodes(Top).Numeric
  If ((Version = "StringStr") And (Kinds(Top) = VALUE_BOOLEAN)) Then
    Numeric = TYPE_BOOLEAN
    Version = Version & "Boolean"
  ElseIf (Numeric = TYPE_CURRENCY) Then
    'Round of a Currency works on its 1/10000ths, beside the others in Math.
    If (Version = "StringRound") Then
      Module = "Math"
      Version = "Round"
    End If
    Version = Version & "Currency"
  ElseIf (Numeric = TYPE_LONG128) Then
    'Round of a Long128 is beside the others in Math.
    If (Version = "StringRound") Then
      Module = "Math"
      Version = "Round"
    End If
    Version = Version & "Long128"
  ElseIf ((Numeric = TYPE_DATE) And (Version <> "StringStr")) Then
    'A Date stays a Date (VB6: Int(D) is a Date); Str takes it as the Double it is.
    Version = Version & "Date"
  ElseIf Not IsFloatType(Numeric) Then
    Exit Function
  ElseIf (Numeric = TYPE_SINGLE) Then
    Version = Version & "Single"
  Else
    Version = Version & "Double"
  End If
  FloatVersion = FindLibraryProcedure(Unit, FoldName(Module), FoldName(Version))
  If (FloatVersion = 0) Then
    SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " of " & TypeTitle(Numeric, True) & " needs " & Version & " in the module " & Module & _
      " of UBE's library, and the library has none or an older one. Use the library that comes with this version of UBE."
  End If
End Function

'Returns the version of the library's Array for the calling module's Option Base (VB6, measured 2026-12-14):
'Array itself from 0, ArrayFromOne in a module with Option Base 1. Any other procedure is returned as it is;
'0 after recording that the library has no ArrayFromOne.
Private Function BaseVersion(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long) As Long
  BaseVersion = Procedure
  If (Unit.ArrayBase <> 1) Then Exit Function
  If (Procedure <> FindLibraryProcedure(Unit, "variants", "array")) Then Exit Function
  BaseVersion = FindLibraryProcedure(Unit, "variants", "arrayfromone")
  If (BaseVersion = 0) Then
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, "Array after Option Base 1 needs ArrayFromOne in the module Variants of UBE's library, and the library " & _
      "has none or an older one. Use the library that comes with this version of UBE."
  End If
End Function

'Tells whether a procedure (as seen from this unit) is UBE's own, a procedure of its library.
Public Function IsLibraryProcedure(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If (Unit.FirstLibrary = 0) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(Procedure).Parent).Kind = NODE_FOREIGN) Then
    IsLibraryProcedure = (Unit.Nodes(Unit.Nodes(Procedure).Parent).Flags >= Unit.FirstLibrary)
  Else
    IsLibraryProcedure = (Unit.Index >= Unit.FirstLibrary)
  End If
End Function

'Returns how many parameters of a procedure are not Optional (a ParamArray takes none or more, so it does not
'count).
Private Function RequiredCount(Unit As SourceUnit, ByVal Procedure As Long) As Long
  Dim Parameter As Long

  Parameter = NextParameter(Unit, Unit.Nodes(Procedure).FirstChild)
  Do While (Parameter <> 0)
    If ((Unit.Nodes(Parameter).Member = 0) And Not IsParamArray(Unit, Parameter)) Then RequiredCount = (RequiredCount + 1)
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
End Function

'Checks an argument against its parameter (its expression checked, what it gives in Kinds) for Strings: a
'ByVal parameter of the other kind converts it (any store converts, owner 2026-12-09; the argument's Size
'says how), and so does a ByRef one, whose copy then is the converted value (SStr 42, SInt "5", SInt (S); VB6 the
'same, measured 2026-12-20; agent's verdict, reviewed; T45 item 7, 0.0.286). A variable of the other kind passed
'itself to a ByRef one is refused by CheckByReference (VB6: ByRef argument type mismatch). Records are checked by
'CheckRecordArgument. Returns False after recording an error.
Private Function CheckArgumentKind(Unit As SourceUnit, Scope As NameScope, ByVal Argument As Long, ByVal Procedure As Long, Kinds() As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim IsString As Boolean

  CheckArgumentKind = True
  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  'An array parameter of objects takes the name of an array of its class (CheckArrayArgument).
  If ((Unit.Nodes(Parameter).Bounds <> 0) And (Unit.Nodes(Parameter).Flags = TYPE_OBJECT)) Then Exit Function
  If ((Unit.Nodes(Parameter).Flags = TYPE_OBJECT) Or (Kinds(Top) = VALUE_OBJECT)) Then
    CheckArgumentKind = CheckObjectArgument(Unit, Argument, Procedure, Kinds)
    Exit Function
  End If
  If ((Unit.Nodes(Parameter).Flags <> TYPE_RECORD) And (ReferenceType(Unit, Top) = TYPE_RECORD)) Then
    If IsVariantRecord(Unit, ReferenceRecord(Unit, Top)) Then
      CheckArgumentKind = ReadVariantArgument(Unit, Argument, Procedure, Kinds)
      Exit Function
    End If
  End If
  If ((Unit.Nodes(Parameter).Flags = TYPE_RECORD) Or (ReferenceType(Unit, Top) = TYPE_RECORD)) Then Exit Function
  'A String read as a number stays a String until the library reads it.
  If ((Unit.Nodes(Parameter).Bounds = 0) And (Kinds(Top) <> VALUE_STRING)) Then SetStoreWanted Unit, Top, Unit.Nodes(Parameter).Flags, Kinds(Top)
  IsString = (Kinds(Top) = VALUE_STRING)
  If ((Unit.Nodes(Parameter).Flags = TYPE_STRING) = IsString) Then Exit Function
  If IsString Then
    If (Unit.Nodes(Parameter).Flags = TYPE_DATE) Then
      If Not RequireDateText(Unit, ExpressionStart(Unit, Top)) Then
        CheckArgumentKind = False
        Exit Function
      End If
    ElseIf IsFloatType(Unit.Nodes(Parameter).Flags) Then
      If Not RequireFloatText(Unit, ExpressionStart(Unit, Top)) Then
        CheckArgumentKind = False
        Exit Function
      End If
    ElseIf (Unit.Nodes(Parameter).Flags = TYPE_CURRENCY) Then
      If Not RequireCurrencyText(Unit, ExpressionStart(Unit, Top)) Then
        CheckArgumentKind = False
        Exit Function
      End If
    ElseIf (Unit.Nodes(Parameter).Flags = TYPE_LONG128) Then
      If Not RequireLong128Text(Unit, ExpressionStart(Unit, Top)) Then
        CheckArgumentKind = False
        Exit Function
      End If
    End If
    Unit.Nodes(Argument).Size = CONVERT_TO_NUMBER
  Else
    If Not RequireStrings(Unit, Scope, ExpressionStart(Unit, Top)) Then
      CheckArgumentKind = False
      Exit Function
    End If
    'A Single, Double or Currency becomes text as it is.
    If Not KeepAsText(Unit, Top) Then
      CheckArgumentKind = False
      Exit Function
    End If
    If (Kinds(Top) = VALUE_BOOLEAN) Then Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING Else Unit.Nodes(Argument).Size = CONVERT_TO_STRING
  End If
End Function

'Checks a Variant passed to a parameter of another type (Argument; its expression, checked, is the Variant
'alone): its value is read as the parameter's type (VB6 converts it the same way) and passed as a value. A
'ByRef parameter takes a variable, element or member only in parentheses, (V), as a copy (VB6: ByRef argument
'type mismatch); a Function's Variant, Empty (the library's VariantEmpty) and an object's field from outside
'(C.V, as CheckByReference passes it) are no variable and go as a copy too (VB6 the same, measured 2026-12-20,
'scratchpad b286 f; T45 item 7, 0.0.286), and so is any other value, such as CStr(V) or CVar(L) (IsVariablePlace,
'0.0.287). An array parameter takes none. Returns False after recording an error.
Private Function ReadVariantArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long, Kinds() As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim TypeCode As Long
  Dim Described As String

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  TypeCode = Unit.Nodes(Parameter).Flags
  Described = TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra)
  If (Unit.Nodes(Parameter).Bounds <> 0) Then
    SetErrorAt Unit, ExpressionStart(Unit, Top), Described & " is an array; a Variant cannot be passed for it (VB6: Type mismatch)."
    Exit Function
  End If
  If ((Unit.Nodes(Parameter).Link = PARAMETER_BYREF) And IsVariablePlace(Unit, Top) And Not IsObjectField(Unit, Top)) Then
    If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
      'The example names a plain variable only: an element or a member is more than its first word.
      If ((Unit.Nodes(Top).Kind = NODE_NAME) And (Unit.Nodes(Top).Member = 0)) Then
        Described = Described & " is a ByRef " & TypeTitle(TypeCode, False) & ", and this is a Variant. Pass a copy of its value in parentheses: (" & _
          TokenText(Unit, FirstToken(Unit, Top)) & ")."
      Else
        Described = Described & " is a ByRef " & TypeTitle(TypeCode, False) & ", and this is a Variant. Pass a copy of its value: write it in parentheses."
      End If
      SetErrorAt Unit, ExpressionStart(Unit, Top), "ByRef argument type mismatch: " & Described
      Exit Function
    End If
  End If
  Unit.Nodes(Top).Length = TypeCode
  Unit.Nodes(Top).Numeric = NumericOfType(TypeCode)
  If (TypeCode = TYPE_STRING) Then
    Kinds(Top) = VALUE_STRING
  Else
    If (TypeCode = TYPE_BOOLEAN) Then Kinds(Top) = VALUE_BOOLEAN Else Kinds(Top) = VALUE_NUMBER
    SetStoreWanted Unit, Top, TypeCode, VALUE_NUMBER
  End If
  ReadVariantArgument = True
End Function

'Tells whether a checked expression node is a field of an object reached from outside its class (C.V, also through
'an element, A(1).V), which goes to a ByRef parameter as a copy, as VB6 passes a property (CheckByReference).
Private Function IsObjectField(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If ((Unit.Nodes(Node).Kind <> NODE_NAME) And (Unit.Nodes(Node).Kind <> NODE_MEMBER)) Then Exit Function
  IsObjectField = IsClassMember(Unit, Unit.Nodes(Node).Member)
End Function

'Tells whether a checked expression node is a variable, a member of one or an array's element (a place a ByRef
'parameter could get itself), not a value worked out.
Private Function IsVariablePlace(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_INDEX) Then
    IsVariablePlace = True
  ElseIf ((Unit.Nodes(Node).Kind = NODE_NAME) And (Unit.Nodes(Node).Link <> 0)) Then
    IsVariablePlace = (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_DIM)
  End If
End Function

'Records that an array's element (CallNode) stands as a statement, where only a Sub or Function can. Returns
'False after recording it.
Private Function CheckNoStatement(Unit As SourceUnit, ByVal CallNode As Long) As Boolean
  If (Unit.Nodes(CallNode).Flags = 1) Then
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, TokenText(Unit, Unit.Nodes(CallNode).Token) & _
      " is an array; its element is a value, not a statement (VB6: Expected Sub, Function, or Property)."
    Exit Function
  End If
  CheckNoStatement = True
End Function

'Checks an element of an array in a record that is not reached by a plain name: after members of an element or
'of a Function's record (T(1).V(2), Make(1).V(2); CallNode's Extra is the NODE_MEMBER, checked). The array
'must be the last member; then the indexes are checked (CheckIndex). Returns False after recording an error.
Private Function CheckMemberElement(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Name As String

  Name = TokenText(Unit, Unit.Nodes(CallNode).Token)
  Member = Unit.Nodes(Unit.Nodes(CallNode).Extra).Member
  If (Unit.Nodes(Member).Bounds = 0) Then
    If (IsVariantDim(Unit, Member) And (Unit.Nodes(CallNode).Flags <> 1)) Then
      'An element of the array a record's Variant holds (T(1).V(0)): the member's node gives the Variant.
      CheckMemberElement = MakeVariantItem(Unit, CallNode, Unit.Nodes(CallNode).Extra)
      Exit Function
    End If
    If (Unit.Nodes(CallNode).Flags = 1) Then
      'A statement of the member (R(1).First, Call R(1).Count, R(1).First 5): nothing is called. VB6 refuses one that
      'holds a value (Expected Sub, Function, or Property) and calls an object's default member when the
      'program runs (measured 2026-12-13; error 438 for a class without one). Default members are not built yet.
      SetErrorAt Unit, Unit.Nodes(CallNode).Token, Name & " is a member of a record in " & TokenText(Unit, FirstToken(Unit, Unit.Nodes(CallNode).Extra)) & _
        "; it cannot be called."
    ElseIf IsClassMember(Unit, Member) Then
      'A field of an object reached through a record (S.I(1).K.M(1) = 2, MakeR.H.M(1) = 2), as ReportStoreMember.
      ReportFieldArguments Unit, Unit.Nodes(CallNode).Token, Member, StoreAccessor(Unit, CallNode)
    Else
      SetErrorAt Unit, Unit.Nodes(CallNode).Token, Name & " is a member of a record, not an array, so it has no elements (VB6: Expected array)."
    End If
    Exit Function
  End If
  If Not CheckNoStatement(Unit, CallNode) Then Exit Function
  CheckMemberElement = CheckIndex(Unit, CallNode, Found, Member, Offset)
End Function

'Checks an element of the array a call gives (F()(2), Numbers(4)(1), Items()(2).Name; CallNode's Extra is the
'call, checked; CallNode's token is its ( ): the call must be of a Function that returns an array
'(ArrayCallValue), and every index given, none named. The indexes are checked as a dynamic array's
'(CheckIndex): CallNode becomes a NODE_INDEX whose Member is the Function's value (Link 0), and its array's
'place is the call's value (modEmit: the call's temporary slot). Returns False after recording an error.
Private Function CheckCallElement(Unit As SourceUnit, ByVal CallNode As Long) As Boolean
  Dim Inner As Long
  Dim Value As Long
  Dim Argument As Long
  Dim Name As String

  Inner = Unit.Nodes(CallNode).Extra
  Name = TokenText(Unit, Unit.Nodes(Inner).Token)
  If (Name = "(") Then Name = TokenText(Unit, FirstToken(Unit, Inner))
  Value = ArrayCallValue(Unit, Inner)
  If (Value = 0) Then
    If IsUnreadVariant(Unit, Inner) Then
      'A Variant (V(0)(1), F()(1), A(1)(2)): an element of the array it holds.
      CheckCallElement = MakeVariantItem(Unit, CallNode, Inner)
      Exit Function
    End If
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, Name & "(...) gives no array, so it has no elements to choose with (...) after it (VB6: Type mismatch)."
    Exit Function
  End If
  If (Unit.Nodes(CallNode).Flags = 1) Then
    SetErrorAt Unit, FirstToken(Unit, CallNode), "An element of the array " & Name & " gives is a value, not a statement (VB6: Syntax error)."
    Exit Function
  End If
  'Part of a store's target (F()(1) = X, Set Items()(1) = Y, Items()(1).Name = "a"): VB6 stores into the
  'array the call gives, which goes at the end of the statement (measured 2026-12-13; the owner: "if it is
  'supported in VB6 then it should be in UBE too").
  If ((Unit.Nodes(Value).Flags = TYPE_RECORD) And (Not IsVariantRecord(Unit, Unit.Nodes(Value).Record))) Then
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, Name & " gives an array of records; an element of it cannot be used where it is made (VB6: Only user-defined " & _
      "types defined in public object modules can be coerced to or from a variant or passed to late-bound functions); store the array first, as in A = " & Name & "()."
    Exit Function
  End If
  If (Unit.Nodes(CallNode).FirstChild = 0) Then
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, Name & " gives an array; an element needs its index here, as in " & Name & "()(0) (VB6: error 9, Subscript " & _
      "out of range, when it runs)."
    Exit Function
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "An element of the array " & Name & " gives has indexes, not named arguments (VB6: Named arguments not allowed)."
      Exit Function
    End If
    If (Unit.Nodes(Argument).FirstChild = 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "An element of the array " & Name & " gives needs every index; none can be left out."
      Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckCallElement = CheckIndex(Unit, CallNode, 0, Value, 0)
End Function

'Tells whether a procedure is a DLL's procedure (Declare): its last child is its NODE_LIBRARY.
Private Function IsDeclareProcedure(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If (Procedure = 0) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  IsDeclareProcedure = (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY)
End Function

'Checks an argument (Argument, linked to its parameter, its expression checked) for a parameter As Any of a DLL's
'procedure (Declare), or written ByVal, as VB6 takes them (measured 2026-12-18). Such an argument gets a
'parameter of its own: a Dim outside the tree (Parent the procedure, Holder the real parameter; kept in the
'argument's Holder for a call checked again) that the checks after this and the emitter use as its parameter:
'- ByRef As Any: of the argument's own type. A variable (an element, a member) passes its address, anything else
'  the address of a copy of its value (AnyCopyType); a Variant too (its 24 bytes; a copy's for an expression). Not a
'  String (ByVal S passes its characters), an object or a record with Strings, arrays or objects (a whole array is
'  refused by the expression's checks).
'- ByVal (declared, or written before the argument): a whole number or a Boolean as a LongPtr; for As Any also a
'  String, as the address of its UTF-16 characters (the owner's rule for a Declare's Strings, 2026-12-11).
'- ByVal written before a ByRef parameter of a type: a whole number, which goes as the address (ByVal 0&, ByVal
'  VarPtr(X); modEmit: EmitArgument).
'ByVal written before a ByVal parameter of a type changes nothing; before an argument of any other procedure (the
'program's, the library's) it is refused (VB6: Type mismatch). Returns False after recording an error.
Private Function CheckDeclareArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long, Kinds() As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim ByValToken As Long
  Dim IsAny As Boolean
  Dim TypeCode As Long
  Dim Record As Long
  Dim Passing As Long
  Dim Own As Long
  Dim Start As Long
  Dim Described As String

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  ByValToken = Unit.Nodes(Argument).Extra
  If (ByValToken < 0) Then ByValToken = -ByValToken
  IsAny = IsAnyParameter(Unit, Parameter)
  If ((ByValToken = 0) And Not IsAny) Then
    CheckDeclareArgument = True
    Exit Function
  End If
  Described = TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra)
  Start = ExpressionStart(Unit, Top)
  If (ByValToken <> 0) Then
    If Not IsDeclareProcedure(Unit, Procedure) Then
      SetErrorAt Unit, ByValToken, "ByVal before an argument is only for a DLL's procedure (Declare); " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & _
        " is none, and its parameter says how the argument is passed (VB6: Type mismatch)."
      Exit Function
    End If
    Unit.Nodes(Argument).Extra = -ByValToken
    If ((Unit.Nodes(Parameter).Link = PARAMETER_BYVAL) And Not IsAny) Then
      CheckDeclareArgument = True
      Exit Function
    End If
  End If
  If (Kinds(Top) = VALUE_OBJECT) Then
    SetErrorAt Unit, Start, "This is an object; a DLL (Declare) cannot take the program's objects, so " & Described & " cannot be given one."
    Exit Function
  End If
  If IsUnreadVariant(Unit, Top) Then
    If Not IsAny Then
      SetErrorAt Unit, Start, "ByVal before " & Described & ", a ByRef " & TokenText(Unit, Unit.Nodes(Parameter).Extra) & ", passes a whole number as the address; this is a " & _
        "Variant (CLng(...) reads its value)."
      Exit Function
    ElseIf ((ByValToken <> 0) Or (Unit.Nodes(Parameter).Link = PARAMETER_BYVAL)) Then
      SetErrorAt Unit, Start, "This is a Variant; " & Described & " is passed ByVal, which takes a whole number, a Boolean or a String. Pass the Variant ByRef for " & _
        "its address, or its value as a type, such as CLng(...) or CStr(...)."
      Exit Function
    End If
    'ByRef As Any: the Variant's own address (a copy's for an expression; CheckVariantArgument), its 24 bytes laid
    'out as a 64-bit VARIANT for its VarType and numbers (the owner, 2026-12-18; LANGUAGE.md).
    Passing = PARAMETER_BYREF
    TypeCode = TYPE_RECORD
    Record = FindVariantRecord(Unit)
  ElseIf ((ByValToken <> 0) Or (Unit.Nodes(Parameter).Link = PARAMETER_BYVAL)) Then
    'Passed ByVal: a whole number or Boolean as a LongPtr, a String's characters.
    Passing = PARAMETER_BYVAL
    If (Kinds(Top) = VALUE_STRING) Then
      If Not IsAny Then
        SetErrorAt Unit, Start, "ByVal before " & Described & ", a ByRef " & TokenText(Unit, Unit.Nodes(Parameter).Extra) & ", passes a whole number as the address; this is a String."
        Exit Function
      End If
      TypeCode = TYPE_STRING
    ElseIf (Kinds(Top) = VALUE_BOOLEAN) Then
      TypeCode = TYPE_LONGPTR
    Else
      TypeCode = AnyCopyType(Unit, Top, Kinds)
      If ((TypeCode = TYPE_RECORD) Or IsFloatType(TypeCode) Or (TypeCode = TYPE_CURRENCY) Or (TypeCode = TYPE_DATE) Or (TypeCode = TYPE_LONG128)) Then
        If IsAny Then
          SetErrorAt Unit, Start, Described & " is passed ByVal, which takes a whole number, a Boolean or a String; this is " & TypeArticleTitle(TypeCode) & _
            " (pass it ByRef for its address, or declare the parameter with its type)."
        Else
          SetErrorAt Unit, Start, "ByVal before " & Described & ", a ByRef " & TokenText(Unit, Unit.Nodes(Parameter).Extra) & ", passes a whole number as the address; this is " & _
            TypeArticleTitle(TypeCode) & "."
        End If
        Exit Function
      End If
      TypeCode = TYPE_LONGPTR
    End If
  Else
    'ByRef As Any: the address of the variable, or of a copy of the value, of its own type.
    Passing = PARAMETER_BYREF
    If (Kinds(Top) = VALUE_STRING) Then
      SetErrorAt Unit, Start, "This is a String; " & Described & " is ByRef As Any, which would get the address of UBE's String. Write ByVal before it to pass the address of " & _
        "its characters (UTF-16, ending in a 0)."
      Exit Function
    End If
    TypeCode = AnyCopyType(Unit, Top, Kinds)
    If (TypeCode = TYPE_RECORD) Then
      Record = ReferenceRecord(Unit, Top)
      If RecordHasObjects(Unit, Record) Then
        SetErrorAt Unit, Start, "This record holds objects of the program's classes; a DLL (Declare) cannot take or give them."
        Exit Function
      ElseIf (RecordHasStrings(Unit, Record) And (Not HasStringTaking(Unit))) Then
        'Its Strings go as the addresses of their UTF-16 text, taken back after the call (CheckStringTaking).
        SetErrorAt Unit, Start, "A ByRef String or a record with Strings in a Declare needs StringTakeUnits in the module Strings of UBE's library " & _
          "(std-lib\Strings.bas), and the library has none or an older one. Use the library that comes with this version of UBE."
        Exit Function
      End If
    End If
  End If
  Own = Unit.Nodes(Argument).Holder
  If (Own = 0) Then
    Own = AddNode(Unit, NODE_DIM, Unit.Nodes(Parameter).Token, 0)
    Unit.Nodes(Argument).Holder = Own
  End If
  Unit.Nodes(Own).Parent = Procedure
  Unit.Nodes(Own).Extra = Unit.Nodes(Parameter).Extra
  Unit.Nodes(Own).Holder = Parameter
  Unit.Nodes(Own).Flags = TypeCode
  Unit.Nodes(Own).Record = Record
  Unit.Nodes(Own).Link = Passing
  Unit.Nodes(Argument).Link = Own
  CheckDeclareArgument = True
End Function

'Returns the type an argument (Top, checked) for a ByRef As Any has (CheckDeclareArgument): a variable's, an
'element's, a member's, a constant's or a Function's own; a Boolean; else the kind of number: Integer for a small
'one (VB6 makes 5 an Integer), the type of a Single, Double, Currency, Date or Long128, and LongLong for any other
'whole number, whose low bytes are VB6's Long (UBE keeps whole numbers in 64 bits).
Private Function AnyCopyType(Unit As SourceUnit, ByVal Top As Long, Kinds() As Long) As Long
  Select Case Unit.Nodes(Top).Kind
    Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER
      AnyCopyType = ReferenceType(Unit, Top)
      If (AnyCopyType <> 0) Then Exit Function
  End Select
  If (Kinds(Top) = VALUE_BOOLEAN) Then
    AnyCopyType = TYPE_BOOLEAN
  ElseIf (Unit.Nodes(Top).Numeric = NUMERIC_SMALL) Then
    AnyCopyType = TYPE_INTEGER
  ElseIf (Unit.Nodes(Top).Numeric <> 0) Then
    AnyCopyType = Unit.Nodes(Top).Numeric
  Else
    AnyCopyType = TYPE_LONGLONG
  End If
End Function

'Returns a type's name with a or an, for messages (a Double, an Integer, a record).
Private Function TypeArticleTitle(ByVal TypeCode As Long) As String
  If (TypeCode = TYPE_RECORD) Then
    TypeArticleTitle = "a record"
  ElseIf (TypeCode = TYPE_INTEGER) Then
    TypeArticleTitle = "an Integer"
  Else
    TypeArticleTitle = "a " & TypeTitle(TypeCode, False)
  End If
End Function

'Checks that a call (CallNode, its arguments linked, defaults added) of a DLL's procedure gives every parameter
'As Any: VB6's compiler fails on a call that leaves out an Optional As Any (measured 2026-12-18), so UBE asks for
'it. Returns False after recording an error.
Private Function CheckAnyGiven(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long) As Boolean
  Dim Argument As Long
  Dim Parameter As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Parameter = Unit.Nodes(Argument).Link
    If IsAnyParameter(Unit, Parameter) Then
      If ((Unit.Nodes(Argument).FirstChild = 0) Or (Unit.Nodes(Argument).FirstChild > Argument)) Then
        SetErrorAt Unit, Unit.Nodes(CallNode).Token, TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & _
          " is Optional As Any, which every call must give (ByVal 0& for no address): VB6's compiler fails on a call that leaves it out."
        Exit Function
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  CheckAnyGiven = True
End Function

'Checks that ByVal is written only before an argument of a DLL's procedure (Declare): CheckDeclareArgument takes
'it there (its token in the NODE_ARGUMENT's Extra made negative); one left anywhere else (a built-in function, an
'array's index) is refused, as in VB6 (Syntax error). Returns False after recording an error.
Private Function CheckWrittenByVal(Unit As SourceUnit) As Boolean
  Dim Node As Long

  For Node = 1 To Unit.NodeCount
    If (Unit.Nodes(Node).Kind = NODE_ARGUMENT) Then
      If (Unit.Nodes(Node).Extra > 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Extra, "ByVal before an argument is only for a DLL's procedure (Declare) (VB6: Syntax error)."
        Exit Function
      End If
    End If
  Next Node
  CheckWrittenByVal = True
End Function

'Returns the first parameter from Node on among a procedure's children, or 0.
Private Function NextParameter(Unit As SourceUnit, ByVal Node As Long) As Long
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then
      NextParameter = Node
      Exit Function
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Checks an argument passed to a ByRef parameter. When the argument is only the name of a variable, the
'variable itself is passed (VB6, measured): its type must be the parameter's ("ByRef argument type
'mismatch" in VB6), and the argument is marked ARGUMENT_BY_REFERENCE. Anything else, also a variable in
'parentheses, is passed as a copy. The argument's expression is already checked. Returns False after
'recording an error.
Private Function CheckByReference(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long) As Boolean
  Dim Top As Long
  Dim Parameter As Long
  Dim Variable As Long
  Dim Start As Long
  Dim Described As String
  Dim Copy As String

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  If (Unit.Nodes(Parameter).Bounds = DYNAMIC_BOUNDS) Then
    CheckByReference = CheckArrayArgument(Unit, Argument, Procedure)
    Exit Function
  End If
  CheckByReference = True
  'A Variant read as the parameter's type is passed as a value (ReadVariantArgument).
  If (VariantReadType(Unit, Top) <> 0) Then Exit Function
  If ((Unit.Nodes(Parameter).Flags = TYPE_RECORD) Or (ReferenceType(Unit, Top) = TYPE_RECORD)) Then
    CheckByReference = CheckRecordArgument(Unit, Argument, Procedure)
    Exit Function
  End If
  If (Unit.Nodes(Parameter).Link <> PARAMETER_BYREF) Then
    CheckByReference = MarkDeclareStringPlace(Unit, Argument, Procedure)
    Exit Function
  End If
  If IsElement(Unit, Top) Then
    'An array's element, or a member of one.
    Start = FirstToken(Unit, Top)
    If (Start <> Unit.Nodes(Argument).Token) Then Exit Function
    If (Unit.Nodes(Top).Kind = NODE_INDEX) Then
      If (ArrayCallValue(Unit, Unit.Nodes(Top).Extra) <> 0) Then
        'An element of the array a call gives (VB6, measured 2026-12-13).
        SetErrorAt Unit, Start, "ByRef argument type mismatch: an element of the array " & TokenText(Unit, Start) & " gives cannot be passed to the ByRef " & _
          TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & "; write it in parentheses to pass a copy (VB6: ByRef " & _
          "argument type mismatch)."
        CheckByReference = False
        Exit Function
      End If
    End If
    If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
      'A field of the object an element holds, or a member of an element's record holds (R(1).First.Name),
      'goes as a copy, as a variable's field does (the object might end during the call).
      If (Unit.Nodes(Top).Holder <> 0) Then Exit Function
      If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
      Variable = Unit.Nodes(Top).Member
      Described = "the member " & TokenText(Unit, Unit.Nodes(Top).Extra)
    Else
      Variable = ArrayOf(Unit, Top)
      Described = "an element of " & TokenText(Unit, Unit.Nodes(Top).Token)
    End If
    Copy = "it in parentheses"
  Else
    If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
    Start = FirstToken(Unit, Top)
    If (Start <> Unit.Nodes(Argument).Token) Then Exit Function
    Variable = Unit.Nodes(Top).Link
    If (Unit.Nodes(Variable).Kind <> NODE_DIM) Then Exit Function
    'A field of an object goes as a copy, as in VB6 (the object might end during the call).
    If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
    If (Unit.Nodes(Top).Member <> 0) Then Variable = Unit.Nodes(Top).Member
    Described = TokenText(Unit, Unit.Nodes(Top).Token)
    Copy = "(" & Described & ")"
    Start = Unit.Nodes(Top).Token
  End If
  If Not IsSameStorage(Unit.Nodes(Variable).Flags, Unit.Nodes(Parameter).Flags) Then
    SetErrorAt Unit, Start, "ByRef argument type mismatch: " & Described & " is " & _
      TokenText(Unit, Unit.Nodes(Variable).Extra) & ", but " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & _
      TokenText(Unit, Unit.Nodes(Procedure).Extra) & " is a ByRef " & TokenText(Unit, Unit.Nodes(Parameter).Extra) & _
      ". Pass a variable of that type, or write " & Copy & " to pass a copy."
    CheckByReference = False
    Exit Function
  End If
  'An object variable of a class goes to a ByRef As Object as a copy, which may take any object; one As Object
  'goes to a ByRef of a class itself, its object checked at the call (EmitArgument; VB6, measured 2026-12-12).
  If (Unit.Nodes(Parameter).Flags = TYPE_OBJECT) Then
    If ((Unit.Nodes(Parameter).Record = 0) And (Unit.Nodes(Variable).Record <> 0)) Then Exit Function
  End If
  Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
End Function

'Marks an argument for a ByVal String of a DLL's procedure (Declare; also one written ByVal for As Any) that is a
'String variable, an element or a member, not in parentheses, ARGUMENT_BY_REFERENCE (0.0.288): the DLL gets a copy of
'the call's own, and what it writes into the copy goes into the String after the call, as VB6 copies a ByVal String
'for a DLL and back (modEmit: IsDeclareStringByPlace, EmitCall). Anything else goes as a copy made for the call, as
'before. Returns False after recording an error (the library has no StringTakeUnits of this version).
Private Function MarkDeclareStringPlace(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim Variable As Long

  MarkDeclareStringPlace = True
  Parameter = Unit.Nodes(Argument).Link
  If (Unit.Nodes(Parameter).Flags <> TYPE_STRING) Then Exit Function
  If (Unit.Nodes(Parameter).Bounds <> 0) Then Exit Function
  If Not IsDeclareProcedure(Unit, Unit.Nodes(Parameter).Parent) Then Exit Function
  Top = Unit.Nodes(Argument).FirstChild
  If (FirstToken(Unit, Top) <> Unit.Nodes(Argument).Token) Then Exit Function
  If IsElement(Unit, Top) Then
    If (Unit.Nodes(Top).Kind = NODE_INDEX) Then
      If (ArrayCallValue(Unit, Unit.Nodes(Top).Extra) <> 0) Then Exit Function
      Variable = ArrayOf(Unit, Top)
    Else
      If (Unit.Nodes(Top).Holder <> 0) Then Exit Function
      If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
      Variable = Unit.Nodes(Top).Member
    End If
  Else
    If (Unit.Nodes(Top).Kind <> NODE_NAME) Then Exit Function
    Variable = Unit.Nodes(Top).Link
    If (Variable = 0) Then Exit Function
    If (Unit.Nodes(Variable).Kind <> NODE_DIM) Then Exit Function
    If IsClassMember(Unit, Unit.Nodes(Top).Member) Then Exit Function
    If (Unit.Nodes(Top).Member <> 0) Then Variable = Unit.Nodes(Top).Member
  End If
  If (Variable = 0) Then Exit Function
  If (Unit.Nodes(Variable).Flags <> TYPE_STRING) Then Exit Function
  If Not IsSameStorage(Unit.Nodes(Variable).Flags, Unit.Nodes(Parameter).Flags) Then Exit Function
  If Not HasStringTaking(Unit) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, "A String given to a Declare needs StringTakeUnits in the module Strings of UBE's library " & _
      "(std-lib\Strings.bas), and the library has none or an older one. Use the library that comes with this version of UBE."
    MarkDeclareStringPlace = False
    Exit Function
  End If
  Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
End Function

'Tells whether an expression node is an array's element (NODE_INDEX) or members of one (T(1).L), which are
'variables.
Private Function IsElement(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_INDEX) Then
    IsElement = True
  ElseIf (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
    IsElement = (Unit.Nodes(Unit.Nodes(Node).FirstChild).Kind = NODE_INDEX)
  End If
End Function

'Returns the NODE_INDEX of an element or of members of one (IsElement).
Private Function ElementOf(Unit As SourceUnit, ByVal Node As Long) As Long
  If (Unit.Nodes(Node).Kind = NODE_MEMBER) Then ElementOf = Unit.Nodes(Node).FirstChild Else ElementOf = Node
End Function

'Returns how many arguments a call has.
Private Function CountArguments(Unit As SourceUnit, ByVal CallNode As Long) As Long
  Dim Argument As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    CountArguments = (CountArguments + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
End Function

'Records that a call gives another number of arguments than the procedure has parameters (VB6: Argument not
'optional, or Wrong number of arguments).
Private Sub ReportArgumentCount(Unit As SourceUnit, ByVal Token As Long, ByVal Procedure As Long, ByVal Given As Long)
  Dim Needed As String
  Dim Required As Long

  Required = RequiredCount(Unit, Procedure)
  If HasParamArray(Unit, Procedure) Then
    'Too few for the parameters before its ParamArray.
    If (Required = 1) Then Needed = "at least 1 argument" Else Needed = "at least " & CStr(Required) & " arguments"
  ElseIf (Required < Unit.Nodes(Procedure).Flags) Then
    'Optional parameters: as few as the others, as many as all.
    Needed = CStr(Required) & " to " & CStr(Unit.Nodes(Procedure).Flags) & " arguments"
  Else
    Select Case Unit.Nodes(Procedure).Flags
      Case 0
        Needed = "no arguments"
      Case 1
        Needed = "1 argument"
      Case Else
        Needed = CStr(Unit.Nodes(Procedure).Flags) & " arguments"
    End Select
  End If
  If (Given = 1) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " takes " & Needed & "; 1 is given here."
  Else
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " takes " & Needed & "; " & CStr(Given) & " are given here."
  End If
End Sub

'Records why a call in a store's target that a member of an object gives (CallNode: Make().V(1) = 5, X.K.W(1).M = 5) has
'nothing to store into: a member follows a call that gives no object (VB6: Invalid qualifier), or the call is no
'Variant field's element.
Private Sub ReportHeldTarget(Unit As SourceUnit, ByVal CallNode As Long)
  Dim After As Long
  Dim Name As String

  Name = TokenText(Unit, Unit.Nodes(CallNode).Token)
  After = NodeAfter(Unit, CallNode)
  If (After <> 0) Then
    If ((Unit.Nodes(After).Kind = NODE_MEMBER) And (Unit.Nodes(After).FirstChild = CallNode)) Then
      SetErrorAt Unit, Unit.Nodes(After).Token, Name & "(...) gives no object, so no name can follow it after a dot (VB6: Invalid qualifier)."
      Exit Sub
    End If
  End If
  SetErrorAt Unit, Unit.Nodes(CallNode).Token, Name & " is no Variant field of the object; it has no elements to store into."
End Sub

'Checks the target of an assignment to an array's element (a NODE_CALL with Flags = CALL_TARGET; its indexes
'are checked): the name is an array, and the indexes fit it (CheckIndex). Returns False after recording why
'not.
Private Function CheckTarget(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Token As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Name As String

  Token = Unit.Nodes(CallNode).Token
  Name = TokenText(Unit, Token)
  If (Unit.Nodes(CallNode).Extra <> 0) Then
    If (Unit.Nodes(Unit.Nodes(CallNode).Extra).Kind <> NODE_MEMBER) Then
      'An element of the array a call gives (Items()(1).Name = "a").
      CheckTarget = CheckCallElement(Unit, CallNode)
    ElseIf (Unit.Nodes(Unit.Nodes(CallNode).Extra).Holder <> 0) Then
      'An element of the array the Variant field of the object a call or an element gives holds (Make().V(1) = 5;
      'IsHeldTargetCall lets only such a field through).
      Found = HeldVariantField(Unit, CallNode)
      If (Found = 0) Then
        If Not HasError(Unit) Then ReportHeldTarget Unit, CallNode
        Exit Function
      End If
      CheckTarget = MakeFieldVariantItem(Unit, CallNode, Unit.Nodes(Unit.Nodes(CallNode).Extra).Holder, 0, Found)
    Else
      CheckTarget = CheckMemberElement(Unit, Scope, CallNode)
    End If
    Exit Function
  ElseIf (Unit.Nodes(CallNode).Qualifier <> 0) Then
    Found = FindPath(Unit, Scope, Unit.Nodes(CallNode).Qualifier, Token, Member, Offset)
    If (Found = 0) Then Exit Function
    If (Member <> 0) Then
      If IsClassMember(Unit, Member) Then
        If (Unit.Nodes(Member).Kind = NODE_DIM) Then
          If (IsVariantDim(Unit, Member) And (Unit.Nodes(Member).Bounds = 0)) Then
            'An element of the array an object's Variant field holds (X.V(1) = 5), as in CheckCall.
            CheckTarget = MakeFieldVariantItem(Unit, CallNode, Found, Offset, Member)
            Exit Function
          End If
        End If
      End If
      If (Unit.Nodes(Member).Bounds <> 0) Then
        CheckTarget = CheckIndex(Unit, CallNode, Found, Member, Offset)
        Exit Function
      End If
      If IsVariantDim(Unit, Member) Then
        'An element of the array a record's Variant holds (R.V(1) = 5).
        CheckTarget = MakeVariantItem(Unit, CallNode, Found)
        Unit.Nodes(CallNode).Offset = Offset
        Exit Function
      End If
      If IsClassMember(Unit, Member) Then
        If (Unit.Nodes(Member).Kind <> NODE_DIM) Then
          'A property or Function with arguments whose value gives no object, a name after it (GH.P2(1).X = 1).
          ReportHeldTarget Unit, CallNode
          Exit Function
        End If
        SetErrorAt Unit, Token, Name & " is a field of the object, not an array or a property with arguments; it is given a value as " & Name & _
          " = <value> (VB6: Can't assign to read-only property)."
        Exit Function
      End If
      SetErrorAt Unit, Token, Name & " is a member of a record; a member is no array, so it has no elements (VB6: Expected array)."
      Exit Function
    End If
  Else
    Found = FindVariable(Unit, Scope, Token)
    If HasError(Unit) Then Exit Function
    If (Found = 0) Then
      Found = LookUpProcedure(Unit, Scope, Token)
      If HasError(Unit) Then Exit Function
      If (Found = 0) Then
        Call FindName(Unit, Scope, Token)
        Exit Function
      End If
    End If
  End If
  Select Case Unit.Nodes(Found).Kind
    Case NODE_DIM
      If ((Unit.Nodes(Found).Bounds <> 0) And IsFunctionValue(Unit, Found)) Then
        'Inside a Function that returns an array, F(1) = X is a call of F (VB6, measured 2026-12-13).
        SetErrorAt Unit, Token, Name & "(...) = ... would call " & Name & ": the elements of a Function's array cannot be set one by one; fill an array of its own " & _
          "and store it with " & Name & " = <array> (VB6: Function call on left-hand side of assignment must return Variant or Object)."
        Exit Function
      End If
      If (Unit.Nodes(Found).Bounds <> 0) Then
        CheckTarget = CheckIndex(Unit, CallNode, Found, 0, 0)
        Exit Function
      End If
      If (IsVariantDim(Unit, Found) And IsFunctionValue(Unit, Found)) Then
        SetErrorAt Unit, Token, Name & "(...) = ... inside " & Name & " would call " & Name & "; fill a Variant of its own and give " & Name & _
          " that Variant (" & Name & " = V)."
      ElseIf IsVariantDim(Unit, Found) Then
        'An element of the array a Variant holds (VB6: V(1) = 5).
        CheckTarget = MakeVariantItem(Unit, CallNode, Found)
      Else
        SetErrorAt Unit, Token, Name & " is no array: it is a variable, so it has no elements."
      End If
    Case NODE_CONST
      ReportConstantChanged Unit, Token
    Case NODE_FUNCTION
      If IsObjectFunction(Unit, Found) Then
        'VB6 lets a field of its object be given a value (Make().Name = "a").
        SetErrorAt Unit, Token, "A field of the object a Function gives cannot be given a value yet (not supported yet); store the object first (Set X = " & _
          Name & "(...)) and give X's field the value."
      Else
        SetErrorAt Unit, Token, Name & " is a Function; a call of it cannot be given a value (VB6: Function call on left-hand side of assignment must return Variant or Object)."
      End If
    Case Else
      SetErrorAt Unit, Token, Name & " is a Sub; it has no value."
  End Select
End Function

'Checks the indexes of an array's element (the arguments of CallNode, checked): one for each dimension, none
'a record, and a constant one inside its bounds (VB6 finds that only when it runs: error 9); a dynamic array's
'number of dimensions and bounds are known only when the program runs (error 9 there). Makes the call a
'NODE_INDEX: Link = Variable, the array's Dim or the variable whose record holds the array (0 when the call's
'Extra gives that record), Member = the array's Dim in the record (else 0), Offset = its place there. Returns
'False after recording an error.
Private Function CheckIndex(Unit As SourceUnit, ByVal CallNode As Long, ByVal Variable As Long, ByVal Member As Long, ByVal Offset As Long) As Boolean
  Dim DimNode As Long
  Dim Token As Long
  Dim Given As Long
  Dim Argument As Long
  Dim Top As Long
  Dim Lower As Long
  Dim Upper As Long
  Dim Dimension As Long
  Dim Value As String
  Dim Place As String
  Dim Dynamic As Boolean

  If (Member <> 0) Then DimNode = Member Else DimNode = Variable
  Token = Unit.Nodes(CallNode).Token
  Given = CountArguments(Unit, CallNode)
  Dynamic = (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS)
  If Dynamic Then
    If (Given = 0) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is an array; an element needs its index, as in " & TokenText(Unit, Token) & "(0)."
      Exit Function
    End If
    If (Given > MAX_DIMENSIONS) Then
      SetErrorAt Unit, Token, "An array can have at most " & CStr(MAX_DIMENSIONS) & " dimensions; " & CStr(Given) & " indexes are given here."
      Exit Function
    End If
  ElseIf (Given <> DimensionCount(Unit, DimNode)) Then
    Select Case Given
      Case 0
        Place = "no index is given here"
      Case 1
        Place = "1 index is given here"
      Case Else
        Place = CStr(Given) & " indexes are given here"
    End Select
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " has " & DimensionsText(Unit, DimNode) & "; " & Place & " (VB6: Wrong number of dimensions)."
    Exit Function
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Lower = Unit.Nodes(DimNode).Bounds
  If Dynamic Then Lower = 0
  Do While (Argument <> 0)
    Dimension = (Dimension + 1)
    If Not Dynamic Then Upper = Unit.Nodes(Lower).NextSibling
    Top = Unit.Nodes(Argument).FirstChild
    If IsUnreadVariant(Unit, Top) Then
      'A Variant index: its value read as a whole number (VB6).
      Unit.Nodes(Top).Length = TYPE_LONGLONG
      Unit.Nodes(Top).Numeric = NumericOfType(TYPE_LONGLONG)
    End If
    If (ValueType(Unit, Top) = TYPE_RECORD) Then
      If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
        ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Top).FirstChild), ReferenceRecord(Unit, Top)
      Else
        ReportRecordValue Unit, FirstToken(Unit, Top), ReferenceRecord(Unit, Top)
      End If
      Exit Function
    End If
    If Dynamic Then Value = "" Else Value = ConstantOf(Unit, Top)
    If (Len(Value) > 0) Then
      If ((WholeCompare(Value, Unit.Nodes(Lower).Value) < 0) Or (WholeCompare(Value, Unit.Nodes(Upper).Value) > 0)) Then
        If (Given = 1) Then
          Place = TokenText(Unit, Token) & "'s bounds"
        Else
          Place = "the bounds of dimension " & CStr(Dimension) & " of " & TokenText(Unit, Token)
        End If
        SetErrorAt Unit, Unit.Nodes(Argument).Token, "The index " & WholeToDecimal(Value) & " is outside " & Place & ", " & _
          WholeToDecimal(Unit.Nodes(Lower).Value) & " To " & WholeToDecimal(Unit.Nodes(Upper).Value) & " (VB6: Subscript out of range)."
        Exit Function
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
    If Not Dynamic Then Lower = Unit.Nodes(Upper).NextSibling
  Loop
  Unit.Nodes(CallNode).Kind = NODE_INDEX
  Unit.Nodes(CallNode).Link = Variable
  Unit.Nodes(CallNode).Member = Member
  Unit.Nodes(CallNode).Offset = Offset
  CheckIndex = True
End Function

'Tells whether a call means UBE's LBound or UBound: the name is one of them and the program has no name of its
'own like that (which wins). An ambiguous name of the program is recorded.
Private Function IsArrayBoundCall(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Token As Long

  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  Token = Unit.Nodes(CallNode).Token
  If Not (TokenIs(Unit, Token, "lbound") Or TokenIs(Unit, Token, "ubound")) Then Exit Function
  IsArrayBoundCall = IsBuiltIn(Unit, Scope, Token, TokenFolded(Unit, Token))
End Function

'Tells whether the name of an array (Node, in an expression that ends at Top) is alone the first argument of
'LBound, UBound, IsArray or Join, where a whole array may stand. The call comes right after its last argument.
Private Function IsArrayArgument(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim Argument As Long
  Dim Last As Long

  If Not IsWholeArgument(Unit, Node, Top) Then Exit Function
  Argument = (Node + 1)
  If (FirstToken(Unit, Node) <> Unit.Nodes(Argument).Token) Then Exit Function
  Last = Argument
  Do While (Unit.Nodes(Last).NextSibling <> 0)
    Last = Unit.Nodes(Last).NextSibling
  Loop
  If ((Last + 1) > Top) Then Exit Function
  If (Unit.Nodes(Last + 1).Kind <> NODE_CALL) Then Exit Function
  If (Unit.Nodes(Argument).Qualifier <> 0) Then
    'Named: only Join's SourceArray (Join(Delimiter:="-", SourceArray:=A)), which ArrangeLibraryArguments puts
    'first when the call is checked.
    If TokenNameIs(Unit, Unit.Nodes(Argument).Qualifier, "varname") Then
      'IsArray(VarName:=A).
      IsArrayArgument = IsArrayTestCall(Unit, Scope, (Last + 1))
      Exit Function
    End If
    If Not TokenNameIs(Unit, Unit.Nodes(Argument).Qualifier, "sourcearray") Then Exit Function
    IsArrayArgument = (StringFunctionOf(Unit, Scope, (Last + 1)) = STRING_FUNCTION_JOIN)
    Exit Function
  End If
  If (Unit.Nodes(Last + 1).FirstChild <> Argument) Then Exit Function
  If IsArrayBoundCall(Unit, Scope, (Last + 1)) Then
    IsArrayArgument = True
  ElseIf IsArrayTestCall(Unit, Scope, (Last + 1)) Then
    IsArrayArgument = True
  ElseIf Not HasError(Unit) Then
    IsArrayArgument = (StringFunctionOf(Unit, Scope, (Last + 1)) = STRING_FUNCTION_JOIN)
  End If
End Function

'Tells whether a name (Node, in an expression that ends at Top) is alone and without parentheses around it an
'argument of a call of a procedure whose parameter there is an array (A() As Long), where a whole array may
'stand. The procedure may have its module's name before it (Module2.Fill A).
Private Function IsArrayParameterArgument(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim Parameter As Long

  Parameter = ArgumentParameter(Unit, Scope, Node, Top)
  If (Parameter = 0) Then Exit Function
  If IsParamArray(Unit, Parameter) Then Exit Function
  IsArrayParameterArgument = (Unit.Nodes(Parameter).Bounds = DYNAMIC_BOUNDS)
End Function

'Tells whether a whole array or a call that gives one (Node, in an expression that ends at Top) is alone an
'argument for a Variant parameter or a ParamArray, which takes it in a Variant (VB6, measured 2026-12-12 and 14;
'CheckVariantArgument).
Private Function IsVariantParameterArgument(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim Parameter As Long

  Parameter = ArgumentParameter(Unit, Scope, Node, Top)
  If (Parameter = 0) Then Exit Function
  If IsParamArray(Unit, Parameter) Then
    IsVariantParameterArgument = True
  ElseIf ((Unit.Nodes(Parameter).Bounds = 0) And (Unit.Nodes(Parameter).Flags = TYPE_RECORD)) Then
    IsVariantParameterArgument = IsVariantRecord(Unit, Unit.Nodes(Parameter).Record)
  End If
End Function

'Returns the call (a NODE_CALL) that a name or call (Node, in an expression that ends at Top) is alone and
'without parentheses around it an argument of, or 0.
Private Function ArgumentCall(Unit As SourceUnit, ByVal Node As Long, ByVal Top As Long) As Long
  Dim Argument As Long
  Dim Last As Long

  If Not IsWholeArgument(Unit, Node, Top) Then Exit Function
  Argument = (Node + 1)
  If (FirstToken(Unit, Node) <> Unit.Nodes(Argument).Token) Then Exit Function
  Last = Argument
  Do While (Unit.Nodes(Last).NextSibling <> 0)
    Last = Unit.Nodes(Last).NextSibling
  Loop
  If ((Last + 1) > Top) Then Exit Function
  If (Unit.Nodes(Last + 1).Kind <> NODE_CALL) Then Exit Function
  If (Unit.Nodes(Last + 1).Extra <> 0) Then Exit Function
  ArgumentCall = (Last + 1)
End Function

'Records that a call a whole array is an argument of (CallNode, or 0) names nothing the program, the language or
'the library has, and returns True then: the name is what is wrong, not the array (V = Filter(A, "a") before UBE
'has Filter said "A is an array"). Asks what the call's own check asks, in its order (Asm, the array-bound tests, the
'string functions, the memory functions, a variable, a procedure), so a known name keeps the array's message.
Private Function ReportUnknownCallee(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Token As Long
  Dim TypeCode As Long

  If (CallNode = 0) Then Exit Function
  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  If (Unit.Nodes(CallNode).Flags = CALL_TARGET) Then Exit Function
  Token = Unit.Nodes(CallNode).Token
  If TokenIs(Unit, Token, "asm") Then Exit Function
  If (IsArrayBoundCall(Unit, Scope, CallNode) Or IsWholeArrayTest(Unit, Scope, CallNode)) Then Exit Function
  If HasError(Unit) Then Exit Function
  If (StringFunctionOf(Unit, Scope, CallNode) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  If (MemoryKind(Unit, Token, TypeCode) <> 0) Then Exit Function
  If (FindVariable(Unit, Scope, Token) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  If (LookUpProcedure(Unit, Scope, Token) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  Call FindProcedure(Unit, Scope, Token)
  ReportUnknownCallee = HasError(Unit)
End Function

'Returns the parameter that a name or call (Node, in an expression that ends at Top), alone and without
'parentheses around it, is an argument for, in a call of a procedure of the program or the library (its
'module's name may be before it, Module2.Fill A); 0 when it is no such argument.
Private Function ArgumentParameter(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Long
  Dim Argument As Long
  Dim CallNode As Long
  Dim Position As Long
  Dim Item As Long
  Dim Found As Long
  Dim Parameter As Long
  Dim Member As Long
  Dim Offset As Long

  CallNode = ArgumentCall(Unit, Node, Top)
  If (CallNode = 0) Then Exit Function
  Argument = (Node + 1)
  Item = Unit.Nodes(CallNode).FirstChild
  Do While ((Item <> 0) And (Item <> Argument))
    Position = (Position + 1)
    Item = Unit.Nodes(Item).NextSibling
  Loop
  If (Item = 0) Then Exit Function
  If (Unit.Nodes(CallNode).Qualifier <> 0) Then
    Found = FindPath(Unit, Scope, Unit.Nodes(CallNode).Qualifier, Unit.Nodes(CallNode).Token, Member, Offset)
    If HasError(Unit) Then Exit Function
    If ((Found = 0) Or (Member <> 0)) Then Exit Function
    If ((Unit.Nodes(Found).Kind <> NODE_SUB) And (Unit.Nodes(Found).Kind <> NODE_FUNCTION)) Then Exit Function
  Else
    'A variable of that name (an array's element) wins, unless it is the value of the Function the call is in.
    Found = FindVariable(Unit, Scope, Unit.Nodes(CallNode).Token)
    If HasError(Unit) Then Exit Function
    If (Found <> 0) Then
      If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
      If (Unit.Nodes(Found).Bounds <> 0) Then Exit Function
      If Not IsFunctionValue(Unit, Found) Then Exit Function
    End If
    Found = LookUpProcedure(Unit, Scope, Unit.Nodes(CallNode).Token)
    If (Found = 0) Then Exit Function
  End If
  Parameter = NextParameter(Unit, Unit.Nodes(Found).FirstChild)
  Do While ((Position > 0) And (Parameter <> 0))
    If IsParamArray(Unit, Parameter) Then Exit Do
    Position = (Position - 1)
    Parameter = NextParameter(Unit, Unit.Nodes(Parameter).NextSibling)
  Loop
  ArgumentParameter = Parameter
End Function

'Tells whether a call without arguments (A()) names an array and stands where IsArrayParameterArgument allows
'a whole array: then it means the array itself.
Private Function IsEmptyArrayArgument(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Top As Long) As Boolean
  Dim Found As Long

  If (Unit.Nodes(Node).Kind <> NODE_CALL) Then Exit Function
  If ((Unit.Nodes(Node).FirstChild <> 0) Or (Unit.Nodes(Node).Flags <> 0)) Then Exit Function
  If ((Unit.Nodes(Node).Qualifier <> 0) Or (Unit.Nodes(Node).Extra <> 0)) Then Exit Function
  Found = FindVariable(Unit, Scope, Unit.Nodes(Node).Token)
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Found).Bounds = 0) Then Exit Function
  IsEmptyArrayArgument = IsArrayParameterArgument(Unit, Scope, Node, Top)
End Function

'Checks an argument passed to an array parameter (A() As Long): only the name of an array, alone, whose
'elements have the parameter's type (VB6: Type mismatch: array or user-defined type expected). The array is
'passed itself (ARGUMENT_ARRAY): a dynamic one, or a fixed one that the callee cannot ReDim (error 10).
'Returns False after recording an error.
Private Function CheckArrayArgument(Unit As SourceUnit, ByVal Argument As Long, ByVal Procedure As Long) As Boolean
  Dim Parameter As Long
  Dim Top As Long
  Dim Variable As Long
  Dim Wanted As String

  Parameter = Unit.Nodes(Argument).Link
  Top = Unit.Nodes(Argument).FirstChild
  Wanted = TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & TokenText(Unit, Unit.Nodes(Procedure).Extra) & " is an array of " & _
    ElementTitle(Unit, Parameter)
  If ((ArrayCallValue(Unit, Top) <> 0) And (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    'The array a Function gives (Sum(Numbers(4)); VB6, measured 2026-12-13): the callee gets its temporary
    'slot, which goes back after the statement.
    Variable = ArrayCallValue(Unit, Top)
  ElseIf (Unit.Nodes(Top).Kind = NODE_NAME) Then
    If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
      If (Unit.Nodes(Top).Member <> 0) Then
        'An array in a record (R.V).
        If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then Variable = Unit.Nodes(Top).Member
      Else
        Variable = Unit.Nodes(Top).Link
        If (Unit.Nodes(Variable).Kind <> NODE_DIM) Then
          Variable = 0
        ElseIf (Unit.Nodes(Variable).Bounds = 0) Then
          Variable = 0
        End If
      End If
    End If
  ElseIf (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
    'An array in a record that an element or a Function gives (T(1).V; VB6, measured 2026-12-13).
    If ((Unit.Nodes(Top).Holder = 0) And (Unit.Nodes(Top).Index = 0) And (Unit.Nodes(Top).Member <> 0)) Then
      If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
        If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then Variable = Unit.Nodes(Top).Member
      End If
    End If
  End If
  If (Variable = 0) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, "Type mismatch: " & Wanted & "; only the name of such an array can be passed to it, as in " & _
      TokenText(Unit, Unit.Nodes(Procedure).Extra) & " A (VB6: Type mismatch: array or user-defined type expected)."
    Exit Function
  End If
  If IsParamArray(Unit, Variable) Then
    'The callee could ReDim or change it (VB6: Invalid ParamArray use, measured 2026-12-12).
    SetErrorAt Unit, Unit.Nodes(Argument).Token, TokenText(Unit, Unit.Nodes(Top).Token) & " is a ParamArray; it cannot be passed to an array parameter (VB6: Invalid ParamArray use)."
    Exit Function
  End If
  If (Unit.Nodes(Variable).Flags <> Unit.Nodes(Parameter).Flags) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, "Type mismatch: " & TokenText(Unit, Unit.Nodes(Top).Token) & " is an array of " & _
      TypeTitle(Unit.Nodes(Variable).Flags, False) & ", but " & Wanted & " (VB6: Type mismatch: array or user-defined type expected)."
    Exit Function
  End If
  If (Unit.Nodes(Variable).Flags = TYPE_OBJECT) Then
    If Not IsSameClass(Unit, Unit.Nodes(Variable).Record, Unit.Nodes(Parameter).Record) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "Type mismatch: " & TokenText(Unit, Unit.Nodes(Top).Token) & " is an array of " & _
        ElementTitle(Unit, Variable) & ", but " & Wanted & " (VB6: Type mismatch: array or user-defined type expected)."
      Exit Function
    End If
  End If
  If (Unit.Nodes(Variable).Flags = TYPE_RECORD) Then
    If Not IsSameRecord(Unit, Unit.Nodes(Variable).Record, Unit.Nodes(Parameter).Record) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "Type mismatch: " & TokenText(Unit, Unit.Nodes(Top).Token) & " is an array of " & _
        TokenText(Unit, Unit.Nodes(Unit.Nodes(Variable).Record).Extra) & ", but " & TokenText(Unit, Unit.Nodes(Parameter).Token) & " of " & _
        TokenText(Unit, Unit.Nodes(Procedure).Extra) & " is an array of " & TokenText(Unit, Unit.Nodes(Unit.Nodes(Parameter).Record).Extra) & _
        " (VB6: Type mismatch: array or user-defined type expected)."
      Exit Function
    End If
  End If
  Unit.Nodes(Argument).Flags = ARGUMENT_ARRAY
  CheckArrayArgument = True
End Function

'Checks LBound(A[, n]), UBound(A[, n]) or IsArray(A) (its arguments checked): a value, not a statement (IsArray
'may be one); A is the name of an array, alone; n is a dimension A has, when n is a constant. Makes the call a
'NODE_ARRAY_BOUND (Extra = A's Dim, Flags = 1 for UBound, 2 for IsArray, which is True); A's name and its
'argument become NODE_UNUSED. Returns False after recording an error.
Private Function CheckArrayBound(Unit As SourceUnit, ByVal CallNode As Long) As Boolean
  Dim Token As Long
  Dim Name As String
  Dim Given As Long
  Dim Argument As Long
  Dim Top As Long
  Dim DimNode As Long
  Dim Dimension As Long
  Dim Value As String

  Token = Unit.Nodes(CallNode).Token
  Name = TokenText(Unit, Token)
  'IsArray may be a statement, which does nothing (VB6, measured 2026-12-13: IsArray D).
  If ((Unit.Nodes(CallNode).Flags = 1) And Not TokenNameIs(Unit, Token, "isarray")) Then
    SetErrorAt Unit, Token, Name & " gives a value; it cannot be a statement. Use its value, as in X = " & Name & "(A)."
    Exit Function
  End If
  Given = CountArguments(Unit, CallNode)
  If ((Given = 0) And TokenNameIs(Unit, Token, "isarray")) Then
    SetErrorAt Unit, Token, Name & " needs the value it tests, as in " & Name & "(A) (VB6: Argument not optional)."
    Exit Function
  End If
  If ((Given < 1) Or (Given > 2)) Then
    ReportBoundArguments Unit, Token, Given
    Exit Function
  End If
  If TokenNameIs(Unit, Token, "isarray") Then
    If (Given <> 1) Then
      SetErrorAt Unit, Token, Name & " takes one argument, as in " & Name & "(A); " & CStr(Given) & " are given here (VB6: Wrong number of arguments or invalid property assignment)."
      Exit Function
    End If
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Top = Unit.Nodes(Argument).FirstChild
  DimNode = ArgumentArrayOf(Unit, Argument)
  If ((DimNode = 0) And (Not TokenNameIs(Unit, Token, "isarray"))) Then
    If IsUnreadVariant(Unit, Top) Then
      'The array a Variant holds, when the program runs.
      CheckArrayBound = MakeVariantBound(Unit, CallNode, Given)
      Exit Function
    End If
  End If
  If (DimNode = 0) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, Name & " needs an array: the name of one, alone, as in " & Name & "(A) (VB6: Expected array)."
    Exit Function
  End If
  If (Given = 2) Then
    Dimension = Unit.Nodes(Argument).NextSibling
    If IsUnreadVariant(Unit, Unit.Nodes(Dimension).FirstChild) Then
      'A Variant: read as a whole number (VB6, measured 2026-12-11: "2" is 2, Null error 94).
      Unit.Nodes(Unit.Nodes(Dimension).FirstChild).Length = TYPE_LONGLONG
      Unit.Nodes(Unit.Nodes(Dimension).FirstChild).Numeric = NumericOfType(TYPE_LONGLONG)
    End If
    If (ValueType(Unit, Unit.Nodes(Dimension).FirstChild) = TYPE_RECORD) Then
      ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Dimension).FirstChild), ReferenceRecord(Unit, Unit.Nodes(Dimension).FirstChild)
      Exit Function
    End If
    'A dynamic array's dimensions are known only when the program runs (error 9 there).
    If (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS) Then Value = "" Else Value = ConstantOf(Unit, Unit.Nodes(Dimension).FirstChild)
    If (Len(Value) > 0) Then
      If Not WholeIsBetween(Value, "1", CStr(DimensionCount(Unit, DimNode))) Then
        SetErrorAt Unit, Unit.Nodes(Dimension).Token, TokenText(Unit, Unit.Nodes(Top).Token) & " has " & DimensionsText(Unit, DimNode) & _
          "; there is no dimension " & WholeToDecimal(Value) & " (VB6: Subscript out of range)."
        Exit Function
      End If
    End If
  End If
  Unit.Nodes(CallNode).Kind = NODE_ARRAY_BOUND
  Unit.Nodes(CallNode).Extra = DimNode
  Unit.Nodes(CallNode).Link = 0
  If TokenIs(Unit, Token, "ubound") Then
    Unit.Nodes(CallNode).Flags = 1
  ElseIf TokenNameIs(Unit, Token, "isarray") Then
    If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
      If Not IsVariantRecord(Unit, Unit.Nodes(DimNode).Record) Then
        ReportRecordIsArray Unit, Token
        Exit Function
      End If
    End If
    Unit.Nodes(CallNode).Flags = 2
  Else
    Unit.Nodes(CallNode).Flags = 0
  End If
  'A dynamic array in a record is found when the program runs: Index is its name (its place: modEmit's
  'NameAddress) or its member after an element (worked out, its value is the place); the call of a Function
  'that gives the array likewise (its value is its temporary slot).
  Unit.Nodes(CallNode).Index = 0
  If (ArrayCallValue(Unit, Top) <> 0) Then
    Unit.Nodes(CallNode).Index = Top
  ElseIf (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS) Then
    If ((Unit.Nodes(Top).Kind = NODE_MEMBER) Or (Unit.Nodes(Top).Member <> 0)) Then Unit.Nodes(CallNode).Index = Top
  End If
  If ((Unit.Nodes(Top).Kind <> NODE_MEMBER) And (ArrayCallValue(Unit, Top) = 0)) Then Unit.Nodes(Top).Kind = NODE_UNUSED
  Unit.Nodes(Argument).Kind = NODE_UNUSED
  CheckArrayBound = True
End Function

'Returns the Dim of the whole array an argument (Argument, a NODE_ARGUMENT) is, alone: the name of an array,
'also one in a record (R.V) or a ParamArray, an array in a record after an element or a Function's record
'(A(1).V), or the array a Function gives (F()); else 0.
Private Function ArgumentArrayOf(Unit As SourceUnit, ByVal Argument As Long) As Long
  Dim Top As Long
  Dim DimNode As Long

  Top = Unit.Nodes(Argument).FirstChild
  If (Top = 0) Then Exit Function
  If ((ArrayCallValue(Unit, Top) <> 0) And (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    'The array a Function gives (UBound(F()), LBound(F, 2)).
    DimNode = ArrayCallValue(Unit, Top)
  ElseIf ((Unit.Nodes(Top).Kind = NODE_NAME) And (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    'An array, also one in a record (R.V).
    DimNode = Unit.Nodes(Top).Link
    If (DimNode <> 0) Then
      If (Unit.Nodes(DimNode).Kind <> NODE_DIM) Then DimNode = 0
    End If
    If (DimNode <> 0) Then
      If (Unit.Nodes(Top).Member <> 0) Then DimNode = Unit.Nodes(Top).Member
    End If
    If (DimNode <> 0) Then
      If (Unit.Nodes(DimNode).Bounds = 0) Then DimNode = 0
    End If
  ElseIf (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
    'An array in a record after an element or a Function's record (A(1).V).
    If (Unit.Nodes(Top).Member <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then DimNode = Unit.Nodes(Top).Member
    End If
  End If
  ArgumentArrayOf = DimNode
End Function

'Tells whether a call means VB6's IsArray: the name is IsArray (not after a dot) and the program has no
'variable, procedure or module of that name, which would win. The library's IsArray (for a Variant) is VB6's
'too. An ambiguous name of the program is recorded.
Private Function IsArrayTestCall(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Token As Long
  Dim Found As Long

  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  Token = Unit.Nodes(CallNode).Token
  If Not TokenNameIs(Unit, Token, "isarray") Then Exit Function
  If (FindVariable(Unit, Scope, Token) <> 0) Then Exit Function
  If HasError(Unit) Then Exit Function
  Found = LookUpProcedure(Unit, Scope, Token)
  If HasError(Unit) Then Exit Function
  If (Found <> 0) Then
    If Not IsLibraryProcedure(Unit, Found) Then Exit Function
  End If
  If (LookUp(Scope.Modules, TokenFolded(Unit, Token)) <> 0) Then Exit Function
  IsArrayTestCall = True
End Function

'Tells whether a call is VB6's IsArray of a whole array (IsArray(A), IsArray(F())), which is True when the
'program is compiled (CheckArrayBound); IsArray of any other value is the library's, for a Variant. IsArray()
'without an argument counts too, so CheckArrayBound reports it as VB6 does (Argument not optional).
Private Function IsWholeArrayTest(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  If Not IsArrayTestCall(Unit, Scope, CallNode) Then Exit Function
  If (Unit.Nodes(CallNode).FirstChild = 0) Then
    IsWholeArrayTest = True
    Exit Function
  End If
  IsWholeArrayTest = (ArgumentArrayOf(Unit, Unit.Nodes(CallNode).FirstChild) <> 0)
End Function

'Records that IsArray was given a record or an array of records, which VB6 refuses.
Private Sub ReportRecordIsArray(Unit As SourceUnit, ByVal Token As Long)
  SetErrorAt Unit, Token, TokenText(Unit, Token) & " cannot take a record (a Type) or an array of records (VB6: Only user-defined types " & _
    "defined in public object modules can be coerced to or from a variant or passed to late-bound functions)."
End Sub

'Records that LBound or UBound was given another number of arguments than 1 or 2.
Private Sub ReportBoundArguments(Unit As SourceUnit, ByVal Token As Long, ByVal Given As Long)
  Dim Name As String
  Dim Place As String

  Name = TokenText(Unit, Token)
  If (Given = 1) Then Place = "1 is given here" Else Place = CStr(Given) & " are given here"
  SetErrorAt Unit, Token, Name & " takes 1 or 2 arguments: the array, and the number of one of its dimensions if wanted, as in " & _
    Name & "(A) or " & Name & "(M, 2); " & Place & " (VB6: Syntax error)."
End Sub

'Returns which of UBE's string functions a name (lower case) is, as a STRING_FUNCTION_ value, or 0.
Private Function StringFunctionKind(ByVal Folded As String) As Long
  Select Case Folded
    Case "mid", "mid$"
      StringFunctionKind = STRING_FUNCTION_MID
    Case "left", "left$"
      StringFunctionKind = STRING_FUNCTION_LEFT
    Case "right", "right$"
      StringFunctionKind = STRING_FUNCTION_RIGHT
    Case "ascw", "asc"
      StringFunctionKind = STRING_FUNCTION_ASCW
    Case "chrw", "chrw$"
      StringFunctionKind = STRING_FUNCTION_CHRW
    Case "string", "string$"
      StringFunctionKind = STRING_FUNCTION_STRING
    Case "strcomp"
      StringFunctionKind = STRING_FUNCTION_STRCOMP
    Case "cstr"
      StringFunctionKind = STRING_FUNCTION_CSTR
    Case "instr"
      StringFunctionKind = STRING_FUNCTION_INSTR
    Case "clng"
      StringFunctionKind = STRING_FUNCTION_CLNG
    Case "join"
      StringFunctionKind = STRING_FUNCTION_JOIN
    Case "hex", "hex$"
      StringFunctionKind = STRING_FUNCTION_HEX
    Case "oct", "oct$"
      StringFunctionKind = STRING_FUNCTION_OCT
    Case "ucase", "ucase$"
      StringFunctionKind = STRING_FUNCTION_UCASE
    Case "lcase", "lcase$"
      StringFunctionKind = STRING_FUNCTION_LCASE
    Case "trim", "trim$"
      StringFunctionKind = STRING_FUNCTION_TRIM
    Case "ltrim", "ltrim$"
      StringFunctionKind = STRING_FUNCTION_LTRIM
    Case "rtrim", "rtrim$"
      StringFunctionKind = STRING_FUNCTION_RTRIM
    Case "space", "space$"
      StringFunctionKind = STRING_FUNCTION_SPACE
    Case "strreverse", "strreverse$"
      StringFunctionKind = STRING_FUNCTION_STRREVERSE
    Case "instrrev"
      StringFunctionKind = STRING_FUNCTION_INSTRREV
    Case "replace", "replace$"
      StringFunctionKind = STRING_FUNCTION_REPLACE
    Case "chr", "chr$"
      StringFunctionKind = STRING_FUNCTION_CHR
    Case "chra", "chra$"
      StringFunctionKind = STRING_FUNCTION_CHRA
    Case "asca"
      StringFunctionKind = STRING_FUNCTION_ASCA
  End Select
End Function

'Returns which of UBE's string functions a call means (a STRING_FUNCTION_ value), or 0 when it means none or
'the program has a name of its own like it (which wins). An ambiguous name of the program is recorded.
Private Function StringFunctionOf(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Long
  Dim Token As Long
  Dim Which As Long

  If (Unit.Nodes(CallNode).Qualifier <> 0) Then Exit Function
  Token = Unit.Nodes(CallNode).Token
  Which = StringFunctionKind(TokenFolded(Unit, Token))
  If (Which = 0) Then Exit Function
  If IsBuiltIn(Unit, Scope, Token, TokenFolded(Unit, Token)) Then StringFunctionOf = Which
End Function

'Tells whether argument Position (1 is the first) of a string function is a String; the others are numbers.
Private Function IsStringArgument(ByVal Which As Long, ByVal Position As Long) As Boolean
  Select Case Which
    Case STRING_FUNCTION_CHRW, STRING_FUNCTION_CHR, STRING_FUNCTION_CHRA, STRING_FUNCTION_CSTR, STRING_FUNCTION_HEX, STRING_FUNCTION_OCT, STRING_FUNCTION_SPACE
      Exit Function
  End Select
  If (Which = STRING_FUNCTION_STRING) Then
    IsStringArgument = (Position = 2)
  ElseIf (Which = STRING_FUNCTION_STRCOMP) Or (Which = STRING_FUNCTION_INSTR) Or (Which = STRING_FUNCTION_JOIN) Or (Which = STRING_FUNCTION_INSTRREV) Then
    IsStringArgument = (Position <= 2)
  ElseIf (Which = STRING_FUNCTION_REPLACE) Then
    IsStringArgument = (Position <= 3)
  ElseIf (Which = STRING_FUNCTION_INSTR_START) Then
    IsStringArgument = ((Position = 2) Or (Position = 3))
  Else
    IsStringArgument = (Position = 1)
  End If
End Function

'Checks a call of one of UBE's string functions (Which: a STRING_FUNCTION_ value; its arguments' expressions
'are checked, what they give in Kinds): it gives a value, not a statement; the number of arguments; never a record
'or an object; a number where the function takes a String becomes its text, and text where it takes a number is
'read as one (since 0.0.282, as VB6); how to compare (StrComp's third argument, InStr's fourth, InStrRev's fourth,
'Replace's sixth) is any number, Boolean or text read as a whole number, as VB6 takes it (0.0.296: a constant 0 is left
'out, as before; any other value makes the function its _COMPARE form, which passes it to the library: CompareArgument);
'the library has its routine. Makes the call a NODE_STRING_FUNCTION. Returns False after recording an error.
Private Function CheckStringFunction(Unit As SourceUnit, ByVal CallNode As Long, ByVal Which As Long, Kinds() As Long) As Boolean
  Dim Token As Long
  Dim Name As String
  Dim Given As Long
  Dim Argument As Long
  Dim Position As Long
  Dim Top As Long
  Dim Place As String
  Dim IsVariantJoin As Boolean
  Dim HasCompare As Boolean

  Token = Unit.Nodes(CallNode).Token
  Name = TokenText(Unit, Token)
  If (Unit.Nodes(CallNode).Flags = 1) Then
    'As a statement its value is thrown away (VB6, measured 2026-12-13; owner: "Allow them, like VB6"), except
    'for VB6's intrinsic CStr, CLng and String (Syntax error there too, also with Call).
    Select Case Which
      Case STRING_FUNCTION_CSTR, STRING_FUNCTION_CLNG, STRING_FUNCTION_STRING
        SetErrorAt Unit, Token, Name & " gives a value; it cannot be a statement (VB6: Syntax error). Use its value, as in X = " & Name & "(...)."
        Exit Function
    End Select
  End If
  Given = CountArguments(Unit, CallNode)
  If Not IsStringFunctionCount(Which, Given) Then
    ReportStringFunctionArguments Unit, Token, Which, Given
    Exit Function
  End If
  If ((Which = STRING_FUNCTION_INSTR) And (Given >= 3)) Then Which = STRING_FUNCTION_INSTR_START
  If HasVariantArgument(Unit, CallNode) Then
    Select Case Which
      Case STRING_FUNCTION_MID, STRING_FUNCTION_LEFT, STRING_FUNCTION_RIGHT, STRING_FUNCTION_INSTR, STRING_FUNCTION_INSTR_START, STRING_FUNCTION_STRCOMP, _
        STRING_FUNCTION_STRING, STRING_FUNCTION_HEX, STRING_FUNCTION_CSTR, STRING_FUNCTION_CLNG, STRING_FUNCTION_UCASE, STRING_FUNCTION_LCASE, _
        STRING_FUNCTION_TRIM, STRING_FUNCTION_LTRIM, STRING_FUNCTION_RTRIM, STRING_FUNCTION_SPACE, STRING_FUNCTION_OCT
        CheckStringFunction = MakeVariantFunction(Unit, CallNode, Which, Given)
        Exit Function
    End Select
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  If (Which = STRING_FUNCTION_JOIN) Then
    If (Unit.Nodes(Argument).FirstChild <> 0) Then
      If (IsUnreadVariant(Unit, Unit.Nodes(Argument).FirstChild) And (WholeArrayOf(Unit, Unit.Nodes(Argument).FirstChild) = 0) And _
          (ArrayCallValue(Unit, Unit.Nodes(Argument).FirstChild) = 0)) Then
        'Join(V): the array the Variant holds, when the program runs (MakeVariantFunction, code 19).
        CheckStringFunction = MakeVariantFunction(Unit, CallNode, Which, Given)
        Exit Function
      End If
    End If
    If Not CheckJoinArray(Unit, Argument, Name, IsVariantJoin) Then Exit Function
    If (Given = 1) Then Which = STRING_FUNCTION_JOIN_SPACED
    Position = 1
    Argument = Unit.Nodes(Argument).NextSibling
  End If
  Do While (Argument <> 0)
    Position = (Position + 1)
    Top = Unit.Nodes(Argument).FirstChild
    'An argument left out (CheckStringLeftOut) gets VB6's default from the emitter.
    If (Top <> 0) Then
      Select Case Position
        Case 1
          Place = " as its first argument"
        Case 2
          Place = " as its second argument"
        Case Else
          Place = " as its " & OrdinalWord(Position) & " argument"
      End Select
      If IsUnreadVariant(Unit, Top) Then
        'A Variant for AscW, ChrW, Join's separator, StrReverse, InStrRev or Replace: read as the String or number
        'it takes (Null: error 94, as VB6 gives for these).
        If IsStringArgument(Which, Position) Then
          Unit.Nodes(Top).Length = TYPE_STRING
          Kinds(Top) = VALUE_STRING
        Else
          Unit.Nodes(Top).Length = TYPE_LONGLONG
          Kinds(Top) = VALUE_NUMBER
        End If
        Unit.Nodes(Top).Numeric = NumericOfType(Unit.Nodes(Top).Length)
      End If
      If (ValueType(Unit, Top) = TYPE_RECORD) Then
        If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
          ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Top).FirstChild), ReferenceRecord(Unit, Top)
        Else
          ReportRecordValue Unit, FirstToken(Unit, Top), ReferenceRecord(Unit, Top)
        End If
        Exit Function
      End If
      If (Position = CompareArgument(Which)) Then
        'How to compare: a number (a Boolean, or text read as one), passed unless it is a constant 0 (IsZeroCompare).
        If Not IsZeroCompare(Unit, Top) Then HasCompare = True
        If (Kinds(Top) = VALUE_OBJECT) Then
          SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " needs a number" & Place & " (how to compare: vbBinaryCompare, vbTextCompare or a locale ID); " & _
            "this is an object (VB6: Type mismatch)."
          Exit Function
        ElseIf (Kinds(Top) = VALUE_STRING) Then
          'Text is read as a whole number when the program runs (VB6: "1" is vbTextCompare, "x" error 13).
          If Not MarkTextRead(Unit, Top, TYPE_LONGLONG) Then Exit Function
        End If
      ElseIf (Which = STRING_FUNCTION_CLNG) Then
        'A String is read as a number when the program runs; a number or a Boolean is only checked.
        If (Kinds(Top) <> VALUE_STRING) Then Which = STRING_FUNCTION_CLNG_NUMBER
      ElseIf ((Which = STRING_FUNCTION_CSTR) And (Kinds(Top) <> VALUE_NUMBER)) Then
        'CStr of a String is a copy of it; of a Boolean "True" or "False" (VB6).
        If (Kinds(Top) = VALUE_STRING) Then Which = STRING_FUNCTION_CSTR_STRING Else Which = STRING_FUNCTION_CSTR_BOOLEAN
      ElseIf ((Which = STRING_FUNCTION_STRING) And (Position = 2) And (Kinds(Top) <> VALUE_STRING)) Then
        'String$ with a character code (a Unicode character 0 to 65535, owner 2026-12-09).
        Which = STRING_FUNCTION_STRING_CODE
      ElseIf (((Which = STRING_FUNCTION_HEX) Or (Which = STRING_FUNCTION_OCT)) And (Unit.Nodes(Top).Numeric = TYPE_LONG128)) Then
        'Hex$ and Oct$ of a Long128: all its digits (the emitter calls StringHexLong128 or StringOctLong128).
        If ((FindLibraryProcedure(Unit, "strings", "stringhexlong128") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringoctlong128") = 0)) Then
          SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " of a Long128 needs StringHexLong128 and StringOctLong128 in the module Strings of UBE's library, and the library " & _
            "has none or an older one. Use the library that comes with this version of UBE."
          Exit Function
        End If
      ElseIf IsStringArgument(Which, Position) Then
        If (Kinds(Top) = VALUE_OBJECT) Then
          SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " needs a String" & Place & "; this is an object (VB6: Type mismatch)."
          Exit Function
        ElseIf (Kinds(Top) <> VALUE_STRING) Then
          'A number, Boolean or Date becomes its text first, as a store into a String makes it (0.0.282; VB6, measured
          '2026-12-20: Left$(12345, 2) is "12", UCase$(5) "5", LCase$(True) "true"; until 0.0.282 refused).
          If Not MarkArgumentToString(Unit, Argument, Top, Kinds(Top)) Then Exit Function
        End If
      ElseIf (Kinds(Top) = VALUE_STRING) Then
        'Text for a number is read as one where it stands, a whole number of 64 bits rounded half to even, as for an
        'index (0.0.282; VB6, measured 2026-12-20: Left$("abcdef", "2.5") is "ab", Chr$("65.5") "B", "abc" error 13;
        'VB6 reads a Long; until 0.0.282 refused).
        If Not MarkTextRead(Unit, Top, TYPE_LONGLONG) Then Exit Function
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If IsVariantJoin Then
    'Join of a Variant array: the library's Variants module does it (each element as its text).
    If (Which = STRING_FUNCTION_JOIN) Then Which = STRING_FUNCTION_JOIN_VARIANT Else Which = STRING_FUNCTION_JOIN_VARIANT_SPACED
  End If
  If HasCompare Then
    'A compare value that is not a constant 0: the form that passes it (the library reads it when the program runs).
    Select Case Which
      Case STRING_FUNCTION_STRCOMP
        Which = STRING_FUNCTION_STRCOMP_COMPARE
      Case STRING_FUNCTION_INSTR_START
        Which = STRING_FUNCTION_INSTR_COMPARE
      Case STRING_FUNCTION_INSTRREV
        Which = STRING_FUNCTION_INSTRREV_COMPARE
      Case STRING_FUNCTION_REPLACE
        Which = STRING_FUNCTION_REPLACE_COMPARE
    End Select
  End If
  If (Which = STRING_FUNCTION_CLNG_NUMBER) Then
    'No routine: the emitter checks that the number fits a Long.
  ElseIf (FindLibraryProcedure(Unit, FoldName(StringFunctionModule(Which)), FoldName(StringFunctionRoutine(Which))) = 0) Then
    SetErrorAt Unit, Token, Name & " needs " & StringFunctionRoutine(Which) & " in the module " & StringFunctionModule(Which) & " of UBE's library, and the library has none or " & _
      "an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  Unit.Nodes(CallNode).Kind = NODE_STRING_FUNCTION
  Unit.Nodes(CallNode).Extra = Which
  Unit.Nodes(CallNode).Link = 0
  If (Which = STRING_FUNCTION_ASCW) Then MarkCharacterRead Unit, CallNode
  CheckStringFunction = True
End Function

'Marks the Mid$ that is the argument of an AscW (CallNode) when the AscW only reads its first character:
'AscW(Mid$(S, I)), or AscW(Mid$(S, I, N)) with N a number of 1 or more written as it is. The Mid$'s Link is
'then the AscW, and no String is made for it: the library's StringAscWAt reads the character in S (EmitCharacterRead),
'with the same error 5 when I is below 1 or past the end. Not when the library has no StringAscWAt.
Private Sub MarkCharacterRead(Unit As SourceUnit, ByVal CallNode As Long)
  Dim Part As Long
  Dim Length As Long
  Dim Value As String

  Part = Unit.Nodes(Unit.Nodes(CallNode).FirstChild).FirstChild
  If (Unit.Nodes(Part).Kind <> NODE_STRING_FUNCTION) Then Exit Sub
  If (Unit.Nodes(Part).Extra <> STRING_FUNCTION_MID) Then Exit Sub
  'A number that becomes the Mid$'s String (MarkArgumentToString) has no characters to read in place.
  Select Case Unit.Nodes(Unit.Nodes(Part).FirstChild).Size
    Case CONVERT_TO_STRING, CONVERT_BOOLEAN_TO_STRING
      Exit Sub
  End Select
  If (CountArguments(Unit, Part) = 3) Then
    Length = Unit.Nodes(Unit.Nodes(Unit.Nodes(Unit.Nodes(Part).FirstChild).NextSibling).NextSibling).FirstChild
    If (Unit.Nodes(Length).Kind <> NODE_NUMBER) Then Exit Sub
    Value = NumberValue(Unit, Length)
    If ((Left$(Value, 1) = "-") Or (Value = "0")) Then Exit Sub
  ElseIf (CountArguments(Unit, Part) <> 2) Then
    Exit Sub
  End If
  If (FindLibraryProcedure(Unit, "strings", "stringascwat") = 0) Then Exit Sub
  Unit.Nodes(Part).Link = CallNode
End Sub

'Marks a number, Boolean or Date argument (Argument: its NODE_ARGUMENT; Top: its value's top node, checked; Kind:
'its VALUE_) where a string function takes a String as becoming its text when the program runs, as a store into a
'String makes it (UBE's text: a point, ISO dates, "True"/"False"). Returns False after recording an error.
Private Function MarkArgumentToString(Unit As SourceUnit, ByVal Argument As Long, ByVal Top As Long, ByVal Kind As Long) As Boolean
  If Not KeepAsText(Unit, Top) Then Exit Function
  If (Kind = VALUE_BOOLEAN) Then
    Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING
  Else
    Unit.Nodes(Argument).Size = CONVERT_TO_STRING
  End If
  MarkArgumentToString = True
End Function

'Tells whether a call (CallNode, its arguments checked) has an argument that is a Variant whose value was
'not read yet, or Null written alone (only InStr and StrComp keep one, CheckNoEmptyOrNull).
Private Function HasVariantArgument(Unit As SourceUnit, ByVal CallNode As Long) As Boolean
  Dim Argument As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).FirstChild <> 0) Then
      If (IsUnreadVariant(Unit, Unit.Nodes(Argument).FirstChild) Or IsWrittenNull(Unit, Unit.Nodes(Argument).FirstChild)) Then
        HasVariantArgument = True
        Exit Function
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
End Function

'Tells whether a checked expression node is a Variant whose value is not read: one waiting for its user
'(READ_VARIANT_PENDING), or a whole argument (CheckRecordUse leaves those as they are).
Private Function IsUnreadVariant(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (VariantReadType(Unit, Node) = READ_VARIANT_PENDING) Then
    IsUnreadVariant = True
  ElseIf ((VariantReadType(Unit, Node) = 0) And (ReferenceType(Unit, Node) = TYPE_RECORD)) Then
    IsUnreadVariant = IsVariantRecord(Unit, ReferenceRecord(Unit, Node))
  End If
End Function

'Makes a call of Mid, Left, Right, InStr, StrComp, String, Hex, CStr, CLng, UCase, LCase, Trim, LTrim, RTrim,
'Space or Oct (CallNode; Which: its STRING_FUNCTION_ value; Given: its number of arguments) with a Variant
'argument a NODE_VARIANT_OPERATION that calls the library's VariantFunction: every argument is passed as a
'Variant (a typed one in one of its own, its VarType in its NODE_ARGUMENT's Length), and it gives a Variant,
'Null for Null where VB6 gives Null (only without $; LANGUAGE.md). Extra = 1000 + VariantFunction's code: the
'function (1 to 16) + 100 * Given + 1000 for $. Returns False after recording an error.
Private Function MakeVariantFunction(Unit As SourceUnit, ByVal CallNode As Long, ByVal Which As Long, ByVal Given As Long) As Boolean
  Dim Procedure As Long
  Dim Code As Long
  Dim Argument As Long

  Procedure = FindLibraryProcedure(Unit, "variants", "variantfunction")
  If (Procedure = 0) Then
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, "UBE's library has no VariantFunction in its module Variants (std-lib\Variants.bas), which works out " & _
      TokenText(Unit, Unit.Nodes(CallNode).Token) & " of a Variant; the library is damaged or too old."
    Exit Function
  End If
  Select Case Which
    Case STRING_FUNCTION_MID
      Code = 1
    Case STRING_FUNCTION_LEFT
      Code = 2
    Case STRING_FUNCTION_RIGHT
      Code = 3
    Case STRING_FUNCTION_INSTR, STRING_FUNCTION_INSTR_START
      Code = 4
    Case STRING_FUNCTION_STRCOMP
      Code = 5
      'A routine of its own (since 0.0.302): a text comparison may end with a description of the library's own in
      'Err, which no library procedure that keeps the program's Err may call (modEmit: CheckTextCarriers), and Print #
      'calls VariantFunction in one.
      Procedure = FindLibraryProcedure(Unit, "variants", "variantstrcomp")
      If (Procedure = 0) Then
        SetErrorAt Unit, Unit.Nodes(CallNode).Token, "UBE's library has no VariantStrComp in its module Variants (std-lib\Variants.bas), which works out " & _
          TokenText(Unit, Unit.Nodes(CallNode).Token) & " of a Variant; the library is damaged or too old."
        Exit Function
      End If
    Case STRING_FUNCTION_STRING
      Code = 6
    Case STRING_FUNCTION_HEX
      Code = 7
    Case STRING_FUNCTION_CSTR
      Code = 8
    Case STRING_FUNCTION_CLNG
      Code = 9
    Case STRING_FUNCTION_UCASE
      Code = 10
    Case STRING_FUNCTION_LCASE
      Code = 11
    Case STRING_FUNCTION_TRIM
      Code = 12
    Case STRING_FUNCTION_LTRIM
      Code = 13
    Case STRING_FUNCTION_RTRIM
      Code = 14
    Case STRING_FUNCTION_OCT
      Code = 16
    Case STRING_FUNCTION_JOIN
      Code = 19
    Case Else
      Code = 15
  End Select
  Argument = Unit.Nodes(CallNode).FirstChild
  If ((Which = STRING_FUNCTION_STRCOMP) And (Given = 3)) Or ((Code = 4) And (Given = 4)) Then
    'How to compare (StrComp's third argument, InStr's fourth): a constant 0 is the binary comparison without it, so
    'VariantFunction is told one argument less and does not read it; any other value it reads as a whole number.
    Do While (Unit.Nodes(Argument).NextSibling <> 0)
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
    If IsZeroCompare(Unit, Unit.Nodes(Argument).FirstChild) Then Given = (Given - 1)
  End If
  MakeVariantFunction = MarkVariantFunction(Unit, CallNode, Procedure, Code, Given)
End Function

'Makes LBound(V[, n]) or UBound(V[, n]) of a Variant (CallNode, its arguments checked; Given: how many) a call of
'the library's VariantFunction (17 LBound, 18 UBound; MarkVariantFunction): the bound of the array the Variant
'holds, when the program runs (error 13 when it holds none, 9 for a dimension it has not; VB6, measured
'2026-12-14). Returns False after recording an error.
Private Function MakeVariantBound(Unit As SourceUnit, ByVal CallNode As Long, ByVal Given As Long) As Boolean
  Dim Procedure As Long
  Dim Code As Long

  Procedure = FindLibraryProcedure(Unit, "variants", "variantfunction")
  If (Procedure = 0) Then
    SetErrorAt Unit, Unit.Nodes(CallNode).Token, "UBE's library has no VariantFunction in its module Variants (std-lib\Variants.bas), which works out " & _
      TokenText(Unit, Unit.Nodes(CallNode).Token) & " of a Variant; the library is damaged or too old."
    Exit Function
  End If
  If TokenIs(Unit, Unit.Nodes(CallNode).Token, "ubound") Then Code = 18 Else Code = 17
  MakeVariantBound = MarkVariantFunction(Unit, CallNode, Procedure, Code, Given)
End Function

'Makes X.V(i[, j ...]) (CallNode, its indexes checked), where V (Field) is a Variant field of the object that
'Holder gives (the Dim of the variable that holds it, at Offset in it, or the checked node that gives it), an
'element of the array V holds (MakeVariantItem, Holder its Source; Bounds = Field). The object is read when the
'field's place is needed (modEmit: EmitFieldVariantPlace). Owner, 2026-12-15: a store goes into the field (VB6
'loses it). Returns False after recording an error.
Private Function MakeFieldVariantItem(Unit As SourceUnit, ByVal CallNode As Long, ByVal Holder As Long, ByVal Offset As Long, ByVal Field As Long) As Boolean
  If Not MakeVariantItem(Unit, CallNode, Holder) Then Exit Function
  Unit.Nodes(CallNode).Offset = Offset
  Unit.Nodes(CallNode).Bounds = Field
  MakeFieldVariantItem = True
End Function

'Returns the Variant field (its Dim, no array) of an early-bound class that CallNode's name is, when CallNode
'follows the object a call or an element gives (its Extra a NODE_MEMBER whose Holder is that node, checked:
'Make().V(1), A(1).V(1)); else 0.
Private Function HeldVariantField(Unit As SourceUnit, ByVal CallNode As Long) As Long
  Dim ClassNode As Long
  Dim Found As Long

  If (Unit.Nodes(CallNode).Extra = 0) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(CallNode).Extra).Kind <> NODE_MEMBER) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(CallNode).Extra).Holder = 0) Then Exit Function
  ClassNode = MemberGroup(Unit, ObjectClass(Unit, Unit.Nodes(Unit.Nodes(CallNode).Extra).Holder))
  If (ClassNode = 0) Then Exit Function
  If IsLateGroup(Unit, ClassNode) Then Exit Function
  Found = FindClassMember(Unit, ClassNode, Unit.Nodes(CallNode).Token)
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Kind <> NODE_DIM) Then Exit Function
  If (IsVariantDim(Unit, Found) And (Unit.Nodes(Found).Bounds = 0)) Then HeldVariantField = Found
End Function

'Makes V(i[, j ...]) (CallNode, its indexes checked), where V is a Variant (Source: its Dim, or the checked node
'that gives it: V(0)(1), F()(1), A(1)(2)), a NODE_VARIANT_OPERATION that calls the library's VariantItem: the
'element of the array V holds, as a Variant of its type (VB6, measured 2026-12-14; error 13 when V holds no
'array, 9 for an index outside its bounds or another number of them). Extra = VARIANT_ITEM, Holder = Source.
'Each index is a whole number (a Variant one read as a LongLong, a String one as well: CheckStringUses), none a
'record, left out or named.
'As the target of a store (CALL_TARGET: V(1) = 5, Set V(0) = X, V(1)(2) = 5) it calls VariantItemStore instead
'(Extra = VARIANT_ITEM_STORE), and the elements of Variants on its way give their own Variant (MarkVariantPlaces).
'Returns False after recording an error.
Private Function MakeVariantItem(Unit As SourceUnit, ByVal CallNode As Long, ByVal Source As Long) As Boolean
  Dim Procedure As Long
  Dim Argument As Long
  Dim Top As Long
  Dim Token As Long
  Dim IsStore As Boolean
  Dim Routine As String

  Token = Unit.Nodes(CallNode).Token
  IsStore = (Unit.Nodes(CallNode).Flags = CALL_TARGET)
  If (Unit.Nodes(CallNode).Flags = 1) Then
    SetErrorAt Unit, Token, "An element of the array a Variant holds is a value, not a statement (VB6: Syntax error)."
    Exit Function
  End If
  If IsStore Then
    Routine = "VariantItemStore"
    Procedure = FindLibraryProcedure(Unit, "variants", "variantitemstore")
  Else
    Routine = "VariantItem"
    Procedure = FindLibraryProcedure(Unit, "variants", "variantitem")
  End If
  If (Procedure = 0) Then
    SetErrorAt Unit, Token, "UBE's library has no " & Routine & " in its module Variants (std-lib\Variants.bas), which works on an element of the array a " & _
      "Variant holds; the library is damaged or too old."
    Exit Function
  End If
  If (Unit.Nodes(CallNode).FirstChild = 0) Then
    SetErrorAt Unit, Token, "An element of the array a Variant holds needs its index here, as in V(0) (VB6: error 9, Subscript out of range, when it runs)."
    Exit Function
  End If
  If (CountArguments(Unit, CallNode) > MAX_DIMENSIONS) Then
    SetErrorAt Unit, Token, "An array can have at most " & CStr(MAX_DIMENSIONS) & " dimensions; " & CStr(CountArguments(Unit, CallNode)) & " indexes are given here."
    Exit Function
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "An element of the array a Variant holds has indexes, not named arguments (VB6: Named arguments not allowed)."
      Exit Function
    End If
    Top = Unit.Nodes(Argument).FirstChild
    If (Top = 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, "An element of the array a Variant holds needs every index; none can be left out."
      Exit Function
    End If
    If IsUnreadVariant(Unit, Top) Then
      'A Variant index: its value read as a whole number (VB6), as for a typed array (CheckIndex).
      Unit.Nodes(Top).Length = TYPE_LONGLONG
      Unit.Nodes(Top).Numeric = NumericOfType(TYPE_LONGLONG)
    ElseIf (ValueType(Unit, Top) = TYPE_RECORD) Then
      ReportRecordValue Unit, FirstToken(Unit, Top), ReferenceRecord(Unit, Top)
      Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  'The Variant itself is passed, not its value.
  If (Unit.Nodes(Source).Kind <> NODE_DIM) Then Unit.Nodes(Source).Length = 0
  If IsStore Then
    If Not MarkVariantPlaces(Unit, CallNode, Source) Then Exit Function
  End If
  Unit.Nodes(CallNode).Kind = NODE_VARIANT_OPERATION
  If IsStore Then Unit.Nodes(CallNode).Extra = VARIANT_ITEM_STORE Else Unit.Nodes(CallNode).Extra = VARIANT_ITEM
  Unit.Nodes(CallNode).Link = Procedure
  Unit.Nodes(CallNode).Holder = Source
  Unit.Nodes(CallNode).Flags = 0
  Unit.Nodes(CallNode).Member = 0
  Unit.Nodes(CallNode).Offset = 0
  Unit.Nodes(CallNode).Index = 0
  MakeVariantItem = True
End Function

'Returns the first token of an element of the array a Variant holds (Node: a NODE_VARIANT_OPERATION), through
'the elements and members that give its Variant (W of W(0)(1), H of H(1).V(0), X of X.V(0)).
Private Function ItemStart(Unit As SourceUnit, ByVal Node As Long) As Long
  Do While (Unit.Nodes(Node).Kind = NODE_VARIANT_OPERATION)
    If (Unit.Nodes(Node).Holder = 0) Then Exit Do
    If (Unit.Nodes(Unit.Nodes(Node).Holder).Kind = NODE_DIM) Then Exit Do
    Node = Unit.Nodes(Node).Holder
  Loop
  ItemStart = FirstToken(Unit, Node)
End Function

'Makes an element of the array a Variant holds (Item: a NODE_VARIANT_OPERATION with Extra VARIANT_ITEM, written
'alone as the first argument of the Mid statement) the String that statement changes where it is: Extra
'VARIANT_ITEM_TEXT, Link the library's VariantItemText (VB6, measured 2026-12-15: an element of a Variant() is
'made text, 5 becomes "5", of a String() it is changed, of another array error 13; X.V(0) changes the field, the
'owner's "Store it"). It is not read; the elements of Variants on its way give their own (MarkVariantPlaces).
'Returns False after recording an error.
Private Function MakeMidItem(Unit As SourceUnit, ByVal Item As Long) As Boolean
  Dim Procedure As Long

  Procedure = FindLibraryProcedure(Unit, "variants", "variantitemtext")
  If (Procedure = 0) Then
    SetErrorAt Unit, Unit.Nodes(Item).Token, "The Mid statement on an element of the array a Variant holds needs VariantItemText in the module Variants of " & _
      "UBE's library, and the library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  If Not MarkVariantPlaces(Unit, Item, Unit.Nodes(Item).Holder) Then Exit Function
  Unit.Nodes(Item).Extra = VARIANT_ITEM_TEXT
  Unit.Nodes(Item).Link = Procedure
  Unit.Nodes(Item).Length = 0
  MakeMidItem = True
End Function

'Makes the elements of Variants a store into an element goes through (Source: what gives the Variant whose array
'the store's target CallNode is in; V(1) in V(1)(2) = 5, and V(1)(2) in V(1)(2)(3) = 5) give their own Variant
'(VARIANT_ITEM_PLACE, the library's VariantItemPlace), so the store changes it in place (VB6, measured
'2026-12-14). A ParamArray's element at the start is refused: VB6 passes the caller's own Variants there (the
'caller's array changes, measured 2026-12-14), UBE copies so far. Returns False after recording an error.
Private Function MarkVariantPlaces(Unit As SourceUnit, ByVal CallNode As Long, ByVal Source As Long) As Boolean
  Dim Node As Long
  Dim Place As Long

  Node = Source
  Do While (Unit.Nodes(Node).Kind = NODE_VARIANT_OPERATION)
    If (Unit.Nodes(Node).Extra <> VARIANT_ITEM) Then Exit Do
    If (Place = 0) Then
      Place = FindLibraryProcedure(Unit, "variants", "variantitemplace")
      If (Place = 0) Then
        SetErrorAt Unit, Unit.Nodes(CallNode).Token, "UBE's library has no VariantItemPlace in its module Variants (std-lib\Variants.bas), which finds " & _
          "an element of the array a Variant holds; the library is damaged or too old."
        Exit Function
      End If
    End If
    Unit.Nodes(Node).Extra = VARIANT_ITEM_PLACE
    Unit.Nodes(Node).Link = Place
    Node = Unit.Nodes(Node).Holder
  Loop
  MarkVariantPlaces = True
End Function

'Makes a call (CallNode; Procedure: the library's VariantFunction; Code: its function; Given: its number of
'arguments) a NODE_VARIANT_OPERATION that calls VariantFunction, as MakeVariantFunction says. Returns True.
Private Function MarkVariantFunction(Unit As SourceUnit, ByVal CallNode As Long, ByVal Procedure As Long, ByVal Code As Long, ByVal Given As Long) As Boolean
  Dim Argument As Long
  Dim Name As String

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If IsWrittenNull(Unit, Unit.Nodes(Argument).FirstChild) Then
      'Null written alone: a Variant that holds Null (CheckExpression takes it as given to a Variant).
      Unit.Nodes(Argument).Length = VARIANT_NULL
      Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT
    Else
      Unit.Nodes(Argument).Length = VariantOperandKind(Unit, Unit.Nodes(Argument).FirstChild)
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  Name = TokenText(Unit, Unit.Nodes(CallNode).Token)
  Code = (Code + (Given * 100))
  If (Mid$(Name, Len(Name), 1) = "$") Then Code = (Code + 1000)
  Unit.Nodes(CallNode).Kind = NODE_VARIANT_OPERATION
  Unit.Nodes(CallNode).Extra = (1000 + Code)
  Unit.Nodes(CallNode).Link = Procedure
  'A statement keeps its 1: its Variant is not read (CheckExpression; UCase V as a statement, VB6).
  If (Unit.Nodes(CallNode).Flags <> 1) Then Unit.Nodes(CallNode).Flags = 0
  Unit.Nodes(CallNode).Offset = 0
  Unit.Nodes(CallNode).Index = 0
  MarkVariantFunction = True
End Function

'Checks Join's first argument (Argument, checked; Name: Join as written): only the name of an array of Strings
'or Variants (IsVariant tells which), alone: a fixed or a dynamic one, also in a record or an array parameter.
'It is passed itself (ARGUMENT_ARRAY), as to an array parameter. An array of numbers is refused (VB6 compiles
'it and gives error 5 when it runs, measured 2026-12-12); an array of records too (VB6 refuses it). Returns
'False after recording an error.
Private Function CheckJoinArray(Unit As SourceUnit, ByVal Argument As Long, ByVal Name As String, ByRef IsVariant As Boolean) As Boolean
  Dim Top As Long
  Dim Variable As Long

  Top = Unit.Nodes(Argument).FirstChild
  If ((ArrayCallValue(Unit, Top) <> 0) And (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    'The array a Function gives (Join(Words(), ","), Join(Words); VB6, measured 2026-12-13).
    Variable = ArrayCallValue(Unit, Top)
  ElseIf (Unit.Nodes(Top).Kind = NODE_NAME) Then
    If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
      If (Unit.Nodes(Top).Member <> 0) Then
        'An array in a record (R.V).
        If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then Variable = Unit.Nodes(Top).Member
      ElseIf (Unit.Nodes(Top).Link <> 0) Then
        Variable = Unit.Nodes(Top).Link
        If (Unit.Nodes(Variable).Kind <> NODE_DIM) Then
          Variable = 0
        ElseIf (Unit.Nodes(Variable).Bounds = 0) Then
          Variable = 0
        End If
      End If
    End If
  End If
  If (Variable = 0) Then
    SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " needs the name of an array of Strings or Variants as its first argument, as in " & Name & "(A, "","")."
    Exit Function
  End If
  IsVariant = False
  If (Unit.Nodes(Variable).Flags = TYPE_RECORD) Then
    If Not IsVariantRecord(Unit, Unit.Nodes(Variable).Record) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " needs the name of an array of Strings or Variants as its first argument; " & TokenText(Unit, Unit.Nodes(Top).Token) & _
        " is an array of " & TokenText(Unit, Unit.Nodes(Unit.Nodes(Variable).Record).Extra) & " (VB6: Only user-defined types defined in public object modules can be coerced to or from a variant)."
      Exit Function
    End If
    IsVariant = True
  ElseIf (Unit.Nodes(Variable).Flags <> TYPE_STRING) Then
    SetErrorAt Unit, ExpressionStart(Unit, Top), Name & " needs the name of an array of Strings or Variants as its first argument; " & TokenText(Unit, Unit.Nodes(Top).Token) & _
      " is an array of " & TypeTitle(Unit.Nodes(Variable).Flags, False) & " (VB6: Invalid procedure call or argument, error 5, when the program runs)."
    Exit Function
  End If
  Unit.Nodes(Argument).Flags = ARGUMENT_ARRAY
  CheckJoinArray = True
End Function

'Tells whether how to compare (the argument Top of StrComp, InStr, InStrRev or Replace, checked) is a constant 0,
'vbBinaryCompare written as it is: the function then compares unit by unit, as without it, and it is not passed (a
'binary comparison stays as fast as before, 0.0.296). Any other value is read when the program runs.
Private Function IsZeroCompare(Unit As SourceUnit, ByVal Top As Long) As Boolean
  Dim Value As String

  Value = ConstantOf(Unit, Top)
  If (Len(Value) > 0) Then IsZeroCompare = WholeIsZero(Value)
End Function

'Returns which argument of a string function (Which: a STRING_FUNCTION_ value) says how to compare: StrComp's third,
'InStr's fourth (with a start), InStrRev's fourth, Replace's sixth; 0 for the others.
Private Function CompareArgument(ByVal Which As Long) As Long
  Select Case Which
    Case STRING_FUNCTION_STRCOMP
      CompareArgument = 3
    Case STRING_FUNCTION_INSTRREV, STRING_FUNCTION_INSTR_START
      CompareArgument = 4
    Case STRING_FUNCTION_REPLACE
      CompareArgument = 6
  End Select
End Function

'Returns the word for an argument's position (1 to 6), as in "its third argument".
Private Function OrdinalWord(ByVal Position As Long) As String
  Select Case Position
    Case 1
      OrdinalWord = "first"
    Case 2
      OrdinalWord = "second"
    Case 3
      OrdinalWord = "third"
    Case 4
      OrdinalWord = "fourth"
    Case 5
      OrdinalWord = "fifth"
    Case Else
      OrdinalWord = "sixth"
  End Select
End Function

'Tells whether a string function takes Given arguments: Mid$ and StrComp 2 or 3, InStr 2 to 4, Left$, Right$ and
'String$ 2, AscW, ChrW$, CStr, CLng, Hex$, Oct$, UCase$, LCase$, Trim$, LTrim$, RTrim$, Space$ and StrReverse$ 1, Join 1 or 2,
'InStrRev 2 to 4, Replace$ 3 to 6.
Private Function IsStringFunctionCount(ByVal Which As Long, ByVal Given As Long) As Boolean
  Select Case Which
    Case STRING_FUNCTION_MID, STRING_FUNCTION_STRCOMP
      IsStringFunctionCount = ((Given = 2) Or (Given = 3))
    Case STRING_FUNCTION_INSTR
      IsStringFunctionCount = ((Given >= 2) And (Given <= 4))
    Case STRING_FUNCTION_ASCW, STRING_FUNCTION_CHRW, STRING_FUNCTION_CSTR, STRING_FUNCTION_CLNG, STRING_FUNCTION_HEX, STRING_FUNCTION_UCASE, _
      STRING_FUNCTION_LCASE, STRING_FUNCTION_TRIM, STRING_FUNCTION_LTRIM, STRING_FUNCTION_RTRIM, STRING_FUNCTION_SPACE, STRING_FUNCTION_STRREVERSE, _
      STRING_FUNCTION_CHR, STRING_FUNCTION_CHRA, STRING_FUNCTION_ASCA, STRING_FUNCTION_OCT
      IsStringFunctionCount = (Given = 1)
    Case STRING_FUNCTION_JOIN
      IsStringFunctionCount = ((Given = 1) Or (Given = 2))
    Case STRING_FUNCTION_INSTRREV
      IsStringFunctionCount = ((Given >= 2) And (Given <= 4))
    Case STRING_FUNCTION_REPLACE
      IsStringFunctionCount = ((Given >= 3) And (Given <= 6))
    Case Else
      IsStringFunctionCount = (Given = 2)
  End Select
End Function

'Records that a string function was given another number of arguments than it takes (VB6: Argument not
'optional, or Wrong number of arguments).
Private Sub ReportStringFunctionArguments(Unit As SourceUnit, ByVal Token As Long, ByVal Which As Long, ByVal Given As Long)
  Dim Name As String
  Dim Needed As String
  Dim Place As String

  Name = TokenText(Unit, Token)
  Select Case Which
    Case STRING_FUNCTION_MID
      Needed = " takes 2 or 3 arguments: the String, where to start (1 is its first character) and, if wanted, how many characters, as in " & _
        Name & "(S, 2, 3)"
    Case STRING_FUNCTION_LEFT, STRING_FUNCTION_RIGHT
      Needed = " takes 2 arguments: the String and how many characters, as in " & Name & "(S, 2)"
    Case STRING_FUNCTION_ASCW
      Needed = " takes 1 argument: the String whose first character's code it gives, as in " & Name & "(S)"
    Case STRING_FUNCTION_CHRW
      Needed = " takes 1 argument: the character's code (0 to 65535), as in " & Name & "(65)"
    Case STRING_FUNCTION_STRCOMP
      Needed = " takes 2 or 3 arguments: the two Strings, and if wanted how to compare (vbBinaryCompare, vbTextCompare or a locale ID), as in " & Name & "(A, B)"
    Case STRING_FUNCTION_CSTR
      Needed = " takes 1 argument: the whole number whose digits it gives, as in " & Name & "(N)"
    Case STRING_FUNCTION_INSTR
      Needed = " takes 2 to 4 arguments: where to start if wanted (1 is the first character), the String to search, the String to " & _
        "find and, after a start, how to compare if wanted (vbBinaryCompare, vbTextCompare or a locale ID), as in " & Name & "(S, ""x"") or " & Name & "(2, S, ""x"", vbTextCompare)"
    Case STRING_FUNCTION_CLNG
      Needed = " takes 1 argument: the number or String it makes a Long, as in " & Name & "(S)"
    Case STRING_FUNCTION_HEX
      Needed = " takes 1 argument: the whole number whose hex digits it gives, as in " & Name & "(255)"
    Case STRING_FUNCTION_OCT
      Needed = " takes 1 argument: the whole number whose octal digits it gives, as in " & Name & "(8)"
    Case STRING_FUNCTION_UCASE, STRING_FUNCTION_LCASE
      Needed = " takes 1 argument: the String it changes the case of, as in " & Name & "(S)"
    Case STRING_FUNCTION_TRIM, STRING_FUNCTION_LTRIM, STRING_FUNCTION_RTRIM
      Needed = " takes 1 argument: the String whose spaces it removes, as in " & Name & "(S)"
    Case STRING_FUNCTION_SPACE
      Needed = " takes 1 argument: how many spaces, as in " & Name & "(3)"
    Case STRING_FUNCTION_JOIN
      Needed = " takes 1 or 2 arguments: the name of a String array and, if wanted, the String to put between its elements (a space " & _
        "when it is left out), as in " & Name & "(A, "","")"
    Case STRING_FUNCTION_CHR
      Needed = " takes 1 argument: the code of the Unicode character it gives (0 to 65535), as in " & Name & "(65)"
    Case STRING_FUNCTION_CHRA
      Needed = " takes 1 argument: the byte (0 to 255) whose character in the PC's code page it gives, as in " & Name & "(128)"
    Case STRING_FUNCTION_ASCA
      Needed = " takes 1 argument: the String whose first character's byte in the PC's code page it gives, as in " & Name & "(S)"
    Case STRING_FUNCTION_STRREVERSE
      Needed = " takes 1 argument: the String it turns around, as in " & Name & "(S)"
    Case STRING_FUNCTION_INSTRREV
      Needed = " takes 2 to 4 arguments: the String to search, the String to find, if wanted where to search back from (1 is the first " & _
        "character, -1 the last) and how to compare (vbBinaryCompare, vbTextCompare or a locale ID), as in " & Name & "(S, ""x"") or " & Name & "(S, ""x"", 5)"
    Case STRING_FUNCTION_REPLACE
      Needed = " takes 3 to 6 arguments: the String, the String to find, the String to put in its place, if wanted where to start (1 is " & _
        "the first character), how many times (-1 is every time) and how to compare (vbBinaryCompare, vbTextCompare or a locale ID), as in " & Name & "(S, ""a"", ""b"")"
    Case Else
      Needed = " takes 2 arguments: how many characters, and the String whose first character it repeats, as in " & Name & "(3, ""a"")"
  End Select
  If (Given = 1) Then Place = "1 is given here" Else Place = CStr(Given) & " are given here"
  SetErrorAt Unit, Token, Name & Needed & "; " & Place & "."
End Sub

'Checks the Mid$ statement, Mid$(S, Start[, Length]) = Value (Statement: its assignment, whose target is the
'call, checked by CheckMidTarget): the value is a String; a number, Boolean, Currency or Date becomes its text first,
'as a store into a String makes it (MarkToString; 0.0.282, refused until then; VB6, measured 2026-12-20:
'Mid$(S, 1) = 5 puts "5", = True "True", = 1.5 its text). Returns False after recording an error.
Private Function CheckMidStatement(Unit As SourceUnit, Scope As NameScope, ByVal Statement As Long) As Boolean
  Dim Value As Long
  Dim Ok As Boolean

  Value = Unit.Nodes(Statement).Extra
  Scope.StringValue = Value
  'A Variant is read as text (VB6, measured 2026-12-11: Null is error 94).
  Scope.VariantRead = TYPE_STRING
  Ok = CheckExpression(Unit, Scope, Unit.Nodes(Statement).Flags, Value)
  Scope.StringValue = 0
  If Not Ok Then Exit Function
  If Not IsStringNode(Unit, Value) Then
    If (Scope.TopKind = VALUE_OBJECT) Then
      SetErrorAt Unit, ExpressionStart(Unit, Value), "The " & TokenText(Unit, Unit.Nodes(Unit.Nodes(Statement).Index).Token) & _
        " statement needs a String to put in; this is an object (VB6: Type mismatch)."
      Exit Function
    End If
    CheckMidStatement = MarkToString(Unit, Scope, Statement, Value)
    Exit Function
  End If
  'Mid$(S, Start[, Length]) = ChrW$(Code) makes no String for the ChrW$: the library's StringPutUnit writes the
  'character in S (EmitCharacterWrite). The ChrW$'s Link is then the statement. Not when the library has none.
  If (Unit.Nodes(Value).Kind = NODE_STRING_FUNCTION) Then
    If (Unit.Nodes(Value).Extra = STRING_FUNCTION_CHRW) Then
      If (FindLibraryProcedure(Unit, "strings", "stringputunit") <> 0) Then Unit.Nodes(Value).Link = Statement
    End If
  End If
  CheckMidStatement = True
End Function

'Checks the target of the Mid$ statement, Mid$(S, Start[, Length]) (its arguments' expressions are checked,
'what they give in Kinds): 2 or 3 arguments; S is a String or Variant variable, element or member written
'alone, the one that changes (VB6: Variable required; a Variant's argument gets Size MID_TARGET_VARIANT), or an
'element of the array a Variant holds written alone (MakeMidItem);
'Start and Length are numbers or Strings read as whole numbers (CheckStringUses); the library has StringPut. Makes the call a NODE_MID_TARGET. Returns False
'after recording an error.
Private Function CheckMidTarget(Unit As SourceUnit, ByVal CallNode As Long, Kinds() As Long) As Boolean
  Dim Token As Long
  Dim Name As String
  Dim Given As Long
  Dim Argument As Long
  Dim Top As Long
  Dim IsVariable As Boolean
  Dim IsVariant As Boolean
  Dim IsItem As Boolean

  Token = Unit.Nodes(CallNode).Token
  Name = TokenText(Unit, Token)
  Given = CountArguments(Unit, CallNode)
  If ((Given < 2) Or (Given > 3)) Then
    ReportStringFunctionArguments Unit, Token, STRING_FUNCTION_MID, Given
    Exit Function
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Top = Unit.Nodes(Argument).FirstChild
  IsVariant = IsUnreadVariant(Unit, Top)
  If ((Unit.Nodes(Top).Kind = NODE_NAME) And (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    If (Unit.Nodes(Top).Link <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Top).Link).Kind = NODE_DIM) Then IsVariable = ((Kinds(Top) = VALUE_STRING) Or IsVariant)
    End If
  ElseIf (((Unit.Nodes(Top).Kind = NODE_INDEX) Or (Unit.Nodes(Top).Kind = NODE_MEMBER)) And (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    'An element of a String array, a member (VB6, measured 2026-12-09); of a Variant array or a Variant member
    'too (VB6, measured 2026-12-12).
    IsVariable = ((Kinds(Top) = VALUE_STRING) Or IsVariant)
  ElseIf ((Unit.Nodes(Top).Kind = NODE_VARIANT_OPERATION) And (ItemStart(Unit, Top) = Unit.Nodes(Argument).Token)) Then
    'An element of the array a Variant holds (Mid(W(0), 2, 1) = "Z", X.V(0), W(0)(1)): changed where it is
    '(MakeMidItem).
    IsItem = (Unit.Nodes(Top).Extra = VARIANT_ITEM)
    IsVariable = IsItem
  End If
  If Not IsVariable Then
    SetErrorAt Unit, ExpressionStart(Unit, Top), "The " & Name & " statement needs a String variable as its first argument: the String whose " & _
      "characters it changes, written alone, as in " & Name & "(S, 2, 1) = ""Z"" (VB6: Variable required)."
    Exit Function
  End If
  'Its address is passed: the String is read after the other arguments, which may call a procedure that
  'replaces it (EmitMidStatement). A Variant is not read: it becomes its text there (VB6, measured 2026-12-12).
  If IsItem Then
    If Not MakeMidItem(Unit, Top) Then Exit Function
  Else
    Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
  End If
  If (IsVariant And (Not IsItem)) Then
    Unit.Nodes(Top).Length = 0
    Unit.Nodes(Argument).Size = MID_TARGET_VARIANT
    If (FindLibraryProcedure(Unit, "variants", "variantmaketext") = 0) Then
      SetErrorAt Unit, Token, "The " & Name & " statement on a Variant needs VariantMakeText in the module Variants of UBE's library, and the library has none or an " & _
        "older one. Use the library that comes with this version of UBE."
      Exit Function
    End If
  End If
  Argument = Unit.Nodes(Argument).NextSibling
  Do While (Argument <> 0)
    Top = Unit.Nodes(Argument).FirstChild
    If IsUnreadVariant(Unit, Top) Then
      'A Variant: read as a number (VB6, measured 2026-12-11: "2" is 2, Null error 94, Empty error 5).
      Unit.Nodes(Top).Length = TYPE_LONGLONG
      Kinds(Top) = VALUE_NUMBER
      Unit.Nodes(Top).Numeric = NumericOfType(TYPE_LONGLONG)
    End If
    If (ValueType(Unit, Top) = TYPE_RECORD) Then
      If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
        ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Top).FirstChild), ReferenceRecord(Unit, Top)
      Else
        ReportRecordValue Unit, FirstToken(Unit, Top), ReferenceRecord(Unit, Top)
      End If
      Exit Function
    End If
    'A String is read as a whole number (CheckStringUses; 0.0.280, VB6, measured 2026-12-20: Mid$(X, "2") = "ZZ").
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If (FindLibraryProcedure(Unit, "strings", "stringput") = 0) Then
    SetErrorAt Unit, Token, "The " & Name & " statement needs StringPut in the module Strings of UBE's library, and the library has none or an older " & _
      "one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  Unit.Nodes(CallNode).Kind = NODE_MID_TARGET
  Unit.Nodes(CallNode).Link = 0
  CheckMidTarget = True
End Function

'Returns the value of an expression that is a number or a constant, with or without a minus sign (modWhole),
'or "" when it is anything else.
Private Function ConstantOf(Unit As SourceUnit, ByVal Top As Long) As String
  Dim Number As Long
  Dim Overflow As Boolean
  Dim Value As String

  Number = Top
  If (Unit.Nodes(Top).Kind = NODE_NEGATE) Then Number = Unit.Nodes(Top).FirstChild
  If (Unit.Nodes(Number).Kind = NODE_NUMBER) Then
    Value = WholeFromDecimal(NumberValue(Unit, Number), Overflow)
  ElseIf (Unit.Nodes(Number).Kind = NODE_NAME) Then
    If (Unit.Nodes(Number).Link = 0) Then Exit Function
    If (Unit.Nodes(Unit.Nodes(Number).Link).Kind <> NODE_CONST) Then Exit Function
    If (Unit.Nodes(Unit.Nodes(Number).Link).Flags = TYPE_STRING) Then Exit Function
    'A Single or Double constant (its value: its bits) is worked out when the program runs.
    If IsFloatType(Unit.Nodes(Unit.Nodes(Number).Link).Flags) Then Exit Function
    Value = Unit.Nodes(Unit.Nodes(Number).Link).Value
  Else
    Exit Function
  End If
  If (Number <> Top) Then Value = WholeNegate(Value, Overflow)
  If Not Overflow Then ConstantOf = Value
End Function

'Returns how many dimensions an array has.
Private Function DimensionCount(Unit As SourceUnit, ByVal DimNode As Long) As Long
  Dim Bound As Long

  'A dynamic array (DYNAMIC_BOUNDS) has none until the program runs.
  Bound = Unit.Nodes(DimNode).Bounds
  Do While (Bound > 0)
    DimensionCount = (DimensionCount + 1)
    Bound = Unit.Nodes(Unit.Nodes(Bound).NextSibling).NextSibling
  Loop
End Function

'Returns "1 dimension" or "<n> dimensions" for an array, for messages.
Private Function DimensionsText(Unit As SourceUnit, ByVal DimNode As Long) As String
  If (DimensionCount(Unit, DimNode) = 1) Then DimensionsText = "1 dimension" Else DimensionsText = CStr(DimensionCount(Unit, DimNode)) & " dimensions"
End Function

'Returns an array's first element as it is written (A(0), M(1, 1)), with the name of Token, for messages.
Private Function FirstElement(Unit As SourceUnit, ByVal DimNode As Long, ByVal Token As Long) As String
  Dim Bound As Long
  Dim Text As String

  Bound = Unit.Nodes(DimNode).Bounds
  If (Bound = DYNAMIC_BOUNDS) Then Text = "0"
  Do While (Bound > 0)
    If (Len(Text) > 0) Then Text = Text & ", "
    Text = Text & WholeToDecimal(Unit.Nodes(Bound).Value)
    Bound = Unit.Nodes(Unit.Nodes(Bound).NextSibling).NextSibling
  Loop
  FirstElement = TokenText(Unit, Token) & "(" & Text & ")"
End Function

'Returns the node kind of UBE's memory access a name means (NODE_VARPTR, NODE_STRPTR, NODE_PEEK or NODE_POKE, or in
'the library NODE_LOCK), with the type a Peek or Poke reads or writes in TypeCode (a lock's LOCK_ENTER or
'LOCK_LEAVE); 0 when it means none of them. Whether the program has a name
'of its own like that, which wins, is checked apart (IsBuiltIn).
Private Function MemoryKind(Unit As SourceUnit, ByVal Token As Long, ByRef TypeCode As Long) As Long
  Dim Name As String

  TypeCode = TYPE_NONE
  Name = TokenFolded(Unit, Token)
  If (Name = "varptr") Then
    MemoryKind = NODE_VARPTR
    Exit Function
  End If
  If (Name = "strptr") Then
    MemoryKind = NODE_STRPTR
    Exit Function
  End If
  'The library's locks (T43): names only the library's own units have; a program's are its own.
  If ((Name = "lockenter") Or (Name = "lockleave")) Then
    If (Unit.FirstLibrary <> 0) Then
      If (Unit.Index >= Unit.FirstLibrary) Then
        MemoryKind = NODE_LOCK
        If (Name = "lockenter") Then TypeCode = LOCK_ENTER Else TypeCode = LOCK_LEAVE
      End If
    End If
    Exit Function
  End If
  Select Case Mid$(Name, 5)
    Case "byte"
      TypeCode = TYPE_BYTE
    Case "integer"
      TypeCode = TYPE_INTEGER
    Case "long"
      TypeCode = TYPE_LONG
    Case "longlong"
      TypeCode = TYPE_LONGLONG
    Case "longptr"
      TypeCode = TYPE_LONGPTR
    Case Else
      Exit Function
  End Select
  Select Case Left$(Name, 4)
    Case "peek"
      MemoryKind = NODE_PEEK
    Case "poke"
      MemoryKind = NODE_POKE
    Case Else
      TypeCode = TYPE_NONE
  End Select
End Function

'Checks a call of VarPtr, StrPtr, a Peek or a Poke (Kind, from MemoryKind) and turns it into that node kind:
'VarPtr, StrPtr and Peek give a value, Poke is a statement; the number of arguments; VarPtr's argument is a
'variable (or a member), StrPtr's a String one, whose address is passed; the others' are values, never a record. As
'a call's argument, VarPtr and StrPtr of a value give the address of a copy that lives until the call returns
'(CheckTemporaryAddress; 0.0.285, T45 items 5 and 15). The arguments' expressions are checked already (what they
'give in Kinds). Returns False after recording an error.
Private Function CheckMemoryCall(Unit As SourceUnit, ByVal CallNode As Long, ByVal Kind As Long, ByVal TypeCode As Long, Kinds() As Long) As Boolean
  Dim Token As Long
  Dim Wanted As Long
  Dim Given As Long
  Dim Argument As Long
  Dim Top As Long

  Token = Unit.Nodes(CallNode).Token
  If (Kind = NODE_LOCK) Then
    If (Unit.Nodes(CallNode).Flags <> 1) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " gives no value; write it as a statement: " & TokenText(Unit, Token) & " <address>."
      Exit Function
    End If
    Wanted = 1
  ElseIf (Kind = NODE_POKE) Then
    If (Unit.Nodes(CallNode).Flags <> 1) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " writes to memory and gives no value; write it as a statement: " & _
        TokenText(Unit, Token) & " <address>, <value>."
      Exit Function
    End If
    Wanted = 2
  Else
    'VarPtr L and StrPtr S as statements throw the address away, as in VB6 (owner, 2026-12-13: "Allow them, like
    'VB6"); a Peek, UBE's own, is refused (2026-12-09: an obvious mistake).
    If ((Unit.Nodes(CallNode).Flags = 1) And (Kind = NODE_PEEK)) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " gives a value; it cannot be a statement. Use its value, as in X = " & TokenText(Unit, Token) & "(...)."
      Exit Function
    End If
    Wanted = 1
  End If
  Given = CountArguments(Unit, CallNode)
  If (Given <> Wanted) Then
    ReportMemoryArguments Unit, Token, Kind, Given
    Exit Function
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Top = Unit.Nodes(Argument).FirstChild
    If ((Kind = NODE_VARPTR) Or (Kind = NODE_STRPTR)) Then
      If ((Kind = NODE_STRPTR) And (IsNullStringConstant(Unit, Top) Or IsEmptyStringLiteral(Unit, Top))) Then
        'StrPtr(vbNullString) is 0, as in VB6, and StrPtr("") the empty text, which lives as long as the program, so
        'it stands anywhere (T45 item 8, 0.0.287; VB6 gives a copy's address); the argument stays a value, which the
        'emitter reads.
      ElseIf ((AddressKind(Unit, Argument) = ADDRESS_VARIABLE) And ((Kind = NODE_VARPTR) Or (ReferenceType(Unit, Top) = TYPE_STRING))) Then
        Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
      ElseIf IsArgumentTop(Unit, CallNode) Then
        'A value as a call's argument: a copy of its own (whether the call is one of a procedure is checked once
        'the call is: CheckTemporaryCalls).
        If Not CheckTemporaryAddress(Unit, CallNode, Kind, Argument, Kinds) Then Exit Function
      Else
        ReportNoAddress Unit, Kind, Argument, Token
        Exit Function
      End If
    Else
      If IsUnreadVariant(Unit, Top) Then
        'A Variant: the address read as a LongLong, the value as the type written (Null: error 94).
        If (Argument = Unit.Nodes(CallNode).FirstChild) Then Unit.Nodes(Top).Length = TYPE_LONGLONG Else Unit.Nodes(Top).Length = TypeCode
        Unit.Nodes(Top).Numeric = NumericOfType(Unit.Nodes(Top).Length)
      End If
      If (ValueType(Unit, Top) = TYPE_RECORD) Then
        If (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
          ReportRecordValue Unit, FirstToken(Unit, Unit.Nodes(Top).FirstChild), ReferenceRecord(Unit, Top)
        Else
          ReportRecordValue Unit, FirstToken(Unit, Top), ReferenceRecord(Unit, Top)
        End If
        Exit Function
      End If
      If IsStringNode(Unit, Top) Then
        'Text is read as a number where it stands, as for any number argument (0.0.282; refused until then): the
        'address as a LongLong, Poke's value as the type it writes ("300" for PokeByte is error 6).
        If ((Argument = Unit.Nodes(CallNode).FirstChild) Or (TypeCode = TYPE_LONGPTR)) Then
          If Not MarkTextRead(Unit, Top, TYPE_LONGLONG) Then Exit Function
        Else
          If Not MarkTextRead(Unit, Top, TypeCode) Then Exit Function
        End If
      End If
      If (Argument = Unit.Nodes(CallNode).FirstChild) Then Unit.Nodes(Argument).Flags = ARGUMENT_ADDRESS
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  Unit.Nodes(CallNode).Kind = Kind
  'Link stays 0: the node refers to no declaration (ReferenceType).
  Unit.Nodes(CallNode).Link = 0
  Unit.Nodes(CallNode).Extra = TypeCode
  CheckMemoryCall = True
End Function

'Checks an Asm block (T40; LANGUAGE.md), the NODE_CALL that ParseAsm made at Asm, its names (its arguments) checked
'already, and turns it into a NODE_ASM: each name is a variable, whose place the instruction uses (its argument
'gets ARGUMENT_BY_REFERENCE), or a constant of a whole number, whose value it uses; a whole array, a procedure or
'a field of another object is none. A variable in [ ] is added there with + ([R + 8]), once in a [ ] at most. A
'register or a word of the assembler (IsAsmReserved) is no name in Asm, so the procedure may not see a variable or
'constant of that name (it would silently not be used). Returns False after recording an error.
Private Function CheckAsm(Unit As SourceUnit, Scope As NameScope, ByVal CallNode As Long) As Boolean
  Dim Argument As Long
  Dim Top As Long
  Dim Found As Long
  Dim Token As Long
  Dim First As Long
  Dim Line As Long
  Dim Opening As Long
  Dim Closing As Long
  Dim Taken As String
  Dim Key As String
  Dim What As String

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Top = Unit.Nodes(Argument).FirstChild
    First = Unit.Nodes(Argument).Token
    Found = 0
    If (Unit.Nodes(Top).Kind = NODE_NAME) Then
      If (Unit.Nodes(Top).Holder = 0) Then Found = Unit.Nodes(Top).Link
    End If
    If (Found <> 0) Then
      Select Case Unit.Nodes(Found).Kind
        Case NODE_DIM, NODE_CONST
        Case Else
          Found = 0
      End Select
    End If
    If (Found = 0) Then
      SetErrorAt Unit, First, "In Asm, " & TokenText(Unit, Unit.Nodes(Top).Token) & " must be a variable or a constant: an instruction uses a variable's place or a constant's value."
      Exit Function
    End If
    If (Unit.Nodes(Found).Kind = NODE_CONST) Then
      Select Case Unit.Nodes(Found).Flags
        Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_LONGPTR, TYPE_BOOLEAN, TYPE_LONG128
        Case Else
          What = TypeTitle(Unit.Nodes(Found).Flags, True)
          If (Len(What) = 0) Then What = "no whole number"
          SetErrorAt Unit, First, "In Asm, a constant stands for its value, which must be a whole number; " & TokenText(Unit, Unit.Nodes(Top).Token) & " is " & What & "."
          Exit Function
      End Select
    Else
      If ((Unit.Nodes(Top).Member = 0) And (Unit.Nodes(Found).Bounds <> 0)) Then
        SetErrorAt Unit, First, "In Asm, " & TokenText(Unit, Unit.Nodes(Top).Token) & " is a whole array, which has no single place; take the address of an element " & _
          "with VarPtr before the block."
        Exit Function
      End If
      If (Unit.Nodes(Top).Member <> 0) Then
        If (Unit.Nodes(Unit.Nodes(Top).Member).Bounds <> 0) Then
          SetErrorAt Unit, First, "In Asm, " & TokenText(Unit, Unit.Nodes(Top).Token) & " is a whole array, which has no single place; take the address of an element " & _
            "with VarPtr before the block."
          Exit Function
        End If
      End If
      'In [ ]: added with +, and alone there.
      Line = AsmLineOf(Unit, First)
      Opening = AsmBracketOpen(Unit, Line, TokenSourceStart(Unit, First))
      If (Opening >= 0) Then
        Closing = AsmBracketClose(Unit, Line, Opening)
        Key = "|" & CStr(Opening) & "|"
        If ((InStr(Taken, Key) > 0) Or Not IsAsmAddedInBrackets(Unit, Opening, Closing, TokenSourceStart(Unit, First), TokenSourceEnd(Unit, Unit.Nodes(Top).Token))) Then
          SetErrorAt Unit, First, "In Asm, a variable stands in [ ] once at most, added with +: [R + 8] and [R + rax*4] are R's place moved by that much."
          Exit Function
        End If
        Taken = Taken & Key
      End If
      Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  'The registers and words of the assembler in the block: no variable or constant of the name.
  Token = AsmBodyStart(Unit, Unit.Nodes(CallNode).Token)
  Do While Not (TokenIs(Unit, Token, "end") And (Unit.Tokens(Token - 1).Kind = TOKEN_END_OF_LINE))
    If (Unit.Tokens(Token).Kind = TOKEN_NAME) Then
      If Not (SymbolIs(Unit, (Token - 1), ".") Or SymbolIs(Unit, (Token + 1), ".")) Then
        If IsAsmReserved(TokenFolded(Unit, Token)) Then
          If (FindVariable(Unit, Scope, Token) <> 0) Then
            If IsAsmRegister(TokenFolded(Unit, Token)) Then What = "a register" Else What = "a word of the assembler"
            SetErrorAt Unit, Token, "In Asm, " & TokenText(Unit, Token) & " is " & What & ", so the variable or constant " & TokenText(Unit, Token) & _
              " cannot be named there; give it another name."
            Exit Function
          End If
          If HasError(Unit) Then Exit Function
        End If
      End If
    End If
    Token = (Token + 1)
  Loop
  Unit.Nodes(CallNode).Kind = NODE_ASM
  'Link stays 0: the node refers to no declaration (ReferenceType).
  Unit.Nodes(CallNode).Link = 0
  CheckAsm = True
End Function

'Tells whether an expression node is "", a String in quotes without characters, or a constant that is "" (Const K =
'""; StrPtr of either is the empty text, which lasts as long as the program).
Private Function IsEmptyStringLiteral(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_STRING) Then
    IsEmptyStringLiteral = (Unit.Tokens(Unit.Nodes(Node).Token).Length = 2)
  ElseIf (Unit.Nodes(Node).Kind = NODE_NAME) Then
    If (Unit.Nodes(Node).Link = 0) Then Exit Function
    If (Unit.Nodes(Unit.Nodes(Node).Link).Kind <> NODE_CONST) Then Exit Function
    If (Unit.Nodes(Unit.Nodes(Node).Link).Flags <> TYPE_STRING) Then Exit Function
    IsEmptyStringLiteral = ((Unit.Nodes(Unit.Nodes(Node).Link).Value = "$") And (Unit.Nodes(Unit.Nodes(Node).Link).Length = 0))
  End If
End Function

'Tells whether an expression node is the built-in constant vbNullString alone, or a constant made from it alone
'(a name found as one; its NODE_CONST's Length is 1).
Private Function IsNullStringConstant(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_NAME) Then Exit Function
  If (Unit.Nodes(Node).Link = 0) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(Node).Link).Kind <> NODE_CONST) Then Exit Function
  IsNullStringConstant = (Unit.Nodes(Unit.Nodes(Node).Link).Length = 1)
End Function

'Returns what VarPtr's or StrPtr's argument (its NODE_ARGUMENT) is: ADDRESS_VARIABLE for a variable, an
'element or a member of one, written alone (it has an address of its own); ADDRESS_CONSTANT for a constant;
'0 for any other value (a number, a String in quotes, an expression, a Function's result, a name in
'parentheses).
Private Function AddressKind(Unit As SourceUnit, ByVal Argument As Long) As Long
  Dim Top As Long
  Dim Found As Long

  Top = Unit.Nodes(Argument).FirstChild
  If IsElement(Unit, Top) Then
    'An array's element, or a member of one.
    If (FirstToken(Unit, ElementOf(Unit, Top)) = Unit.Nodes(Argument).Token) Then AddressKind = ADDRESS_VARIABLE
  ElseIf (Unit.Nodes(Top).Kind = NODE_NAME) Then
    If (FirstToken(Unit, Top) = Unit.Nodes(Argument).Token) Then
      Found = Unit.Nodes(Top).Link
      If (Found <> 0) Then
        If (Unit.Nodes(Found).Kind = NODE_DIM) Then AddressKind = ADDRESS_VARIABLE
        If (Unit.Nodes(Found).Kind = NODE_CONST) Then AddressKind = ADDRESS_CONSTANT
      End If
    End If
  End If
End Function

'Tells whether a node is the whole expression of an argument (the NODE_ARGUMENT made right after it has it as
'its only child), so it may be a call's argument.
Private Function IsArgumentTop(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node >= Unit.NodeCount) Then Exit Function
  If (Unit.Nodes(Node + 1).Kind <> NODE_ARGUMENT) Then Exit Function
  IsArgumentTop = (Unit.Nodes(Node + 1).FirstChild = Node)
End Function

'Checks VarPtr or StrPtr (Node, a NODE_CALL that becomes Kind) of a value that is no variable (Argument: its
'NODE_ARGUMENT, checked, what it gives in Kinds) as a call's argument, and marks it ARGUMENT_TEMPORARY: the value is
'worked out into a copy of its own, which lives until the call returns (freed after it, also when it fails:
'EmitStringArgumentsDone). The copy's type goes into Node's Offset: VarPtr's is the value's own (a String; a
'Variant's or record's, copied; a number's or Boolean's VB6 type, VariantKindOf: 5 an Integer, L + 1 a Long);
'StrPtr's is a String: a Variant read as text, a number or Boolean made text as a store makes it. VB6 does the
'same (measured 2026-12-20). An object is not supported yet. Agent's verdict, reviewed (T45 items 5 and 15;
'0.0.285). Returns False after recording an error.
Private Function CheckTemporaryAddress(Unit As SourceUnit, ByVal Node As Long, ByVal Kind As Long, ByVal Argument As Long, Kinds() As Long) As Boolean
  Dim Top As Long
  Dim Name As String

  Top = Unit.Nodes(Argument).FirstChild
  Name = TokenText(Unit, Unit.Nodes(Node).Token)
  If (Kinds(Top) = VALUE_OBJECT) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, Name & " of an object that is no variable is not supported yet; store it in a variable first."
    Exit Function
  End If
  If (Kind = NODE_STRPTR) Then
    If (Kinds(Top) = VALUE_STRING) Then
      'A String of its own (a copy unless it is new).
    ElseIf IsUnreadVariant(Unit, Top) Then
      'A Variant read as a String, a new one.
      Unit.Nodes(Top).Length = TYPE_STRING
    ElseIf (ValueType(Unit, Top) = TYPE_RECORD) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, Name & " needs a String: this is a record, which has no text."
      Exit Function
    ElseIf Not MarkArgumentToString(Unit, Argument, Top, Kinds(Top)) Then
      Exit Function
    End If
    Unit.Nodes(Node).Offset = TYPE_STRING
  ElseIf (Kinds(Top) = VALUE_STRING) Then
    Unit.Nodes(Node).Offset = TYPE_STRING
  ElseIf (IsUnreadVariant(Unit, Top) Or (ValueType(Unit, Top) = TYPE_RECORD)) Then
    'A Variant or a record: copied whole (its place is not read as a value).
    If (VariantReadType(Unit, Top) = READ_VARIANT_PENDING) Then Unit.Nodes(Top).Length = 0
    If (ReferenceRecord(Unit, Top) = 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Token, Name & " of this value is not supported yet; store it in a variable first."
      Exit Function
    End If
    Unit.Nodes(Node).Offset = TYPE_RECORD
  Else
    Unit.Nodes(Node).Offset = TemporaryNumberType(Unit, Top)
    'A Single, Double, Date, Currency or Long128 is wanted as one (EmitTemporaryAddress stores it as it is).
    If (IsFloatType(Unit.Nodes(Node).Offset) Or (Unit.Nodes(Node).Offset = TYPE_CURRENCY) Or (Unit.Nodes(Node).Offset = TYPE_LONG128)) Then
      Unit.Nodes(Top).Wanted = Unit.Nodes(Node).Offset
    End If
  End If
  Unit.Nodes(Argument).Flags = ARGUMENT_TEMPORARY
  CheckTemporaryAddress = True
End Function

'Returns the type of the copy VarPtr makes of a number or Boolean (Top, checked): a Single, Double, Currency, Date or
'Long128 its own; a whole number or Boolean the type VB6 gives it in a Variant (VariantKindOf; a LongLong beyond).
Private Function TemporaryNumberType(Unit As SourceUnit, ByVal Top As Long) As Long
  Select Case Unit.Nodes(Top).Numeric
    Case TYPE_SINGLE, TYPE_DOUBLE, TYPE_CURRENCY, TYPE_DATE, TYPE_LONG128
      TemporaryNumberType = Unit.Nodes(Top).Numeric
      Exit Function
  End Select
  Select Case VariantKindOf(Unit, ExpressionFirst(Unit, Top), Top)
    Case VARIANT_BOOLEAN
      TemporaryNumberType = TYPE_BOOLEAN
    Case VARIANT_BYTE
      TemporaryNumberType = TYPE_BYTE
    Case VARIANT_INTEGER
      TemporaryNumberType = TYPE_INTEGER
    Case VARIANT_LONG
      TemporaryNumberType = TYPE_LONG
    Case Else
      TemporaryNumberType = TYPE_LONGLONG
  End Select
End Function

'Checks, once an expression (First to Top) is checked, that each VarPtr and StrPtr of a value (ARGUMENT_TEMPORARY)
'is an argument of a call of a procedure (the program's, a Declare's, the library's, an object's), whose call
'keeps its copy until it returns; anywhere else (a string function, an index, a Peek) it is refused
'(ReportNoAddress). A String parameter takes it too, but as text: the address of a copy gone once the call returns,
'refused as well (Console.WriteLine VarPtr(A); agent's verdict, T45 items 5 and 15). Returns False after recording
'an error.
Private Function CheckTemporaryCalls(Unit As SourceUnit, ByVal First As Long, ByVal Top As Long) As Boolean
  Dim Node As Long
  Dim Holder As Long
  Dim Child As Long
  Dim IsCall As Boolean
  Dim Parameter As Long

  For Node = First To Top
    If ((Unit.Nodes(Node).Kind = NODE_VARPTR) Or (Unit.Nodes(Node).Kind = NODE_STRPTR)) Then
      If (Unit.Nodes(Unit.Nodes(Node).FirstChild).Flags = ARGUMENT_TEMPORARY) Then
        'The node whose argument it is (Node + 1, its NODE_ARGUMENT).
        IsCall = False
        For Holder = (Node + 2) To Top
          Child = Unit.Nodes(Holder).FirstChild
          Do While ((Child <> 0) And (Child < Holder))
            If (Child = (Node + 1)) Then Exit Do
            Child = Unit.Nodes(Child).NextSibling
          Loop
          If (Child = (Node + 1)) Then
            If (Unit.Nodes(Holder).Kind = NODE_CALL) Then
              If (Unit.Nodes(Holder).Link <> 0) Then IsCall = IsProcedure(Unit, Unit.Nodes(Holder).Link)
            End If
            Exit For
          End If
        Next Holder
        If Not IsCall Then
          ReportNoAddress Unit, Unit.Nodes(Node).Kind, Unit.Nodes(Node).FirstChild, Unit.Nodes(Node).Token
          Exit Function
        End If
        Parameter = Unit.Nodes(Node + 1).Link
        If (Parameter <> 0) Then
          If (IsParameter(Unit, Parameter) And (Unit.Nodes(Parameter).Bounds = 0) And (Unit.Nodes(Parameter).Flags = TYPE_STRING)) Then
            ReportNoAddress Unit, Unit.Nodes(Node).Kind, Unit.Nodes(Node).FirstChild, Unit.Nodes(Node).Token, Parameter
            Exit Function
          End If
        End If
      End If
    End If
  Next Node
  CheckTemporaryCalls = True
End Function

'Records that VarPtr or StrPtr (Kind; its name is CallToken) was given a value where no copy of it can live
'(Argument: its NODE_ARGUMENT): only as a call's argument does it get one, until the call returns; elsewhere the
'copy would be gone before the address is used. VB6 compiles these and gives that address, of freed memory; UBE
'refuses them on purpose (agent's verdict, reviewed; T45 items 5 and 15). TextParameter: the String parameter it was
'given to, whose text of the address would outlive the copy, or 0.
Private Sub ReportNoAddress(Unit As SourceUnit, ByVal Kind As Long, ByVal Argument As Long, ByVal CallToken As Long, Optional ByVal TextParameter As Long = 0)
  Dim Top As Long
  Dim Name As String
  Dim What As String
  Dim Title As String

  Top = Unit.Nodes(Argument).FirstChild
  Name = TokenText(Unit, CallToken)
  If (AddressKind(Unit, Argument) = ADDRESS_CONSTANT) Then
    What = TokenText(Unit, Unit.Nodes(Top).Token) & " is a constant, which has no address of its own"
  ElseIf ((Kind = NODE_STRPTR) And (AddressKind(Unit, Argument) = ADDRESS_VARIABLE)) Then
    If (ReferenceType(Unit, Top) <> TYPE_RECORD) Then
      Title = TypeTitle(ReferenceType(Unit, Top), True)
    ElseIf IsVariantRecord(Unit, ReferenceRecord(Unit, Top)) Then
      Title = "a Variant"
    Else
      'A record has no text at all, wherever it stands (the same message as in a call's argument: CheckTemporaryAddress).
      SetErrorAt Unit, Unit.Nodes(Argument).Token, Name & " needs a String: this is a record, which has no text."
      Exit Sub
    End If
    What = "this is " & Title & ", whose characters would be a new String"
  ElseIf (Kind = NODE_STRPTR) Then
    What = "a value (a String in quotes, an expression, a Function's result, a name in parentheses) has no characters of its own that stay"
  Else
    What = "a value (a number, a String in quotes, an expression, a Function's result, a name in parentheses) has no address of its own"
  End If
  If (Kind = NODE_STRPTR) Then
    Title = Name & " needs a String variable"
  Else
    Title = Name & " needs a variable (or a member of a record)"
  End If
  If (TextParameter <> 0) Then
    SetErrorAt Unit, Unit.Nodes(Argument).Token, Title & ": " & What & "; given to " & TokenText(Unit, Unit.Nodes(TextParameter).Token) & _
      ", a String parameter, the address would become text, the address of a copy that is gone once the call returns (VB6 gives it " & _
      "anyway). A parameter of a number, a Variant or As Any takes it. Store the value in a variable first."
    Exit Sub
  End If
  SetErrorAt Unit, Unit.Nodes(Argument).Token, Title & ": " & What & "; only as an argument of a call of a procedure (the program's, a " & _
    "Declare's, the library's or an object's) does " & Name & " give the address of a copy, which lives until the call returns. Here the copy would be " & _
    "gone before the address is used (VB6 gives that address anyway, of memory already freed). Store the value in a variable first."
End Sub


'Records that VarPtr, a Peek or a Poke (Kind, from MemoryKind) was given another number of arguments (VB6:
'Argument not optional, or Wrong number of arguments).
Private Sub ReportMemoryArguments(Unit As SourceUnit, ByVal Token As Long, ByVal Kind As Long, ByVal Given As Long)
  Dim Needed As String

  Select Case Kind
    Case NODE_VARPTR
      Needed = " takes 1 argument: the variable whose address it gives, as in VarPtr(X)"
    Case NODE_STRPTR
      Needed = " takes 1 argument: the String variable whose characters' address it gives, as in StrPtr(S)"
    Case NODE_PEEK
      Needed = " takes 1 argument: the address it reads, as in " & TokenText(Unit, Token) & "(VarPtr(X))"
    Case NODE_LOCK
      Needed = " takes 1 argument: the address of the lock, as in " & TokenText(Unit, Token) & " VarPtr(L)"
    Case Else
      Needed = " takes 2 arguments: the address and the value it writes there, as in " & TokenText(Unit, Token) & " VarPtr(X), 5"
  End Select
  If (Given = 1) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & Needed & "; 1 is given here."
  Else
    SetErrorAt Unit, Token, TokenText(Unit, Token) & Needed & "; " & CStr(Given) & " are given here."
  End If
End Sub

'Returns the procedure of a name, or 0 after recording that there is none (or that it is Private in another
'module, or ambiguous).
Private Function FindProcedure(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  FindProcedure = LookUpProcedure(Unit, Scope, Token)
  If (FindProcedure = 0) Then
    If ReportHidden(Unit, Scope, Token) Then
      'Recorded.
    ElseIf IsVB6LibraryName(FoldName(TokenText(Unit, Token))) And Not IsUnknownInBrackets(Unit, Token) Then
      SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is part of VB6 but not supported by UBE yet."
    Else
      SetErrorAt Unit, Token, "There is no Sub or Function called """ & TokenText(Unit, Token) & """."
    End If
  End If
End Function

'Checks the counter of a For loop: a declared variable of a number type (a whole number, Single or Double);
'links the loop to its Dim.
Private Function CheckCounter(Unit As SourceUnit, Scope As NameScope, ByVal LoopNode As Long) As Boolean
  Dim Counter As Long
  Dim Member As Long
  Dim Offset As Long
  Dim BaseEnd As Long
  Dim BaseKind As Long

  Counter = Unit.Nodes(LoopNode).Extra
  If (Unit.Nodes(LoopNode).Qualifier <> 0) Then
    'A member of an object (For GH.M = 1 To 2, For GH.K.M = ...; VB6, measured 2026-12-21: Variable required - can't
    'assign to this expression).
    Call FindChainBase(Unit, Scope, Unit.Nodes(LoopNode).Qualifier, Counter, BaseEnd, BaseKind)
    If ((BaseEnd <> 0) And (BaseEnd < Counter)) Then
      SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is reached through an object; the counter of a For is a variable (VB6: Variable required - " & _
        "can't assign to this expression)."
      Exit Function
    End If
    If HasError(Unit) Then Exit Function
    If (FindPath(Unit, Scope, Unit.Nodes(LoopNode).Qualifier, Counter, Member, Offset) = 0) Then Exit Function
    If (Member <> 0) Then
      SetErrorAt Unit, Counter, "A member of a record as the counter of a For is not supported yet."
      Exit Function
    End If
    Unit.Nodes(LoopNode).Link = FindQualifiedVariable(Unit, Scope, Unit.Nodes(LoopNode).Qualifier, Counter)
  Else
    Unit.Nodes(LoopNode).Link = FindVariable(Unit, Scope, Counter)
    If HasError(Unit) Then Exit Function
    If (Unit.Nodes(LoopNode).Link = 0) Then Unit.Nodes(LoopNode).Link = FindBuiltInConstant(Unit, Scope, Counter)
    If HasError(Unit) Then Exit Function
    If (Unit.Nodes(LoopNode).Link = 0) Then Unit.Nodes(LoopNode).Link = FindName(Unit, Scope, Counter)
  End If
  If (Unit.Nodes(LoopNode).Link = 0) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(LoopNode).Link).Kind = NODE_CONST) Then
    SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is a constant; it cannot be the counter of a For (VB6: Variable required)."
    Exit Function
  End If
  If (Unit.Nodes(LoopNode).Link = Unit.Nodes(Scope.Procedure).Link) Then
    SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is the value of this Function; it cannot be the counter of a For. Count in a variable instead."
    Exit Function
  End If
  If (Unit.Nodes(Unit.Nodes(LoopNode).Link).Bounds <> 0) Then
    SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is an array; only a variable of a number type can be the counter of a For."
    Exit Function
  End If
  If (Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags = TYPE_RECORD) Then
    SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is a record; only a variable of a number type can be the counter of a For."
    Exit Function
  End If
  If (Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags = TYPE_BOOLEAN) Then
    SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is a Boolean; only a variable of a number type can be the counter of a For (VB6: Type mismatch)."
    Exit Function
  End If
  If (Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags = TYPE_STRING) Then
    SetErrorAt Unit, Counter, TokenText(Unit, Counter) & " is a String; only a variable of a number type can be the counter of a For."
    Exit Function
  End If
  CheckCounter = True
End Function

'Checks that a variable, parameter, constant, Enum member or Enum (Node; Procedure: the procedure it is in, 0
'for one of the module) does not have the name of a function: one of the language's (IsLanguageFunction) or a
'Sub or Function this module can call, its own or another module's or the library's. Only a function may have
'a function's name (owner, 2026-12-16: "I don't want variables or constants or others to use the same name as
'a function. That will get messy and confusing very quickly."; for every function anywhere). A Function's own
'value is its name. A Declare's parameters are not held to it, and a Type may have a function's name (owner,
'the same day): neither stands where a value does. Returns False after recording an error.
Private Function CheckFunctionName(Unit As SourceUnit, Scope As NameScope, ByVal Procedure As Long, ByVal Node As Long) As Boolean
  Dim Token As Long
  Dim Folded As String
  Dim Found As Long
  Dim Kind As String
  Dim Where As String

  CheckFunctionName = True
  If (Unit.Nodes(Node).Kind = NODE_TYPE) Then Exit Function
  If (Procedure <> 0) Then
    If (Node = Unit.Nodes(Procedure).Link) Then Exit Function
    If (Unit.Nodes(Procedure).LastChild <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) Then Exit Function
    End If
  End If
  CheckFunctionName = False
  Select Case Unit.Nodes(Node).Kind
    Case NODE_ENUM
      Token = Unit.Nodes(Node).Extra
      Kind = "an Enum"
    Case NODE_CONST
      Token = Unit.Nodes(Node).Token
      If (Unit.Nodes(Node).Record <> 0) Then Kind = "a member of an Enum" Else Kind = "a constant"
    Case Else
      Token = Unit.Nodes(Node).Token
      If IsParameter(Unit, Node) Then Kind = "a parameter" Else Kind = "a variable"
  End Select
  Folded = TokenFolded(Unit, Token)
  If IsLanguageFunction(Folded) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is the name of one of the language's functions; " & Kind & _
      " cannot have a function's name (only a Sub or Function of the program's own can). Give it another name."
    Exit Function
  End If
  Found = LookUp(Scope.Procedures, Folded)
  If (Found <> 0) Then
    Where = " on line " & CStr(Unit.Tokens(Unit.Nodes(Found).Token).Line)
  Else
    Found = LookUp(Scope.Foreign, Folded)
    If (Found <> 0) Then
      If IsProcedure(Unit, Found) Then Where = " in " & ModuleOf(Unit, Found) Else Found = 0
    End If
  End If
  If (Found <> 0) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is the name of the " & ProcedureKind(Unit, Found) & Where & "; " & Kind & _
      " cannot have a function's name. Give it another name."
    Exit Function
  End If
  CheckFunctionName = True
End Function

'Checks one variable of a Dim, the value of a Function, or a constant: its name is new in Names and its type
'is known; then adds it to Names. Procedure is the procedure it is in (0 for one of the module).
Private Function CheckDim(Unit As SourceUnit, Names As NameTable, ByVal Procedure As Long, ByVal Node As Long) As Boolean
  Dim Folded As String
  Dim TypeCode As Long
  Dim Found As Long

  Folded = TokenFolded(Unit, Unit.Nodes(Node).Token)
  If (Procedure <> 0) Then
    If ((Folded = TokenFolded(Unit, Unit.Nodes(Procedure).Extra)) And (Node <> Unit.Nodes(Procedure).Link)) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " is already declared: it is the name of this procedure."
      Exit Function
    End If
  End If
  Found = LookUp(Names, Folded)
  If (Found <> 0) Then
    'Two Enums of the module may each have a member of one name; alone it is ambiguous then (VB6, measured
    '2026-12-10; FindVariable). Twice in one Enum it is not allowed.
    If Not IsEnumTwin(Unit, Found, Node) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, """" & TokenText(Unit, Unit.Nodes(Node).Token) & """ is already declared on line " & _
        CStr(Unit.Tokens(Unit.Nodes(Found).Token).Line) & "."
      Exit Function
    End If
  End If
  If (Unit.Nodes(Node).Kind = NODE_CONST) Then
    If Not ResolveConstantType(Unit, Node) Then Exit Function
  ElseIf Not ResolveType(Unit, Node, Unit.Nodes(Node).Extra) Then
    Exit Function
  End If
  AddName Names, Folded, Node
  CheckDim = True
End Function

'Finds the type of a constant (Node: a NODE_CONST) into its Flags, before its value is worked out, which is made that
'type (EvaluateConstant). A constant's type is optional: As and its name follow the constant's name, or a type
'character is right after it (Const F! = 0.5, Const K@ = 1.5; ParseConst refused both). Returns False after
'recording an error.
Private Function ResolveConstantType(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If TokenIs(Unit, (Unit.Nodes(Node).Token + 1), "as") Then
    If Not ResolveType(Unit, Node, (Unit.Nodes(Node).Token + 2)) Then Exit Function
  ElseIf (TypeCharacterType(Unit, Unit.Nodes(Node).Token) > TYPE_NONE) Then
    Unit.Nodes(Node).Flags = TypeCharacterType(Unit, Unit.Nodes(Node).Token)
  End If
  ResolveConstantType = True
End Function

'Tells whether a module's declaration Node may have the name of the earlier one Found: both are members of
'Enums, of two different ones, and Node's own Enum has no other member of that name above it.
Private Function IsEnumTwin(Unit As SourceUnit, ByVal Found As Long, ByVal Node As Long) As Boolean
  Dim Earlier As Long

  If ((Unit.Nodes(Found).Kind <> NODE_CONST) Or (Unit.Nodes(Node).Kind <> NODE_CONST)) Then Exit Function
  If ((Unit.Nodes(Found).Record = 0) Or (Unit.Nodes(Node).Record = 0)) Then Exit Function
  If (Unit.Nodes(Found).Record = Unit.Nodes(Node).Record) Then Exit Function
  Earlier = Unit.Nodes(Node).Member
  Do While (Earlier <> 0)
    If (TokenFolded(Unit, Unit.Nodes(Earlier).Token) = TokenFolded(Unit, Unit.Nodes(Node).Token)) Then Exit Function
    Earlier = Unit.Nodes(Earlier).Member
  Loop
  IsEnumTwin = True
End Function

'Finds the array of a ReDim or Erase (Node: its Token is the name, Qualifier the first token before it: a
'module's or a record's name, or a With's hidden name): returns its Dim (a Type's member for an array in a record) and
'sets the node's Link to the variable (or With place), Member and Offset as for a name (ArrayOf), or returns 0
'after recording an error. A ReDim of a name that no variable has there declares a new local array, as in VB6
'(DeclareReDimArray). An array in a record that an element
'gives (Index: the reference's top, X(2).Arr) is checked as a value is, from the node after Node, the whole array
'allowed there; Member is then its Dim, Link 0.
Private Function FindArrayStatement(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Statement As String) As Long
  Dim Token As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Held As Long
  Dim Ok As Boolean
  Dim BaseEnd As Long
  Dim BaseKind As Long
  Dim ClassNode As Long
  Dim HolderKind As Long

  Token = Unit.Nodes(Node).Token
  Held = Unit.Nodes(Node).Index
  If (Held <> 0) Then
    Scope.ArrayValue = Held
    Ok = CheckExpression(Unit, Scope, (Node + 1), Held)
    Scope.ArrayValue = 0
    If Not Ok Then Exit Function
    If (Unit.Nodes(Held).Kind = NODE_MEMBER) Then
      If (Unit.Nodes(Held).Holder = 0) Then
        Member = Unit.Nodes(Held).Member
      Else
        'A field of the object an element or a call gives (ReDim A(1).V(2)), as through an object below.
        HolderKind = HeldObjectKind(Unit, Unit.Nodes(Held).Holder)
        If ((Statement = "Erase") And (HolderKind = HELD_BY_CLASS)) Then
          If Not IsErasableCopy(Unit, Unit.Nodes(Held).Member) Then
            SetErrorAt Unit, Token, TokenText(Unit, Token) & " is not an array; " & Statement & " needs the name of an array (VB6: Expected array)."
            Exit Function
          End If
        End If
        If IsArrayCopyStatement(Statement, HolderKind) Then
          Unit.Nodes(Node).Size = ARRAY_COPY
          Exit Function
        End If
        ReportObjectArrayStatement Unit, Token, Statement, HolderKind
        Exit Function
      End If
    ElseIf ((Unit.Nodes(Held).Kind = NODE_CALL) And (Unit.Nodes(Held).Holder <> 0)) Then
      'A member of the object an element or a call gives that became a call of it (CheckHeldMember: a late-bound
      'member, ReDim A(1).V(2) for an array of Variants; a Property Get).
      HolderKind = HeldObjectKind(Unit, Unit.Nodes(Held).Holder)
      If ((Statement = "Erase") And (HolderKind = HELD_BY_CLASS)) Then
        If Not IsErasableCopy(Unit, Unit.Nodes(Unit.Nodes(Held).Link).Link) Then
          SetErrorAt Unit, Token, TokenText(Unit, Token) & " is not an array; " & Statement & " needs the name of an array (VB6: Expected array)."
          Exit Function
        End If
      End If
      If IsArrayCopyStatement(Statement, HolderKind) Then
        Unit.Nodes(Node).Size = ARRAY_COPY
        Exit Function
      End If
      ReportObjectArrayStatement Unit, Token, Statement, HolderKind
      Exit Function
    End If
    If (Member = 0) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is not an array; " & Statement & " needs the name of an array (VB6: Expected array)."
      Exit Function
    End If
    Found = Member
  ElseIf (Unit.Nodes(Node).Qualifier <> 0) Then
    'Through an object (ReDim H.V(2), ReDim H.K.VA(2), Erase H.K.VA; also in a With of an object).
    ClassNode = FindChainBase(Unit, Scope, Unit.Nodes(Node).Qualifier, Token, BaseEnd, BaseKind)
    If HasError(Unit) Then Exit Function
    If ((BaseEnd <> 0) And (BaseEnd < Token)) Then
      HolderKind = PathObjectKind(Unit, Scope, Unit.Nodes(Node).Qualifier, Token, ClassNode, BaseEnd, BaseKind)
      If (HolderKind = 0) Then Exit Function
      If ((Statement = "Erase") And (HolderKind = HELD_BY_CLASS)) Then
        'The last name is checked as VB6 does (CheckErasedMember); a late one only when the program runs.
        If Not CheckErasedMember(Unit, ClassNode, Token) Then Exit Function
      End If
      If IsArrayCopyStatement(Statement, HolderKind) Then
        'The member is read as a value when the program runs (ArrayCopyValue).
        Call ArrayCopyValue(Unit, Scope, Node)
        Exit Function
      End If
      ReportObjectArrayStatement Unit, Token, Statement, HolderKind
      Exit Function
    End If
    Found = FindPath(Unit, Scope, Unit.Nodes(Node).Qualifier, Token, Member, Offset)
    If (Found = 0) Then Exit Function
  Else
    Found = FindVariable(Unit, Scope, Token)
    If HasError(Unit) Then Exit Function
    If (Found = 0) Then
      'ReDim of a name no variable has here declares it (DeclareReDimArray).
      If (Unit.Nodes(Node).Kind = NODE_REDIM) Then Found = DeclareReDimArray(Unit, Scope, Node)
      If HasError(Unit) Then Exit Function
      If (Found = 0) Then
        Call FindName(Unit, Scope, Token)
        Exit Function
      End If
    End If
  End If
  If (Held = 0) Then Unit.Nodes(Node).Link = Found
  Unit.Nodes(Node).Member = Member
  Unit.Nodes(Node).Offset = Offset
  If (Member <> 0) Then Found = Member
  If (Unit.Nodes(Found).Kind <> NODE_DIM) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is not an array; " & Statement & " needs the name of an array (VB6: Expected array)."
    Exit Function
  End If
  If (Unit.Nodes(Found).Bounds = 0) Then
    If IsVariantDim(Unit, Found) Then
      'A Variant: ReDim gives it an array of its own (CheckVariantReDim), Erase empties the array it holds (CheckErase).
      FindArrayStatement = Found
      Exit Function
    End If
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is not an array; " & Statement & " needs the name of an array (VB6: Expected array)."
    Exit Function
  End If
  FindArrayStatement = Found
End Function

'Records that a ReDim or Erase (Statement) names an array or Variant (Token) that is reached through an object
'(ReDim H.V(2), ReDim H.K.VA(2), Erase H.K.VA, in a With of an object too; HolderKind: what the object directly
'before Token is, PathObjectKind), where the compiler knows it can never change it (owner's decision, 2026-12-21:
'"Refuse at compile."). VB6, measured 2026-12-21: ReDim through an object As <class> is refused (Method or data member
'not found, for a field and a property alike), through one As Object too (Invalid ReDim: ReDim O.V(2), ReDim H.O.V(2),
'ReDim .V(2) in With O). Erase through an object As <class> of a Variant field, or of a Function or Property Get that
'gives a Variant or an array (CheckErasedMember: VB6 refuses any other member), VB6 compiles; when the program runs it
'reads the member and empties that copy, or raises an error (91 for Nothing, 13 when the member holds no array): the
'object's member never changes. Through an object bound late the compiler cannot know that, so those compile and fail
'when the program runs (IsArrayCopyStatement).
Private Sub ReportObjectArrayStatement(Unit As SourceUnit, ByVal Token As Long, ByVal Statement As String, ByVal HolderKind As Long)
  Dim Name As String

  Name = TokenText(Unit, Token)
  If (Statement = "Erase") Then
    SetErrorAt Unit, Token, "Erase cannot empty " & Name & " through an object: VB6 compiles this, but when the program runs it reads " & Name & _
      " and empties only that copy, so the object's " & Name & " never changes (or it raises an error, when there is no object or " & Name & _
      " holds no array); UBE refuses it as an obvious error. To empty it, let its class Erase the variable that holds it, with no object in front."
  ElseIf (HolderKind = HELD_BY_CLASS) Then
    SetErrorAt Unit, Token, "ReDim cannot reach " & Name & " through an object: only an array of a variable or of a record " & _
      "can be given new bounds this way (VB6: Method or data member not found)."
  Else
    SetErrorAt Unit, Token, "ReDim cannot reach " & Name & " through an object As Object: only an array of a variable or of a record " & _
      "can be given new bounds this way (VB6: Invalid ReDim)."
  End If
End Sub

'Checks the last name (Token) of an Erase through an object As <class> (ClassNode: the class of the object right before
'it; Erase H.V, Erase H.K.VA, Erase Me.V) as VB6 does (measured 2026-12-21): it compiles a Variant field, or a Function
'or Property Get without arguments that gives a Variant or an array (IsErasableCopy); it refuses a name that is no
'Public member (Method or data member not found; a property with only a Let or a Set: Invalid use of property), a Sub
'(Expected Function or variable), one that needs arguments (Argument not optional) and any other field or value (Expected
'array). Returns False after recording such an error.
Private Function CheckErasedMember(Unit As SourceUnit, ByVal ClassNode As Long, ByVal Token As Long) As Boolean
  Dim Found As Long
  Dim Value As Long

  Found = FindClassMember(Unit, ClassNode, Token)
  If (Found = 0) Then
    ReportNoClassMember Unit, ClassNode, Token
    Exit Function
  End If
  If (Unit.Nodes(Found).Kind = NODE_SUB) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Sub; Erase needs the name of an array (VB6: Expected Function or variable)."
    Exit Function
  End If
  If (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then
    If (RequiredCount(Unit, Found) > 0) Then
      ReportArgumentCount Unit, Token, Found, 0
      Exit Function
    End If
    Value = Unit.Nodes(Found).Link
  Else
    Value = Found
  End If
  If Not IsErasableCopy(Unit, Value) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is not an array; Erase needs the name of an array (VB6: Expected array)."
    Exit Function
  End If
  CheckErasedMember = True
End Function

'Tells whether a ReDim or Erase (Statement) of a member of an object (HolderKind: what that object is,
'PathObjectKind) is compiled to fail when the program runs (ARRAY_COPY), because only then is it known what the member
'is (owner's decision, 2026-12-21: "Refuse at compile. Though, there is a gray area: Such instructions can sneak past
'the compiler, so they must also create a runtime-error. And do not ever risk refusing to compile something that would
'work."): through an object bound late, which VB6 compiles too (ReDim VV.V(2), ReDim A(1).V(2) for an array of
'Variants, Erase O.V for O As Object). ReDim through an object As Object or As <class> VB6 refuses when compiling.
Private Function IsArrayCopyStatement(ByVal Statement As String, ByVal HolderKind As Long) As Boolean
  If (HolderKind = HELD_LATE) Then
    IsArrayCopyStatement = True
  ElseIf ((Statement = "Erase") And (HolderKind = HELD_BY_OBJECT)) Then
    IsArrayCopyStatement = True
  End If
End Function

'Makes a ReDim or Erase (Node) that names a member through an object bound late, written with dots (ReDim VV.V(2),
'Erase O.K.VA, Erase .V in With O), read that member as a value when the program runs: its value nodes are added after
'the unit's (ParseReferenceName) and checked as a value; Index is its top, Length its first node, Size ARRAY_COPY (EmitArrayCopy). Returns
'False after recording an error.
Private Function ArrayCopyValue(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim First As Long
  Dim Top As Long
  Dim Ok As Boolean

  First = (Unit.NodeCount + 1)
  Top = ParseReferenceName(Unit, Unit.Nodes(Node).Qualifier, Unit.Nodes(Node).Token)
  Scope.VariantRead = 0
  'Read as the whole reference of the statement, as after an element (FindArrayStatement).
  Scope.ArrayValue = Top
  Ok = CheckExpression(Unit, Scope, First, Top)
  Scope.ArrayValue = 0
  If Not Ok Then Exit Function
  Unit.Nodes(Node).Index = Top
  Unit.Nodes(Node).Length = First
  Unit.Nodes(Node).Size = ARRAY_COPY
  ArrayCopyValue = True
End Function

'Checks the rest of a ReDim or Erase whose member is read when the program runs (Node: Size ARRAY_COPY,
'IsArrayCopyStatement): a ReDim's bounds and type after As as for a Variant's (CheckVariantReDim). Returns False after
'recording an error.
Private Function CheckArrayCopy(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_REDIM) Then
    If Not CheckVariantReDim(Unit, Scope, Node, 0) Then Exit Function
    Unit.Nodes(Node).Size = ARRAY_COPY
  End If
  'What the member's value holds is given back, its Strings by the library's StringFree.
  If Not RequireStrings(Unit, Scope, Unit.Nodes(Node).Token) Then Exit Function
  CheckArrayCopy = True
End Function

'Tells whether VB6 compiles Erase of what a member of an object gives (Value: the Dim of a field, or of a Function's or
'Property Get's value; CheckErasedMember): a Variant or an array.
Private Function IsErasableCopy(Unit As SourceUnit, ByVal Value As Long) As Boolean
  If (Value = 0) Then Exit Function
  If (Unit.Nodes(Value).Kind <> NODE_DIM) Then Exit Function
  IsErasableCopy = ((Unit.Nodes(Value).Bounds <> 0) Or IsVariantDim(Unit, Value))
End Function

'Returns what the object a call or an element gives is (Held: its checked expression; PathObjectKind): a Variant's
'object (A(1) for an array of Variants, F() for a Function As Variant), one As Object, or one As <class>.
Private Function HeldObjectKind(Unit As SourceUnit, ByVal Held As Long) As Long
  If (VariantReadType(Unit, Held) = READ_VARIANT_OBJECT) Then
    HeldObjectKind = HELD_LATE
  ElseIf (ObjectClass(Unit, Held) = 0) Then
    HeldObjectKind = HELD_BY_OBJECT
  Else
    HeldObjectKind = HELD_BY_CLASS
  End If
End Function

'Works out what the object right before the last name (Token) of a reference written with dots is (Qualifier: its
'first token; ClassNode, BaseEnd, BaseKind: its first object, FindChainBase): HELD_BY_CLASS for one declared As
'<class> or Me, HELD_BY_OBJECT for one declared As Object, HELD_LATE for a Variant's object or one that a member of an
'object bound late gives (O.K for O As Object: VB6 takes what a late-bound member gives as a Variant); ClassNode is then
'the class of that object (the group of late binding for one bound late). Returns 0 after recording an error: a name
'that is no member of its object's class (VB6: Method or data member not found), one that gives no object (VB6:
'Invalid qualifier).
Private Function PathObjectKind(Unit As SourceUnit, Scope As NameScope, ByVal Qualifier As Long, ByVal Token As Long, ByRef ClassNode As Long, ByVal BaseEnd As Long, ByVal BaseKind As Long) As Long
  Dim Holder As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Part As Long

  If (BaseKind = NODE_ME) Then
    Holder = 0
  ElseIf (BaseKind = NODE_CALL) Then
    'A Function without arguments, maybe after a module's name (Module2.MakeH), as FindChainBase found it.
    If (Qualifier = BaseEnd) Then
      Found = LookUpProcedure(Unit, Scope, BaseEnd)
      If HasError(Unit) Then Exit Function
    ElseIf (LookUp(Scope.Modules, TokenFolded(Unit, Qualifier)) = Unit.Root) Then
      Found = LookUp(Scope.Procedures, TokenFolded(Unit, BaseEnd))
    Else
      Found = LookUp(Scope.Members, TokenFolded(Unit, Qualifier) & "." & TokenFolded(Unit, BaseEnd))
    End If
    If (Found = 0) Then
      SetErrorAt Unit, BaseEnd, "Internal error: the Function " & TokenText(Unit, BaseEnd) & " was not found again (PathObjectKind)."
      Exit Function
    End If
    Holder = Unit.Nodes(Found).Link
  ElseIf (BaseEnd = Qualifier) Then
    'A variable (also a With's hidden one).
    Holder = FindVariable(Unit, Scope, Qualifier)
    If (Holder = 0) Then
      If Not HasError(Unit) Then SetErrorAt Unit, Qualifier, "Internal error: the variable " & TokenText(Unit, Qualifier) & " was not found again (PathObjectKind)."
      Exit Function
    End If
  Else
    'A record's member or another module's variable (R.O, Mod2.GH).
    Found = FindPath(Unit, Scope, Qualifier, BaseEnd, Member, Offset)
    If (Found = 0) Then Exit Function
    If (Member <> 0) Then Holder = Member Else Holder = Found
  End If
  Part = (BaseEnd + 2)
  Do While (Part < Token)
    If IsLateGroup(Unit, ClassNode) Then
      'What a late-bound member gives is a Variant.
      PathObjectKind = HELD_LATE
      Exit Function
    End If
    Found = FindClassMember(Unit, ClassNode, Part)
    If (Found = 0) Then
      ReportNoClassMember Unit, ClassNode, Part
      Exit Function
    End If
    If (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then Holder = Unit.Nodes(Found).Link Else Holder = Found
    ClassNode = MemberClass(Unit, Found)
    If (ClassNode = 0) Then
      SetErrorAt Unit, (Part + 1), TokenText(Unit, Part) & " is no object, so no name can follow it after a dot (VB6: Invalid qualifier)."
      Exit Function
    End If
    Part = (Part + 2)
  Loop
  If (Holder = 0) Then
    PathObjectKind = HELD_BY_CLASS
  ElseIf IsLateVariant(Unit, Holder) Then
    PathObjectKind = HELD_LATE
  ElseIf IsLateGroup(Unit, ClassNode) Then
    PathObjectKind = HELD_BY_OBJECT
  Else
    PathObjectKind = HELD_BY_CLASS
  End If
End Function

'Checks one array of a ReDim (Node: NODE_REDIM): a dynamic array, the type after As its own, every bound a whole
'number (worked out when the program runs). Sets Link to the array's Dim. Returns False after recording an
'error.
Private Function CheckReDim(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Found As Long
  Dim Bound As Long
  Dim TypeCode As Long
  Dim Same As Boolean
  Dim Token As Long

  Token = Unit.Nodes(Node).Token
  Found = FindArrayStatement(Unit, Scope, Node, "ReDim")
  If (Unit.Nodes(Node).Size = ARRAY_COPY) Then
    'A member through an object bound late: it fails when the program runs (IsArrayCopyStatement).
    If HasError(Unit) Then Exit Function
    CheckReDim = CheckArrayCopy(Unit, Scope, Node)
    Exit Function
  End If
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Bounds = 0) Then
    CheckReDim = CheckVariantReDim(Unit, Scope, Node, Found)
    Exit Function
  End If
  If IsParamArray(Unit, Found) Then
    ReportParamArrayChanged Unit, Token
    Exit Function
  End If
  If (Unit.Nodes(Found).Bounds <> DYNAMIC_BOUNDS) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " has fixed bounds; only a dynamic array (Dim " & TokenText(Unit, Token) & "() As ...) " & _
      "can be given new ones (VB6: Array already dimensioned)."
    Exit Function
  End If
  If IsReDimDeclared(Unit, Found) Then
    'The ReDim that declared it fixed its number of dimensions (VB6, measured 2026-12-18; after Dim A() any
    'number may follow).
    If (DimensionCount(Unit, Node) <> DimensionCount(Unit, Unit.Nodes(Found).Holder)) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " was declared by its ReDim on line " & CStr(Unit.Tokens(Unit.Nodes(Unit.Nodes(Found).Holder).Token).Line) & _
        " with " & DimensionsText(Unit, Unit.Nodes(Found).Holder) & "; another ReDim cannot change that. Declare it with Dim " & TokenText(Unit, Token) & _
        "() to change its dimensions (VB6: Wrong number of dimensions)."
      Exit Function
    End If
  End If
  If (Unit.Nodes(Node).Extra <> 0) Then
    TypeCode = TypeFromName(TokenFolded(Unit, Unit.Nodes(Node).Extra))
    If (TypeCode = TYPE_NONE) Then
      'An Enum's name is a Long (VB6 refuses ReDim As Long of an array As the Enum and the other way round;
      'UBE takes both, as the elements are the same).
      If (FindEnum(Unit, Scope, Unit.Nodes(Node).Extra) <> 0) Then TypeCode = TYPE_LONG
      If HasError(Unit) Then Exit Function
    End If
    If (TypeCode = TYPE_NONE) Then
      'A record's Type, or an object's class (or Object), named as the array's.
      Same = (((Unit.Nodes(Found).Flags = TYPE_RECORD) Or (Unit.Nodes(Found).Flags = TYPE_OBJECT)) And _
        (TokenFolded(Unit, Unit.Nodes(Node).Extra) = TokenFolded(Unit, Unit.Nodes(Found).Extra)))
    Else
      Same = (TypeCode = Unit.Nodes(Found).Flags)
    End If
    If Not Same Then
      SetErrorAt Unit, Unit.Nodes(Node).Extra, "ReDim cannot change the type of " & TokenText(Unit, Token) & "'s elements: it is an array of " & _
        ElementTitle(Unit, Found) & " (VB6: Can't change data types of array elements)."
      Exit Function
    End If
  End If
  If (Unit.Nodes(Node).MadeAtUse <> Unit.Nodes(Found).MadeAtUse) Then
    'As New in ReDim as in the array's declaration, or not at all (VB6, measured 2026-12-12).
    If (Unit.Nodes(Node).MadeAtUse <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Node).Extra, TokenText(Unit, Token) & " was not declared As New, so ReDim cannot make it so (VB6: Can't change data types of array elements)."
      Exit Function
    ElseIf (Unit.Nodes(Node).Extra <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Node).Extra, TokenText(Unit, Token) & " was declared As New; its ReDim says As New too, or leaves As out (VB6: Can't change data types of array elements)."
      Exit Function
    End If
  End If
  Bound = Unit.Nodes(Node).Bounds
  Do While (Bound <> 0)
    If (Unit.Nodes(Bound).Extra <> 0) Then
      'A Variant is read as a whole number (VB6, measured 2026-12-11: "3" 3, 2.5 2, Null error 94), and so is a
      'String (CheckStringUses; 0.0.280, VB6, measured 2026-12-20: ReDim R("4")).
      Scope.VariantRead = TYPE_LONGLONG
      If Not CheckExpression(Unit, Scope, (Bound + 1), Unit.Nodes(Bound).Extra) Then Exit Function
    End If
    Bound = Unit.Nodes(Bound).NextSibling
  Loop
  'Its Strings are given back by the library's StringFree.
  If (Unit.Nodes(Found).Flags = TYPE_STRING) Then
    If Not RequireStrings(Unit, Scope, Token) Then Exit Function
  End If
  CheckReDim = True
End Function

'Checks ReDim of a Variant (Node: NODE_REDIM; Found: the Variant's Dim, a variable or a record's member; VB6,
'measured 2026-12-14): it gives the Variant an array of its own, of the type after As, else of the elements of
'the array it holds, else of Variants (Size = VARIANT_ARRAY plus the VarType after As, or VARIANT_ARRAY alone).
'As New <class> is As <class>: the elements are Nothing (VB6). A Variant in a record an element gives (H(2).V,
'Index: the reference, FindArrayStatement) is ReDimmed where the reference says. Refused: the value of the
'Function the ReDim is in (VB6: Invalid ReDim), As New without a class, a type no Variant's array holds (a
'record's, String * n: VB6 compile errors). The bounds are checked as for an array (CheckReDim). Returns False
'after recording an error.
Private Function CheckVariantReDim(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long, ByVal Found As Long) As Boolean
  Dim Token As Long
  Dim Named As Long
  Dim Bound As Long
  Dim TypeCode As Long
  Dim Wanted As Long

  Token = Unit.Nodes(Node).Token
  If ((Unit.Nodes(Node).Qualifier = 0) And (Unit.Nodes(Node).Index = 0) And IsFunctionValue(Unit, Found)) Then
    SetErrorAt Unit, Token, "ReDim cannot give the value of the Function " & TokenText(Unit, Token) & " an array; ReDim a Variant of its own and give " & _
      TokenText(Unit, Token) & " that Variant (VB6: Invalid ReDim)."
    Exit Function
  End If
  Named = Unit.Nodes(Node).Extra
  If (Named <> 0) Then
    If (Unit.Nodes(Node).MadeAtUse <> 0) Then
      'As New <class>: an array of the class's objects, each Nothing, as As <class> gives (VB6, measured
      'on 2026-12-15: VarType 8201, TypeName of an element "Nothing", W(1).Count = 5 is error 91).
      If (FindClassNode(Unit, Named) = 0) Then
        If HasError(Unit) Then Exit Function
        If ((TypeFromName(TokenFolded(Unit, Named)) <> TYPE_NONE) Or TokenNameIs(Unit, Named, "object") Or TokenNameIs(Unit, Named, "variant") Or _
            (FindEnum(Unit, Scope, Named) <> 0)) Then
          SetErrorAt Unit, Named, "As New needs a class; " & TokenText(Unit, Named) & " is none (VB6: Invalid use of New keyword)."
        ElseIf ReportVB6ClassNotSupportedYet(Unit, Unit.Nodes(Node).Qualifier, Named) Then
          'Recorded.
        ElseIf Not HasError(Unit) Then
          SetErrorAt Unit, Named, "There is no class called """ & TokenText(Unit, Named) & """."
        End If
        Exit Function
      End If
    End If
    TypeCode = TypeFromName(TokenFolded(Unit, Named))
    Select Case TypeCode
      Case TYPE_STRING
        Wanted = VARIANT_STRING
      Case TYPE_SINGLE
        Wanted = VARIANT_SINGLE
      Case TYPE_DOUBLE
        Wanted = VARIANT_DOUBLE
      Case TYPE_CURRENCY
        Wanted = VARIANT_CURRENCY
      Case TYPE_DATE
        Wanted = VARIANT_DATE
      Case TYPE_NONE
        If TokenNameIs(Unit, Named, "variant") Then
          Wanted = VARIANT_VARIANT
        ElseIf (TokenNameIs(Unit, Named, "object") Or (FindClassNode(Unit, Named) <> 0)) Then
          Wanted = VARIANT_OBJECT
        ElseIf (FindEnum(Unit, Scope, Named) <> 0) Then
          Wanted = VARIANT_LONG
        Else
          If Not HasError(Unit) Then
            SetErrorAt Unit, Named, TokenText(Unit, Named) & " is no type that the array a Variant holds can have: give a type of VB6 or UBE, Variant, " & _
              "Object or a class (an array of records cannot be held in a Variant)."
          End If
          Exit Function
        End If
      Case Else
        Wanted = VariantKindOfType(TypeCode)
    End Select
  End If
  Bound = Unit.Nodes(Node).Bounds
  Do While (Bound <> 0)
    If (Unit.Nodes(Bound).Extra <> 0) Then
      'A Variant is read as a whole number (VB6, measured 2026-12-11: "3" 3, 2.5 2, Null error 94), and so is a
      'String (CheckStringUses; 0.0.280).
      Scope.VariantRead = TYPE_LONGLONG
      If Not CheckExpression(Unit, Scope, (Bound + 1), Unit.Nodes(Bound).Extra) Then Exit Function
    End If
    Bound = Unit.Nodes(Bound).NextSibling
  Loop
  'What the Variant held is given back, its Strings by the library's StringFree.
  If Not RequireStrings(Unit, Scope, Token) Then Exit Function
  Unit.Nodes(Node).Size = (VARIANT_ARRAY + Wanted)
  CheckVariantReDim = True
End Function

'Checks one array of an Erase (Node: NODE_ERASE): any array (a fixed one is set to 0 or "", a dynamic one
'given back), or a Variant, a variable or one in a record (Size ERASE_VARIANT: the array it holds is given back and its
'VarType stays, VB6, measured 2026-12-14 and 2026-12-21; error 13 and the value kept when it holds none). Sets Link to
'the array's Dim (the record's variable or With place, Member and Offset for one in a record; FindArrayStatement).
'Returns False after recording an error.
Private Function CheckErase(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Found As Long

  If ((Unit.Nodes(Node).Index = 0) And (Unit.Nodes(Node).Qualifier = 0)) Then
    Found = FindVariable(Unit, Scope, Unit.Nodes(Node).Token)
    If HasError(Unit) Then Exit Function
    If (Found <> 0) Then
      If IsVariantDim(Unit, Found) Then
        Unit.Nodes(Node).Link = Found
        Unit.Nodes(Node).Size = ERASE_VARIANT
        If Not RequireStrings(Unit, Scope, Unit.Nodes(Node).Token) Then Exit Function
        CheckErase = True
        Exit Function
      End If
    End If
  End If
  Found = FindArrayStatement(Unit, Scope, Node, "Erase")
  If (Unit.Nodes(Node).Size = ARRAY_COPY) Then
    'A member through an object bound late: it fails when the program runs (IsArrayCopyStatement).
    If HasError(Unit) Then Exit Function
    CheckErase = CheckArrayCopy(Unit, Scope, Node)
    Exit Function
  End If
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Bounds = 0) Then
    'A Variant in a record (Erase R.V, Erase RA(1).V, Erase .V in a With of a record, Erase Mod2.GT.V), or another
    'module's (Erase Mod2.GV): as a Variant variable (VB6, measured 2026-12-21).
    Unit.Nodes(Node).Size = ERASE_VARIANT
    If Not RequireStrings(Unit, Scope, Unit.Nodes(Node).Token) Then Exit Function
    CheckErase = True
    Exit Function
  End If
  If IsParamArray(Unit, Found) Then
    ReportParamArrayChanged Unit, Unit.Nodes(Node).Token
    Exit Function
  End If
  If (Unit.Nodes(Found).Flags = TYPE_STRING) Then
    If Not RequireStrings(Unit, Scope, Unit.Nodes(Node).Token) Then Exit Function
  End If
  CheckErase = True
End Function

'Checks the expression nodes First to Top: every name is a variable (linked to its Dim) or a Function (linked
'to it; a variable of the procedure wins, as in VB6), and every number fits in a LongLong (the largest
'negative one only right after a minus sign). Returns False after an error.
Private Function CheckExpression(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Top As Long) As Boolean
  Dim Node As Long
  Dim Token As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long
  Dim Kind As Long
  Dim TypeCode As Long
  Dim HasStrings As Boolean
  Dim Kinds() As Long
  Dim Which As Long
  Dim Reading As Long
  Dim TakesObject As Boolean

  'What a Variant that is the whole expression is read as: only for the top node (CheckRecordUse). Whether
  'the whole expression may be an object (a Set's value).
  Reading = Scope.VariantRead
  TakesObject = Scope.TakesObject
  Scope.TakesObject = False
  ReDim Kinds(First To Top) As Long
  For Node = First To Top
    If (Node = Top) Then Scope.VariantRead = Reading Else Scope.VariantRead = 0
    If (Unit.Nodes(Node).Kind = NODE_UNUSED) Then
      'The first node reserved for a reference written with dots: its steps, when objects stand in it.
      If (Unit.Nodes(Node).Holder <> 0) Then
        If (Unit.Nodes(Unit.Nodes(Node).Holder).Chain = Node) Then
          If Not LowerChain(Unit, Scope, Unit.Nodes(Node).Holder) Then Exit Function
        End If
      End If
    End If
    If IsEmptyArrayArgument(Unit, Scope, Node, Top) Then
      'F A(): the whole array A, as F A (VB6).
      Unit.Nodes(Node).Kind = NODE_NAME
    End If
    If HasError(Unit) Then Exit Function
    Select Case Unit.Nodes(Node).Kind
      Case NODE_CALL
        'UBE's VarPtr, Peek* and Poke*, LBound and UBound and string functions, unless the program has a name
        'of its own like that (which wins); an array's element as the target of an assignment.
        Kind = 0
        If (Unit.Nodes(Node).Flags = CALL_TARGET) Then
          'A call that gives the object whose field a store goes into (Make().Name = "a"), or the record whose
          'member it goes into (MakeS(5).L = 6; VB6, measured 2026-12-18): a value.
          If IsHeldTargetCall(Unit, Scope, Node) Then Unit.Nodes(Node).Flags = 0
          If HasError(Unit) Then Exit Function
          If (Unit.Nodes(Node).Flags = CALL_TARGET) Then
            If IsRecordTargetCall(Unit, Scope, Node) Then Unit.Nodes(Node).Flags = 0
            If HasError(Unit) Then Exit Function
          End If
        End If
        If (Unit.Nodes(Node).Flags <> CALL_TARGET) Then
          'Named arguments of VB6's library functions, put in their places.
          If Not ArrangeLibraryArguments(Unit, Scope, Node) Then Exit Function
        End If
        If (Unit.Nodes(Node).Flags = CALL_TARGET) Then
          If Not CheckNoneLeftOut(Unit, Node) Then Exit Function
          Which = StringFunctionOf(Unit, Scope, Node)
          If HasError(Unit) Then Exit Function
          If (Which = STRING_FUNCTION_MID) Then
            'The Mid$ statement (CheckMidStatement).
            If Not CheckMidTarget(Unit, Node, Kinds) Then Exit Function
          ElseIf (Which <> 0) Then
            SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " gives a value; nothing can be stored into it " & _
              "(only Mid$ has a statement that changes a String)."
            Exit Function
          ElseIf Not CheckTarget(Unit, Scope, Node) Then
            Exit Function
          End If
          Kind = -1
        ElseIf (IsArrayBoundCall(Unit, Scope, Node) Or IsWholeArrayTest(Unit, Scope, Node)) Then
          If Not CheckNoneLeftOut(Unit, Node) Then Exit Function
          If Not CheckArrayBound(Unit, Node) Then Exit Function
          If (Unit.Nodes(Node).Kind = NODE_VARIANT_OPERATION) Then
            'Of a Variant, it gives one (MakeVariantBound).
            If Not RequireStrings(Unit, Scope, Unit.Nodes(Node).Token) Then Exit Function
            If Not CheckRecordUse(Unit, Scope, Node, Top) Then Exit Function
          End If
          Kind = -1
        Else
          If HasError(Unit) Then Exit Function
          Which = StringFunctionOf(Unit, Scope, Node)
          If (Which <> 0) Then
            If Not CheckStringLeftOut(Unit, Node, Which) Then Exit Function
            If Not CheckNoEmptyOrNull(Unit, Node, Which) Then Exit Function
            If Not CheckNoObjectArgument(Unit, Node, Kinds) Then Exit Function
            If Not CheckStringFunction(Unit, Node, Which, Kinds) Then Exit Function
            If (Unit.Nodes(Node).Kind = NODE_VARIANT_OPERATION) Then
              'Given a Variant, it gives one (MakeVariantFunction).
              If Not RequireStrings(Unit, Scope, Unit.Nodes(Node).Token) Then Exit Function
              If Not CheckRecordUse(Unit, Scope, Node, Top) Then Exit Function
            End If
            Kind = -1
          End If
        End If
        If HasError(Unit) Then Exit Function
        If ((Kind = 0) And (Unit.Nodes(Node).Qualifier = 0)) Then
          If TokenIs(Unit, Unit.Nodes(Node).Token, "asm") Then
            'An Asm block (ParseAsm); Asm is a keyword, so no name of the program is called so.
            If Not CheckAsm(Unit, Scope, Node) Then Exit Function
            Kind = -1
          End If
        End If
        If (Kind <> 0) Then
          'Done.
        ElseIf (Unit.Nodes(Node).Qualifier = 0) Then
          Kind = MemoryKind(Unit, Unit.Nodes(Node).Token, TypeCode)
          If (Kind <> 0) Then
            If Not IsBuiltIn(Unit, Scope, Unit.Nodes(Node).Token, TokenFolded(Unit, Unit.Nodes(Node).Token)) Then Kind = 0
            If HasError(Unit) Then Exit Function
          End If
        End If
        If (Kind = -1) Then
          'Checked above.
        ElseIf (Kind <> 0) Then
          If Not CheckNoneLeftOut(Unit, Node) Then Exit Function
          If Not CheckNoObjectArgument(Unit, Node, Kinds) Then Exit Function
          If Not CheckMemoryCall(Unit, Node, Kind, TypeCode, Kinds) Then Exit Function
        Else
          If Not CheckCall(Unit, Scope, Node, Kinds) Then Exit Function
          If (ArrayCallValue(Unit, Node) <> 0) Then
            If Not CheckArrayCallUse(Unit, Scope, Node, Top) Then Exit Function
          ElseIf Not CheckRecordUse(Unit, Scope, Node, Top) Then
            Exit Function
          End If
        End If
      Case NODE_NAME
        'A variable, or else a Function called without () and without arguments, or else UBE's Err or
        'WasError (a program's own names win, as in VB6).
        Token = Unit.Nodes(Node).Token
        Found = 0
        If ((Unit.Nodes(Node).Qualifier = 0) And (TokenIs(Unit, Token, "error") Or TokenIs(Unit, Token, "error$"))) Then
          'VB6's Error alone: the text of the current error, as Err.Description (owner, 2026-12-14). No program can
          'have the name (a keyword); Error(n) is the library's (AddLibraryAliases).
          If Not CheckErrDescription(Unit, Node) Then Exit Function
        ElseIf (Unit.Nodes(Node).Qualifier <> 0) Then
          If IsBuiltIn(Unit, Scope, Unit.Nodes(Node).Qualifier, "err") Then
            If TokenNameIs(Unit, Token, "lastdllerror") Then
              Unit.Nodes(Node).Kind = NODE_LAST_DLL_ERROR
              Unit.Nodes(Node).Extra = 0
            ElseIf TokenNameIs(Unit, Token, "helpcontext") Then
              Unit.Nodes(Node).Kind = NODE_LAST_DLL_ERROR
              Unit.Nodes(Node).Extra = CONTEXT_ERR_HELP_CONTEXT
            ElseIf TokenNameIs(Unit, Token, "description") Then
              If Not CheckErrDescription(Unit, Node) Then Exit Function
            ElseIf TokenNameIs(Unit, Token, "source") Then
              If Not CheckErrSource(Unit, Node, STRING_FUNCTION_ERR_SOURCE) Then Exit Function
            ElseIf TokenNameIs(Unit, Token, "helpfile") Then
              If Not CheckErrSource(Unit, Node, STRING_FUNCTION_ERR_HELP_FILE) Then Exit Function
            Else
              If Not IsErrMember(Unit, Token, "number", "value") Then Exit Function
              Unit.Nodes(Node).Kind = NODE_ERR
            End If
          ElseIf IsBuiltIn(Unit, Scope, Unit.Nodes(Node).Qualifier, "lasterror") Then
            If TokenNameIs(Unit, Token, "number") Then
              Unit.Nodes(Node).Kind = NODE_LAST_ERROR
            ElseIf TokenNameIs(Unit, Token, "description") Then
              If Not CheckLastErrorDescription(Unit, Node) Then Exit Function
            ElseIf (TokenNameIs(Unit, Token, "clear") Or TokenNameIs(Unit, Token, "raise")) Then
              ReportLastErrorReadOnly Unit, Unit.Nodes(Node).Qualifier
              Exit Function
            Else
              SetErrorAt Unit, Token, "LastError has no member called " & TokenText(Unit, Token) & "; it has Number and Description."
              Exit Function
            End If
          Else
            If HasError(Unit) Then Exit Function
            Found = FindPath(Unit, Scope, Unit.Nodes(Node).Qualifier, Token, Member, Offset)
            If (Found = 0) Then Exit Function
            If IsClassMember(Unit, Member) Then
              If (Unit.Nodes(Member).Kind <> NODE_DIM) Then
                'A Function of the object a variable holds, without parentheses (X.Self): called with it
                '(Offset: the object's place in a record, R.First.Self, else 0).
                Unit.Nodes(Node).Holder = Found
                If IsLateMember(Unit, Member) Then
                  If IsHeldInVariant(Unit, Scope, Found, Unit.Nodes(Node).Qualifier, Token) Then Unit.Nodes(Node).HeldInVariant = 1
                End If
                Found = Member
                Member = 0
              End If
            End If
            Unit.Nodes(Node).Member = Member
            Unit.Nodes(Node).Offset = Offset
          End If
        Else
          Found = FindVariable(Unit, Scope, Token)
          If (Found = 0) Then
            If HasError(Unit) Then Exit Function
            Found = LookUpProcedure(Unit, Scope, Token)
            If (Found = 0) Then
              If IsBuiltIn(Unit, Scope, Token, "err") Then
                Unit.Nodes(Node).Kind = NODE_ERR
              ElseIf IsBuiltIn(Unit, Scope, Token, "lasterror") Then
                Unit.Nodes(Node).Kind = NODE_LAST_ERROR
              ElseIf IsBuiltIn(Unit, Scope, Token, "waserror") Then
                Unit.Nodes(Node).Kind = NODE_WAS_ERROR
              ElseIf (MemoryKind(Unit, Token, TypeCode) <> 0) Then
                'VarPtr, Peek* or Poke* without its arguments.
                If Not HasError(Unit) Then ReportMemoryArguments Unit, Token, MemoryKind(Unit, Token, TypeCode), 0
                Exit Function
              ElseIf (TokenIs(Unit, Token, "lbound") Or TokenIs(Unit, Token, "ubound")) Then
                If Not HasError(Unit) Then ReportBoundArguments Unit, Token, 0
                Exit Function
              ElseIf (StringFunctionKind(TokenFolded(Unit, Token)) <> 0) Then
                If Not HasError(Unit) Then ReportStringFunctionArguments Unit, Token, StringFunctionKind(TokenFolded(Unit, Token)), 0
                Exit Function
              ElseIf IsEmptyOrNullArgument(Unit, Node) Then
                If IsNullGivingArgument(Unit, Scope, Node, Top) Then
                  'Null alone as the text of a function that gives Null for it (UCase(Null)): a Variant holding Null.
                  Found = WrittenNullValue(Unit, Scope, Node)
                  If (Found = 0) Then Exit Function
                ElseIf IsNullFailingArgument(Unit, Scope, Node, Top) Then
                  'Null alone for a Variant parameter where VB6 can only fail (CDec(Null), error 94): refused, as CLng(Null).
                  ReportEmptyOrNull Unit, Node
                  Exit Function
                Else
                  'Null or Empty alone as an argument: a plain 0, marked with its VarType + 1 in Extra, that only a
                  'Variant parameter takes (CheckVariantArgument; refused elsewhere below).
                  Unit.Nodes(Node).Kind = NODE_BOOLEAN
                  Unit.Nodes(Node).Flags = 0
                  If TokenIs(Unit, Token, "null") Then Unit.Nodes(Node).Extra = (VARIANT_NULL + 1) Else Unit.Nodes(Node).Extra = (VARIANT_EMPTY + 1)
                End If
              Else
                If Not HasError(Unit) Then Found = FindBuiltInConstant(Unit, Scope, Token)
                If (Found = 0) Then
                  If HasError(Unit) Then
                    Exit Function
                  ElseIf ((Unit.Nodes(Node).Qualifier = 0) And TokenIs(Unit, Token, "null") And IsNullAsVariant(Unit, Scope, Node, Top)) Then
                    'Null in an expression (-Null, Null + 1) or as a condition: a Variant holding Null (VB6).
                    Found = WrittenNullValue(Unit, Scope, Node)
                    If (Found = 0) Then Exit Function
                  ElseIf ((Unit.Nodes(Node).Qualifier = 0) And (TokenIs(Unit, Token, "empty") Or TokenIs(Unit, Token, "null"))) Then
                    ReportEmptyOrNull Unit, Node
                    Exit Function
                  Else
                    Call FindName(Unit, Scope, Token)
                    Exit Function
                  End If
                End If
              End If
            End If
          End If
        End If
        If (Unit.Nodes(Node).Member <> 0) Then Member = Unit.Nodes(Node).Member Else Member = Found
        If (Found = 0) Then
          'UBE's Err or WasError: nothing to link.
        ElseIf (Unit.Nodes(Member).Bounds <> 0) Then
          'A whole array (also one in a record) is no value: only the array LBound or UBound is given, or where
          'a record must stand, unless it is an array of records (that record then says what it needs).
          If ((Node <> Scope.RecordValue) Or (Unit.Nodes(Member).Flags = TYPE_RECORD)) Then
            If (Node = Scope.ArrayValue) Then
              'The value of B = A (CheckArrayAssignment).
            ElseIf IsArrayArgument(Unit, Scope, Node, Top) Then
              'LBound or UBound.
            ElseIf IsVariantParameterArgument(Unit, Scope, Node, Top) Then
              'Passed to a Variant parameter or a ParamArray: held in a Variant (CheckVariantArgument).
            ElseIf IsArrayParameterArgument(Unit, Scope, Node, Top) Then
              'Passed to an array parameter (CheckArrayArgument).
            ElseIf HasError(Unit) Then
              Exit Function
            ElseIf ReportUnknownCallee(Unit, Scope, ArgumentCall(Unit, Node, Top)) Then
              'The call's name is what is wrong.
              Exit Function
            Else
              If Not HasError(Unit) Then ReportWholeArray Unit, Node, Member
              Exit Function
            End If
          End If
        ElseIf (Unit.Nodes(Node).Member <> 0) Then
          'A member of a record: a variable.
        ElseIf IsProcedure(Unit, Found) Then
          If (Unit.Nodes(Found).Kind = NODE_SUB) Then
            SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a Sub; it has no value. Only a Function gives a value."
            Exit Function
          End If
          If (Unit.Nodes(Found).Flags <> 0) Then
            'Without parentheses, it can only leave all its arguments out: they must all be Optional.
            If (RequiredCount(Unit, Found) > 0) Then
              ReportArgumentCount Unit, Token, Found, 0
              Exit Function
            End If
            If (Unit.Nodes(Node).FirstChild = 0) Then AddDefaultArguments Unit, Node, NextParameter(Unit, Unit.Nodes(Found).FirstChild)
            If Not CheckArgumentGiven(Unit, Node, Found) Then Exit Function
          End If
        End If
        Unit.Nodes(Node).Link = Found
        If (Found = 0) Then
          'UBE's Err or WasError.
        ElseIf (ArrayCallValue(Unit, Node) <> 0) Then
          If Not CheckArrayCallUse(Unit, Scope, Node, Top) Then Exit Function
        ElseIf Not CheckRecordUse(Unit, Scope, Node, Top) Then
          Exit Function
        End If
      Case NODE_NEW
        Found = FindClassNode(Unit, Unit.Nodes(Node).Extra)
        If (Found = 0) Then
          If ReportVB6ClassNotSupportedYet(Unit, 0, Unit.Nodes(Node).Extra) Then Exit Function
          SetErrorAt Unit, Unit.Nodes(Node).Extra, "There is no class called """ & TokenText(Unit, Unit.Nodes(Node).Extra) & """; New makes an object of a class " & _
            "of the program (Class= in its project)."
          Exit Function
        End If
        Unit.Nodes(Node).Record = Found
      Case NODE_ME
        If Not Unit.IsClass Then
          SetErrorAt Unit, Unit.Nodes(Node).Token, "Me is the object a class's procedure runs for; a module has none (VB6: Invalid use of Me keyword)."
          Exit Function
        End If
      Case NODE_IS
        If Not CheckIs(Unit, Node, Kinds) Then Exit Function
      Case NODE_TYPEOF
        If Not CheckTypeOf(Unit, Node, Kinds) Then Exit Function
      Case NODE_ADDRESS_OF
        If Not CheckAddressOf(Unit, Scope, Node) Then Exit Function
      Case NODE_MEMBER
        If (Unit.Nodes(Node).Token = Unit.Nodes(Node).Extra) Then
          'A member of the object a Variant gives (Make("x").Thing.Name, A(1).Name for an array of Variants; late
          'binding): the Variant is read as that object. Only the library's module Variants reads a Variant's parts.
          If Not ((Unit.Index >= Unit.FirstLibrary) And (FoldName(Unit.ModuleName) = "variants")) Then ReadAsObject Unit, Unit.Nodes(Node).FirstChild, Kinds
        End If
        If (Kinds(Unit.Nodes(Node).FirstChild) = VALUE_OBJECT) Then
          'A member of the object a call or an element gives: a procedure with arguments (Make().Twice(2)) goes
          'with the call after the member, which takes the object (CheckCall); a Function without them
          '(Make().Size) becomes that call itself, and a field (A(1).Name) stays a member (CheckHeldMember).
          If (Unit.Nodes(Node).Token <> Unit.Nodes(Node).Extra) Then
            ReportMemberRun Unit, Node
            Exit Function
          End If
          Unit.Nodes(Node).Holder = Unit.Nodes(Node).FirstChild
          If (Unit.Nodes(Node).Index = 0) Then
            If Not CheckHeldMember(Unit, Node) Then Exit Function
          End If
        ElseIf Not CheckCallMembers(Unit, Scope, Node) Then
          Exit Function
        End If
        If (Unit.Nodes(Node).Holder <> 0) Then
          'Checked with its call; a field of the object that is a Variant (A(1).Value) is read as one, and so is
          'the Variant a Function without arguments gives (CheckHeldMember made it the call: X.Kid.Thing).
          If (((Unit.Nodes(Node).Kind = NODE_MEMBER) Or (Unit.Nodes(Node).Kind = NODE_CALL)) And (Unit.Nodes(Node).Index = 0)) Then
            If Not CheckRecordUse(Unit, Scope, Node, Top) Then Exit Function
          End If
        ElseIf ((Unit.Nodes(Unit.Nodes(Node).Member).Bounds <> 0) And (Unit.Nodes(Node).Index = 0)) Then
          'A whole array after an element or a Function's record (T(1).V): only for LBound and UBound
          '(CheckArrayBound), as the array of a ReDim or Erase or the value of B = T(1).V (Scope.ArrayValue), and
          'passed to an array parameter (CheckArrayArgument; VB6, measured 2026-12-13).
          If ((Node = Scope.ArrayValue) Or (Node = Scope.ArrayTarget)) Then
            'The ReDim's, Erase's or assignment's array.
          ElseIf IsVariantParameterArgument(Unit, Scope, Node, Top) Then
            'Passed to a Variant parameter or a ParamArray: held in a Variant (CheckVariantArgument).
          ElseIf IsArrayParameterArgument(Unit, Scope, Node, Top) Then
            'Passed to an array parameter.
          ElseIf HasError(Unit) Then
            Exit Function
          ElseIf Not IsArrayArgument(Unit, Scope, Node, Top) Then
            If Not HasError(Unit) Then ReportWholeArray Unit, Node, Unit.Nodes(Node).Member
            Exit Function
          End If
        ElseIf Not CheckRecordUse(Unit, Scope, Node, Top) Then
          Exit Function
        End If
      Case NODE_NUMBER
        If Not CheckNumber(Unit, Node, Top) Then Exit Function
      Case NODE_LEN
        Found = Unit.Nodes(Node).FirstChild
        If (VariantReadType(Unit, Found) = READ_VARIANT_PENDING) Then
          'Len of a Variant: a Variant, the length of its value as text, Null for Null (VB6).
          If Not MakeVariantOperation(Unit, Scope, Node) Then Exit Function
          If Not CheckRecordUse(Unit, Scope, Node, Top) Then Exit Function
        ElseIf IsNewString(Unit, Found) Then
          'Len of a String made when the program runs (joined, or a string function's): its length is known
          'only then.
          Unit.Nodes(Node).Size = -1
        ElseIf Not CheckLen(Unit, Node) Then
          Exit Function
        End If
      Case NODE_NEGATE, NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE, NODE_INT_DIVIDE, NODE_MOD, NODE_POWER, NODE_COMPARE, _
        NODE_NOT, NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        'With a Variant operand, a Variant operation that gives a Variant (VB6).
        If HasVariantOperand(Unit, Node) Then
          If Not MakeVariantOperation(Unit, Scope, Node) Then Exit Function
          If Not CheckRecordUse(Unit, Scope, Node, Top) Then Exit Function
        End If
      Case NODE_CONCAT
        'Two Variants joined give a Variant: Null & Null is Null (VB6). With one, the Variant is read as text.
        If (VariantReadType(Unit, Unit.Nodes(Node).FirstChild) = READ_VARIANT_PENDING) And _
          (VariantReadType(Unit, Unit.Nodes(Node).LastChild) = READ_VARIANT_PENDING) Then
          If Not MakeVariantOperation(Unit, Scope, Node) Then Exit Function
          If Not CheckRecordUse(Unit, Scope, Node, Top) Then Exit Function
        End If
    End Select
    If HasError(Unit) Then Exit Function
    If Not CheckObjectOperands(Unit, Node, Kinds) Then Exit Function
    If Not SetValueKind(Unit, Node, Kinds) Then Exit Function
    If Not SetNumeric(Unit, Node) Then Exit Function
    If (Kinds(Node) = VALUE_STRING) Then HasStrings = True
  Next Node
  Scope.VariantRead = 0
  If Not CheckTemporaryCalls(Unit, First, Top) Then Exit Function
  'An object as the whole expression: only a Set's value, or a call statement whose Function's object is
  'not used.
  If (Kinds(Top) = VALUE_OBJECT) And Not TakesObject Then
    If Not (((Unit.Nodes(Top).Kind = NODE_CALL) Or (Unit.Nodes(Top).Kind = NODE_NAME)) And (Unit.Nodes(Top).Flags = 1)) Then
      ReportObjectValue Unit, Top
      Exit Function
    End If
  End If
  'A Variant whose value is read where that is not supported yet (an operator but &). A call statement's
  'Function value is not used (O.Twice 4, late binding), nor a string function's given a Variant (UCase V).
  For Node = First To Top
    If (VariantReadType(Unit, Node) = READ_VARIANT_PENDING) Then
      If (Node = Top) And (Unit.Nodes(Top).Flags = 1) And ((Unit.Nodes(Top).Kind = NODE_CALL) Or (Unit.Nodes(Top).Kind = NODE_NAME) Or _
          (Unit.Nodes(Top).Kind = NODE_VARIANT_OPERATION)) Then
        'Not read.
      ElseIf Not ((Node = Top) And (Reading = READ_VARIANT_PENDING)) Then
        If (Unit.Nodes(Node).Kind = NODE_VARIANT_OPERATION) Then
          SetErrorAt Unit, ExpressionStart(Unit, Node), "This " & TokenText(Unit, Unit.Nodes(Node).Token) & " has a Variant, so it gives a Variant; " & _
            "using that here is not supported yet (so far it can be stored, passed, calculated with, compared, given to string functions and Select Case, and used as a condition)."
        Else
          ReportVariantValue Unit, FirstToken(Unit, Node)
        End If
        Exit Function
      End If
    ElseIf (VariantReadType(Unit, Node) > 0) Then
      If Not RequireVariantRead(Unit, Scope, Node) Then Exit Function
    ElseIf (Unit.Nodes(Node).Kind = NODE_BOOLEAN) Then
      If (Unit.Nodes(Node).Extra <> 0) Then
        'Null or Empty as an argument that no Variant parameter took.
        If (Unit.Nodes(Node + 1).Size <> CONVERT_TO_VARIANT) Then
          ReportEmptyOrNull Unit, Node
          Exit Function
        End If
      End If
    End If
  Next Node
  Scope.TopKind = Kinds(Top)
  If HasStrings Then
    CheckExpression = CheckStringUses(Unit, Scope, First, Top, Kinds, Reading)
  Else
    CheckExpression = True
  End If
End Function

'Checks that UBE's library has the routine that reads a Variant's value as its node (Node) says
'(VariantReadRoutine), and the routines Strings need, which it uses. Returns False after recording an error.
Private Function RequireVariantRead(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  If (FindLibraryProcedure(Unit, "variants", VariantReadRoutine(VariantReadType(Unit, Node))) = 0) Then
    SetErrorAt Unit, FirstToken(Unit, Node), "UBE's library has no " & VariantReadRoutine(VariantReadType(Unit, Node)) & _
      " in its module Variants (std-lib\Variants.bas), which reads a Variant's value; the library is damaged or too old."
    Exit Function
  End If
  RequireVariantRead = RequireStrings(Unit, Scope, FirstToken(Unit, Node))
End Function

'Checks that UBE's library has the routines Strings need (std-lib\Strings.bas): StringCopy, StringFree,
'StringLength, StringJoin, StringFromWhole, StringCompare, StringToWhole and StringToBoolean in its module
'Strings. Token is the String that needs them. Returns False after recording an error.
Private Function RequireStrings(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Boolean
  Dim Missing As Boolean

  If Not Scope.HasStrings Then
    Missing = ((FindLibraryProcedure(Unit, "strings", "stringcopy") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringfree") = 0) Or _
      (FindLibraryProcedure(Unit, "strings", "stringlength") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringjoin") = 0) Or _
      (FindLibraryProcedure(Unit, "strings", "stringfromwhole") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringcompare") = 0) Or _
      (FindLibraryProcedure(Unit, "strings", "stringtowhole") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringtoboolean") = 0))
    If Missing Then
      SetErrorAt Unit, Token, "Strings need the module Strings of UBE's library (with StringCopy, StringFree, StringLength, StringJoin, " & _
        "StringFromWhole, StringCompare, StringToWhole and StringToBoolean), and the library has none or an older one. Use the library that " & _
        "comes with this version of UBE."
      Exit Function
    End If
    Scope.HasStrings = True
  End If
  RequireStrings = True
End Function

'Works out what a checked expression node gives (a VALUE_), from its children's (Kinds, set for the nodes
'before it), the way VB6 does for & (measured 2026-12-09): True and False, comparisons, Boolean variables and
'Not, And, Or, Xor, Eqv and Imp of Booleans only are Booleans; -True, True + True and B And 3 are numbers.
'+ of two Strings becomes a NODE_CONCAT and a comparison of two Strings is marked (Size = 1); a String in any other
'operator is read as a number when the program runs (ReadTextOperands). Other places a String may not stand are
'found by CheckStringUses. Returns False after recording an error.
Private Function SetValueKind(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long) As Boolean
  Dim LeftKind As Long
  Dim RightKind As Long
  Dim TypeCode As Long

  'An operand comes before its operator; a call's arguments the checks made for Optional parameters left out
  'come after it (AddDefaultArguments), outside the expression, and are no operands.
  If ((Unit.Nodes(Node).FirstChild <> 0) And (Unit.Nodes(Node).FirstChild < Node)) Then LeftKind = Kinds(Unit.Nodes(Node).FirstChild)
  If ((Unit.Nodes(Node).LastChild <> 0) And (Unit.Nodes(Node).LastChild < Node)) Then RightKind = Kinds(Unit.Nodes(Node).LastChild)
  Kinds(Node) = VALUE_NUMBER
  'A Function's array is no value of its elements' type (CheckArrayCallUse says where it may stand).
  If (ArrayCallValue(Unit, Node) <> 0) Then
    SetValueKind = True
    Exit Function
  End If
  If IsObjectValue(Unit, Node) Then
    Kinds(Node) = VALUE_OBJECT
    SetValueKind = True
    Exit Function
  End If
  Select Case Unit.Nodes(Node).Kind
    Case NODE_STRING
      Kinds(Node) = VALUE_STRING
    Case NODE_IS, NODE_TYPEOF
      Kinds(Node) = VALUE_BOOLEAN
    Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER, NODE_VARIANT_OPERATION
      If (Unit.Nodes(Node).Kind = NODE_MEMBER) And (Unit.Nodes(Node).Member <> 0) Then
        'Members that end in an array (R(1).Names in R(1).Names(2)) give where it starts, for its element.
        If (Unit.Nodes(Unit.Nodes(Node).Member).Bounds <> 0) Then
          SetValueKind = True
          Exit Function
        End If
      End If
      If ((Unit.Nodes(Node).Link <> 0) Or (Unit.Nodes(Node).Member <> 0)) Then
        TypeCode = ValueType(Unit, Node)
        If (TypeCode = TYPE_STRING) Then
          Kinds(Node) = VALUE_STRING
        ElseIf (TypeCode = TYPE_BOOLEAN) Then
          Kinds(Node) = VALUE_BOOLEAN
        End If
      End If
    Case NODE_BOOLEAN, NODE_WAS_ERROR
      Kinds(Node) = VALUE_BOOLEAN
    Case NODE_ARRAY_BOUND
      'IsArray of a whole array.
      If (Unit.Nodes(Node).Flags = 2) Then Kinds(Node) = VALUE_BOOLEAN
    Case NODE_NOT
      If (LeftKind = VALUE_BOOLEAN) Then Kinds(Node) = VALUE_BOOLEAN
      If (LeftKind = VALUE_STRING) Then
        If Not ReadTextOperands(Unit, Node, Kinds) Then Exit Function
      End If
    Case NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
      If ((LeftKind = VALUE_BOOLEAN) And (RightKind = VALUE_BOOLEAN)) Then Kinds(Node) = VALUE_BOOLEAN
      If ((LeftKind = VALUE_STRING) Or (RightKind = VALUE_STRING)) Then
        If Not ReadTextOperands(Unit, Node, Kinds) Then Exit Function
      End If
    Case NODE_NEGATE, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE, NODE_INT_DIVIDE, NODE_MOD, NODE_POWER
      'Also of two Strings ("3" * "4" is 12, VB6).
      If ((LeftKind = VALUE_STRING) Or (RightKind = VALUE_STRING)) Then
        If Not ReadTextOperands(Unit, Node, Kinds) Then Exit Function
      End If
    Case NODE_CONCAT
      'A Variant joined is read as text (Null as "", VB6).
      If ReadAsText(Unit, Unit.Nodes(Node).FirstChild, Kinds) Then LeftKind = VALUE_STRING
      If ReadAsText(Unit, Unit.Nodes(Node).LastChild, Kinds) Then RightKind = VALUE_STRING
      Kinds(Node) = VALUE_STRING
      Unit.Nodes(Node).Flags = (LeftKind + (RightKind * 4&))
    Case NODE_STRING_FUNCTION
      If Not StringFunctionGivesNumber(Unit.Nodes(Node).Extra) Then Kinds(Node) = VALUE_STRING
    Case NODE_ADD
      If ((LeftKind = VALUE_STRING) And (RightKind = VALUE_STRING)) Then
        'VB6: "A" + "B" joins them.
        Unit.Nodes(Node).Kind = NODE_CONCAT
        Unit.Nodes(Node).Flags = (VALUE_STRING + (VALUE_STRING * 4&))
        Kinds(Node) = VALUE_STRING
      ElseIf ((LeftKind = VALUE_STRING) Or (RightKind = VALUE_STRING)) Then
        'A String and a number: the String is read as a number ("1" + 5 is 6).
        If Not ReadTextOperands(Unit, Node, Kinds) Then Exit Function
      End If
    Case NODE_COMPARE
      If ((LeftKind = VALUE_STRING) And (RightKind = VALUE_STRING)) Then
        Unit.Nodes(Node).Size = 1
      ElseIf ((LeftKind = VALUE_STRING) Or (RightKind = VALUE_STRING)) Then
        'A String and a number compare as numbers ("9" > 3 is True, VB6).
        If Not ReadTextOperands(Unit, Node, Kinds) Then Exit Function
      End If
      Kinds(Node) = VALUE_BOOLEAN
  End Select
  SetValueKind = True
End Function

'Marks the String operands of an operator (Node: + - * / \ Mod ^, negation, a comparison, Not, And, Or, Xor, Eqv,
'Imp; not + or a comparison of two Strings) to be read as numbers when the program runs, as VB6 does (owner,
'2026-12-20, "Work like VB6": text where a number is needed is read as a number; text that is none is error 13,
'and the statement fails). VB6 reads the String as a Double, and the operator then works as with a Double (VB6,
'measured 2026-12-20: "12" + 3 is a Double 15, "12" * 1.5@ a Double, "12" \ 5 a whole number; UBE's whole numbers
'are 64 bits, so "30000000000" \ 3 is 10000000000 where VB6 gives error 6). With a Currency, + - and a comparison
'read it as a Currency, to the 1/10000 as written ("0.00015" + 0@ is 0.0002, a Double would give 0.0001). A
'comparison with a Boolean reads it as a Boolean ("True" = True and "12" > True are True and False, StringToBoolean),
'and a comparison with a Date, or + with a Date, reads it as a Date ("2000-01-02" = #1/2/2000#; "12" + a Date is 12
'days later): a date's text or a number of days (Dates.StringToDateOrDays). The operand keeps its VALUE_STRING (the
'checks of Strings see it: CheckStringUses); its TextRead says what it is read as, and its Numeric is that number's.
'Returns False after recording an error.
Private Function ReadTextOperands(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long) As Boolean
  Dim Operand As Long
  Dim Other As Long
  Dim Turn As Long
  Dim ReadType As Long

  For Turn = 1 To 2
    If (Turn = 1) Then
      Operand = Unit.Nodes(Node).FirstChild
      Other = Unit.Nodes(Node).LastChild
    Else
      Operand = Unit.Nodes(Node).LastChild
      Other = Unit.Nodes(Node).FirstChild
    End If
    If ((Operand <> 0) And (Operand < Node) And Not ((Turn = 2) And (Operand = Unit.Nodes(Node).FirstChild))) Then
      If (Kinds(Operand) = VALUE_STRING) Then
        ReadType = TYPE_DOUBLE
        If ((Unit.Nodes(Node).Kind = NODE_COMPARE) Or (Unit.Nodes(Node).Kind = NODE_ADD)) Then
          If (Unit.Nodes(Other).Numeric = TYPE_DATE) Then ReadType = TYPE_DATE
        End If
        If ((Unit.Nodes(Node).Kind = NODE_COMPARE) Or (Unit.Nodes(Node).Kind = NODE_ADD) Or (Unit.Nodes(Node).Kind = NODE_SUBTRACT)) Then
          If (Unit.Nodes(Other).Numeric = TYPE_CURRENCY) Then ReadType = TYPE_CURRENCY
        End If
        If (Unit.Nodes(Node).Kind = NODE_COMPARE) Then
          If (Kinds(Other) = VALUE_BOOLEAN) Then ReadType = TYPE_BOOLEAN
        End If
        If (ReadType = TYPE_DOUBLE) Then
          If Not RequireFloatText(Unit, ExpressionStart(Unit, Operand)) Then Exit Function
        ElseIf (ReadType = TYPE_CURRENCY) Then
          If Not RequireCurrencyText(Unit, ExpressionStart(Unit, Operand)) Then Exit Function
        ElseIf (ReadType = TYPE_DATE) Then
          If Not RequireDateOrDaysText(Unit, ExpressionStart(Unit, Operand)) Then Exit Function
        End If
        Unit.Nodes(Operand).TextRead = ReadType
        Unit.Nodes(Operand).Numeric = NumericOfType(ReadType)
      End If
    End If
  Next Turn
  ReadTextOperands = True
End Function

'Returns the type of the value a checked name, call, element or members gives: what a Variant is read as
'(READ_VARIANT_TEXT a String, READ_VARIANT_CONDITION a Boolean), else the type it refers to (ReferenceType).
Private Function ValueType(Unit As SourceUnit, ByVal Node As Long) As Long
  Select Case VariantReadType(Unit, Node)
    Case 0, READ_VARIANT_PENDING
      ValueType = ReferenceType(Unit, Node)
    Case READ_VARIANT_TEXT
      ValueType = TYPE_STRING
    Case READ_VARIANT_CONDITION
      ValueType = TYPE_BOOLEAN
    Case READ_VARIANT_OBJECT, READ_VARIANT_TYPEOF
      ValueType = TYPE_OBJECT
    Case Else
      ValueType = VariantReadType(Unit, Node)
  End Select
End Function

'Tells whether an operator (Node, checked operands) has a Variant operand whose value was not read yet.
Private Function HasVariantOperand(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If ((Unit.Nodes(Node).FirstChild <> 0) And (Unit.Nodes(Node).FirstChild < Node)) Then
    If (VariantReadType(Unit, Unit.Nodes(Node).FirstChild) = READ_VARIANT_PENDING) Then HasVariantOperand = True
  End If
  If ((Unit.Nodes(Node).LastChild <> 0) And (Unit.Nodes(Node).LastChild < Node)) Then
    If (VariantReadType(Unit, Unit.Nodes(Node).LastChild) = READ_VARIANT_PENDING) Then HasVariantOperand = True
  End If
End Function

'Makes an operator with a Variant operand (Node: + - * / \ Mod ^, negation, a comparison, Not, And, Or, Xor,
'Eqv, Imp, or & of two Variants) a NODE_VARIANT_OPERATION: the
'library's VariantArithmetic works it out as VB6 does, and it gives a Variant. A Variant operand is passed
'itself; another gets a Variant of its own with the VarType VB6 gives it (VariantKindOf). Returns False after
'recording an error.
Private Function MakeVariantOperation(Unit As SourceUnit, Scope As NameScope, ByVal Node As Long) As Boolean
  Dim Procedure As Long

  Procedure = FindLibraryProcedure(Unit, "variants", "variantarithmetic")
  If (Procedure = 0) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "UBE's library has no VariantArithmetic in its module Variants (std-lib\Variants.bas), which works out " & _
      "an operator with a Variant; the library is damaged or too old."
    Exit Function
  End If
  Unit.Nodes(Node).Offset = VariantOperandKind(Unit, Unit.Nodes(Node).FirstChild)
  If Not IsOneOperand(Unit.Nodes(Node).Kind) Then Unit.Nodes(Node).Index = VariantOperandKind(Unit, Unit.Nodes(Node).LastChild)
  Unit.Nodes(Node).Extra = Unit.Nodes(Node).Kind
  'LenB: the library's code after Len's.
  If ((Unit.Nodes(Node).Kind = NODE_LEN) And (Unit.Nodes(Node).Flags = 1)) Then Unit.Nodes(Node).Extra = (NODE_LEN + 1)
  If (Unit.Nodes(Node).Kind = NODE_COMPARE) Then
    'The library's code for a comparison: 100 + the comparison, + 10 and + 20 for a typed first and second
    'operand (VB6 compares a String and a number by which of them is a Variant, VariantCompare).
    Unit.Nodes(Node).Extra = (100 + Unit.Nodes(Node).Flags)
    If (Unit.Nodes(Node).Offset <> 0) Then Unit.Nodes(Node).Extra = (Unit.Nodes(Node).Extra + 10)
    If (Unit.Nodes(Node).Index <> 0) Then Unit.Nodes(Node).Extra = (Unit.Nodes(Node).Extra + 20)
    'A typed Currency goes to VariantCompareCurrency, which alone compares it with text as Currencies, so that a
    'program without one has none of that code (0.0.302).
    If ((Unit.Nodes(Node).Offset = 6) Or (Unit.Nodes(Node).Index = 6)) Then
      Procedure = FindLibraryProcedure(Unit, "variants", "variantcomparecurrency")
      If (Procedure = 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "UBE's library has no VariantCompareCurrency in its module Variants (std-lib\Variants.bas), which " & _
          "compares a Variant with a Currency; the library is damaged or too old."
        Exit Function
      End If
    End If
  End If
  'Its Flags mean nothing now (a comparison's are in Extra; CALL_TARGET must not be read there).
  Unit.Nodes(Node).Flags = 0
  Unit.Nodes(Node).Kind = NODE_VARIANT_OPERATION
  Unit.Nodes(Node).Link = Procedure
  MakeVariantOperation = RequireStrings(Unit, Scope, Unit.Nodes(Node).Token)
End Function

'Tells whether an operator (a node kind, or a NODE_VARIANT_OPERATION's Extra) has one operand: negation, Not,
'Len, and LenB's code (NODE_LEN + 1).
Public Function IsOneOperand(ByVal Kind As Long) As Boolean
  IsOneOperand = ((Kind = NODE_NEGATE) Or (Kind = NODE_NOT) Or (Kind = NODE_LEN) Or (Kind = (NODE_LEN + 1)))
End Function

'Returns the VarType an operand of a Variant operation (Operand, checked) gets in a Variant of its own, or 0
'for a Variant, which is passed itself (its value is not read).
Private Function VariantOperandKind(Unit As SourceUnit, ByVal Operand As Long) As Long
  If IsUnreadVariant(Unit, Operand) Then
    Unit.Nodes(Operand).Length = 0
    Exit Function
  End If
  VariantOperandKind = VariantKindOf(Unit, ExpressionFirst(Unit, Operand), Operand)
  Select Case VariantOperandKind
    Case VARIANT_SINGLE, VARIANT_DOUBLE, VARIANT_CURRENCY, VARIANT_DATE
      'Kept as it is, not rounded to a whole number.
      Unit.Nodes(Operand).Wanted = Unit.Nodes(Operand).Numeric
  End Select
End Function

'Makes a Variant whose value is read where its user was not checked yet (Node, READ_VARIANT_PENDING) an
'operand of &: read as text, a String (Kinds). Tells whether it was one.
Private Function ReadAsText(Unit As SourceUnit, ByVal Node As Long, Kinds() As Long) As Boolean
  If (Node = 0) Then Exit Function
  If (VariantReadType(Unit, Node) <> READ_VARIANT_PENDING) Then Exit Function
  Unit.Nodes(Node).Length = READ_VARIANT_TEXT
  Kinds(Node) = VALUE_STRING
  ReadAsText = True
End Function

'Works out what kind of number a checked expression node gives (its Numeric: 0, NUMERIC_SMALL, TYPE_SINGLE,
'TYPE_DOUBLE or TYPE_CURRENCY, modUnit) from its children's, the way VB6 types its operators (measured 2026-12-10
'and 11): a Currency with anything gives a Currency for + and -, and for * but with a Single or Double (a Double
'then); a Double with anything else gives a Double; a Single with a Single, Byte, Integer or Boolean a Single,
'with a larger whole number a Double; / a Double (a Single of two Singles); \, Mod, Not, And, Or, Xor, Eqv and
'Imp whole numbers. Sets the Wanted of the operands of + - * / and negation to the operator's own kind when that
'is a Single, Double or Currency, and of a comparison's to the kind they are compared in (a Single and a Double
'as Singles, a Currency and any number as Currencies, VB6). Every other operand keeps Wanted 0: a Single, Double
'or Currency is rounded to a whole number (half to even), as VB6 does; but & and CStr turn it into text as it is
'(KeepAsText). Returns False after recording an error.
Private Function SetNumeric(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim LeftNode As Long
  Dim RightNode As Long
  Dim LeftNumeric As Long
  Dim RightNumeric As Long
  Dim Numeric As Long
  Dim Found As Long
  Dim Value As String
  Dim TypeCode As Long

  If ((Unit.Nodes(Node).FirstChild <> 0) And (Unit.Nodes(Node).FirstChild < Node)) Then
    LeftNode = Unit.Nodes(Node).FirstChild
    LeftNumeric = Unit.Nodes(LeftNode).Numeric
  End If
  If ((Unit.Nodes(Node).LastChild <> 0) And (Unit.Nodes(Node).LastChild < Node)) Then
    RightNode = Unit.Nodes(Node).LastChild
    RightNumeric = Unit.Nodes(RightNode).Numeric
  End If
  Select Case Unit.Nodes(Node).Kind
    Case NODE_FLOAT
      If IsCurrencyText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
        Numeric = TYPE_CURRENCY
      ElseIf IsDateText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
        Numeric = TYPE_DATE
      ElseIf IsSingleText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
        Numeric = TYPE_SINGLE
      Else
        Numeric = TYPE_DOUBLE
      End If
    Case NODE_NUMBER
      Call ReadNumber(NumberText(Unit, Node), Value, TypeCode)
      If (TypeCode = TYPE_INTEGER) Then Numeric = NUMERIC_SMALL
      If (TypeCode = TYPE_LONG128) Then Numeric = TYPE_LONG128
    Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER, NODE_VARIANT_OPERATION
      'A whole array (passed, or for LBound) is no number; members that end in one give where it starts.
      If (Unit.Nodes(Node).Member <> 0) Then
        Found = Unit.Nodes(Node).Member
      Else
        Found = Unit.Nodes(Node).Link
      End If
      If ((Found <> 0) And (Unit.Nodes(Node).Kind <> NODE_NAME)) Then
        'The target of an assignment to an element gives its address.
        If (Unit.Nodes(Node).Flags = CALL_TARGET) Then Found = 0
      End If
      If (Found <> 0) Then
        If ((Unit.Nodes(Found).Kind = NODE_DIM) And (Unit.Nodes(Found).Bounds <> 0) And (Unit.Nodes(Node).Kind <> NODE_INDEX)) Then
          'No number.
        ElseIf (ArrayCallValue(Unit, Node) <> 0) Then
          'A Function's array: no number either.
        ElseIf (Unit.Nodes(Found).Kind = NODE_CONST) Then
          'A Single or Double constant's value is its bits (FloatBits), a whole number's a whole number.
          Numeric = NumericOfType(Unit.Nodes(Found).Flags)
        Else
          Numeric = NumericOfType(ValueType(Unit, Node))
        End If
      End If
    Case NODE_ARRAY_BOUND
      'IsArray of a whole array: a Boolean.
      If (Unit.Nodes(Node).Flags = 2) Then Numeric = NUMERIC_SMALL
    Case NODE_BOOLEAN, NODE_WAS_ERROR, NODE_COMPARE, NODE_IS, NODE_TYPEOF
      Numeric = NUMERIC_SMALL
      If (Unit.Nodes(Node).Kind = NODE_COMPARE) Then
        TypeCode = CombinedNumeric(LeftNumeric, RightNumeric)
        If (((LeftNumeric = TYPE_SINGLE) And (RightNumeric = TYPE_DOUBLE)) Or ((LeftNumeric = TYPE_DOUBLE) And (RightNumeric = TYPE_SINGLE))) Then TypeCode = TYPE_SINGLE
        'A Currency with any number compares as Currencies (VB6, measured 2026-12-11: 0@ = 0.00001 is True), but with a
        'Long128 as Doubles (LANGUAGE.md, Long128), as Variants compare them (Variants.NumberOrder).
        If ((LeftNumeric = TYPE_CURRENCY) Or (RightNumeric = TYPE_CURRENCY)) Then TypeCode = TYPE_CURRENCY
        If (IsLong128WithCurrency(LeftNumeric, RightNumeric)) Then TypeCode = TYPE_DOUBLE
        'A Date compares as a Double, also with a Currency (VB6, measured 2026-12-11: D = 46367.6042@ is False).
        If ((LeftNumeric = TYPE_DATE) Or (RightNumeric = TYPE_DATE)) Then TypeCode = TYPE_DOUBLE
        If (IsFloatType(TypeCode) Or (TypeCode = TYPE_CURRENCY)) Then
          Unit.Nodes(LeftNode).Wanted = TypeCode
          Unit.Nodes(RightNode).Wanted = TypeCode
          'A whole number that may be beyond a Currency's range (a Long or LongLong, Numeric 0) is not made one: it is
          'compared with the Currency exactly, as ten-thousandths in 128 bits (EmitCompare), as Variants compare them
          '(Variants.NumberOrder); a LongLong past the range is larger or smaller, no Overflow (0.0.301).
          'A Single or Double is not made one either (VB6, measured 2026-12-24, scratchpad t301\fix2\vb6\q1a: 1E20 > C is True,
          '0@ = 0.00001 True): it stays itself, and EmitCompare makes it a Currency for the comparison, rounded half to even,
          'or larger or smaller than every Currency when it is beyond the range, no Overflow.
          If (TypeCode = TYPE_CURRENCY) Then
            If (LeftNumeric = 0) Then Unit.Nodes(LeftNode).Wanted = 0
            If (RightNumeric = 0) Then Unit.Nodes(RightNode).Wanted = 0
            If ((LeftNumeric = TYPE_SINGLE) Or (LeftNumeric = TYPE_DOUBLE)) Then Unit.Nodes(LeftNode).Wanted = LeftNumeric
            If ((RightNumeric = TYPE_SINGLE) Or (RightNumeric = TYPE_DOUBLE)) Then Unit.Nodes(RightNode).Wanted = RightNumeric
          End If
        End If
      End If
    Case NODE_NEGATE
      Numeric = LeftNumeric
      If (IsFloatType(Numeric) Or (Numeric = TYPE_CURRENCY)) Then Unit.Nodes(LeftNode).Wanted = Numeric
    Case NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE
      Numeric = CombinedNumeric(LeftNumeric, RightNumeric)
      If ((LeftNumeric = TYPE_CURRENCY) Or (RightNumeric = TYPE_CURRENCY)) Then
        'A Currency with any number gives a Currency for + and -, and for * but with a Single or Double (a
        'Double then); / gives a Double (VB6, measured 2026-12-11).
        Numeric = TYPE_CURRENCY
        If (Unit.Nodes(Node).Kind = NODE_MULTIPLY) Then
          If (IsFloatType(LeftNumeric) Or IsFloatType(RightNumeric)) Then Numeric = TYPE_DOUBLE
        End If
      End If
      If ((Unit.Nodes(Node).Kind = NODE_DIVIDE) And Not IsFloatType(Numeric)) Then Numeric = TYPE_DOUBLE
      If ((LeftNumeric = TYPE_DATE) Or (RightNumeric = TYPE_DATE)) Then
        'A Date with any number (also a Currency) gives a Date for + and -, but Date - Date a Double; * and / a
        'Double (VB6, measured 2026-12-11). It is worked out with Doubles; a Date result is checked (modEmit).
        Numeric = TYPE_DOUBLE
        If (Unit.Nodes(Node).Kind = NODE_ADD) Then
          Numeric = TYPE_DATE
        ElseIf (Unit.Nodes(Node).Kind = NODE_SUBTRACT) Then
          If Not ((LeftNumeric = TYPE_DATE) And (RightNumeric = TYPE_DATE)) Then Numeric = TYPE_DATE
        End If
      End If
      If (Numeric = TYPE_DATE) Then
        Unit.Nodes(LeftNode).Wanted = TYPE_DOUBLE
        Unit.Nodes(RightNode).Wanted = TYPE_DOUBLE
      ElseIf (IsFloatType(Numeric) Or (Numeric = TYPE_CURRENCY)) Then
        Unit.Nodes(LeftNode).Wanted = Numeric
        Unit.Nodes(RightNode).Wanted = Numeric
      End If
    Case NODE_POWER
      'Always a Double, of two Doubles (VB6), worked out by the library's Power.
      If (FindLibraryProcedure(Unit, "math", "power") = 0) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "^ needs Power in the module Math of UBE's library, and the library has none or an older one. " & _
          "Use the library that comes with this version of UBE."
        Exit Function
      End If
      Numeric = TYPE_DOUBLE
      Unit.Nodes(LeftNode).Wanted = TYPE_DOUBLE
      Unit.Nodes(RightNode).Wanted = TYPE_DOUBLE
    Case NODE_INT_DIVIDE, NODE_MOD, NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
      Numeric = WholeNumeric(LeftNumeric, RightNumeric)
    Case NODE_NOT
      Numeric = WholeNumeric(LeftNumeric, LeftNumeric)
    Case NODE_CONCAT
      If Not KeepAsText(Unit, LeftNode) Then Exit Function
      If Not KeepAsText(Unit, RightNode) Then Exit Function
    Case NODE_STRING_FUNCTION
      If (Unit.Nodes(Node).Extra = STRING_FUNCTION_CSTR) Then
        Found = Unit.Nodes(Node).FirstChild
        If (Unit.Nodes(Found).Kind = NODE_ARGUMENT) Then Found = Unit.Nodes(Found).FirstChild
        If Not KeepAsText(Unit, Found) Then Exit Function
      End If
      'StrComp gives an Integer (VB6, measured 2026-12-22).
      If IsStrCompFunction(Unit.Nodes(Node).Extra) Then Numeric = NUMERIC_SMALL
  End Select
  Unit.Nodes(Node).Numeric = Numeric
  SetNumeric = True
End Function

'Keeps a Single, Double, Currency or Long128 (the expression node Node) as it is where it becomes text (&, CStr, a store
'into a String), instead of rounding it to a whole number, and checks the library has the routines for its
'text. Returns False after recording an error.
Private Function KeepAsText(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Numeric = TYPE_DATE) Then
    If Not RequireDateText(Unit, ExpressionStart(Unit, Node)) Then Exit Function
    Unit.Nodes(Node).Wanted = TYPE_DATE
  ElseIf IsFloatType(Unit.Nodes(Node).Numeric) Then
    If Not RequireFloatText(Unit, ExpressionStart(Unit, Node)) Then Exit Function
    Unit.Nodes(Node).Wanted = Unit.Nodes(Node).Numeric
  ElseIf (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Then
    If Not RequireCurrencyText(Unit, ExpressionStart(Unit, Node)) Then Exit Function
    Unit.Nodes(Node).Wanted = TYPE_CURRENCY
  ElseIf (Unit.Nodes(Node).Numeric = TYPE_LONG128) Then
    If Not RequireLong128Text(Unit, ExpressionStart(Unit, Node)) Then Exit Function
    Unit.Nodes(Node).Wanted = TYPE_LONG128
  End If
  KeepAsText = True
End Function

'Returns the Numeric (modUnit) of a value of a type: NUMERIC_SMALL for Byte, Integer and Boolean, the type for
'Single, Double, Currency and Long128, else 0.
Private Function NumericOfType(ByVal TypeCode As Long) As Long
  Select Case TypeCode
    Case TYPE_BYTE, TYPE_INTEGER, TYPE_BOOLEAN
      NumericOfType = NUMERIC_SMALL
    Case TYPE_SINGLE, TYPE_DOUBLE, TYPE_CURRENCY, TYPE_DATE, TYPE_LONG128
      NumericOfType = TypeCode
  End Select
End Function

'Returns the Numeric (modUnit) of \, Mod, Not, And, Or, Xor, Eqv or Imp of whole numbers of these Numerics: a
'Long128 when one is (worked out in 128 bits), NUMERIC_SMALL when both are, else 0.
Private Function WholeNumeric(ByVal LeftNumeric As Long, ByVal RightNumeric As Long) As Long
  If ((LeftNumeric = TYPE_LONG128) Or (RightNumeric = TYPE_LONG128)) Then
    WholeNumeric = TYPE_LONG128
  ElseIf ((LeftNumeric = NUMERIC_SMALL) And (RightNumeric = NUMERIC_SMALL)) Then
    WholeNumeric = NUMERIC_SMALL
  End If
End Function

'Returns the Numeric (modUnit) of + - * of two operands of these Numerics (VB6), a Date counted as a Double
'(SetNumeric gives + and - of one a Date).
Private Function CombinedNumeric(ByVal LeftNumeric As Long, ByVal RightNumeric As Long) As Long
  If (LeftNumeric = TYPE_DATE) Then LeftNumeric = TYPE_DOUBLE
  If (RightNumeric = TYPE_DATE) Then RightNumeric = TYPE_DOUBLE
  If ((LeftNumeric = TYPE_DOUBLE) Or (RightNumeric = TYPE_DOUBLE)) Then
    CombinedNumeric = TYPE_DOUBLE
  ElseIf (LeftNumeric = TYPE_SINGLE) Then
    If ((RightNumeric = TYPE_SINGLE) Or (RightNumeric = NUMERIC_SMALL)) Then CombinedNumeric = TYPE_SINGLE Else CombinedNumeric = TYPE_DOUBLE
  ElseIf (RightNumeric = TYPE_SINGLE) Then
    If (LeftNumeric = NUMERIC_SMALL) Then CombinedNumeric = TYPE_SINGLE Else CombinedNumeric = TYPE_DOUBLE
  Else
    CombinedNumeric = WholeNumeric(LeftNumeric, RightNumeric)
  End If
End Function

'Tells whether one of two operands' kinds of number (Numeric) is a Long128 and the other a Currency, which compare as
'Doubles (LANGUAGE.md, Long128).
Private Function IsLong128WithCurrency(ByVal LeftNumeric As Long, ByVal RightNumeric As Long) As Boolean
  IsLong128WithCurrency = (((LeftNumeric = TYPE_LONG128) And (RightNumeric = TYPE_CURRENCY)) Or ((LeftNumeric = TYPE_CURRENCY) And (RightNumeric = TYPE_LONG128)))
End Function

'Checks that UBE's library has the routines that turn a Single or Double into text and back (std-lib\Strings.bas):
'StringFromDouble, StringFromSingle, StringToDouble and StringToSingle. Token is where they are needed. Returns
'False after recording an error.
Private Function RequireFloatText(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If ((FindLibraryProcedure(Unit, "strings", "stringfromdouble") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringfromsingle") = 0) Or _
    (FindLibraryProcedure(Unit, "strings", "stringtodouble") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringtosingle") = 0)) Then
    SetErrorAt Unit, Token, "Text of a Single or Double needs the module Strings of UBE's library (with StringFromDouble, StringFromSingle, " & _
      "StringToDouble and StringToSingle), and the library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  RequireFloatText = True
End Function

'Checks that UBE's library has the routines that turn a Date into text and back (std-libDates.bas): StringFromDate
'and StringToDate. Token is where they are needed. Returns False after recording an error.
Private Function RequireDateText(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If ((FindLibraryProcedure(Unit, "dates", "stringfromdate") = 0) Or (FindLibraryProcedure(Unit, "dates", "stringtodate") = 0)) Then
    SetErrorAt Unit, Token, "Text of a Date needs the module Dates of UBE's library (with StringFromDate and StringToDate), and the library " & _
      "has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  RequireDateText = True
End Function

'Checks that UBE's library has the routines that turn a Currency into text and back (std-lib\Strings.bas):
'StringFromCurrency and StringToCurrency. Token is where they are needed. Returns False after recording an
'error.
Private Function RequireCurrencyText(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If ((FindLibraryProcedure(Unit, "strings", "stringfromcurrency") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringtocurrency") = 0)) Then
    SetErrorAt Unit, Token, "Text of a Currency needs the module Strings of UBE's library (with StringFromCurrency and StringToCurrency), " & _
      "and the library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  RequireCurrencyText = True
End Function

'Checks that UBE's library has the routines that turn a Long128 into text and back (std-lib\Strings.bas):
'StringFromLong128 and StringToLong128. Token is where they are needed. Returns False after recording an error.
Private Function RequireLong128Text(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If ((FindLibraryProcedure(Unit, "strings", "stringfromlong128") = 0) Or (FindLibraryProcedure(Unit, "strings", "stringtolong128") = 0)) Then
    SetErrorAt Unit, Token, "Text of a Long128 needs the module Strings of UBE's library (with StringFromLong128 and StringToLong128), " & _
      "and the library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  RequireLong128Text = True
End Function

'Sets what the value of an expression (its top node, Top; Kind: its VALUE_) is stored as (Wanted, modUnit) when
'it is stored into a variable or parameter of a type: a Single, Double or Currency as that, a Boolean as -1 for
'anything but 0 (VB6); a Boolean value into a Byte as 255 for True (VB6, measured; owner, 2026-12-13: "255, like
'VB6"); any other type takes a whole number.
Private Sub SetStoreWanted(Unit As SourceUnit, ByVal Top As Long, ByVal TypeCode As Long, ByVal Kind As Long)
  If (IsFloatType(TypeCode) Or (TypeCode = TYPE_BOOLEAN) Or (TypeCode = TYPE_CURRENCY) Or (TypeCode = TYPE_LONG128)) Then
    Unit.Nodes(Top).Wanted = TypeCode
  ElseIf ((TypeCode = TYPE_BYTE) And (Kind = VALUE_BOOLEAN)) Then
    Unit.Nodes(Top).Wanted = WANTED_BYTE_OF_BOOLEAN
  End If
End Sub

'Returns the first token of an expression: of its leftmost operand, for the operators written between two.
Private Function ExpressionStart(Unit As SourceUnit, ByVal Node As Long) As Long
  Do
    Select Case Unit.Nodes(Node).Kind
      Case NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE, NODE_INT_DIVIDE, NODE_MOD, NODE_COMPARE, NODE_CONCAT, NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP, NODE_POWER, _
        NODE_IS
        Node = Unit.Nodes(Node).FirstChild
      Case NODE_VARIANT_OPERATION
        'As its operator did (negation, Not, Len and the functions start at their own token).
        If (IsOneOperand(Unit.Nodes(Node).Extra) Or (Unit.Nodes(Node).Extra >= 1000)) Then Exit Do
        Node = Unit.Nodes(Node).FirstChild
      Case Else
        Exit Do
    End Select
  Loop
  ExpressionStart = FirstToken(Unit, Node)
End Function

'Tells whether a checked expression node is a String: a string in quotes, the name of a String variable or constant,
'an element of a String array, Strings joined (&), a string function's String or a String Function's.
Private Function IsStringNode(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If ((Unit.Nodes(Node).Kind = NODE_STRING) Or IsNewString(Unit, Node)) Then
    IsStringNode = True
  ElseIf (Unit.Nodes(Node).Kind = NODE_NAME) Then
    If (Unit.Nodes(Node).Link <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_DIM) Or (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_CONST) Then
        IsStringNode = (ReferenceType(Unit, Node) = TYPE_STRING)
      End If
    End If
  ElseIf ((Unit.Nodes(Node).Kind = NODE_INDEX) Or (Unit.Nodes(Node).Kind = NODE_MEMBER)) Then
    IsStringNode = (ReferenceType(Unit, Node) = TYPE_STRING)
  End If
End Function

'Checks that the Strings of the expression nodes First to Top (Kinds: from SetValueKind) stand only where UBE
'can use them so far: as the whole value stored in a String or of a call statement (Scope.StringValue), in
'Len or LenB, in &, in a comparison of two Strings, as an operand an operator reads as a number (TextRead), in VarPtr, as an argument of a string function (which
'checked where it takes one) or for a String parameter. Where a number is needed, a String is read as one where
'it stands (MarkTextRead, 0.0.280): as the whole expression of a condition, a For value, a bound of ReDim,
'Err.Number's value or Err.Raise's number (Reading: what a Variant there is read as, TextReadType), and as an
'index or dimension (IsIndexArgument). Returns False after recording an error.
Private Function CheckStringUses(Unit As SourceUnit, Scope As NameScope, ByVal First As Long, ByVal Top As Long, Kinds() As Long, ByVal Reading As Long) As Boolean
  Dim Users() As Long
  Dim Node As Long
  Dim Child As Long
  Dim User As Long
  Dim ReadType As Long
  Dim Allowed As Boolean

  'The node each node is a child of (0 for the top). A call's argument made after it (a default,
  'ArrangeNamedArguments; also between the written ones) is outside the expression and skipped.
  ReDim Users(First To Top) As Long
  For Node = First To Top
    Child = Unit.Nodes(Node).FirstChild
    Do While (Child <> 0)
      If ((Child >= First) And (Child < Node)) Then
        Users(Child) = Node
      ElseIf (Unit.Nodes(Node).Kind <> NODE_CALL) Then
        Exit Do
      End If
      Child = Unit.Nodes(Child).NextSibling
    Loop
  Next Node
  For Node = First To Top
    If ((Kinds(Node) = VALUE_STRING) And (Unit.Nodes(Node).Kind <> NODE_UNUSED)) Then
      User = Users(Node)
      If (User = 0) Then
        Allowed = ((Node = Scope.StringValue) Or (Node = Scope.StringTarget))
        If Not Allowed Then
          ReadType = TextReadType(Reading)
          If (ReadType <> 0) Then
            If Not MarkTextRead(Unit, Node, ReadType) Then Exit Function
            Scope.TopKind = VALUE_NUMBER
            Allowed = True
          End If
        End If
      ElseIf (Unit.Nodes(Node).TextRead <> 0) Then
        'Read as a number by its operator (ReadTextOperands).
        Allowed = True
      ElseIf IsIndexArgument(Unit, User, Users) Then
        If Not MarkTextRead(Unit, Node, TYPE_LONGLONG) Then Exit Function
        Allowed = True
      ElseIf ((Unit.Nodes(User).Kind = NODE_LEN) Or (Unit.Nodes(User).Kind = NODE_CONCAT) Or (Unit.Nodes(User).Kind = NODE_VARIANT_OPERATION)) Then
        'A Variant operation takes a String in a Variant of its own.
        Allowed = True
      ElseIf (Unit.Nodes(User).Kind = NODE_COMPARE) Then
        Allowed = (Unit.Nodes(User).Size = 1)
      ElseIf ((Unit.Nodes(User).Kind = NODE_ARGUMENT) And (Users(User) <> 0)) Then
        Select Case Unit.Nodes(Users(User)).Kind
          Case NODE_VARPTR, NODE_STRPTR, NODE_STRING_FUNCTION, NODE_MID_TARGET, NODE_VARIANT_OPERATION, NODE_ASM
            Allowed = True
          Case NODE_CALL
            'A String parameter of a procedure, or a ByVal number parameter that reads it (CheckArgumentKind).
            If (Unit.Nodes(User).Link <> 0) Then
              Allowed = ((Unit.Nodes(Unit.Nodes(User).Link).Flags = TYPE_STRING) Or (Unit.Nodes(User).Size = CONVERT_TO_NUMBER))
              'A Variant parameter takes a String too (CheckVariantArgument).
              If Not Allowed Then Allowed = IsVariantRecord(Unit, Unit.Nodes(Unit.Nodes(User).Link).Record)
            Else
              Allowed = False
            End If
          Case Else
            Allowed = False
        End Select
      Else
        Allowed = False
      End If
      If Not Allowed Then
        If (Unit.Nodes(Node).Kind = NODE_STRING) Then
          SetErrorAt Unit, Unit.Nodes(Node).Token, "A string in quotes is refused here: " & STRING_USES
        ElseIf (Unit.Nodes(Node).Kind = NODE_NAME) Then
          SetErrorAt Unit, FirstToken(Unit, Node), TokenText(Unit, Unit.Nodes(Node).Token) & " is a String, refused here: " & STRING_USES
        Else
          SetErrorAt Unit, ExpressionStart(Unit, Node), "This gives a String, refused here: " & STRING_USES
        End If
        Exit Function
      End If
      If Not RequireStrings(Unit, Scope, ExpressionStart(Unit, Node)) Then Exit Function
      'One read where it stands is not read later.
      If ((User <> 0) And (Unit.Nodes(Node).TextRead >= 0)) Then MarkCopiedRead Unit, Node, User, Users
    End If
  Next Node
  CheckStringUses = True
End Function

'Returns the type a String that is a whole expression is read as where a number is needed (CheckStringUses), from
'what a Variant there is read as (Reading: Scope.VariantRead): a Boolean for a condition (If, ElseIf, Do, Loop,
'While), else that number type (a For value: its counter's; a bound of ReDim: a LongLong; Err.Number's value and
'Err.Raise's number: a Long). 0 where no number is read.
Private Function TextReadType(ByVal Reading As Long) As Long
  Select Case Reading
    Case READ_VARIANT_CONDITION
      TextReadType = TYPE_BOOLEAN
    Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_LONGPTR, TYPE_BOOLEAN, TYPE_SINGLE, TYPE_DOUBLE, TYPE_CURRENCY, TYPE_DATE, TYPE_LONG128
      TextReadType = Reading
  End Select
End Function

'Tells whether the user of an expression node (User; Users: each node's user, CheckStringUses) is an argument that
'is an index or a dimension: of an array's element (NODE_INDEX), of the array a Variant holds (VariantItem and the
'steps of a store), the dimension of LBound or UBound (NODE_ARRAY_BOUND, whose array argument is no longer used),
'or where the Mid statement starts or how many characters it changes (NODE_MID_TARGET, after its String).
Private Function IsIndexArgument(Unit As SourceUnit, ByVal User As Long, Users() As Long) As Boolean
  Dim Owner As Long

  If (Unit.Nodes(User).Kind <> NODE_ARGUMENT) Then Exit Function
  Owner = Users(User)
  If (Owner = 0) Then Exit Function
  Select Case Unit.Nodes(Owner).Kind
    Case NODE_INDEX, NODE_ARRAY_BOUND
      IsIndexArgument = True
    Case NODE_MID_TARGET
      IsIndexArgument = (User <> Unit.Nodes(Owner).FirstChild)
    Case NODE_VARIANT_OPERATION
      Select Case Unit.Nodes(Owner).Extra
        Case VARIANT_ITEM, VARIANT_ITEM_STORE, VARIANT_ITEM_PLACE, VARIANT_ITEM_LINK, VARIANT_ITEM_TEXT
          IsIndexArgument = True
      End Select
  End Select
End Function

'Marks a String expression node (Node) that stands where a number is needed (TextReadType, IsIndexArgument) to be
'read as a ReadType where it stands when the program runs, as a store into a ReadType reads it (owner, 2026-12-20:
'text where a number is needed works as in VB6; text that is none is error 13, a number too large error 6, and
'the statement fails; under Resume Next a condition counts as False): an index "2.5" is 2, a condition "12" True
'and "0" False. A Date is read as a date's text or a number of days, as an operator with a Date reads it (VB6,
'measured 2026-12-20: For D = "1" To "2" gives the days 1 and 2). Its TextRead is minus ReadType, its Numeric that type's
'(modEmit: EmitTextRead). Checks that the library has the routine. Returns False after recording an error.
Private Function MarkTextRead(Unit As SourceUnit, ByVal Node As Long, ByVal ReadType As Long) As Boolean
  If (ReadType = TYPE_DATE) Then
    If Not RequireDateOrDaysText(Unit, ExpressionStart(Unit, Node)) Then Exit Function
  ElseIf IsFloatType(ReadType) Then
    If Not RequireFloatText(Unit, ExpressionStart(Unit, Node)) Then Exit Function
  ElseIf (ReadType = TYPE_CURRENCY) Then
    If Not RequireCurrencyText(Unit, ExpressionStart(Unit, Node)) Then Exit Function
  ElseIf (ReadType = TYPE_LONG128) Then
    If Not RequireLong128Text(Unit, ExpressionStart(Unit, Node)) Then Exit Function
  End If
  Unit.Nodes(Node).TextRead = -ReadType
  Unit.Nodes(Node).Numeric = NumericOfType(ReadType)
  MarkTextRead = True
End Function

'Checks that UBE's library has Dates.StringToDateOrDays, which reads text as a date or a number of days (Token: where
'it is needed). Returns False after recording an error.
Private Function RequireDateOrDaysText(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If (FindLibraryProcedure(Unit, "dates", "stringtodateordays") = 0) Then
    SetErrorAt Unit, Token, "Text with a Date needs StringToDateOrDays in the module Dates of UBE's library, " & _
      "and the library has none or an older one. Use the library that comes with this version of UBE."
    Exit Function
  End If
  RequireDateOrDaysText = True
End Function

'Marks a String variable or element that is read (Node) as READ_COPIED when a procedure is called after it is
'read and before its value is used (by User, or by the string function User is an argument of): the call
'may change or free it, so it is read as a copy of its own (IsNewString). A String is read where it stands,
'left to right; VB6 reads the freed characters instead (measured 2026-12-09: G & Change(), where Change sets G,
'gave "cc").
Private Sub MarkCopiedRead(Unit As SourceUnit, ByVal Node As Long, ByVal User As Long, Users() As Long)
  Dim Other As Long
  Dim Found As Long

  If (Unit.Nodes(Node).Kind = NODE_NAME) Then
    If (Unit.Nodes(Node).Link = 0) Then Exit Sub
    If (Unit.Nodes(Unit.Nodes(Node).Link).Kind <> NODE_DIM) Then Exit Sub
  ElseIf ((Unit.Nodes(Node).Kind <> NODE_INDEX) And (Unit.Nodes(Node).Kind <> NODE_MEMBER)) Then
    Exit Sub
  End If
  If (Unit.Nodes(User).Kind = NODE_ARGUMENT) Then
    If (Users(User) <> 0) Then
      If (Unit.Nodes(Users(User)).Kind = NODE_STRING_FUNCTION) Then User = Users(User)
    End If
  End If
  For Other = (Node + 1) To (User - 1)
    Select Case Unit.Nodes(Other).Kind
      Case NODE_CALL, NODE_NAME
        Found = Unit.Nodes(Other).Link
        If (Found <> 0) Then
          If IsProcedure(Unit, Found) Then
            Unit.Nodes(Node).Size = READ_COPIED
            Exit Sub
          End If
        End If
    End Select
  Next Other
End Sub

'Records that a whole array (DimNode; Node: its name, or members whose last one it is) stands where a value
'is needed (VB6: Type mismatch).
Private Sub ReportWholeArray(Unit As SourceUnit, ByVal Node As Long, ByVal DimNode As Long)
  Dim Token As Long

  If (Unit.Nodes(Node).Kind = NODE_MEMBER) Then Token = Unit.Nodes(Node).Extra Else Token = Unit.Nodes(Node).Token
  If IsInAsmLine(Unit, Token) Then
    'Named in an Asm block (CheckAsm), where no element can be written.
    SetErrorAt Unit, FirstToken(Unit, Node), "In Asm, " & TokenText(Unit, Token) & " is a whole array, which has no single place; take the address of an " & _
      "element with VarPtr before the block."
    Exit Sub
  End If
  SetErrorAt Unit, FirstToken(Unit, Node), TokenText(Unit, Token) & " is an array; use one of its elements, as in " & _
    FirstElement(Unit, DimNode, Token) & " (VB6: Type mismatch)."
End Sub

'Checks With <object or record> and sets up its place (its first child, the With's Link), which the names
'inside that start with a dot read through their hidden name (FindVariable): an object is held there, with a
'reference of its own until End With (VB6, measured: Set K = Nothing inside does not end it; Nothing is no
'error until a member is used, 91); a Variant is copied there (its object held; its members are found when
'the program runs; a number or Empty is 424 at the member, VB6); a record that is a variable, a member of one
'or an array's element is used itself, so the block sees later changes to it (VB6, measured): the place holds
'its address (PLACE_ADDRESS); a Function's record (also members after the call) is copied there once. Returns
'False after recording an error.
Private Function CheckWith(Unit As SourceUnit, Scope As NameScope, ByVal WithNode As Long) As Boolean
  Dim Top As Long
  Dim Place As Long
  Dim IsVariable As Boolean

  Top = Unit.Nodes(WithNode).Extra
  Scope.RecordValue = Top
  Scope.TakesObject = True
  'A String is let through, to get the message below that With takes none (until 0.0.282 it got the message for a
  'String where a number is needed).
  Scope.StringValue = Top
  CheckWith = CheckExpression(Unit, Scope, Unit.Nodes(WithNode).Flags, Top)
  Scope.RecordValue = 0
  Scope.StringValue = 0
  If Not CheckWith Then Exit Function
  CheckWith = False
  Place = Unit.Nodes(WithNode).FirstChild
  Unit.Nodes(WithNode).Link = Place
  If IsObjectValue(Unit, Top) Then
    Unit.Nodes(Place).Flags = TYPE_OBJECT
    Unit.Nodes(Place).Record = ObjectClass(Unit, Top)
    CheckWith = True
    Exit Function
  End If
  If (Unit.Nodes(Top).Kind = NODE_VARIANT_OPERATION) Then
    If IsCheckedLateVariant(Unit, Top) Then
      'An element of the array a Variant holds (V(0)) is read into the place, a Variant of its own: V(0) keeps
      'its value (owner, 2026-12-15; VB6 empties V(0) when the With starts).
      Unit.Nodes(Place).Flags = TYPE_RECORD
      Unit.Nodes(Place).Record = FindVariantRecord(Unit)
      CheckWith = True
      Exit Function
    End If
  End If
  If ((Unit.Nodes(Top).Kind <> NODE_NAME) And (Unit.Nodes(Top).Kind <> NODE_CALL) And (Unit.Nodes(Top).Kind <> NODE_MEMBER) And _
      (Unit.Nodes(Top).Kind <> NODE_INDEX)) Then
    ReportWithObject Unit, WithNode
    Exit Function
  End If
  If (ReferenceType(Unit, Top) <> TYPE_RECORD) Then
    ReportWithObject Unit, WithNode
    Exit Function
  End If
  Unit.Nodes(Place).Flags = TYPE_RECORD
  Unit.Nodes(Place).Record = ReferenceRecord(Unit, Top)
  If IsVariantRecord(Unit, Unit.Nodes(Place).Record) Then
    'A Variant is copied.
  Else
    If (Unit.Nodes(Top).Kind = NODE_NAME) Then IsVariable = (Unit.Nodes(Unit.Nodes(Top).Link).Kind = NODE_DIM)
    If (IsVariable Or IsElement(Unit, Top)) Then Unit.Nodes(Place).Link = PLACE_ADDRESS
  End If
  CheckWith = True
End Function

'Records that a With's value is no object or record; the message points at it.
Private Sub ReportWithObject(Unit As SourceUnit, ByVal WithNode As Long)
  SetErrorAt Unit, (Unit.Nodes(WithNode).Token + 1), "With needs an object or a record here: a variable, a member, an element or a Function's " & _
    "value of a class, Object, Variant or Type (VB6: With object must be user-defined type, Object, or Variant)."
End Sub

'Tells whether a name, call or assignment target starts with a dot (.L inside a With block): its first token is
'the With's hidden name.
Private Function IsWithName(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Qualifier <> 0) Then IsWithName = (Unit.Tokens(Unit.Nodes(Node).Qualifier).Length = 0)
End Function

'Checks Len(X) or LenB(X), X already checked, and works out its size (VB6, measured): X must be a variable, a
'member, or a record a Function returns; Len and LenB of a record are its size as laid out on 64 bits (owner,
'2026-12-20: "The 64-bit size"; VB6's Len adds its members' 32-bit sizes). X is never worked out (VB6 does
'not call the Function), so its nodes become NODE_UNUSED. Returns False after recording an error.
Private Function CheckLen(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Argument As Long
  Dim IsVariable As Boolean
  Dim TypeCode As Long
  Dim Other As Long
  Dim Units() As Long

  Argument = Unit.Nodes(Node).FirstChild
  If IsStringNode(Unit, Argument) Then
    If ((Unit.Nodes(Argument).Kind = NODE_NAME) Or (Unit.Nodes(Argument).Kind = NODE_INDEX) Or (Unit.Nodes(Argument).Kind = NODE_MEMBER)) Then
      'A String's length is known only when the program runs: its variable (element, member) stays to be read.
      Unit.Nodes(Node).Size = -1
      CheckLen = True
      Exit Function
    End If
    'A string in quotes: its UTF-16 characters, two bytes each for LenB.
    Unit.Nodes(Node).Size = StringUnits(Unit, Unit.Nodes(Argument).Token, Units)
    If (Unit.Nodes(Node).Flags = 1) Then Unit.Nodes(Node).Size = (Unit.Nodes(Node).Size * 2&)
    Unit.Nodes(Argument).Kind = NODE_UNUSED
    CheckLen = True
    Exit Function
  End If
  Select Case Unit.Nodes(Argument).Kind
    Case NODE_NAME
      If (Unit.Nodes(Argument).Link <> 0) Then
        If (Unit.Nodes(Unit.Nodes(Argument).Link).Kind = NODE_DIM) Then
          IsVariable = True
        ElseIf IsProcedure(Unit, Unit.Nodes(Argument).Link) Then
          IsVariable = (ReferenceType(Unit, Argument) = TYPE_RECORD)
        End If
      End If
    Case NODE_CALL
      IsVariable = (ReferenceType(Unit, Argument) = TYPE_RECORD)
    Case NODE_MEMBER, NODE_INDEX
      IsVariable = True
  End Select
  If Not IsVariable Then
    'The token after Len( is where X starts.
    SetErrorAt Unit, (Unit.Nodes(Node).Token + 2), TokenText(Unit, Unit.Nodes(Node).Token) & " gives the size of a variable, a member or a record; " & _
      "this is a value that is worked out (VB6: Variable required - can't assign to this expression)."
    Exit Function
  End If
  TypeCode = ReferenceType(Unit, Argument)
  If (TypeCode = TYPE_RECORD) Then
    If IsVariantRecord(Unit, ReferenceRecord(Unit, Argument)) Then
      'VB6 gives the length of its value as text; reading a Variant comes later.
      SetErrorAt Unit, (Unit.Nodes(Node).Token + 2), TokenText(Unit, Unit.Nodes(Node).Token) & " of a Variant is not supported yet."
      Exit Function
    End If
  End If
  If (TypeCode <> TYPE_RECORD) Then
    Unit.Nodes(Node).Size = (TypeBits(TypeCode) \ 8)
  Else
    Unit.Nodes(Node).Size = Unit.Nodes(ReferenceRecord(Unit, Argument)).Size
  End If
  For Other = Unit.Nodes(Node).Extra To (Node - 1)
    Unit.Nodes(Other).Kind = NODE_UNUSED
  Next Other
  CheckLen = True
End Function

'Checks that a number of an expression that ends at Top fits in a Long128; the largest negative one only
'right after a minus sign. Returns False after recording an error.
Private Function CheckNumber(Unit As SourceUnit, ByVal Node As Long, ByVal Top As Long) As Boolean
  CheckNumber = CheckNumberValue(Unit, Node, Top, NumberValue(Unit, Node))
End Function

'Tells whether Node is the number one beyond the largest Long128 (allowed only after a minus sign, CheckNumberValue).
Private Function IsSmallestLong128Number(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Value As String
  Dim TypeCode As Long

  If (Node = 0) Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_NUMBER) Then Exit Function
  If (Len(ReadNumber(NumberText(Unit, Node), Value, TypeCode)) > 0) Then Exit Function
  IsSmallestLong128Number = (Value = TypeSmallestMagnitude(TYPE_LONG128))
End Function

'CheckNumber for a number whose value (decimal text, NumberValue) is already known.
Private Function CheckNumberValue(Unit As SourceUnit, ByVal Node As Long, ByVal Top As Long, ByVal Value As String) As Boolean
  Dim Negated As Boolean

  If (Node < Top) Then Negated = ((Unit.Nodes(Node + 1).Kind = NODE_NEGATE) And (Unit.Nodes(Node + 1).FirstChild = Node))
  'Hex, octal and numbers with a type character were checked when read; a negative one is hex or octal.
  If (Left$(Value, 1) <> "-") Then
    If Not DigitsFit(Value, Negated, TypeLargest(TYPE_LONG128), TypeSmallestMagnitude(TYPE_LONG128)) Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, "The number " & Shortened(Value) & " is too large: whole numbers go from " & _
        TypeSmallest(TYPE_LONG128) & " to " & TypeLargest(TYPE_LONG128) & " (a Long128)."
      Exit Function
    End If
  End If
  CheckNumberValue = True
End Function

'Works out a constant's value (NODE_CONST) from its expression as a program would (64 bits, VB6's
'operators) and checks that it fits the constant's type; a constant without a type gets the type of its value,
'as in VB6. Its expression may use numbers, True, False, strings in quotes and constants: those above it in
'its procedure or module, and Public ones of other modules. Strings may be joined (&, also with numbers and
'Booleans as a program joins them; + of two Strings) and compared, and in any other operator a String is read as a
'number as a program reads it (ConstantTextOperand; VB6 the same, measured 2026-12-20: Const K = "1" + 5 is 6); a
'String's value is "$" and its UTF-16 characters (IsConstantString). The default of an Optional parameter may
'also call some built-in functions, and use Len (ConstantCall). A constant without a type gets the type a program
'gives its value in a Variant (VariantKindOf; VB6 types it the same way, measured 2026-12-18): a number written
'with a type character that type (5& a Long), a typed constant its type, Booleans joined by Not, And and the like
'a Boolean, a whole number the largest type of its operands; one that does not fit it, the next larger that holds
'it (VB6 refuses it: Overflow). When one of those has no value yet, the constant is left without one
'(EvaluateConstants tries again). A String constant can be as long as the memory allows (T45 item 9, 0.0.295; until
'then at most 1048576 characters): when the compiler runs out of memory working it out, that is the constant's error
'(its handler below). Returns False after recording an error.
Private Function EvaluateConstant(Unit As SourceUnit, Scope As NameScope, ByVal Constant As Long) As Boolean
  Dim Values() As String
  Dim Kinds() As Long
  Dim Types() As Long
  Dim LeftType As Long
  Dim RightType As Long
  Dim Top As Long
  Dim Node As Long
  Dim Found As Long
  Dim Overflow As Boolean
  Dim Failed As Boolean
  Dim Quotient As String
  Dim Remainder As String
  Dim LeftValue As String
  Dim RightValue As String
  Dim LeftKind As Long
  Dim RightKind As Long
  Dim Wrong As Long
  Dim TypeCode As Long
  Dim IsReason As Boolean
  Dim Numerics() As Long
  Dim LeftNumeric As Long
  Dim RightNumeric As Long
  Dim Numeric As Long
  Dim Code As Long
  Dim Text As String
  Dim Body As String

  If (Unit.Nodes(Constant).Kind = NODE_CONST) Then
    If ((Unit.Nodes(Constant).Record <> 0) And (Unit.Nodes(Constant).Extra = 0)) Then
      EvaluateConstant = EvaluateNextMember(Unit, Constant)
      Exit Function
    End If
  End If
  Top = Unit.Nodes(Constant).Extra
  For Node = (Constant + 1) To Top
    'Len and VarPtr come after their variable; they are the reason, not the variable. A default may use Len
    'of a String (VB6, measured 2026-12-18).
    IsReason = (Unit.Nodes(Node).Kind = NODE_LEN)
    If IsReason Then IsReason = Not IsDefaultValue(Unit, Constant)
    If (Unit.Nodes(Node).Kind = NODE_CALL) Then IsReason = ((MemoryKind(Unit, Unit.Nodes(Node).Token, TypeCode) = NODE_VARPTR) Or (MemoryKind(Unit, Unit.Nodes(Node).Token, TypeCode) = NODE_STRPTR))
    If IsReason Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, ValueOwner(Unit, Constant, True) & " cannot use " & TokenText(Unit, Unit.Nodes(Node).Token) & _
        "; it can only use numbers and other constants (VB6: Constant expression required)."
      Exit Function
    End If
  Next Node
  ReDim Values((Constant + 1) To Top) As String
  ReDim Kinds((Constant + 1) To Top) As Long
  ReDim Numerics((Constant + 1) To Top) As Long
  ReDim Types((Constant + 1) To Top) As Long
  For Node = (Constant + 1) To Top
    LeftValue = ""
    RightValue = ""
    LeftKind = VALUE_NUMBER
    RightKind = VALUE_NUMBER
    LeftNumeric = 0
    RightNumeric = 0
    LeftType = 0
    RightType = 0
    If (Unit.Nodes(Node).FirstChild <> 0) Then
      If Not CopyConstantText(Unit, Constant, Values(Unit.Nodes(Node).FirstChild), LeftValue) Then Exit Function
      LeftKind = Kinds(Unit.Nodes(Node).FirstChild)
      LeftNumeric = Numerics(Unit.Nodes(Node).FirstChild)
      LeftType = Types(Unit.Nodes(Node).FirstChild)
    End If
    If (Unit.Nodes(Node).LastChild <> 0) Then
      If Not CopyConstantText(Unit, Constant, Values(Unit.Nodes(Node).LastChild), RightValue) Then Exit Function
      RightKind = Kinds(Unit.Nodes(Node).LastChild)
      RightNumeric = Numerics(Unit.Nodes(Node).LastChild)
      RightType = Types(Unit.Nodes(Node).LastChild)
    End If
    'A value is read only here, by its operator: the operands' own copies are given up, so a long String is held once
    'less while the constant is worked out (T45 item 9, 0.0.295).
    If (Unit.Nodes(Node).FirstChild <> 0) Then Values(Unit.Nodes(Node).FirstChild) = ""
    If (Unit.Nodes(Node).LastChild <> 0) Then Values(Unit.Nodes(Node).LastChild) = ""
    Kinds(Node) = VALUE_NUMBER
    'A String in an operator is read as a number, as a program reads it when it runs (ConstantTextOperand).
    If Not ConstantTextOperand(Unit, Constant, Node, True, LeftValue, LeftKind, LeftNumeric, LeftType, RightKind, RightNumeric) Then Exit Function
    If Not ConstantTextOperand(Unit, Constant, Node, False, RightValue, RightKind, RightNumeric, RightType, LeftKind, LeftNumeric) Then Exit Function
    'A Single, Double (its value: its bits, FloatBits) or Currency (its 1/10000ths) is rounded to a whole number
    'for the operators that work on whole numbers, as in a program (2.5 is 2); & joins its text as CStr writes
    'it, as it does of a Date.
    Select Case Unit.Nodes(Node).Kind
      Case NODE_INT_DIVIDE, NODE_MOD, NODE_NOT, NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        If IsFloatType(LeftNumeric) Then
          If Not ConstantWhole(Unit, Constant, Unit.Nodes(Node).FirstChild, LeftValue) Then Exit Function
          LeftNumeric = 0
        ElseIf (LeftNumeric = TYPE_CURRENCY) Then
          LeftValue = CurrencyRounded(LeftValue)
          LeftNumeric = 0
        End If
        If IsFloatType(RightNumeric) Then
          If Not ConstantWhole(Unit, Constant, Unit.Nodes(Node).LastChild, RightValue) Then Exit Function
          RightNumeric = 0
        ElseIf (RightNumeric = TYPE_CURRENCY) Then
          RightValue = CurrencyRounded(RightValue)
          RightNumeric = 0
        End If
      Case NODE_CONCAT
        If (LeftNumeric = TYPE_CURRENCY) Then
          LeftValue = "$" & CurrencyText(LeftValue)
          LeftKind = VALUE_STRING
        End If
        If (RightNumeric = TYPE_CURRENCY) Then
          RightValue = "$" & CurrencyText(RightValue)
          RightKind = VALUE_STRING
        End If
        'A Single, Double or Date joins its text as CStr writes it in a program (0.0.235, a Date 0.0.236).
        If IsFloatType(LeftNumeric) Then
          LeftValue = ConstantNumberText(LeftValue, LeftNumeric, LeftKind)
          LeftKind = VALUE_STRING
        End If
        If IsFloatType(RightNumeric) Then
          RightValue = ConstantNumberText(RightValue, RightNumeric, RightKind)
          RightKind = VALUE_STRING
        End If
    End Select
    If ((LeftKind = VALUE_STRING) Or (RightKind = VALUE_STRING)) Then
      'What is left with a String: &, + and comparisons of two Strings (an operator read the others as numbers above).
      If (LeftKind = VALUE_STRING) Then Wrong = Unit.Nodes(Node).FirstChild Else Wrong = Unit.Nodes(Node).LastChild
      Select Case Unit.Nodes(Node).Kind
        Case NODE_CONCAT, NODE_ARGUMENT, NODE_CALL, NODE_LEN, NODE_ADD, NODE_COMPARE
          'A call and Len take their String themselves (ConstantCall).
        Case Else
          SetErrorAt Unit, ExpressionStart(Unit, Wrong), "This is a String; in " & ValueOwner(Unit, Constant, False) & " a String can only be " & _
            "joined (&), compared or used in an operator (VB6: Type mismatch)."
          Exit Function
      End Select
    End If
    'The kind of number it gives (Numeric, as SetNumeric works it out for a program); a Single, Double or
    'Currency operation works on its operands made that type. With a Currency (VB6, measured 2026-12-11): + and -
    'give a Currency, * too unless the other is a Single or Double (a Double), / a Double; comparisons are done
    'as Currency, but with a Long128 as Doubles (LANGUAGE.md, Long128).
    Numeric = 0
    Select Case Unit.Nodes(Node).Kind
      Case NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE
        Numeric = CombinedNumeric(LeftNumeric, RightNumeric)
        If ((LeftNumeric = TYPE_CURRENCY) Or (RightNumeric = TYPE_CURRENCY)) Then
          If ((Unit.Nodes(Node).Kind <> NODE_MULTIPLY) Or Not (IsFloatType(LeftNumeric) Or IsFloatType(RightNumeric))) Then Numeric = TYPE_CURRENCY
        End If
        If ((Unit.Nodes(Node).Kind = NODE_DIVIDE) And Not IsFloatType(Numeric)) Then Numeric = TYPE_DOUBLE
        'With a Date as in a program (SetNumeric): + and - give a Date, but Date - Date a Double; * and / a
        'Double. Worked out as Doubles (a Date is one); a Date result must be a date (IsConstantDateFine).
        If ((LeftNumeric = TYPE_DATE) Or (RightNumeric = TYPE_DATE)) Then
          Numeric = TYPE_DOUBLE
          If (Unit.Nodes(Node).Kind = NODE_ADD) Then
            Numeric = TYPE_DATE
          ElseIf (Unit.Nodes(Node).Kind = NODE_SUBTRACT) Then
            If Not ((LeftNumeric = TYPE_DATE) And (RightNumeric = TYPE_DATE)) Then Numeric = TYPE_DATE
          End If
        End If
      Case NODE_COMPARE
        Numeric = CombinedNumeric(LeftNumeric, RightNumeric)
        If (((LeftNumeric = TYPE_SINGLE) And (RightNumeric = TYPE_DOUBLE)) Or ((LeftNumeric = TYPE_DOUBLE) And (RightNumeric = TYPE_SINGLE))) Then Numeric = TYPE_SINGLE
        If ((LeftNumeric = TYPE_CURRENCY) Or (RightNumeric = TYPE_CURRENCY)) Then Numeric = TYPE_CURRENCY
        If (IsLong128WithCurrency(LeftNumeric, RightNumeric)) Then Numeric = TYPE_DOUBLE
      Case NODE_POWER
        Numeric = TYPE_DOUBLE
      Case NODE_NEGATE
        Numeric = LeftNumeric
      Case NODE_INT_DIVIDE, NODE_MOD, NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        Numeric = WholeNumeric(LeftNumeric, RightNumeric)
      Case NODE_NOT
        Numeric = WholeNumeric(LeftNumeric, LeftNumeric)
    End Select
    If (IsFloatType(Numeric) And (LeftKind <> VALUE_STRING) And (Unit.Nodes(Node).Kind <> NODE_NEGATE)) Then
      If Not ConstantFloat(Unit, Constant, Unit.Nodes(Node).FirstChild, LeftValue, LeftNumeric, Numeric) Then Exit Function
      If Not ConstantFloat(Unit, Constant, Unit.Nodes(Node).LastChild, RightValue, RightNumeric, Numeric) Then Exit Function
    ElseIf ((Numeric = TYPE_CURRENCY) And (Unit.Nodes(Node).Kind = NODE_COMPARE)) Then
      'Compared exactly, as a program compares them (SetNumeric): a whole number of 32 or 64 bits is made
      'ten-thousandths without the Currency's range (0.0.301), a Single or Double its ten-thousandths rounded half to
      'even, or just beyond the range on its side when it is beyond it (VB6, measured 2026-12-24, scratchpad
      't301\fix2\vb6\q1a: Const K = (1@ < 1E+20) is True, (0@ < 0.00001) False).
      If (LeftNumeric = 0) Then
        LeftValue = WholeMultiply(LeftValue, WholeFromDecimal("10000", Overflow), Overflow)
      ElseIf IsFloatType(LeftNumeric) Then
        LeftValue = WholeFromDecimal(FloatCurrencyOrderText(LeftValue), Overflow)
      ElseIf Not ConstantCurrency(Unit, Constant, Unit.Nodes(Node).FirstChild, LeftValue, LeftNumeric) Then
        Exit Function
      End If
      If (RightNumeric = 0) Then
        RightValue = WholeMultiply(RightValue, WholeFromDecimal("10000", Overflow), Overflow)
      ElseIf IsFloatType(RightNumeric) Then
        RightValue = WholeFromDecimal(FloatCurrencyOrderText(RightValue), Overflow)
      ElseIf Not ConstantCurrency(Unit, Constant, Unit.Nodes(Node).LastChild, RightValue, RightNumeric) Then
        Exit Function
      End If
    ElseIf ((Numeric = TYPE_CURRENCY) And (Unit.Nodes(Node).Kind <> NODE_NEGATE)) Then
      If Not ConstantCurrency(Unit, Constant, Unit.Nodes(Node).FirstChild, LeftValue, LeftNumeric) Then Exit Function
      If Not ConstantCurrency(Unit, Constant, Unit.Nodes(Node).LastChild, RightValue, RightNumeric) Then Exit Function
    End If
    Select Case Unit.Nodes(Node).Kind
      Case NODE_NUMBER
        Call ReadNumber(NumberText(Unit, Node), Text, Code)
        If Not CheckNumberValue(Unit, Node, Top, Text) Then Exit Function
        If (Text = TypeSmallestMagnitude(TYPE_LONG128)) Then
          'One beyond the largest Long128, which CheckNumberValue allows only after a minus sign: the smallest Long128
          'here, whose minus sign (NODE_NEGATE) then leaves it as it is, as a program takes it.
          Values(Node) = WholeFromDecimal(TypeSmallest(TYPE_LONG128), Overflow)
        Else
          Values(Node) = WholeFromDecimal(Text, Overflow)
        End If
        If (Code = TYPE_INTEGER) Then Numeric = NUMERIC_SMALL
        If (Code = TYPE_LONG128) Then Numeric = TYPE_LONG128
        Types(Node) = Code
      Case NODE_FLOAT
        If IsCurrencyText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
          'Its 1/10000ths (the lexer checked that it fits).
          Call CurrencyValue(TokenText(Unit, Unit.Nodes(Node).Token), Text)
          Values(Node) = WholeFromDecimal(Text, Overflow)
          Numeric = TYPE_CURRENCY
        ElseIf IsDateText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
          'A Date: its bits, as a Double's (the lexer checked it).
          Call DateLiteralValue(TokenText(Unit, Unit.Nodes(Node).Token), Values(Node))
          Numeric = TYPE_DATE
        Else
          Text = FloatBits(TokenText(Unit, Unit.Nodes(Node).Token), Values(Node))
          If (Len(Text) > 0) Then
            SetErrorAt Unit, Unit.Nodes(Node).Token, Text
            Exit Function
          End If
          If IsSingleText(TokenText(Unit, Unit.Nodes(Node).Token)) Then Numeric = TYPE_SINGLE Else Numeric = TYPE_DOUBLE
        End If
      Case NODE_BOOLEAN
        Values(Node) = WholeFromBoolean(Unit.Nodes(Node).Flags <> 0)
        Kinds(Node) = VALUE_BOOLEAN
        Numeric = NUMERIC_SMALL
        Types(Node) = TYPE_BOOLEAN
      Case NODE_NAME
        If IsTypedEmpty(Unit, Constant, Node) Then
          'Empty alone as a typed constant's, an Enum member's or a bound's value: that type's empty value, 0, "" or
          'False (VB6, measured 2026-12-21: Const L As Long = Empty is 0, As String "", As Boolean False; Enum B =
          'Empty is 0, the next member 1; Dim A(Empty To 2) has LBound 0).
          If (Unit.Nodes(Constant).Flags = TYPE_STRING) Then
            Values(Node) = "$"
            Kinds(Node) = VALUE_STRING
          Else
            Values(Node) = WholeZero()
          End If
        Else
          Found = FindConstant(Unit, Scope, Constant, Node)
          If (Found = 0) Then Exit Function
          If (Len(Unit.Nodes(Found).Value) = 0) Then
            'A constant whose value is not known yet (it waits for another module's): try again once it is.
            Unit.Nodes(Constant).Origin = Found
            EvaluateConstant = True
            Exit Function
          End If
          Unit.Nodes(Node).Link = Found
          If Not CopyConstantText(Unit, Constant, Unit.Nodes(Found).Value, Values(Node)) Then Exit Function
          If (Unit.Nodes(Found).Flags = TYPE_STRING) Then
            Kinds(Node) = VALUE_STRING
          ElseIf (Unit.Nodes(Found).Flags = TYPE_BOOLEAN) Then
            Kinds(Node) = VALUE_BOOLEAN
          End If
          Numeric = NumericOfType(Unit.Nodes(Found).Flags)
          Types(Node) = WholeTypeOf(Unit.Nodes(Found).Flags)
        End If
      Case NODE_STRING
        Values(Node) = StringTokenValue(Unit, Unit.Nodes(Node).Token)
        Kinds(Node) = VALUE_STRING
      Case NODE_CONCAT
        If (LeftKind = VALUE_NUMBER) Then Wrong = Unit.Nodes(Node).FirstChild Else Wrong = Unit.Nodes(Node).LastChild
        If ((LeftKind = VALUE_NUMBER) Or (RightKind = VALUE_NUMBER)) Then
          'The number's value (Wrong's, given up above).
          If (LeftKind = VALUE_NUMBER) Then Text = LeftValue Else Text = RightValue
          If Not WholeIsBetween(Text, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG)) Then
            SetErrorAt Unit, ExpressionStart(Unit, Wrong), "A number joined with & must fit a LongLong (a program gives error 6, Overflow)."
            Exit Function
          End If
          If ((LeftKind = VALUE_NUMBER) And (RightKind = VALUE_NUMBER)) Then
            If Not WholeIsBetween(RightValue, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG)) Then
              SetErrorAt Unit, ExpressionStart(Unit, Unit.Nodes(Node).LastChild), "A number joined with & must fit a LongLong (a program gives error " & _
                "6, Overflow)."
              Exit Function
            End If
          End If
        End If
        If (LeftKind <> VALUE_STRING) Then LeftValue = ConstantPiece(LeftValue, LeftKind)
        If (RightKind <> VALUE_STRING) Then RightValue = ConstantPiece(RightValue, RightKind)
        If Not JoinConstantText(Unit, Constant, LeftValue, RightValue, Values(Node)) Then Exit Function
        Kinds(Node) = VALUE_STRING
      Case NODE_ARGUMENT
        'An argument of a call: its value, which the call takes (ConstantCall checks how it is written).
        If Not CopyConstantText(Unit, Constant, LeftValue, Values(Node)) Then Exit Function
        Kinds(Node) = LeftKind
        Numeric = LeftNumeric
        Types(Node) = LeftType
      Case NODE_CALL
        If Not ConstantCall(Unit, Scope, Constant, Node, LeftValue, LeftKind, LeftNumeric, LeftType) Then Exit Function
        If Not CopyConstantText(Unit, Constant, LeftValue, Values(Node)) Then Exit Function
        Kinds(Node) = LeftKind
        Numeric = LeftNumeric
        Types(Node) = LeftType
      Case NODE_LEN
        'In a default (the first loop refused it elsewhere): Len or LenB of a String, a Long (VB6, measured
        '2026-12-18). Of a number VB6 says what a program's Len of a value says: no variable.
        If (LeftKind <> VALUE_STRING) Then
          SetErrorAt Unit, ExpressionStart(Unit, Unit.Nodes(Node).FirstChild), TokenText(Unit, Unit.Nodes(Node).Token) & " in a default value " & _
            "takes a String; this is a number (VB6: Variable required - can't assign to this expression)."
          Exit Function
        End If
        If (Unit.Nodes(Node).Flags = 1) Then
          Values(Node) = WholeFromDecimal(CStr(((Len(LeftValue) - 1) * 2)), Overflow)
        Else
          Values(Node) = WholeFromDecimal(CStr((Len(LeftValue) - 1)), Overflow)
        End If
        Types(Node) = TYPE_LONG
      Case NODE_NEGATE
        If IsFloatType(Numeric) Then
          Values(Node) = FloatNegate(LeftValue)
        ElseIf (Numeric = TYPE_CURRENCY) Then
          If Not ConstantCurrencyStep(Unit, Constant, Node, "-", WholeZero(), LeftValue, Values(Node)) Then Exit Function
        ElseIf IsSmallestLong128Number(Unit, Unit.Nodes(Node).FirstChild) Then
          'The minus sign of the smallest Long128, whose number holds it already (NODE_NUMBER above).
          Values(Node) = LeftValue
        Else
          Values(Node) = WholeNegate(LeftValue, Overflow)
        End If
      Case NODE_ADD
        If (LeftKind = VALUE_STRING) Then
          'Two Strings (one alone was refused above): + joins them, as &.
          If Not JoinConstantText(Unit, Constant, LeftValue, RightValue, Values(Node)) Then Exit Function
          Kinds(Node) = VALUE_STRING
        ElseIf IsFloatType(Numeric) Then
          If Not ConstantFloatStep(Unit, Constant, Node, "+", LeftValue, RightValue, Numeric, Values(Node)) Then Exit Function
        ElseIf (Numeric = TYPE_CURRENCY) Then
          If Not ConstantCurrencyStep(Unit, Constant, Node, "+", LeftValue, RightValue, Values(Node)) Then Exit Function
        Else
          Values(Node) = WholeAdd(LeftValue, RightValue, Overflow)
        End If
      Case NODE_SUBTRACT
        If IsFloatType(Numeric) Then
          If Not ConstantFloatStep(Unit, Constant, Node, "-", LeftValue, RightValue, Numeric, Values(Node)) Then Exit Function
        ElseIf (Numeric = TYPE_CURRENCY) Then
          If Not ConstantCurrencyStep(Unit, Constant, Node, "-", LeftValue, RightValue, Values(Node)) Then Exit Function
        Else
          Values(Node) = WholeSubtract(LeftValue, RightValue, Overflow)
        End If
      Case NODE_MULTIPLY
        If IsFloatType(Numeric) Then
          If Not ConstantFloatStep(Unit, Constant, Node, "*", LeftValue, RightValue, Numeric, Values(Node)) Then Exit Function
        ElseIf (Numeric = TYPE_CURRENCY) Then
          If Not ConstantCurrencyStep(Unit, Constant, Node, "*", LeftValue, RightValue, Values(Node)) Then Exit Function
        Else
          Values(Node) = WholeMultiply(LeftValue, RightValue, Overflow)
        End If
      Case NODE_DIVIDE
        If Not ConstantFloatStep(Unit, Constant, Node, "/", LeftValue, RightValue, Numeric, Values(Node)) Then Exit Function
      Case NODE_POWER
        If Not ConstantFloatStep(Unit, Constant, Node, "^", LeftValue, RightValue, Numeric, Values(Node)) Then Exit Function
      Case NODE_INT_DIVIDE, NODE_MOD
        WholeDivide LeftValue, RightValue, Quotient, Remainder, Failed, Overflow
        If Failed Then
          SetErrorAt Unit, Unit.Nodes(Node).Token, "Division by zero in the value of " & ConstantTitle(Unit, Constant) & "."
          Exit Function
        End If
        If (Unit.Nodes(Node).Kind = NODE_INT_DIVIDE) Then Values(Node) = Quotient Else Values(Node) = Remainder
      Case NODE_COMPARE
        If (LeftKind = VALUE_STRING) Then
          Values(Node) = WholeFromBoolean(IsComparisonTrue(StringOrder(LeftValue, RightValue), Unit.Nodes(Node).Flags))
        ElseIf IsFloatType(Numeric) Then
          Values(Node) = WholeFromBoolean(IsComparisonTrue(FloatCompare(LeftValue, RightValue), Unit.Nodes(Node).Flags))
        Else
          Values(Node) = WholeFromBoolean(IsComparisonTrue(WholeCompare(LeftValue, RightValue), Unit.Nodes(Node).Flags))
        End If
        Kinds(Node) = VALUE_BOOLEAN
        Numeric = NUMERIC_SMALL
      Case NODE_NOT
        Values(Node) = WholeNot(LeftValue)
        Kinds(Node) = LeftKind
      Case NODE_AND
        Values(Node) = WholeBitwise(LeftValue, RightValue, "and")
      Case NODE_OR
        Values(Node) = WholeBitwise(LeftValue, RightValue, "or")
      Case NODE_XOR
        Values(Node) = WholeBitwise(LeftValue, RightValue, "xor")
      Case NODE_EQV
        Values(Node) = WholeNot(WholeBitwise(LeftValue, RightValue, "xor"))
      Case NODE_IMP
        Values(Node) = WholeBitwise(WholeNot(LeftValue), RightValue, "or")
      Case NODE_UNUSED
        'Reserved for a reference written with dots (ReserveChain); a constant's has no objects.
      Case Else
        SetErrorAt Unit, Unit.Nodes(Node).Token, "This cannot be part of a constant's value yet."
        Exit Function
    End Select
    Numerics(Node) = Numeric
    'The type a whole number or Boolean gets, as VariantKindOf gives it in a program (0: none of those).
    Select Case Unit.Nodes(Node).Kind
      Case NODE_COMPARE
        Types(Node) = TYPE_BOOLEAN
      Case NODE_NOT
        Types(Node) = LeftType
      Case NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        If ((LeftType = TYPE_BOOLEAN) And (RightType = TYPE_BOOLEAN)) Then
          Types(Node) = TYPE_BOOLEAN
        Else
          Types(Node) = LargerWholeType(LeftType, RightType)
        End If
      Case NODE_NEGATE
        Types(Node) = LargerWholeType(LeftType, TYPE_INTEGER)
      Case NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_INT_DIVIDE, NODE_MOD
        Types(Node) = LargerWholeType(LeftType, RightType)
    End Select
    If ((Numeric = TYPE_DATE) And (Unit.Nodes(Node).Kind <> NODE_FLOAT) And (Unit.Nodes(Node).Kind <> NODE_NAME)) Then
      If Not IsConstantDateFine(Unit, Constant, Node, Values(Node)) Then Exit Function
    End If
    Select Case Unit.Nodes(Node).Kind
      Case NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        'Of two Booleans a Boolean, as in a program (SetValueKind): & writes it as True or False.
        If ((LeftKind = VALUE_BOOLEAN) And (RightKind = VALUE_BOOLEAN)) Then Kinds(Node) = VALUE_BOOLEAN
    End Select
    'A whole number fits 64 bits on the way too, as in a program (owner, 2026-12-14: "accept 64bit as the
    'limit"); a Long128's 128 bits (modWhole's own limit).
    Select Case Unit.Nodes(Node).Kind
      Case NODE_NEGATE, NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_INT_DIVIDE
        If ((Kinds(Node) <> VALUE_STRING) And (Not IsFloatType(Numeric)) And (Numeric <> TYPE_CURRENCY) And (Numeric <> TYPE_LONG128)) Then
          If Not WholeIsBetween(Values(Node), TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG)) Then Overflow = True
        End If
    End Select
    If Overflow Then
      SetErrorAt Unit, Unit.Nodes(Node).Token, "The value of " & ConstantTitle(Unit, Constant) & _
        " is too large: it goes beyond 64 bits (128 with a Long128) while it is worked out (VB6: Overflow)."
      Exit Function
    End If
  Next Node
  LeftValue = ""
  RightValue = ""
  TypeCode = Unit.Nodes(Constant).Flags
  If (Kinds(Top) = VALUE_STRING) Then
    If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then
      'Read as a whole number below, as a program reads a String bound of ReDim (0.0.280; refused until then;
      'VB6, measured 2026-12-20: Dim Q(1 To "3") and Const K = "3": Dim W(K) give UBound 3).
      TypeCode = TYPE_LONGLONG
    End If
    If (Unit.Nodes(Constant).Kind = NODE_CONST) Then
      If (Unit.Nodes(Constant).Record <> 0) Then
        'An Enum's member reads text as a Long, as a program reads it (0.0.282; refused until then; VB6, measured
        '2026-12-20: A = "3" is 3 and the next member 4, "2,5" 2 on a Danish PC, "x" Type mismatch, "3000000000"
        'Overflow).
        TypeCode = TYPE_LONG
      End If
    End If
    If (TypeCode = TYPE_DATE) Then
      'Read as a program reads a String into a Date (0.0.236; UBE's CDate, ISO; VB6 the same by the PC's regional
      'settings, measured 2026-12-17: Const D As Date = "2000-01-02", "x" and "2000-02-30" Type mismatch).
      If Not ConstantTextAfterMark(Unit, Constant, Values(Top), Body) Then Exit Function
      If Not DateTextBits(Body, Text) Then
        SetErrorAt Unit, ExpressionStart(Unit, Top), "The value of " & ConstantTitle(Unit, Constant) & ", the text """ & _
          Shortened(Body) & """, is no date: a date is read as ISO (""2026-12-11"", maybe with a time " & _
          """14:30:05""), or a time alone (VB6: Type mismatch)."
        Exit Function
      End If
      Unit.Nodes(Constant).Flags = TYPE_DATE
      Unit.Nodes(Constant).Value = Text
      EvaluateConstant = True
      Exit Function
    ElseIf ((TypeCode = TYPE_NONE) Or (TypeCode = TYPE_STRING)) Then
      If Not CopyConstantText(Unit, Constant, Values(Top), Unit.Nodes(Constant).Value) Then Exit Function
      Values(Top) = ""
      Unit.Nodes(Constant).Flags = TYPE_STRING
      'A constant made from vbNullString alone, or from another such constant, is the null String too (VB6,
      'measured 2026-12-20: Const K = vbNullString and Const K As String = vbNullString give StrPtr(K) 0, Const K =
      'vbNullString & "" the empty text; T45 item 8, 0.0.287).
      Unit.Nodes(Constant).Length = 0
      If (Unit.Nodes(Top).Kind = NODE_NAME) Then
        If (Unit.Nodes(Top).Link <> 0) Then Unit.Nodes(Constant).Length = Unit.Nodes(Unit.Nodes(Top).Link).Length
      End If
      EvaluateConstant = True
      Exit Function
    End If
    'Text for a number or a Boolean: read as a program reads it, then made the constant's type below.
    If Not ConstantTextAfterMark(Unit, Constant, Values(Top), Body) Then Exit Function
    If Not ConstantFromText(Unit, Constant, Top, Body, TypeCode, Values(Top), Numerics(Top), Kinds(Top)) Then Exit Function
  ElseIf (TypeCode = TYPE_STRING) Then
    'A number, Boolean or Date for a String constant: its text as CStr writes it in a program (0.0.235, a Date
    '0.0.236; VB6 does the same by the PC's regional settings, measured 2026-12-17: Const S As String = 1 / 3,
    '= #1/2/2000#).
    Unit.Nodes(Constant).Flags = TYPE_STRING
    Unit.Nodes(Constant).Value = ConstantNumberText(Values(Top), Numerics(Top), Kinds(Top))
    EvaluateConstant = True
    Exit Function
  End If
  If (Numerics(Top) = TYPE_CURRENCY) Then
    'A Currency (VB6, measured 2026-12-11): a constant without a type gets its type (Const K = 2.5@); a Single or
    'Double constant takes it as a program would, a Boolean one as True unless it is 0, and any other (an array's
    'bound and an Enum's member too) as a whole number rounded half to even (Const L As Long = 2.5@ is 2).
    If ((TypeCode = TYPE_NONE) And (Unit.Nodes(Constant).Kind = NODE_CONST)) Then
      If (Unit.Nodes(Constant).Record = 0) Then TypeCode = TYPE_CURRENCY
    End If
    If IsFloatType(TypeCode) Then
      If Not ConstantFloat(Unit, Constant, Top, Values(Top), TYPE_CURRENCY, TypeCode) Then Exit Function
      Numerics(Top) = TypeCode
    ElseIf (TypeCode = TYPE_BOOLEAN) Then
      Values(Top) = WholeFromBoolean(Not WholeIsZero(Values(Top)))
      Numerics(Top) = 0
    ElseIf (TypeCode <> TYPE_CURRENCY) Then
      Values(Top) = CurrencyRounded(Values(Top))
      Numerics(Top) = 0
    End If
  ElseIf (TypeCode = TYPE_CURRENCY) Then
    'A whole number, Boolean, Single or Double for a Currency constant (or the default of such an Optional
    'parameter): made one, as a program would (Const K As Currency = 1 / 3 is 0.3333).
    If Not ConstantCurrency(Unit, Constant, Top, Values(Top), Numerics(Top)) Then Exit Function
  End If
  If (TypeCode = TYPE_CURRENCY) Then
    Unit.Nodes(Constant).Flags = TypeCode
    Unit.Nodes(Constant).Value = Values(Top)
    EvaluateConstant = True
    Exit Function
  End If
  If IsFloatType(Numerics(Top)) Then
    'A Single or Double: a constant without a type gets its type (VB6: Const A = 0.1 is a Double, Const F = 0.5! a
    'Single); a Single or Double constant takes it as that type, a Boolean one as True unless it is 0, and any
    'other (an array's bound and an Enum's member too) as a whole number, rounded half to even (VB6: Const L As
    'Long = 2.5 is 2).
    If ((TypeCode = TYPE_NONE) And (Unit.Nodes(Constant).Kind = NODE_CONST)) Then
      If (Unit.Nodes(Constant).Record = 0) Then TypeCode = Numerics(Top)
    End If
    If IsFloatType(TypeCode) Then
      If Not ConstantFloat(Unit, Constant, Top, Values(Top), Numerics(Top), TypeCode) Then Exit Function
    ElseIf (TypeCode = TYPE_BOOLEAN) Then
      Values(Top) = WholeFromBoolean(Not FloatIsZero(Values(Top)))
    Else
      If Not ConstantWhole(Unit, Constant, Top, Values(Top)) Then Exit Function
    End If
  ElseIf IsFloatType(TypeCode) Then
    'A whole number for a Single or Double constant (or the default of such an Optional parameter): made one.
    Values(Top) = FloatFromDecimal(WholeToDecimal(Values(Top)), (TypeCode = TYPE_SINGLE))
  End If
  If IsFloatType(TypeCode) Then
    If (TypeCode = TYPE_DATE) Then
      If Not IsConstantDateFine(Unit, Constant, Top, Values(Top)) Then Exit Function
    End If
    Unit.Nodes(Constant).Flags = TypeCode
    Unit.Nodes(Constant).Value = Values(Top)
    EvaluateConstant = True
    Exit Function
  End If
  If (TypeCode = TYPE_NONE) Then
    'The type of its value (Types), or the next larger one that holds it, as a program stores it into a Variant
    '(VB6: Overflow when compiling, Const K = 32767 + 1).
    TypeCode = Types(Top)
    If (TypeCode = 0) Then TypeCode = TYPE_LONG
    If (TypeCode <> TYPE_BOOLEAN) Then
      Do While (TypeCode <> TYPE_LONG128)
        If WholeIsBetween(Values(Top), TypeSmallest(TypeCode), TypeLargest(TypeCode)) Then Exit Do
        TypeCode = NextWholeType(TypeCode)
      Loop
    End If
  End If
  If (TypeCode = TYPE_BOOLEAN) Then
    Values(Top) = WholeFromBoolean(Not WholeIsZero(Values(Top)))
  ElseIf ((TypeCode = TYPE_BYTE) And (Kinds(Top) = VALUE_BOOLEAN)) Then
    'A Boolean into a Byte: True is 255, as a program stores it (VB6, measured 2026-12-13: Const K As Byte = True).
    If WholeIsZero(Values(Top)) Then Values(Top) = WholeFromDecimal("0", Overflow) Else Values(Top) = WholeFromDecimal("255", Overflow)
  ElseIf Not WholeIsBetween(Values(Top), TypeSmallest(TypeCode), TypeLargest(TypeCode)) Then
    SetErrorAt Unit, Unit.Nodes(Constant).Token, "The value of " & ConstantTitle(Unit, Constant) & ", " & _
      Shortened(WholeToDecimal(Values(Top))) & ", does not fit in " & TypeTitle(TypeCode, True) & " (" & TypeSmallest(TypeCode) & _
      " to " & TypeLargest(TypeCode) & ") (VB6: Overflow)."
    Exit Function
  End If
  Unit.Nodes(Constant).Flags = TypeCode
  Unit.Nodes(Constant).Value = Values(Top)
  EvaluateConstant = True
End Function

'Copies a value of a constant's expression (Source, "$" and its characters for a String) into Target for
'EvaluateConstant, which has no handler of its own (one there made its code 2.5 times as large, 0.0.295). Without memory
'for it (a String constant has no fixed limit, T45 item 9), or on any other run-time error, records the constant's
'error. Returns False then.
Private Function CopyConstantText(Unit As SourceUnit, ByVal Constant As Long, Source As String, Target As String) As Boolean
  On Error GoTo Failed
  Target = Source
  CopyConstantText = True
  Exit Function

Failed:
  SetErrorAt Unit, Unit.Nodes(Constant).Token, CaughtErrorText(Err.Number, Err.Description, "work out the value of " & ConstantTitle(Unit, Constant))
End Function

'Gives Text the characters of a String value of a constant's expression (Value: "$" and its characters), to be read as
'a number or a date. Without memory for them, or on any other run-time error, records the constant's error (as
'CopyConstantText). Returns False then.
Private Function ConstantTextAfterMark(Unit As SourceUnit, ByVal Constant As Long, Value As String, Text As String) As Boolean
  On Error GoTo Failed
  Text = Mid$(Value, 2)
  ConstantTextAfterMark = True
  Exit Function

Failed:
  SetErrorAt Unit, Unit.Nodes(Constant).Token, CaughtErrorText(Err.Number, Err.Description, "work out the value of " & ConstantTitle(Unit, Constant))
End Function

'Gives Body the text of a constant's expression that is read as a number (Text) without the spaces and tabs around it
'(FindBlanksAround). Without memory for it, or on any other run-time error, records the constant's error (as
'CopyConstantText). Returns False then.
Private Function ConstantTextBody(Unit As SourceUnit, ByVal Constant As Long, Text As String, Body As String) As Boolean
  Dim First As Long
  Dim Last As Long

  On Error GoTo Failed
  FindBlanksAround Text, First, Last
  Body = Mid$(Text, First, ((Last - First) + 1))
  ConstantTextBody = True
  Exit Function

Failed:
  SetErrorAt Unit, Unit.Nodes(Constant).Token, CaughtErrorText(Err.Number, Err.Description, "work out the value of " & ConstantTitle(Unit, Constant))
End Function

'Reads a String operand of an operator in a constant's expression (Node: the operator; IsLeft: its first operand, else
'its second; Value, Kind, Numeric and TypeCode: the operand's, as EvaluateConstant has them; OtherKind and
'OtherNumeric: the other operand's) as a number, as a program reads it when it runs (ReadTextOperands): a Double, a
'Currency in + - or a comparison with a Currency, a Boolean in a comparison with a Boolean, a date's text or a number of days in a comparison with a Date or + with one
'(VB6 the same by the PC's regional settings, measured 2026-12-20: Const K = "1" + 5 is a Double 6, "12" + #1/2/2000#
'the Date 2000-01-14, "36527" = #1/2/2000# True). + and comparisons of two Strings keep them. Text that is none is
'refused (VB6: Type mismatch). Returns False after recording an error.
Private Function ConstantTextOperand(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByVal IsLeft As Boolean, ByRef Value As String, _
  ByRef Kind As Long, ByRef Numeric As Long, ByRef TypeCode As Long, ByVal OtherKind As Long, ByVal OtherNumeric As Long) As Boolean
  Dim Operand As Long
  Dim ReadType As Long
  Dim Text As String
  Dim Bits As String

  ConstantTextOperand = True
  If (Kind <> VALUE_STRING) Then Exit Function
  Select Case Unit.Nodes(Node).Kind
    Case NODE_ADD, NODE_COMPARE
      If (OtherKind = VALUE_STRING) Then Exit Function
    Case NODE_NEGATE, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE, NODE_INT_DIVIDE, NODE_MOD, NODE_POWER, NODE_NOT, NODE_AND, NODE_OR, NODE_XOR, _
      NODE_EQV, NODE_IMP
    Case Else
      Exit Function
  End Select
  If IsLeft Then Operand = Unit.Nodes(Node).FirstChild Else Operand = Unit.Nodes(Node).LastChild
  ReadType = TYPE_DOUBLE
  If ((Unit.Nodes(Node).Kind = NODE_COMPARE) Or (Unit.Nodes(Node).Kind = NODE_ADD)) Then
    If (OtherNumeric = TYPE_DATE) Then ReadType = TYPE_DATE
  End If
  If ((Unit.Nodes(Node).Kind = NODE_COMPARE) Or (Unit.Nodes(Node).Kind = NODE_ADD) Or (Unit.Nodes(Node).Kind = NODE_SUBTRACT)) Then
    If (OtherNumeric = TYPE_CURRENCY) Then ReadType = TYPE_CURRENCY
  End If
  If ((Unit.Nodes(Node).Kind = NODE_COMPARE) And (OtherKind = VALUE_BOOLEAN)) Then ReadType = TYPE_BOOLEAN
  ConstantTextOperand = False
  If Not ConstantTextAfterMark(Unit, Constant, Value, Text) Then Exit Function
  Value = ""
  If (ReadType = TYPE_DATE) Then
    If DateTextBits(Text, Bits) Then
      Value = Bits
    Else
      If Not IsNumberTextBody(Text) Then
        SetErrorAt Unit, ExpressionStart(Unit, Operand), "In the value of " & ConstantTitle(Unit, Constant) & ", the text """ & Shortened(Text) & _
          """ is no date or number (VB6: Type mismatch)."
        Exit Function
      End If
      'A number too large is no date either: a program's StringToDateOrDays gives error 13 (VB6, measured 2026-12-20:
      'Const K = "1e400" = #1/2/2000# Type mismatch; until 0.0.280 Overflow here).
      If IsTextBeyondNumber(Text) Then
        SetErrorAt Unit, ExpressionStart(Unit, Operand), "In the value of " & ConstantTitle(Unit, Constant) & ", the text """ & Shortened(Text) & _
          """ is no date: a number of days must be from 0100-01-01 to 9999-12-31 (VB6: Type mismatch)."
        Exit Function
      End If
      If Not ConstantFromText(Unit, Constant, Operand, Text, TYPE_DOUBLE, Value, Numeric, Kind) Then Exit Function
      If (Numeric = 0) Then Value = FloatFromDecimal(WholeToDecimal(Value), False)
      If ((FloatCompare(Value, FloatFromDecimal("-657435", False)) <= 0) Or (FloatCompare(Value, FloatFromDecimal("2958466", False)) >= 0)) Then
        SetErrorAt Unit, ExpressionStart(Unit, Operand), "In the value of " & ConstantTitle(Unit, Constant) & ", the text """ & Shortened(Text) & _
          """ is no date: a number of days must be from 0100-01-01 to 9999-12-31 (VB6: Type mismatch)."
        Exit Function
      End If
    End If
    Kind = VALUE_NUMBER
    Numeric = TYPE_DATE
    TypeCode = 0
  ElseIf (ReadType = TYPE_CURRENCY) Then
    If Not ConstantFromText(Unit, Constant, Operand, Text, TYPE_CURRENCY, Value, Numeric, Kind) Then Exit Function
    If (Numeric = 0) Then
      'Hex or octal: a whole number of units, made 1/10000ths.
      If Not ConstantCurrency(Unit, Constant, Operand, Value, 0) Then Exit Function
    End If
    Kind = VALUE_NUMBER
    Numeric = TYPE_CURRENCY
    TypeCode = 0
  ElseIf (ReadType = TYPE_BOOLEAN) Then
    If Not ConstantFromText(Unit, Constant, Operand, Text, TYPE_BOOLEAN, Value, Numeric, Kind) Then Exit Function
    Value = WholeFromBoolean(Not WholeIsZero(Value))
    Kind = VALUE_BOOLEAN
    Numeric = NUMERIC_SMALL
    TypeCode = TYPE_BOOLEAN
  Else
    If Not ConstantFromText(Unit, Constant, Operand, Text, TYPE_DOUBLE, Value, Numeric, Kind) Then Exit Function
    If (Numeric = 0) Then Value = FloatFromDecimal(WholeToDecimal(Value), False)
    Kind = VALUE_NUMBER
    Numeric = TYPE_DOUBLE
    TypeCode = 0
  End If
  ConstantTextOperand = True
End Function

'Works out a call (Node, a NODE_CALL) in the default of an Optional parameter as a program would. VB6 lets a
'default call Abs, CBool, CByte, CCur, CDate, CDbl, CInt, CLng, CSng, CStr, CVar, CVErr, Fix, Int and Sgn (and
'use Len and LenB, NODE_LEN), with one argument written in order that is constant itself; it refuses every other
'function, and every function in a constant's value (Constant expression required; measured 2026-12-18). UBE has
'no CVErr yet. A Function of the program named like one of them is no built-in function. The results are those
'of the program (Math.bas): a conversion's value, Abs, Fix and Int of a whole number keep its type (a Boolean's
'an Integer), Sgn is an Integer, a Date stays a Date; text is read as a program reads it (ConstantFromText; CDate
'as ISO). Value, Kind, Numeric and TypeCode (the type of a whole number or Boolean, EvaluateConstant's Types)
'come in as the argument's and go out as the result's. Returns False after recording an error.
Private Function ConstantCall(Unit As SourceUnit, Scope As NameScope, ByVal Constant As Long, ByVal Node As Long, ByRef Value As String, _
    ByRef Kind As Long, ByRef Numeric As Long, ByRef TypeCode As Long) As Boolean
  Dim Name As String
  Dim Allowed As Boolean
  Dim Found As Long
  Dim Argument As Long
  Dim Written As Long
  Dim Text As String
  Dim Wanted As Long
  Dim Whole As String
  Dim Quotient As String
  Dim Remainder As String
  Dim Failed As Boolean
  Dim Overflow As Boolean
  Dim Sign As Long
  Dim Zero As String

  Name = TokenFolded(Unit, Unit.Nodes(Node).Token)
  Select Case Name
    Case "abs", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cint", "clng", "csng", "cstr", "cvar", "cverr", "fix", "int", "sgn"
      Allowed = (IsDefaultValue(Unit, Constant) And (Unit.Nodes(Node).Qualifier = 0))
  End Select
  If Allowed Then
    'A variable or a procedure of the program by that name is the program's own.
    Found = FindVariable(Unit, Scope, Unit.Nodes(Node).Token)
    If HasError(Unit) Then Exit Function
    If (Found = 0) Then
      Found = LookUpProcedure(Unit, Scope, Unit.Nodes(Node).Token)
      If HasError(Unit) Then Exit Function
      If (Found <> 0) Then
        If IsLibraryProcedure(Unit, Found) Then Found = 0
      End If
    End If
    Allowed = (Found = 0)
  End If
  If Not Allowed Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, ValueOwner(Unit, Constant, True) & " cannot call " & TokenText(Unit, Unit.Nodes(Node).Token) & _
      "; it can only use numbers and other constants (VB6: Constant expression required)."
    Exit Function
  End If
  If (Name = "cverr") Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, """" & TokenText(Unit, Unit.Nodes(Node).Token) & """ is part of VB6 but not supported by UBE yet."
    Exit Function
  End If
  Argument = Unit.Nodes(Node).FirstChild
  If (Argument <> 0) Then
    If (Unit.Nodes(Argument).Qualifier <> 0) Then
      SetErrorAt Unit, Unit.Nodes(Argument).Qualifier, TokenText(Unit, Unit.Nodes(Node).Token) & " in a default value takes its argument only in " & _
        "order; VB6 does not let it be named there (VB6: Expected: )). Write " & TokenText(Unit, Unit.Nodes(Node).Token) & "(X)."
      Exit Function
    End If
    Written = Unit.Nodes(Argument).FirstChild
  End If
  If ((Written = 0) Or (Argument <> Unit.Nodes(Node).LastChild)) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " takes 1 argument."
    Exit Function
  End If
  Zero = FloatFromDecimal("0", False)
  If ((Kind = VALUE_STRING) And (Name <> "cstr") And (Name <> "cvar")) Then
    'Text: read as a program reads it into the type the function takes (Abs, Fix, Int and Sgn a Double).
    If Not ConstantTextAfterMark(Unit, Constant, Value, Text) Then Exit Function
    Value = ""
    If (Name = "cdate") Then
      If Not DateTextBits(Text, Value) Then
        SetErrorAt Unit, ExpressionStart(Unit, Written), "The text """ & Shortened(Text) & """ in " & ValueOwner(Unit, Constant, False) & _
          " is no date: a date is read as ISO (""2026-12-11"", maybe with a time ""14:30:05""), or a time alone (VB6: Type mismatch)."
        Exit Function
      End If
      Kind = VALUE_NUMBER
      Numeric = TYPE_DATE
      TypeCode = 0
      ConstantCall = True
      Exit Function
    End If
    Select Case Name
      Case "cbool"
        Wanted = TYPE_BOOLEAN
      Case "cbyte"
        Wanted = TYPE_BYTE
      Case "ccur"
        Wanted = TYPE_CURRENCY
      Case "cint"
        Wanted = TYPE_INTEGER
      Case "clng"
        Wanted = TYPE_LONG
      Case "csng"
        Wanted = TYPE_SINGLE
      Case Else
        Wanted = TYPE_DOUBLE
    End Select
    If Not ConstantFromText(Unit, Constant, Written, Text, Wanted, Value, Numeric, Kind) Then Exit Function
    If (Kind = VALUE_BOOLEAN) Then TypeCode = TYPE_BOOLEAN Else TypeCode = TYPE_LONGLONG
  End If
  Select Case Name
    Case "cvar"
      'The value itself.
    Case "cstr"
      If (Kind <> VALUE_STRING) Then
        Value = ConstantNumberText(Value, Numeric, Kind)
        Kind = VALUE_STRING
        Numeric = 0
        TypeCode = 0
      End If
    Case "cbool"
      If IsFloatType(Numeric) Then
        Value = WholeFromBoolean(Not FloatIsZero(Value))
      Else
        Value = WholeFromBoolean(Not WholeIsZero(Value))
      End If
      Kind = VALUE_BOOLEAN
      Numeric = NUMERIC_SMALL
      TypeCode = TYPE_BOOLEAN
    Case "cbyte", "cint", "clng"
      'Rounded half to even, as a program does; True is 255 in a Byte (LANGUAGE.md).
      If IsFloatType(Numeric) Then
        If Not ConstantWhole(Unit, Constant, Written, Value) Then Exit Function
      ElseIf (Numeric = TYPE_CURRENCY) Then
        Value = CurrencyRounded(Value)
      End If
      If (Name = "cbyte") Then
        Wanted = TYPE_BYTE
        If ((Kind = VALUE_BOOLEAN) And Not WholeIsZero(Value)) Then Value = WholeFromDecimal("255", Overflow)
      ElseIf (Name = "cint") Then
        Wanted = TYPE_INTEGER
      Else
        Wanted = TYPE_LONG
      End If
      If Not WholeIsBetween(Value, TypeSmallest(Wanted), TypeLargest(Wanted)) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Node).Token) & " of " & Shortened(WholeToDecimal(Value)) & _
          " does not fit in " & TypeTitle(Wanted, True) & " (" & TypeSmallest(Wanted) & " to " & TypeLargest(Wanted) & ") in " & _
          ValueOwner(Unit, Constant, False) & " (VB6: Overflow)."
        Exit Function
      End If
      Kind = VALUE_NUMBER
      If (Wanted = TYPE_LONG) Then Numeric = 0 Else Numeric = NUMERIC_SMALL
      TypeCode = Wanted
    Case "cdbl", "csng", "cdate"
      If (Name = "csng") Then Wanted = TYPE_SINGLE Else Wanted = TYPE_DOUBLE
      If (Numeric = TYPE_DATE) Then Numeric = TYPE_DOUBLE
      If Not ConstantFloat(Unit, Constant, Written, Value, Numeric, Wanted) Then Exit Function
      If (Name = "cdate") Then Numeric = TYPE_DATE Else Numeric = Wanted
      Kind = VALUE_NUMBER
      TypeCode = 0
    Case "ccur"
      If Not ConstantCurrency(Unit, Constant, Written, Value, Numeric) Then Exit Function
      Kind = VALUE_NUMBER
      Numeric = TYPE_CURRENCY
      TypeCode = 0
    Case "sgn"
      If IsFloatType(Numeric) Then
        Sign = FloatCompare(Value, Zero)
      Else
        Sign = WholeCompare(Value, WholeZero())
      End If
      Value = WholeFromDecimal(CStr(Sign), Overflow)
      Kind = VALUE_NUMBER
      Numeric = NUMERIC_SMALL
      TypeCode = TYPE_INTEGER
    Case "abs"
      If IsFloatType(Numeric) Then
        If (FloatCompare(Value, Zero) < 0) Then Value = FloatNegate(Value)
      ElseIf (Numeric = TYPE_CURRENCY) Then
        If WholeIsNegative(Value) Then
          If Not ConstantCurrencyStep(Unit, Constant, Node, "-", WholeZero(), Value, Value) Then Exit Function
        End If
      ElseIf WholeIsNegative(Value) Then
        Value = WholeNegate(Value, Overflow)
        'The smallest LongLong has no positive counterpart (Math's Abs: error 6).
        If (Numeric <> TYPE_LONG128) Then Overflow = (Overflow Or Not WholeIsBetween(Value, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG)))
        If Overflow Then
          SetErrorAt Unit, Unit.Nodes(Node).Token, "The value of " & ConstantTitle(Unit, Constant) & " is too large: it goes beyond 64 bits " & _
            "(128 with a Long128) while it is worked out (VB6: Overflow)."
          Exit Function
        End If
      End If
      Kind = VALUE_NUMBER
      If (TypeCode = TYPE_BOOLEAN) Then TypeCode = TYPE_INTEGER
    Case "fix", "int"
      If IsFloatType(Numeric) Then
        'Cut toward 0 as Math's FixDouble does (-0.5 is -0); Int then one lower below a fraction. From 2^64 up the
        'number has no fraction.
        If FloatTruncatedToDecimal(Value, Text) Then
          Whole = FloatFromDecimal(Text, (Numeric = TYPE_SINGLE))
          If ((Text = "0") And (FloatCompare(Value, Zero) < 0)) Then Whole = FloatNegate(Zero)
          If ((Name = "int") And (FloatCompare(Value, Whole) < 0)) Then
            Call FloatArithmetic("-", Whole, FloatFromDecimal("1", False), (Numeric = TYPE_SINGLE), Whole)
          End If
          Value = Whole
        End If
      ElseIf (Numeric = TYPE_CURRENCY) Then
        'Its 1/10000ths without the rest, as Math's FixCurrency and IntCurrency.
        WholeDivide Value, WholeFromDecimal("10000", Overflow), Quotient, Remainder, Failed, Overflow
        Value = WholeSubtract(Value, Remainder, Overflow)
        If ((Name = "int") And WholeIsNegative(Remainder)) Then Value = WholeSubtract(Value, WholeFromDecimal("10000", Overflow), Overflow)
        If Not WholeIsBetween(Value, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY)) Then
          SetErrorAt Unit, Unit.Nodes(Node).Token, "The value of " & ConstantTitle(Unit, Constant) & " is too large for a Currency while it is " & _
            "worked out (922337203685477.5807 at most; VB6: Overflow)."
          Exit Function
        End If
      End If
      Kind = VALUE_NUMBER
      If (TypeCode = TYPE_BOOLEAN) Then TypeCode = TYPE_INTEGER
  End Select
  ConstantCall = True
End Function

'Returns the type a constant of this type (TYPE_) gives a whole number or Boolean of a constant's expression, as
'VariantKindOfType counts it (a LongPtr a LongLong); 0 for another type.
Private Function WholeTypeOf(ByVal TypeCode As Long) As Long
  Select Case TypeCode
    Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_LONG128, TYPE_BOOLEAN
      WholeTypeOf = TypeCode
    Case TYPE_LONGPTR
      WholeTypeOf = TYPE_LONGLONG
  End Select
End Function

'Returns the type of an operator on two whole numbers of these types (TYPE_, 0 for none known: a Long), as
'LargerWholeKind: the larger, a Boolean counted as an Integer; two Bytes stay a Byte.
Private Function LargerWholeType(ByVal LeftType As Long, ByVal RightType As Long) As Long
  If ((LeftType = TYPE_BOOLEAN) Or (LeftType = TYPE_NONE)) Then
    If (LeftType = TYPE_BOOLEAN) Then LeftType = TYPE_INTEGER Else LeftType = TYPE_LONG
  End If
  If ((RightType = TYPE_BOOLEAN) Or (RightType = TYPE_NONE)) Then
    If (RightType = TYPE_BOOLEAN) Then RightType = TYPE_INTEGER Else RightType = TYPE_LONG
  End If
  If ((LeftType = TYPE_LONG128) Or (RightType = TYPE_LONG128)) Then
    LargerWholeType = TYPE_LONG128
  ElseIf ((LeftType = TYPE_LONGLONG) Or (RightType = TYPE_LONGLONG)) Then
    LargerWholeType = TYPE_LONGLONG
  ElseIf ((LeftType = TYPE_LONG) Or (RightType = TYPE_LONG)) Then
    LargerWholeType = TYPE_LONG
  ElseIf ((LeftType = TYPE_INTEGER) Or (RightType = TYPE_INTEGER)) Then
    LargerWholeType = TYPE_INTEGER
  Else
    LargerWholeType = TYPE_BYTE
  End If
End Function

'Returns the next larger whole-number type (Byte, Integer, Long, LongLong, Long128), for a value that does not
'fit the one before.
Private Function NextWholeType(ByVal TypeCode As Long) As Long
  Select Case TypeCode
    Case TYPE_BYTE
      NextWholeType = TYPE_INTEGER
    Case TYPE_INTEGER
      NextWholeType = TYPE_LONG
    Case TYPE_LONG
      NextWholeType = TYPE_LONGLONG
    Case Else
      NextWholeType = TYPE_LONG128
  End Select
End Function

'Reads the text of a constant's value (Top) as a number for a constant of a number type or a Boolean (TypeCode),
'by the rules a program reads a String with when it runs (Strings.StringToWhole, StringToDouble and the others;
'VB6 does the same, measured 2026-12-17, but by the PC's regional settings): spaces or tabs around, a sign, then
'decimal digits with a point and an exponent E, or &H or &O digits with a type character; for a Boolean also True
'or False. Sets Value, Numeric and Kind as a number of the expression has them: a whole number (Numeric 0), a
'Single's or Double's bits, a Currency's 1/10000ths; Kind VALUE_BOOLEAN for True and False. Returns False after
'recording an error (VB6: Type mismatch, Overflow).
Private Function ConstantFromText(Unit As SourceUnit, ByVal Constant As Long, ByVal Top As Long, Text As String, ByVal TypeCode As Long, ByRef Value As String, ByRef Numeric As Long, ByRef Kind As Long) As Boolean
  Dim Body As String
  Dim Negative As Boolean
  Dim Raw As String
  Dim Bits As String
  Dim Overflow As Boolean
  Dim Shown As String
  Dim Fault As Long

  Shown = "The value of " & ConstantTitle(Unit, Constant) & ", the text """ & Shortened(Text) & ""","
  'The text without the spaces and tabs around it (a long one is a String constant's: guarded, T45 item 9).
  If Not ConstantTextBody(Unit, Constant, Text, Body) Then Exit Function
  Kind = VALUE_NUMBER
  Numeric = 0
  If ((TypeCode = TYPE_BOOLEAN) And ((Len(Body) = 4) Or (Len(Body) = 5))) Then
    If ((LCase$(Body) = "true") Or (LCase$(Body) = "false")) Then
      Value = WholeFromBoolean(LCase$(Body) = "true")
      Kind = VALUE_BOOLEAN
      ConstantFromText = True
      Exit Function
    End If
  End If
  If Not NumberTextBody(Body, Negative) Then
    If (TypeCode = TYPE_BOOLEAN) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is neither a number nor True or False (VB6: Type mismatch)."
    Else
      SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is no number (VB6: Type mismatch)."
    End If
    Exit Function
  End If
  If (Left$(Body, 1) = "&") Then
    'As a program reads &H and &O: a whole number by its size, made the constant's type below.
    Fault = BasedTextWhole(Body, Negative, Value)
    If (Fault <> 0) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large: beyond 64 bits (VB6: Overflow)."
      Exit Function
    End If
  ElseIf (TypeCode = TYPE_BOOLEAN) Then
    'True for any number but 0, its fraction too ("0.4" is True), as a program reads it (Strings.StringToBoolean; VB6).
    If (Len(FloatBits(Body, Bits)) > 0) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large for a Double (about 1.8E+308 at most) (VB6: Overflow)."
      Exit Function
    End If
    Value = WholeFromBoolean(Not FloatIsZero(Bits))
  ElseIf IsFloatType(TypeCode) Then
    If (TypeCode = TYPE_SINGLE) Then
      If (Len(FloatBits(Body & "!", Bits)) > 0) Then
        SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large for a Single (about 3.4E+38 at most) (VB6: Overflow)."
        Exit Function
      End If
    ElseIf (Len(FloatBits(Body, Bits)) > 0) Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large for a Double (about 1.8E+308 at most) (VB6: Overflow)."
      Exit Function
    End If
    If Negative Then Bits = FloatNegate(Bits)
    Value = Bits
    Numeric = TypeCode
  ElseIf (TypeCode = TYPE_CURRENCY) Then
    If DecimalTextScaled(Body, 4, Raw) Then
      If Negative Then Raw = "-" & Raw
      Value = WholeFromDecimal(Raw, Overflow)
      If Not Overflow Then Overflow = Not WholeIsBetween(Value, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG))
    Else
      Overflow = True
    End If
    If Overflow Then
      SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large for a Currency (922337203685477.5807 at most) (VB6: Overflow)."
      Exit Function
    End If
    Numeric = TYPE_CURRENCY
  Else
    If DecimalTextScaled(Body, 0, Raw) Then
      If Negative Then Raw = "-" & Raw
      Value = WholeFromDecimal(Raw, Overflow)
    Else
      Overflow = True
    End If
    If (TypeCode = TYPE_LONG128) Then
      If Overflow Then
        SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large: beyond 128 bits (VB6: Overflow)."
        Exit Function
      End If
    Else
      'Beyond a LongLong a program gives error 6 for every type but a Long128 (Strings.StringReadWhole).
      If Not Overflow Then Overflow = Not WholeIsBetween(Value, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG))
      If Overflow Then
        SetErrorAt Unit, ExpressionStart(Unit, Top), Shown & " is too large: beyond 64 bits (VB6: Overflow)."
        Exit Function
      End If
    End If
  End If
  ConstantFromText = True
End Function

'Tells whether a constant's text (Text, spaces or tabs around allowed) reads as a number (NumberTextBody), for the
'message when a text read as a date in a constant's expression is neither (ConstantTextOperand).
Private Function IsNumberTextBody(Text As String) As Boolean
  Dim Negative As Boolean
  Dim Body As String

  Body = TextWithoutBlanks(Text)
  IsNumberTextBody = NumberTextBody(Body, Negative)
End Function

'Returns Text without the spaces and tabs around it (FindBlanksAround).
Private Function TextWithoutBlanks(Text As String) As String
  Dim First As Long
  Dim Last As Long

  FindBlanksAround Text, First, Last
  TextWithoutBlanks = Mid$(Text, First, ((Last - First) + 1))
End Function

'Finds the characters of Text without the spaces and tabs around it: First to Last (Last is First - 1 when there are
'none). They are found first, so the text is copied once (until 0.0.295 once for each space: a constant of many spaces
'read as a number took very long, T45 item 9).
Private Sub FindBlanksAround(Text As String, ByRef First As Long, ByRef Last As Long)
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
End Sub

'Tells whether a constant's text that reads as a number (IsNumberTextBody) is too large to read: beyond a Double, or
'&H or &O digits beyond 64 bits (ConstantFromText refuses it as an Overflow).
Private Function IsTextBeyondNumber(Text As String) As Boolean
  Dim Negative As Boolean
  Dim Bits As String
  Dim Value As String
  Dim Body As String

  Body = TextWithoutBlanks(Text)
  If Not NumberTextBody(Body, Negative) Then Exit Function
  If (Left$(Body, 1) = "&") Then
    IsTextBeyondNumber = (BasedTextWhole(Body, Negative, Value) <> 0)
  Else
    IsTextBeyondNumber = (Len(FloatBits(Body, Bits)) > 0)
  End If
End Function

'Checks the text of a number read from a String (ConstantFromText, its spaces and tabs around taken away) and
'takes off its sign, with the spaces or tabs after it: Body is then &H or &O, digits and maybe a type character
'(&&, & or %), or decimal digits with a point and an exponent E (at least one digit before or after the point),
'as Strings.StringReadScaled reads them. Returns False for anything else.
Public Function NumberTextBody(ByRef Body As String, ByRef Negative As Boolean) As Boolean
  Dim Position As Long
  Dim Count As Long
  Dim Char As String
  Dim Allowed As String

  If ((Left$(Body, 1) = "+") Or (Left$(Body, 1) = "-")) Then
    Negative = (Left$(Body, 1) = "-")
    'The sign and the spaces or tabs after it, found first and taken off at once (until 0.0.295 one at a time, a copy of
    'the rest for each: millions of spaces took minutes, T45 item 9).
    Position = 2
    Do While (Position <= Len(Body))
      Char = Mid$(Body, Position, 1)
      If ((Char <> " ") And (Char <> ChrW$(9))) Then Exit Do
      Position = (Position + 1)
    Loop
    Body = Mid$(Body, Position)
  End If
  If (Len(Body) = 0) Then Exit Function
  If (Left$(Body, 1) = "&") Then
    Select Case UCase$(Mid$(Body, 2, 1))
      Case "H"
        Allowed = "0123456789ABCDEF"
      Case "O"
        Allowed = "01234567"
      Case Else
        Exit Function
    End Select
    Count = Len(Body)
    If (Right$(Body, 2) = "&&") Then
      Count = (Count - 2)
    ElseIf ((Right$(Body, 1) = "&") Or (Right$(Body, 1) = "%")) Then
      Count = (Count - 1)
    End If
    If (Count < 3) Then Exit Function
    For Position = 3 To Count
      If (InStr(1, Allowed, UCase$(Mid$(Body, Position, 1))) = 0) Then Exit Function
    Next Position
    NumberTextBody = True
    Exit Function
  End If
  'Digits, a point and digits.
  Position = 1
  Do While (Position <= Len(Body))
    Char = Mid$(Body, Position, 1)
    If ((Char >= "0") And (Char <= "9")) Then
      Count = (Count + 1)
    ElseIf (Char <> ".") Then
      Exit Do
    ElseIf (InStr(1, Left$(Body, (Position - 1)), ".") > 0) Then
      Exit Function
    End If
    Position = (Position + 1)
  Loop
  If (Count = 0) Then Exit Function
  If (Position <= Len(Body)) Then
    'The exponent: E, a sign, digits.
    If (UCase$(Mid$(Body, Position, 1)) <> "E") Then Exit Function
    Position = (Position + 1)
    If ((Mid$(Body, Position, 1) = "+") Or (Mid$(Body, Position, 1) = "-")) Then Position = (Position + 1)
    If (Position > Len(Body)) Then Exit Function
    Do While (Position <= Len(Body))
      Char = Mid$(Body, Position, 1)
      If ((Char < "0") Or (Char > "9")) Then Exit Function
      Position = (Position + 1)
    Loop
  End If
  NumberTextBody = True
End Function

'Works out the whole number of &H or &O digits (Body, checked by NumberTextBody) as a program reads them from
'text (Strings.StringReadBased): by the type character's size (&& 64 bits, & 32, % 16), else the smallest of 16,
'32 and 64 bits that holds the digits, as two's complement, then the sign. Sets Value and returns 0, or 6 when
'it does not fit.
Public Function BasedTextWhole(ByVal Body As String, ByVal Negative As Boolean, ByRef Value As String) As Long
  Dim Base As String
  Dim Size As Long
  Dim Position As Long
  Dim Digit As Long
  Dim Overflow As Boolean
  Dim Limit As String

  BasedTextWhole = 6
  If (UCase$(Mid$(Body, 2, 1)) = "H") Then Base = WholeFromDecimal("16", Overflow) Else Base = WholeFromDecimal("8", Overflow)
  If (Right$(Body, 2) = "&&") Then
    Size = 64
    Body = Left$(Body, (Len(Body) - 2))
  ElseIf (Right$(Body, 1) = "&") Then
    Size = 32
    Body = Left$(Body, (Len(Body) - 1))
  ElseIf (Right$(Body, 1) = "%") Then
    Size = 16
    Body = Left$(Body, (Len(Body) - 1))
  End If
  Limit = WholeFromDecimal("18446744073709551616", Overflow)
  Value = WholeZero()
  For Position = 3 To Len(Body)
    Digit = InStr(1, "0123456789ABCDEF", UCase$(Mid$(Body, Position, 1))) - 1
    Value = WholeAdd(WholeMultiply(Value, Base, Overflow), WholeFromDecimal(CStr(Digit), Overflow), Overflow)
    If (WholeCompare(Value, Limit) >= 0) Then Exit Function
  Next Position
  If (Size = 0) Then
    If (WholeCompare(Value, WholeFromDecimal("65535", Overflow)) <= 0) Then
      Size = 16
    ElseIf (WholeCompare(Value, WholeFromDecimal("4294967295", Overflow)) <= 0) Then
      Size = 32
    Else
      Size = 64
    End If
  ElseIf (Size = 16) Then
    If (WholeCompare(Value, WholeFromDecimal("65535", Overflow)) > 0) Then Exit Function
  ElseIf (Size = 32) Then
    If (WholeCompare(Value, WholeFromDecimal("4294967295", Overflow)) > 0) Then Exit Function
  End If
  If (Size = 16) Then
    If (WholeCompare(Value, WholeFromDecimal("32767", Overflow)) > 0) Then Value = WholeSubtract(Value, WholeFromDecimal("65536", Overflow), Overflow)
  ElseIf (Size = 32) Then
    If (WholeCompare(Value, WholeFromDecimal("2147483647", Overflow)) > 0) Then Value = WholeSubtract(Value, WholeFromDecimal("4294967296", Overflow), Overflow)
  ElseIf (WholeCompare(Value, WholeFromDecimal("9223372036854775807", Overflow)) > 0) Then
    Value = WholeSubtract(Value, Limit, Overflow)
  End If
  If Negative Then
    If (WholeCompare(Value, WholeFromDecimal(TypeSmallest(TYPE_LONGLONG), Overflow)) = 0) Then Exit Function
    Value = WholeNegate(Value, Overflow)
  End If
  BasedTextWhole = 0
End Function

'Makes Value, the value of a node of a constant's expression (Node) of the kind Numeric (modUnit), a Single or
'Double (Wanted) as a program would: a whole number to the nearest one, a Double to the nearest Single (one too
'large for a Single is refused, VB6: Overflow), a Currency as EmitCurrencyConvert does (its 1/10000ths made the
'nearest Double, divided by 10000, then made a Single if wanted). Values of Singles and Doubles are their bits
'(FloatBits). Returns False after recording an error.
Private Function ConstantFloat(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByRef Value As String, ByVal Numeric As Long, ByVal Wanted As Long) As Boolean
  Dim Result As String

  If (Numeric = TYPE_CURRENCY) Then
    Call FloatArithmetic("/", FloatFromDecimal(WholeToDecimal(Value), False), FloatFromDecimal("10000", False), False, Result)
    If (Wanted = TYPE_SINGLE) Then Call FloatToSingle(Result, Value) Else Value = Result
  ElseIf IsFloatType(Numeric) Then
    If ((Wanted = TYPE_SINGLE) And (Numeric = TYPE_DOUBLE)) Then
      If Not FloatToSingle(Value, Result) Then
        SetErrorAt Unit, ExpressionStart(Unit, Node), "This is too large for a Single (about 3.4E+38 at most) in the value of " & _
          ConstantTitle(Unit, Constant) & " (VB6: Overflow)."
        Exit Function
      End If
      Value = Result
    End If
  Else
    Value = FloatFromDecimal(WholeToDecimal(Value), (Wanted = TYPE_SINGLE))
  End If
  ConstantFloat = True
End Function

'Checks that Value, a Date (a Double's bits, FloatBits) of a node of a constant's expression (Node) or the
'constant's own, is a date: above -657435 (the year 100) and below 2958466 (after 9999-12-31), as a program
'checks it (modEmit, EmitDateFits); VB6 refuses another (Overflow, measured 2026-12-11: Const A As Date =
'3000000, Const A = #12/31/9999# + 1). Returns False after recording an error.
Private Function IsConstantDateFine(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByVal Value As String) As Boolean
  If ((FloatCompare(Value, FloatFromDecimal("-657435", False)) <= 0) Or (FloatCompare(Value, FloatFromDecimal("2958466", False)) >= 0)) Then
    SetErrorAt Unit, ExpressionStart(Unit, Node), "The value of " & ConstantTitle(Unit, Constant) & " is no date: a Date is from 0100-01-01 to " & _
      "9999-12-31 (VB6: Overflow)."
    Exit Function
  End If
  IsConstantDateFine = True
End Function

'Makes Value, a Single or Double (its bits, FloatBits) of a node of a constant's expression (Node), a whole
'number, rounded half to even as a program does; one beyond a LongLong is refused (a program gives error 6).
'Returns False after recording an error.
Private Function ConstantWhole(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByRef Value As String) As Boolean
  Dim Text As String
  Dim Overflow As Boolean
  Dim Result As String

  If FloatToDecimal(Value, Text) Then Result = WholeFromDecimal(Text, Overflow)
  If (Len(Result) = 0) Then Overflow = True
  If Not Overflow Then Overflow = Not WholeIsBetween(Result, TypeSmallest(TYPE_LONGLONG), TypeLargest(TYPE_LONGLONG))
  If Overflow Then
    SetErrorAt Unit, ExpressionStart(Unit, Node), "This is too large to be made a whole number (a LongLong) in the value of " & _
      ConstantTitle(Unit, Constant) & " (VB6: Overflow)."
    Exit Function
  End If
  Value = Result
  ConstantWhole = True
End Function

'Makes Value, the value of a node of a constant's expression (Node) of the kind Numeric (modUnit), a Currency
'(its 1/10000ths) as a program would: a whole number or Boolean times 10000, a Single or Double its exact value
'rounded half to even (FloatToCurrency). One too large for a Currency is refused (VB6: Overflow). Returns False
'after recording an error.
Private Function ConstantCurrency(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByRef Value As String, ByVal Numeric As Long) As Boolean
  Dim Text As String
  Dim Overflow As Boolean

  If IsFloatType(Numeric) Then
    If FloatToCurrency(Value, Text) Then Value = WholeFromDecimal(Text, Overflow) Else Overflow = True
  ElseIf (Numeric <> TYPE_CURRENCY) Then
    Value = WholeMultiply(Value, WholeFromDecimal("10000", Overflow), Overflow)
  End If
  If Not Overflow Then Overflow = Not WholeIsBetween(Value, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY))
  If Overflow Then
    SetErrorAt Unit, ExpressionStart(Unit, Node), "This is too large for a Currency (922337203685477.5807 at most) in the value of " & _
      ConstantTitle(Unit, Constant) & " (VB6: Overflow)."
    Exit Function
  End If
  ConstantCurrency = True
End Function

'Works out + - or * (Operation) of two Currencies (their 1/10000ths) in a constant's expression (Node: the
'operator) as a program would, a product rounded half to even, and sets Result. A result too large for a Currency
'is refused (VB6: Overflow; also the negation of the smallest, which a program makes error 6). Returns False
'after recording an error.
Private Function ConstantCurrencyStep(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByVal Operation As String, _
    ByVal LeftValue As String, ByVal RightValue As String, ByRef Result As String) As Boolean
  Dim Overflow As Boolean

  Select Case Operation
    Case "+"
      Result = WholeAdd(LeftValue, RightValue, Overflow)
    Case "-"
      Result = WholeSubtract(LeftValue, RightValue, Overflow)
    Case Else
      Result = CurrencyRounded(WholeMultiply(LeftValue, RightValue, Overflow))
  End Select
  If Not Overflow Then Overflow = Not WholeIsBetween(Result, TypeSmallest(TYPE_CURRENCY), TypeLargest(TYPE_CURRENCY))
  If Overflow Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "The value of " & ConstantTitle(Unit, Constant) & " is too large for a Currency while it is worked " & _
      "out (922337203685477.5807 at most; VB6: Overflow)."
    Exit Function
  End If
  ConstantCurrencyStep = True
End Function

'Returns a whole number divided by 10000 and rounded half to even, as a program rounds a Currency (its
'1/10000ths) to a whole number (2.5 is 2, 3.5 is 4) and a product of two to 1/10000ths.
Public Function CurrencyRounded(ByVal Value As String) As String
  Dim Quotient As String
  Dim Remainder As String
  Dim Failed As Boolean
  Dim Overflow As Boolean
  Dim Twice As String
  Dim Comparison As Long

  WholeDivide Value, WholeFromDecimal("10000", Overflow), Quotient, Remainder, Failed, Overflow
  Twice = WholeAdd(Remainder, Remainder, Overflow)
  If WholeIsNegative(Twice) Then Twice = WholeNegate(Twice, Overflow)
  Comparison = WholeCompare(Twice, WholeFromDecimal("10000", Overflow))
  If (Comparison = 0) Then
    'Just half: away from the odd one.
    If Not WholeIsZero(WholeBitwise(Quotient, WholeFromDecimal("1", Overflow), "and")) Then Comparison = 1
  End If
  If (Comparison > 0) Then
    If WholeIsNegative(Remainder) Then
      Quotient = WholeSubtract(Quotient, WholeFromDecimal("1", Overflow), Overflow)
    Else
      Quotient = WholeAdd(Quotient, WholeFromDecimal("1", Overflow), Overflow)
    End If
  End If
  CurrencyRounded = Quotient
End Function

'Returns a Currency (its 1/10000ths) as text, as a program writes it: up to 4 places, no zeros at the end, a
'point ("0.3333", "-2.5", "7").
Public Function CurrencyText(ByVal Value As String) As String
  Dim Digits As String
  Dim Places As String
  Dim Overflow As Boolean

  If WholeIsNegative(Value) Then
    Digits = WholeToDecimal(WholeNegate(Value, Overflow))
  Else
    Digits = WholeToDecimal(Value)
  End If
  If (Len(Digits) < 5) Then Digits = String$((5 - Len(Digits)), "0") & Digits
  Places = Right$(Digits, 4)
  Do While (Right$(Places, 1) = "0")
    Places = Left$(Places, (Len(Places) - 1))
  Loop
  CurrencyText = Left$(Digits, (Len(Digits) - 4))
  If (Len(Places) > 0) Then CurrencyText = CurrencyText & "." & Places
  If WholeIsNegative(Value) Then CurrencyText = "-" & CurrencyText
End Function

'Works out a + - * / or ^ (Operation) of two Singles or Doubles (their bits, FloatBits; both of the kind Numeric,
'^ of two Doubles) in a constant's expression (Node: the operator) as a program would, and sets Result. Refuses
'what a program would fail on (VB6 refuses it when compiling: Overflow, Division by zero, Invalid procedure
'call). ^ is worked out with the library's own steps (FloatPowerAsProgram), so it gets the bits the program
'would: math is the same in constants as in the program (owner, 2026-12-17; whole powers too since 0.0.239).
'Returns False after recording an error.
Private Function ConstantFloatStep(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long, ByVal Operation As String, _
    ByVal LeftValue As String, ByVal RightValue As String, ByVal Numeric As Long, ByRef Result As String) As Boolean
  Dim Code As Long

  If (Operation = "^") Then
    Code = FloatPowerAsProgram(LeftValue, RightValue, Result)
  Else
    Code = FloatArithmetic(Operation, LeftValue, RightValue, (Numeric = TYPE_SINGLE), Result)
  End If
  Select Case Code
    Case 0
      ConstantFloatStep = True
    Case 11
      SetErrorAt Unit, Unit.Nodes(Node).Token, "Division by zero in the value of " & ConstantTitle(Unit, Constant) & "."
    Case 5
      If FloatIsZero(LeftValue) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "0 ^ a power below 0 in the value of " & ConstantTitle(Unit, Constant) & _
          " (VB6: Invalid procedure call or argument)."
      Else
        SetErrorAt Unit, Unit.Nodes(Node).Token, "A number below 0 ^ a power that is no whole number in the value of " & _
          ConstantTitle(Unit, Constant) & " (VB6: Invalid procedure call or argument)."
      End If
    Case Else
      If (Operation = "/") And FloatIsZero(LeftValue) Then
        SetErrorAt Unit, Unit.Nodes(Node).Token, "0 / 0 in the value of " & ConstantTitle(Unit, Constant) & " (VB6: Overflow)."
      Else
        SetErrorAt Unit, Unit.Nodes(Node).Token, "The value of " & ConstantTitle(Unit, Constant) & " is too large for " & _
          TypeTitle(Numeric, True) & " while it is worked out (VB6: Overflow)."
      End If
  End Select
End Function

'Gives a member of an Enum written without a value (Constant) the value of the member before it plus 1, or 0
'when it is the first (VB6). It waits while the one before has no value yet (it waits for another module's
'constant). VB6 makes the member after 2147483647 -2147483648; UBE refuses it, as an obvious error
'(LANGUAGE.md). Returns False after recording an error.
Private Function EvaluateNextMember(Unit As SourceUnit, ByVal Constant As Long) As Boolean
  Dim Previous As Long
  Dim Value As String
  Dim Overflow As Boolean

  Previous = Unit.Nodes(Constant).Member
  If (Previous = 0) Then
    Value = WholeZero()
  ElseIf (Len(Unit.Nodes(Previous).Value) = 0) Then
    Unit.Nodes(Constant).Origin = Previous
    EvaluateNextMember = True
    Exit Function
  Else
    Value = WholeAdd(Unit.Nodes(Previous).Value, WholeFromDecimal("1", Overflow), Overflow)
  End If
  If Not WholeIsBetween(Value, TypeSmallest(TYPE_LONG), TypeLargest(TYPE_LONG)) Then
    SetErrorAt Unit, Unit.Nodes(Constant).Token, "The value of " & TokenText(Unit, Unit.Nodes(Constant).Token) & ", " & WholeToDecimal(Value) & _
      " (the member before it plus 1), does not fit in a Long (" & TypeSmallest(TYPE_LONG) & " to " & TypeLargest(TYPE_LONG) & _
      "). VB6 would make it " & TypeSmallest(TYPE_LONG) & "; give it a value of its own."
    Exit Function
  End If
  Unit.Nodes(Constant).Flags = TYPE_LONG
  Unit.Nodes(Constant).Value = Value
  EvaluateNextMember = True
End Function

'Returns the value of a string in quotes as a String constant has it: "$" and its UTF-16 characters
'(StringUnits).
Private Function StringTokenValue(Unit As SourceUnit, ByVal Token As Long) As String
  Dim Units() As Long
  Dim Count As Long
  Dim Index As Long
  Dim Text As String

  Count = StringUnits(Unit, Token, Units)
  Text = String$((Count + 1), 0)
  Mid$(Text, 1, 1) = "$"
  For Index = 0 To (Count - 1)
    Mid$(Text, (Index + 2), 1) = ChrW$(Units(Index))
  Next Index
  StringTokenValue = Text
End Function

'Returns a number, Boolean or Date of a constant's expression (Numeric, Kind) as CStr writes it in a program:
'True or False, a Currency, Single, Double or Date as its text, a whole number in decimal. With the "$" in front.
Private Function ConstantNumberText(ByVal Value As String, ByVal Numeric As Long, ByVal Kind As Long) As String
  If (Kind = VALUE_BOOLEAN) Then
    If WholeIsZero(Value) Then ConstantNumberText = "$False" Else ConstantNumberText = "$True"
  ElseIf (Numeric = TYPE_CURRENCY) Then
    ConstantNumberText = "$" & CurrencyText(Value)
  ElseIf (Numeric = TYPE_DATE) Then
    ConstantNumberText = "$" & DateBitsText(Value)
  ElseIf IsFloatType(Numeric) Then
    ConstantNumberText = "$" & FloatToText(Value, FloatDigits(Numeric))
  Else
    ConstantNumberText = "$" & WholeToDecimal(Value)
  End If
End Function

'Returns how many significant digits CStr writes of a Single (7) or Double (15).
Private Function FloatDigits(ByVal Numeric As Long) As Long
  If (Numeric = TYPE_SINGLE) Then FloatDigits = 7 Else FloatDigits = 15
End Function

'Returns a value of a constant's expression (Kind: a VALUE_) as a String joined with & makes it: a String as
'it is, a Boolean as True or False, a whole number in decimal (it fits a LongLong). With the "$" in front.
Private Function ConstantPiece(ByVal Value As String, ByVal Kind As Long) As String
  If (Kind = VALUE_STRING) Then
    ConstantPiece = Value
  ElseIf (Kind = VALUE_BOOLEAN) Then
    If WholeIsZero(Value) Then ConstantPiece = "$False" Else ConstantPiece = "$True"
  Else
    ConstantPiece = "$" & WholeToDecimal(Value)
  End If
End Function

'Returns the order of two String values of constants (-1, 0 or 1), by UTF-16 character, as a program
'compares them (binary).
Private Function StringOrder(First As String, Other As String) As Long
  If (First = Other) Then
    StringOrder = 0
  ElseIf (First < Other) Then
    StringOrder = -1
  Else
    StringOrder = 1
  End If
End Function

'Sets a lower limit than MAX_CONSTANT_CHARACTERS for a String constant made by joining (StringConstantLimit): the
'compiler's -string-constant-limit, for the tests. 0: that limit.
Public Sub SetStringConstantLimit(ByVal Characters As Long)
  StringConstantLimit = Characters
End Sub

'Joins two String values of a constant's expression (Front & Back, each "$" and its characters) into Joined,
'with no copies on the way (T45 item 9, 0.0.295: a String constant has no fixed limit). A result of more than
'MAX_CONSTANT_CHARACTERS is refused as not built yet. Without memory for it, or on any other run-time error, records the
'constant's error (EvaluateConstant has no handler: CopyConstantText). Returns False after recording an error.
Private Function JoinConstantText(Unit As SourceUnit, ByVal Constant As Long, Front As String, Back As String, Joined As String) As Boolean
  Dim Overflow As Boolean
  Dim Limit As Long

  On Error GoTo Failed
  Limit = MAX_CONSTANT_CHARACTERS
  If ((StringConstantLimit > 0) And (StringConstantLimit < Limit)) Then Limit = StringConstantLimit
  'Checked before anything is made; Back alone may pass a lower limit (a long string in quotes).
  If (((Len(Back) - 1) > Limit) Or ((Len(Front) - 1) > (Limit - (Len(Back) - 1)))) Then
    'The count as a whole number of modWhole: it may pass a Long.
    If (Limit < MAX_CONSTANT_CHARACTERS) Then
      SetErrorAt Unit, Unit.Nodes(Constant).Token, "The value of " & ConstantTitle(Unit, Constant) & " would have " & _
        WholeToDecimal(WholeAdd(WholeFromDecimal(CStr(Len(Front) - 1), Overflow), WholeFromDecimal(CStr(Len(Back) - 1), Overflow), Overflow)) & _
        " characters: more than the " & CStr(Limit) & " characters -string-constant-limit allows."
    Else
      SetErrorAt Unit, Unit.Nodes(Constant).Token, "The value of " & ConstantTitle(Unit, Constant) & " would have " & _
        WholeToDecimal(WholeAdd(WholeFromDecimal(CStr(Len(Front) - 1), Overflow), WholeFromDecimal(CStr(Len(Back) - 1), Overflow), Overflow)) & _
        " characters: UBE cannot make a String constant of more than " & CStr(Limit) & " characters yet (not built yet: the " & _
        "compiler counts them in a Long, and LLVM 18 takes no constant of 4 GB)."
    End If
    Exit Function
  End If
  'Back's characters after Front's, then Front over the "$" of Back.
  Joined = String$(((Len(Front) - 1) + Len(Back)), 0)
  Mid$(Joined, Len(Front)) = Back
  Mid$(Joined, 1) = Front
  JoinConstantText = True
  Exit Function

Failed:
  SetErrorAt Unit, Unit.Nodes(Constant).Token, CaughtErrorText(Err.Number, Err.Description, "work out the value of " & ConstantTitle(Unit, Constant) & _
    " (" & CStr((Len(Front) - 1) + (Len(Back) - 1)) & " characters)")
End Function

'Works out the bounds of an array (the NODE_BOUNDs of its Dim) as far as it can: a lower bound left out is 0
'(after Option Base 1 the parser has set it to 1); a bound that uses a constant of another module without a value yet stays without
'one (EvaluateConstants tries again), and so does an array of records whose Type is not laid out yet. Once
'all are known, checks that every dimension has elements and that the array has at most 2 GB, and sets the
'Dim's Size to its bytes. The Dim's type is known. Returns False after recording an error.
Private Function EvaluateBounds(Unit As SourceUnit, Scope As NameScope, ByVal DimNode As Long) As Boolean
  Dim Bound As Long
  Dim Upper As Long
  Dim Awaited As Long
  Dim Waiting As Boolean
  Dim Overflow As Boolean
  Dim Bytes As String
  Dim Length As String
  Dim Dimension As Long

  Bound = Unit.Nodes(DimNode).Bounds
  Do While (Bound <> 0)
    If (Len(Unit.Nodes(Bound).Value) = 0) Then
      Awaited = Unit.Nodes(Bound).Origin
      If (Awaited <> 0) Then
        If (Len(Unit.Nodes(Awaited).Value) > 0) Then Awaited = 0
      End If
      If (Awaited = 0) Then
        If (Unit.Nodes(Bound).Extra = 0) Then
          Unit.Nodes(Bound).Value = WholeZero()
        ElseIf Not EvaluateConstant(Unit, Scope, Bound) Then
          Exit Function
        End If
      End If
      If (Len(Unit.Nodes(Bound).Value) = 0) Then Waiting = True
    End If
    Bound = Unit.Nodes(Bound).NextSibling
  Loop
  If Waiting Then
    EvaluateBounds = True
    Exit Function
  End If
  If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
    'An array of records waits for its Type's layout too (LayoutType).
    If (Unit.Nodes(Unit.Nodes(DimNode).Record).Size = 0) Then
      EvaluateBounds = True
      Exit Function
    End If
    Bytes = WholeFromDecimal(CStr(Unit.Nodes(Unit.Nodes(DimNode).Record).Size), Overflow)
  Else
    Bytes = WholeFromDecimal(CStr(TypeBits(Unit.Nodes(DimNode).Flags) \ 8), Overflow)
  End If
  Bound = Unit.Nodes(DimNode).Bounds
  Do While (Bound <> 0)
    Dimension = (Dimension + 1)
    Upper = Unit.Nodes(Bound).NextSibling
    If (WholeCompare(Unit.Nodes(Bound).Value, Unit.Nodes(Upper).Value) > 0) Then
      SetErrorAt Unit, Unit.Nodes(Bound).Token, "Range has no values: dimension " & CStr(Dimension) & " of " & TokenText(Unit, Unit.Nodes(DimNode).Token) & _
        " goes from " & WholeToDecimal(Unit.Nodes(Bound).Value) & " to " & WholeToDecimal(Unit.Nodes(Upper).Value) & _
        "; the lower bound cannot be above the upper one."
      Exit Function
    End If
    'Upper - Lower + 1 (minus True, which is -1); bounds fit 64 bits, so this fits 128, and so does the product.
    Length = WholeSubtract(WholeSubtract(Unit.Nodes(Upper).Value, Unit.Nodes(Bound).Value, Overflow), WholeFromBoolean(True), Overflow)
    Bytes = WholeMultiply(Bytes, Length, Overflow)
    If Not WholeIsBetween(Bytes, "0", "2147483647") Then
      SetErrorAt Unit, Unit.Nodes(DimNode).Token, TokenText(Unit, Unit.Nodes(DimNode).Token) & " would have more than 2 GB; an array that large is not supported yet."
      Exit Function
    End If
    Bound = Unit.Nodes(Upper).NextSibling
  Loop
  Unit.Nodes(DimNode).Size = WholeToLong(Bytes)
  EvaluateBounds = True
End Function

'Returns the constant that a name in a constant's value stands for, or 0 after recording why it cannot be
'used there. Constant is the constant being worked out: of its own procedure or module only the constants
'above it count (VB6: Constant expression required).
Private Function FindConstant(Unit As SourceUnit, Scope As NameScope, ByVal Constant As Long, ByVal Node As Long) As Long
  Dim Token As Long
  Dim Found As Long
  Dim Member As Long
  Dim Offset As Long

  Token = Unit.Nodes(Node).Token
  If IsWithName(Unit, Node) Then
    SetErrorAt Unit, Unit.Nodes(Node).Qualifier, FirstName(Unit, Unit.Nodes(Node).Qualifier) & _
      " is a member of the With's object or record; " & ValueOwner(Unit, Constant, False) & " can only use numbers and other constants (VB6: Constant expression required)."
    Exit Function
  ElseIf (Unit.Nodes(Node).Qualifier <> 0) Then
    'Every name of the path counts (Module2.X, E.A, Module2.E.A; Module2.X.Y is refused: VB6, measured
    '2026-12-15); a record's member is a variable's part.
    Found = FindPath(Unit, Scope, Unit.Nodes(Node).Qualifier, Token, Member, Offset)
    If (Found = 0) Then Exit Function
    If (Member <> 0) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a member of a variable; " & ValueOwner(Unit, Constant, False) & _
        " can only use numbers and other constants (VB6: Constant expression required)."
      Exit Function
    End If
  Else
    If (TokenIs(Unit, Token, "null") Or TokenIs(Unit, Token, "empty")) Then
      'Words no program can declare (IsReservedWord); the library's Empty is a Function.
      ReportWordInConstant Unit, Constant, Node
      Exit Function
    End If
    Found = FindVariable(Unit, Scope, Token)
    If (Found = 0) Then
      If HasError(Unit) Then Exit Function
      Found = LookUpProcedure(Unit, Scope, Token)
      If (Found = 0) Then
        If Not HasError(Unit) Then Found = FindBuiltInConstant(Unit, Scope, Token)
        If (Found = 0) Then
          Call FindName(Unit, Scope, Token)
          Exit Function
        End If
      End If
    End If
  End If
  If (Unit.Nodes(Found).Kind <> NODE_CONST) Then
    If (Unit.Nodes(Found).Kind = NODE_DIM) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a variable; " & ValueOwner(Unit, Constant, False) & " can only use numbers and other constants (VB6: Constant expression required)."
    Else
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is a " & ProcedureKind(Unit, Found) & _
        "; " & ValueOwner(Unit, Constant, False) & " can only use numbers and other constants (VB6: Constant expression required)."
    End If
    Exit Function
  End If
  If ((Unit.Nodes(Found).Parent = HomeOf(Unit, Constant)) And (Found >= Constant)) Then
    SetErrorAt Unit, Token, TokenText(Unit, Token) & " is declared below " & ThisTitle(Unit, Constant) & ", or is " & ThisTitle(Unit, Constant) & "; it can only use constants " & _
      "declared above it (VB6: Constant expression required)."
    Exit Function
  End If
  FindConstant = Found
End Function

'Returns the procedure or module a constant or an array's bound (NODE_BOUND, whose Parent is its Dim; a
'member's Dim has its Type as Parent) is declared in.
Private Function HomeOf(Unit As SourceUnit, ByVal Constant As Long) As Long
  If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then
    HomeOf = Unit.Nodes(Unit.Nodes(Constant).Parent).Parent
    If (Unit.Nodes(HomeOf).Kind = NODE_TYPE) Then HomeOf = Unit.Nodes(HomeOf).Parent
  Else
    HomeOf = Unit.Nodes(Constant).Parent
  End If
End Function

'Records that the word Null or Empty (Node) stands in a value worked out at compile time (Constant: its constant,
'default or bound). An Optional Variant's default of the word alone is Null or Empty (CheckOptional), and so is a
'typed one's Empty, and Empty alone is the value of a typed constant, an Enum's member or a bound (IsTypedEmpty).
'VB6 takes them in a constant without a type too (measured 2026-12-21: Const C = Null, Optional V = Null + 1),
'which makes the constant a Variant: not built yet. Null alone as a typed constant's or an Enum member's value VB6
'refuses (measured 2026-12-21: Invalid use of Null), and so does UBE. Null in a constant's expression makes a Variant
'too, so it waits for constants of type Variant (in code it is a Variant holding Null since 0.0.301 fix round 1,
'IsNullAsVariant).
Private Sub ReportWordInConstant(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long)
  Dim Word As String
  Dim Alone As Boolean

  Word = TokenText(Unit, Unit.Nodes(Node).Token)
  If (Unit.Nodes(Constant).Kind = NODE_CONST) Then Alone = (Not IsDefaultValue(Unit, Constant) And (Unit.Nodes(Constant).Extra = Node))
  If (Alone And (Unit.Nodes(Constant).Record <> 0)) Then
    'Empty alone is 0 there (IsTypedEmpty): this is Null.
    SetErrorAt Unit, Unit.Nodes(Node).Token, "An Enum's member is a Long, which cannot hold Null; only a Variant can (VB6: Invalid use of Null)."
  ElseIf (Alone And (Unit.Nodes(Constant).Flags <> TYPE_NONE)) Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, TokenText(Unit, Unit.Nodes(Constant).Token) & " is a constant of type " & TypeTitle(Unit.Nodes(Constant).Flags, False) & _
      ", which cannot hold Null; only a Variant can (VB6: Invalid use of Null)."
  ElseIf Alone Then
    If TokenIs(Unit, Unit.Nodes(Node).Token, "null") Then
      'Only a Variant holds Null, so a type is no way out.
      SetErrorAt Unit, Unit.Nodes(Node).Token, "A constant of Null (Const C = Null) is a constant of type Variant, which UBE has not built yet; write " & _
        "Null itself where it is used."
    Else
      SetErrorAt Unit, Unit.Nodes(Node).Token, "A constant of " & Word & " (Const C = " & Word & ") is a constant of type Variant, which UBE has not " & _
        "built yet; write " & Word & " itself where it is used, or give the constant a type (Const C As Long = Empty is 0)."
    End If
  ElseIf TokenIs(Unit, Unit.Nodes(Node).Token, "null") Then
    SetErrorAt Unit, Unit.Nodes(Node).Token, "Null can only be stored into a Variant, passed for a Variant parameter or be an Optional Variant's " & _
      "default alone (= Null); in the expression of a constant or a default it is not built yet: its value is a Variant, and UBE has no " & _
      "constants of type Variant yet (where VB6 needs a value of another type, it fails there with Invalid use of Null, error 94)."
  Else
    SetErrorAt Unit, Unit.Nodes(Node).Token, "Empty in an expression in " & ValueOwner(Unit, Constant, False) & " is not built yet (Empty alone is); write " & _
      EmptyAdvice(Unit, Constant) & " instead."
  End If
End Sub

'Tells whether Node, a name in the value of Constant, is the word Empty alone as the value of a constant with a
'type (Const L As Long = Empty), an Enum's member or an array's bound: that type's empty value (EvaluateConstant).
'Not a constant without a type (a Variant then: ReportWordInConstant) nor a default (CheckOptional).
Private Function IsTypedEmpty(Unit As SourceUnit, ByVal Constant As Long, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Constant).Extra <> Node) Then Exit Function
  If (Unit.Nodes(Node).Qualifier <> 0) Then Exit Function
  If Not TokenIs(Unit, Unit.Nodes(Node).Token, "empty") Then Exit Function
  If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then
    IsTypedEmpty = True
  ElseIf (Unit.Nodes(Constant).Kind = NODE_CONST) Then
    If IsDefaultValue(Unit, Constant) Then Exit Function
    IsTypedEmpty = ((Unit.Nodes(Constant).Record <> 0) Or (Unit.Nodes(Constant).Flags <> TYPE_NONE))
  End If
End Function

'Returns what a program writes for Empty in the value of Constant (a bound, an Enum's member, a constant or a
'default, by its type), for messages: 0, "" or False.
Private Function EmptyAdvice(Unit As SourceUnit, ByVal Constant As Long) As String
  Dim TypeCode As Long

  If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then
    EmptyAdvice = "0"
    Exit Function
  End If
  If (Unit.Nodes(Constant).Record <> 0) Then
    EmptyAdvice = "0"
    Exit Function
  End If
  TypeCode = Unit.Nodes(Constant).Flags
  If IsDefaultValue(Unit, Constant) Then TypeCode = Unit.Nodes(Unit.Nodes(Constant).Parent).Flags
  If (TypeCode = TYPE_STRING) Then
    EmptyAdvice = """"""
  ElseIf (TypeCode = TYPE_BOOLEAN) Then
    EmptyAdvice = "False"
  ElseIf ((TypeCode = TYPE_NONE) Or (TypeCode = TYPE_RECORD)) Then
    EmptyAdvice = "0, or """" where text is joined"
  Else
    EmptyAdvice = "0"
  End If
End Function

'Returns what a value worked out at compile time belongs to, for messages: "a constant's value" or "an
'array's bound" (Capital: with a capital first letter).
Private Function ValueOwner(Unit As SourceUnit, ByVal Constant As Long, ByVal Capital As Boolean) As String
  If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then
    If Capital Then ValueOwner = "An array's bound" Else ValueOwner = "an array's bound"
  ElseIf IsDefaultValue(Unit, Constant) Then
    If Capital Then ValueOwner = "A default value" Else ValueOwner = "a default value"
  Else
    If Capital Then ValueOwner = "A constant's value" Else ValueOwner = "a constant's value"
  End If
End Function

'Returns the name of a constant, or "this bound" for an array's bound, for messages.
Private Function ConstantTitle(Unit As SourceUnit, ByVal Constant As Long) As String
  If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then
    ConstantTitle = "this bound"
  ElseIf IsDefaultValue(Unit, Constant) Then
    ConstantTitle = "the default of " & TokenText(Unit, Unit.Nodes(Constant).Token)
  Else
    ConstantTitle = TokenText(Unit, Unit.Nodes(Constant).Token)
  End If
End Function

'Returns "this constant" or "this bound", for messages.
Private Function ThisTitle(Unit As SourceUnit, ByVal Constant As Long) As String
  If (Unit.Nodes(Constant).Kind = NODE_BOUND) Then ThisTitle = "this bound" Else ThisTitle = "this constant"
End Function

'Tells whether a constant is the default of an Optional parameter (its Parent is the parameter's Dim).
Private Function IsDefaultValue(Unit As SourceUnit, ByVal Constant As Long) As Boolean
  If (Unit.Nodes(Constant).Kind <> NODE_CONST) Then Exit Function
  If (Unit.Nodes(Constant).Parent = 0) Then Exit Function
  IsDefaultValue = (Unit.Nodes(Unit.Nodes(Constant).Parent).Kind = NODE_DIM)
End Function

'Tells whether a comparison holds, from the order of its two sides (-1, 0 or 1) and its COMPARE_ value.
Private Function IsComparisonTrue(ByVal Order As Long, ByVal Comparison As Long) As Boolean
  Select Case Comparison
    Case COMPARE_EQUAL
      IsComparisonTrue = (Order = 0)
    Case COMPARE_NOT_EQUAL
      IsComparisonTrue = (Order <> 0)
    Case COMPARE_LESS
      IsComparisonTrue = (Order < 0)
    Case COMPARE_GREATER
      IsComparisonTrue = (Order > 0)
    Case COMPARE_LESS_OR_EQUAL
      IsComparisonTrue = (Order <= 0)
    Case COMPARE_GREATER_OR_EQUAL
      IsComparisonTrue = (Order >= 0)
  End Select
End Function

'Tells whether a Dim is the value of a Function (the variable with the Function's name).
Private Function IsFunctionValue(Unit As SourceUnit, ByVal Declaration As Long) As Boolean
  Dim Parent As Long

  Parent = Unit.Nodes(Declaration).Parent
  If (Unit.Nodes(Parent).Kind = NODE_FUNCTION) Then IsFunctionValue = (Unit.Nodes(Parent).Link = Declaration)
End Function

'Returns the Dim node of a variable the procedure can see, or 0 after recording that it is not declared.
Private Function FindName(Unit As SourceUnit, Scope As NameScope, ByVal Token As Long) As Long
  FindName = FindVariable(Unit, Scope, Token)
  If (FindName = 0) Then
    If HasError(Unit) Then Exit Function
    If ReportHidden(Unit, Scope, Token) Then Exit Function
    If (FindEnum(Unit, Scope, Token) <> 0) Then
      SetErrorAt Unit, Token, TokenText(Unit, Token) & " is an Enum, not a value; write one of its members, as " & TokenText(Unit, Token) & ".<member> " & _
        "(VB6: Type mismatch)."
    ElseIf HasError(Unit) Then
      'Recorded.
    ElseIf IsVB6LibraryName(FoldName(TokenText(Unit, Token))) And Not IsUnknownInBrackets(Unit, Token) Then
      SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is part of VB6 but not supported by UBE yet."
    ElseIf ReportedStoreOnly(Unit, Scope, Token, 0) Then
      'A property with only a Let or a Set (W("a").M = 1 in its class).
    Else
      SetErrorAt Unit, Token, """" & TokenText(Unit, Token) & """ is not declared. Declare it with Dim before it is used."
    End If
  End If
End Function

'Makes an empty table of names.
Private Sub NewNameTable(Names As NameTable)
  Names.Size = 64
  Names.Count = 0
  ReDim Names.Keys(0 To (Names.Size - 1)) As String
  ReDim Names.Nodes(0 To (Names.Size - 1)) As Long
End Sub

'Returns the node stored for a folded name, or 0.
Private Function LookUp(Names As NameTable, ByVal Folded As String) As Long
  LookUp = LookUpHashed(Names, Folded, HashOf(Folded))
End Function

'Returns the node stored for a folded name whose hash (HashOf) is known, or 0.
Private Function LookUpHashed(Names As NameTable, ByVal Folded As String, ByVal Hash As Long) As Long
  Dim Slot As Long

  Slot = (Hash And (Names.Size - 1))
  Do While (Len(Names.Keys(Slot)) > 0)
    If (StrComp(Names.Keys(Slot), Folded, vbBinaryCompare) = 0) Then
      LookUpHashed = Names.Nodes(Slot)
      Exit Function
    End If
    Slot = ((Slot + 1) And (Names.Size - 1))
  Loop
End Function

'Stores a folded name that is not in the table yet; the table doubles when half full.
Private Sub AddName(Names As NameTable, ByVal Folded As String, ByVal Node As Long)
  Dim OldKeys() As String
  Dim OldNodes() As Long
  Dim Index As Long
  Dim Slot As Long

  If (((Names.Count + 1) * 2&) > Names.Size) Then
    OldKeys = Names.Keys
    OldNodes = Names.Nodes
    Names.Size = (Names.Size * 2&)
    ReDim Names.Keys(0 To (Names.Size - 1)) As String
    ReDim Names.Nodes(0 To (Names.Size - 1)) As Long
    Names.Count = 0
    For Index = 0 To UBound(OldKeys)
      If (Len(OldKeys(Index)) > 0) Then AddName Names, OldKeys(Index), OldNodes(Index)
    Next Index
  End If
  Slot = (HashOf(Folded) And (Names.Size - 1))
  Do While (Len(Names.Keys(Slot)) > 0)
    Slot = ((Slot + 1) And (Names.Size - 1))
  Loop
  Names.Keys(Slot) = Folded
  Names.Nodes(Slot) = Node
  Names.Count = (Names.Count + 1)
End Sub

'Checks a number or constant standing alone (with or without a minus sign) that is stored in a TargetType:
'when it cannot fit, that is known now and refused. Returns False after recording an error.
Private Function CheckLoneNumber(Unit As SourceUnit, ByVal Top As Long, ByVal TargetType As Long) As Boolean
  Dim Number As Long
  Dim Negated As Boolean
  Dim Sign As String
  Dim Value As String
  Dim Written As String
  Dim Kind As String

  If ((TargetType = TYPE_BOOLEAN) Or IsFloatType(TargetType) Or (TargetType = TYPE_CURRENCY)) Then
    'Every number fits in a Boolean: any value but 0 becomes True. Every whole number fits a Single or Double. A
    'whole number too large for a Currency is error 6 when the program runs (VB6, measured 2026-12-11, for a
    'Double; its limits in 1/10000ths would only mislead here).
    CheckLoneNumber = True
    Exit Function
  End If
  If (Unit.Nodes(Top).Wanted = WANTED_BYTE_OF_BOOLEAN) Then
    'A Boolean constant into a Byte: True is 255 (SetStoreWanted).
    CheckLoneNumber = True
    Exit Function
  End If
  Number = Top
  If (Unit.Nodes(Top).Kind = NODE_NEGATE) Then
    Number = Unit.Nodes(Top).FirstChild
    Negated = True
  End If
  If (Unit.Nodes(Number).Kind = NODE_NUMBER) Then
    Value = NumberValue(Unit, Number)
    Written = NumberText(Unit, Number)
    Kind = "The number "
  ElseIf (Unit.Nodes(Number).Kind = NODE_NAME) Then
    If (Unit.Nodes(Unit.Nodes(Number).Link).Kind <> NODE_CONST) Then
      'Not a constant.
    ElseIf IsFloatType(Unit.Nodes(Unit.Nodes(Number).Link).Flags) Then
      'A Single or Double constant is rounded, and checked, when the program runs (error 6).
    ElseIf (Unit.Nodes(Unit.Nodes(Number).Link).Flags <> TYPE_STRING) Then
      Value = WholeToDecimal(Unit.Nodes(Unit.Nodes(Number).Link).Value)
      Written = TokenText(Unit, Unit.Nodes(Number).Token)
      Kind = "The constant "
    End If
  End If
  If (Len(Value) > 0) Then
    'The value without its sign, and whether it is negative in all.
    If (Left$(Value, 1) = "-") Then
      Value = Mid$(Value, 2)
      Negated = Not Negated
    End If
    If (Value = "0") Then Negated = False
    If Not DigitsFit(Value, Negated, TypeLargest(TargetType), TypeSmallestMagnitude(TargetType)) Then
      If (Unit.Nodes(Top).Kind = NODE_NEGATE) Then Sign = "-"
      If (Written = Value) Then
        Written = Kind & Sign & Shortened(Value)
      Else
        If Negated Then Value = "-" & Value
        Written = Kind & Sign & Shortened(Written) & " (" & Value & ")"
      End If
      SetErrorAt Unit, Unit.Nodes(Top).Token, Written & " does not fit in " & _
        TypeTitle(TargetType, True) & " (" & TypeSmallest(TargetType) & " to " & TypeLargest(TargetType) & ")."
      Exit Function
    End If
  End If
  CheckLoneNumber = True
End Function

'Tells whether digits (no leading zeros) fit below a limit, by comparing them as text (no arithmetic).
Private Function DigitsFit(ByVal Digits As String, ByVal Negated As Boolean, ByVal Largest As String, ByVal SmallestMagnitude As String) As Boolean
  Dim Limit As String

  If Negated Then Limit = SmallestMagnitude Else Limit = Largest
  If (Len(Digits) <> Len(Limit)) Then
    DigitsFit = (Len(Digits) < Len(Limit))
  Else
    DigitsFit = (StrComp(Digits, Limit, vbBinaryCompare) <= 0)
  End If
End Function

'Returns text cut to 30 characters with ... after it, for long numbers in messages.
Private Function Shortened(Text As String) As String
  If (Len(Text) > 30) Then
    Shortened = Left$(Text, 30) & "..."
  Else
    Shortened = Text
  End If
End Function
