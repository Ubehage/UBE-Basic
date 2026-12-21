Attribute VB_Name = "modLate"
'Late binding: the members of an object whose class is known only when the program runs (As Object, a
'Variant's object), found by name then. Every class of the program gets a hidden procedure for each way its
'Public members can be reached (read or called, given a value, given an object with Set), written as UBE source
'after the class's own and parsed with it (AddLateProcedures), so the checks convert and check every argument
'as in any call; and a table that finds them by name (LateEntry; modEmit writes it). A call through such an
'object goes to a hidden procedure of the calling module that passes its arguments as Variants (modCheck:
'LateMember; modEmit: the trampoline and @ube.late.call).
Option Explicit

Public Const LATE_VALUE As Long = 1       'a member read as a value: X = O.Name, O.Twice(2)
Public Const LATE_CALL As Long = 2        'a member called as a statement: O.Run, O.Twice 2
Public Const LATE_LET As Long = 3         'a member given a value: O.Name = 1, O.Item(2) = "b"
Public Const LATE_SET As Long = 4         'a member given an object: Set O.Other = X

'What a declared type is to a hidden procedure (LateTypeKind).
Private Const KIND_NONE As Long = 0       'a record, an array or a type of another module: not reached late
Private Const KIND_VALUE As Long = 1      'a number, String, Boolean, Date or Enum
Private Const KIND_OBJECT As Long = 2     'a class or Object
Private Const KIND_VARIANT As Long = 3    'a Variant (also without As)

'The names of the hidden procedures: UBE_LateGet_<member> (read or call), UBE_LateLet_<member>,
'UBE_LateSet_<member>, and UBE_LateStore, which stores a value or an object into a Variant.
Private Const NAME_GET As String = "UBE_LateGet_"
Private Const NAME_LET As String = "UBE_LateLet_"
Private Const NAME_SET As String = "UBE_LateSet_"
Private Const NAME_STORE As String = "UBE_LateStore"

'Adds the hidden procedures of late binding to every class, the program's and the library's (Units(1 To
'Count), all parsed, for the names of their classes, Types and Enums) and parses each class again with them.
'Returns 0, or the number of a unit whose new parse failed (its error is recorded).
Public Function AddLateProcedures(Units() As SourceUnit, ByVal Count As Long) As Long
  Dim Index As Long
  Dim Text As String

  For Index = 1 To Count
    If Units(Index).IsClass Then
      Text = LateProcedures(Units, Count, Index)
      If (Len(Text) > 0) Then
        ParseWithText Units(Index), Text
        If HasError(Units(Index)) Then
          AddLateProcedures = Index
          Exit Function
        End If
      End If
    End If
  Next Index
End Function

'Puts Text after a unit's source and scans and parses the whole again, from nothing.
Private Sub ParseWithText(Unit As SourceUnit, ByVal Text As String)
  Dim Points() As Long
  Dim Count As Long
  Dim Index As Long

  Count = TextToCodePoints(Text, Points)
  ReDim Preserve Unit.Text(0 To ((Unit.TextLength + Count) - 1)) As Long
  For Index = 0 To (Count - 1)
    Unit.Text(Unit.TextLength + Index) = Points(Index)
  Next Index
  Unit.TextLength = (Unit.TextLength + Count)
  Unit.AddedText = 0
  Unit.TextRoom = 0
  Unit.TokenCount = 0
  Unit.FoldedRoom = 0   'no folded names of the old tokens (StartFoldedNames)
  Unit.NodeCount = 0
  Unit.Root = 0
  Unit.Cursor = 0
  Unit.InnermostWith = 0
  Unit.InStaticProcedure = 0
  Unit.ArrayBase = 0
  Unit.BaseToken = 0
  Unit.FirstArray = 0
  Unit.DefaultMember = 0
  ScanTokens Unit
  If Not HasError(Unit) Then ParseModule Unit
End Sub

'Returns the hidden procedures of the class Units(Index) as source text ("" when it has no Public member).
Private Function LateProcedures(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long) As String
  Dim Node As Long
  Dim Text As String
  Dim Name As String
  Dim Kind As Long

  Node = Units(Index).Nodes(Units(Index).Root).FirstChild
  Do While (Node <> 0)
    If IsLateProcedure(Units(Index), Node) Then
      Name = TokenText(Units(Index), Units(Index).Nodes(Node).Extra)
      Select Case Units(Index).Nodes(Node).Accessor
        Case PROPERTY_LET
          Text = Text & PropertyStoreText(Units, Count, Index, Node, NAME_LET & Name, False)
        Case PROPERTY_SET
          Text = Text & PropertyStoreText(Units, Count, Index, Node, NAME_SET & Name, True)
        Case Else
          Text = Text & ReadText(Units, Count, Index, Node, NAME_GET & Name)
      End Select
    ElseIf IsLateField(Units(Index), Node) Then
      Name = TokenText(Units(Index), Units(Index).Nodes(Node).Token)
      Kind = LateTypeKind(Units, Count, Units(Index), Node)
      If (Kind <> KIND_NONE) Then Text = Text & FieldText(Name, Kind)
    End If
    Node = Units(Index).Nodes(Node).NextSibling
  Loop
  If (Len(Text) = 0) Then Exit Function
  LateProcedures = vbCrLf & Text & vbCrLf & "Private Sub " & NAME_STORE & "(UBE_Target As Variant, UBE_Source As Variant)" & vbCrLf & _
    "  If IsObject(UBE_Source) Then Set UBE_Target = UBE_Source Else UBE_Target = UBE_Source" & vbCrLf & "End Sub" & vbCrLf
End Function

'Tells whether a node of a class is a Public procedure that can be reached late: a Sub, Function or property,
'not Private or Friend (VB6 reaches neither through late binding), not Class_Initialize or Class_Terminate, not
'a hidden procedure itself.
Public Function IsLateProcedure(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If ((Unit.Nodes(Node).Kind <> NODE_SUB) And (Unit.Nodes(Node).Kind <> NODE_FUNCTION)) Then Exit Function
  If (TokenIs(Unit, Unit.Nodes(Node).Token, "private") Or TokenIs(Unit, Unit.Nodes(Node).Token, "friend")) Then Exit Function
  Select Case TokenFolded(Unit, Unit.Nodes(Node).Extra)
    Case "class_initialize", "class_terminate"
      Exit Function
  End Select
  IsLateProcedure = Not IsHiddenName(TokenFolded(Unit, Unit.Nodes(Node).Extra))
End Function

'Tells whether a node of a class is a Public field (not an array; VB6 has none).
Public Function IsLateField(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Node).Link <> VARIABLE_PUBLIC) Then Exit Function
  IsLateField = (Unit.Nodes(Node).Bounds = 0)
End Function

'Tells whether a folded name is one of the hidden procedures'.
Private Function IsHiddenName(ByVal Folded As String) As Boolean
  If (Left$(Folded, 8) = "ube_late") Then IsHiddenName = True
End Function

'Returns what a Dim's declared type (Node: a parameter, a field or a Function's value, as parsed) is to a hidden
'procedure: a class or Object, a Variant, a number or String or Enum, or none of these (a
'record, an array, a type named with its module).
Private Function LateTypeKind(Units() As SourceUnit, ByVal Count As Long, Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Folded As String
  Dim Index As Long
  Dim Other As Long

  If (Unit.Nodes(Node).Bounds <> 0) Then Exit Function
  If (Unit.Nodes(Node).Qualifier <> 0) Then Exit Function
  Folded = TokenFolded(Unit, Unit.Nodes(Node).Extra)
  If (Folded = "variant") Then
    LateTypeKind = KIND_VARIANT
    Exit Function
  ElseIf (Folded = "object") Then
    LateTypeKind = KIND_OBJECT
    Exit Function
  ElseIf (TypeFromName(Folded) <> TYPE_NONE) Then
    LateTypeKind = KIND_VALUE
    Exit Function
  End If
  For Index = 1 To Count
    If Units(Index).IsClass Then
      If (FoldName(Units(Index).ModuleName) = Folded) Then
        LateTypeKind = KIND_OBJECT
        Exit Function
      End If
    End If
    Other = Units(Index).Nodes(Units(Index).Root).FirstChild
    Do While (Other <> 0)
      If (Units(Index).Nodes(Other).Kind = NODE_TYPE) Then
        If (TokenFolded(Units(Index), Units(Index).Nodes(Other).Extra) = Folded) Then Exit Function
      ElseIf (Units(Index).Nodes(Other).Kind = NODE_ENUM) Then
        If (TokenFolded(Units(Index), Units(Index).Nodes(Other).Extra) = Folded) Then LateTypeKind = KIND_VALUE
      End If
      Other = Units(Index).Nodes(Other).NextSibling
    Loop
  Next Index
End Function

'Returns the hidden procedure (Name) that reads a Function or Property Get, or calls a Sub (Node), with as
'many arguments as given (UBE_Count): those left out at the end get their defaults. A ByRef parameter of a
'type gets a variable of that type, given the argument's value before the call and back after it, so a
'variable passed itself changes (its Variant is linked to it, modCheck: IsLinkedParameter); a ByRef Variant
'parameter gets the argument itself. "" when a parameter cannot be reached late (a ParamArray, an array, a
'record). A procedure that needs at least one argument (NeedsArgument) called with none is error 449 (VB6:
'Argument not optional), as the compiler refuses that call where it sees it.
Private Function ReadText(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, ByVal Node As Long, ByVal Name As String) As String
  Dim Parameters() As Long
  Dim Total As Long
  Dim Required As Long
  Dim Given As Long
  Dim Text As String
  Dim Member As String

  If Not ParameterList(Units, Count, Index, Node, Parameters, Total, Required) Then Exit Function
  Member = "Me." & TokenText(Units(Index), Units(Index).Nodes(Node).Extra)
  Text = HeaderText(Name, Total) & TemporariesText(Units, Count, Index, Parameters, Total)
  Text = Text & "  On Error GoTo UBE_Failed" & vbCrLf & "  Select Case UBE_Count" & vbCrLf
  For Given = Required To Total
    Text = Text & "    Case " & CStr(Given) & vbCrLf & LoadsText(Units, Count, Index, Parameters, Given)
    If ((Given = 0) And (Units(Index).Nodes(Node).NeedsArgument <> 0)) Then
      Text = Text & "      Err.Raise 449" & vbCrLf
    ElseIf (Units(Index).Nodes(Node).Kind = NODE_SUB) Then
      If (Given = 0) Then
        Text = Text & "      " & Member & vbCrLf
      Else
        Text = Text & "      " & Member & " " & ArgumentsText(Units, Count, Index, Parameters, Given) & vbCrLf
      End If
    ElseIf (Given = 0) Then
      Text = Text & "      " & NAME_STORE & " UBE_R, " & Member & vbCrLf
    Else
      Text = Text & "      " & NAME_STORE & " UBE_R, " & Member & "(" & ArgumentsText(Units, Count, Index, Parameters, Given) & ")" & vbCrLf
    End If
    Text = Text & StoresText(Units, Count, Index, Parameters, Given)
  Next Given
  ReadText = Text & "  End Select" & vbCrLf & FooterText(Name)
End Function

'Returns the hidden procedure (Name) that calls a Property Let or Set (Node; IsSet for Set) with its arguments
'and then the value, the last argument. A Let whose value is no Variant or object refuses an object (VB6:
'Type mismatch, measured 2026-12-12). "" when a parameter cannot be reached late.
Private Function PropertyStoreText(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, ByVal Node As Long, ByVal Name As String, ByVal IsSet As Boolean) As String
  Dim Parameters() As Long
  Dim Total As Long
  Dim Required As Long
  Dim Given As Long
  Dim Text As String
  Dim Member As String
  Dim Store As String

  If Not ParameterList(Units, Count, Index, Node, Parameters, Total, Required) Then Exit Function
  If (Total = 0) Then Exit Function
  Member = "Me." & TokenText(Units(Index), Units(Index).Nodes(Node).Extra)
  Text = HeaderText(Name, Total) & TemporariesText(Units, Count, Index, Parameters, (Total - 1))
  Text = Text & "  On Error GoTo UBE_Failed" & vbCrLf
  If ((Not IsSet) And (LateTypeKind(Units, Count, Units(Index), Parameters(Total)) = KIND_VALUE)) Then
    Text = Text & "  If IsObject(UBE_A" & CStr(Total) & ") Then Err.Raise 13" & vbCrLf
  End If
  Text = Text & "  Select Case UBE_Count" & vbCrLf
  For Given = Required To Total
    If (Given > 0) Then
      Text = Text & "    Case " & CStr(Given) & vbCrLf & LoadsText(Units, Count, Index, Parameters, (Given - 1))
      If IsSet Then Store = "      Set " Else Store = "      "
      If (Given = 1) Then
        Text = Text & Store & Member & " = UBE_A1" & vbCrLf
      Else
        Text = Text & Store & Member & "(" & ArgumentsText(Units, Count, Index, Parameters, (Given - 1)) & ") = UBE_A" & CStr(Given) & vbCrLf
      End If
      Text = Text & StoresText(Units, Count, Index, Parameters, (Given - 1))
    End If
  Next Given
  PropertyStoreText = Text & "  End Select" & vbCrLf & FooterText(Name)
End Function

'Returns the hidden procedures of a Public field (Name, of the kind Kind): read; given a value (an object field
'goes to the default member of the object it holds in VB6: error 91 when it holds Nothing, else 438 for a class
'without one, measured 2026-12-12; default members are not built yet, so a class with one gives 438 too; a value
'field refuses an object, error 13); given an object (an object or Variant field).
Private Function FieldText(ByVal Name As String, ByVal Kind As Long) As String
  Dim Text As String

  Text = HeaderText(NAME_GET & Name, 0) & "  On Error GoTo UBE_Failed" & vbCrLf & "  " & NAME_STORE & " UBE_R, Me." & Name & vbCrLf & FooterText(NAME_GET & Name)
  Text = Text & HeaderText(NAME_LET & Name, 1) & "  On Error GoTo UBE_Failed" & vbCrLf
  If (Kind = KIND_OBJECT) Then
    Text = Text & "  If (Me." & Name & " Is Nothing) Then Err.Raise 91" & vbCrLf & "  Err.Raise 438" & vbCrLf
  Else
    If (Kind = KIND_VALUE) Then Text = Text & "  If IsObject(UBE_A1) Then Err.Raise 13" & vbCrLf
    Text = Text & "  Me." & Name & " = UBE_A1" & vbCrLf
  End If
  Text = Text & FooterText(NAME_LET & Name)
  If (Kind <> KIND_VALUE) Then
    Text = Text & HeaderText(NAME_SET & Name, 1) & "  On Error GoTo UBE_Failed" & vbCrLf & "  Set Me." & Name & " = UBE_A1" & vbCrLf & FooterText(NAME_SET & Name)
  End If
  FieldText = Text
End Function

'Returns the first lines of a hidden procedure: its declaration (the count of arguments given, then Total
'Variants) and its value's Variant.
Private Function HeaderText(ByVal Name As String, ByVal Total As Long) As String
  Dim Text As String
  Dim Index As Long

  Text = vbCrLf & "Private Function " & Name & "(ByVal UBE_Count As Long"
  For Index = 1 To Total
    Text = Text & ", UBE_A" & CStr(Index) & " As Variant"
  Next Index
  HeaderText = Text & ") As Variant" & vbCrLf & "  Dim UBE_R As Variant" & vbCrLf
End Function

'Returns the last lines of a hidden procedure: its value (an object with Set), and its error handler, which
'gives the error to the caller (a conversion's, a count's, the member's own Err.Raise). Err.Raise of Err's own
'number keeps its description (modEmit: EmitKeepErrText) and calls nothing, so it works at the stack's limit
'too; with Err.Description it lost error 28 there (reading the description needed stack; 0.0.164).
Private Function FooterText(ByVal Name As String) As String
  FooterText = "  If IsObject(UBE_R) Then Set " & Name & " = UBE_R Else " & Name & " = UBE_R" & vbCrLf & "  Exit Function" & vbCrLf & _
    "UBE_Failed:" & vbCrLf & "  Err.Raise Err.Number" & vbCrLf & "End Function" & vbCrLf
End Function

'Lists the parameters of a procedure (Node) in Parameters(1 To Total), with how many are not Optional
'(Required). Returns False when one cannot be reached late (a ParamArray, an array, a record).
Private Function ParameterList(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, ByVal Node As Long, Parameters() As Long, ByRef Total As Long, ByRef Required As Long) As Boolean
  Dim Child As Long

  Total = 0
  Required = 0
  ReDim Parameters(0 To 0) As Long
  Child = Units(Index).Nodes(Node).FirstChild
  Do While (Child <> 0)
    If IsParameter(Units(Index), Child) Then
      If (Units(Index).Nodes(Child).Length = PASSED_AS_ARGUMENTS) Then Exit Function
      If (LateTypeKind(Units, Count, Units(Index), Child) = KIND_NONE) Then Exit Function
      Total = (Total + 1)
      ReDim Preserve Parameters(0 To Total) As Long
      Parameters(Total) = Child
      If (Units(Index).Nodes(Child).Member = 0) Then Required = (Required + 1)
    End If
    Child = Units(Index).Nodes(Child).NextSibling
  Loop
  If (Units(Index).Nodes(Node).Kind = NODE_FUNCTION) Then
    If (LateTypeKind(Units, Count, Units(Index), Units(Index).Nodes(Node).Link) = KIND_NONE) Then Exit Function
  End If
  ParameterList = True
End Function

'Tells whether a parameter gets a variable of its own type in the hidden procedure: a ByRef one of a type that is
'no Variant.
Private Function NeedsTemporary(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, ByVal Parameter As Long) As Boolean
  If (Units(Index).Nodes(Parameter).Link <> PARAMETER_BYREF) Then Exit Function
  NeedsTemporary = (LateTypeKind(Units, Count, Units(Index), Parameter) <> KIND_VARIANT)
End Function

'Returns the Dims of the variables for the first Last parameters that need them (UBE_T<n>).
Private Function TemporariesText(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, Parameters() As Long, ByVal Last As Long) As String
  Dim Position As Long

  For Position = 1 To Last
    If NeedsTemporary(Units, Count, Index, Parameters(Position)) Then
      TemporariesText = TemporariesText & "  Dim UBE_T" & CStr(Position) & " As " & TokenText(Units(Index), Units(Index).Nodes(Parameters(Position)).Extra) & vbCrLf
    End If
  Next Position
End Function

'Returns the stores of the first Given arguments into their variables, before the call.
Private Function LoadsText(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, Parameters() As Long, ByVal Given As Long) As String
  Dim Position As Long

  For Position = 1 To Given
    If NeedsTemporary(Units, Count, Index, Parameters(Position)) Then
      LoadsText = LoadsText & "      " & SetWord(Units, Count, Index, Parameters(Position)) & "UBE_T" & CStr(Position) & " = UBE_A" & CStr(Position) & vbCrLf
    End If
  Next Position
End Function

'Returns the stores of the variables back into the first Given arguments, after the call.
Private Function StoresText(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, Parameters() As Long, ByVal Given As Long) As String
  Dim Position As Long

  For Position = 1 To Given
    If NeedsTemporary(Units, Count, Index, Parameters(Position)) Then
      StoresText = StoresText & "      " & SetWord(Units, Count, Index, Parameters(Position)) & "UBE_A" & CStr(Position) & " = UBE_T" & CStr(Position) & vbCrLf
    End If
  Next Position
End Function

'Returns "Set " for a parameter of an object type, else "".
Private Function SetWord(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, ByVal Parameter As Long) As String
  If (LateTypeKind(Units, Count, Units(Index), Parameter) = KIND_OBJECT) Then SetWord = "Set "
End Function

'Returns the first Given arguments of the call, separated by commas: each a variable of its own (UBE_T<n>) or
'the argument's Variant (UBE_A<n>).
Private Function ArgumentsText(Units() As SourceUnit, ByVal Count As Long, ByVal Index As Long, Parameters() As Long, ByVal Given As Long) As String
  Dim Position As Long
  Dim Text As String

  For Position = 1 To Given
    If (Position > 1) Then Text = Text & ", "
    If NeedsTemporary(Units, Count, Index, Parameters(Position)) Then
      Text = Text & "UBE_T" & CStr(Position)
    Else
      Text = Text & "UBE_A" & CStr(Position)
    End If
  Next Position
  ArgumentsText = Text
End Function

'Works out what a class (Unit, checked) does when its member Folded is reached late in the way Request
'(LATE_VALUE, LATE_CALL, LATE_LET, LATE_SET): the hidden procedure that does it (Wrapper), with how many arguments
'it takes (Required to Total; more is the error TooMany), or else the error that it is (Failure; VB6's, measured
'2026-12-12). Returns False when the class has no Public member of that name (error 438).
Public Function LateEntry(Unit As SourceUnit, ByVal Folded As String, ByVal Request As Long, ByRef Wrapper As Long, ByRef Failure As Long, ByRef Required As Long, ByRef Total As Long, ByRef TooMany As Long) As Boolean
  Dim Node As Long
  Dim Method As Long
  Dim Reader As Long
  Dim Letter As Long
  Dim Setter As Long
  Dim Field As Long

  Wrapper = 0
  Failure = 0
  Required = 0
  Total = 0
  TooMany = 450
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If IsLateProcedure(Unit, Node) Then
      If (TokenFolded(Unit, Unit.Nodes(Node).Extra) = Folded) Then
        Select Case Unit.Nodes(Node).Accessor
          Case PROPERTY_GET
            Reader = Node
          Case PROPERTY_LET
            Letter = Node
          Case PROPERTY_SET
            Setter = Node
          Case Else
            Method = Node
        End Select
      End If
    ElseIf IsLateField(Unit, Node) Then
      If (TokenFolded(Unit, Unit.Nodes(Node).Token) = Folded) Then Field = Node
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If ((((Method Or Reader) Or (Letter Or Setter)) Or Field) = 0) Then Exit Function
  LateEntry = True
  Select Case Request
    Case LATE_VALUE, LATE_CALL
      If ((Method <> 0) Or (Reader <> 0)) Then
        If (Method <> 0) Then Node = Method Else Node = Reader
        If (Reader <> 0) Then TooMany = 451
        Wrapper = FindHidden(Unit, "ube_lateget_" & Folded)
        CountParameters Unit, Node, Required, Total
      ElseIf (Field <> 0) Then
        'A field as a statement is no call (VB6: 438); with arguments it is 451.
        If (Request = LATE_CALL) Then
          Failure = 438
        Else
          Wrapper = FindHidden(Unit, "ube_lateget_" & Folded)
          TooMany = 451
        End If
      Else
        'Only a Let or Set (VB6: 450).
        Failure = 450
      End If
    Case LATE_LET
      If (Letter <> 0) Then
        Wrapper = FindHidden(Unit, "ube_latelet_" & Folded)
        CountParameters Unit, Letter, Required, Total
      ElseIf (Field <> 0) Then
        Wrapper = FindHidden(Unit, "ube_latelet_" & Folded)
        Required = 1
        Total = 1
        FieldTooMany Unit, Field, TooMany
      ElseIf (Reader <> 0) Then
        'Its object's default member (VB6: 438 for a class without one; not built yet), or no store at all (451).
        If (Unit.Nodes(Unit.Nodes(Reader).Link).Flags = TYPE_OBJECT) Then Failure = 438 Else Failure = 451
      Else
        Failure = 451
      End If
    Case LATE_SET
      If (Setter <> 0) Then
        Wrapper = FindHidden(Unit, "ube_lateset_" & Folded)
        CountParameters Unit, Setter, Required, Total
      ElseIf (Field <> 0) Then
        Wrapper = FindHidden(Unit, "ube_lateset_" & Folded)
        If (Wrapper = 0) Then Failure = 451
        Required = 1
        Total = 1
        FieldTooMany Unit, Field, TooMany
      ElseIf (Letter <> 0) Then
        Failure = 450
      Else
        Failure = 451
      End If
  End Select
  'A member that cannot be reached late (a ParamArray, an array or a record among its parameters).
  If ((Wrapper = 0) And (Failure = 0)) Then Failure = 438
End Function

'Sets the error a store into a field reached late gives with arguments (O.M(1) = 5; TooMany): 438 for a field that
'holds an object (VB6 sends the store to the default member of the object it holds: 438 for a class without one;
'default members are not built yet, so a class with one gives 438 too), else 451 (VB6, measured 2026-12-21).
Private Sub FieldTooMany(Unit As SourceUnit, ByVal Field As Long, ByRef TooMany As Long)
  If (Unit.Nodes(Field).Flags = TYPE_OBJECT) Then TooMany = 438 Else TooMany = 451
End Sub

'Counts a procedure's parameters (Total) and those that are not Optional (Required).
Private Sub CountParameters(Unit As SourceUnit, ByVal Procedure As Long, ByRef Required As Long, ByRef Total As Long)
  Dim Child As Long

  Required = 0
  Total = 0
  Child = Unit.Nodes(Procedure).FirstChild
  Do While (Child <> 0)
    If IsParameter(Unit, Child) Then
      Total = (Total + 1)
      If (Unit.Nodes(Child).Member = 0) Then Required = (Required + 1)
    End If
    Child = Unit.Nodes(Child).NextSibling
  Loop
End Sub

'Returns the hidden procedure of a class whose folded name is Folded, or 0.
Private Function FindHidden(Unit As SourceUnit, ByVal Folded As String) As Long
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_FUNCTION) Then
      If (TokenFolded(Unit, Unit.Nodes(Node).Extra) = Folded) Then
        FindHidden = Node
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Lists the folded names of a class's Public members, each once, in Names(1 To the count returned).
Public Function LateNames(Unit As SourceUnit, Names() As String) As Long
  Dim Node As Long
  Dim Folded As String
  Dim Index As Long
  Dim Count As Long
  Dim Seen As Boolean

  ReDim Names(0 To 0) As String
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    Folded = ""
    If IsLateProcedure(Unit, Node) Then
      Folded = TokenFolded(Unit, Unit.Nodes(Node).Extra)
    ElseIf IsLateField(Unit, Node) Then
      Folded = TokenFolded(Unit, Unit.Nodes(Node).Token)
    End If
    If (Len(Folded) > 0) Then
      Seen = False
      For Index = 1 To Count
        If (Names(Index) = Folded) Then Seen = True
      Next Index
      If Not Seen Then
        Count = (Count + 1)
        ReDim Preserve Names(0 To Count) As String
        Names(Count) = Folded
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  LateNames = Count
End Function
