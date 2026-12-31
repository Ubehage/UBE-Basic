VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SourceModule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One source file: its text, its tokens and its syntax tree. Node 0 means "none"; lists are chained
' through NodeNext.
Option Explicit

Public FileName As String
Public ModuleName As String
Public SymbolName As String       ' the start of its symbols: the name, with "std~" before it in std-lib
Public IsLibrary As Boolean       ' a std-lib module: may use the low-level forms
Public RootNode As Long
Public OptionConsole As Long      ' the line of the module's Option Console, or 0
Public SetCount As Long           ' its #Set lines: the name as written, the value, whether that was in quotation marks, and the line
Public CompareText As Boolean     ' Option Compare Text
Public Explicit As Boolean        ' Option Explicit
Public OptionBase As Long         ' Option Base 0 or 1: the lower bound when Dim/ReDim gives none
Public IsClass As Boolean         ' a class module (.cls)
Public NotCreatable As Boolean    ' a class with Attribute VB_Creatable = False (honoured for std-lib's)
Public Persists As Boolean        ' a class with Persistable = 1 in its header: its objects can be stored (std-lib/Kept.bas)
Public KeptId As String           ' and the CLSID that others know it by (ComServer)
Public Predeclared As Boolean     ' a class with Attribute VB_PredeclaredId = True: its name is also an object
Public SingleUse As Boolean       ' a class with MultiUse = 0 in its header: in an ActiveX EXE each object gets a process of its own
Public Exposed As Boolean         ' a class with Attribute VB_Exposed = True: users of the component see it
Public GlobalNames As Boolean     ' a class with Attribute VB_GlobalNameSpace = True: they need no object for its members
Public DefaultField As String     ' a class's variable marked as its default member (VB_UserMemId = 0)
Public FormKind As String         ' of a form: the class of std-lib that it extends (Form, MDIForm, UserControl, PropertyPage, UserDocument), else ""
Public PageNames As String        ' of a UserControl: its property pages, with | between them
Public LookNames As String        ' and its properties that the standard pages use, by name: in small letters, with | after each
Public BoundNames As String       ' and those that can show a field of a record, in the same way
Public FormData As FormFile       ' of a form: what its header has in .frx files
Public CodeLines As Long          ' of a form: the lines of its file; those after them were made from its header (FormFile)
Public ComKind As Long           ' written from a type library (ComTypes): 1 its constants, Types and functions, 2 one of its classes, 3 what a class of the program implements;
                                 ' of the component that is made (ComServer): 4 stands for an object that others made;
                                 ' 5 what forms and programs see of an ActiveX control (ComTypes.WriteHost)
Public ComHosts As Boolean        ' an Object= line names the library: VB6 also calls it by its name with Ctl after it,
Public ComNamed As Boolean        ' a Reference= line does
Public ComHosted As Boolean       ' a class of the library that has another module of kind 5
Public ComUnknown As Boolean      ' what forms see of a control whose library was not found: all of its members are looked for when the program runs
Public ComLib As String           ' the library's name and the class's, small letters
Public ComName As String
Public ComShown As Boolean        ' the project names the library: the program may use the name
Public ComIid As String           ' the GUID of the class's interface, and that of the class when New may make it
Public ComClsid As String
Public ComSource As String        ' the GUID of the interface of its events
Public ComSlots As Long            ' of an interface that the program implements: how many members its table has,
Public ComLibId As String         ' its library's GUID,
Public ComVersion As Long         ' and version (major * 65536 + minor), 0 when it does not come from IDispatch
Public ComEventIds As String      ' the numbers of its events, in order, a blank after each
Public ComOwn As Boolean          ' of the description of the component that is made
Public ComPlace As Long           ' and which class of it, from 0
Public ComRoot As Boolean         ' of it the module that others call: all of it is made
Public ComFile As String          ' the name of the library's file: the program finds a component beside itself without the registry
Public MadeToken As Long          ' and the first token and the first node of what was made
Public FirstMade As Long
Public CopyAt As Long             ' of a module of the library: the line where the project's copies of its procedures start (LibraryCopies.bas), 0: none,
Public CopyFile As String         ' the project's file that they are in,
Public CopyToken As Long          ' their first token and node, and the node after them
Public CopyNode As Long
Public CopyEnd As Long
Public GivesCallNew As Boolean    ' a module with a Public procedure of its own named CallNew,
Public SaysCallNew As Boolean     ' a module that uses the word as UBE's,
Public OwnCallNew As Boolean      ' and one where it is the program's, because another module gives it (Driver.TakeOwnWords)
Public StartCol As Long           ' the column of the statement that is parsed
Private mCol() As Long
Private mTokCol() As Long
Private mMadeLine() As Long       ' the lines of the header those lines come from

Private mSetName() As String
Private mSetValue() As String
Private mSetText() As Boolean
Private mSetLine() As Long
Private mNotes As String          ' of a class that others see: what its attributes tell about its members (AddNote)

Private mTokKind() As Long
Private mTokText() As String
Private mTokSuffix() As String
Private mTokLine() As Long
Private mTokBracket() As Boolean    ' the name was written in brackets: it is no word of the language
Private mTokCount As Long

Private mKind() As Long
Private mLine() As Long
Private mText() As String
Private mText2() As String
Private mText3() As String
Private mA() As Long
Private mB() As Long
Private mC() As Long
Private mD() As Long
Private mFieldE() As Long
Private mNext() As Long
Private mFlags() As Long
Private mTypeId() As Long
Private mTypeText() As String     ' a type name the parser does not know (a class), resolved later
Private mNodeCount As Long
Private mKeeping As Boolean       ' KeepNodes: changes are noted, so that PutBack can undo them:
Private mKeptCount As Long        ' how many nodes there were then,
Private mWasField() As Long       ' and of each change the field, the node and what was there
Private mWasNode() As Long
Private mWasNumber() As Long
Private mWasText() As String
Private mWasCount As Long
Private mDefType(0 To 25) As Long ' the type that DefInt A-Z and its kin give a first letter; 0: none

Private Sub Class_Initialize()
    ReDim mTokKind(0 To 1023): ReDim mTokText(0 To 1023): ReDim mTokSuffix(0 To 1023)
    ReDim mTokLine(0 To 1023): ReDim mTokBracket(0 To 1023)
    ReDim mTokCol(0 To 1023): ReDim mCol(0 To 1023)
    ReDim mKind(0 To 1023): ReDim mLine(0 To 1023): ReDim mText(0 To 1023)
    ReDim mText2(0 To 1023): ReDim mText3(0 To 1023)
    ReDim mA(0 To 1023): ReDim mB(0 To 1023): ReDim mC(0 To 1023): ReDim mD(0 To 1023)
    ReDim mFieldE(0 To 1023): ReDim mNext(0 To 1023): ReDim mFlags(0 To 1023): ReDim mTypeId(0 To 1023)
    ReDim mTypeText(0 To 1023)
    mNodeCount = 1   ' node 0 is "none"
End Sub

' The type of a variable, parameter or function without a type of its own (01-language.md "DefBool, DefByte, DefInt ...").
Public Function DefaultType(ByVal Name As String) As Long
    Dim k As Long
    DefaultType = TY_VARIANT
    If Name = "" Then Exit Function
    k = AscW(LCase$(Left$(Name, 1))) - 97
    If k < 0 Or k > 25 Then Exit Function
    If mDefType(k) <> 0 Then DefaultType = mDefType(k)
End Function

' DefInt and its kin for letter Letter (0 to 25). False: the letter has a type already.
Public Function SetDefault(ByVal Letter As Long, ByVal TypeId As Long) As Boolean
    If mDefType(Letter) <> 0 Then Exit Function
    mDefType(Letter) = TypeId
    SetDefault = True
End Function

' Node i was made from a form's header: its code may use what std-lib keeps for itself.
Public Function IsMade(ByVal i As Long) As Boolean
    If FirstMade > 0 Then IsMade = (i >= FirstMade)
End Function

' Node i was read from the project's copies of procedures of this module of the library.
Public Function IsCopied(ByVal i As Long) As Boolean
    If CopyNode > 0 Then IsCopied = (i >= CopyNode And i < CopyEnd)
End Function

' The names in Names ("|a|b|"), which only the copies have, get STD_MARK there: the library's own text cannot mean them.
Public Sub MarkCopyNames(ByVal Names As String)
    Dim i As Long, w As String, inType As Boolean, own As Boolean
    If CopyToken = 0 Or Names = "|" Then Exit Sub
    For i = CopyToken To mTokCount - 1
        w = LCase$(mTokText(i))
        If mTokKind(i) = TK_IDENT And w = "type" And Not mTokBracket(i) Then
            ' (Type at the start of a line, or after Public or Private; End Type)
            If mTokKind(i - 1) = TK_NEWLINE Then
                inType = True
            ElseIf mTokKind(i - 1) = TK_IDENT Then
                If LCase$(mTokText(i - 1)) = "end" Then inType = False Else inType = (InStr(" public private ", " " & LCase$(mTokText(i - 1)) & " ") > 0)
            End If
        ElseIf mTokKind(i) = TK_IDENT And InStr(Names, "|" & w & "|") > 0 Then
            own = True
            If mTokKind(i - 1) = TK_OP And (mTokText(i - 1) = "." Or mTokText(i - 1) = "!") Then
                own = False
                If mTokKind(i - 2) = TK_IDENT Then own = (LCase$(mTokText(i - 2)) = "me" Or LCase$(mTokText(i - 2)) = LCase$(ModuleName))
            ElseIf inType And mTokKind(i - 1) = TK_NEWLINE Then
                own = False                 ' (a member of a Type)
            ElseIf mTokKind(i + 1) = TK_OP And mTokText(i + 1) = ":=" Then
                own = False
            End If
            If own Then mTokText(i) = mTokText(i) & STD_MARK
        End If
    Next
End Sub

Public Sub TakeMadeLines(ByVal Form As FormFile)
    Dim k As Long
    Set FormData = Form
    CodeLines = Form.CodeLines
    ReDim mMadeLine(0 To Form.MadeCount)
    For k = 0 To Form.MadeCount - 1
        mMadeLine(k) = Form.MadeLine(k)
    Next
End Sub

' The module is what forms see of the UserControl Control (compiler/DESIGN.md "UserControls"): its source.
Public Function TakeOuter(ByVal Control As String) As String
    Dim k As Long
    CodeLines = 1
    ReDim mMadeLine(0 To 15)
    For k = 0 To 15: mMadeLine(k) = 1: Next
    TakeOuter = vbLf & "Inherits [~VBControlExtender]" & vbLf & "Friend Function [@inner]() As [~UserControl]" & vbLf & _
        "Set [@inner] = New [" & Control & "]" & vbLf & "End Function" & vbLf
End Function

' A class module with Persistable, DataSourceBehavior or DataBindingBehavior in its header extends one of std-lib's that has what these add
' (std-lib/BoundClass.cls).
' Text: its file; the result is the source to compile.
Public Function TakeBehaviors(ByVal Text As String) As String
    Dim lines() As String, i As Long, w As String, gives As Boolean, binds As Boolean, k As Long, base As String
    TakeBehaviors = Text
    If InStr(1, Left$(Text, 1000), "Data", vbTextCompare) = 0 And InStr(1, Left$(Text, 1000), "Persistable", vbTextCompare) = 0 Then Exit Function
    lines = Split(Replace(Left$(Text, 1000), vbCr, ""), vbLf)
    For i = 0 To UBound(lines)
        w = UCase$(Replace(Replace(lines(i), " ", ""), vbTab, ""))
        If w = "END" Then Exit For
        If w Like "DATASOURCEBEHAVIOR=[1-9]*" Then gives = True
        If w Like "DATABINDINGBEHAVIOR=[1-9]*" Then binds = True
        If w Like "PERSISTABLE=[1-9]*" Or w Like "PERSISTABLE=-1*" Then Persists = True
    Next
    If i > UBound(lines) Then Persists = False
    If i > UBound(lines) Or Not (gives Or binds Or Persists) Then Exit Function
    If gives And binds Then
        base = IIf(Persists, "BoundClass", "DataClass")
    ElseIf gives Then
        base = IIf(Persists, "KeptSourceClass", "DataSourceClass")
    ElseIf binds Then
        base = IIf(Persists, "KeptBoundClass", "DataBoundClass")
    Else
        base = "PersistableClass"
    End If
    FormKind = "Class"
    If Right$(Text, 1) <> vbLf Then Text = Text & vbCrLf
    CodeLines = Len(Text) - Len(Replace(Text, vbLf, ""))
    ReDim mMadeLine(0 To 1)
    mMadeLine(0) = 1: mMadeLine(1) = 1
    TakeBehaviors = Text & "Inherits [~" & base & "]" & vbCrLf
End Function

' The line of the file that line LineNo of the source stands for.
Public Function FileLine(ByVal LineNo As Long) As Long
    FileLine = LineNo
    If CodeLines = 0 Or LineNo <= CodeLines Then Exit Function
    If LineNo - CodeLines - 1 <= UBound(mMadeLine) Then FileLine = mMadeLine(LineNo - CodeLines - 1)
End Function

' ---- Tokens ----

Public Sub AddToken(ByVal Kind As Long, ByVal Text As String, ByVal Suffix As String, ByVal LineNo As Long, ByVal Col As Long)
    If mTokCount > UBound(mTokKind) Then
        Dim n As Long
        n = UBound(mTokKind) * 2 + 1
        ReDim Preserve mTokKind(0 To n): ReDim Preserve mTokText(0 To n)
        ReDim Preserve mTokSuffix(0 To n): ReDim Preserve mTokLine(0 To n)
        ReDim Preserve mTokBracket(0 To n): ReDim Preserve mTokCol(0 To n)
    End If
    If CodeLines > 0 And LineNo > CodeLines Then
        If MadeToken = 0 Then MadeToken = mTokCount
        LineNo = FileLine(LineNo)
    End If
    If CopyAt > 0 And CopyToken = 0 Then If LineNo >= CopyAt Then CopyToken = mTokCount
    mTokKind(mTokCount) = Kind
    mTokText(mTokCount) = Text
    mTokSuffix(mTokCount) = Suffix
    mTokLine(mTokCount) = LineNo
    mTokCol(mTokCount) = Col
    mTokCount = mTokCount + 1
End Sub

' The last token is a name that was written in brackets.
Public Sub MarkBracket()
    mTokBracket(mTokCount - 1) = True
End Sub

' Token i in small letters; a name in brackets keeps them, so it equals no word of the language.
Public Property Get TokLow(ByVal i As Long) As String
    TokLow = LCase$(mTokText(i))
    If mTokBracket(i) Then TokLow = "[" & TokLow & "]"
End Property

' #Set Name = Value on line LineNo; IsText: the value was a String.
Public Sub AddSetting(ByVal Name As String, ByVal Value As String, ByVal IsText As Boolean, ByVal LineNo As Long)
    ReDim Preserve mSetName(0 To SetCount): ReDim Preserve mSetValue(0 To SetCount)
    ReDim Preserve mSetText(0 To SetCount): ReDim Preserve mSetLine(0 To SetCount)
    mSetName(SetCount) = Name
    mSetValue(SetCount) = Value
    mSetText(SetCount) = IsText
    mSetLine(SetCount) = LineNo
    SetCount = SetCount + 1
End Sub

Public Property Get SetName(ByVal i As Long) As String
    SetName = mSetName(i)
End Property

Public Property Get SetValue(ByVal i As Long) As String
    SetValue = mSetValue(i)
End Property

Public Property Get SetText(ByVal i As Long) As Boolean
    SetText = mSetText(i)
End Property

Public Property Get SetLine(ByVal i As Long) As Long
    SetLine = mSetLine(i)
End Property

Public Property Get TokCount() As Long
    TokCount = mTokCount
End Property

Public Property Get TokKind(ByVal i As Long) As Long
    TokKind = mTokKind(i)
End Property

' Member (of the class itself: "") has the attribute Name with Value.
Public Sub AddNote(ByVal Member As String, ByVal Name As String, ByVal Value As String)
    mNotes = mNotes & vbLf & LCase$(Member) & "." & Name & "=" & Replace(Value, vbLf, " ") & vbLf
End Sub

Public Function NoteOf(ByVal Member As String, ByVal Name As String) As String
    Dim at As Long
    Member = vbLf & LCase$(Member) & "." & Name & "="
    at = InStr(mNotes, Member)
    If at = 0 Then Exit Function
    at = at + Len(Member)
    NoteOf = Mid$(mNotes, at, InStr(at, mNotes, vbLf) - at)
End Function

Public Property Get TokText(ByVal i As Long) As String
    TokText = mTokText(i)
End Property

Public Property Get TokSuffix(ByVal i As Long) As String
    TokSuffix = mTokSuffix(i)
End Property

Public Property Get TokCol(ByVal i As Long) As Long
    TokCol = mTokCol(i)
End Property

Public Property Get TokLine(ByVal i As Long) As Long
    TokLine = mTokLine(i)
End Property

' ---- Nodes ----

Public Function NewNode(ByVal Kind As Long, ByVal LineNo As Long) As Long
    If mNodeCount > UBound(mKind) Then
        Dim n As Long
        n = UBound(mKind) * 2 + 1
        ReDim Preserve mCol(0 To n)
        ReDim Preserve mKind(0 To n): ReDim Preserve mLine(0 To n): ReDim Preserve mText(0 To n)
        ReDim Preserve mText2(0 To n): ReDim Preserve mText3(0 To n)
        ReDim Preserve mA(0 To n): ReDim Preserve mB(0 To n): ReDim Preserve mC(0 To n)
        ReDim Preserve mD(0 To n): ReDim Preserve mFieldE(0 To n): ReDim Preserve mNext(0 To n)
        ReDim Preserve mFlags(0 To n): ReDim Preserve mTypeId(0 To n): ReDim Preserve mTypeText(0 To n)
    End If
    mKind(mNodeCount) = Kind
    mLine(mNodeCount) = LineNo
    mCol(mNodeCount) = StartCol
    NewNode = mNodeCount
    mNodeCount = mNodeCount + 1
End Function

' From here on what changes in the nodes is noted: making the code changes them (default members that are put in, elements of control arrays).
Public Sub KeepNodes()
    mKeeping = True
    mKeptCount = mNodeCount
    mWasCount = 0
End Sub

Public Property Get Keeps() As Boolean
    Keeps = mKeeping
End Property

Private Sub NoteWas(ByVal Field As Long, ByVal Node As Long, ByVal Number As Long, ByVal Was As String)
    If Node >= mKeptCount Then Exit Sub          ' (a node made since then goes away)
    If mWasCount = 0 Then ReDim mWasField(0 To 63): ReDim mWasNode(0 To 63): ReDim mWasNumber(0 To 63): ReDim mWasText(0 To 63)
    If mWasCount > UBound(mWasField) Then
        ReDim Preserve mWasField(0 To mWasCount * 2): ReDim Preserve mWasNode(0 To mWasCount * 2)
        ReDim Preserve mWasNumber(0 To mWasCount * 2): ReDim Preserve mWasText(0 To mWasCount * 2)
    End If
    mWasField(mWasCount) = Field
    mWasNode(mWasCount) = Node
    mWasNumber(mWasCount) = Number
    mWasText(mWasCount) = Was
    mWasCount = mWasCount + 1
End Sub

' The nodes are again as they were at KeepNodes, and later changes are not noted.
Public Sub PutBack()
    Dim k As Long, i As Long
    If Not mKeeping Then Exit Sub
    mKeeping = False
    For k = mWasCount - 1 To 0 Step -1
        i = mWasNode(k)
        Select Case mWasField(k)
        Case 0: mKind(i) = mWasNumber(k)
        Case 1: mA(i) = mWasNumber(k)
        Case 2: mB(i) = mWasNumber(k)
        Case 3: mC(i) = mWasNumber(k)
        Case 4: mD(i) = mWasNumber(k)
        Case 5: mFieldE(i) = mWasNumber(k)
        Case 6: mNext(i) = mWasNumber(k)
        Case 7: mFlags(i) = mWasNumber(k)
        Case 8: mTypeId(i) = mWasNumber(k)
        Case 10: mText(i) = mWasText(k)
        Case 11: mText2(i) = mWasText(k)
        Case 12: mText3(i) = mWasText(k)
        Case 13: mTypeText(i) = mWasText(k)
        End Select
    Next
    For i = mKeptCount To mNodeCount - 1
        mA(i) = 0: mB(i) = 0: mC(i) = 0: mD(i) = 0: mFieldE(i) = 0: mNext(i) = 0: mFlags(i) = 0: mTypeId(i) = 0
        mText(i) = "": mText2(i) = "": mText3(i) = "": mTypeText(i) = ""
    Next
    mNodeCount = mKeptCount
    mWasCount = 0
    Erase mWasField, mWasNode, mWasNumber, mWasText
End Sub

' Node i, a member of something, becomes a plain name.
Public Sub MakeName(ByVal i As Long)
    If mKeeping Then NoteWas 0, i, mKind(i), "": NoteWas 1, i, mA(i), ""
    mKind(i) = ND_NAME
    mA(i) = 0
End Sub

' Node i, the name UserControl, becomes Me: Base, seen as std-lib's class that it extends.
Public Sub MakeMe(ByVal i As Long, ByVal Base As Boolean)
    Text(i) = "Me"
    If Base Then Flags(i) = 1
End Sub

' Node i, an assignment, becomes a Set.
Public Sub MakeSet(ByVal i As Long)
    If mKeeping Then NoteWas 0, i, mKind(i), ""
    mKind(i) = ND_SET
End Sub

' Node i, a name, becomes Me.Name.
Public Sub MakeOfMe(ByVal i As Long)
    Dim x As Long
    x = NewNode(ND_NAME, NodeLine(i))
    Text(x) = "Me"
    If mKeeping Then NoteWas 0, i, mKind(i), "": NoteWas 1, i, mA(i), ""
    mKind(i) = ND_MEMBER
    mA(i) = x
End Sub

Public Property Get Kind(ByVal i As Long) As Long
    Kind = mKind(i)
End Property

' The column where the statement of node i starts, for the debugger, and with the line, "line:column".
Public Property Get NodeCol(ByVal i As Long) As Long
    NodeCol = mCol(i)
End Property

Public Property Get NodePlace(ByVal i As Long) As String
    NodePlace = mLine(i) & ":" & mCol(i)
End Property

Public Property Get NodeLine(ByVal i As Long) As Long
    NodeLine = mLine(i)
End Property

Public Property Get Text(ByVal i As Long) As String
    Text = mText(i)
End Property
Public Property Let Text(ByVal i As Long, ByVal Value As String)
    If mKeeping Then NoteWas 10, i, 0, mText(i)
    mText(i) = Value
End Property

Public Property Get Text2(ByVal i As Long) As String
    Text2 = mText2(i)
End Property
Public Property Let Text2(ByVal i As Long, ByVal Value As String)
    If mKeeping Then NoteWas 11, i, 0, mText2(i)
    mText2(i) = Value
End Property

Public Property Get Text3(ByVal i As Long) As String
    Text3 = mText3(i)
End Property
Public Property Let Text3(ByVal i As Long, ByVal Value As String)
    If mKeeping Then NoteWas 12, i, 0, mText3(i)
    mText3(i) = Value
End Property

Public Property Get A(ByVal i As Long) As Long
    A = mA(i)
End Property
Public Property Let A(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 1, i, mA(i), ""
    mA(i) = Value
End Property

Public Property Get B(ByVal i As Long) As Long
    B = mB(i)
End Property
Public Property Let B(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 2, i, mB(i), ""
    mB(i) = Value
End Property

Public Property Get C(ByVal i As Long) As Long
    C = mC(i)
End Property
Public Property Let C(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 3, i, mC(i), ""
    mC(i) = Value
End Property

Public Property Get D(ByVal i As Long) As Long
    D = mD(i)
End Property
Public Property Let D(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 4, i, mD(i), ""
    mD(i) = Value
End Property

Public Property Get E(ByVal i As Long) As Long
    E = mFieldE(i)
End Property
Public Property Let E(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 5, i, mFieldE(i), ""
    mFieldE(i) = Value
End Property

Public Property Get NextNode(ByVal i As Long) As Long
    NextNode = mNext(i)
End Property
Public Property Let NextNode(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 6, i, mNext(i), ""
    mNext(i) = Value
End Property

Public Property Get Flags(ByVal i As Long) As Long
    Flags = mFlags(i)
End Property
Public Property Let Flags(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 7, i, mFlags(i), ""
    mFlags(i) = Value
End Property

Public Property Get TypeId(ByVal i As Long) As Long
    TypeId = mTypeId(i)
End Property
Public Property Let TypeId(ByVal i As Long, ByVal Value As Long)
    If mKeeping Then NoteWas 8, i, mTypeId(i), ""
    mTypeId(i) = Value
End Property

Public Property Get TypeText(ByVal i As Long) As String
    TypeText = mTypeText(i)
End Property
Public Property Let TypeText(ByVal i As Long, ByVal Value As String)
    If mKeeping Then NoteWas 13, i, 0, mTypeText(i)
    mTypeText(i) = Value
End Property

Public Property Get NodeCount() As Long
    NodeCount = mNodeCount
End Property
