Attribute VB_Name = "DebugEval"
' Expressions and statements that the debugger asks for, worked out in the program with the names of a frame (DebugTalk;
' compiler/DESIGN.md "The debugger"), and the rows of the Locals window. A record of a variable (CodeGen.DebugEntry), DV_BYTES long:
' +0 name (".number": what the With block of that number holds), +8 type as it is written, +16 its type word (of an array that of the elements), +24 dimensions (0 no array, -1 without bounds of
' its own), +32 the type info of a Type or class, +40 n of a String * n or what makes the object of an As New variable, +48 the bytes of an element, +56 the bounds (lower, upper),
' +64 the address, or 0 and +72 the place in the object, Type or thread block, +80 DV_ flags, +88 the kind of the elements.
Option Explicit

Private Const DV_TYPE As Long = 8
Private Const DV_WORD As Long = 16
Private Const DV_DIMS As Long = 24
Private Const DV_INFO As Long = 32
Private Const DV_FIXED As Long = 40
Private Const DV_STRIDE As Long = 48
Private Const DV_BOUNDS As Long = 56
Private Const DV_PLACE As Long = 64
Private Const DV_AT As Long = 72
Private Const DV_FLAGS As Long = 80
Private Const DV_KIND As Long = 88
Private Const DV_BYTES As Long = 96
Private Const DV_THREAD As Long = 1
Private Const DV_CONST As Long = 2
Private Const DV_PRIVATE As Long = 4
Private Const DV_INLINE As Long = 8
Private Const DV_NEW As Long = 16
Private Const DV_HELD As Long = 128
Private Const DV_PART As Long = 256

Private Const DM_VARCOUNT As Long = 40
Private Const DM_VARS As Long = 48
Private Const DM_PROCCOUNT As Long = 56
Private Const DM_PROCS As Long = 64          ' name, kind (0 Sub or Function, 1 Get, 2 Let, 3 Set), 1 Private, the record of Late
Private Const DM_TYPECOUNT As Long = 72
Private Const DM_TYPES As Long = 80          ' type info, name, number of fields, their records
Private Const DM_CLASS As Long = 88
Private Const DM_SELF As Long = 104          ' where the object of a predeclared class is
Private Const DM_NEW As Long = 112           ' what makes an object of the class (0: New does not)

Private Const LR_METHOD As Long = 24         ' in the record of a procedure for Late: its use as a Sub or Function, there the number of parameters and their names
Private Const LD_PARAMS As Long = 8
Private Const LD_NAMES As Long = 32

Private Const AD_DIMS As Long = 0
Private Const AD_BOUNDS As Long = 56

Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_VARIANT As Long = 12
Private Const VT_LONGLONG As Long = 20
Private Const VT_RECORD As Long = 36
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384

Private Const LK_METHOD As Long = 1
Private Const LK_READ As Long = 3
Private Const LK_LET As Long = 4
Private Const LK_SET As Long = 8

Private Const BY_VALUE As Long = 5           ' in the unused half of the type word of an argument: it was given with ByVal
Private Const MOST_ARGS As Long = 32
Private Const MOST_ROWS As Long = 500        ' elements of an array in one answer

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type
Private Type Places
    A(0 To 63) As LongLong
End Type
Private Type ErrBox
    A(0 To 7) As LongLong
End Type

' The text that is read, and the word at hand.
Private Type Reader
    Text As String
    At As LongLong
    From As LongLong                         ' where the word starts
    Kind As Long                             ' TK_
    Word As String
    Frame As LongLong
    Outer As Boolean                         ' the name at hand is no variable: only what can be called is looked for
End Type
Private Const TK_END As Long = 0
Private Const TK_NUMBER As Long = 1
Private Const TK_STRING As Long = 2
Private Const TK_NAME As Long = 3
Private Const TK_OP As Long = 4
Private Const TK_DATE As Long = 5

' What a name or a chain of names means.
Private Type Place
    Kind As Long                             ' PL_
    Ref As Box                               ' a reference to the variable
    Fixed As LongLong                        ' it is a String * Fixed
    Entry As LongLong                        ' the record of the variable
    Held As Variant                          ' the value; or what keeps the object of a member
    IsLoose As Boolean                       ' it is in something only Held keeps
    Arr As LongLong                          ' a descriptor made for an array in a Type
    Name As String                           ' a member of Obj, or a procedure of the module Table: not called yet
    Obj As LongLong
    Table As LongLong                        ' (of PL_GLOBAL the procedure's record)
    Maker As LongLong                        ' of an As New variable: makes its object
End Type
Private Const PL_NONE As Long = 0
Private Const PL_VALUE As Long = 1
Private Const PL_VARIABLE As Long = 2
Private Const PL_MEMBER As Long = 3
Private Const PL_PROCEDURE As Long = 4
Private Const PL_FUNCTION As Long = 5
Private Const PL_MODULE As Long = 6
Private Const PL_ERR As Long = 7             ' the member Name of Err
Private Const PL_GLOBAL As Long = 8          ' a procedure of std-lib's (Load)

Private Const TB_ERRBYTES As Long = 48       ' the program's Err is there in the thread block (Runtime),
Private Const TB_ERL As Long = 44            ' and Erl
Public PerThread DebugErr As LongLong        ' the Err of the program, put aside while the debugger works something out
Private PerThread Free As Boolean            ' what is asked may run no code (NeedsCode): a tip, and the first look at a watch
Public Const NEEDS_CODE As Long = 1001       ' the error then

' Here something of the program would run, or an object would be made.
Private Sub NeedsCode()
    If Free Then Err.Raise NEEDS_CODE, , "code would have to run"
End Sub

' ---------------------------------------------------------------- reading

Private Sub NextWord(R As Reader)
    Dim c As String, n As LongLong
    n = Len(R.Text)
    Do While R.At <= n
        c = Mid$(R.Text, R.At, 1)
        If c <> " " And c <> vbTab Then Exit Do
        R.At = R.At + 1
    Loop
    R.From = R.At
    R.Word = ""
    If R.At > n Then R.Kind = TK_END: Exit Sub
    If c = "'" Then R.Kind = TK_END: R.At = n + 1: Exit Sub
    If c = """" Then
        R.Kind = TK_STRING
        Do
            R.At = R.At + 1
            If R.At > n Then Syntax "a string has no closing quote"
            c = Mid$(R.Text, R.At, 1)
            If c = """" Then
                If Mid$(R.Text, R.At + 1, 1) <> """" Then Exit Do
                R.At = R.At + 1
            End If
            R.Word = R.Word & c
        Loop
        R.At = R.At + 1
    ElseIf c = "#" And InStr(R.At + 1, R.Text, "#") > 0 Then
        R.Kind = TK_DATE
        R.Word = Mid$(R.Text, R.At + 1, InStr(R.At + 1, R.Text, "#") - R.At - 1)
        R.At = R.At + Len(R.Word) + 2
    ElseIf IsDigit(c) Or (c = "." And IsDigit(Mid$(R.Text, R.At + 1, 1))) Then
        R.Kind = TK_NUMBER
        Do While IsDigit(c) Or c = "."
            Take R, c
        Loop
        If LCase$(c) = "e" And (IsDigit(Mid$(R.Text, R.At + 1, 1)) Or (InStr("+-", Mid$(R.Text, R.At + 1, 1)) > 0 And IsDigit(Mid$(R.Text, R.At + 2, 1)))) Then
            Take R, c
            Take R, c
            Do While IsDigit(c): Take R, c: Loop
        End If
        If c <> "" And InStr("%&^!#@", c) > 0 Then Take R, c
    ElseIf c = "&" And InStr("HhOo", Mid$(R.Text & "  ", R.At + 1, 1)) > 0 Then
        R.Kind = TK_NUMBER
        Take R, c
        Take R, c
        Do While c <> "" And InStr("0123456789abcdef", LCase$(c)) > 0: Take R, c: Loop
        If c <> "" And InStr("%&^", c) > 0 Then Take R, c
    ElseIf IsLetter(c) Or c = "[" Then
        R.Kind = TK_NAME
        If c = "[" Then
            R.At = R.At + 1
            c = Mid$(R.Text, R.At, 1)
            Do While c <> "]" And c <> "": Take R, c: Loop
            R.At = R.At + 1
        Else
            Do While IsLetter(c) Or IsDigit(c): Take R, c: Loop
            If c = "$" Or c = "%" Or c = "@" Then R.At = R.At + 1
        End If
    Else
        R.Kind = TK_OP
        Take R, c
        If (R.Word = "<" And (c = ">" Or c = "=")) Or (R.Word = ">" And c = "=") Then Take R, c
    End If
End Sub

' The letter C belongs to the word; C becomes the next one.
Private Sub Take(R As Reader, C As String)
    R.Word = R.Word & C
    R.At = R.At + 1
    C = Mid$(R.Text, R.At, 1)
End Sub

Private Function IsDigit(ByVal C As String) As Boolean
    If C <> "" Then IsDigit = (C >= "0" And C <= "9" And Len(C) = 1)
End Function

Private Function IsLetter(ByVal C As String) As Boolean
    If C = "" Then Exit Function
    IsLetter = (C = "_" Or LCase$(C) <> UCase$(C) Or AscW(C) > 191 Or AscW(C) < 0)
End Function

Private Function AtOp(R As Reader, ByVal Op As String) As Boolean
    AtOp = (R.Kind = TK_OP And R.Word = Op)
End Function

Private Function AtWord(R As Reader, ByVal Word As String) As Boolean
    If R.Kind = TK_NAME Then AtWord = (LCase$(R.Word) = Word)
End Function

Private Sub Need(R As Reader, ByVal Op As String)
    If Not AtOp(R, Op) Then Syntax "expected " & Op
    NextWord R
End Sub

Private Sub Syntax(ByVal Text As String)
    Err.Raise 5, , "Syntax error: " & Text
End Sub

' ---------------------------------------------------------------- expressions

' Out (which holds nothing) gets the value. HasFirst: the first operand is read already and is in Out.
Private Sub Expr(R As Reader, ByVal Level As Long, ByVal Out As LongLong, Optional ByVal HasFirst As Boolean)
    Dim a As Variant, b As Variant, op As String, lv As Long
    If HasFirst Then VarMove VarPtr(a), Out Else Operand R, VarPtr(a)
    Do
        op = Operator(R, lv)
        If op = "" Or lv < Level Then Exit Do
        NextWord R
        If op = "not like" Then NextWord R
        VarFree VarPtr(b)
        Expr R, lv + 1, VarPtr(b)
        Compute op, a, b
    Loop
    VarMove Out, VarPtr(a)
End Sub

Private Function Operator(R As Reader, ByRef Level As Long) As String
    Level = 0
    If R.Kind <> TK_OP And R.Kind <> TK_NAME Then Exit Function
    Operator = LCase$(R.Word)
    Select Case Operator
    Case "imp": Level = 1
    Case "eqv": Level = 2
    Case "xor": Level = 3
    Case "or": Level = 4
    Case "and": Level = 5
    Case "=", "<>", "<", ">", "<=", ">=", "like", "is": Level = 7
    Case "&": Level = 8
    Case "+", "-": Level = 9
    Case "mod": Level = 10
    Case "\": Level = 11
    Case "*", "/": Level = 12
    Case "^": Level = 14
    Case Else: Operator = ""
    End Select
End Function

Private Sub Compute(ByVal Op As String, A As Variant, B As Variant)
    Dim c As Variant
    If Op <> "is" Then If IsObject(A) Or IsObject(B) Then NeedsCode
    Select Case Op
    Case "imp": c = A Imp B
    Case "eqv": c = A Eqv B
    Case "xor": c = A Xor B
    Case "or": c = A Or B
    Case "and": c = A And B
    Case "=": c = (A = B)
    Case "<>": c = (A <> B)
    Case "<": c = (A < B)
    Case ">": c = (A > B)
    Case "<=": c = (A <= B)
    Case ">=": c = (A >= B)
    Case "like": c = A Like B
    Case "is": c = A Is B
    Case "&": c = A & B
    Case "+": c = A + B
    Case "-": c = A - B
    Case "mod": c = A Mod B
    Case "\": c = A \ B
    Case "*": c = A * B
    Case "/": c = A / B
    Case "^": c = A ^ B
    End Select
    VarMove VarPtr(A), VarPtr(c)
End Sub

Private Sub Operand(R As Reader, ByVal Out As LongLong)
    Dim v As Variant, w As String, p As Place
    w = LCase$(R.Word)
    If AtOp(R, ".") Or AtOp(R, "!") Then
        InWith R, p
        Follow R, p
        ValueOf R, p, VarPtr(v)
        LetGo p
        VarMove Out, VarPtr(v)
        Exit Sub
    End If
    Select Case R.Kind
    Case TK_NUMBER: v = NumberOf(R.Word): NextWord R
    Case TK_STRING: v = R.Word: NextWord R
    Case TK_DATE: v = DateWord(R.Word): NextWord R
    Case TK_OP
        NextWord R
        Select Case w
        Case "(": Expr R, 0, VarPtr(v): Need R, ")"
        Case "-": Expr R, 13, VarPtr(v): If IsObject(v) Then NeedsCode
            v = -v
        Case "+": Expr R, 13, VarPtr(v)
        Case Else: Syntax "an expression cannot start with " & w
        End Select
    Case TK_NAME
        Select Case w
        Case "not": NextWord R: Expr R, 6, VarPtr(v): If IsObject(v) Then NeedsCode
            v = Not v
        Case "true": v = True: NextWord R
        Case "false": v = False: NextWord R
        Case "nothing": Set v = Nothing: NextWord R
        Case "null": v = Null: NextWord R
        Case "empty": NextWord R
        Case "new": NextWord R: MakeNew R, VarPtr(v)
        Case "typeof": NextWord R: v = TypeOfIs(R)
        Case Else
            Chain R, p
            ValueOf R, p, VarPtr(v)
            LetGo p
        End Select
    Case Else
        Syntax "expected an expression"
    End Select
    VarMove Out, VarPtr(v)
End Sub

Private Function NumberOf(ByVal Word As String) As Variant
    Dim last As String, n As LongLong, k As Long
    last = Right$(Word, 1)
    If Left$(Word, 1) = "&" Then
        If InStr("%&^", last) > 0 Then Word = Left$(Word, Len(Word) - 1) Else last = ""
        For k = 3 To Len(Word)
            If LCase$(Mid$(Word, 2, 1)) = "h" Then n = n * 16 Else n = n * 8
            n = n + InStr("0123456789abcdef", LCase$(Mid$(Word, k, 1))) - 1
        Next
        If last = "^" Then NumberOf = n: Exit Function
        If n <= 65535 And last <> "&" Then
            If n > 32767 Then n = n - 65536
            NumberOf = CInt(n)
        ElseIf n <= 4294967295^ Then
            If n > 2147483647 Then n = n - 4294967296^
            NumberOf = CLng(n)
        Else
            NumberOf = n
        End If
        Exit Function
    End If
    If InStr("%&^!#@", last) > 0 Then Word = Left$(Word, Len(Word) - 1)
    Select Case last
    Case "%": NumberOf = CInt(Word): Exit Function
    Case "&": NumberOf = CLng(Word): Exit Function
    Case "^": NumberOf = CLngLng(Word): Exit Function
    Case "!": NumberOf = CSng(Val(Word)): Exit Function
    Case "@": NumberOf = CCur(Val(Word)): Exit Function
    Case "#": NumberOf = Val(Word): Exit Function
    End Select
    If InStr(Word, ".") > 0 Or InStr(LCase$(Word), "e") > 0 Or Len(Word) > 18 Then NumberOf = Val(Word): Exit Function
    n = CLngLng(Word)
    If n <= 32767 Then
        NumberOf = CInt(n)
    ElseIf n <= 2147483647 Then
        NumberOf = CLng(n)
    Else
        NumberOf = n
    End If
End Function

' New Class: Out (which holds nothing) gets the object.
Private Sub MakeNew(R As Reader, ByVal Out As LongLong)
    Dim low As String, m As LongLong, maker As LongLong, o As LongLong
    NeedsCode
    low = ClassWord(R)
    m = ModuleNamed(low)
    If m <> 0 Then
        maker = MemLongLong(m + DM_NEW)
    Else
        m = DebugGlobal(low)
        If m <> 0 Then If MemLongLong(m + 8) = 3 Then maker = MemLongLong(m + 24)
    End If
    If maker = 0 Then Err.Raise 429, , "New cannot make a " & low & " here"
    ObjDefault maker, VarPtr(o), 0
    MemLongLong(Out + 8) = o
    MemLongLong(Out) = VT_OBJECT
End Sub

' The name of a class, in lower case; of Library.Class the class.
Private Function ClassWord(R As Reader) As String
    Do
        If R.Kind <> TK_NAME Then Syntax "expected the name of a class"
        ClassWord = LCase$(R.Word)
        NextWord R
        If Not AtOp(R, ".") Then Exit Do
        NextWord R
    Loop
End Function

' TypeOf object Is Class.
Private Function TypeOfIs(R As Reader) As Boolean
    Dim p As Place, v As Variant, low As String, o As LongLong, m As LongLong, ci As LongLong, k As LongLong, number As Long
    If AtOp(R, ".") Or AtOp(R, "!") Then InWith R, p: Follow R, p Else Chain R, p
    ValueOf R, p, VarPtr(v)
    LetGo p
    If Not AtWord(R, "is") Then Syntax "expected Is"
    NextWord R
    low = ClassWord(R)
    If Not IsObject(v) Then RaiseNumber 424
    o = MemLongLong(VarPtr(v) + 8)
    If o = 0 Then RaiseNumber 91
    If low = "object" Then TypeOfIs = True: Exit Function
    If ObjForeign(o) Then NeedsCode
    m = ModuleNamed(low)
    If m <> 0 Then
        If MemLongLong(m + DM_CLASS) = 0 Then Err.Raise 13, , low & " is not a class"
        TypeOfIs = (ObjCast(o, MemLongLong(m + DM_CLASS)) <> 0)
        Exit Function
    End If
    If LCase$(VarTypeText(VarPtr(v))) = low Then TypeOfIs = True: Exit Function
    If Not ObjForeign(o) Then
        ci = MemLongLong(MemLongLong(o - MemLongLong(MemLongLong(o) - 8)) - 16)
        For k = 0 To MemLongLong(ci + 32) - 1
            If IsName(MemLongLong(ci + 64 + 16 * k), low) Then TypeOfIs = True: Exit Function
        Next
        If Not DebugConstant("%" & low, number) Then Err.Raise 13, , low & " is not known here"
    End If
End Function

' ---------------------------------------------------------------- names

Private Sub LetGo(P As Place)
    If P.Arr <> 0 Then ArrFree P.Arr: P.Arr = 0
End Sub

Private Function IsName(ByVal P As LongLong, ByVal Low As String) As Boolean
    IsName = (LCase$(DebugText(MemLongLong(P))) = Low)
End Function

' P becomes the variable with the record E: in the object, Type or frame at Base (or where the record says).
Private Sub Variable(P As Place, ByVal E As LongLong, ByVal Base As LongLong)
    Dim at As LongLong, flags As LongLong, word As LongLong, dims As LongLong
    flags = MemLongLong(E + DV_FLAGS)
    P.Entry = E
    P.Fixed = 0
    P.Maker = 0
    If (flags And DV_NEW) <> 0 Then P.Maker = MemLongLong(E + DV_FIXED)
    If (flags And DV_CONST) <> 0 Then
        VarFree VarPtr(P.Held)
        VarCopy VarPtr(P.Held), MemLongLong(E + DV_PLACE)
        P.Kind = PL_VALUE
        Exit Sub
    End If
    at = MemLongLong(E + DV_PLACE)
    If (flags And DV_THREAD) <> 0 Then Base = ThreadBlock
    If at = 0 Then at = Base + MemLongLong(E + DV_AT)
#If EditBuild Then
    If (flags And DV_PART) <> 0 Then at = DebugPart(Base + MemLongLong(E + DV_AT), at)
#End If
    If (flags And DV_HELD) <> 0 Then at = MemLongLong(at): If at = 0 Then RaiseNumber 91
    word = MemLongLong(E + DV_WORD)
    dims = MemLongLong(E + DV_DIMS)
    P.Kind = PL_VARIABLE
    P.Ref.More = MemLongLong(E + DV_INFO)
    If dims <> 0 Then
        word = word + VT_ARRAY
        If (flags And DV_INLINE) <> 0 Then
            LetGo P
            P.Arr = ArrEmbed(dims, MemLongLong(E + DV_STRIDE), MemLongLong(E + DV_KIND), MemLongLong(E + DV_INFO), at, MemLongLong(E + DV_BOUNDS))
            at = VarPtr(P.Arr)
        ElseIf dims > 0 Then
            ' (an array with bounds of its own is made at its first use)
            If MemLongLong(at) = 0 Then MemLongLong(at) = ArrNew(dims, MemLongLong(E + DV_STRIDE), MemLongLong(E + DV_KIND), MemLongLong(E + DV_INFO), 1, MemLongLong(E + DV_BOUNDS))
        End If
        If P.Maker = 0 Then P.Fixed = MemLongLong(E + DV_FIXED)
    Else
        If P.Maker = 0 Then P.Fixed = MemLongLong(E + DV_FIXED)
        If word = VT_VARIANT Then
            ' (a ByRef Variant may be a reference itself)
            If (MemInteger(at) And VT_BYREF) <> 0 Then
                P.Ref.Word = MemLongLong(at): P.Ref.Value = MemLongLong(at + 8): P.Ref.More = MemLongLong(at + 16)
                Exit Sub
            End If
        End If
    End If
    P.Ref.Word = VT_BYREF + word
    P.Ref.Value = at
End Sub

' The object of an As New variable is made at its first use.
Private Sub MadeNow(P As Place)
    If P.Maker = 0 Or P.Kind <> PL_VARIABLE Then Exit Sub
    If (P.Ref.Word And &H3FFF) <> VT_OBJECT Then Exit Sub
    If MemLongLong(P.Ref.Value) = 0 Then NeedsCode: ObjDefault P.Maker, P.Ref.Value, 0
End Sub

' .Name or !Name: P becomes what the With block around the frame's statement holds.
Private Sub InWith(R As Reader, P As Place)
    Dim b As Long, t As LongLong, e As LongLong, k As LongLong
    If R.Frame <> 0 Then b = DebugWith(R.Frame, 0)
    If b = 0 Then Syntax "there is no With block around " & R.Word
    t = MemLongLong(R.Frame + 8)
    e = EntryOf(MemLongLong(t + DP_VARS), MemLongLong(t + DP_VARCOUNT), "." & CStr(b))
    If e = 0 Then Syntax "the With block is not known"
    k = (e - MemLongLong(t + DP_VARS)) \ DV_BYTES
#If EditBuild Then
    Variable P, e, MemLongLong(DebugVars(R.Frame) + 8 * k)
#Else
    Variable P, e, MemLongLong(R.Frame + DF_VARS + 8 * k)
#End If
End Sub

' The record named Name (lower case) of the N at List, or 0.
Private Function EntryOf(ByVal List As LongLong, ByVal N As LongLong, ByVal Name As String) As LongLong
    Dim k As LongLong
    For k = 0 To N - 1
        If IsName(List + DV_BYTES * k, Name) Then EntryOf = List + DV_BYTES * k: Exit Function
    Next
End Function

Private Function VarOfModule(ByVal M As LongLong, ByVal Name As String) As LongLong
    VarOfModule = EntryOf(MemLongLong(M + DM_VARS), MemLongLong(M + DM_VARCOUNT), Name)
End Function

' The record for Late of the procedure Name with a use for Kind (LK_), or 0. Kind 0: any.
Private Function ProcOf(ByVal M As LongLong, ByVal Name As String, ByVal Kind As Long) As LongLong
    Dim k As LongLong, r As LongLong, have As Long
    For k = 0 To MemLongLong(M + DM_PROCCOUNT) - 1
        r = MemLongLong(M + DM_PROCS) + 32 * k
        If IsName(r, Name) Then
            have = MemLongLong(r + 8)
            If Kind = 0 Or ((Kind = LK_READ Or Kind = LK_METHOD) And have < 2) Or (Kind = LK_LET And have = 2) Or (Kind = LK_SET And have = 3) Then
                ProcOf = MemLongLong(r + 24)
                Exit Function
            End If
        End If
    Next
End Function

Private Function ModuleNamed(ByVal Name As String) As LongLong
    Dim k As LongLong, m As LongLong
    Do
        m = DebugModule(k)
        If m = 0 Then Exit Function
        If IsName(m, Name) Then ModuleNamed = m: Exit Function
        k = k + 1
    Loop
End Function

' The table of the class of the object at Obj, when it is one of the program's; Obj becomes its start.
Private Function ClassOf(ByRef Obj As LongLong) As LongLong
    Dim k As LongLong, m As LongLong, ci As LongLong, p As LongLong
    If ObjForeign(Obj) Then Exit Function
    p = Obj - MemLongLong(MemLongLong(Obj) - 8)
    ci = MemLongLong(MemLongLong(p) - 16)
    Do
        m = DebugModule(k)
        If m = 0 Then Exit Function
        If MemLongLong(m + DM_CLASS) = ci Then Obj = p: ClassOf = m: Exit Function
        k = k + 1
    Loop
End Function

Private Function TypeTable(ByVal Info As LongLong) As LongLong
    Dim k As LongLong, m As LongLong, j As LongLong, t As LongLong
    Do
        m = DebugModule(k)
        If m = 0 Then Exit Function
        For j = 0 To MemLongLong(m + DM_TYPECOUNT) - 1
            t = MemLongLong(m + DM_TYPES) + 32 * j
            If MemLongLong(t) = Info Then TypeTable = t: Exit Function
        Next
        k = k + 1
    Loop
End Function

Private Sub HoldObject(P As Place, ByVal Obj As LongLong)
    Dim b As Box
    b.Word = VT_OBJECT
    b.Value = Obj
    VarFree VarPtr(P.Held)
    VarCopy VarPtr(P.Held), VarPtr(b)
End Sub

' What the name at hand means, by itself.
Private Sub Name(R As Reader, P As Place)
    Dim low As String, f As LongLong, t As LongLong, m As LongLong, k As LongLong, e As LongLong, o As LongLong, pass As Long, number As Long
    Dim calls As Boolean, near As LongLong, nearAt As LongLong
    low = LCase$(R.Word)
    calls = R.Outer
    R.Outer = False
    f = R.Frame
    P.Kind = PL_NONE
    P.Name = low
    If f <> 0 Then
        t = MemLongLong(f + 8)
        o = MemLongLong(f + DF_ME)
        If low = "me" And o <> 0 Then HoldObject P, o: P.Kind = PL_VALUE: Exit Sub
        For k = 0 To MemLongLong(t + DP_VARCOUNT) - 1
            e = MemLongLong(t + DP_VARS) + DV_BYTES * k
            If IsName(e, low) Then
                ' (the Function's own name with arguments calls it)
                If k > 0 Or Mid$(LTrim$(Mid$(R.Text, R.At)), 1, 1) <> "(" Or MemLongLong(e + DV_DIMS) <> 0 Or IsName(t, low) = False Then
                    If Not calls Then
#If EditBuild Then
                        If Not Beside(R, e) Then Variable P, e, MemLongLong(DebugVars(f) + 8 * k): Exit Sub
#Else
                        If Not Beside(R, e) Then Variable P, e, MemLongLong(f + DF_VARS + 8 * k): Exit Sub
#End If
                        calls = True
                        near = e
#If EditBuild Then
                        nearAt = MemLongLong(DebugVars(f) + 8 * k)
#Else
                        nearAt = MemLongLong(f + DF_VARS + 8 * k)
#End If
                    End If
                End If
            End If
        Next
        m = MemLongLong(t + DP_MODULE)
        If Not calls Then e = VarOfModule(m, low) Else e = 0
        If e <> 0 Then
            If Not Beside(R, e) Then Variable P, e, o: Exit Sub
            calls = True
            near = e
            nearAt = o
        End If
        If ProcOf(m, low, 0) <> 0 Then P.Kind = PL_PROCEDURE: P.Table = m: P.Obj = o: Exit Sub
        If o <> 0 Then
            If Not ObjForeign(o) Then If LateId(o, low) > 0 Then P.Kind = PL_MEMBER: P.Obj = o: Exit Sub
        End If
    End If
    ' the other modules; what is Public first
    For pass = 1 To 2
        k = 0
        Do
            m = DebugModule(k)
            If m = 0 Then Exit Do
            If (MemLongLong(m + DM_FLAGS) And 1) = 0 Then
                If Not calls Then e = VarOfModule(m, low) Else e = 0
                If e <> 0 Then If pass = 1 And (MemLongLong(e + DV_FLAGS) And DV_PRIVATE) <> 0 Then e = 0
                If e <> 0 Then
                    If Not Beside(R, e) Then Variable P, e, 0: Exit Sub
                    calls = True
                    near = e
                    nearAt = 0
                End If
                If ProcOf(m, low, 0) <> 0 Then P.Kind = PL_PROCEDURE: P.Table = m: P.Obj = 0: Exit Sub
            End If
            k = k + 1
        Loop
        If pass = 1 Then
            m = ModuleNamed(low)
            If m <> 0 Then ModuleOrObject P, m: Exit Sub
            If IsFunction(low) Then P.Kind = PL_FUNCTION: Exit Sub
            If DebugConstant(low, number) Then P.Kind = PL_VALUE: P.Held = number: Exit Sub
            m = DebugGlobal(low)
            If m <> 0 Then
                If MemLongLong(m + 8) = 1 Then P.Kind = PL_GLOBAL: P.Table = MemLongLong(m + 16): Exit Sub
                If MemLongLong(m + 8) = 2 Then OwnObject P, MemLongLong(m + 16), MemLongLong(m + 24): Exit Sub
            End If
        End If
    Next
    If near <> 0 Then Variable P, near, nearAt
End Sub

' The variable E cannot be meant by the word at hand: a single value with ( after it, or a value of another type than String with $.
' Then it is the function that has its name (Compilation.PartNames, AddedNames).
Private Function Beside(R As Reader, ByVal E As LongLong) As Boolean
    Dim word As Long
    word = MemLongLong(E + DV_WORD)
    If word <> VT_STRING And Mid$(R.Text, R.At - 1, 1) = "$" Then Beside = True: Exit Function
    If MemLongLong(E + DV_DIMS) <> 0 Or word = VT_VARIANT Or word = VT_OBJECT Then Exit Function
    Beside = (Left$(LTrim$(Mid$(R.Text, R.At)), 1) = "(")
End Function

' The object at At of a predeclared class; Maker makes it when there is none yet.
Private Sub OwnObject(P As Place, ByVal At As LongLong, ByVal Maker As LongLong)
    If MemLongLong(At) = 0 Then NeedsCode: ObjDefault Maker, At, 0
    HoldObject P, MemLongLong(At)
    P.Kind = PL_VALUE
End Sub

' The name of a module, or of a form (its own object, which only the Immediate window makes).
Private Sub ModuleOrObject(P As Place, ByVal M As LongLong)
    Dim at As LongLong
    P.Kind = PL_MODULE
    P.Table = M
    at = MemLongLong(M + DM_SELF)
    If at = 0 Then Exit Sub
    If MemLongLong(at) = 0 And DebugQuiet <> 0 Then Err.Raise 91, , DebugText(MemLongLong(M)) & " is not loaded"
    OwnObject P, at, MemLongLong(M + DM_NEW)
End Sub

' A name and what follows it: .member, !name, (arguments). What is not called yet stays so at the end.
Private Sub Chain(R As Reader, P As Place)
    Dim first As String
    first = R.Word
    Name R, P
    If P.Kind = PL_NONE Then Err.Raise 1000, , first & " is not known here"
    NextWord R
    Follow R, P
End Sub

Private Sub Follow(R As Reader, P As Place)
    Dim low As String
    Do
        If AtOp(R, "(") Then
            NextWord R
            Apply R, P
        ElseIf AtOp(R, ".") Then
            NextWord R
            If R.Kind <> TK_NAME Then Syntax "expected a name after ."
            low = LCase$(R.Word)
            NextWord R
            Member P, low
        ElseIf AtOp(R, "!") Then
            Bang R, P
        Else
            Exit Do
        End If
    Loop
End Sub

' P!Name: the element "Name" of what P gives by itself.
Private Sub Bang(R As Reader, P As Place)
    Dim x As Variant
    NextWord R
    If R.Kind <> TK_NAME Then Syntax "expected a name after !"
    If P.Kind >= PL_MEMBER Then CallIt P, LK_READ, 0, 0, VarPtr(x): Keep P, VarPtr(x)
    x = R.Word
    NextWord R
    Element P, VarPtr(x), 1
End Sub

' The member Low (lower case) of what P is.
Private Sub Member(P As Place, ByVal Low As String)
    Dim m As LongLong, e As LongLong, o As LongLong, t As Long, v As LongLong, b As Box, x As Variant
    If P.Kind = PL_MODULE Then
        m = P.Table
        e = VarOfModule(m, Low)
        If e <> 0 Then Variable P, e, 0: Exit Sub
        If ProcOf(m, Low, 0) = 0 Then Err.Raise 438, , DebugText(MemLongLong(m)) & " has no " & Low
        P.Kind = PL_PROCEDURE: P.Name = Low: P.Obj = 0
        Exit Sub
    End If
    If P.Kind = PL_FUNCTION And P.Name = "err" Then P.Kind = PL_ERR: P.Name = Low: Exit Sub
    If P.Kind >= PL_MEMBER Then CallIt P, LK_READ, 0, 0, VarPtr(x): Keep P, VarPtr(x)
    MadeNow P
    If P.Kind = PL_VARIABLE Then v = VarView(VarPtr(P.Ref), VarPtr(b)) Else v = VarPtr(P.Held)
    If P.Kind = PL_VARIABLE And (P.Ref.Word And &H3FFF) = VT_RECORD Then v = VarPtr(P.Ref)
    t = MemInteger(v) And &H3FFF
    If t = VT_RECORD Then
        m = TypeTable(MemLongLong(v + 16))
        If m = 0 Then Err.Raise 438, , "the fields of this Type are not known"
        e = EntryOf(MemLongLong(m + 24), MemLongLong(m + 16), Low)
        If e = 0 Then Err.Raise 438, , DebugText(MemLongLong(m + 8)) & " has no field " & Low
        If P.Kind = PL_VALUE Then P.IsLoose = True
        Variable P, e, MemLongLong(v + 8)
        Exit Sub
    End If
    If t <> VT_OBJECT Then RaiseNumber 424
    o = MemLongLong(v + 8)
    If o = 0 Then RaiseNumber 91
    VarCopy VarPtr(x), v
    VarMove VarPtr(P.Held), VarPtr(x)
    P.IsLoose = True
    P.Obj = o
    P.Name = Low
    P.Entry = 0
    m = ClassOf(o)
    If m <> 0 Then
        e = VarOfModule(m, Low)
        If e <> 0 Then Variable P, e, o: Exit Sub
        If ProcOf(m, Low, 0) <> 0 Then P.Kind = PL_PROCEDURE: P.Table = m: P.Obj = o: Exit Sub
    End If
    P.Kind = PL_MEMBER
End Sub

' P becomes the value at V (its contents are taken).
Private Sub Keep(P As Place, ByVal V As LongLong)
    LetGo P
    VarFree VarPtr(P.Held)
    VarMove VarPtr(P.Held), V
    P.Kind = PL_VALUE
    P.Fixed = 0
    P.Maker = 0
    P.Entry = 0
    P.IsLoose = True
End Sub

' What P is, called with the N arguments at Args (24 bytes each; of a Let or Set the last is the value).
Private Sub CallIt(P As Place, ByVal Kind As Long, ByVal Args As LongLong, ByVal N As Long, ByVal Out As LongLong)
    Dim r As LongLong, texts() As String
    If P.Kind = PL_FUNCTION And P.Name = "err" And N = 0 Then P.Kind = PL_ERR: P.Name = "number"
    If Free Then If Not IsPlain(P, Kind, N) Then NeedsCode
    Select Case P.Kind
    Case PL_ERR
        MemCopy ThreadBlock, DebugErr, TB_ERRBYTES
        If Kind = LK_METHOD Then Kind = LK_READ
        LateByName ObjPtr(Err), StrPtr(P.Name), StrPtr(P.Name), Kind, Args, N, Out
        ErrSave DebugErr
    Case PL_MEMBER
        If Kind = LK_METHOD Then Kind = LK_READ
        LateOrCopy P.Obj, P.Name, P.Name, Kind, Args, N, Out
    Case PL_PROCEDURE
        r = ProcOf(P.Table, P.Name, Kind)
        If r = 0 And Kind = LK_SET Then r = ProcOf(P.Table, P.Name, LK_LET): Kind = LK_LET
        ' (of a class of the library only the project's copies are listed)
        If r = 0 And P.Obj <> 0 Then If LateId(P.Obj, P.Name) > 0 Then LateOrCopy P.Obj, P.Name, P.Name, IIf(Kind = LK_METHOD, LK_READ, Kind), Args, N, Out: Exit Sub
        If r = 0 Then Err.Raise 450, , P.Name & " cannot be used so"
        If Kind = LK_METHOD Then Kind = LK_READ
        If MemLongLong(r + LR_METHOD) <> 0 Then ForDeclare MemLongLong(r + LR_METHOD), Args, N, texts
        LateProc P.Obj, r, Kind, Args, N, Out
    Case PL_GLOBAL
        If Kind = LK_LET Or Kind = LK_SET Then RaiseNumber 450
        LateProc 0, P.Table, LK_READ, Args, N, Out
    Case PL_FUNCTION
        If P.Name = "varptr" Or P.Name = "strptr" Or P.Name = "objptr" Then AddressOf1 P.Name, Args, N, Out: Exit Sub
        If Kind = LK_LET Or Kind = LK_SET Then RaiseNumber 450
        BuiltIn P.Name, Args, N, Out
    Case Else
        Syntax "a module is no value"
    End Select
End Sub

' P can be read without any code of the program, as VB6's tips do: something of Err, a constant, or a property of an object of the library (Text1.Text).
Private Function IsPlain(P As Place, ByVal Kind As Long, ByVal N As Long) As Boolean
    If Kind <> LK_READ Or N > 0 Then Exit Function
    Select Case P.Kind
    Case PL_ERR: IsPlain = (InStr("|number|description|source|lastdllerror|helpfile|helpcontext|", "|" & P.Name & "|") > 0)
    Case PL_MEMBER: IsPlain = LateIsPlain(P.Obj, P.Name)
    Case PL_FUNCTION: IsPlain = (InStr("|erl|vbcr|vblf|vbcrlf|vbtab|vbnullstring|vbnullchar|", "|" & P.Name & "|") > 0)
    End Select
End Function

' VarPtr, StrPtr and ObjPtr of the argument at Args.
Private Sub AddressOf1(ByVal Low As String, ByVal Args As LongLong, ByVal N As Long, ByVal Out As LongLong)
    Dim v As LongLong, b As Box, x As Variant, r As LongLong
    If N <> 1 Then RaiseNumber 450
    v = Args
    If (MemInteger(v) And VT_BYREF) <> 0 Then
        If Low = "varptr" Then r = MemLongLong(v + 8)
        v = VarView(v, VarPtr(b))
    ElseIf Low = "varptr" Then
        Err.Raise 5, , "VarPtr needs a variable"
    End If
    If Low = "objptr" Then If (MemInteger(v) And &H3FFF) <> VT_OBJECT Then RaiseNumber 424
    If Low = "strptr" Then If (MemInteger(v) And &H3FFF) <> VT_STRING Then RaiseNumber 13
    If Low <> "varptr" Then r = MemLongLong(v + 8)
    x = r
    VarMove Out, VarPtr(x)
End Sub

' What a Declare takes As Any (Compilation.AddDeclareCalls): the argument becomes the value or an address. Texts keeps the texts in bytes that are
' given; what is written into them does not come back. D: the use of the procedure.
Private Sub ForDeclare(ByVal D As LongLong, ByVal Args As LongLong, ByVal N As Long, Texts() As String)
    Dim k As Long, a As LongLong, nm As String, b As Box, v As LongLong, value As LongLong, plain As Boolean, one As Variant
    For k = 0 To N - 1
        a = Args + 24 * CLngLng(k)
        plain = (MemLong(a + 4) = BY_VALUE)
        If plain Then MemLong(a + 4) = 0
        If k < MemLongLong(D + LD_PARAMS) Then nm = DebugText(MemLongLong(MemLongLong(D + LD_NAMES) + 8 * CLngLng(k))) Else nm = ""
        If InStr(nm, ".") > 0 Then
            If InStr(nm, ".val") > 0 Then plain = True
            If (MemInteger(a) And VT_BYREF) <> 0 Then v = VarView(a, VarPtr(b)) Else v = a
            If (MemInteger(a) And &H3FFF) = VT_RECORD Then
                value = MemLongLong(a + 8)
            ElseIf (MemInteger(v) And &H7FFF) = VT_STRING Then
                ReDim Preserve Texts(0 To N)
                VarCopy VarPtr(one), v
                Texts(k) = one & vbNullChar
                If InStr(nm, ".wide") = 0 Then Texts(k) = StrConv(Texts(k), vbFromUnicode)
                value = StrPtr(Texts(k))
            ElseIf plain Then
                VarCopy VarPtr(one), v
                If IsObject(one) Then value = MemLongLong(v + 8) Else value = CLngLng(one)
            ElseIf (MemInteger(a) And VT_BYREF) <> 0 Then
                value = MemLongLong(a + 8)
            Else
                ' (the address of a copy)
                ReDim Preserve Texts(0 To N)
                Texts(k) = Space$(4)
                value = StrPtr(Texts(k))
                MemLongLong(value) = MemLongLong(a + 8)
            End If
            VarFree VarPtr(one)
            VarFree a
            MemLongLong(a) = VT_LONGLONG
            MemLongLong(a + 8) = value
        End If
    Next
End Sub

' "(" is read: arguments and ")". P is called with them, or its element taken. Before a = that ends the line's left side a call waits (see Assign).
Private Sub Apply(R As Reader, P As Place)
    Dim v(0 To 31) As Variant, n As Long, x As Variant
    n = Arguments(R, VarPtr(v(0)), ")")
    Need R, ")"
    If P.Kind >= PL_MEMBER Then
        CallIt P, LK_READ, VarPtr(v(0)), n, VarPtr(x)
        Keep P, VarPtr(x)
    Else
        Element P, VarPtr(v(0)), n
    End If
End Sub

' The arguments up to Closing (or the end): variables as references, what has ByVal before it as a value. Gives their number.
Private Function Arguments(R As Reader, ByVal V As LongLong, ByVal Closing As String) As Long
    Dim p As Place, one As Variant, low As String, isRef As Boolean, isVal As Boolean
    Do Until R.Kind = TK_END Or AtOp(R, Closing)
        If Arguments >= MOST_ARGS Then Syntax "too many arguments"
        If AtOp(R, ",") Then
            MemLongLong(V + 24 * Arguments) = 10          ' left out
            MemLongLong(V + 24 * Arguments + 8) = &H80020004
        Else
            isRef = False
            isVal = AtWord(R, "byval")
            If isVal Then NextWord R
            low = LCase$(R.Word)
            VarFree VarPtr(one)
            If R.Kind = TK_NAME And InStr("|not|true|false|nothing|null|empty|new|typeof|", "|" & low & "|") = 0 Then
                Dim fresh As Place
                p = fresh
                Chain R, p
                MadeNow p
                If p.Kind = PL_VARIABLE And p.Fixed = 0 And Not p.IsLoose And p.Arr = 0 And Not isVal Then isRef = (R.Kind = TK_END Or AtOp(R, ",") Or AtOp(R, Closing))
                If isRef Then
                    MemLongLong(V + 24 * Arguments) = p.Ref.Word
                    MemLongLong(V + 24 * Arguments + 8) = p.Ref.Value
                    MemLongLong(V + 24 * Arguments + 16) = p.Ref.More
                Else
                    ValueOf R, p, VarPtr(one)
                    LetGo p
                    Expr R, 0, VarPtr(one), True
                End If
            Else
                Expr R, 0, VarPtr(one)
            End If
            If Not isRef Then VarMove V + 24 * Arguments, VarPtr(one)
            If isVal Then MemLong(V + 24 * Arguments + 4) = BY_VALUE
        End If
        Arguments = Arguments + 1
        If Not AtOp(R, ",") Then Exit Do
        NextWord R
    Loop
End Function

' The default member of the object Obj may be one that the project has a copy of.
Private Function DefaultCopied(ByVal Obj As LongLong) As Boolean
    If Obj <> 0 Then If InStr(ProjectCopiedNames, "||") > 0 Then DefaultCopied = Not ObjForeign(Obj)
End Function

' The value of the default member of the object in the Variant at V.
Private Sub ReadDefault(ByVal V As LongLong, ByVal Out As LongLong)
    NeedsCode
    If DefaultCopied(VarObject(V)) Then LateOrCopy VarObject(V), "", "", LK_READ, 0, 0, Out Else VarDefault V, Out
End Sub

' The element of the array (or the default member's result of the object) that P is.
Private Sub Element(P As Place, ByVal Args As LongLong, ByVal N As Long)
    Dim list As Places, s As Places, k As Long, v As LongLong, b As Box, t As Box, x As Variant, r As LongLong, d As LongLong
    For k = 0 To N - 1
        list.A(k) = Args + 24 * k
    Next
    MadeNow P
    If P.Kind = PL_VARIABLE Then v = VarView(VarPtr(P.Ref), VarPtr(b)) Else v = VarPtr(P.Held)
    If (MemInteger(v) And &H3FFF) < VT_ARRAY And (MemInteger(v) And &H3FFF) <> VT_OBJECT Then RaiseNumber 13
    If P.Fixed <> 0 And P.Kind = PL_VARIABLE Then
        d = MemLongLong(v + 8)
        If d = 0 Then RaiseNumber 9
        ReadIndexes VarPtr(list), N, VarPtr(s)
        P.Ref.Value = VarElementAt(d, N, VarPtr(s))
        P.Ref.Word = VT_BYREF + VT_STRING
        P.Entry = 0
        Exit Sub
    End If
    If (MemInteger(v) And &H3FFF) >= VT_ARRAY And MemLongLong(v + 8) = 0 Then RaiseNumber 9
    If (MemInteger(v) And &H3FFF) = VT_OBJECT Then NeedsCode
    If (MemInteger(v) And &H3FFF) = VT_OBJECT Then If DefaultCopied(VarObject(v)) Then LateOrCopy VarObject(v), "", "", LK_READ, Args, N, VarPtr(x): Keep P, VarPtr(x): Exit Sub
    r = VarElemRefAny(v, N, VarPtr(list), VarPtr(t), VarPtr(x))
    If r = VarPtr(x) Then Keep P, VarPtr(x): Exit Sub
    If r <> VarPtr(t) Then t.Word = VT_BYREF + VT_VARIANT: t.Value = r: t.More = 0
    If P.Kind = PL_VALUE Then P.IsLoose = True
    P.Ref = t
    P.Kind = PL_VARIABLE
    P.Entry = 0
End Sub

' Out (which holds nothing) gets the value of P; what is not called yet is called.
Private Sub ValueOf(R As Reader, P As Place, ByVal Out As LongLong)
    Select Case P.Kind
    Case PL_VALUE: VarCopy Out, VarPtr(P.Held)
    Case PL_VARIABLE
        MadeNow P
        If P.Fixed <> 0 Then
            If (P.Ref.Word And VT_ARRAY) <> 0 Then RaiseNumber 13
            MemLongLong(Out + 8) = StrFromFixed(P.Ref.Value, P.Fixed)
            MemLongLong(Out) = VT_STRING
        Else
            VarCopy Out, VarPtr(P.Ref)
        End If
    Case Else
        CallIt P, LK_READ, 0, 0, Out
    End Select
End Sub

' ---------------------------------------------------------------- statements of the Immediate window

' Runs Text: "shown" and what it shows, or "error", number and text.
Public Function EvalDo(ByVal F As LongLong, ByVal Text As String) As String
    Dim r As Reader, e As ErrBox, s As String, was As LongLong
    was = PutErr(VarPtr(e))
    On Error GoTo Failed
    r.Text = Text
    r.At = 1
    r.Frame = F
    NextWord r
    Do
        s = s & Statement(r)
        If Not AtOp(r, ":") Then Exit Do
        NextWord r
    Loop
    If r.Kind <> TK_END Then Syntax "expected the end of the line"
    EvalDo = "shown" & vbTab & DebugField(s)
Done:
    BackErr VarPtr(e), was
    Exit Function
Failed:
    EvalDo = "error" & vbTab & CStr(Err.Number) & vbTab & DebugField(Err.Description) & vbTab & DebugField(s)
    Resume Done
End Function

Private Function Statement(R As Reader) As String
    Dim p As Place, v(0 To 32) As Variant, x As Variant, n As Long, isSet As Boolean, isCall As Boolean, had As Boolean, items As Place
    Dim start As Reader, called As Place
    If R.Kind = TK_END Then Exit Function
    If AtOp(R, "?") Or AtWord(R, "print") Then NextWord R: Statement = Shown(R): Exit Function
    If AtWord(R, "debug") Then
        NextWord R: Need R, "."
        If Not AtWord(R, "print") Then Syntax "expected Print"
        NextWord R: Statement = Shown(R): Exit Function
    End If
    If AtWord(R, "set") Then isSet = True: NextWord R
    If AtWord(R, "let") Then NextWord R
    If AtWord(R, "call") Then isCall = True: NextWord R
    start = R
    Path R, p, v, n, had
    If p.Kind = PL_VARIABLE And Not had And Not isSet And Not AtOp(R, "=") And start.Kind = TK_NAME And Mid$(start.Text, start.At, 1) <> "." Then
        ' (a value is no statement: a procedure with the name of a parameter)
        start.Outer = True
        Name start, called
        If called.Kind >= PL_MEMBER Then
            LetGo p
            p = called
            NextWord start
            R = start
        End If
    End If
    If p.Kind = PL_GLOBAL And p.Name = "load" And Not had And R.Kind = TK_NAME And Not AtWord(R, "new") Then
        ' Load Name(index) makes a new element of a control array: there is none to give yet
        Path R, items, v, n, had
        If had And n = 1 And (R.Kind = TK_END Or AtOp(R, ":")) Then
            VarMove VarPtr(v(1)), VarPtr(v(0))
            p.Table = MemLongLong(DebugGlobal("loadelement") + 16)
            n = 2
        Else
            If had Then UseArguments items, v, n
            n = 1
        End If
        ValueOf R, items, VarPtr(v(0))
        LetGo items
        had = True
    End If
    If AtOp(R, "=") And Not isCall Then
        NextWord R
        Expr R, 0, VarPtr(x)
        If p.Kind < PL_MEMBER Then
            If had Then UseArguments p, v, n
            Store p, VarPtr(x), isSet
        Else
            If Not had Then n = 0
            VarMove VarPtr(v(n)), VarPtr(x)
            CallIt p, IIf(isSet, LK_SET, LK_LET), VarPtr(v(0)), n + 1, VarPtr(x)
        End If
    ElseIf isSet Then
        Syntax "expected ="
    Else
        If p.Kind < PL_MEMBER Or p.Kind = PL_MODULE Then Syntax "a value is no statement; ? shows it"
        If Not had Then n = Arguments(R, VarPtr(v(0)), ":")
        CallIt p, LK_METHOD, VarPtr(v(0)), n, VarPtr(x)
    End If
    LetGo p
End Function

' What a statement begins with: names, members and arguments. The last pair of parentheses waits (Had: its N arguments are in V) until it is
' known whether a value comes after it.
Private Sub Path(R As Reader, P As Place, V() As Variant, ByRef N As Long, ByRef Had As Boolean)
    Dim low As String
    If AtOp(R, ".") Or AtOp(R, "!") Then
        InWith R, P
    Else
        If R.Kind <> TK_NAME Then Syntax "a statement cannot start with " & R.Word
        Name R, P
        If P.Kind = PL_NONE Then Err.Raise 1000, , R.Word & " is not known here"
        NextWord R
    End If
    Do
        If AtOp(R, ".") Then
            If Had Then UseArguments P, V, N: Had = False
            NextWord R
            If R.Kind <> TK_NAME Then Syntax "expected a name after ."
            low = LCase$(R.Word)
            NextWord R
            Member P, low
        ElseIf AtOp(R, "!") Then
            If Had Then UseArguments P, V, N: Had = False
            Bang R, P
        ElseIf AtOp(R, "(") And (P.Kind < PL_MEMBER Or Had Or CloseTo(R)) Then
            If Had Then UseArguments P, V, N: Had = False
            NextWord R
            N = Arguments(R, VarPtr(V(0)), ")")
            Need R, ")"
            Had = True
        Else
            Exit Do
        End If
    Loop
End Sub

' The ( follows the name without a space: arguments in parentheses, not one expression.
Private Function CloseTo(R As Reader) As Boolean
    If R.From > 1 Then CloseTo = (Mid$(R.Text, R.From - 1, 1) <> " ")
End Function

Private Sub UseArguments(P As Place, V() As Variant, ByRef N As Long)
    Dim x As Variant, k As Long
    If P.Kind >= PL_MEMBER Then
        CallIt P, LK_READ, VarPtr(V(0)), N, VarPtr(x)
        Keep P, VarPtr(x)
    Else
        Element P, VarPtr(V(0)), N
    End If
    For k = 0 To N - 1
        VarFree VarPtr(V(k))
    Next
    N = 0
End Sub

' P = the value at X (its contents are taken).
Private Sub Store(P As Place, ByVal X As LongLong, ByVal IsSet As Boolean)
    Dim s As LongLong, t As Box
    If P.Kind <> PL_VARIABLE Then Err.Raise 5, , "that cannot be changed"
    If P.IsLoose And (MemInteger(VarPtr(P.Held)) And &H3FFF) <> VT_OBJECT Then Err.Raise 5, , "that is a copy, which cannot be changed"
    If Not IsSet Then MadeNow P
    If P.Fixed <> 0 Then
        If IsSet Then RaiseNumber 424
        If (P.Ref.Word And VT_ARRAY) <> 0 Then RaiseNumber 13
        s = VarToStr(X, 0)
        StrFixSet P.Ref.Value, P.Fixed, s, 0
        StrFree s
    ElseIf IsSet Then
        VarRefSet VarPtr(P.Ref), X
    ElseIf (P.Ref.Word And &H3FFF) = VT_OBJECT Then
        If DefaultCopied(MemLongLong(P.Ref.Value)) Then LateOrCopy MemLongLong(P.Ref.Value), "", "", LK_LET, X, 1, VarPtr(t) Else VarDefaultLet MemLongLong(P.Ref.Value), X
    Else
        If (MemInteger(X) And &H3FFF) = VT_OBJECT Then
            ReadDefault X, VarPtr(t)
            VarRefMove VarPtr(P.Ref), VarPtr(t)
        Else
            VarRefMove VarPtr(P.Ref), X
        End If
    End If
End Sub

' What ? shows: items with ; (close together) or , (the next column of 14).
Private Function Shown(R As Reader) As String
    Dim v As Variant, isOpen As Boolean, w As Variant, s As String
    Do Until R.Kind = TK_END Or AtOp(R, ":")
        If AtOp(R, ";") Then
            isOpen = True
            NextWord R
        ElseIf AtOp(R, ",") Then
            isOpen = True
            Shown = Shown & Space$(14 - Len(Shown) Mod 14)
            NextWord R
        Else
            isOpen = False
            VarFree VarPtr(v)
            Expr R, 0, VarPtr(v)
            If IsObject(v) Then
                VarFree VarPtr(w)
                ReadDefault VarPtr(v), VarPtr(w)
                VarMove VarPtr(v), VarPtr(w)
            End If
            If IsNull(v) Then
                s = "Null"
            ElseIf IsArray(v) Then
                RaiseNumber 13
            ElseIf VarType(v) = 36 Then
                RaiseNumber 13
            ElseIf VarType(v) = vbError Then
                s = CStr(v)
            Else
                s = v
                If VarType(v) <> vbString And VarType(v) <> vbBoolean And VarType(v) <> vbDate And VarType(v) <> vbEmpty Then
                    If Left$(s, 1) <> "-" Then s = " " & s
                    s = s & " "
                End If
            End If
            Shown = Shown & s
        End If
    Loop
    If Not isOpen Then Shown = Shown & vbCrLf
End Function

' ---------------------------------------------------------------- values as text

' A row of the Locals window: name, value, type, 1 when it can be opened, and the expression that means it.
Private Function Row(ByVal Name As String, ByVal V As LongLong, ByVal Declared As String, ByVal Path As String) As String
    Dim b As Box, t As Long, text As String, kind As String, more As Boolean, p As LongLong, x As Variant, isVar As Boolean
    t = MemInteger(V) And &H7FFF
    isVar = (Declared = "Variant") Or (t = VT_BYREF + VT_VARIANT)
    If (t And VT_BYREF) <> 0 And t <> VT_BYREF + VT_RECORD Then V = VarView(V, VarPtr(b)): t = MemInteger(V) And &H7FFF
    p = MemLongLong(V + 8)
    t = t And &H3FFF
    If t >= VT_ARRAY Then
        kind = Declared
        If isVar Or kind = "" Then kind = VarTypeText(V)
        If Right$(kind, 2) = "()" Then kind = Left$(kind, Len(kind) - 2)
        If p <> 0 Then kind = kind & "(" & BoundsText(p) & ")": more = True Else kind = kind & "()"
    ElseIf t = VT_RECORD Then
        p = TypeTable(MemLongLong(V + 16))
        If p <> 0 Then kind = DebugText(MemLongLong(p + 8)) Else kind = Declared
        more = (p <> 0)
    ElseIf t = VT_OBJECT Then
        kind = VarTypeText(V)
        If p = 0 Then
            text = "Nothing"
            kind = IIf(Declared = "" Or isVar, "Object", Declared)
        Else
            If Declared <> "" And Not isVar Then kind = Declared & "/" & kind
            more = (ClassOf(p) <> 0)
        End If
    Else
        VarCopy VarPtr(x), V
        text = PlainValue(x)
        kind = VarTypeText(VarPtr(x))
        If VarType(x) = vbEmpty Then kind = "Empty"
        If Declared <> "" And Not isVar Then kind = Declared
    End If
    If isVar Then kind = "Variant/" & kind
    Row = DebugField(Name) & vbTab & DebugField(text) & vbTab & DebugField(kind) & vbTab & IIf(more, "1", "0") & vbTab & DebugField(Path)
End Function

' A date between two "#", as the compiler reads it: month/day/year, or the other way round when the first is above 12.
' What else a literal may be (2000-12-26, 26 Dec 2000, a time) CDate reads.
Private Function DateWord(ByVal Word As String) As Date
    Dim part() As String, dayText As String, k As Long, m As Long, d As Long, y As Long
    Word = Trim$(Word)
    dayText = Word
    k = InStr(Word, " ")
    If k > 0 Then dayText = Left$(Word, k - 1)
    part = Split(Replace(dayText, "-", "/"), "/")
    If UBound(part) <> 2 Then DateWord = CDate(Word): Exit Function
    If Not (IsNumeric(part(0)) And IsNumeric(part(1)) And IsNumeric(part(2))) Or Len(part(0)) > 2 Then DateWord = CDate(Word): Exit Function
    m = CLng(part(0)): d = CLng(part(1)): y = CLng(part(2))
    If m > 12 And d <= 12 Then m = d: d = CLng(part(0))
    If Len(part(2)) <= 2 Then y = y + IIf(y < 50, 2000, 1900)
    DateWord = DateSerial(y, m, d)
    If m < 1 Or Month(DateWord) <> m Or Day(DateWord) <> d Then Syntax "the date #" & Word & "# does not exist"
    If k = 0 Then Exit Function
    dayText = UCase$(Trim$(Mid$(Word, k)))
    d = 0
    If Right$(dayText, 1) = "M" Then dayText = Left$(dayText, Len(dayText) - 1)
    If Right$(dayText, 1) = "A" Then d = 1
    If Right$(dayText, 1) = "P" Then d = 2
    If d > 0 Then dayText = Trim$(Left$(dayText, Len(dayText) - 1))
    If InStr(dayText, ":") = 0 Then dayText = dayText & ":00"
    DateWord = DateWord + TimeValue(dayText)
    If d = 1 And Val(dayText) = 12 Then DateWord = DateWord - 0.5
    If d = 2 And Val(dayText) < 12 Then DateWord = DateWord + 0.5
End Function

Private Function PlainValue(X As Variant) As String
    Select Case VarType(X)
    Case vbEmpty: PlainValue = "Empty"
    Case vbNull: PlainValue = "Null"
    Case vbString
        If Len(X) > 250 Then
            PlainValue = """" & Replace(Left$(X, 250), """", """""") & """..."
        Else
            PlainValue = """" & Replace(X, """", """""") & """"
        End If
    Case vbDate: PlainValue = "#" & CStr(X) & "#"
    Case Else: PlainValue = CStr(X)
    End Select
End Function

Private Function BoundsText(ByVal D As LongLong) As String
    Dim k As LongLong, lo As LongLong
    For k = 0 To MemLongLong(D + AD_DIMS) - 1
        If k > 0 Then BoundsText = BoundsText & ", "
        lo = MemLongLong(D + AD_BOUNDS + 16 * k + 8)
        BoundsText = BoundsText & CStr(lo) & " to " & CStr(lo + MemLongLong(D + AD_BOUNDS + 16 * k) - 1)
    Next
End Function

' The row of the variable with the record E.
Private Function RowOf(ByVal E As LongLong, ByVal Base As LongLong, ByVal Before As String) As String
    Dim p As Place, nm As String, x As Variant, r As Reader
    nm = DebugText(MemLongLong(E))
    On Error GoTo Failed
    Variable p, E, Base
    If p.Kind = PL_VALUE Then
        RowOf = Row(nm, VarPtr(p.Held), DebugText(MemLongLong(E + DV_TYPE)), Before & nm)
    ElseIf p.Fixed <> 0 And (p.Ref.Word And VT_ARRAY) = 0 Then
        ValueOf r, p, VarPtr(x)
        RowOf = Row(nm, VarPtr(x), DebugText(MemLongLong(E + DV_TYPE)), Before & nm)
    Else
        RowOf = Row(nm, VarPtr(p.Ref), DebugText(MemLongLong(E + DV_TYPE)), Before & nm)
    End If
    LetGo p
    Exit Function
Failed:
    RowOf = DebugField(nm) & vbTab & "<" & DebugField(Err.Description) & ">" & vbTab & DebugField(DebugText(MemLongLong(E + DV_TYPE))) & vbTab & "0" & vbTab & DebugField(Before & nm)
    LetGo p
End Function

' The program's Err goes to Where, unless it is put aside already; BackErr undoes it.
Private Function PutErr(ByVal Where As LongLong) As LongLong
    PutErr = DebugErr
    ErrSave Where
    If DebugErr = 0 Then DebugErr = Where
End Function

Private Sub BackErr(ByVal Where As LongLong, ByVal Was As LongLong)
    ErrRestore Where
    DebugErr = Was
End Sub

' ---------------------------------------------------------------- what the windows ask for

' The rows of a frame: Me or the module, then its variables.
Public Function EvalLocals(ByVal F As LongLong) As String
    Dim t As LongLong, k As LongLong, e As LongLong, b As Box, er As ErrBox, m As LongLong, was As LongLong
    EvalLocals = "rows"
    If F = 0 Then Exit Function
    was = PutErr(VarPtr(er))
    DebugQuiet = DebugQuiet + 1
    t = MemLongLong(F + 8)
    m = MemLongLong(t + DP_MODULE)
    If MemLongLong(F + DF_ME) <> 0 Then
        b.Word = VT_OBJECT: b.Value = MemLongLong(F + DF_ME)
        EvalLocals = EvalLocals & vbLf & Row("Me", VarPtr(b), DebugText(MemLongLong(m)), "Me")
    ElseIf MemLongLong(m + DM_VARCOUNT) > 0 Then
        EvalLocals = EvalLocals & vbLf & DebugText(MemLongLong(m)) & vbTab & vbTab & DebugText(MemLongLong(m)) & vbTab & "1" & vbTab & DebugText(MemLongLong(m))
    End If
    For k = 0 To MemLongLong(t + DP_VARCOUNT) - 1
        e = MemLongLong(t + DP_VARS) + DV_BYTES * k
#If EditBuild Then
        If (MemLongLong(e + DV_FLAGS) And DV_CONST) = 0 And MemInteger(MemLongLong(e)) <> 46 Then EvalLocals = EvalLocals & vbLf & RowOf(e, MemLongLong(DebugVars(F) + 8 * k), "")
#Else
        If (MemLongLong(e + DV_FLAGS) And DV_CONST) = 0 And MemInteger(MemLongLong(e)) <> 46 Then EvalLocals = EvalLocals & vbLf & RowOf(e, MemLongLong(F + DF_VARS + 8 * k), "")
#End If
    Next
    DebugQuiet = DebugQuiet - 1
    BackErr VarPtr(er), was
End Function

' The rows inside what Text means, from number From on. IsFree: no code runs for it.
Public Function EvalOpen(ByVal F As LongLong, ByVal Text As String, ByVal From As LongLong, ByVal IsFree As Boolean) As String
    Dim r As Reader, p As Place, e As ErrBox, v As LongLong, b As Box, t As Long, m As LongLong, k As LongLong, o As LongLong, x As Variant, base As LongLong, was As LongLong
    was = PutErr(VarPtr(e))
    DebugQuiet = DebugQuiet + 1
    On Error GoTo Failed
    Free = IsFree
    r.Text = Text: r.At = 1: r.Frame = F
    NextWord r
    EvalOpen = "rows"
    Chain r, p
    If p.Kind = PL_MODULE Then
        m = p.Table
        For k = From To MemLongLong(m + DM_VARCOUNT) - 1
            If (MemLongLong(MemLongLong(m + DM_VARS) + DV_BYTES * k + DV_FLAGS) And DV_CONST) = 0 Then EvalOpen = EvalOpen & vbLf & RowOf(MemLongLong(m + DM_VARS) + DV_BYTES * k, 0, Text & ".")
        Next
        GoTo Done
    End If
    If p.Kind >= PL_MEMBER Then CallIt p, LK_READ, 0, 0, VarPtr(x): Keep p, VarPtr(x)
    If p.Kind = PL_VALUE Then
        v = VarPtr(p.Held)
    ElseIf (p.Ref.Word And &H3FFF) = VT_RECORD Then
        v = VarPtr(p.Ref)
    Else
        v = VarView(VarPtr(p.Ref), VarPtr(b))
    End If
    t = MemInteger(v) And &H3FFF
    If t = VT_RECORD Then
        m = TypeTable(MemLongLong(v + 16))
        If m = 0 Then RaiseNumber 13
        For k = From To MemLongLong(m + 16) - 1
            EvalOpen = EvalOpen & vbLf & RowOf(MemLongLong(m + 24) + DV_BYTES * k, MemLongLong(v + 8), Text & ".")
        Next
    ElseIf t = VT_OBJECT Then
        o = MemLongLong(v + 8)
        If o = 0 Then RaiseNumber 91
        m = ClassOf(o)
        If m <> 0 Then
            base = MemLongLong(m + DM_VARS)
            For k = From To MemLongLong(m + DM_VARCOUNT) - 1
                If (MemLongLong(base + DV_BYTES * k + DV_FLAGS) And DV_CONST) = 0 Then EvalOpen = EvalOpen & vbLf & RowOf(base + DV_BYTES * k, o, Text & ".")
            Next
        End If
    ElseIf t >= VT_ARRAY Then
        EvalOpen = EvalOpen & Elements(p, MemLongLong(v + 8), Text, From, F)
    End If
Done:
    Free = False
    LetGo p
    DebugQuiet = DebugQuiet - 1
    BackErr VarPtr(e), was
    Exit Function
Failed:
    EvalOpen = "error" & vbTab & CStr(Err.Number) & vbTab & DebugField(Err.Description)
    Resume Done
End Function

' Rows of the elements of the array D, the last index fastest.
Private Function Elements(P As Place, ByVal D As LongLong, ByVal Text As String, ByVal From As LongLong, ByVal F As LongLong) As String
    Dim k As LongLong, j As LongLong, n As LongLong, dims As LongLong, i As LongLong, idx As String, all As LongLong, c As LongLong
    If D = 0 Then Exit Function
    dims = MemLongLong(D + AD_DIMS)
    all = ArrTotal(D)
    For k = From To all - 1
        If n >= MOST_ROWS Then Elements = Elements & vbLf & "..." & vbTab & CStr(all - k) & " more" & vbTab & vbTab & "2" & vbTab & CStr(k): Exit For
        i = k
        idx = ""
        For j = dims - 1 To 0 Step -1
            c = MemLongLong(D + AD_BOUNDS + 16 * j)
            idx = CStr(MemLongLong(D + AD_BOUNDS + 16 * j + 8) + i Mod c) & IIf(idx = "", "", ", ") & idx
            i = i \ c
        Next
        Elements = Elements & vbLf & ValueRow(F, Text & "(" & idx & ")", "(" & idx & ")")
        n = n + 1
    Next
End Function

' The row of the value that Text means; errors go to the caller.
Private Function ValueRow(ByVal F As LongLong, ByVal Text As String, ByVal Name As String) As String
    Dim r As Reader, p As Place, v As Variant, dt As String
    r.Text = Text: r.At = 1: r.Frame = F
    NextWord r
    If r.Kind = TK_NAME And InStr("|not|true|false|nothing|null|empty|", "|" & LCase$(r.Word) & "|") = 0 Then
        Chain r, p
        If r.Kind = TK_END And p.Kind = PL_VARIABLE And p.Fixed = 0 Then
            If p.Entry <> 0 Then dt = DebugText(MemLongLong(p.Entry + DV_TYPE))
            ValueRow = Row(Name, VarPtr(p.Ref), dt, Text)
            LetGo p
            Exit Function
        End If
        ValueOf r, p, VarPtr(v)
        If p.Entry <> 0 And r.Kind = TK_END Then dt = DebugText(MemLongLong(p.Entry + DV_TYPE))
        LetGo p
        Expr r, 0, VarPtr(v), True
    Else
        Expr r, 0, VarPtr(v)
    End If
    If r.Kind <> TK_END Then Syntax "expected the end of the expression"
    ValueRow = Row(Name, VarPtr(v), dt, Text)
End Function

' "row" and the row of a watch or of what the mouse points at, or "error", number, text. IsFree: no code runs for it.
Public Function EvalValue(ByVal F As LongLong, ByVal Text As String, ByVal IsFree As Boolean) As String
    Dim e As ErrBox, was As LongLong
    was = PutErr(VarPtr(e))
    DebugQuiet = DebugQuiet + 1
    On Error GoTo Failed
    Free = IsFree
    EvalValue = "row" & vbLf & ValueRow(F, Text, Text)
Done:
    Free = False
    DebugQuiet = DebugQuiet - 1
    BackErr VarPtr(e), was
    Exit Function
Failed:
    EvalValue = "error" & vbTab & CStr(Err.Number) & vbTab & DebugField(Err.Description)
    Resume Done
End Function

' The value of a watch that may break, as text; IsTrue when it counts as True. What cannot be worked out is "".
Public Function EvalWatch(ByVal F As LongLong, ByVal Text As String, ByRef IsTrue As Boolean) As String
    Dim r As Reader, v As Variant, e As ErrBox, was As LongLong
    IsTrue = False
    was = PutErr(VarPtr(e))
    DebugQuiet = DebugQuiet + 1
    On Error GoTo Failed
    r.Text = Text: r.At = 1: r.Frame = F
    NextWord r
    Expr r, 0, VarPtr(v)
    If IsObject(v) Then
        EvalWatch = "o" & CStr(MemLongLong(VarPtr(v) + 8))
        IsTrue = (MemLongLong(VarPtr(v) + 8) <> 0)
    ElseIf IsArray(v) Then
        EvalWatch = "a"
    Else
        EvalWatch = PlainValue(v)
        If IsNumeric(v) Or VarType(v) = vbBoolean Then IsTrue = CBool(v)
    End If
Done:
    DebugQuiet = DebugQuiet - 1
    BackErr VarPtr(e), was
    Exit Function
Failed:
    Resume Done
End Function

' ---------------------------------------------------------------- the functions of the language

Private Function IsFunction(ByVal Low As String) As Boolean
    IsFunction = InStr("|len|lenb|left|right|mid|ltrim|rtrim|trim|space|string|strreverse|chr|chrw|asc|ascw|instr|instrrev|replace|strcomp|format|ucase|lcase|" & _
        "cbool|cbyte|cint|clng|clnglng|csng|ccur|cdec|cdbl|cdate|cstr|cvar|error|fix|int|val|str|hex|oct|abs|sgn|sqr|exp|log|sin|cos|tan|atn|rnd|round|" & _
        "now|date|time|timer|dateserial|timeserial|datevalue|timevalue|year|month|day|hour|minute|second|weekday|dateadd|datediff|datepart|" & _
        "varptr|strptr|objptr|vartype|typename|isempty|isnull|isnumeric|isdate|isobject|iserror|isarray|lbound|ubound|iif|join|split|array|rgb|qbcolor|err|erl|environ|command|" & _
        "vbcr|vblf|vbcrlf|vbtab|vbnullstring|vbnullchar|", "|" & Low & "|") > 0
End Function

' How many arguments the function needs. (Not in BuiltIn: what is called there is the program's copy of a function of the library, if it has one:
' CodeGen.FromProgram.)
Private Function Needed(ByVal Low As String) As Long
    Needed = 1
    If InStr("|now|date|time|timer|rnd|err|erl|command|vbcr|vblf|vbcrlf|vbtab|vbnullstring|vbnullchar|", "|" & Low & "|") > 0 Then Needed = 0
    If InStr("|left|right|mid|string|instr|instrrev|strcomp|datepart|", "|" & Low & "|") > 0 Then Needed = 2
    If InStr("|replace|dateserial|timeserial|dateadd|datediff|iif|rgb|", "|" & Low & "|") > 0 Then Needed = 3
End Function

Private Sub BuiltIn(ByVal Low As String, ByVal Args As LongLong, ByVal N As Long, ByVal Out As LongLong)
    Dim a(0 To 3) As Variant, r As Variant, k As Long, list() As Variant
    If Low = "array" Then
        If N = 0 Then r = Array(): VarMove Out, VarPtr(r): Exit Sub
        ReDim list(0 To N - 1)
        For k = 0 To N - 1
            VarCopy VarPtr(list(k)), Args + 24 * k
        Next
        r = list
        VarMove Out, VarPtr(r)
        Exit Sub
    End If
    If N > 4 Then RaiseNumber 450
    For k = 0 To N - 1
        VarCopy VarPtr(a(k)), Args + 24 * k
    Next
    If N < Needed(Low) Then RaiseNumber 450
    Select Case Low
    Case "len": If IsNull(a(0)) Then r = Null Else r = Len(CStr(a(0)))
    Case "lenb": r = LenB(CStr(a(0)))
    Case "left": r = Left$(a(0), a(1))
    Case "right": r = Right$(a(0), a(1))
    Case "mid": If N > 2 Then r = Mid$(a(0), a(1), a(2)) Else r = Mid$(a(0), a(1))
    Case "ltrim": r = LTrim$(a(0))
    Case "rtrim": r = RTrim$(a(0))
    Case "trim": r = Trim$(a(0))
    Case "space": r = Space$(a(0))
    Case "string": If VarType(a(1)) = vbString Then r = String$(a(0), a(1)) Else r = String$(a(0), Chr$(a(1)))
    Case "strreverse": r = StrReverse(a(0))
    Case "chr": r = Chr$(a(0))
    Case "chrw": r = ChrW$(a(0))
    Case "asc": r = Asc(a(0))
    Case "ascw": r = AscW(a(0))
    Case "instr"
        If N = 2 Then
            r = InStr(CStr(a(0)), CStr(a(1)))
        ElseIf N = 3 Then
            r = InStr(CLng(a(0)), CStr(a(1)), CStr(a(2)))
        Else
            r = InStr(CLng(a(0)), CStr(a(1)), CStr(a(2)), CLng(a(3)))
        End If
    Case "instrrev": r = InStrRev(a(0), a(1))
    Case "replace": r = Replace(a(0), a(1), a(2))
    Case "strcomp": If N > 2 Then r = StrComp(a(0), a(1), a(2)) Else r = StrComp(a(0), a(1))
    Case "format": If N > 1 Then r = Format$(a(0), a(1)) Else r = Format$(a(0))
    Case "ucase": r = UCase$(a(0))
    Case "lcase": r = LCase$(a(0))
    Case "cbool": r = CBool(a(0))
    Case "cbyte": r = CByte(a(0))
    Case "cint": r = CInt(a(0))
    Case "clng": r = CLng(a(0))
    Case "clnglng": r = CLngLng(a(0))
    Case "csng": r = CSng(a(0))
    Case "ccur": r = CCur(a(0))
    Case "cdec": r = CDec(a(0))
    Case "cdbl": r = CDbl(a(0))
    Case "cdate": r = CDate(a(0))
    Case "cstr": r = CStr(a(0))
    Case "cvar": VarMove VarPtr(r), VarPtr(a(0))
    Case "error": r = Error$(a(0))
    Case "fix": r = Fix(a(0))
    Case "int": r = Int(a(0))
    Case "val": r = Val(a(0))
    Case "str": r = Str$(a(0))
    Case "hex": r = Hex$(a(0))
    Case "oct": r = Oct$(a(0))
    Case "abs": r = Abs(a(0))
    Case "sgn": r = Sgn(a(0))
    Case "sqr": r = Sqr(a(0))
    Case "exp": r = Exp(a(0))
    Case "log": r = Log(a(0))
    Case "sin": r = Sin(a(0))
    Case "cos": r = Cos(a(0))
    Case "tan": r = Tan(a(0))
    Case "atn": r = Atn(a(0))
    Case "rnd": If N > 0 Then r = Rnd(a(0)) Else r = Rnd
    Case "round": If N > 1 Then r = Round(a(0), a(1)) Else r = Round(a(0))
    Case "now": r = Now
    Case "date": r = Date
    Case "time": r = Time
    Case "timer": r = Timer
    Case "dateserial": r = DateSerial(a(0), a(1), a(2))
    Case "timeserial": r = TimeSerial(a(0), a(1), a(2))
    Case "datevalue": r = DateValue(a(0))
    Case "timevalue": r = TimeValue(a(0))
    Case "year": r = Year(a(0))
    Case "month": r = Month(a(0))
    Case "day": r = Day(a(0))
    Case "hour": r = Hour(a(0))
    Case "minute": r = Minute(a(0))
    Case "second": r = Second(a(0))
    Case "weekday": r = Weekday(a(0))
    Case "dateadd": r = DateAdd(a(0), a(1), a(2))
    Case "datediff": r = DateDiff(a(0), a(1), a(2))
    Case "datepart": r = DatePart(a(0), a(1))
    Case "vartype": r = VarType(a(0))
    Case "typename": r = VarTypeText(VarPtr(a(0)))
    Case "isempty": r = IsEmpty(a(0))
    Case "isnull": r = IsNull(a(0))
    Case "isnumeric": r = IsNumeric(a(0))
    Case "isdate": r = IsDate(a(0))
    Case "isobject": r = IsObject(a(0))
    Case "iserror": r = IsError(a(0))
    Case "isarray": r = IsArray(a(0))
    Case "lbound": If N > 1 Then r = LBound(a(0), a(1)) Else r = LBound(a(0))
    Case "ubound": If N > 1 Then r = UBound(a(0), a(1)) Else r = UBound(a(0))
    Case "iif": If CBool(a(0)) Then VarMove VarPtr(r), VarPtr(a(1)) Else VarMove VarPtr(r), VarPtr(a(2))
    Case "join": If N > 1 Then r = Join(a(0), a(1)) Else r = Join(a(0))
    Case "split": If N > 1 Then r = Split(a(0), a(1)) Else r = Split(a(0))
    Case "rgb": r = RGB(a(0), a(1), a(2))
    Case "qbcolor": r = QBColor(a(0))
    Case "erl": r = MemLong(DebugErr + TB_ERL)
    Case "environ": r = Environ$(a(0))
    Case "command": r = Command$
    Case "vbcr": r = vbCr
    Case "vblf": r = vbLf
    Case "vbcrlf": r = vbCrLf
    Case "vbtab": r = vbTab
    Case "vbnullstring": r = ""
    Case "vbnullchar": r = vbNullChar
    End Select
    VarMove Out, VarPtr(r)
End Sub
