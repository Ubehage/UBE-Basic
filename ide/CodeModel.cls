VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CodeModel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the names in the text mean: asks the last Compilation that the checks gave (ide/DESIGN.md "One program"), and looks itself for the variables
' of the procedure, which may be newer.
Option Explicit

Public Names As NameBook                 ' how the known names are written
Public Shared1 As NameBook               ' of what other modules see, and members: for names after a dot
Private mFresh As NameBook               ' declarations that got other capitals since the last check began
Private c As Compilation
Private mLibrary As NameBook             ' those of the standard library
Private mLibraryAt As String             ' and the file of its first module: a project may name a library of its own

Private mText As TextBuffer              ' where the cursor is
Private mAt As Long
Private mM As Long                       ' its module in the Compilation, -1: not there yet
Private mLocal() As String, mLocalType() As String, mLocalArray() As Boolean, mLocalLine() As Long, mLocals As Long
Private mOwn As Long                     ' how many of them are the procedure's
Private mFor As String, mPath As String, mForM As Long    ' the module that was looked for last
Private mNotLocal As Boolean             ' a name that a parameter and a function have means the function here
Private mFunction As String             ' and this one (in lower case), a variable's and a function's, means the function
Private mFunctionMark As String         ' whose name has this mark there (STD_MARK, PROC_MARK)

' what Look found
Private mKind As Long                    ' of the found: 0 nothing, 1 a value of type mTy, 2 module mWhich, 3 Enum mWhich, 4 a class as a type
Private mTy As Long
Private mWhich As Long
Private mNode As Long, mNodeM As Long    ' its declaration, -1 module: none
Private mIsProc As Boolean

' the list being made
Private mItems() As String, mKinds() As Long, mCount As Long

Private Sub Class_Initialize()
    Set Names = New NameBook
    Set mLibrary = New NameBook
    Set Shared1 = New NameBook
    Set mFresh = New NameBook
    mM = -1
End Sub

Public Property Get Ready() As Boolean
    Ready = Not c Is Nothing
End Property

Public Property Set Compiled(ByVal NewOne As Compilation)
    Dim i As Long, k As Long, first As Boolean, b As NameBook, n As Long, m As SourceModule
    Set c = NewOne
    For i = 0 To c.ModuleCount - 1
        If c.Module(i).IsLibrary Then
            first = (c.Module(i).FileName <> mLibraryAt)
            If first Then mLibraryAt = c.Module(i).FileName: Set mLibrary = New NameBook
            Exit For
        End If
    Next
    mFor = ""
    Set Names = New NameBook
    Set Names.Under = mLibrary
    Set Shared1 = New NameBook
    Set Shared1.Under = mLibrary
    For i = 0 To c.ModuleCount - 1
        Set m = c.Module(i)
        If m.IsLibrary Then Set b = mLibrary Else Set b = Names
        If (Not m.IsLibrary Or first) And c.Visible(i, 0) And InStr(m.ModuleName, "@") = 0 Then
            If Not (m.IsLibrary And Not m.IsClass) Then b.Add m.ModuleName
            If Not m.IsLibrary Then Shared1.Add m.ModuleName
            If m.IsClass Then
                For k = 0 To c.ClassSlotCount(i) - 1
                    If Not c.SlotFriend(i, k) Then
                        AddName b, c.SlotName(i, k)
                        ' (what comes from the class that it extends is written there)
                        If Not m.IsLibrary Then If Not mLibrary.Has(c.SlotName(i, k)) Then AddName Shared1, c.SlotName(i, k)
                    End If
                Next
                For k = 0 To c.EventCount(i) - 1
                    If Not c.EventHidden(i, k) Then AddName b, c.Module(c.EventModule(i, k)).Text(c.EventNode(i, k))
                Next
            End If
        End If
    Next
    For i = 0 To c.VarCount - 1
        Set m = c.Module(c.VarModule(i))
        n = c.VarNode(i)
        If m.IsLibrary Then
            If first And c.Visible(c.VarModule(i), 0) And (Not m.IsClass Or (m.Flags(n) And DF_ENUM) <> 0) And (m.Flags(n) And DF_PUBLIC) <> 0 Then AddName mLibrary, m.Text(n)
        Else
            AddName Names, m.Text(n)
            If (m.Flags(n) And (DF_PUBLIC Or DF_ENUM Or DF_CONTROL)) <> 0 Then AddName Shared1, m.Text(n)
        End If
    Next
    For i = 0 To c.ProcCount - 1
        Set m = c.Module(c.ProcModule(i))
        If m.IsLibrary Then
            If first And c.Visible(c.ProcModule(i), 0) And c.ProcPublic(i) And Not m.IsClass Then AddName mLibrary, m.Text(c.ProcNode(i))
        Else
            AddName Names, m.Text(c.ProcNode(i))
            If c.ProcPublic(i) Or (m.Flags(c.ProcNode(i)) And PF_FRIEND) <> 0 Then AddName Shared1, m.Text(c.ProcNode(i))
        End If
    Next
    For i = 0 To c.UdtCount - 1
        If Not c.Module(c.UdtModule(i)).IsLibrary Then
            AddName Names, c.UdtName(i)
            For k = 0 To c.UdtMemberCount(i) - 1
                AddName Shared1, c.Module(c.UdtModule(i)).Text(c.UdtMemberNode(i, k))
            Next
        End If
    Next
    For i = 0 To c.EnumCount - 1
        If Not c.Module(c.EnumModule(i)).IsLibrary Then
            AddName Names, c.Module(c.EnumModule(i)).Text(c.EnumNode(i))
            AddName Shared1, c.Module(c.EnumModule(i)).Text(c.EnumNode(i))
        End If
    Next
    For i = 1 To mFresh.Count
        If Names.Has(mFresh.Item(i)) Then Names.Add mFresh.Item(i)
        If Shared1.Has(mFresh.Item(i)) Then Shared1.Add mFresh.Item(i)
    Next
End Property

' The project was closed: only the names of the library stay.
Public Sub Forget()
    Set c = Nothing
    Set mText = Nothing
    mM = -1: mFor = ""
    Set Names = New NameBook: Set Names.Under = mLibrary
    Set Shared1 = New NameBook: Set Shared1.Under = mLibrary
    Set mFresh = New NameBook
End Sub

' A check begins, with the texts as they are now.
Public Sub CheckBegins()
    Set mFresh = New NameBook
End Sub

' A declaration outside the procedures says how its name is written: that holds until the next check has seen it.
Public Sub Declares(ByRef S As SaidName)
    If S.Seen = IN_PROC Then Exit Sub
    mFresh.Add S.Name
    If Not S.IsMember Then Names.Add S.Name
    If S.IsMember Or S.Seen = IN_PROJECT Then Shared1.Add S.Name
End Sub

Public Property Get LibraryNames() As NameBook
    Set LibraryNames = mLibrary
End Property

Private Sub AddName(ByVal Book As NameBook, ByVal Name As String)
    If Name <> "" Then If IsNameStart(AscW(Name)) Then Book.Add Name
End Sub

' ---------------------------------------------------------------- where the cursor is

' OtherProc: only the procedure is another one since the last Stand.
Public Sub Stand(ByVal Doc As ModuleDoc, ByVal Line As Long, Optional ByVal OtherProc As Boolean)
    Dim k As Long, a As Long, f As String, own As String, n As Long, nm() As String, ty() As String, arr() As Boolean, at() As Long
    If OtherProc And mLocals > mOwn Then
        n = mLocals - mOwn
        ReDim nm(0 To n - 1): ReDim ty(0 To n - 1): ReDim arr(0 To n - 1): ReDim at(0 To n - 1)
        For k = 0 To n - 1
            nm(k) = mLocal(mOwn + k): ty(k) = mLocalType(mOwn + k): arr(k) = mLocalArray(mOwn + k): at(k) = mLocalLine(mOwn + k)
        Next
    End If
    Set mText = Doc.Buffer
    mAt = Line
    mNotLocal = False
    mPath = FullPath("", Doc.PlaceForCompiler)
    f = FileKey(mPath)
    ' (a copy of procedures of the library is compiled as a part of the library's module)
    If Doc.CopyOf <> "" And Not Doc.Project Is Nothing Then own = FileKey(FullPath("", OriginalOf(Doc))) Else own = f
    If f <> mFor Then
        mFor = f
        mForM = -1
        If Not c Is Nothing Then
            For k = 0 To c.ModuleCount - 1
                If c.Module(k).ComKind = 0 And InStr(c.Module(k).ModuleName, "@") = 0 Then If FileKey(FullPath("", c.Module(k).FileName)) = own Then mForM = k: Exit For
            Next
        End If
    End If
    mM = mForM
    mLocals = 0
    ReDim mLocal(0 To 31): ReDim mLocalType(0 To 31): ReDim mLocalArray(0 To 31): ReDim mLocalLine(0 To 31)
    ' the procedure's own: its first line, then the declarations up to the cursor and after it
    a = ProcTop(mText, Line)
    If a >= 0 Then
        TakeDeclared FullLine(a), True, a
        For k = a + 1 To mText.Count - 1
            If IsProcEnd(mText.Item(k)) Then Exit For
            TakeDeclared mText.Item(k), False, k
        Next
    End If
    mOwn = mLocals
    If OtherProc Then
        For k = 0 To n - 1
            TakeLocal nm(k), ty(k), arr(k), at(k)
        Next
        Exit Sub
    End If
    ' the module's
    For k = 0 To mText.Count - 1
        If ProcStart(mText.Item(k)) <> "" Then Exit For
        TakeDeclared mText.Item(k), False, k
    Next
End Sub

' A line with those it goes on in.
Private Function FullLine(ByVal L As Long) As String
    FullLine = mText.Item(L)
    Do While GoesOn(FullLine) And L < mText.Count - 1
        L = L + 1
        FullLine = Left$(FullLine, Len(FullLine) - 1) & Trim$(mText.Item(L))
    Loop
End Function

' The first line of the procedure that Line is in, or -1.
Public Function ProcTop(ByVal Buffer As TextBuffer, ByVal Line As Long) As Long
    Dim k As Long
    For k = Line To 0 Step -1
        If k < Line Then If IsProcEnd(Buffer.Item(k)) Then Exit For
        If ProcStart(Buffer.Item(k)) <> "" Then ProcTop = k: Exit Function
    Next
    ProcTop = -1
End Function

Private Sub TakeDeclared(ByVal Text As String, ByVal IsHeader As Boolean, ByVal Line As Long)
    Dim p() As Piece, n As Long, k As Long, low As String, depth As Long, name As String, ty As String, isArr As Boolean, nowType As Boolean, s As String, base As Long
    low = LCase$(LTrim$(Text))
    If Not IsHeader Then
        If Not (low Like "dim *" Or low Like "static *" Or low Like "private *" Or low Like "public *" Or low Like "const *" Or low Like "global *") Then Exit Sub
        If InStr(low, "declare ") > 0 Or InStr(low, "type ") > 0 And Not (low Like "* as *") Or InStr(low, " enum ") > 0 Or InStr(low, " event ") > 0 Then Exit Sub
    End If
    n = Pieces(Text, p)
    If IsHeader Then
        Do While k < n
            If Mid$(Text, p(k).At, p(k).Size) = "(" Then base = 1: k = k + 1: Exit Do
            k = k + 1
        Loop
        depth = 1
    End If
    For k = k To n - 1
        s = Mid$(Text, p(k).At, p(k).Size)
        low = LCase$(s)
        If p(k).Kind = PC_COMMENT Or s = ":" Then Exit For
        If s = "(" Then
            depth = depth + 1
            If name <> "" And Not nowType Then isArr = True
        ElseIf s = ")" Then
            depth = depth - 1
            If depth < base Then Exit For
        ElseIf depth = base Then
            If s = "," Then
                TakeLocal name, ty, isArr, Line
                name = "": ty = "": isArr = False: nowType = False
            ElseIf s = "=" Then
                nowType = False
                If ty = "" Then ty = "?"
            ElseIf low = "as" Then
                nowType = True
            ElseIf nowType Then
                If low <> "new" And s <> "*" And p(k).Kind <> PC_NUMBER Then ty = ty & s
            ElseIf name = "" And p(k).Kind = PC_NAME Then
                name = s
            End If
        End If
    Next
    TakeLocal name, ty, isArr, Line
End Sub

Private Sub TakeLocal(ByVal Name As String, ByVal TypeText As String, ByVal HasBrackets As Boolean, ByVal Line As Long)
    If Name = "" Then Exit Sub
    If mLocals > UBound(mLocal) Then ReDim Preserve mLocal(0 To 2 * mLocals): ReDim Preserve mLocalType(0 To 2 * mLocals): ReDim Preserve mLocalArray(0 To 2 * mLocals): ReDim Preserve mLocalLine(0 To 2 * mLocals)
    If Len(Name) > 1 And InStr("%&!#@$", Right$(Name, 1)) > 0 Then
        TypeText = Choose(InStr("%&!#@$", Right$(Name, 1)), "Integer", "Long", "Single", "Double", "Currency", "String")
        Name = Left$(Name, Len(Name) - 1)
    End If
    mLocal(mLocals) = Name: mLocalType(mLocals) = TypeText: mLocalArray(mLocals) = HasBrackets: mLocalLine(mLocals) = Line
    mLocals = mLocals + 1
End Sub

' How a name is written: the declarations near the cursor first.
Public Function Spelled(ByVal Name As String) As String
    Dim k As Long
    For k = 0 To mLocals - 1
        If LCase$(mLocal(k)) = LCase$(Name) Then Spelled = mLocal(k): Exit Function
    Next
    Spelled = Names.Proper(Name)
End Function

' The names near the cursor, for TidyLine: those of the procedure and the module over all others.
Public Function NearNames() As NameBook
    Dim k As Long
    Set NearNames = New NameBook
    Set NearNames.Under = Names
    Set NearNames.Members = Shared1
    For k = mLocals - 1 To 0 Step -1
        NearNames.Add mLocal(k)
    Next
End Function

' How the member that ends the chain is written where it is declared, "" when that is not known.
Public Function MemberSpelled(ByVal Chain As String) As String
    If Not Look(Chain) Then Exit Function
    If mNodeM < 0 Then Exit Function
    MemberSpelled = c.Module(mNodeM).Text(mNode)
    If mFresh.Has(MemberSpelled) And Not c.Module(mNodeM).IsLibrary Then MemberSpelled = mFresh.Proper(MemberSpelled)
End Function

' The name of a procedure as VB6 writes that of a handler: the object, _ and the event (or the member of an interface) as they are declared.
' "": it is none. Header: its first line, for the names of the parameters.
Public Function HandlerSpelled(ByVal Name As String, ByRef Header As String) As String
    Dim p As Long, o As String, e As String, a() As String, k() As Long, n As Long, i As Long, m As SourceModule, cm As Long
    Header = ""
    If mM < 0 Or c Is Nothing Then Exit Function
    Set m = c.Module(mM)
    If Not m.IsClass Then Exit Function
    p = InStr(Name, "_")
    Do While p > 0
        o = Left$(Name, p - 1): e = LCase$(Mid$(Name, p + 1))
        n = EventNames(o, a, k)
        For i = 0 To n - 1
            If LCase$(a(i)) = e Then
                If LCase$(o) = LCase$(SelfName()) Then o = SelfName() Else o = ObjectSpelled(o)
                HandlerSpelled = o & "_" & mFresh.Proper(a(i))
                Header = EventHeader(o, a(i))
                Exit Function
            End If
        Next
        cm = -1
        For i = 1 To m.NodeCount - 1
            If m.Kind(i) = ND_IMPLEMENTS And m.Flags(i) = 0 Then If LCase$(m.Text(i)) = LCase$(o) Then cm = m.TypeId(i) - TY_CLASS: Exit For
        Next
        If cm >= 0 And cm < c.ModuleCount Then
            For i = 0 To c.ClassSlotCount(cm) - 1
                If LCase$(c.SlotName(cm, i)) = e Then HandlerSpelled = c.Module(cm).ModuleName & "_" & mFresh.Proper(c.SlotName(cm, i)): Exit Function
            Next
        End If
        p = InStr(p + 1, Name, "_")
    Loop
End Function

' A control, or a variable with events.
Private Function ObjectSpelled(ByVal Name As String) As String
    Dim k As Long, f As Long
    ObjectSpelled = Name
    For k = mOwn To mLocals - 1
        If LCase$(mLocal(k)) = LCase$(Name) Then ObjectSpelled = mLocal(k): Exit Function
    Next
    f = c.FindFieldIn(mM, Name)
    If f >= 0 Then ObjectSpelled = mFresh.Proper(c.Module(mM).Text(c.FieldNode(mM, f)))
End Function

' ---------------------------------------------------------------- what a chain of names means

Private Sub Nothing1()
    mKind = 0: mTy = TY_NONE: mNodeM = -1: mIsProc = False
End Sub

Private Sub AType(ByVal Ty As Long)
    If Ty = TY_NONE Then mKind = 0 Else mKind = 1
    mTy = Ty
End Sub

' A type by its name.
Private Function TypeNamed(ByVal Name As String) As Long
    Dim k As Long, amb As Boolean
    k = InStrRev(Name, ".")
    If k > 0 Then Name = Mid$(Name, k + 1)
    Select Case LCase$(Name)
    Case "": TypeNamed = TY_VARIANT
    Case "?": TypeNamed = TY_NONE
    Case "boolean": TypeNamed = TY_BOOLEAN
    Case "byte": TypeNamed = TY_BYTE
    Case "integer": TypeNamed = TY_INTEGER
    Case "long": TypeNamed = TY_LONG
    Case "longlong", "longptr": TypeNamed = TY_LONGLONG
    Case "string": TypeNamed = TY_STRING
    Case "double": TypeNamed = TY_DOUBLE
    Case "single": TypeNamed = TY_SINGLE
    Case "currency": TypeNamed = TY_CURRENCY
    Case "variant": TypeNamed = TY_VARIANT
    Case "date": TypeNamed = TY_DATE
    Case "long128": TypeNamed = TY_LONG128
    Case Else
        If c Is Nothing Then Exit Function
        k = c.FindUdt(Name, FromM, amb)
        If k >= 0 Then TypeNamed = TY_UDT + k: Exit Function
        k = c.FindClass(Name, FromM)
        If k >= 0 Then TypeNamed = TY_CLASS + k: Exit Function
        k = c.FindEnum(Name, FromM, amb)
        If k >= 0 Then TypeNamed = TY_LONG
    End Select
End Function

Private Function FromM() As Long
    If mM >= 0 Then FromM = mM
End Function

' Looks for the chain that ends the Text (as ChainTo gives it): True when it was found, in mKind and the rest.
Private Function Look(ByVal Chain As String) As Boolean
    Dim p() As Piece, n As Long, k As Long, s As String, depth As Long, isFirst As Boolean, called As Boolean, w As String
    Nothing1
    If c Is Nothing Or Chain = "" Then Exit Function
    If Left$(Chain, 1) = "." Or Left$(Chain, 1) = "!" Then
        w = WithText()
        If w = "" Then Exit Function
        Chain = w & Chain
    End If
    n = Pieces(Chain, p)
    isFirst = True
    Do While k < n
        s = Mid$(Chain, p(k).At, p(k).Size)
        If s = "." Or s = "!" Then
            k = k + 1
        ElseIf s = "(" Then
            depth = 1
            Do While depth > 0 And k < n - 1
                k = k + 1
                s = Mid$(Chain, p(k).At, p(k).Size)
                If s = "(" Then depth = depth + 1 Else If s = ")" Then depth = depth - 1
            Loop
            k = k + 1
            Index
        Else
            If InStr("%&!#@$", Right$(s, 1)) > 0 And Len(s) > 1 Then s = Left$(s, Len(s) - 1)
            If Left$(s, 1) = "[" Then s = Replace(Replace(s, "[", ""), "]", "")
            If isFirst And k + 2 < n Then
                If IsQualifier(s) And Mid$(Chain, p(k + 1).At, 1) = "." Then
                    ' (VBA.Left is the library's Left, whatever has the name here)
                    s = Mid$(Chain, p(k + 2).At, p(k + 2).Size)
                    If Len(s) > 1 And InStr("%&!#@$", Right$(s, 1)) > 0 Then s = Left$(s, Len(s) - 1)
                    k = k + 2
                    mNotLocal = True
                    FirstName STD_MARK & s
                End If
            End If
            If isFirst Then
                If mKind = 0 Then FirstName s
            Else
                Member s
            End If
            isFirst = False
            If mKind = 0 Then Exit Function
            k = k + 1
        End If
    Loop
    Look = mKind <> 0
End Function

' UBECore, VBA ... or the project: such a name before a dot only says where the next one is (Compilation.DropQualifiers).
Private Function IsQualifier(ByVal Name As String) As Boolean
    Dim k As Long, amb As Boolean
    IsQualifier = InStr("|ubecore|vba|vb|vbrun|stdole|sysinfolib|" & LCase$(c.ProjectName) & "|", "|" & LCase$(Name) & "|") > 0
    If Not IsQualifier Then Exit Function
    For k = 0 To mLocals - 1
        If LCase$(mLocal(k)) = LCase$(Name) Then IsQualifier = False
    Next
    If c.FindVar(Name, FromM, amb) >= 0 Then If Not c.Module(c.VarModule(c.FindVar(Name, FromM, amb))).IsLibrary Then IsQualifier = False
End Function

' The expression of the With around the cursor.
Private Function WithText() As String
    Dim k As Long, depth As Long, s As String
    For k = mAt - 1 To 0 Step -1
        s = StartWords(mText.Item(k), 2)
        If s = "end with" Then
            depth = depth + 1
        ElseIf Left$(s & " ", 5) = "with " Then
            If depth = 0 Then
                s = LTrim$(mText.Item(k))
                s = Trim$(Mid$(s, 6))
                If InStr(s, " '") > 0 Then s = Trim$(Left$(s, InStr(s, " '") - 1))
                If Left$(LCase$(s), 4) = "new " Then s = Mid$(s, 5)
                WithText = s
                Exit Function
            End If
            depth = depth - 1
        ElseIf ProcStart(mText.Item(k)) <> "" Then
            Exit Function
        End If
    Next
End Function

' (...) after what was found: an element, or the arguments of a call.
Private Sub Index()
    Dim j As Long, d As String
    If mKind <> 1 Then Exit Sub
    If mTy < 0 Then mTy = c.ElemType(mTy): Exit Sub
    If mIsProc Then mIsProc = False: Exit Sub
    If c.IsClassType(mTy) Then
        d = c.ClassDefault(mTy - TY_CLASS)
        If d <> "" Then Member d: mIsProc = False
    End If
End Sub

Private Sub FirstName(ByVal Name As String)
    Dim k As Long, low As String, amb As Boolean
    low = LCase$(Name)
    If low = mFunction And low <> "" Then Name = mFunctionMark & Name: low = LCase$(Name)
    If low = "me" Then
        If mM >= 0 Then mKind = 1: mTy = TY_CLASS + mM
        Exit Sub
    End If
    For k = IIf(mNotLocal, mOwn, 0) To mLocals - 1
        If LCase$(mLocal(k)) = low And mLocalType(k) <> "?" Then
            AType TypeNamed(mLocalType(k))
            If mLocalArray(k) And mTy <> TY_NONE Then mTy = c.ArrayOf(mTy)
            Exit Sub
        End If
    Next
    If mM >= 0 Then
        If c.Module(mM).IsClass Then
            Member1 mM, Name
            If mKind <> 0 Then Exit Sub
        End If
    End If
    k = c.FindVar(Name, FromM, amb)
    If k >= 0 Then
        mNodeM = c.VarModule(k): mNode = c.VarNode(k)
        AType c.Module(mNodeM).TypeId(mNode)
        If mKind = 0 Then mKind = 1: mTy = TY_VARIANT
        Exit Sub
    End If
    k = c.FindProc(Name, FromM, amb)
    If k >= 0 Then FoundProc c.ProcModule(k), c.ProcNode(k): Exit Sub
    k = c.FindClass(Name, FromM)
    If k >= 0 Then mKind = IIf(c.Module(k).Predeclared, 1, 4): mTy = TY_CLASS + k: Exit Sub
    k = c.FindEnum(Name, FromM, amb)
    If k >= 0 Then mKind = 3: mWhich = k: Exit Sub
    k = c.FindModule(Name, FromM)
    If k >= 0 Then If c.Visible(k, FromM) Then mKind = 2: mWhich = k
End Sub

Private Sub FoundProc(ByVal Cm As Long, ByVal Node As Long)
    mNodeM = Cm: mNode = Node: mIsProc = True
    mKind = 1
    mTy = c.Module(Cm).TypeId(Node)
End Sub

Private Sub Member(ByVal Name As String)
    Dim k As Long, id As Long, n As Long
    id = mWhich
    Select Case mKind
    Case 1
        If c.IsClassType(mTy) Then
            Member1 mTy - TY_CLASS, Name
        ElseIf c.IsUdtType(mTy) Then
            id = mTy - TY_UDT
            k = c.FindUdtMember(id, Name)
            Nothing1
            If k >= 0 Then mNodeM = c.UdtModule(id): mNode = c.UdtMemberNode(id, k): AType c.Module(mNodeM).TypeId(mNode)
        Else
            Nothing1
        End If
    Case 2
        Nothing1
        k = c.FindProcQualified(id, Name, FromM)
        If k >= 0 Then FoundProc c.ProcModule(k), c.ProcNode(k): Exit Sub
        k = c.FindVarQualified(id, Name, FromM)
        If k >= 0 Then mNodeM = c.VarModule(k): mNode = c.VarNode(k): AType c.Module(mNodeM).TypeId(mNode)
    Case 3
        Nothing1
        k = c.Module(c.EnumModule(id)).A(c.EnumNode(id))
        Do While k <> 0
            If LCase$(c.Module(c.EnumModule(id)).Text(k)) = LCase$(Name) Then mNodeM = c.EnumModule(id): mNode = k: AType TY_LONG: Exit Do
            k = c.Module(c.EnumModule(id)).NextNode(k)
        Loop
    Case Else
        Nothing1
    End Select
End Sub

' Member Name of class Cm.
Private Sub Member1(ByVal Cm As Long, ByVal Name As String)
    Dim j As Long, k As Long, p As Long, f As Long
    Nothing1
    For k = 1 To 4
        j = c.FindSlot(Cm, Name, Choose(k, PK_GET, PK_PLAIN, PK_LET, PK_SET))
        If j >= 0 Then If Not c.SlotFriend(Cm, j) Or Not c.Module(Cm).IsLibrary Then Exit For
        j = -1
    Next
    If j >= 0 Then
        p = c.SlotProc(Cm, j)
        If p >= 0 Then
            FoundProc c.ProcModule(p), c.ProcNode(p)
        Else
            f = c.SlotField(Cm, j)
            If f >= 0 Then FoundField Cm, f
        End If
        Exit Sub
    End If
    If Cm <> mM Then Exit Sub
    f = c.FindFieldIn(Cm, Name)
    If f >= 0 Then FoundField Cm, f: Exit Sub
    For k = 1 To 4
        p = c.FindProcKind(Name, Cm, Choose(k, PK_GET, PK_PLAIN, PK_LET, PK_SET))
        If p >= 0 Then FoundProc Cm, c.ProcNode(p): Exit Sub
    Next
End Sub

Private Sub FoundField(ByVal Cm As Long, ByVal Field As Long)
    mNodeM = Cm: mNode = c.FieldNode(Cm, Field)
    AType c.Module(Cm).TypeId(mNode)
End Sub

' ---------------------------------------------------------------- lists

Private Sub Add(ByVal Text As String, ByVal Kind As Long)
    If Text = "" Then Exit Sub
    If Not IsNameStart(AscW(Text)) Or InStr(Text, "@") > 0 Then Exit Sub
    If mCount = 0 Then ReDim mItems(0 To 255): ReDim mKinds(0 To 255)
    If mCount > UBound(mItems) Then ReDim Preserve mItems(0 To 2 * mCount): ReDim Preserve mKinds(0 To 2 * mCount)
    mItems(mCount) = Text: mKinds(mCount) = Kind
    mCount = mCount + 1
End Sub

Private Function Finished(ByRef Items() As String, ByRef Kinds() As Long) As Long
    Dim k As Long, n As Long
    If mCount = 0 Then Exit Function
    SortItems 0, mCount - 1
    For k = 0 To mCount - 1
        If n = 0 Then
            n = 1
        ElseIf LCase$(mItems(k)) <> LCase$(mItems(n - 1)) Then
            mItems(n) = mItems(k): mKinds(n) = mKinds(k): n = n + 1
        End If
    Next
    Items = mItems: Kinds = mKinds
    Finished = n
End Function

Private Sub SortItems(ByVal Low As Long, ByVal High As Long)
    Dim i As Long, j As Long, mid1 As String, t As String, k As Long
    Do While Low < High
        i = Low: j = High
        mid1 = LCase$(mItems((Low + High) \ 2))
        Do
            Do While LCase$(mItems(i)) < mid1: i = i + 1: Loop
            Do While LCase$(mItems(j)) > mid1: j = j - 1: Loop
            If i <= j Then
                t = mItems(i): mItems(i) = mItems(j): mItems(j) = t
                k = mKinds(i): mKinds(i) = mKinds(j): mKinds(j) = k
                i = i + 1: j = j - 1
            End If
        Loop While i <= j
        If j - Low < High - i Then
            SortItems Low, j
            Low = i
        Else
            SortItems i, High
            High = j
        End If
    Loop
End Sub

' What can stand behind Chain and a dot; how many.
Public Function MembersOf(ByVal Chain As String, ByRef Items() As String, ByRef Kinds() As Long) As Long
    Dim k As Long, m As SourceModule, n As Long, id As Long
    mCount = 0
    If Not Look(Chain) Then Exit Function
    id = mWhich
    Select Case mKind
    Case 1, 4
        If mKind = 4 Then Exit Function
        If c.IsClassType(mTy) Then
            ClassMembers mTy - TY_CLASS
        ElseIf c.IsUdtType(mTy) Then
            id = mTy - TY_UDT
            For k = 0 To c.UdtMemberCount(id) - 1
                Add c.Module(c.UdtModule(id)).Text(c.UdtMemberNode(id, k)), 6
            Next
        End If
    Case 2
        ModuleMembers id, id <> mM
    Case 3
        Set m = c.Module(c.EnumModule(id))
        n = m.A(c.EnumNode(id))
        Do While n <> 0
            Add m.Text(n), 4
            n = m.NextNode(n)
        Loop
    End Select
    MembersOf = Finished(Items, Kinds)
End Function

Private Sub ClassMembers(ByVal Cm As Long)
    Dim j As Long
    For j = 0 To c.ClassSlotCount(Cm) - 1
        If (Not c.SlotFriend(Cm, j) Or Not c.Module(Cm).IsLibrary) And c.SlotSeen(Cm, j, FromM) Then Add c.SlotName(Cm, j), IIf(c.SlotKind(Cm, j) = PK_PLAIN, 1, 2)
    Next
    If Cm <> mM Then Exit Sub
    For j = 0 To c.ClassFieldCount(Cm) - 1
        Add c.Module(Cm).Text(c.FieldNode(Cm, j)), 6
    Next
    For j = 0 To c.ProcCount - 1
        If c.ProcModule(j) = Cm Then Add c.Module(Cm).Text(c.ProcNode(j)), 1
    Next
End Sub

Private Sub ModuleMembers(ByVal Cm As Long, ByVal OnlyPublic As Boolean)
    Dim k As Long, m As SourceModule
    Set m = c.Module(Cm)
    For k = 0 To c.ProcCount - 1
        If c.ProcModule(k) = Cm Then If c.ProcPublic(k) Or Not OnlyPublic Then Add m.Text(c.ProcNode(k)), IIf(c.ProcKind(k) = PK_PLAIN, 1, 2)
    Next
    For k = 0 To c.VarCount - 1
        If c.VarModule(k) = Cm Then If (m.Flags(c.VarNode(k)) And DF_PUBLIC) <> 0 Or Not OnlyPublic Then Add m.Text(c.VarNode(k)), IIf(c.VarIsConst(k), 4, 6)
    Next
End Sub

' The own properties of the control Class (Project1.Meter) for the Properties window, as ControlBook.PutSheet takes them. Source: the text of its file, when it
' is one of the project. Those that can be read and written while the form is drawn, without arguments, and not hidden.
Public Function SheetOf(ByVal Class As String, ByVal Source As String) As String
    Dim was As Long
    was = mM: mM = -1                ' (as the project sees it: the text asked about last may be the library's, which does not see the project's classes)
    SheetOf = SheetRows(Class, Source)
    mM = was
End Function

Private Function SheetRows(ByVal Class As String, ByVal Source As String) As String
    Dim ty As Long, cm As Long, j As Long, nm As String, p As Long, m As SourceModule, n As Long, s As String, v As String, page As String, flags As Long, rows As String, k As Long
    If c Is Nothing Then Exit Function

    ty = TypeNamed(Class)
    If Not c.IsClassType(ty) Then Exit Function
    cm = ty - TY_CLASS
    For j = 0 To c.ClassSlotCount(cm) - 1
        If c.SlotKind(cm, j) = PK_GET And Not c.SlotFriend(cm, j) And c.SlotSeen(cm, j, FromM) Then
            nm = c.SlotName(cm, j)
            k = c.FindSlot(cm, nm, PK_LET)
            If k < 0 Then k = c.FindSlot(cm, nm, PK_SET)
            p = c.SlotProc(cm, j)
            n = 0
            If k >= 0 And p >= 0 Then
                If c.Module(c.ProcModule(p)).IsLibrary = c.Module(cm).IsLibrary Then Set m = c.Module(c.ProcModule(p)): n = c.ProcNode(p)
            ElseIf p < 0 Then
                k = c.SlotField(cm, j)
                If k >= 0 Then Set m = c.Module(cm): n = c.FieldNode(cm, k)
            End If
            If n <> 0 Then If p >= 0 Then If m.A(n) <> 0 Then n = 0
            If n <> 0 Then
                flags = Val("&H" & NoteIn(Source, m, nm, "VB_MemberFlags") & "&")
                s = KindFor(m, n)
                If s <> "" And (flags And &H440) = 0 Then
                    v = NoteIn(Source, m, nm, "VB_ProcData.VB_Invoke_Property")
                    page = Left$(v, InStr(v & ";", ";") - 1): v = Mid$(v, Len(page) + 2)
                    rows = rows & nm & vbTab & s & vbTab & page & vbTab & v & vbTab & Replace(NoteIn(Source, m, nm, "VB_Description"), vbTab, " ") & vbLf
                End If
            End If
        End If
    Next
    SheetRows = rows
End Function

Private Function NoteIn(ByVal Source As String, ByVal M As SourceModule, ByVal Member As String, ByVal Name As String) As String
    Dim p As Long, w As String
    If Source = "" Then NoteIn = M.NoteOf(Member, LCase$(Name)): Exit Function
    w = "Attribute " & Member & "." & Name & " = """
    p = InStr(1, Source, vbLf & w, vbTextCompare)
    If p = 0 Then
        ' (a Public variable, and a property without a Get at the front)
        Select Case Name
        Case "VB_ProcData.VB_Invoke_Property": NoteIn = NoteIn(Source, M, Member, "VB_VarProcData"): If NoteIn = "" Then NoteIn = NoteIn(Source, M, Member, "VB_ProcData.VB_Invoke_PropertyPut")
        Case "VB_ProcData.VB_Invoke_PropertyPut": NoteIn = NoteIn(Source, M, Member, "VB_ProcData.VB_Invoke_PropertyPutRef")
        Case "VB_Description", "VB_MemberFlags": NoteIn = NoteIn(Source, M, Member, "VB_Var" & Mid$(Name, 4))
        End Select
        Exit Function
    End If
    p = p + 1 + Len(w)
    w = Mid$(Source, p, InStr(p, Source & vbLf, vbLf) - p)
    w = Left$(w, InStrRev(w, """") - 1)
    NoteIn = Replace(w, """""", """")
End Function

' "kind Tab values" for a property of the type that node N says; "": it is not for the Properties window.
Private Function KindFor(ByVal M As SourceModule, ByVal N As Long) As String
    Dim ty As Long, w As String, e As Long, amb As Boolean, em As SourceModule, k As Long, s As String, v As String, amount As Long
    ty = M.TypeId(N)
    w = LCase$(M.TypeText(N))
    w = Mid$(w, InStrRev(w, ".") + 1)
    Select Case ty
    Case TY_BOOLEAN: KindFor = ControlBook.PK_FLAG & vbTab
    Case TY_STRING, TY_VARIANT, TY_DATE: KindFor = ControlBook.PK_TEXT & vbTab
    Case TY_BYTE, TY_INTEGER, TY_LONGLONG: KindFor = ControlBook.PK_NUMBER & vbTab
    Case TY_SINGLE, TY_DOUBLE, TY_CURRENCY: KindFor = ControlBook.PK_SIZE & vbTab
    Case TY_LONG
        If w = "ole_color" Then KindFor = ControlBook.PK_COLOR & vbTab: Exit Function
        KindFor = ControlBook.PK_NUMBER & vbTab
        If w = "" Or w = "long" Then Exit Function
        e = c.FindEnum(w, c.IndexOfModule(M), amb)
        If e < 0 Then Exit Function
        Set em = c.Module(c.EnumModule(e))
        k = em.A(c.EnumNode(e))
        Do While k <> 0
            If c.ConstValue(em, k, v, amount, 0) Then s = s & "|" & v & " - " & em.Text(k)
            k = em.NextNode(k)
        Loop
        If s <> "" Then KindFor = ControlBook.PK_CHOICE & vbTab & Mid$(s, 2)
    Case Else
        If Not c.IsClassType(ty) Then Exit Function
        Select Case LCase$(c.Module(ty - TY_CLASS).ModuleName)
        Case "stdfont": KindFor = ControlBook.PK_FONT & vbTab
        Case "stdpicture": KindFor = ControlBook.PK_PICTURE & vbTab
        End Select
    End Select
End Function

' Everything that can begin a name here (Ctrl+Space).
Public Function AllNames(ByRef Items() As String, ByRef Kinds() As Long) As Long
    Dim k As Long, i As Long, m As SourceModule, w() As String
    mCount = 0
    For k = 0 To mLocals - 1: Add mLocal(k), 6: Next
    w = Split(Trim$(LanguageWords()), " ")
    For k = 0 To UBound(w): Add w(k), 0: Next
    If Not c Is Nothing Then
        If mM >= 0 Then If c.Module(mM).IsClass Then ClassMembers mM Else ModuleMembers mM, False
        For i = 0 To c.ModuleCount - 1
            Set m = c.Module(i)
            If c.Visible(i, FromM) And m.ComKind = 0 Then
                If m.IsClass Then
                    If InStr(m.ModuleName, "@") = 0 Then Add m.ModuleName, 5
                ElseIf i <> mM Then
                    If Not m.IsLibrary Then Add m.ModuleName, 5
                End If
            End If
        Next
        For k = 0 To c.ProcCount - 1
            If c.ProcPublic(k) And (c.ProcKind(k) = PK_PLAIN Or c.ProcKind(k) = PK_GET) Then
                i = c.ProcModule(k)
                If Not c.Module(i).IsClass And c.Visible(i, FromM) Then Add c.Module(i).Text(c.ProcNode(k)), 1
            End If
        Next
        For k = 0 To c.VarCount - 1
            Set m = c.Module(c.VarModule(k))
            If (m.Flags(c.VarNode(k)) And DF_PUBLIC) <> 0 And c.Visible(c.VarModule(k), FromM) Then
                If Not m.IsClass Or (m.Flags(c.VarNode(k)) And DF_ENUM) <> 0 Then Add m.Text(c.VarNode(k)), IIf(c.VarIsConst(k), 4, 6)
            End If
        Next
    End If
    AllNames = Finished(Items, Kinds)
End Function

' The types that can follow As (or New: OnlyClasses).
Public Function TypeNames(ByVal OnlyClasses As Boolean, ByRef Items() As String, ByRef Kinds() As Long) As Long
    Dim k As Long, w() As String, m As SourceModule
    mCount = 0
    If Not OnlyClasses Then
        w = Split("Boolean Byte Currency Date Double Integer Long Long128 LongLong LongPtr New Object Single String Variant", " ")
        For k = 0 To UBound(w): Add w(k), 0: Next
    End If
    If Not c Is Nothing Then
        For k = 0 To c.ModuleCount - 1
            Set m = c.Module(k)
            If m.IsClass And c.Visible(k, FromM) And (m.ComKind = 0 Or m.ComShown) Then If Not (OnlyClasses And m.NotCreatable) Then Add Replace(m.ModuleName, "@", ""), 5
        Next
        If Not OnlyClasses Then
            For k = 0 To c.UdtCount - 1
                If c.UdtModule(k) = mM Or (c.UdtPublic(k) And Not c.Module(c.UdtModule(k)).IsLibrary) Then Add c.UdtName(k), 5
            Next
            For k = 0 To c.EnumCount - 1
                If c.EnumModule(k) = mM Or (c.EnumPublic(k) And c.Visible(c.EnumModule(k), FromM)) Then Add c.Module(c.EnumModule(k)).Text(c.EnumNode(k)), 5
            Next
        End If
    End If
    TypeNames = Finished(Items, Kinds)
End Function

' ---------------------------------------------------------------- declarations in words

Private Function TypeShown(ByVal Ty As Long) As String
    If Ty < 0 Then TypeShown = TypeShown(c.ElemType(Ty)): Exit Function
    If c.IsUdtType(Ty) Then TypeShown = c.UdtName(Ty - TY_UDT): Exit Function
    If c.IsFixStr(Ty) Then TypeShown = "String * " & c.FixLen(Ty): Exit Function
    If Ty >= TY_CLASS Then TypeShown = Replace(c.Module(Ty - TY_CLASS).ModuleName, "@", ""): Exit Function
    Select Case Ty
    Case TY_BOOLEAN: TypeShown = "Boolean"
    Case TY_BYTE: TypeShown = "Byte"
    Case TY_INTEGER: TypeShown = "Integer"
    Case TY_LONG: TypeShown = "Long"
    Case TY_LONGLONG: TypeShown = "LongLong"
    Case TY_LONG128: TypeShown = "Long128"
    Case TY_STRING: TypeShown = "String"
    Case TY_DOUBLE: TypeShown = "Double"
    Case TY_CURRENCY: TypeShown = "Currency"
    Case TY_DATE: TypeShown = "Date"
    Case TY_SINGLE: TypeShown = "Single"
    Case TY_VARIANT: TypeShown = "Variant"
    Case TY_OBJECT: TypeShown = "Object"
    Case Else: TypeShown = "Any"
    End Select
End Function

' The parameters of a declaration, with ", " between them (of an event as its procedure has them: Whole).
Private Function ParamsShown(ByVal Cm As Long, ByVal First As Long, ByVal Whole As Boolean) As String
    Dim m As SourceModule, n As Long, s As String
    Set m = c.Module(Cm)
    n = First
    Do While n <> 0
        s = m.Text(n) & IIf(m.TypeId(n) < 0, "()", "")
        If (m.Flags(n) And PM_BYVAL) <> 0 And Whole Then s = "ByVal " & s
        If (m.Flags(n) And PM_PARAMARRAY) <> 0 Then
            s = "ParamArray " & s
        Else
            s = s & " As " & TypeShown(m.TypeId(n))
        End If
        If m.Text3(n) = "optional" Then
            If m.A(n) <> 0 Then If m.Kind(m.A(n)) = ND_NUM Or m.Kind(m.A(n)) = ND_NAME Then s = s & " = " & m.Text(m.A(n))
            s = "[" & s & "]"
        End If
        ParamsShown = ParamsShown & IIf(ParamsShown = "", "", ", ") & s
        n = m.NextNode(n)
    Loop
End Function

' The parameters of what Chain calls, as they are shown under the cursor: Name(...) As ...; Which: the argument whose place is wanted, in BoldAt and BoldSize.
Public Function CallShown(ByVal Chain As String, ByVal Which As Long, ByRef BoldAt As Long, ByRef BoldSize As Long) As String
    Dim m As SourceModule, k As Long, w As String, p As Long, q As Long, isFunc As Boolean
    BoldAt = 0: BoldSize = 0
    If Not Look(Chain) Then Exit Function
    If Not mIsProc Or mNodeM < 0 Then Exit Function
    Set m = c.Module(mNodeM)
    isFunc = m.Kind(mNode) = ND_DECLARE And m.TypeId(mNode) <> TY_NONE Or (m.Flags(mNode) And (PF_FUNCTION Or PF_PROPGET)) <> 0
    w = ParamsShown(mNodeM, m.A(mNode), False)
    CallShown = Replace(m.Text(mNode), "@", "") & "(" & w & ")"
    p = InStr(CallShown, "(") + 1
    For k = 0 To Which
        q = InStr(p, CallShown, ", ")
        If q = 0 Then q = Len(CallShown)
        If k = Which Or InStr(Mid$(CallShown, p, q - p), "ParamArray ") = 1 Then BoldAt = p: BoldSize = q - p: Exit For
        If q >= Len(CallShown) Then Exit For
        p = q + 2
    Next
    If isFunc Then CallShown = CallShown & " As " & TypeShown(m.TypeId(mNode))
End Function

' The declaration of what Chain means, for the tip at the mouse (Quick Info).
Public Function Declared(ByVal Chain As String) As String
    Dim m As SourceModule, k As Long, low As String, a As Long, b As Long
    If InStr(Chain, ".") = 0 And InStr(Chain, "(") = 0 Then
        low = LCase$(Chain)
        For k = 0 To mLocals - 1
            If LCase$(mLocal(k)) = low And mLocalType(k) <> "?" Then
                Declared = mLocal(k) & IIf(mLocalArray(k), "()", "") & " As " & IIf(mLocalType(k) = "", "Variant", mLocalType(k))
                Exit Function
            End If
        Next
    End If
    If Not Look(Chain) Then Exit Function
    If mKind = 2 Then Declared = "Module " & c.Module(mWhich).ModuleName: Exit Function
    If mKind = 3 Then Declared = "Enum " & c.Module(c.EnumModule(mWhich)).Text(c.EnumNode(mWhich)): Exit Function
    If mKind = 4 Then Declared = "Class " & TypeShown(mTy): Exit Function
    If mNodeM < 0 Then Exit Function
    Set m = c.Module(mNodeM)
    If mIsProc Then
        Declared = CallShown(Chain, -1, a, b)
        If (m.Flags(mNode) And (PF_FUNCTION Or PF_PROPGET Or PF_PROPLET Or PF_PROPSET)) = 0 And m.Kind(mNode) = ND_PROC Then Declared = "Sub " & Declared
    Else
        Declared = m.Text(mNode) & IIf(m.TypeId(mNode) < 0, "()", "") & " As " & TypeShown(m.TypeId(mNode))
    End If
End Function

' Where the name at line L, column C (from 0) is declared, that ends Chain: the file and the line in it (Shift+F2). False: it has no place in a
' file; Note says why, or what else the user should know. The names are looked for by the compiler's own functions.
Public Function DefinitionOf(ByVal Chain As String, ByVal L As Long, ByVal C1 As Long, ByRef Path As String, ByRef FileLine As Long, ByRef Note As String) As Boolean
    Dim name As String, before As String, k As Long, m As SourceModule, low As String, p() As Piece, n As Long, single1 As Boolean
    n = Pieces(Chain, p)
    If n = 0 Then Exit Function
    name = Mid$(Chain, p(n - 1).At, p(n - 1).Size)
    If Len(name) > 1 And InStr("%&!#@$", Right$(name, 1)) > 0 Then name = Left$(name, Len(name) - 1)
    If Left$(name, 1) = "[" Then name = Replace(Replace(name, "[", ""), "]", "")
    low = LCase$(name)
    single1 = (n = 1)
    before = WordBefore(L, C1)
    If single1 Then
        Path = mPath
        Select Case before
        Case "goto", "gosub", "resume", ","
            If before <> "," Or InStr(1, mText.Item(L), "goto", vbTextCompare) > 0 Or InStr(1, mText.Item(L), "gosub", vbTextCompare) > 0 Then
                k = LabelLine(name, L)
                If k >= 0 Then FileLine = mText.FileLine(k): DefinitionOf = True: Exit Function
            End If
        End Select
        If Mid$(mText.Item(L), C1 + Len(name) + 1, 1) = ":" And Trim$(Left$(mText.Item(L), C1)) = "" Then FileLine = mText.FileLine(L): DefinitionOf = True: Exit Function
        mNotLocal = IsFunctionHere(low, L, C1)
        For k = IIf(mNotLocal, mOwn, 0) To mLocals - 1
            If before <> "as" And before <> "new" And before <> "raiseevent" And mFunction = "" Then
                If LCase$(mLocal(k)) = low Then FileLine = mText.FileLine(PlaceOf(name, mLocalLine(k))): DefinitionOf = True: Exit Function
            End If
        Next
    End If
    If c Is Nothing Then Note = "The names are not known yet: the project is still being read.": Exit Function
    Nothing1
    If before = "raiseevent" And mM >= 0 Then
        k = c.FindEvent(mM, name)
        If k >= 0 Then mKind = 1: mNodeM = c.EventModule(mM, k): mNode = c.EventNode(mM, k)
    ElseIf before = "as" Or before = "new" Or before = "implements" Then
        FindTypeNamed name
    End If
    If mKind = 0 Then
        If Not Look(Chain) Then
            FindTypeNamed name
            If mKind = 0 And mM >= 0 Then
                k = c.FindEvent(mM, name)
                If k >= 0 Then mKind = 1: mNodeM = c.EventModule(mM, k): mNode = c.EventNode(mM, k)
            End If
        End If
    End If
    mNotLocal = False
    mFunction = ""
    If mKind = 0 Then
        If InStr(1, LanguageWords() & "Boolean Byte Integer Long LongLong LongPtr Long128 Single Double Currency Decimal Date String Variant Object LBound UBound VarPtr StrPtr ObjPtr AtomicAdd AtomicExchange AtomicCompareExchange ", " " & name & " ", vbTextCompare) > 0 Then
            Note = "'" & name & "' is built into the compiler: there is no source to show."
        Else
            Note = "'" & name & "' is not declared here, or its object is known only when the program runs."
        End If
        Exit Function
    End If
    If mNodeM < 0 Then
        FileLine = 1
        If mKind = 2 Then mNodeM = mWhich
        If mKind = 3 Then mNodeM = c.EnumModule(mWhich): mNode = c.EnumNode(mWhich): FileLine = 0
        If mKind = 4 Or mKind = 1 And low = "me" Then mNodeM = mTy - TY_CLASS
        If mKind = 1 And c.IsClassType(mTy) Then mNodeM = mTy - TY_CLASS
    End If
    If mNodeM < 0 Then Note = "'" & name & "' is built into the compiler: there is no source to show.": Exit Function
    Set m = c.Module(mNodeM)
    If m.ComKind <> 0 Then Note = "'" & name & "' comes from the type library " & m.ComFile & ": there is no source to show.": Exit Function
    If FileLine <> 1 Then FileLine = m.FileLine(m.NodeLine(mNode))
    If FileLine < 1 Then FileLine = 1
    If FileLine > 1 Then If m.Kind(mNode) = ND_DIM Then If (m.Flags(mNode) And DF_CONTROL) <> 0 Then Note = m.Text(mNode) & " is a " & TypeShown(m.TypeId(mNode)) & " of " & m.ModuleName & ": it is placed in the designer.": FileLine = 1
    Path = FullPath("", m.FileName)
    If m.CopyAt > 0 And FileLine >= m.CopyAt Then Path = FullPath("", m.CopyFile): FileLine = FileLine - m.CopyAt + 1
    DefinitionOf = (Path <> "")
End Function

' A Type, a class or an Enum as a declaration.
Private Sub FindTypeNamed(ByVal Name As String)
    Dim k As Long, amb As Boolean
    k = c.FindUdt(Name, FromM, amb)
    If k >= 0 Then mKind = 1: mTy = TY_UDT + k: mNodeM = c.UdtModule(k): mNode = c.UdtNode(k): Exit Sub
    k = c.FindClass(Name, FromM)
    If k >= 0 Then mKind = 4: mTy = TY_CLASS + k: Exit Sub
    k = c.FindEnum(Name, FromM, amb)
    If k >= 0 Then mKind = 3: mWhich = k
End Sub

' The word before column C1 in line L, in small letters.
Private Function WordBefore(ByVal L As Long, ByVal C1 As Long) As String
    Dim p() As Piece, n As Long, t As String
    t = Left$(mText.Item(L), C1)
    n = Pieces(t, p)
    If n > 0 Then WordBefore = LCase$(Mid$(t, p(n - 1).At, p(n - 1).Size))
End Function

' The line of the label Name in the procedure that line L is in, or -1.
Private Function LabelLine(ByVal Name As String, ByVal L As Long) As Long
    Dim k As Long, t As String
    LabelLine = -1
    k = ProcTop(mText, L)
    If k < 0 Then Exit Function
    For k = k + 1 To mText.Count - 1
        t = LCase$(LTrim$(mText.Item(k)))
        If IsProcEnd(t) Then Exit Function
        If Left$(t, Len(Name)) = LCase$(Name) Then
            t = LTrim$(Mid$(t, Len(Name) + 1))
            If Left$(t, 1) = ":" And Left$(t, 2) <> ":=" Then LabelLine = k: Exit Function
            If Val(Name) > 0 And (t = "" Or Mid$(LTrim$(mText.Item(k)), Len(Name) + 1, 1) = " ") Then LabelLine = k: Exit Function
        End If
    Next
End Function

' The line of a declaration that begins in line L and goes on in others: the one that has Name.
Private Function PlaceOf(ByVal Name As String, ByVal L As Long) As Long
    Dim p() As Piece, n As Long, k As Long, t As String
    PlaceOf = L
    Do
        t = mText.Item(L)
        n = Pieces(t, p)
        For k = 0 To n - 1
            If p(k).Kind = PC_NAME Then If LCase$(Mid$(t, p(k).At, Len(Name))) = LCase$(Name) And Not IsNameChar(AscW(Mid$(t & " ", p(k).At + Len(Name), 1))) Then PlaceOf = L: Exit Function
        Next
        If Not GoesOn(t) Or L >= mText.Count - 1 Then Exit Function
        L = L + 1
    Loop
End Function

' A parameter or variable has the name of a function, and in this place the compiler took it for the function (Compilation.PartNames, AddedNames).
Private Function IsFunctionHere(ByVal Low As String, ByVal L As Long, ByVal C1 As Long) As Boolean
    Dim m As SourceModule, k As Long, top As Long, line As Long, nth As Long, n As Long, p() As Piece, beside As Boolean, t As String
    mFunction = ""
    If mM < 0 Or c Is Nothing Then Exit Function
    top = ProcTop(mText, L)
    If top < 0 Then Exit Function
    If C1 > 0 Then If Mid$(mText.Item(L), C1, 1) = "." Then Exit Function
    Set m = c.Module(mM)
    line = mText.FileLine(L)
    top = mText.FileLine(top)
    t = mText.Item(L)
    n = Pieces(t, p)
    For k = 0 To n - 1
        If p(k).At - 1 >= C1 Then Exit For
        If LCase$(Mid$(t, p(k).At, p(k).Size)) = Low Then
            If p(k).At = 1 Then
                nth = nth + 1
            ElseIf Mid$(t, p(k).At - 1, 1) <> "." Then
                nth = nth + 1
            ElseIf k > 1 Then
                If IsQualifier(Mid$(t, p(k - 2).At, p(k - 2).Size)) Then nth = nth + 1
            End If
        End If
    Next
    For k = 1 To m.NodeCount - 1
        If m.Kind(k) = ND_PARAM Then
            If (m.Flags(k) And PM_BESIDE) <> 0 And LCase$(m.Text(k)) = Low Then If m.FileLine(m.NodeLine(k)) >= top And m.FileLine(m.NodeLine(k)) <= line Then beside = True
        ElseIf m.Kind(k) = ND_NAME Then
            If m.FileLine(m.NodeLine(k)) = line Then
                If LCase$(m.Text(k)) = Low Or LCase$(m.Text(k)) = Low & STD_MARK Or LCase$(m.Text(k)) = STD_MARK & Low Or LCase$(m.Text(k)) = PROC_MARK & Low Then
                    If nth = 0 Then
                        mFunctionMark = Left$(m.Text(k), 1)
                        If mFunctionMark = STD_MARK Or mFunctionMark = PROC_MARK Then mFunction = Low
                        IsFunctionHere = (mFunction <> "") Or (beside And Right$(m.Text(k), 1) <> STD_MARK)
                        Exit Function
                    End If
                    nth = nth - 1
                End If
            End If
        End If
    Next
End Function

' ---------------------------------------------------------------- objects and their events

' The class whose events the object Name of this module has, or -1 (Form, UserControl and Class: the module itself).
Private Function EventClass(ByVal Name As String) As Long
    Dim f As Long, m As SourceModule
    EventClass = -1
    If mM < 0 Then Exit Function
    Set m = c.Module(mM)
    If LCase$(Name) = LCase$(SelfName()) Then EventClass = mM: Exit Function
    ' (a control array: the class of its controls)
    f = c.ElementClass(mM, Name)
    If f >= 0 Then EventClass = f: Exit Function
    f = c.FindFieldIn(mM, Name)
    If f < 0 Then Exit Function
    f = m.TypeId(c.FieldNode(mM, f))
    If f < 0 Then f = c.ElemType(f)
    If c.IsClassType(f) Then EventClass = f - TY_CLASS
End Function

' What the events of the module itself begin with: Form, UserControl, Class ...
Public Function SelfName() As String
    If mM < 0 Then Exit Function
    If Not c.Module(mM).IsClass Then Exit Function
    Select Case c.Module(mM).FormKind
    Case "": SelfName = "Class"
    Case "UserControl": SelfName = "UserControl"
    Case "PropertyPage": SelfName = "PropertyPage"
    Case "UserDocument": SelfName = "UserDocument"
    Case Else: SelfName = c.Module(mM).FormKind
    End Select
End Function

Public Function ObjectNames(ByRef Items() As String, ByRef Kinds() As Long) As Long
    Dim k As Long, n As Long, m As SourceModule
    mCount = 0
    If mM >= 0 Then
        Set m = c.Module(mM)
        If m.IsClass Then
            For k = 0 To c.ClassFieldCount(mM) - 1
                n = c.FieldNode(mM, k)
                If (m.Flags(n) And (DF_CONTROL Or DF_WITHEVENTS)) <> 0 Then Add m.Text(n), 0
            Next
        End If
    End If
    ObjectNames = Finished(Items, Kinds)
End Function

Public Function EventNames(ByVal ObjectName As String, ByRef Items() As String, ByRef Kinds() As Long) As Long
    Dim cm As Long, k As Long
    mCount = 0
    cm = EventClass(ObjectName)
    If cm < 0 Then Exit Function
    If cm = mM And c.Module(mM).FormKind = "" Then
        Add "Initialize", 0: Add "Terminate", 0
    Else
        If cm = mM Then cm = c.ClassBase(mM)
        For k = 0 To c.EventCount(cm) - 1
            If Not c.EventHidden(cm, k) Then Add c.Module(c.EventModule(cm, k)).Text(c.EventNode(cm, k)), 0
        Next
    End If
    EventNames = Finished(Items, Kinds)
End Function

' The first line of a new procedure for an event. Class and IsGroup (one of a control array) say what the object is when it is newer than the last check.
Public Function EventHeader(ByVal ObjectName As String, ByVal EventName As String, Optional ByVal Class As String, Optional ByVal IsGroup As Boolean) As String
    Dim cm As Long, k As Long, f As Long, s As String
    cm = EventClass(ObjectName)
    If Class <> "" And LCase$(ObjectName) <> LCase$(SelfName()) Then
        If Not c Is Nothing Then cm = c.FindClass(Class, FromM)
        If IsGroup Then s = "Index As Integer"
    ElseIf cm >= 0 Then
        If cm = mM Then
            If c.Module(mM).FormKind <> "" Then cm = c.ClassBase(mM) Else cm = -1
        Else
            f = c.FindFieldIn(mM, ObjectName)
            If c.ElementClass(mM, ObjectName) >= 0 Then s = "Index As Integer"
        End If
    End If
    If cm >= 0 Then
        For k = 0 To c.EventCount(cm) - 1
            If LCase$(c.Module(c.EventModule(cm, k)).Text(c.EventNode(cm, k))) = LCase$(EventName) Then
                f = c.Module(c.EventModule(cm, k)).A(c.EventNode(cm, k))
                If f <> 0 Then s = s & IIf(s = "", "", ", ") & ParamsShown(c.EventModule(cm, k), f, True)
                Exit For
            End If
        Next
    End If
    EventHeader = "Private Sub " & ObjectName & "_" & EventName & "(" & s & ")"
End Function
