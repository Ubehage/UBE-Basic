VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClassGen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Writes the parts of a class module that are not its procedures: the class info, the vtables (its own
' and one per Implements), $new, $terminate, $destroy, the Get/Let/Set of its Public variables, and
' for each WithEvents variable its table of handlers and its Set (compiler/DESIGN.md "Events").
' The layout is described in compiler/DESIGN.md "Objects". The CodeGen of the module gives the shared
' helpers (declarations, string constants), so nothing is declared twice.
Option Explicit

Private Const TB_OWN As Long = 160      ' (as CodeGen's)

Private cg As CodeGen
Private c As Compilation
Private d As Diagnostics
Private M As Long
Private mm As SourceModule
Private t As TextBuilder
Private mName As String
Private mSym As String          ' the start of the class's symbols

' Class info layout (std-lib's Runtime.ObjCast reads it):
'   +0 name (String), +8 size, +16 $destroy, +24 $terminate (or null), +32 count, +40 $default
'   (or null), +48 $defaultlet (or null), +56 $late (std-lib's Late), +64 {class info, offset}...
'   The size of std-lib's class Object is -1: every object is one. That of a class of a type library is -2; it has only its interface's
'   GUID at +64 and the GUID that makes a new object at +80. That of what a class implements of a type library is -3: +64 the interface's
'   GUID, +80 the table that COM gets, +88 the library's GUID, +104 its version (0: the interface does not come from IDispatch), and for
'   a class of the component that is made: +112 its number there, from 1 (else 0), +120 the GUID of the interface of its events. A class of
'   a type library has at +96 the name of the library's file.
Public Function Generate(ByVal Gen As CodeGen, ByVal Comp As Compilation, ByVal ModuleIndex As Long, _
    ByVal Diag As Diagnostics) As String
    Dim k As Long, n As Long, entries As String, term As Long, init As Long, dflt As Long, b As Long, hasTerm As Boolean, total As Long
    Set cg = Gen
    Set c = Comp
    Set d = Diag
    M = ModuleIndex
    Set mm = c.Module(M)
    mName = mm.ModuleName
    mSym = mm.SymbolName
    Set t = New TextBuilder
    If c.IsComClass(M) Then WriteComClass: Generate = t.ToText(): Exit Function
    If c.IsOutside(M) Then WriteFace: Generate = t.ToText(): Exit Function
    term = c.ClassEvent(M, "Class_Terminate")
    init = c.ClassEvent(M, "Class_Initialize")
    CheckEvent init, "Class_Initialize"
    CheckEvent term, "Class_Terminate"

    dflt = DefaultSlot()

    ' ---- class info
    n = c.ClassIfaceCount(M)
    total = n
    hasTerm = (term >= 0 Or c.MoreAt(M) > 0)
    ' what users of the component call it by (first: SysCom.HandOut looks there)
    If c.FaceOf(M) >= 0 Then
        cg.NeedClassInfo c.FaceOf(M)
        entries = "{ ptr, i64 } { ptr " & Sym(c.Module(c.FaceOf(M)).SymbolName & ".$ci") & ", i64 0 }"
        total = total + 1
    End If
    ' the classes it extends start where the object starts
    b = c.ClassBase(M)
    Do While b >= 0
        cg.WantClass b
        cg.NeedClassInfo b
        If entries <> "" Then entries = entries & ", "
        entries = entries & "{ ptr, i64 } { ptr " & Sym(c.Module(b).SymbolName & ".$ci") & ", i64 0 }"
        total = total + 1
        If c.ClassEvent(b, "Class_Terminate") >= 0 Then hasTerm = True
        b = c.ClassBase(b)
    Loop
    For k = 0 To n - 1
        cg.NeedClassInfo c.ClassIface(M, k)
        If entries <> "" Then entries = entries & ", "
        entries = entries & "{ ptr, i64 } { ptr " & Sym(c.Module(c.ClassIface(M, k)).SymbolName & ".$ci") & _
            ", i64 " & c.IfaceOffset(M, k) & " }"
        If c.FaceOf(c.ClassIface(M, k)) >= 0 Then
            cg.NeedClassInfo c.FaceOf(c.ClassIface(M, k))
            entries = entries & ", { ptr, i64 } { ptr " & Sym(c.Module(c.FaceOf(c.ClassIface(M, k))).SymbolName & ".$ci") & ", i64 " & c.IfaceOffset(M, k) & " }"
            total = total + 1
        End If
    Next
    If c.InnerOf(M) >= 0 Then
        ' (below 0: not a part of it but where the address of another object is, which has that class)
        cg.NeedClassInfo c.InnerOf(M)
        entries = entries & ", { ptr, i64 } { ptr " & Sym(c.Module(c.InnerOf(M)).SymbolName & ".$ci") & ", i64 -" & c.InnerPlace(M) & " }"
        total = total + 1
    End If
    If total = 0 Then entries = "zeroinitializer" Else entries = "[" & entries & "]"
    t.AppendLine Sym(mSym & ".$ci") & " = constant { ptr, i64, ptr, ptr, i64, ptr, ptr, ptr, [" & total & " x { ptr, i64 }] } { ptr " & _
        cg.StrConstant(TypeNameOf(M)) & ", i64 " & IIfS(M = c.ObjectClass, "-1", CStr(c.ClassSize(M))) & ", ptr " & Sym(mSym & ".$destroy") & ", ptr " & _
        IIfS(hasTerm, Sym(mSym & ".$terminate"), "null") & ", i64 " & total & ", ptr " & _
        IIfS(dflt >= 0, Sym(mSym & ".$default"), IIfS(DefaultHasArgs(), "inttoptr (i64 1 to ptr)", "null")) & ", ptr " & _
        DefaultLetRef() & ", ptr " & Sym(mSym & ".$late") & ", [" & total & " x { ptr, i64 }] " & _
        entries & " }, align 8"

    t.AppendLine Sym(mSym & ".$late") & " = external constant i8"
    If c.IsComponent Then t.AppendLine "@ube.objects = external global i64"

    If c.MoreAt(M) > 0 Then
        ' (-edit: they may come or go later)
        t.AppendLine Sym(mSym & ".$hooks") & " = global { ptr, ptr } { ptr " & HookOf(init) & ", ptr " & HookOf(term) & " }, align 8"
        WriteParts
    End If

    ' ---- vtables
    For k = 0 To n - 1
        WriteIfaceVtable k
    Next

    ' ---- WithEvents variables: their handlers
    WriteHandlerTables

    ' ---- functions
    WriteNew hasTerm
    If mm.Persists Then WriteFresh
    If hasTerm Then WriteTerminate
    If c.ClassExtended(M) Then WriteForHeirs
    WriteDestroy hasTerm
    If dflt >= 0 Then WriteDefault dflt
    WriteAccessors
    Generate = t.ToText()
End Function

Private Function HookOf(ByVal Pi As Long) As String
    If Pi >= 0 Then HookOf = cg.ProcRef(Pi) Else HookOf = "null"
End Function

' The variables that came with a patch, after the objects were made: for each its size, and the function that gives back what it holds (std-lib's
' DebugTalk.DebugPart gives an object the room for one when it is first used).
Private Sub WriteParts()
    Dim k As Long, kind As String, frees As String
    For k = 0 To c.ClassFieldCount(M) - 1
        If c.PartSymbol(M, k) <> "" Then
            kind = c.HeldKind(mm.TypeId(c.FieldNode(M, k)))
            frees = "null"
            If kind <> "-" Then
                frees = Sym(Replace(c.PartSymbol(M, k), ".$part", ".$free", , 1))
                t.AppendLine "define void " & frees & "(ptr %tb, ptr %me) #0 {"
                t.AppendLine "entry:"
                WriteFreeField 0, 0, kind
                t.AppendLine "  ret void"
                t.AppendLine "}"
            End If
            t.AppendLine Sym(c.PartSymbol(M, k)) & " = constant { i64, ptr } { i64 " & c.FieldSize(M, k) & ", ptr " & frees & " }, align 8"
        End If
    Next
End Sub

' The instruction that gives the address of variable k in the object %me.
Private Function FieldPlace(ByVal k As Long) As String
    If c.PartSymbol(M, k) = "" Then
        FieldPlace = "getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(M, k)
    Else
        FieldPlace = cg.PartPlace(M, k)
    End If
End Function

' A class of a type library.
Private Sub WriteComClass()
    t.AppendLine Sym(mSym & ".$ci") & " = constant { ptr, i64, ptr, ptr, i64, ptr, ptr, ptr, [4 x i64], ptr } { ptr " & cg.StrConstant(mName) & _
        ", i64 -2, ptr null, ptr null, i64 0, ptr null, ptr null, ptr null, [4 x i64] [" & GuidParts(mm.ComIid) & ", " & GuidParts(mm.ComClsid) & "], ptr " & _
        cg.StrConstant(mm.ComFile) & " }, align 8"
    t.AppendLine "define i32 " & Sym(mSym & ".$new") & "(ptr %tb, ptr %result) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %s = call i32 " & cg.RuntimeSymbol("ObjMakeOther") & "(ptr %tb, i64 ptrtoint (ptr " & Sym(mSym & ".$ci") & " to i64), ptr %result)"
    t.AppendLine "  ret i32 %s"
    t.AppendLine "}"
End Sub

' An interface of a type library that classes of the program implement: SysCom.FaceNew makes COM's view of such an object with this.
Private Sub WriteFace()
    Dim k As Long, s As String, pi As Long, mi As Long, none As String, first As String
    first = "FaceQuery FaceAddRef FaceRelease"
    If mm.ComVersion <> 0 Then first = first & " FaceInfoCount FaceDescribe FaceIds FaceInvoke"
    mi = c.FindModule(mName & "@", M)
    none = "ptr " & cg.ThunkOf(c.NeedRuntime("SysCom", "FaceNone"))
    For k = 0 To mm.ComSlots - 1
        If s <> "" Then s = s & ", "
        If k <= UBound(Split(first, " ")) Then
            s = s & "ptr " & cg.ThunkOf(c.NeedRuntime("SysCom", Split(first, " ")(k)))
        Else
            pi = -1
            If mi >= 0 Then pi = c.FindProcQualified(mi, "@m" & k, M)
            If pi >= 0 Then s = s & "ptr " & cg.ThunkOf(pi) Else s = s & none
        End If
    Next
    t.AppendLine Sym(mSym & ".$face") & " = internal constant [" & mm.ComSlots & " x ptr] [" & s & "], align 8"
    s = "ptr " & Sym(mSym & ".$face")
    t.AppendLine Sym(mSym & ".$ci") & " = constant { ptr, i64, ptr, ptr, i64, ptr, ptr, ptr, [2 x i64], ptr, [2 x i64], i64, i64, [2 x i64] } { ptr " & cg.StrConstant(FaceName(M)) & _
        ", i64 -3, ptr null, ptr null, i64 0, ptr null, ptr null, ptr null, [2 x i64] [" & GuidParts(mm.ComIid) & "], " & s & ", [2 x i64] [" & _
        GuidParts(mm.ComLibId) & "], i64 " & mm.ComVersion & ", i64 " & IIfS(mm.ComOwn, CStr(mm.ComPlace + 1), "0") & ", [2 x i64] [" & GuidParts(mm.ComSource) & "] }, align 8"
End Sub

' The name that code has for class Cm.
Private Function FaceName(ByVal Cm As Long) As String
    FaceName = c.Module(Cm).ModuleName
    If c.Module(Cm).ComKind = 3 Then FaceName = Mid$(FaceName, InStrRev(FaceName, COM_MARK) + 1): FaceName = Left$(FaceName, Len(FaceName) - 1)
End Function

' A GUID as two numbers of 64 bits.
Private Function GuidParts(ByVal Guid As String) As String
    Dim s As String, i As Long, high As String
    If Guid = "" Then GuidParts = "i64 0, i64 0": Exit Function
    s = Mid$(Guid, 20, 4) & Mid$(Guid, 25, 12)
    For i = 15 To 1 Step -2
        high = high & Mid$(s, i, 2)
    Next
    GuidParts = "i64 u0x" & Mid$(Guid, 15, 4) & Mid$(Guid, 10, 4) & Left$(Guid, 8) & ", i64 u0x" & high
End Function

' The class's own vtable: written last, when it is known which of std-lib's members are called.
Public Function OwnVtable() As String
    Set t = New TextBuilder
    If Not c.IsOutside(M) Then WriteOwnVtable
    OwnVtable = t.ToText()
End Function

' What TypeName says: VB6's names for std-lib's pictures and fonts.
Private Function TypeNameOf(ByVal M As Long) As String
    TypeNameOf = Replace(c.Module(M).ModuleName, "@", "")
    If Left$(TypeNameOf, 1) = COM_MARK Then TypeNameOf = Mid$(TypeNameOf, InStrRev(TypeNameOf, COM_MARK) + 1)
    If c.Module(M).IsLibrary And (TypeNameOf = "StdPicture" Or TypeNameOf = "StdFont") Then TypeNameOf = Mid$(TypeNameOf, 4)
    If c.Module(M).IsLibrary And (TypeNameOf = "ControlArray" Or TypeNameOf = "GtkControlArray") Then TypeNameOf = "Object"
End Function

Private Function Sym(ByVal Name As String) As String
    If c.IsComponent Then If c.TargetLinux Then Name = Replace(Name, "@", "?_")          ' (CodeGen.SymRef)
    Sym = "@""" & Name & """"
End Function

Private Function DefaultLetRef() As String
    If c.ClassDefaultLet(M) >= 0 Then DefaultLetRef = cg.ProcRef(c.ClassDefaultLet(M)) Else DefaultLetRef = "null"
End Function

Private Function IIfS(ByVal Cond As Boolean, ByVal A As String, ByVal B As String) As String
    If Cond Then IIfS = A Else IIfS = B
End Function

Private Function IsObj(ByVal Ty As Long) As Boolean
    IsObj = c.IsClassType(Ty)
End Function

Private Function IrT(ByVal Ty As Long) As String
    IrT = cg.IrTypeOf(Ty)
End Function

' Class_Initialize and Class_Terminate are Subs without parameters.
Private Sub CheckEvent(ByVal Pi As Long, ByVal Name As String)
    If Pi < 0 Then Exit Sub
    If mm.A(c.ProcNode(Pi)) <> 0 Then d.Add mm.FileName, mm.NodeLine(c.ProcNode(Pi)), mm.Text(c.ProcNode(Pi)) & " has no parameters"
End Sub

' The symbol behind slot j of class Cm.
Private Function SlotSymbol(ByVal Cm As Long, ByVal j As Long) As String
    If c.SlotGone(Cm, j) <> "" Then
        SlotSymbol = c.SlotGone(Cm, j)
    ElseIf c.SlotProc(Cm, j) >= 0 Then
        SlotSymbol = c.ProcSymbol(c.SlotProc(Cm, j))
        cg.ProcRef c.SlotProc(Cm, j)
    Else
        Select Case c.SlotKind(Cm, j)
        Case PK_GET: SlotSymbol = c.Module(Cm).SymbolName & ".get." & c.FieldText(Cm, c.SlotField(Cm, j))
        Case PK_LET: SlotSymbol = c.Module(Cm).SymbolName & ".let." & c.FieldText(Cm, c.SlotField(Cm, j))
        Case PK_SET: SlotSymbol = c.Module(Cm).SymbolName & ".set." & c.FieldText(Cm, c.SlotField(Cm, j))
        End Select
    End If
End Function

' The module that slot j's procedure is in (this one, or one it extends).
Private Function SlotModule(ByVal j As Long) As SourceModule
    Set SlotModule = c.Module(c.ProcModule(c.SlotProc(M, j)))
End Function

' The slot that gives the value of the default member, or -1: none, one with parameters, or one whose value
' a Variant cannot hold.
Private Function DefaultSlot() As Long
    Dim nm As String, j As Long
    DefaultSlot = -1
    nm = c.ClassDefault(M)
    If nm = "" Then Exit Function
    j = c.FindSlot(M, nm, PK_GET)
    If j < 0 Then j = c.FindSlot(M, nm, PK_PLAIN)
    If j < 0 Then Exit Function
    If c.SlotProc(M, j) >= 0 Then
        If (SlotModule(j).Flags(c.ProcNode(c.SlotProc(M, j))) And PF_FUNCTION) = 0 Then Exit Function
        If SlotModule(j).A(c.ProcNode(c.SlotProc(M, j))) <> 0 Then Exit Function
    End If
    If SlotValueType(j) = TY_VARIANT Then DefaultSlot = j: Exit Function
    If c.VariantWord(SlotValueType(j)) < 0 Or SlotValueType(j) < 0 Or c.IsUdtType(SlotValueType(j)) Then Exit Function
    DefaultSlot = j
End Function

' The default member takes arguments (a Collection's Item): the object has no default value, but not for want of one.
Private Function DefaultHasArgs() As Boolean
    Dim j As Long
    If c.ClassDefault(M) = "" Then Exit Function
    j = c.FindSlot(M, c.ClassDefault(M), PK_GET)
    If j < 0 Then j = c.FindSlot(M, c.ClassDefault(M), PK_PLAIN)
    If j < 0 Then Exit Function
    If c.SlotProc(M, j) >= 0 Then DefaultHasArgs = (SlotModule(j).A(c.ProcNode(c.SlotProc(M, j))) <> 0)
End Function

' The type of the value slot j (a Get or a Function) of this class gives.
Private Function SlotValueType(ByVal j As Long) As Long
    If c.SlotProc(M, j) >= 0 Then
        SlotValueType = SlotModule(j).TypeId(c.ProcNode(c.SlotProc(M, j)))
    Else
        SlotValueType = mm.TypeId(c.FieldNode(M, c.SlotField(M, j)))
    End If
End Function

' $default(tb, me, out): the default member's value, put into the Variant at out (which holds nothing).
Private Sub WriteDefault(ByVal j As Long)
    Dim it As String, vt As Long
    it = IrT(SlotValueType(j))
    vt = c.VariantWord(SlotValueType(j))
    If SlotValueType(j) = TY_VARIANT Then
        ' a Variant itself
        t.AppendLine "define i32 " & Sym(mSym & ".$default") & "(ptr %tb, ptr %me, ptr %out) #0 {"
        t.AppendLine "entry:"
        t.AppendLine "  %s = call i32 " & Sym(SlotSymbol(M, j)) & "(ptr %tb, ptr %me, ptr %out)"
        t.AppendLine "  ret i32 %s"
        t.AppendLine "}"
        Exit Sub
    End If
    If SlotValueType(j) = TY_DECIMAL Then
        ' the same 16 bytes, but for the type word
        t.AppendLine "define i32 " & Sym(mSym & ".$default") & "(ptr %tb, ptr %me, ptr %out) #0 {"
        t.AppendLine "entry:"
        t.AppendLine "  %s = call i32 " & Sym(SlotSymbol(M, j)) & "(ptr %tb, ptr %me, ptr %out)"
        t.AppendLine "  %bad = icmp ne i32 %s, 0"
        t.AppendLine "  br i1 %bad, label %fail, label %ok"
        t.AppendLine "fail:"
        t.AppendLine "  store i64 0, ptr %out, align 8"
        t.AppendLine "  ret i32 %s"
        t.AppendLine "ok:"
        t.AppendLine "  store i16 " & vt & ", ptr %out, align 8"
        t.AppendLine "  ret i32 0"
        t.AppendLine "}"
        Exit Sub
    End If
    t.AppendLine "define i32 " & Sym(mSym & ".$default") & "(ptr %tb, ptr %me, ptr %out) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %r = alloca " & IIfS(SlotValueType(j) = TY_LONG128, "i128", "i64") & ", align 8"
    t.AppendLine "  store i64 0, ptr %r, align 8"
    t.AppendLine "  %s = call i32 " & Sym(SlotSymbol(M, j)) & "(ptr %tb, ptr %me, ptr %r)"
    t.AppendLine "  %bad = icmp ne i32 %s, 0"
    t.AppendLine "  br i1 %bad, label %fail, label %ok"
    t.AppendLine "fail:"
    t.AppendLine "  ret i32 %s"
    t.AppendLine "ok:"
    t.AppendLine "  %v = load " & it & ", ptr %r, align 8"
    t.AppendLine "  store i16 " & vt & ", ptr %out, align 8"
    t.AppendLine "  %vp = getelementptr inbounds i8, ptr %out, i64 8"
    t.AppendLine "  store " & it & " %v, ptr %vp, align 8"
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
End Sub

Private Sub WriteOwnVtable()
    Dim j As Long, n As Long, s As String
    n = c.VtableSlots(M)
    s = ComSlots()
    If c.ClassBase(M) >= 0 And mm.IsLibrary Then
        For j = 0 To c.ClassSlotCount(c.ClassBase(M)) - 1
            If c.ProcModule(c.SlotProc(M, j)) = M Then CheckSignature c.SlotProc(M, j), c.ClassBase(M), j
        Next
    End If
    For j = 0 To n - 1
        s = s & ", "
        If c.SlotWanted(M, j) Then s = s & "ptr " & Sym(SlotSymbol(M, j)) Else s = s & "ptr null"
    Next
    n = n + VT_FIRST
    t.AppendLine Sym(mSym & ".$vt") & " = constant { ptr, i64, [" & n & " x ptr] } { ptr " & Sym(mSym & ".$ci") & _
        ", i64 0, [" & n & " x ptr] [" & s & "] }, align 8"
End Sub

' The first slots of every vtable, where COM has IUnknown's and IDispatch's members (compiler/DESIGN.md "COM").
Private Function ComSlots() As String
    Dim nm() As String, k As Long
    nm = Split("ComQuery ComAddRef ComRelease ComInfoCount ComInfo ComIds ComInvoke", " ")
    For k = 0 To VT_FIRST - 1
        If k > 0 Then ComSlots = ComSlots & ", "
        If c.ComLevel > 0 Then ComSlots = ComSlots & "ptr " & cg.ComSymbol(nm(k)) Else ComSlots = ComSlots & "ptr null"
    Next
End Function

' The vtable of interface k: slot j of the interface is the class's procedure Interface_Member of the
' same kind, with the same parameters.
Private Sub WriteIfaceVtable(ByVal k As Long)
    Dim im As Long, j As Long, n As Long, s As String, pi As Long, iname As String, ifn As Long
    im = c.ClassIface(M, k)
    ifn = c.ClassIfaceNode(M, k)
    iname = FaceName(im)
    n = c.ClassSlotCount(im)
    s = ComSlots()
    For j = 0 To n - 1
        pi = -1
        If j >= c.BehaviorSlots(im) Then pi = c.FindProcKind(iname & "_" & c.SlotName(im, j), M, c.SlotKind(im, j))
        If j < c.BehaviorSlots(im) Then
            ' (nobody can call it: Compilation.SlotSeen)
        ElseIf pi < 0 Then
            d.Add mm.FileName, mm.NodeLine(ifn), mName & " must have " & KindWord(c.SlotKind(im, j)) & " " & _
                iname & "_" & c.SlotName(im, j) & " to implement " & iname
        Else
            CheckSignature pi, im, j
        End If
        s = s & ", "
        If pi >= 0 Then s = s & "ptr " & cg.ProcRef(pi) Else s = s & "ptr null"
    Next
    n = n + VT_FIRST
    t.AppendLine Sym(mSym & ".$vt." & c.Module(im).SymbolName) & " = constant { ptr, i64, [" & n & " x ptr] } { ptr " & _
        Sym(mSym & ".$ci") & ", i64 " & c.IfaceOffset(M, k) & ", [" & n & " x ptr] [" & s & "] }, align 8"
End Sub

Private Function KindWord(ByVal Kind As Long) As String
    Select Case Kind
    Case PK_GET: KindWord = "Property Get"
    Case PK_LET: KindWord = "Property Let"
    Case PK_SET: KindWord = "Property Set"
    Case Else: KindWord = "a Sub or Function"
    End Select
End Function

' The implementing procedure Pi must take what slot j of interface Im takes, and give what it gives.
Private Sub CheckSignature(ByVal Pi As Long, ByVal Im As Long, ByVal j As Long)
    Dim pn As Long, ip As Long, a As Long, b As Long, sm As SourceModule, sn As Long, ok As Boolean
    Dim fty As Long
    pn = c.ProcNode(Pi)
    ok = True
    If c.SlotProc(Im, j) >= 0 Then
        Set sm = c.Module(c.ProcModule(c.SlotProc(Im, j)))
        sn = c.ProcNode(c.SlotProc(Im, j))
        If ((mm.Flags(pn) And PF_FUNCTION) <> 0) <> ((sm.Flags(sn) And PF_FUNCTION) <> 0) Then ok = False
        If (mm.Flags(pn) And PF_FUNCTION) <> 0 Then If Not SameType(mm.TypeId(pn), sm.TypeId(sn)) Then ok = False
        a = mm.A(pn): b = sm.A(sn)
        Do While a <> 0 And b <> 0 And ok
            If Not SameType(mm.TypeId(a), sm.TypeId(b)) Then ok = False
            If mm.Flags(a) <> sm.Flags(b) Then ok = False
            If mm.Text3(a) <> sm.Text3(b) Then ok = False
            a = mm.NextNode(a): b = sm.NextNode(b)
        Loop
        If a <> 0 Or b <> 0 Then ok = False
    Else
        ' a Public variable of the interface: Get gives its type; Let and Set take it ByVal
        fty = c.Module(Im).TypeId(c.FieldNode(Im, c.SlotField(Im, j)))
        a = mm.A(pn)
        If c.SlotKind(Im, j) = PK_GET Then
            If a <> 0 Or mm.TypeId(pn) <> fty Then ok = False
        Else
            If a = 0 Then
                ok = False
            ElseIf mm.NextNode(a) <> 0 Or mm.TypeId(a) <> fty Or (mm.Flags(a) And PM_BYVAL) = 0 Then
                ok = False
            End If
        End If
    End If
    If Not ok Then
        d.Add mm.FileName, mm.NodeLine(pn), mm.Text(pn) & " does not match " & FaceName(Im) & "." & _
            c.SlotName(Im, j) & " (its parameters, their ByVal/ByRef, or its type)"
    End If
End Sub

' $new: allocate (zeroed), set the vtables and the count, join the live list (with Class_Terminate),
' run Class_Initialize. An error in Class_Initialize frees the object without Terminate and goes on.
Private Sub WriteNew(ByVal HasTerm As Boolean)
    Dim k As Long, inits() As Long, n As Long, b As Long, before As String, ways As String
    ' the Class_Initialize of what it extends first
    ReDim inits(0 To c.ModuleCount)
    b = M
    Do While b >= 0
        If b = M And c.MoreAt(M) > 0 Then
            inits(n) = -1: n = n + 1              ' (the one that $hooks has)
        ElseIf c.ClassEvent(b, "Class_Initialize") >= 0 Then
            inits(n) = c.ClassEvent(b, "Class_Initialize"): n = n + 1
        End If
        b = c.ClassBase(b)
    Loop
    t.AppendLine "define i32 " & Sym(mSym & ".$new") & "(ptr %tb, ptr %result) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %slot = alloca i64, align 8"
    t.AppendLine "  store i64 0, ptr %slot, align 8"
    t.AppendLine "  %s = call i32 " & cg.RuntimeSymbol("MemAlloc") & "(ptr %tb, i64 " & c.ClassSize(M) & ", ptr %slot)"
    t.AppendLine "  %bad = icmp ne i32 %s, 0"
    t.AppendLine "  br i1 %bad, label %fail, label %ok"
    t.AppendLine "fail:"
    t.AppendLine "  ret i32 %s"
    t.AppendLine "ok:"
    t.AppendLine "  %oi = load i64, ptr %slot, align 8"
    t.AppendLine "  %o = inttoptr i64 %oi to ptr"
    t.AppendLine "  store ptr getelementptr inbounds (i8, ptr " & Sym(mSym & ".$vt") & ", i64 16), ptr %o, align 8"
    t.AppendLine "  %rc = getelementptr inbounds i8, ptr %o, i64 8"
    t.AppendLine "  store i64 1, ptr %rc, align 8"
    CountObject "add"
    If c.HomeAt(M) > 0 And c.Carries Then
        ' (1: nobody's. Of a thread with windows it is that one's, unless it is something that is loaded)
        t.AppendLine "  %ha = getelementptr inbounds i8, ptr %o, i64 " & c.HomeAt(M)
        If c.LoadsHome(M) Then
            t.AppendLine "  store i64 1, ptr %ha, align 8"
        Else
            k = c.FindVarQualified(c.FindModule("Carry", -1), "HomeNumber", M)
            t.AppendLine "  %hb = getelementptr inbounds i8, ptr %tb, i64 " & (TB_OWN + c.VarThreadAt(k))
            t.AppendLine "  %hc = load i64, ptr %hb, align 8"
            t.AppendLine "  %hz = icmp eq i64 %hc, 0"
            t.AppendLine "  %hn = select i1 %hz, i64 1, i64 %hc"
            t.AppendLine "  store i64 %hn, ptr %ha, align 8"
        End If
    End If
    For k = 0 To c.ClassIfaceCount(M) - 1
        t.AppendLine "  %if" & k & " = getelementptr inbounds i8, ptr %o, i64 " & c.IfaceOffset(M, k)
        t.AppendLine "  store ptr getelementptr inbounds (i8, ptr " & Sym(mSym & ".$vt." & c.Module(c.ClassIface(M, k)).SymbolName) & _
            ", i64 16), ptr %if" & k & ", align 8"
    Next
    If HasTerm Then
        If c.Module(M).IsLibrary Then
            t.AppendLine "  %tr = call i32 " & cg.RuntimeSymbol("ObjTrackLibrary") & "(ptr %tb, i64 %oi)"
        Else
            t.AppendLine "  %tr = call i32 " & cg.RuntimeSymbol("ObjTrack") & "(ptr %tb, i64 %oi)"
        End If
    End If
    If mm.FormKind <> "" Then
        ' a form's handlers of its own events are connected to the form itself
        t.AppendLine "  %eself = ptrtoint ptr " & Sym(mSym & ".$ev.@me") & " to i64"
        t.AppendLine "  %ea = call i32 " & cg.RuntimeSymbol("EvAttach") & "(ptr %tb, i64 %oi, i64 %oi, i64 %eself, i64 " & c.EventListOffset(M) & ")"
    End If
    If n > 0 Then
        before = "ok"
        For k = n - 1 To 0 Step -1
            If inits(k) < 0 Then
                t.AppendLine "  %hook = load ptr, ptr " & Sym(mSym & ".$hooks") & ", align 8"
                t.AppendLine "  %nohook = icmp eq ptr %hook, null"
                t.AppendLine "  br i1 %nohook, label %done, label %hooked"
                t.AppendLine "hooked:"
                before = "hooked"
                t.AppendLine "  %si" & k & " = call i32 %hook(ptr %tb, ptr %o)"
            Else
                t.AppendLine "  %si" & k & " = call i32 " & cg.ProcRef(inits(k)) & "(ptr %tb, ptr %o)"
            End If
            t.AppendLine "  %ibad" & k & " = icmp ne i32 %si" & k & ", 0"
            t.AppendLine "  br i1 %ibad" & k & ", label %ifail, label %" & IIfS(k = 0, "done", "init" & (k - 1))
            If ways <> "" Then ways = ways & ", "
            ways = ways & "[ %si" & k & ", %" & before & " ]"
            before = "init" & (k - 1)
            If k > 0 Then t.AppendLine before & ":"
        Next
        t.AppendLine "ifail:"
        t.AppendLine "  %si = phi i32 " & ways
        ' no Terminate for an object whose Initialize failed
        t.AppendLine "  %fl = getelementptr inbounds i8, ptr %o, i64 32"
        t.AppendLine "  store i32 1, ptr %fl, align 8"         ' (after it is the number of its lock)
        If HasTerm Then t.AppendLine "  %un = call i32 " & cg.RuntimeSymbol("ObjUntrack") & "(ptr %tb, i64 %oi)"
        t.AppendLine "  call void @ube.release(ptr %tb, ptr %o)"
        t.AppendLine "  ret i32 %si"
        t.AppendLine "done:"
        cg.NeedObjHelpers
    End If
    t.AppendLine "  store ptr %o, ptr %result, align 8"
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
End Sub

' $fresh: $new, then InitProperties (a class with Persistable = 1). An error in that lets the object go.
Private Sub WriteFresh()
    t.AppendLine "define i32 " & Sym(mSym & ".$fresh") & "(ptr %tb, ptr %result) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %s = call i32 " & Sym(mSym & ".$new") & "(ptr %tb, ptr %result)"
    t.AppendLine "  %bad = icmp ne i32 %s, 0"
    t.AppendLine "  br i1 %bad, label %fail, label %made"
    t.AppendLine "fail:"
    t.AppendLine "  ret i32 %s"
    t.AppendLine "made:"
    t.AppendLine "  %o = load ptr, ptr %result, align 8"
    t.AppendLine "  %oi = ptrtoint ptr %o to i64"
    t.AppendLine "  %b = call i32 " & cg.RuntimeSymbol("KeptBorn") & "(ptr %tb, i64 %oi)"
    t.AppendLine "  %wrong = icmp ne i32 %b, 0"
    t.AppendLine "  br i1 %wrong, label %drop, label %done"
    t.AppendLine "drop:"
    t.AppendLine "  store ptr null, ptr %result, align 8"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %o)"
    t.AppendLine "  ret i32 %b"
    t.AppendLine "done:"
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
    cg.NeedObjHelpers
End Sub

' A component counts its objects: it can be unloaded when there are none (std-lib's SysServe).
Private Sub CountObject(ByVal How As String)
    If Not c.IsComponent Then Exit Sub
    If mm.IsLibrary And mm.ComKind <> 4 Then Exit Sub
    t.AppendLine "  %counted = atomicrmw " & How & " ptr @ube.objects, i64 1 monotonic, align 8"
End Sub

' $terminate: Class_Terminate with the caller's Err kept; an unhandled error or End in it ends the
' program as in an event procedure (vb6-lang/14-interaction-info-errors.md "Err inside Class_Terminate").
Private Sub WriteTerminate()
    Dim b As Long, k As Long
    t.AppendLine "define void " & Sym(mSym & ".$terminate") & "(ptr %tb, ptr %me) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %sv = alloca [6 x i64], align 8"   ' Runtime.ErrSave: TB_ERRBYTES (48)
    t.AppendLine "  %svi = ptrtoint ptr %sv to i64"
    t.AppendLine cg.RoomForTerminate()
    ' its own, then those of what it extends (not inlined: the limit of the stack is another one there)
    b = M
    Do While b >= 0
        If b = M And c.MoreAt(M) > 0 Then
            t.AppendLine "  %hp = getelementptr inbounds i8, ptr " & Sym(mSym & ".$hooks") & ", i64 8"
            t.AppendLine "  %hook = load ptr, ptr %hp, align 8"
            t.AppendLine "  %nohook = icmp eq ptr %hook, null"
            t.AppendLine "  br i1 %nohook, label %unhooked, label %hooked"
            t.AppendLine "hooked:"
            t.AppendLine "  %s" & k & " = call i32 " & cg.RuntimeSymbol("ErrSave") & "(ptr %tb, i64 %svi)"
            t.AppendLine "  %st" & k & " = call i32 %hook(ptr %tb, ptr %me) noinline"
            t.AppendLine "  %se" & k & " = call i32 " & cg.RuntimeSymbol("TerminateEnd") & "(ptr %tb, i32 %st" & k & ", i64 %svi)"
            t.AppendLine "  br label %unhooked"
            t.AppendLine "unhooked:"
            k = k + 1
        ElseIf c.ClassEvent(b, "Class_Terminate") >= 0 Then
            t.AppendLine "  %s" & k & " = call i32 " & cg.RuntimeSymbol("ErrSave") & "(ptr %tb, i64 %svi)"
            t.AppendLine "  %st" & k & " = call i32 " & cg.ProcRef(c.ClassEvent(b, "Class_Terminate")) & "(ptr %tb, ptr %me) noinline"
            t.AppendLine "  %se" & k & " = call i32 " & cg.RuntimeSymbol("TerminateEnd") & "(ptr %tb, i32 %st" & k & ", i64 %svi)"
            k = k + 1
        End If
        b = c.ClassBase(b)
    Loop
    t.AppendLine "  store ptr %sp.limit, ptr %sp.lp, align 8"
    t.AppendLine "  ret void"
    t.AppendLine "}"
End Sub

' $detach and $fields of a class that others extend: the parts of $destroy that theirs call.
Private Sub WriteForHeirs()
    t.AppendLine "define void " & Sym(mSym & ".$detach") & "(ptr %tb, ptr %me) #0 {"
    t.AppendLine "entry:"
    WriteDetachAll "d"
    t.AppendLine "  ret void"
    t.AppendLine "}"
    t.AppendLine "define void " & Sym(mSym & ".$fields") & "(ptr %tb, ptr %me) #0 {"
    t.AppendLine "entry:"
    WriteFreeFields
    t.AppendLine "  ret void"
    t.AppendLine "}"
End Sub

' $destroy: the count reached 0. Terminate (once), release the fields, free the memory.
Private Sub WriteDestroy(ByVal HasTerm As Boolean)
    t.AppendLine "define void " & Sym(mSym & ".$destroy") & "(ptr %tb, ptr %me) #0 {"
    t.AppendLine "entry:"
    t.AppendLine cg.LaterWhenLow()
    If HasTerm Then
        t.AppendLine "  %fl = getelementptr inbounds i8, ptr %me, i64 32"
        t.AppendLine "  %f = load i64, ptr %fl, align 8"
        t.AppendLine "  %f1 = and i64 %f, 1"
        t.AppendLine "  %fresh = icmp eq i64 %f1, 0"
        t.AppendLine "  br i1 %fresh, label %term, label %fields"
        t.AppendLine "term:"
        t.AppendLine "  %f2 = or i64 %f, 1"
        t.AppendLine "  store i64 %f2, ptr %fl, align 8"
        t.AppendLine "  %mi = ptrtoint ptr %me to i64"
        t.AppendLine "  %un = call i32 " & cg.RuntimeSymbol("ObjUntrack") & "(ptr %tb, i64 %mi)"
        ' the object lives while Class_Terminate runs (Me may be passed around in it)
        t.AppendLine "  %rc = getelementptr inbounds i8, ptr %me, i64 8"
        t.AppendLine "  store i64 1, ptr %rc, align 8"
        t.AppendLine "  call void " & Sym(mSym & ".$terminate") & "(ptr %tb, ptr %me)"
        ' a Class_Terminate that kept Me somewhere: the object lives on (terminated; its last
        ' release comes back here and skips Terminate)
        ' the WithEvents variables are disconnected before the count is looked at: until then another
        ' thread's RaiseEvent may still take a count on the object (compiler/DESIGN.md "Events")
        WriteDetachAll "t"
        t.AppendLine "  %left = atomicrmw sub ptr %rc, i64 1 acq_rel, align 8"
        t.AppendLine "  %alone = icmp eq i64 %left, 1"
        t.AppendLine "  br i1 %alone, label %fields, label %kept"
        t.AppendLine "kept:"
        t.AppendLine "  ret void"
        t.AppendLine "fields:"
    End If
    WriteDetachAll "f"
    WriteFreeFields
    If c.HasLocks Then
        t.AppendLine "  %lkp = getelementptr inbounds i8, ptr %me, i64 36"
        t.AppendLine "  %lk = load i32, ptr %lkp, align 4"
        t.AppendLine "  %lkn = icmp eq i32 %lk, 0"
        t.AppendLine "  br i1 %lkn, label %memory, label %lock"
        t.AppendLine "lock:"
        t.AppendLine "  %lks = call i32 " & cg.RuntimeSymbol("ObjLockFree") & "(ptr %tb, i32 %lk)"
        t.AppendLine "  br label %memory"
        t.AppendLine "memory:"
    End If
    CountObject "sub"
    t.AppendLine "  %mfree = ptrtoint ptr %me to i64"
    t.AppendLine "  %sf = call i32 " & cg.RuntimeSymbol("MemFree") & "(ptr %tb, i64 %mfree)"
    t.AppendLine "  ret void"
    t.AppendLine "}"
End Sub

' What the fields hold is given back; the fields of what the class extends last.
Private Sub WriteFreeFields()
    Dim k As Long, w() As String, x() As String
    If c.HeldList(M) = "" Then
        For k = 0 To c.ClassFieldCount(M) - 1
            WriteFreeField k, c.FieldOffset(M, k), c.HeldKind(mm.TypeId(c.FieldNode(M, k)))
        Next
    Else
        ' (a patch: what every object has, whatever the text has now)
        w = Split(c.HeldList(M), "|")
        For k = 0 To UBound(w)
            x = Split(w(k), " ")
            If UBound(x) = 1 Then WriteFreeField k, CLng(x(0)), x(1)
        Next
    End If
    If c.MoreAt(M) > 0 Then
        t.AppendLine "  %mop = getelementptr inbounds i8, ptr %me, i64 " & c.MoreAt(M)
        t.AppendLine "  %mov = load i64, ptr %mop, align 8"
        t.AppendLine "  %moz = icmp eq i64 %mov, 0"
        t.AppendLine "  br i1 %moz, label %nomore, label %more"
        t.AppendLine "more:"
        t.AppendLine "  %moi = ptrtoint ptr %mop to i64"
        t.AppendLine "  %mos = call i32 " & cg.ProcRef(c.NeedRuntime("DebugTalk", "DebugPartsGone")) & "(ptr %tb, i64 %moi)"
        t.AppendLine "  br label %nomore"
        t.AppendLine "nomore:"
    End If
    If c.OwnsEventList(M) Then
        ' a source: its list of connections
        t.AppendLine "  %evme = ptrtoint ptr %me to i64"
        t.AppendLine "  %evf = call i32 " & cg.RuntimeSymbol("EvFree") & "(ptr %tb, i64 %evme, i64 " & c.EventListOffset(M) & ")"
    End If
    If c.ClassBase(M) >= 0 Then t.AppendLine "  call void " & cg.BaseFunction(c.ClassBase(M), ".$fields") & "(ptr %tb, ptr %me)"
End Sub

' What the variable at place off of the object holds is given back; Kind: Compilation.HeldKind. K makes the names unique.
Private Sub WriteFreeField(ByVal k As Long, ByVal off As Long, ByVal Kind As String)
    Dim u As Long, info As String
    If Kind = "-" Then Exit Sub
    t.AppendLine "  %fp" & k & " = getelementptr inbounds i8, ptr %me, i64 " & off
    Select Case Left$(Kind, 1)
    Case "s", "o", "a"
        t.AppendLine "  %fv" & k & " = load ptr, ptr %fp" & k & ", align 8"
        t.AppendLine "  store ptr null, ptr %fp" & k & ", align 8"
        If Kind = "o" Then
            t.AppendLine "  call void @ube.release(ptr %tb, ptr %fv" & k & ")"
            cg.NeedObjHelpers
        Else
            t.AppendLine "  %fi" & k & " = ptrtoint ptr %fv" & k & " to i64"
            t.AppendLine "  %fs" & k & " = call i32 " & cg.RuntimeSymbol(IIfS(Kind = "s", "StrFree", "ArrFree")) & "(ptr %tb, i64 %fi" & k & ")"
        End If
    Case "v"
        t.AppendLine "  %fi" & k & " = ptrtoint ptr %fp" & k & " to i64"
        t.AppendLine "  %fs" & k & " = call i32 " & cg.RuntimeSymbol("VarFree") & "(ptr %tb, i64 %fi" & k & ")"
    Case "u"
        ' a user-defined type: what it holds
        u = c.UdtNamed(Mid$(Kind, 2))
        If u >= 0 Then info = cg.UdtInfoSymbolOf(u) Else info = "null"
        t.AppendLine "  %fi" & k & " = ptrtoint ptr %fp" & k & " to i64"
        t.AppendLine "  %fu" & k & " = ptrtoint ptr " & info & " to i64"
        t.AppendLine "  %fs" & k & " = call i32 " & cg.RuntimeSymbol("UdtFree") & "(ptr %tb, i64 %fi" & k & ", i64 %fu" & k & ")"
    End Select
End Sub

' Get, Let and Set of every Public variable (vb6-lang/02-mechanisms.md "Public variables of classes"):
' Get copies out (a String copied, an object with AddRef); Let and Set take a value they own.
Private Sub WriteAccessors()
    Dim k As Long, fn As Long, fty As Long, off As String, nm As String
    For k = 0 To c.ClassFieldCount(M) - 1
        If c.FieldPublic(M, k) Then
            fn = c.FieldNode(M, k)
            fty = mm.TypeId(fn)
            off = FieldPlace(k)
            nm = c.FieldText(M, k)
            ' ---- Get
            t.AppendLine "define i32 " & Sym(mSym & ".get." & nm) & "(ptr %tb, ptr %me, ptr %result) #0 {"
            t.AppendLine "entry:"
            t.AppendLine "  %fp = " & off
            If IsObj(fty) And (mm.Flags(fn) And DF_NEW) <> 0 Then
                ' As New: the object is made on first use, also when read from outside (other
                ' threads may read it at once: a compare-exchange, the loser's object is released)
                t.AppendLine "  %nslot = alloca ptr, align 8"
                t.AppendLine "  %v0 = load atomic ptr, ptr %fp acquire, align 8"
                t.AppendLine "  %z = icmp eq ptr %v0, null"
                t.AppendLine "  br i1 %z, label %mk, label %have"
                t.AppendLine "mk:"
                t.AppendLine "  store ptr null, ptr %nslot, align 8"
                t.AppendLine "  %ns = call i32 " & cg.NewSymbolOf(fty - TY_CLASS) & "(ptr %tb, ptr %nslot)"
                t.AppendLine "  %nbad = icmp ne i32 %ns, 0"
                t.AppendLine "  br i1 %nbad, label %nfail, label %put"
                t.AppendLine "nfail:"
                t.AppendLine "  ret i32 %ns"
                t.AppendLine "put:"
                If c.OthersCome(fty) And Not mm.IsLibrary Then
                    t.AppendLine "  %nsi = ptrtoint ptr %nslot to i64"
                    t.AppendLine "  %nfr = call i32 " & cg.RuntimeSymbol("ObjFree") & "(ptr %tb, i64 %nsi, i64 " & cg.ForeignInfo(fty) & ")"
                End If
                t.AppendLine "  %nv = load ptr, ptr %nslot, align 8"
                t.AppendLine "  %pair = cmpxchg ptr %fp, ptr null, ptr %nv acq_rel acquire, align 8"
                t.AppendLine "  %won = extractvalue { ptr, i1 } %pair, 1"
                t.AppendLine "  br i1 %won, label %have, label %lost"
                t.AppendLine "lost:"
                t.AppendLine "  call void @ube.release(ptr %tb, ptr %nv)"
                t.AppendLine "  br label %have"
                t.AppendLine "have:"
            End If
            If fty = TY_VARIANT Then
                t.AppendLine "  %fi = ptrtoint ptr %fp to i64"
                t.AppendLine "  %ri = ptrtoint ptr %result to i64"
                t.AppendLine "  %s = call i32 " & cg.RuntimeSymbol("VarCopy") & "(ptr %tb, i64 %ri, i64 %fi)"
                t.AppendLine "  ret i32 %s"
                t.AppendLine "}"
                WriteVariantStore ".let.", off, nm
                WriteVariantStore ".set.", off, nm
                GoTo NextField
            End If
            If c.HasThreads And Not mm.IsLibrary And IrT(fty) <> "i128" And Left$(IrT(fty), 1) <> "[" And Left$(IrT(fty), 1) <> "{" Then
                t.AppendLine "  %v = load atomic " & IrT(fty) & ", ptr %fp monotonic, align 8"
            Else
                t.AppendLine "  %v = load " & IrT(fty) & ", ptr %fp, align 8"
            End If
            If (mm.Flags(fn) And DF_CONTROL) <> 0 Then
                ' a control of a form: the form is loaded first
                t.AppendLine "  %z = icmp eq ptr %v, null"
                t.AppendLine "  br i1 %z, label %load, label %have"
                t.AppendLine "load:"
                t.AppendLine "  %ls = call i32 " & Sym(SlotSymbol(c.ClassBase(M), c.FindSlot(c.ClassBase(M), "Ready", PK_PLAIN))) & "(ptr %tb, ptr %me)"
                t.AppendLine "  %lbad = icmp ne i32 %ls, 0"
                t.AppendLine "  br i1 %lbad, label %lfail, label %loaded"
                t.AppendLine "lfail:"
                t.AppendLine "  ret i32 %ls"
                t.AppendLine "loaded:"
                t.AppendLine "  %v2 = load ptr, ptr %fp, align 8"
                t.AppendLine "  br label %have"
                t.AppendLine "have:"
                t.AppendLine "  %v3 = phi ptr [ %v, %entry ], [ %v2, %loaded ]"
                t.AppendLine "  call void @ube.addref(ptr %v3)"
                t.AppendLine "  store ptr %v3, ptr %result, align 8"
                t.AppendLine "  ret i32 0"
                cg.NeedObjHelpers
            ElseIf fty = TY_STRING Then
                t.AppendLine "  %vi = ptrtoint ptr %v to i64"
                t.AppendLine "  %s = call i32 " & cg.RuntimeSymbol("StrCopy") & "(ptr %tb, i64 %vi, ptr %result)"
                t.AppendLine "  ret i32 %s"
            Else
                If IsObj(fty) Then
                    t.AppendLine "  call void @ube.addref(ptr %v)"
                    cg.NeedObjHelpers
                End If
                t.AppendLine "  store " & IrT(fty) & " %v, ptr %result, align 8"
                t.AppendLine "  ret i32 0"
            End If
            t.AppendLine "}"
            ' ---- Let (Set for an object); a WithEvents variable's Set is written by WriteWithEventsSet
            If Not IsWithEvents(k) Then WriteLetSet fty, off, nm
        End If
        If IsWithEvents(k) Then WriteWithEventsSet k
NextField:
    Next
End Sub

' The Let or Set of a Public Variant variable: it takes over what the Variant at %v holds.
Private Sub WriteVariantStore(ByVal Kind As String, ByVal off As String, ByVal nm As String)
    t.AppendLine "define i32 " & Sym(mSym & Kind & nm) & "(ptr %tb, ptr %me, ptr %v) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %fp = " & off
    t.AppendLine "  %fi = ptrtoint ptr %fp to i64"
    t.AppendLine "  %vi = ptrtoint ptr %v to i64"
    If c.OthersCome(TY_VARIANT) And Not mm.IsLibrary Then t.AppendLine "  %fr = call i32 " & cg.RuntimeSymbol("VarFreed") & "(ptr %tb, i64 %vi)"
    t.AppendLine "  %s = call i32 " & cg.RuntimeSymbol("VarMove") & "(ptr %tb, i64 %fi, i64 %vi)"
    t.AppendLine "  ret i32 %s"
    t.AppendLine "}"
End Sub

' The Let (Set for an object) of a Public variable: it takes a value it owns.
Private Sub WriteLetSet(ByVal fty As Long, ByVal off As String, ByVal nm As String)
    Dim nv As String
    If IsObj(fty) Then
        t.AppendLine "define i32 " & Sym(mSym & ".set." & nm) & "(ptr %tb, ptr %me, ptr %v) #0 {"
    Else
        t.AppendLine "define i32 " & Sym(mSym & ".let." & nm) & "(ptr %tb, ptr %me, " & IrT(fty) & " %v) #0 {"
    End If
    t.AppendLine "entry:"
    t.AppendLine "  %fp = " & off
    If fty = TY_STRING Then
        ' vbNullString given to a Public String variable is stored as "", as in VB6
        t.AppendLine "  %isnull = icmp eq ptr %v, null"
        t.AppendLine "  br i1 %isnull, label %empty, label %store"
        t.AppendLine "empty:"
        t.AppendLine "  %es = alloca i64, align 8"
        t.AppendLine "  %s = call i32 " & cg.RuntimeSymbol("StrAlloc") & "(ptr %tb, i64 0, ptr %es)"
        t.AppendLine "  %sbad = icmp ne i32 %s, 0"
        t.AppendLine "  br i1 %sbad, label %fail, label %gotempty"
        t.AppendLine "fail:"
        t.AppendLine "  ret i32 %s"
        t.AppendLine "gotempty:"
        t.AppendLine "  %ei = load i64, ptr %es, align 8"
        t.AppendLine "  %ep = inttoptr i64 %ei to ptr"
        t.AppendLine "  br label %store"
        t.AppendLine "store:"
        t.AppendLine "  %nv = phi ptr [ %v, %entry ], [ %ep, %gotempty ]"
        t.AppendLine "  %old = load ptr, ptr %fp, align 8"
        t.AppendLine "  store ptr %nv, ptr %fp, align 8"
        t.AppendLine "  %oi = ptrtoint ptr %old to i64"
        t.AppendLine "  %fs = call i32 " & cg.RuntimeSymbol("StrFree") & "(ptr %tb, i64 %oi)"
    ElseIf IsObj(fty) Then
        nv = "%v"
        If c.OthersCome(fty) And Not mm.IsLibrary Then
            nv = "%nv"
            t.AppendLine "  %vs = alloca ptr, align 8"
            t.AppendLine "  store ptr %v, ptr %vs, align 8"
            t.AppendLine "  %vsi = ptrtoint ptr %vs to i64"
            t.AppendLine "  %fr = call i32 " & cg.RuntimeSymbol("ObjFree") & "(ptr %tb, i64 %vsi, i64 " & cg.ForeignInfo(fty) & ")"
            t.AppendLine "  %nv = load ptr, ptr %vs, align 8"
        End If
        t.AppendLine "  %old = load ptr, ptr %fp, align 8"
        t.AppendLine "  store ptr " & nv & ", ptr %fp, align 8"
        t.AppendLine "  call void @ube.release(ptr %tb, ptr %old)"
        cg.NeedObjHelpers
    Else
        t.AppendLine "  store " & IrT(fty) & " %v, ptr %fp, align 8"
    End If
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
End Sub

' ---------------------------------------------------------------- WithEvents (compiler/DESIGN.md "Events")

Private Function IsWithEvents(ByVal k As Long) As Boolean
    IsWithEvents = (mm.Flags(c.FieldNode(M, k)) And DF_WITHEVENTS) <> 0
End Function

' The source class of WithEvents variable k (only called once it is known to be a class with events).
Private Function SourceOf(ByVal k As Long) As Long
    SourceOf = mm.TypeId(c.FieldNode(M, k)) - TY_CLASS
End Function

Private Function TableSym(ByVal k As Long) As String
    TableSym = Sym(mSym & ".$ev." & mm.Text(c.FieldNode(M, k)))
End Function

' Each WithEvents variable W: its class must have events; the table of W's handlers, one entry per event
' of the class in order (W_Event, or null), each checked against its event.
Private Sub WriteHandlerTables()
    Dim k As Long, fn As Long, sc As Long, n As Long
    ' a form's own events: Form_Load and the others
    If mm.FormKind <> "" Then WriteHandlerTable Sym(mSym & ".$ev.@me"), M, mm.FormKind, False
    For k = 0 To c.ClassFieldCount(M) - 1
        If IsWithEvents(k) Then
            fn = c.FieldNode(M, k)
            If Not IsObj(mm.TypeId(fn)) Then
                d.Add mm.FileName, mm.NodeLine(fn), "WithEvents needs a class that has events"
            Else
                sc = SourceOf(k)
                n = c.EventCount(sc)
                If n = 0 Then
                    d.Add mm.FileName, mm.NodeLine(fn), c.Module(sc).ModuleName & " has no events (WithEvents needs a class that has Event)"
                ElseIf c.IsComClass(sc) Then
                    WriteComTable TableSym(k), sc, mm.Text(fn)
                Else
                    WriteHandlerTable TableSym(k), sc, mm.Text(fn), False
                End If
            End If
        ElseIf (mm.Flags(c.FieldNode(M, k)) And DF_CONTROL) <> 0 Then
            ' a control array: every element has the same handlers, which get its Index first
            sc = c.ElementClass(M, mm.Text(c.FieldNode(M, k)))
            If sc >= 0 Then WriteHandlerTable TableSym(k), sc, mm.Text(c.FieldNode(M, k)), True
        End If
    Next
End Sub

' The table Name for the events of class Sc of a type library (SysCom.ComSinkSet reads it): how many handlers, the GUID of the events'
' interface, and of each handler the event's number and the record that Late calls it by.
Private Sub WriteComTable(ByVal Name As String, ByVal Sc As Long, ByVal Prefix As String)
    Dim e As Long, pi As Long, n As Long, s As String, ids() As String, em As SourceModule
    Set em = c.Module(Sc)
    ids = Split(em.ComEventIds, " ")
    For e = 0 To c.EventCount(Sc) - 1
        pi = c.FindProcKind(Prefix & "_" & em.Text(c.EventNode(Sc, e)), M, PK_PLAIN)
        If pi >= 0 Then
            If HandlerFits(pi, em, c.EventNode(Sc, e), False) = 0 Then
                BadHandler pi, em, c.EventNode(Sc, e), c.Module(Sc).ModuleName, False
            Else
                n = n + 1
                s = s & ", { i64, ptr } { i64 " & ids(e) & ", ptr " & cg.HandlerRecord(pi) & " }"
            End If
        End If
    Next
    t.AppendLine Name & " = internal constant { i64, i64, i64, [" & n & " x { i64, ptr }] } { i64 " & n & ", " & GuidParts(em.ComSource) & _
        ", [" & n & " x { i64, ptr }] " & IIfS(n = 0, "zeroinitializer", "[" & Mid$(s, 3) & "]") & " }, align 8"
End Sub

' The table Name: the handlers Prefix_Event of the events of class Sc.
Private Sub WriteHandlerTable(ByVal Name As String, ByVal Sc As Long, ByVal Prefix As String, ByVal Elements As Boolean)
    Dim n As Long, fits As Long, adapter As String, e As Long, pi As Long, s As String, en As Long, em As SourceModule, what As String
    n = c.EventCount(Sc)
    what = c.Module(Sc).ModuleName
    If Sc = M Then what = mm.FormKind
    For e = 0 To n - 1
        en = c.EventNode(Sc, e)
        Set em = c.Module(c.EventModule(Sc, e))
        pi = -1
        If Not c.EventHidden(Sc, e) Then pi = c.FindProcKind(Prefix & "_" & em.Text(en), M, PK_PLAIN)
        ' (a UserControl gets what std-lib's class raises, a variable of its class what itself raises)
        If c.IsControlClass(Sc) Then If c.EventIsOwn(Sc, e) = (Sc = M) Then pi = -1
        ' an empty one is let through, as VB6 (it drops them)
        If pi >= 0 Then If mm.FormKind <> "" And mm.B(c.ProcNode(pi)) = 0 Then pi = -1
        If s <> "" Then s = s & ", "
        fits = 0
        If pi >= 0 Then
            fits = HandlerFits(pi, em, en, Elements)
            If fits = 0 And Not IsNewEvent(em.Text(en), em.ModuleName) Then BadHandler pi, em, en, what, Elements
        End If
        If fits = 1 Then
            s = s & "ptr " & cg.ProcRef(pi)
        ElseIf fits = 2 Then
            adapter = Sym(mSym & ".$ea." & Prefix & "_" & em.Text(en))
            WriteAdapter adapter, pi, em, en, Elements
            s = s & "ptr " & adapter
        Else
            s = s & "ptr null"
        End If
    Next
    ' (-edit: a handler that comes later is written into it)
    t.AppendLine Name & IIfS(c.MoreAt(M) > 0, " = constant", " = internal constant") & " { i64, [" & n & " x ptr] } { i64 " & n & ", [" & n & " x ptr] [" & s & "] }, align 8"
End Sub

' An event that VB6 does not have: a program of VB6 may have a procedure of that name for something else.
Private Function IsNewEvent(ByVal Name As String, ByVal ClassName As String) As Boolean
    IsNewEvent = InStr(" MouseWheel MouseTilt MouseEnter MouseLeave ClipboardChanged ThemeChanged FontsChanged LocaleChanged KeyboardLayoutChanged " & _
        "SessionLocked SessionUnlocked SessionConnected SessionDisconnected SessionEnding ProgramActivated ProgramDeactivated MonitorPower LowMemory " & _
        "NetworkChanged WindowMessage MouseHover MouseCancel ContextMenu Help Move Sizing SizeMoveBegin SizeMoveEnd MenuOpen MenuClose Highlight " & _
        "Cut Copy Paste Undo AppCommand DataReceived DpiChanged CompositorChanged HotKey " & _
        "TouchDown TouchMove TouchUp TouchCancel Zoom Rotate CompositionBegin CompositionChange CompositionEnd ", " " & Name & " ") > 0 Or (Name = "Scroll" And ClassName = "TextBox")
End Function

' Handler Pi of event En of module sm must be a Sub that takes what the event gives: as many parameters, each with the same
' ByVal/ByRef and type (their names may differ); that of a control array gets Index As Integer before them. An event's number that
' is a Long here may be an Integer, as VB6 has it, and one that is a LongLong (a pointer) a Long. 0: it does not fit; 1: it does;
' 2: through an adapter.
Private Function HandlerFits(ByVal Pi As Long, ByVal sm As SourceModule, ByVal En As Long, ByVal Elements As Boolean) As Long
    Dim pn As Long, a As Long, b As Long
    pn = c.ProcNode(Pi)
    If (mm.Flags(pn) And PF_FUNCTION) <> 0 Then Exit Function
    HandlerFits = 1
    a = mm.A(pn): b = sm.A(En)
    If Elements Then
        HandlerFits = 2
        If a = 0 Then HandlerFits = 0: Exit Function
        If mm.TypeId(a) <> TY_INTEGER Or (mm.Flags(a) And PM_BYVAL) <> 0 Or mm.Text3(a) = "optional" Then HandlerFits = 0: Exit Function
        a = mm.NextNode(a)
    End If
    Do While a <> 0 And b <> 0
        If Not SameType(mm.TypeId(a), sm.TypeId(b)) Then
            HandlerFits = 2
            If mm.TypeId(a) = TY_INTEGER And sm.TypeId(b) = TY_LONG Then
                If (mm.Flags(a) And PM_BYVAL) <> 0 Then HandlerFits = 0: Exit Function
            ElseIf mm.TypeId(a) <> TY_LONG Or sm.TypeId(b) <> TY_LONGLONG Then
                HandlerFits = 0: Exit Function
            End If
        End If
        If (mm.Flags(a) And PM_BYVAL) <> (sm.Flags(b) And PM_BYVAL) Or mm.Text3(a) = "optional" Then HandlerFits = 0: Exit Function
        a = mm.NextNode(a): b = sm.NextNode(b)
    Loop
    If a <> 0 Or b <> 0 Then HandlerFits = 0
End Function

' (a class of a type library and its interface are the same to a program)
Private Function SameType(ByVal A As Long, ByVal B As Long) As Boolean
    If IsObj(A) And IsObj(B) Then SameType = c.SameInterface(A - TY_CLASS, B - TY_CLASS) Else SameType = (A = B)
End Function

Private Sub BadHandler(ByVal Pi As Long, ByVal sm As SourceModule, ByVal En As Long, ByVal ClassName As String, ByVal Elements As Boolean)
    d.Add mm.FileName, mm.NodeLine(c.ProcNode(Pi)), mm.Text(c.ProcNode(Pi)) & " does not match the event " & ClassName & "." & sm.Text(En) & _
        " (a Sub with " & IIfS(Elements, "Index As Integer, as it is for a control array, and then ", "") & "the same parameters: as many, the same ByVal/ByRef and types)"
End Sub

' What stands between the event and a handler that takes something else: of a control array the source, an element, is given as its
' own owner, and the handler gets the element's form and its Index; an Integer gets the value of the event's Long and gives it back;
' a Long gets the low half of a pointer.
Private Sub WriteAdapter(ByVal Name As String, ByVal Pi As Long, ByVal sm As SourceModule, ByVal En As Long, ByVal Elements As Boolean)
    Dim a As Long, b As Long, n As Long, k As Long, params As String, args As String, before As TextBuilder, after As TextBuilder, obj As String
    Set before = New TextBuilder
    Set after = New TextBuilder
    obj = "%me"
    a = mm.A(c.ProcNode(Pi)): b = sm.A(En)
    If Elements Then
        obj = "%form": args = ", ptr %ix"
        a = mm.NextNode(a)
        before.AppendLine "  %ix = alloca i16, align 8"
        before.AppendLine "  %fs = alloca ptr, align 8"
        before.AppendLine "  store ptr null, ptr %fs, align 8"
        before.AppendLine "  %mi = ptrtoint ptr %me to i64"
        before.AppendLine "  %s0 = call i32 " & cg.ProcRef(c.NeedRuntime(IIfS(mm.FormKind = "GtkForm", "GtkData", "FormData"), "ElementForm")) & "(ptr %tb, i64 %mi, ptr %ix, ptr %fs)"
        before.AppendLine "  %bad0 = icmp ne i32 %s0, 0"
        before.AppendLine "  br i1 %bad0, label %fail0, label %found"
        before.AppendLine "fail0:"
        before.AppendLine "  ret i32 %s0"
        before.AppendLine "found:"
        before.AppendLine "  %form = load ptr, ptr %fs, align 8"
        before.AppendLine "  %none = icmp eq ptr %form, null"
        before.AppendLine "  br i1 %none, label %gone, label %go"
        before.AppendLine "gone:"
        before.AppendLine "  ret i32 0"
        before.AppendLine "go:"
        cg.NeedObjHelpers
    End If
    Do While b <> 0
        n = n + 1
        If (sm.Flags(b) And PM_BYVAL) <> 0 Then
            params = params & ", " & IrT(sm.TypeId(b)) & " %p" & n
            If mm.TypeId(a) = sm.TypeId(b) Then
                args = args & ", " & IrT(sm.TypeId(b)) & " %p" & n
            Else
                args = args & ", i32 %n" & n
                before.AppendLine "  %n" & n & " = trunc i64 %p" & n & " to i32"
            End If
        ElseIf mm.TypeId(a) = sm.TypeId(b) Then
            params = params & ", ptr %p" & n
            args = args & ", ptr %p" & n
        ElseIf sm.TypeId(b) = TY_LONGLONG Then
            params = params & ", ptr %p" & n
            args = args & ", ptr %n" & n
            before.AppendLine "  %n" & n & " = alloca i32, align 8"
            before.AppendLine "  %v" & n & " = load i32, ptr %p" & n & ", align 8"
            before.AppendLine "  store i32 %v" & n & ", ptr %n" & n & ", align 8"
        Else
            params = params & ", ptr %p" & n
            args = args & ", ptr %n" & n
            k = k + 1
            before.AppendLine "  %n" & n & " = alloca i16, align 8"
            before.AppendLine "  %v" & n & " = load i32, ptr %p" & n & ", align 4"
            before.AppendLine "  %t" & n & " = trunc i32 %v" & n & " to i16"
            before.AppendLine "  store i16 %t" & n & ", ptr %n" & n & ", align 8"
            before.AppendLine "  %x" & n & " = sext i16 %t" & n & " to i32"
            before.AppendLine "  %o" & n & " = icmp ne i32 %x" & n & ", %v" & n
            before.AppendLine "  br i1 %o" & n & ", label %big, label %fits" & n
            before.AppendLine "fits" & n & ":"
            after.AppendLine "  %w" & n & " = load i16, ptr %n" & n & ", align 8"
            after.AppendLine "  %y" & n & " = sext i16 %w" & n & " to i32"
            after.AppendLine "  store i32 %y" & n & ", ptr %p" & n & ", align 4"
        End If
        a = mm.NextNode(a): b = sm.NextNode(b)
    Loop
    t.AppendLine IIfS(c.MoreAt(M) > 0, "define i32 ", "define internal i32 ") & Name & "(ptr %tb, ptr %me" & params & ") #0 {"
    t.AppendLine "entry:"
    t.Append before.ToText()
    t.AppendLine "  %s = call i32 " & cg.ProcRef(Pi) & "(ptr %tb, ptr " & obj & args & ")"
    t.Append after.ToText()
    If Elements Then t.AppendLine "  call void @ube.release(ptr %tb, ptr %form)"
    t.AppendLine "  ret i32 %s"
    If k > 0 Then
        t.AppendLine "big:"
        t.AppendLine "  %sb = call i32 " & cg.RuntimeSymbol("RaiseNumber") & "(ptr %tb, i32 6)"
        If Elements Then t.AppendLine "  call void @ube.release(ptr %tb, ptr %form)"
        t.AppendLine "  ret i32 %sb"
    End If
    t.AppendLine "}"
End Sub

' In $destroy: every connected WithEvents variable is disconnected (it keeps its object, which the
' fields part releases). Pre makes the labels unique.
Private Sub WriteDetachAll(ByVal Pre As String)
    Dim k As Long, sc As Long, x As String, n As Long
    For k = 0 To c.ClassFieldCount(M) - 1
        If IsWithEvents(k) And IsObj(mm.TypeId(c.FieldNode(M, k))) Then
            sc = SourceOf(k)
            If c.EventCount(sc) > 0 Then
                ' (not k: a patch has other variables, and this must be as it was)
                x = Pre & "w" & n: n = n + 1
                t.AppendLine "  %" & x & "p = getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(M, k)
                t.AppendLine "  %" & x & "v = load ptr, ptr %" & x & "p, align 8"
                t.AppendLine "  %" & x & "z = icmp eq ptr %" & x & "v, null"
                t.AppendLine "  br i1 %" & x & "z, label %" & x & "done, label %" & x & "det"
                t.AppendLine x & "det:"
                t.AppendLine "  %" & x & "i = ptrtoint ptr %" & x & "v to i64"
                t.AppendLine "  %" & x & "m = ptrtoint ptr %me to i64"
                t.AppendLine "  %" & x & "t = ptrtoint ptr " & TableSym(k) & " to i64"
                If c.IsComClass(sc) Then
                    t.AppendLine "  %" & x & "s = call i32 " & SinkSet() & "(ptr %tb, i64 0, i64 %" & x & "m, i64 %" & x & "t)"
                Else
                t.AppendLine "  %" & x & "s = call i32 " & cg.RuntimeSymbol("EvDetach") & "(ptr %tb, i64 %" & x & "i, i64 %" & _
                    x & "m, i64 %" & x & "t, i64 " & c.EventListOffset(sc) & ")"
                End If
                t.AppendLine "  br label %" & x & "done"
                t.AppendLine x & "done:"
            End If
        End If
    Next
    If c.ClassBase(M) >= 0 Then t.AppendLine "  call void " & cg.BaseFunction(c.ClassBase(M), ".$detach") & "(ptr %tb, ptr %me)"
End Sub

Private Function SinkSet() As String
    SinkSet = cg.ProcRef(c.NeedRuntime("SysCom", "ComSinkSet"))
End Function

' The same for a class of a type library: std-lib connects the new object and disconnects the old one. %v has the variable's interface.
Private Sub WriteComEventsSet(ByVal k As Long)
    t.AppendLine "define i32 " & Sym(mSym & ".set." & mm.Text(c.FieldNode(M, k))) & "(ptr %tb, ptr %me, ptr %v) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %fp = getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(M, k)
    t.AppendLine "  %mi = ptrtoint ptr %me to i64"
    t.AppendLine "  %vi = ptrtoint ptr %v to i64"
    t.AppendLine "  %tab = ptrtoint ptr " & TableSym(k) & " to i64"
    t.AppendLine "  %s = call i32 " & SinkSet() & "(ptr %tb, i64 %vi, i64 %mi, i64 %tab)"
    t.AppendLine "  %bad = icmp ne i32 %s, 0"
    t.AppendLine "  br i1 %bad, label %fail, label %ok"
    t.AppendLine "fail:"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %v)"
    t.AppendLine "  ret i32 %s"
    t.AppendLine "ok:"
    t.AppendLine "  %old = load ptr, ptr %fp, align 8"
    t.AppendLine "  store ptr %v, ptr %fp, align 8"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %old)"
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
End Sub

' Set of WithEvents variable k, also the Set slot of a Public one: (tb, me, the new object, owned). The
' object's class must be the variable's own (error 459, the variable keeps what it had); the old
' source is disconnected, the new one connected at the end of its list, the old one released.
Private Sub WriteWithEventsSet(ByVal k As Long)
    Dim fn As Long, sc As Long, off As Long, lo As Long
    fn = c.FieldNode(M, k)
    If Not IsObj(mm.TypeId(fn)) Then Exit Sub
    sc = SourceOf(k)
    If c.EventCount(sc) = 0 Then Exit Sub
    cg.NeedObjHelpers
    If c.IsComClass(sc) Then WriteComEventsSet k: Exit Sub
    off = c.FieldOffset(M, k)
    lo = c.EventListOffset(sc)
    cg.NeedClassInfo sc
    t.AppendLine "define i32 " & Sym(mSym & ".set." & mm.Text(fn)) & "(ptr %tb, ptr %me, ptr %v) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %fp = getelementptr inbounds i8, ptr %me, i64 " & off
    t.AppendLine "  %mi = ptrtoint ptr %me to i64"
    t.AppendLine "  %tab = ptrtoint ptr " & TableSym(k) & " to i64"
    t.AppendLine "  %isnull = icmp eq ptr %v, null"
    t.AppendLine "  br i1 %isnull, label %swap, label %check"
    t.AppendLine "check:"
    If c.ClassExtended(sc) Then
        ' or a class that extends it
        t.AppendLine "  %cast = alloca i64, align 8"
        t.AppendLine "  %ci0 = ptrtoint ptr %v to i64"
        t.AppendLine "  %ci1 = ptrtoint ptr " & Sym(c.Module(sc).SymbolName & ".$ci") & " to i64"
        t.AppendLine "  %ci2 = call i32 " & cg.RuntimeSymbol("ObjCast") & "(ptr %tb, i64 %ci0, i64 %ci1, ptr %cast)"
        t.AppendLine "  %ci3 = load i64, ptr %cast, align 8"
        t.AppendLine "  %same = icmp ne i64 %ci3, 0"
    Else
        t.AppendLine "  %vt = load ptr, ptr %v, align 8"
        t.AppendLine "  %cip = getelementptr inbounds i8, ptr %vt, i64 -16"
        t.AppendLine "  %ci = load ptr, ptr %cip, align 8"
        t.AppendLine "  %same = icmp eq ptr %ci, " & Sym(c.Module(sc).SymbolName & ".$ci")
    End If
    t.AppendLine "  br i1 %same, label %swap, label %bad"
    t.AppendLine "bad:"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %v)"
    t.AppendLine "  %sb = call i32 " & cg.RuntimeSymbol("RaiseNumber") & "(ptr %tb, i32 459)"
    t.AppendLine "  ret i32 %sb"
    t.AppendLine "swap:"
    t.AppendLine "  %old = load ptr, ptr %fp, align 8"
    t.AppendLine "  %oz = icmp eq ptr %old, null"
    t.AppendLine "  br i1 %oz, label %put, label %det"
    t.AppendLine "det:"
    t.AppendLine "  %oi = ptrtoint ptr %old to i64"
    t.AppendLine "  %sd = call i32 " & cg.RuntimeSymbol("EvDetach") & "(ptr %tb, i64 %oi, i64 %mi, i64 %tab, i64 " & lo & ")"
    t.AppendLine "  br label %put"
    t.AppendLine "put:"
    t.AppendLine "  store ptr %v, ptr %fp, align 8"
    t.AppendLine "  br i1 %isnull, label %done, label %att"
    t.AppendLine "att:"
    t.AppendLine "  %vi = ptrtoint ptr %v to i64"
    t.AppendLine "  %sa = call i32 " & cg.RuntimeSymbol("EvAttach") & "(ptr %tb, i64 %vi, i64 %mi, i64 %tab, i64 " & lo & ")"
    t.AppendLine "  %abad = icmp ne i32 %sa, 0"
    t.AppendLine "  br i1 %abad, label %afail, label %done"
    t.AppendLine "afail:"
    ' out of memory: the variable is left empty
    t.AppendLine "  store ptr null, ptr %fp, align 8"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %v)"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %old)"
    t.AppendLine "  ret i32 %sa"
    t.AppendLine "done:"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %old)"
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
End Sub
