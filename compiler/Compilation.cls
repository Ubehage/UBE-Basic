VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Compilation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One run of the compiler: the modules and every module-level name in them. It is filled in one
' thread (CollectDeclarations) and only read afterwards, so code generators on several threads can
' share it.
Option Explicit

Public ProjectName As String
Public TargetLinux As Boolean
Public Bare As Boolean                 ' a program without an operating system (compiler/DESIGN.md "Programs without an operating system"): a raw file (TargetLinux too),
Public Efi As Boolean                  ' or a UEFI program (Bare too)
Public MainHasAsm As Boolean           ' its Main has an Asm block
Public ThreadBytes As Long             ' the size of all PerThread variables
Public OwnThreadBytes As Long          ' where each thread has all of the program's: the size of those, which come first
Public HasLocks As Boolean             ' LookForLocks
Public HasThreads As Boolean           ' LookForLocks: the program starts threads
Public HadAbilities As String          ' of a patch: what the program that runs was made for
Public HasControls As Boolean          ' it has UserControls
Private Const OWN_CONTROL As String = "UserControl"      ' the FormKind of their modules
Private Const OWN_PAGE As String = "PropertyPage"        ' and that of a property page's
Private Const OWN_DOC As String = "UserDocument"         ' and of a document's
Public ComLevel As Long                ' LookForCom: 0 the program has nothing to do with COM; 1 a variable may hold an object of another
                                       ' program; 2 other programs may call its objects too
Public NeedsCom As Boolean             ' something that was made gets or asks objects as COM has them (CodeGen.NeedCom)
Public ComAtStart As Boolean           ' LookForCom: what the program declares may need COM, which is made ready before Main
Public OwnPerThread As Boolean         ' each thread has its own copy of all the program's module variables (ProjectFile.ThreadsApart)
Public OutOfProcess As Boolean         ' (IsComponent too) it is a program of its own, not a library
Public IsLive As Boolean               ' it shows its controls to the IDE's designer (Driver, -live)
Public IsComponent As Boolean          ' a library is made, whose Public classes others use (ComServer)
Public LooksAtStart As Boolean         ' LookForCom: a font or picture may go to an object of another program or come from one (FarLooks)
Public CreatesByName As Boolean        ' LookForCom: the program calls CreateObject or GetObject
Public HasPages As Boolean             ' LookForCom: property pages can be opened (compiler/DESIGN.md "Property pages")
Public DebugBytes As Long             ' the size of the debugger's map
Private mDebugAt() As Long            ' and where the lines of each module start in it
Public LockCheck As Boolean            ' the option -locks: std-lib looks whether anything happens under one of its locks
Public DebugBuild As Boolean           ' the option -debug: Debug.Print writes and Debug.Assert looks
Public Edits As Boolean                ' the option -edit: its code can be changed while it runs (compiler/DESIGN.md "Changing code in break mode")
Public Shapes As String                ' of a patch: the classes of the program as it runs (ShapeText), "" else; and which patch it is
Public PatchNumber As Long
Public ShapeFault As String            ' why the changed classes do not fit the objects that exist
Public Places As String                ' for that: "|number of the module:place:bytes|..." in the debugger's map
Public Moved As String                 ' (the option -moved: lines "source file<tab>from-to>new ...") and how the lines moved since, "|number of the module=from-to>new ...|..."
Public ThreadFrees As String           ' ",procedure,...": those that free the PerThread variables of the modules in the program (CodeGen),
Public HadThreadFrees As String        ' and in a program that is changed those that it has
Public ConsoleProgram As Boolean
Public DefaultsTakeArgs As Boolean      ' a class of the program has a default member with parameters
Public Project As ProjectFile
Private mLooks As Boolean               ' LookForCom: the program names a font or a picture
Private Const NEW_ABILITIES As String = "it uses COM now, and was made without it|it uses COM now, and was made without it|it gives fonts or pictures to other programs now, and was made without that|" & _
    "it creates objects by name now, and was made without that|it opens property pages now, and was made without them|it locks objects now, and was made without that|" & _
    "it starts threads now, and was made for one"      ' FitTo: one reason for each of Abilities
Private mHasCom As Boolean              ' it has classes and constants of type libraries (compiler/DESIGN.md "References")

Private mMod() As SourceModule
Private mModInternal() As Boolean
Public CheckOnly As Boolean             ' nothing is made: of the library only the project's copies are looked at
Public CheckLibrary As Boolean          ' with CheckOnly: it is the library that is checked, all of it
Public HasCopies As Boolean             ' the project has copies of procedures of the library (compiler/DESIGN.md "Library copies"):
Private mCopyMark() As Long             ' of each procedure: 1 a changed copy, 2 another version of one of the library's that calls changed helpers
Private mCopyFrom() As Long             ' and which of the library's it stands for;
Private mCopyOf() As Long               ' what the project's own calls of it reach,
Private mVersionOf() As Long            ' and those in such another version
Private mCopiedNames As String          ' "|text|move|": the members of classes that have one, and "|" of a default member
' The functions whose names are words of VB6's language: no variable, constant or member of an Enum of the program has the name of one (CheckNames;
' vb6-lang/measure/m169-variable-names). It may have that of any other procedure, the library's (owner, 2026-12-29) or the program's own (as VB6:
' m173-own-names): the nearest definition is meant. (AddressOf, the 33rd of those words, is none of a function.)
Private Const KEPT_NAMES As String = _
    " instr instrb strcomp len lenb lbound ubound abs sgn int fix cbool cbyte ccur cdate cdbl cdec cint clng csng cstr cvar cverr array date " & _
    "string input inputb seek doevents spc tab "
Private mAddedNames As String               ' "|left|asca|": the procedures that the program has variables named after
Private mOnlyVars As Boolean                ' FindVar: a public procedure of the same name does not count (FindMeant)
Private mMdiForm As Long                    ' the variable that is the project's MDI form, and 1; 0: there is none
Private mModCount As Long

' procedures and Declares
Private mProcName() As String
Private mProcModule() As Long
Private mProcNode() As Long
Private mProcIsDeclare() As Boolean
Private mProcPublic() As Boolean
Private mProcKind() As Long       ' PK_*: a property's Get, Let or Set may share one name
Private mProcCount As Long
' The procedures and variables whose names have the same number (NameSlot) form a list, in the order they were added; -1 ends it.
Private Const SLOTS As Long = 4096
Private mProcHead() As Long
Private mProcTail() As Long
Private mProcChain() As Long
Private mVarHead() As Long
Private mVarTail() As Long
Private mVarChain() As Long
' The modules by their names, in the same way (FindModule).
Private mModName() As String           ' in small letters
Private mModHead() As Long
Private mModTail() As Long
Private mModChain() As Long

' module variables and constants
Private mVarName() As String
Private mVarModule() As Long
Private mVarNode() As Long
Private mVarPublic() As Boolean
Private mVarIsConst() As Boolean
Private mVarThreadAt() As Long         ' PlaceThreadVars: per variable, where a PerThread one is in the thread's own part of its block
Private mVarThreadSize() As Long       ' and its size
Private mVarSym() As String           ' the symbol when it is not Module.Name (a Static local), else ""
Private mVarCount As Long

' classes (indexed by module; see "classes" below)
Private Const OBJ_HEADER As Long = 40
Private Const MAX_SIZE As Long = 2147483647   ' the largest Type or object (as an array: 2 GB)
Private Const MAX_FIXLEN As Long = 536870911  ' the longest String * n: 1 GB of characters
Private mClassReady As Boolean

' What of std-lib goes into the program (compiler/DESIGN.md "Only what is used"): kinds of wants
Private Const WANT_PROC As Long = 1, WANT_CLASS As Long = 2, WANT_MODULE As Long = 3, WANT_SLOT As Long = 4, WANT_NAMED As Long = 5, WANT_COM As Long = 6
Private mProcWanted() As Boolean
Private mProcNext() As Long             ' the next procedure of the module's list of those still to be made, or -1
Private mPendFirst() As Long
Private mPendLast() As Long
Private mClassWanted() As Boolean
Private mClassNamed() As Boolean     ' asked for with TypeOf, Set and so on; without mClassWanted there is never an object of it
Private mClassPending() As Boolean
Private mModWanted() As Boolean
Private mDebugMade() As Boolean       ' the module's tables for the debugger are made (also when no code of it is wanted, only a variable or constant)
Private mSlotCalled() As Boolean        ' per slot: called through the vtable of a variable of that class
Private mHad() As Boolean               ' a patch (-edit, compiler/DESIGN.md "Changing code in break mode"): the program has the module of std-lib as
Private mHadProc() As Boolean           ' it would be made now, with these procedures: it is not made again, unless something new of it is wanted
Private mHadClass() As Boolean
Private mHadAny As Boolean
Private mNodesRead() As Long
Private mHadLate As String
Private mHadText As String
Private mClassFirstField() As Long
Private mClassFieldCount() As Long
Private mClassFirstSlot() As Long
Private mClassSlotCount() As Long
Private mClassFirstIface() As Long
Private mClassIfaceCount() As Long
Private mClassDefault() As String      ' per class: the name of its default member, or ""
Private mClassImplemented() As Boolean ' per class: another class implements it
Private mClassBase() As Long           ' per class (compiler/DESIGN.md "Inheritance"): the module of the class it extends, or -1
Private mInner() As Long               ' per class: of what forms see of a UserControl the class of its own module, else -1
Private mClassExtended() As Boolean    ' per class: another class extends it
Private mClassBuilt() As Boolean
Private mIfaceStart() As Long          ' per class: where its first interface's vtable pointer sits
Private mSlotFriend() As Boolean       ' per slot: a Friend member of a class of std-lib, or one it hides (Hides)
Private mEventHidden() As Boolean      ' per event of a class: hidden (Hides)
Private mHasFaces As Boolean
Private mFaceOf() As Long              ' per module: of a class that others see the module with its table for them, else -1 (LinkFaces)
Private mWhole As Boolean              ' all of std-lib is made (-whole)
Private mEventModule() As Long         ' per event: the module that declares it
Private mAsksPrevious As Boolean       ' App.PrevInstance is named (LookForPrevious)
Private mClassEnum() As String         ' per class: the name of the member that gives its enumerator, or ""
Private mObjectClass As Long           ' std-lib's class Object: the type of As Object
Private mClassLet() As Long            ' per class: its $defaultlet (Parser.AddDefaultLet), or -1
Private mFieldName() As String
Private mFieldModule() As Long
Private mFieldNode() As Long
Private mFieldPublic() As Boolean
Private mFieldCount As Long
Private mSlotName() As String
Private mSlotKind() As Long
Private mSlotProc() As Long
Private mSlotField() As Long
Private mSlotCount As Long
Private mIfaceModule() As Long
Private mIfaceNode() As Long
Private mIfaceCount As Long
Private mFieldOffset() As Long         ' per field (global index): its offset in the object
Private mClassSize() As Long
Private mMoreAt() As Long              ' -edit (see "a class that is changed"): per class, where an object keeps the variables that it got later; 0: it cannot get any,
Private mHeld() As String              ' the variables that every object has, "place kind|place kind|"; "": those of the text,
Private mVtSlots() As Long             ' and how many members its vtable has
Private mOldProcs() As String          ' the event procedures that it had, "|name|name|"
Private mFieldPart() As String         ' per field: the patch that brought it, or ""
Private mSlotGone() As String          ' per slot: the symbol of a member that the class no longer has, or ""
Private mSlotAdded() As Boolean        ' and it is not in the vtable
Private mClassFirstEvent() As Long     ' events (compiler/DESIGN.md "Events"): per class, its first in mEventNode
Private mClassEventCount() As Long
Private mHomeAt() As Long              ' per class whose members are carried, where each thread has its own windows: where the number of its thread is
Private mEventListOffset() As Long     ' per class with events: where the address of its list of connections is
Private mEventNode() As Long           ' the ND_EVENT of each event, the events of a class together in order
Private mEventCount As Long

' ---- user-defined types (compiler/DESIGN.md "User-defined types"): one entry per Type block
Private mUdtName() As String           ' lower case
Private mUdtModule() As Long
Private mUdtNode() As Long             ' its ND_TYPE
Private mUdtPublic() As Boolean
Private mUdtSize() As Long
Private mUdtAlign() As Long
Private mUdtLen() As Long          ' Len of the Type: VB6's packed size (00-foundations.md)
Private mUdtState() As Long            ' layout: 0 not yet, 1 being worked out, 2 done
Private mUdtFirstMember() As Long
Private mUdtMemberCount() As Long
Private mUdtHolds() As Long            ' what it holds anywhere inside: 1 a String, 2 an object, 4 anything to free, 8 a String * n
Private mUdtCount As Long
Private mMemNode() As Long             ' per member (global index): its ND_DIM in the Type's module
Private mMemOffset() As Long
Private mMemCount As Long

' ---- Enums: one entry per Enum block; its members are module constants with DF_ENUM
Private mEnumName() As String          ' lower case
Private mEnumModule() As Long
Private mEnumNode() As Long            ' its ND_ENUM
Private mEnumPublic() As Boolean
Private mEnumCount As Long

' ---- fixed-length Strings: String * n is the type TY_FIXSTR + its index here (ResolveTypes)
Private mFixLen() As Long
Private mFixCount As Long

' ---- AddImplicits: the module and procedure looked at
Private mImMod As SourceModule
Private mImIndex As Long
Private mImProc As Long
Private mImKnown As String             ' the names the procedure has so far, as "|a|b|"
Private mImFirst As Long               ' the ND_DIMs made for it
Private mImLast As Long
Private mImDiag As Diagnostics

Private Sub Class_Initialize()
    ReDim mMod(0 To 15): ReDim mModInternal(0 To 15)
    Dim k As Long
    ReDim mProcHead(0 To SLOTS - 1): ReDim mProcTail(0 To SLOTS - 1): ReDim mProcChain(0 To 255)
    ReDim mVarHead(0 To SLOTS - 1): ReDim mVarTail(0 To SLOTS - 1): ReDim mVarChain(0 To 255)
    ReDim mModHead(0 To SLOTS - 1): ReDim mModTail(0 To SLOTS - 1): ReDim mModChain(0 To 15): ReDim mModName(0 To 15)
    For k = 0 To SLOTS - 1
        mProcHead(k) = -1
        mVarHead(k) = -1
        mModHead(k) = -1
    Next
    ReDim mProcName(0 To 255): ReDim mProcModule(0 To 255): ReDim mProcNode(0 To 255)
    ReDim mProcIsDeclare(0 To 255): ReDim mProcPublic(0 To 255): ReDim mProcKind(0 To 255)
    ReDim mVarName(0 To 255): ReDim mVarModule(0 To 255): ReDim mVarNode(0 To 255)
    ReDim mVarPublic(0 To 255): ReDim mVarIsConst(0 To 255): ReDim mVarSym(0 To 255)
    ReDim mUdtName(0 To 15): ReDim mUdtModule(0 To 15): ReDim mUdtNode(0 To 15): ReDim mUdtPublic(0 To 15)
    ReDim mUdtSize(0 To 15): ReDim mUdtAlign(0 To 15): ReDim mUdtLen(0 To 15): ReDim mUdtState(0 To 15)
    ReDim mUdtFirstMember(0 To 15): ReDim mUdtMemberCount(0 To 15)
    ReDim mMemNode(0 To 63): ReDim mMemOffset(0 To 63)
    ReDim mEnumName(0 To 15): ReDim mEnumModule(0 To 15): ReDim mEnumNode(0 To 15): ReDim mEnumPublic(0 To 15)
    ReDim mFixLen(0 To 15)
End Sub

' ---------------------------------------------------------------- modules

' (Module has its name already, and keeps it)
Public Function AddModule(ByVal Module As SourceModule, ByVal Internal As Boolean) As Long
    Dim k As Long
    If mModCount > UBound(mMod) Then
        ReDim Preserve mMod(0 To mModCount * 2 + 1)
        ReDim Preserve mModInternal(0 To mModCount * 2 + 1)
        ReDim Preserve mModName(0 To mModCount * 2 + 1)
        ReDim Preserve mModChain(0 To mModCount * 2 + 1)
    End If
    Set mMod(mModCount) = Module
    mModName(mModCount) = LCase$(Module.ModuleName)
    k = NameSlot(mModName(mModCount))
    If mModHead(k) < 0 Then mModHead(k) = mModCount Else mModChain(mModTail(k)) = mModCount
    mModTail(k) = mModCount
    mModChain(mModCount) = -1
    If Module.ComKind <> 0 Then mHasCom = True
    If Module.ComKind = 3 Then mHasFaces = True
    mModInternal(mModCount) = Internal
    AddModule = mModCount
    mModCount = mModCount + 1
End Function

Public Property Get ModuleCount() As Long
    ModuleCount = mModCount
End Property

Public Property Get Module(ByVal i As Long) As SourceModule
    Set Module = mMod(i)
End Property

' Name has the mark of a name that only std-lib may give (VBA.Left$ in a program with a Left$ of its own): takes it off.
Private Function StdOnly(ByRef Name As String) As Boolean
    If Left$(Name, 1) <> STD_MARK Then Exit Function
    Name = Mid$(Name, 2)
    StdOnly = True
End Function

' Name may be "^library^name", which means only that library's: gives the library and leaves the name.
Private Function TakeLibrary(ByRef Name As String) As String
    Dim k As Long
    If Left$(Name, 1) <> COM_MARK Then Exit Function
    k = InStr(2, Name, COM_MARK)
    TakeLibrary = LCase$(Mid$(Name, 2, k - 2))
    Name = Mid$(Name, k + 1)
End Function

' The levels a lookup of Name from FromModule goes through: 1 the program's modules, 2 std-lib, 3 the type libraries in the order of
' their Reference= lines. Library: the one that Name is marked with (it is taken off).
Private Sub Levels(ByRef Name As String, ByVal FromModule As Long, ByRef First As Long, ByRef Last As Long, ByRef Library As String)
    First = 1
    Last = 2
    If StdOnly(Name) Then First = 2: Exit Sub
    If mHasCom Or HasCopies Then
        Library = TakeLibrary(Name)
        If Library = OWN_LIB Then Library = "": Last = 1: Exit Sub
        If Library <> "" Then First = 3: Last = 3: Exit Sub
        Last = 3
    End If
    If mMod(FromModule).IsLibrary Then First = 2: Last = 2
End Sub

' Module M is one of level Pass (Levels).
Private Function AtLevel(ByVal M As Long, ByVal Pass As Long, ByRef Library As String) As Boolean
    If mMod(M).ComKind = 0 Then
        If Pass < 3 Then AtLevel = (mMod(M).IsLibrary = (Pass = 2))
    ElseIf Pass = 3 Then
        If Library = "" Then
            AtLevel = mMod(M).ComShown
        Else
            AtLevel = (mMod(M).ComLib = Library)
            If Not AtLevel And mMod(M).ComHosts Then AtLevel = (mMod(M).ComLib & "ctl" = Library)
        End If
    End If
End Function

' Code in FromModule means class M by a name with the library Library ("": without one): a control's name is that of what forms have; only with
' the name of a library that a Reference= line names it is the object itself. (For what ComTypes writes it always is.)
Private Function RightFace(ByVal M As Long, ByVal FromModule As Long, ByRef Library As String) As Boolean
    RightFace = True
    If mMod(FromModule).ComKind <> 0 Then RightFace = (mMod(M).ComKind <> 5): Exit Function
    If mMod(M).ComHosted Then
        RightFace = mMod(M).ComNamed And mMod(M).ComLib = Library
    ElseIf mMod(M).ComKind = 5 Then
        If mMod(M).ComNamed Then RightFace = (mMod(M).ComLib <> Library)
    End If
End Function

' The program implements an interface of a type library.
Public Property Get HasFaces() As Boolean
    HasFaces = mHasFaces
End Property

' Class M is one of a type library: its objects are of other programs.
Public Function IsComClass(ByVal M As Long) As Boolean
    IsComClass = (mMod(M).ComKind = 2)
End Function

' A variable of the type Ty can hold an object of another program, and threads of this one can have forms: then it matters to which thread the object belongs
' (SysCross.KeepFree).
Public Function OthersCome(ByVal Ty As Long) As Boolean
    If TargetLinux Or ComLevel < 2 Or Not Carries Then Exit Function
    If Ty = TY_VARIANT Then OthersCome = True: Exit Function
    If Not IsClassType(Ty) Then Exit Function
    OthersCome = (Ty - TY_CLASS = ObjectClass) Or IsComClass(Ty - TY_CLASS)
End Function

' The same, or what the program implements of one.
Public Function IsOutside(ByVal M As Long) As Boolean
    IsOutside = (mMod(M).ComKind = 2 Or mMod(M).ComKind = 3)
End Function

' Every class that users of the component see gets its module with the functions for them (ComServer).
Public Sub LinkFaces()
    Dim i As Long, k As Long
    ReDim mFaceOf(0 To mModCount)
    For i = 0 To mModCount - 1
        mFaceOf(i) = -1
    Next
    If Not IsComponent Then Exit Sub
    For i = 0 To mModCount - 1
        If mMod(i).ComKind = 3 And mMod(i).ComOwn Then
            k = FindClass(COM_MARK & OWN_LIB & COM_MARK & Left$(mMod(i).ComName, Len(mMod(i).ComName) - 1), i)
            If k >= 0 Then mFaceOf(k) = i
        End If
    Next
End Sub

' The module with the table that others call class M by, or -1: they do not see it.
Public Property Get FaceOf(ByVal M As Long) As Long
    FaceOf = mFaceOf(M)
End Property

' The module Name that ComServer or ComTypes wrote for class M of the component.
Public Function MadeFor(ByVal M As Long, ByVal Mark As String) As Long
    Dim i As Long
    MadeFor = -1
    For i = 0 To mModCount - 1
        If mMod(i).ComOwn Then If mMod(i).ComName = LCase$(mMod(M).ModuleName) & Mark Then MadeFor = i: Exit Function
    Next
End Function

' Objects of the classes A and B have the same interface.
Public Function SameInterface(ByVal A As Long, ByVal B As Long) As Boolean
    SameInterface = (A = B)
    If mMod(A).ComKind = 2 And mMod(B).ComKind = 2 And mMod(A).ComIid <> "" Then SameInterface = (mMod(A).ComIid = mMod(B).ComIid)
End Function

' Library.Name, where Library is one the program has a Reference= line for: the marked name, or "" when it has nothing of that name.
Private Function LibraryName(ByVal Library As String, ByVal Name As String, ByVal M As Long) As String
    Dim amb As Boolean, t As String
    t = COM_MARK & Library & COM_MARK & Name
    If FindIn(False, t, M, amb) >= 0 Then LibraryName = t: Exit Function
    If FindIn(True, t, M, amb) >= 0 Then LibraryName = t: Exit Function
    If FindEnum(t, M, amb) >= 0 Then LibraryName = t: Exit Function
    If FindClass(t, M) >= 0 Then LibraryName = t: Exit Function
    If FindUdt(t, M, amb) >= 0 Then LibraryName = t
End Function

Public Function PlainName(ByVal Name As String) As String
    PlainName = Name
    If StdOnly(PlainName) Then Exit Function
End Function

' Takes UBECore. (std-lib's own name), VBA., VB., VBRUN., stdole., SysInfoLib., StdFormat. and MSBind. (components that are built in) and the project's own name away
' before other names, once all declarations are known: every later step sees plain names. Where the program has something of the name, a
' library's name gets STD_MARK, and one of the project the name of its module, as a local may have that name too. A program that uses the
' qualifier's name for something of its own keeps it.
Public Sub DropQualifiers()
    Dim i As Long, n As Long, a As Long, mm As SourceModule, own As String, k As Long, q As Long, M As Long, t As String
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If Not mm.IsLibrary Then
            own = ""
            For n = 1 To mm.NodeCount - 1
                If mm.Kind(n) = ND_MEMBER Then
                    a = mm.A(n)
                    If a <> 0 Then
                        If mm.Kind(a) = ND_NAME Then
                            q = QualifierKind(mm.Text(a), i, own)
                            If q = 1 Then
                                M = ProgramModuleOf(mm.Text(n), i)
                                If M >= 0 Then If mMod(M).IsClass Then M = -1
                                If M >= 0 Then mm.Text(a) = mMod(M).ModuleName Else mm.MakeName n
                            ElseIf q = 3 Then
                                If PredefinedConst(mm.Text(n), t, k) Then
                                    mm.MakeName n
                                    If ProgramHas(mm.Text(n), i, own) Then mm.Text(n) = STD_MARK & mm.Text(n)
                                End If
                            ElseIf q = 2 And LCase$(mm.Text(a)) = "vbrun" And InVbrunNamed(mm.Text(n)) Then
                                ' the module of std-lib (VBRUN.vbCancel is another than VBA's)
                            ElseIf q = 2 And LCase$(mm.Text(a)) = "vb" And LCase$(mm.Text(n)) = "global" Then
                                ' (VB.Global.Screen is VB.Screen; the node around this one comes later)
                                mm.MakeName n: mm.Text(n) = "VB"
                            ElseIf q = 2 And LCase$(mm.Text(a)) = "vba" And LCase$(mm.Text(n)) = "width" Then
                                ' the Width statement as a procedure: only VBA. reaches it
                                mm.MakeName n: mm.Text(n) = "@Width"
                            ElseIf q = 4 Then
                                t = LibraryName(mm.Text(a), mm.Text(n), i)
                                If t <> "" Then mm.MakeName n: mm.Text(n) = t
                            ElseIf q = 2 Then
                                mm.MakeName n
                                If LCase$(mm.Text(n)) = "array" Or ProgramHas(mm.Text(n), i, own) Then mm.Text(n) = STD_MARK & mm.Text(n)
                            End If
                        End If
                    End If
                End If
                k = InStr(mm.TypeText(n), ".")
                If k > 0 Then
                    q = QualifierKind(Left$(mm.TypeText(n), k - 1), i, own)
                    If q = 1 Or q = 2 Then
                        t = Mid$(mm.TypeText(n), k + 1)
                        If q = 2 And InStr(t, ".") = 0 Then
                            If ProgramHas(t, i, own) Then t = STD_MARK & t
                        End If
                        mm.TypeText(n) = t
                    ElseIf q = 4 Then
                        t = LibraryName(Left$(mm.TypeText(n), k - 1), Mid$(mm.TypeText(n), k + 1), i)
                        If t <> "" Then mm.TypeText(n) = t
                    End If
                End If
            Next
        End If
    Next
End Sub

' VBRUN has a constant Name.
Private Function InVbrunNamed(ByVal Name As String) As Boolean
    Dim M As Long
    M = FindModule("VBRUN", -1)
    If M >= 0 Then InVbrunNamed = (FindVarInModule(Name, M) >= 0)
End Function

' 1: the project's name, 2: a library's, 4: a type library's, 3: the module that VBA has for the constants that the compiler knows itself, 0: another name, or the program has something of that name.
Private Function QualifierKind(ByVal Name As String, ByVal M As Long, ByRef Own As String) As Long
    Dim i As Long
    Name = LCase$(Name)
    Select Case Name
    Case "ubecore", "vba", "vb", "vbrun", "stdole", "sysinfolib", "stdformat", "msbind": QualifierKind = 2
    Case LCase$(ProjectName): QualifierKind = 1
    Case "constants": QualifierKind = 3
    Case Else
        If mHasCom Then
            For i = 0 To mModCount - 1
                If mMod(i).ComShown Then
                    If mMod(i).ComLib = Name Then QualifierKind = 4: Exit For
                    If mMod(i).ComHosts Then If mMod(i).ComLib & "ctl" = Name Then QualifierKind = 4: Exit For
                End If
            Next
        End If
        If QualifierKind = 0 Then Exit Function
    End Select
    If ProgramHas(Name, M, Own) Then QualifierKind = 0
End Function

' The program has something named Name that code in module M sees. Own: the names of the module's variables, constants and
' parameters, its procedures' too, gathered at the first call.
Private Function ProgramHas(ByVal Name As String, ByVal M As Long, ByRef Own As String) As Boolean
    Dim n As Long, i As Long, amb As Boolean, mm As SourceModule, tb As TextBuilder
    If Own = "" Then
        Set mm = mMod(M)
        Set tb = New TextBuilder
        tb.Append "|"
        For n = 1 To mm.NodeCount - 1
            If mm.Kind(n) = ND_DIM Or mm.Kind(n) = ND_PARAM Then tb.Append LCase$(mm.Text(n)) & "|"
        Next
        Own = tb.ToText()
    End If
    ProgramHas = True
    If InStr(Own, "|" & LCase$(Name) & "|") > 0 Then Exit Function
    If ProgramModuleOf(Name, M) >= 0 Then Exit Function
    i = FindModule(Name, M)
    If i >= 0 Then If Not mMod(i).IsLibrary Then Exit Function
    i = FindClass(Name, M)
    If i >= 0 Then If Not mMod(i).IsLibrary Then Exit Function
    i = FindEnum(Name, M, amb)
    If i >= 0 Then If Not mMod(mEnumModule(i)).IsLibrary Then Exit Function
    i = FindUdt(Name, M, amb)
    If i >= 0 Then If Not mMod(mUdtModule(i)).IsLibrary Then Exit Function
    ProgramHas = False
End Function

' The program's standard module whose variable, constant or procedure Name code in module M sees, or -1.
Private Function ProgramModuleOf(ByVal Name As String, ByVal M As Long) As Long
    Dim i As Long, amb As Boolean
    ProgramModuleOf = -1
    i = FindVar(Name, M, amb)
    If i >= 0 Then
        i = mVarModule(i)
    Else
        i = FindProc(Name, M, amb)
        If i >= 0 Then i = mProcModule(i)
    End If
    If i < 0 Then Exit Function
    If Not mMod(i).IsLibrary Then ProgramModuleOf = i
End Function

' The module named Name that code in FromModule sees, or -1. A program's code looks in the program's
' modules first, so its own module hides a std-lib module of the same name; std-lib's code (and
' FromModule -1, the compiler's own calls) sees std-lib's modules only.
Public Function FindModule(ByVal Name As String, ByVal FromModule As Long) As Long
    Dim i As Long, pass As Long, first As Long, last As Long, head As Long
    Name = LCase$(Name)
    first = 1
    last = 2
    If HasCopies And Left$(Name, 3) = COM_MARK & OWN_LIB & COM_MARK Then
        Name = Mid$(Name, 4): last = 1          ' (the program's: NamesInCopies)
    ElseIf FromModule < 0 Or StdOnly(Name) Then
        first = 2
    ElseIf mMod(FromModule).IsLibrary Then
        first = 2
    End If
    head = mModHead(NameSlot(Name))
    For pass = first To last
        i = head
        Do While i >= 0
            If mModName(i) = Name Then If mMod(i).IsLibrary = (pass = 2) Then FindModule = i: Exit Function
            i = mModChain(i)
        Loop
    Next
    FindModule = -1
End Function

' The index of module Cm.
Public Function IndexOfModule(ByVal Cm As SourceModule) As Long
    Dim i As Long
    For i = 0 To mModCount - 1
        If mMod(i) Is Cm Then IndexOfModule = i: Exit Function
    Next
    IndexOfModule = -1
End Function

' Two modules of one name in the program, or in std-lib (VB6 refuses a second module of a name).
Public Sub CheckModuleNames(ByVal Diag As Diagnostics)
    Dim i As Long, j As Long
    For i = 1 To mModCount - 1
        For j = 0 To i - 1
            If mMod(i).IsLibrary = mMod(j).IsLibrary And LCase$(mMod(i).ModuleName) = LCase$(mMod(j).ModuleName) Then
                Diag.Add mMod(i).FileName, 0, "the name " & mMod(i).ModuleName & " is given to two modules"
                Exit For
            End If
        Next
    Next
End Sub

' May code in module FromModule see the public names of module M?
Public Function Visible(ByVal M As Long, ByVal FromModule As Long) As Boolean
    If M = FromModule Then Visible = True: Exit Function
    If mModInternal(M) Then
        Visible = mMod(FromModule).IsLibrary
    Else
        Visible = True
    End If
End Function

' ---------------------------------------------------------------- declarations

' Records every module-level procedure, Declare, variable and constant. Reports names declared twice
' in one module.
Public Sub CollectDeclarations(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, mm As SourceModule
    Dim kind As Long, taken As Boolean
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        n = mm.A(mm.RootNode)
        Do While n <> 0
            If mm.CopyNode > 0 Then If mm.IsCopied(n) Then If AddCopy(mm, i, n) Then GoTo NextOne
            Select Case mm.Kind(n)
            Case ND_PROC, ND_DECLARE
                kind = ProcKindOf(mm, n)
                ' a property may have a Get, a Let and a Set of one name; any other name once
                If kind = PK_PLAIN Then
                    taken = NameUsed(mm.Text(n), i)
                Else
                    taken = FindProcKind(mm.Text(n), i, kind) >= 0 Or FindVarInModule(mm.Text(n), i) >= 0 _
                        Or FindFieldIn(i, mm.Text(n)) >= 0 Or FindProcKind(mm.Text(n), i, PK_PLAIN) >= 0
                End If
                If taken Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the name " & mm.Text(n) & " is declared twice in this module"
                Else
                    AddProc mm.Text(n), i, n, (mm.Kind(n) = ND_DECLARE), (mm.Flags(n) And PF_PUBLIC) <> 0, kind
                    If mm.Kind(n) = ND_PROC Then CollectStatics mm, i, n, mm.B(n)
                End If
            Case ND_DIM
                If NameUsed(mm.Text(n), i) Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the name " & mm.Text(n) & " is declared twice in this module"
                ElseIf mm.IsClass And mm.Text2(n) <> "const" Then
                    AddField mm.Text(n), i, n, (mm.Flags(n) And DF_PUBLIC) <> 0
                Else
                    If mm.IsClass And (mm.Flags(n) And DF_PUBLIC) <> 0 Then
                        Diag.Add mm.FileName, mm.NodeLine(n), "a class cannot have a Public Const"
                    End If
                    AddVar mm.Text(n), i, n, (mm.Flags(n) And DF_PUBLIC) <> 0, (mm.Text2(n) = "const")
                End If
            Case ND_TYPE
                If TypeNameUsed(mm.Text(n), i) Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the name " & mm.Text(n) & " is declared twice in this module"
                Else
                    AddUdt mm, i, n, Diag
                End If
            Case ND_ENUM
                If TypeNameUsed(mm.Text(n), i) Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the name " & mm.Text(n) & " is declared twice in this module"
                Else
                    AddEnum mm, i, n, Diag
                End If
            End Select
NextOne:
            n = mm.NextNode(n)
        Loop
    Next
    If Diag.Count = 0 Then CheckEnums Diag
    If Diag.Count = 0 Then CheckNames Diag
    If Diag.Count = 0 Then CheckMdi Diag
    If Diag.Count = 0 Then AddPredeclared
End Sub

' Item Node of module M is from the project's copies: a changed procedure gets a place of its own beside the library's. False: it is something new, which
' only the copies know.
Private Function AddCopy(ByVal mm As SourceModule, ByVal M As Long, ByVal Node As Long) As Boolean
    Dim k As Long
    HasCopies = True
    Select Case mm.Kind(Node)
    Case ND_DIM
        mm.Flags(Node) = mm.Flags(Node) And Not DF_PUBLIC
    Case ND_DECLARE
        mm.Flags(Node) = mm.Flags(Node) And Not PF_PUBLIC
    Case ND_PROC
        mm.Flags(Node) = mm.Flags(Node) Or PF_COPY
        If Right$(mm.Text(Node), 1) = STD_MARK Then mm.Flags(Node) = mm.Flags(Node) And Not (PF_PUBLIC Or PF_FRIEND): Exit Function
        k = FindProcKind(mm.Text(Node), M, ProcKindOf(mm, Node))
        If k < 0 Then Exit Function
        ' (attributes that the copy may have lost)
        mm.Flags(Node) = mm.Flags(Node) Or (mm.Flags(mProcNode(k)) And (PF_DEFAULT Or PF_NEWENUM Or PF_ARGNEEDED))
        AddProc mm.Text(Node) & STD_MARK, M, Node, False, (mm.Flags(Node) And PF_PUBLIC) <> 0, ProcKindOf(mm, Node)
        MarkCopy mProcCount - 1, 1, k
        CollectStatics mm, M, Node, mm.B(Node)
        AddCopy = True
    End Select
End Function

Private Sub MarkCopy(ByVal P As Long, ByVal Mark As Long, ByVal Original As Long)
    ReDim Preserve mCopyMark(0 To mProcCount)
    ReDim Preserve mCopyFrom(0 To mProcCount)
    mCopyMark(P) = Mark
    mCopyFrom(P) = Original
End Sub

' What a call of procedure Pi reaches from the project's own code and from a copy (InVersion False), or from another version of a procedure of the library.
Public Function CopyFor(ByVal Pi As Long, ByVal InVersion As Boolean) As Long
    CopyFor = Pi
    If Pi < 0 Or Pi > UBound(mCopyOf) Then Exit Function
    If InVersion Then CopyFor = mVersionOf(Pi) Else CopyFor = mCopyOf(Pi)
End Function

' The project has a changed copy of procedure Pi.
Public Function IsChanged(ByVal Pi As Long) As Boolean
    If Pi >= 0 And Pi <= UBound(mCopyOf) Then If mCopyOf(Pi) <> Pi Then IsChanged = (mCopyMark(mCopyOf(Pi)) = 1)
End Function

' Procedure Pi is another version of one of the library's: the same text, but it calls the project's helpers.
Public Function IsVersion(ByVal Pi As Long) As Boolean
    If HasCopies Then If Pi <= UBound(mCopyMark) Then IsVersion = (mCopyMark(Pi) = 2)
End Function

' A member of a class with this name (small letters; "": a default member) is another one for the project.
Public Function CopiedName(ByVal Name As String) As Boolean
    If HasCopies Then CopiedName = InStr(mCopiedNames, "|" & Name & "|") > 0
End Function

Public Property Get CopiedNames() As String
    CopiedNames = mCopiedNames
End Property

' When all names are known: the versions of the library's procedures through which the project's calls reach a changed helper, one that the project
' cannot call itself. A changed procedure that it can call is for its own calls alone, so nothing is needed for that.
Public Sub MakeVersions()
    Dim i As Long, n As Long, k As Long, e As Long, mm As SourceModule, last As Long, w As String, total As Long, member As Boolean, x As Long, q As Long
    Dim head() As Long, chain() As Long, nm() As String, inProc() As Long, isMem() As Boolean, count As Long, list() As Long, first As Long, seen() As Boolean
    If Not HasCopies Then Exit Sub
    total = mProcCount
    ReDim list(0 To 2 * total): ReDim seen(0 To total)
    ReDim Preserve mCopyMark(0 To total): ReDim Preserve mCopyFrom(0 To total)
    For i = 0 To total - 1
        If mCopyMark(i) = 1 Then If IsHelper(mCopyFrom(i)) Then list(n) = mCopyFrom(i): n = n + 1
    Next
    If n > 0 Then
        ' which procedure of the library says which name
        ReDim head(0 To SLOTS - 1): ReDim chain(0 To 4095): ReDim nm(0 To 4095): ReDim inProc(0 To 4095): ReDim isMem(0 To 4095)
        For i = 0 To total - 1
            Set mm = mMod(mProcModule(i))
            If mm.IsLibrary And mm.ComKind = 0 And Not mProcIsDeclare(i) And Not mm.IsCopied(mProcNode(i)) And Left$(mProcName(i), 1) <> "$" _
                And mProcName(i) <> "class_initialize" And mProcName(i) <> "class_terminate" Then
                last = mm.NodeCount - 1
                If mm.NextNode(mProcNode(i)) > mProcNode(i) Then last = mm.NextNode(mProcNode(i)) - 1
                For k = mProcNode(i) + 1 To last
                    w = ""
                    member = False
                    Select Case mm.Kind(k)
                    Case ND_NAME, ND_ADDRESSOF: w = mm.Text(k)
                    Case ND_MEMBER: w = mm.Text(k): member = True
                    Case ND_LIBPROC: w = mm.Text2(k): member = True
                    End Select
                    If w <> "" Then
                        count = count + 1
                        If count > UBound(nm) Then
                            e = 2 * count
                            ReDim Preserve chain(0 To e): ReDim Preserve nm(0 To e): ReDim Preserve inProc(0 To e): ReDim Preserve isMem(0 To e)
                        End If
                        nm(count) = LCase$(w): inProc(count) = i: isMem(count) = member
                        e = NameSlot(nm(count))
                        chain(count) = head(e): head(e) = count
                    End If
                Next
            End If
        Next
    End If
    first = n                                   ' (list: the changed helpers, then the procedures that get another version)
    k = 0
    Do While k < n
        x = list(k)
        e = head(NameSlot(mProcName(x)))
        Do While e <> 0
            q = inProc(e)
            If nm(e) = mProcName(x) And q <> x And Not seen(q) Then
                If mProcModule(q) = mProcModule(x) Or (isMem(e) And mMod(mProcModule(x)).IsClass) Or (mProcPublic(x) And Not mMod(mProcModule(x)).IsClass) Then
                    seen(q) = True
                    list(n) = q: n = n + 1
                End If
            End If
            e = chain(e)
        Loop
        k = k + 1
    Loop
    For k = first To n - 1
        q = list(k)
        Set mm = mMod(mProcModule(q))
        AddProc mProcName(q) & STD_MARK & STD_MARK, mProcModule(q), mProcNode(q), False, mProcPublic(q), mProcKind(q)
        MarkCopy mProcCount - 1, 2, q
    Next
    ReDim Preserve mCopyMark(0 To mProcCount): ReDim Preserve mCopyFrom(0 To mProcCount)
    ReDim mCopyOf(0 To mProcCount): ReDim mVersionOf(0 To mProcCount)
    For i = 0 To mProcCount
        mCopyOf(i) = i: mVersionOf(i) = i
    Next
    ' (a changed procedure counts for the project before the other version of its original, and in the versions only as a helper)
    For i = total To mProcCount - 1
        mCopyOf(mCopyFrom(i)) = i: mVersionOf(mCopyFrom(i)) = i
    Next
    mCopiedNames = "|"
    For i = 0 To mProcCount - 1
        If mCopyMark(i) = 1 Then
            mCopyOf(mCopyFrom(i)) = i
            If IsHelper(mCopyFrom(i)) Then mVersionOf(mCopyFrom(i)) = i
        End If
        If mCopyMark(i) <> 0 Then
            If mMod(mProcModule(i)).IsClass Then
                w = mProcName(mCopyFrom(i))
                If InStr(mCopiedNames, "|" & w & "|") = 0 Then mCopiedNames = mCopiedNames & w & "|"
                If w = LCase$(mClassDefault(mProcModule(i))) And InStr(mCopiedNames, "||") = 0 Then mCopiedNames = "|" & mCopiedNames
            End If
        End If
    Next
End Sub

' Procedure P of the library is one that no program can call: a helper.
Private Function IsHelper(ByVal P As Long) As Boolean
    Dim M As Long, j As Long
    M = mProcModule(P)
    IsHelper = Not mProcPublic(P) Or mModInternal(M) Or (mMod(M).Flags(mProcNode(P)) And PF_FRIEND) <> 0
    If IsHelper Or Not mMod(M).IsClass Then Exit Function
    j = FindSlot(M, mMod(M).Text(mProcNode(P)), mProcKind(P))
    If j >= 0 Then IsHelper = Not SlotSeen(M, j, -1)
End Function

' Names in the copies that the library does not have, but the program: they get its mark, so that every lookup goes to the program's modules.
Public Sub NamesInCopies()
    Dim i As Long, p As Long, n As Long, last As Long, mm As SourceModule, locals As String, w As String, amb As Boolean, t As String, v As String, ty As Long
    If Not HasCopies Then Exit Sub
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If mm.CopyNode > 0 Then
            p = mm.A(mm.RootNode)
            Do While p <> 0
                If mm.Kind(p) = ND_PROC And mm.IsCopied(p) Then
                    last = mm.CopyEnd - 1
                    If mm.NextNode(p) > p And mm.NextNode(p) < mm.CopyEnd Then last = mm.NextNode(p) - 1
                    locals = "|me|" & LCase$(mm.Text(p)) & "|"
                    For n = p + 1 To last
                        If mm.Kind(n) = ND_DIM Or mm.Kind(n) = ND_PARAM Then locals = locals & LCase$(mm.Text(n)) & "|"
                    Next
                    For n = p + 1 To last
                        If mm.Kind(n) = ND_NAME Or (mm.Kind(n) = ND_ADDRESSOF And mm.Text2(n) = "") Then
                            w = LCase$(mm.Text(n))
                            If InStr(locals, "|" & w & "|") = 0 And Not NameUsed(w, i) And Left$(w, 1) <> STD_MARK And Left$(w, 1) <> COM_MARK Then
                                t = COM_MARK & OWN_LIB & COM_MARK & mm.Text(n)
                                If FindProc(w, i, amb) < 0 And FindVar(w, i, amb) < 0 And FindModule(w, i) < 0 And FindEnum(w, i, amb) < 0 And Not PredefinedConst(w, v, ty) _
                                    And FindPropertyKind(w, i, PK_LET, amb) < 0 And FindPropertyKind(w, i, PK_SET, amb) < 0 Then
                                    If FindProc(t, i, amb) >= 0 Or FindVar(t, i, amb) >= 0 Or FindModule(t, i) >= 0 Or FindPropertyKind(t, i, PK_LET, amb) >= 0 Or FindPropertyKind(t, i, PK_SET, amb) >= 0 Then mm.Text(n) = t
                                End If
                            End If
                        End If
                    Next
                End If
                p = mm.NextNode(p)
            Loop
        End If
    Next
End Sub

' In a debug build every Declare that the program calls (but not one with a ParamArray) gets a hidden procedure "$declare.Name" that calls it, for the Immediate window. It takes what the
' Declare does, but for As Any a LongPtr: the value (parameter "$1.val", ByVal As Any) or the address ("$1.ref"); ".wide" after it: of a Declare Unicode.
Public Sub AddDeclareCalls()
    Dim i As Long, k As Long, p As Long, total As Long, found As Boolean, wanted() As Boolean, mm As SourceModule, w As String, before As String
    total = mProcCount
    ReDim wanted(0 To total)
    For i = 0 To mModCount - 1
        If Debugged(i) Then
            Set mm = mMod(i)
            For k = 1 To mm.TokCount - 1
                If mm.TokKind(k) = TK_IDENT Then
                    p = mProcHead(NameSlot(LCase$(mm.TokText(k))))
                    Do While p >= 0
                        If mProcIsDeclare(p) Then
                            If Not wanted(p) Then
                                If mProcName(p) = LCase$(mm.TokText(k)) Then
                                    before = LCase$(mm.TokText(k - 1))
                                    If before <> "sub" And before <> "function" Then wanted(p) = True: found = True
                                End If
                            End If
                        End If
                        p = mProcChain(p)
                    Loop
                End If
            Next
        End If
    Next
    If Not found Then Exit Sub
    For i = 0 To total - 1
        If wanted(i) Then If Debugged(mProcModule(i)) Then AddDeclareCall mMod(mProcModule(i)), mProcModule(i), mProcNode(i)
    Next
End Sub

Private Sub AddDeclareCall(ByVal Mm As SourceModule, ByVal M As Long, ByVal Decl As Long)
    Dim pr As Long, p As Long, q As Long, a As Long, x As Long, y As Long, n As Long, lastParam As Long, lastArg As Long, args As Long, nm As String, isAny As Boolean
    p = Mm.A(Decl)
    Do While p <> 0
        If (Mm.Flags(p) And PM_PARAMARRAY) <> 0 Then Exit Sub
        p = Mm.NextNode(p)
    Loop
    pr = Mm.NewNode(ND_PROC, Mm.NodeLine(Decl))
    nm = "$declare." & Mm.Text(Decl)
    Mm.Text(pr) = nm
    Mm.Flags(pr) = Mm.Flags(Decl) And PF_FUNCTION
    Mm.TypeId(pr) = Mm.TypeId(Decl)
    Mm.TypeText(pr) = Mm.TypeText(Decl)
    p = Mm.A(Decl)
    Do While p <> 0
        n = n + 1
        isAny = (Mm.Text2(p) = "any")
        q = Mm.NewNode(ND_PARAM, Mm.NodeLine(Decl))
        x = Mm.NewNode(ND_NAME, Mm.NodeLine(Decl))
        If isAny Then
            Mm.Text(q) = "$" & n & IIf((Mm.Flags(p) And PM_BYVAL) <> 0, ".val", ".ref") & IIf((Mm.Flags(Decl) And PF_UNICODE) <> 0, ".wide", "")
            Mm.Flags(q) = PM_BYVAL
            Mm.TypeId(q) = TY_LONGLONG
        Else
            Mm.Text(q) = "$" & n
            Mm.Flags(q) = Mm.Flags(p)
            Mm.TypeId(q) = Mm.TypeId(p)
            Mm.TypeText(q) = Mm.TypeText(p)
            Mm.Text3(q) = Mm.Text3(p)
            Mm.A(q) = Mm.A(p)
        End If
        Mm.Text(x) = Mm.Text(q)
        If isAny And (Mm.Flags(p) And PM_BYVAL) = 0 Then
            y = Mm.NewNode(ND_BYVAL, Mm.NodeLine(Decl))
            Mm.A(y) = x
            x = y
        End If
        a = Mm.NewNode(ND_ARG, Mm.NodeLine(Decl))
        Mm.A(a) = x
        If n = 1 Then Mm.A(pr) = q: args = a Else Mm.NextNode(lastParam) = q: Mm.NextNode(lastArg) = a
        lastParam = q: lastArg = a
        p = Mm.NextNode(p)
    Loop
    y = Mm.NewNode(ND_NAME, Mm.NodeLine(Decl))
    Mm.Text(y) = Mm.Text(Decl)
    If (Mm.Flags(Decl) And PF_FUNCTION) = 0 Then
        x = Mm.NewNode(ND_CALL, Mm.NodeLine(Decl))
        Mm.A(x) = y
        Mm.B(x) = args
    Else
        If args <> 0 Then
            x = Mm.NewNode(ND_INDEX, Mm.NodeLine(Decl))
            Mm.A(x) = y
            Mm.B(x) = args
            y = x
        End If
        x = Mm.NewNode(ND_ASSIGN, Mm.NodeLine(Decl))
        a = Mm.NewNode(ND_NAME, Mm.NodeLine(Decl))
        Mm.Text(a) = nm
        Mm.A(x) = a
        Mm.B(x) = y
    End If
    Mm.B(pr) = x
    p = Mm.A(Mm.RootNode)
    Do While Mm.NextNode(p) <> 0
        p = Mm.NextNode(p)
    Loop
    Mm.NextNode(p) = pr
    AddProc nm, M, pr, False, False, PK_PLAIN
End Sub

' A class with VB_PredeclaredId = True has an object of its own name, a Public variable As New that is made at its first use
' (01-language.md "VB_Name, VB_GlobalNameSpace, ..."). Its symbol is no name a program can write.
Private Sub AddPredeclared()
    Dim i As Long, n As Long, mm As SourceModule
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If mm.IsClass And mm.Predeclared Then
            n = mm.NewNode(ND_DIM, 0)
            mm.Text(n) = mm.ModuleName
            mm.Flags(n) = DF_PUBLIC Or DF_MODULE Or DF_NEW
            mm.TypeId(n) = TY_CLASS + i
            AddVar mm.ModuleName, i, n, True, False
            mVarSym(mVarCount - 1) = mm.SymbolName & ".$self"
            If LCase$(mm.FormKind) = "mdiform" Then mMdiForm = mVarCount
        End If
    Next
End Sub

' The variable that is the project's MDI form, which its MDI children stand in; -1 when it has none.
Public Property Get MdiForm() As Long
    MdiForm = mMdiForm - 1
End Property

' A project has one MDI form at most.
Private Sub CheckMdi(ByVal Diag As Diagnostics)
    Dim i As Long, first As Long
    first = -1
    For i = 0 To mModCount - 1
        If LCase$(mMod(i).FormKind) = "mdiform" Then
            If first < 0 Then first = i Else Diag.Add mMod(i).FileName, 1, "a project has one MDI form, and " & mMod(first).ModuleName & " is it already"
        End If
    Next
End Sub

' Code of the program in module FromModule means std-lib's predeclared object Name of module M: it has no module, class or
' procedure of that name itself.
Private Function SelfSeen(ByVal M As Long, ByVal Name As String, ByVal FromModule As Long) As Boolean
    Dim i As Long, amb As Boolean
    If mMod(M).IsLibrary = mMod(FromModule).IsLibrary Then SelfSeen = True: Exit Function
    If FindModule(Name, FromModule) <> M Then Exit Function
    i = FindIn(True, Name, FromModule, amb)
    If i >= 0 Then
        If Not mMod(mProcModule(i)).IsLibrary Then Exit Function
    End If
    SelfSeen = True
End Function

' No variable, constant or member of an Enum of the program has a name of KEPT_NAMES (01-language.md "Identifiers and type characters"), and in a
' Function or Property Get no local or parameter has its name: that is its result. Free are the members of Types. Notes the names of procedures that
' variables have (mAddedNames).
Private Sub CheckNames(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, k As Long, mm As SourceModule, free() As Boolean, w As String, what As String, added As String, p As Long, last As Long
    added = "|varptr|strptr|objptr|atomicadd|atomicexchange|atomiccompareexchange|"
    mAddedNames = "|"
    For i = 0 To mProcCount - 1
        k = mProcModule(i)
        If mMod(k).IsLibrary Then
            If (mMod(k).Flags(mProcNode(i)) And PF_FUNCTION) <> 0 Then
                If Not (mMod(k).IsClass Or mModInternal(k) Or Not mProcPublic(i) Or mMod(k).ComKind <> 0) Then added = added & mProcName(i) & "|"
            End If
        Else
            added = added & mProcName(i) & "|"
        End If
    Next
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If Not mm.IsLibrary Then
            ReDim free(0 To mm.NodeCount)
            For n = 1 To mm.NodeCount - 1
                Select Case mm.Kind(n)
                Case ND_TYPE
                    k = mm.A(n)
                    Do While k <> 0
                        free(k) = True
                        k = mm.NextNode(k)
                    Loop
                End Select
            Next
            For n = 1 To mm.NodeCount - 1
                If mm.Kind(n) = ND_DIM And Not free(n) And (mm.Flags(n) And DF_CONTROL) = 0 Then       ' (a control may, as VB6: BuildClass)
                    w = LCase$(mm.Text(n))
                    If w <> "" Then
                        If InStr(added, "|" & w & "|") > 0 Then If InStr(mAddedNames, "|" & w & "|") = 0 Then mAddedNames = mAddedNames & w & "|"
                        If InStr(KEPT_NAMES, " " & w & " ") > 0 Then
                            what = "a variable"
                            If (mm.Flags(n) And DF_ENUM) <> 0 Then
                                what = "a member of an Enum"
                            ElseIf mm.Text2(n) = "const" Then
                                what = "a constant"
                            End If
                            Diag.Add mm.FileName, mm.NodeLine(n), mm.Text(n) & " is a function; " & what & " cannot have the same name"
                        End If
                    End If
                End If
            Next
            p = mm.A(mm.RootNode)
            Do While p <> 0
                If mm.Kind(p) = ND_PROC Then
                    If (mm.Flags(p) And PF_FUNCTION) <> 0 Then
                        w = LCase$(mm.Text(p))
                        last = mm.NodeCount - 1
                        If mm.NextNode(p) > p Then last = mm.NextNode(p) - 1
                        For n = p + 1 To last
                            If mm.Kind(n) = ND_DIM Or mm.Kind(n) = ND_PARAM Then
                                If LCase$(mm.Text(n)) = w Then Diag.Add mm.FileName, mm.NodeLine(n), "the name " & mm.Text(n) & " is declared twice: here it is the function's result"
                            End If
                        Next
                    End If
                End If
                p = mm.NextNode(p)
            Loop
        End If
    Next
End Sub

' A parameter may have the name of a function (owner, 2026-12-29). Where only the function can be meant it is the function, else the parameter. In a
' procedure that needs both, the parameter gets STD_MARK after its name, for the procedure alone (PM_BESIDE): the function keeps its name, and all
' that knows functions by their names stays as it is.
Public Sub PartNames()
    Dim i As Long, n As Long, p As Long, mm As SourceModule
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If Not mm.IsLibrary Then
            n = mm.A(mm.RootNode)
            Do While n <> 0
                If mm.Kind(n) = ND_PROC Then
                    p = mm.A(n)
                    Do While p <> 0
                        If IsCallable(mm.Text(p), i) Then
                            If PartIn(mm, mm.B(n), p, LCase$(mm.Text(p)), False) Then
                                mm.Flags(p) = mm.Flags(p) Or PM_BESIDE
                                PartIn mm, mm.B(n), p, LCase$(mm.Text(p)), True
                            End If
                        End If
                        p = mm.NextNode(p)
                    Loop
                End If
                n = mm.NextNode(n)
            Loop
        End If
    Next
    If Len(mAddedNames) > 1 Then NamesBeside
End Sub

' A variable or constant may have the name of a procedure (CheckNames). The nearest definition is what the name means where it can be meant; where only
' the procedure can, or where it is the nearer one, the name gets a mark: PROC_MARK, or STD_MARK when the library alone has one.
Private Sub NamesBeside()
    Dim i As Long, p As Long, n As Long, a As Long, last As Long, mm As SourceModule, where As SourceModule, node As Long
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If Not mm.IsLibrary Then
            p = mm.A(mm.RootNode)
            Do While p <> 0
                If mm.Kind(p) = ND_PROC Then
                    last = mm.NodeCount - 1
                    If mm.NextNode(p) > p Then last = mm.NextNode(p) - 1
                    For n = p + 1 To last
                        a = 0
                        Select Case mm.Kind(n)
                        Case ND_NAME: a = n
                        Case ND_INDEX, ND_CALL, ND_CALLNEW, ND_MEMBER: a = mm.A(n)
                        End Select
                        If a <> 0 Then
                            If mm.Kind(a) = ND_NAME Then
                                If InStr(mAddedNames, "|" & LCase$(mm.Text(a)) & "|") > 0 Then
                                    FindMeant mm, i, p, last, LCase$(mm.Text(a)), where, node
                                    If node > 0 Then
                                        If a = n Then
                                            If OtherType(mm, a, where, node) Then mm.Text(a) = ProcMark(mm.Text(a), i) & mm.Text(a)
                                        ElseIf IsTheFunction(mm, n, where, node) Then
                                            mm.Text(a) = ProcMark(mm.Text(a), i) & mm.Text(a)
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    Next
                End If
                p = mm.NextNode(p)
            Loop
        End If
    Next
End Sub

' The mark of Name where code in module M means the procedure.
Private Function ProcMark(ByVal Name As String, ByVal M As Long) As String
    ProcMark = STD_MARK
    If OwnCallable(LCase$(Name), M) Then ProcMark = PROC_MARK
End Function

' The variable Name that the procedure at Proc (to node Last) of module M sees: node Node of Where, 0: none.
Private Sub FindMeant(ByVal mm As SourceModule, ByVal M As Long, ByVal Proc As Long, ByVal Last As Long, ByVal Name As String, ByRef Where As SourceModule, ByRef Node As Long)
    Dim n As Long, k As Long, amb As Boolean
    Set Where = mm
    Node = 0
    For n = Proc + 1 To Last
        If mm.Kind(n) = ND_DIM Then If LCase$(mm.Text(n)) = Name Then Node = n: Exit Sub
    Next
    ' (a parameter: PartNames)
    n = mm.A(Proc)
    Do While n <> 0
        If LCase$(mm.Text(n)) = Name Then Exit Sub
        n = mm.NextNode(n)
    Loop
    If mm.IsClass Then
        k = FindFieldIn(M, Name)
        If k >= 0 Then Node = FieldNode(M, k): Exit Sub
    End If
    mOnlyVars = True
    k = FindVar(Name, M, amb)
    mOnlyVars = False
    If k < 0 Or amb Then Exit Sub
    If mMod(mVarModule(k)).IsLibrary Then Exit Sub
    Set Where = mMod(mVarModule(k)): Node = mVarNode(k)
End Sub

' Code in module M can call something named Name. (What a form inherits: any name.)
Private Function IsCallable(ByVal Name As String, ByVal M As Long) As Boolean
    Dim amb As Boolean
    IsCallable = True
    If FindProc(Name, M, amb) >= 0 Or amb Then Exit Function
    If mMod(M).IsClass Then If mClassBase(M) >= 0 Then Exit Function
    IsCallable = InStr("|lbound|ubound|varptr|strptr|objptr|atomicadd|atomicexchange|atomiccompareexchange|", "|" & LCase$(Name) & "|") > 0
End Function

' The chain of nodes at Node has a place where Name is the function and not the parameter P. Mark: the places where it is P get the mark.
Private Function PartIn(ByVal mm As SourceModule, ByVal Node As Long, ByVal P As Long, ByVal Name As String, ByVal Mark As Boolean) As Boolean
    Dim n As Long, k As Long, found As Boolean
    Do While Node <> 0
        n = Node
        ' (a & b & c ... goes down on the left: no recursion there)
        Do While n <> 0
            Select Case mm.Kind(n)
            Case ND_WITHREF, ND_STR, ND_NUM, ND_GOTO, ND_DIM
                Exit Do
            Case ND_NAME
                If LCase$(mm.Text(n)) = Name Then
                    If OtherType(mm, n, mm, P) Then
                        found = True
                    ElseIf Mark Then
                        mm.Text(n) = mm.Text(n) & STD_MARK
                    End If
                End If
                Exit Do
            Case ND_INDEX, ND_CALL, ND_CALLNEW, ND_MEMBER
                k = mm.A(n)
                If k <> 0 Then
                    If mm.Kind(k) = ND_NAME Then
                        If LCase$(mm.Text(k)) = Name Then
                            If IsTheFunction(mm, n, mm, P) Then
                                found = True
                                If mm.Kind(n) <> ND_MEMBER Then If PartIn(mm, mm.B(n), P, Name, Mark) Then found = True
                                Exit Do
                            End If
                        End If
                    End If
                End If
            End Select
            If mm.B(n) <> 0 Then If PartIn(mm, mm.B(n), P, Name, Mark) Then found = True
            If mm.C(n) <> 0 Then If PartIn(mm, mm.C(n), P, Name, Mark) Then found = True
            If mm.D(n) <> 0 Then If PartIn(mm, mm.D(n), P, Name, Mark) Then found = True
            If mm.E(n) <> 0 Then If PartIn(mm, mm.E(n), P, Name, Mark) Then found = True
            n = mm.A(n)
            If n <> 0 Then If mm.NextNode(n) <> 0 Then If PartIn(mm, n, P, Name, Mark) Then found = True: Exit Do Else Exit Do
        Loop
        Node = mm.NextNode(Node)
    Loop
    PartIn = found
End Function

' The type character of the name Node is not that of the parameter P in Pm (Left$ where Left is a Single or a Variant).
Private Function OtherType(ByVal mm As SourceModule, ByVal Node As Long, ByVal Pm As SourceModule, ByVal P As Long) As Boolean
    Dim ty As Long
    If mm.TypeId(Node) = TY_NONE Or mm.TypeId(Node) = TY_UNRESOLVED Then Exit Function
    ty = Pm.TypeId(P)
    If IsArrayType(ty) Then ty = ElemType(ty)
    OtherType = (ty <> mm.TypeId(Node))
End Function

' Node is Name(arguments), a call or Name.member, where Name is also that of the parameter P: only something else can be meant.
Private Function IsTheFunction(ByVal mm As SourceModule, ByVal Node As Long, ByVal Pm As SourceModule, ByVal P As Long) As Boolean
    Dim ty As Long, a As Long
    IsTheFunction = True
    If mm.Kind(Node) = ND_CALL Or mm.Kind(Node) = ND_CALLNEW Then Exit Function          ' (a value is no statement)
    If OtherType(mm, mm.A(Node), Pm, P) Then Exit Function
    ty = Pm.TypeId(P)
    If mm.Kind(Node) = ND_MEMBER Then
        If IsUdtType(ty) Or IsClassType(ty) Or ty = TY_VARIANT Or IsArrayType(ty) Then IsTheFunction = False
    ElseIf IsArrayType(ty) Or ty = TY_VARIANT Then
        ' (indices have no names)
        a = mm.B(Node)
        Do While a <> 0
            If mm.Kind(mm.A(a)) = ND_NAMEDARG Then Exit Function
            a = mm.NextNode(a)
        Loop
        IsTheFunction = False
    ElseIf IsClassType(ty) Then
        IsTheFunction = False
    End If
End Function

Private Function NameHash(ByVal Name As String) As Long
    NameHash = (AscW(Name) * 7& + AscW(Right$(Name, 1)) * 31& + Len(Name)) And 255
End Function

' An Enum and its members. A member's name is a name of the module, as a Const's.
Private Sub AddEnum(ByVal mm As SourceModule, ByVal M As Long, ByVal Node As Long, ByVal Diag As Diagnostics)
    Dim k As Long, mem As Long
    If mEnumCount > UBound(mEnumName) Then
        k = mEnumCount * 2 + 1
        ReDim Preserve mEnumName(0 To k): ReDim Preserve mEnumModule(0 To k): ReDim Preserve mEnumNode(0 To k)
        ReDim Preserve mEnumPublic(0 To k)
    End If
    mEnumName(mEnumCount) = LCase$(mm.Text(Node))
    mEnumModule(mEnumCount) = M
    mEnumNode(mEnumCount) = Node
    mEnumPublic(mEnumCount) = (mm.Flags(Node) And DF_PUBLIC) <> 0
    mEnumCount = mEnumCount + 1
    mem = mm.A(Node)
    Do While mem <> 0
        If NameUsed(mm.Text(mem), M) Then
            Diag.Add mm.FileName, mm.NodeLine(mem), "the name " & mm.Text(mem) & " is declared twice in this module"
        Else
            AddVar mm.Text(mem), M, mem, (mm.Flags(mem) And DF_PUBLIC) <> 0, True
        End If
        mem = mm.NextNode(mem)
    Loop
End Sub

' Every member's value must be a constant whole number in the Long range.
Private Sub CheckEnums(ByVal Diag As Diagnostics)
    Dim e As Long, mm As SourceModule, mem As Long, v As String, ty As Long
    For e = 0 To mEnumCount - 1
        Set mm = mMod(mEnumModule(e))
        mem = mm.A(mEnumNode(e))
        Do While mem <> 0
            If Not ConstValue(mm, mem, v, ty, 0) Then
                If mm.A(mem) <> 0 Then
                    If Not ConstValue(mm, mm.A(mem), v, ty, 0) Then
                        Diag.Add mm.FileName, mm.NodeLine(mem), "the value of " & mm.Text(mem) & " must be a constant whole number"
                    ElseIf Not IsNumberType(ty) Then
                        Diag.Add mm.FileName, mm.NodeLine(mem), "the value of " & mm.Text(mem) & " must be a constant whole number"
                    Else
                        Diag.Add mm.FileName, mm.NodeLine(mem), "the value of " & mm.Text(mem) & " is outside the range of a Long"
                    End If
                Else
                    Diag.Add mm.FileName, mm.NodeLine(mem), "the value of " & mm.Text(mem) & " is outside the range of a Long"
                End If
                Exit Do         ' the members after it would follow from it
            End If
            mem = mm.NextNode(mem)
        Loop
    Next
End Sub

Private Function FindEnumInModule(ByVal Name As String, ByVal M As Long) As Long
    Dim i As Long
    Name = LCase$(Name)
    For i = 0 To mEnumCount - 1
        If mEnumModule(i) = M Then
            If mEnumName(i) = Name Then FindEnumInModule = i: Exit Function
        End If
    Next
    FindEnumInModule = -1
End Function

Public Property Get EnumCount() As Long
    EnumCount = mEnumCount
End Property

Public Property Get EnumModule(ByVal E As Long) As Long
    EnumModule = mEnumModule(E)
End Property

Public Property Get EnumNode(ByVal E As Long) As Long
    EnumNode = mEnumNode(E)
End Property

Public Property Get EnumPublic(ByVal E As Long) As Boolean
    EnumPublic = mEnumPublic(E)
End Property

' The Enum Name that code in FromModule sees: its own module's, then a public one of the program's modules
' (a class's too), then std-lib's. Found twice at one level: Ambiguous.
Public Function FindEnum(ByVal Name As String, ByVal FromModule As Long, ByRef Ambiguous As Boolean) As Long
    Dim i As Long, pass As Long, found As Long, M As Long, first As Long, last As Long, tl As String
    Ambiguous = False
    FindEnum = FindEnumInModule(Name, FromModule)
    If FindEnum >= 0 Then Exit Function
    Name = LCase$(Name)
    Levels Name, FromModule, first, last, tl
    For pass = first To last
        found = -1
        For i = 0 To mEnumCount - 1
            M = mEnumModule(i)
            If mEnumName(i) = Name And mEnumPublic(i) And M <> FromModule Then
                If AtLevel(M, pass, tl) And Visible(M, FromModule) Then
                    If found < 0 Then found = i Else If pass < 3 Then Ambiguous = True
                End If
            End If
        Next
        If found >= 0 Then FindEnum = found: Exit Function
    Next
    FindEnum = -1
End Function

' The member Name of Enum E: its variable (a constant), or -1.
Private Function FindEnumMember(ByVal E As Long, ByVal Name As String) As Long
    Dim i As Long
    i = FindVarInModule(Name, mEnumModule(E))
    If i >= 0 Then
        If mMod(mEnumModule(E)).C(mVarNode(i)) = mEnumNode(E) Then FindEnumMember = i: Exit Function
    End If
    FindEnumMember = -1
End Function

' Name is both a module that code in FromModule sees and an Enum, a variable, a constant or a Function, and this is the one meant: what
' FromModule declares itself hides every module, as in VB6, also its own; what other modules of the program declare hides only a module of std-lib.
Public Function NameHidesModule(ByVal Name As String, ByVal FromModule As Long) As Boolean
    Dim i As Long, mi As Long, amb As Boolean
    mi = FindModule(Name, FromModule)
    If mi < 0 Then Exit Function
    If FindVarInModule(Name, FromModule) >= 0 Or FindEnumInModule(Name, FromModule) >= 0 Then NameHidesModule = True: Exit Function
    i = FindProcInModule(Name, FromModule)
    If i >= 0 Then If mProcKind(i) = PK_GET Or (mMod(FromModule).Flags(mProcNode(i)) And PF_FUNCTION) <> 0 Then NameHidesModule = True: Exit Function
    If Not mMod(mi).IsLibrary Then Exit Function
    i = FindEnum(Name, FromModule, amb)
    If i >= 0 Then If Not mMod(mEnumModule(i)).IsLibrary Then NameHidesModule = True: Exit Function
    i = FindVar(Name, FromModule, amb)
    If i >= 0 Then If Not mMod(VarModule(i)).IsLibrary Then NameHidesModule = True: Exit Function
    i = FindProc(Name, FromModule, amb)
    If i < 0 Then Exit Function
    If Not mMod(mProcModule(i)).IsLibrary Then NameHidesModule = (mMod(mProcModule(i)).Flags(mProcNode(i)) And PF_FUNCTION) <> 0
End Function

' Node is Enum.Member or Module.Enum.Member: the member's variable (a constant). -1 with Problem "": Node
' is not such a name (a local of the procedure Gen writes hides an Enum). -1 with Problem: the error.
Public Function EnumMemberRef(ByVal Cm As SourceModule, ByVal Node As Long, ByVal Gen As CodeGen, _
    ByRef Problem As String) As Long
    Dim a As Long, e As Long, mi As Long, fm As Long, amb As Boolean, nm As String
    EnumMemberRef = -1
    Problem = ""
    If Cm.Kind(Node) <> ND_MEMBER Then Exit Function
    fm = IndexOfModule(Cm)
    a = Cm.A(Node)
    If Cm.Kind(a) = ND_NAME Then
        nm = Cm.Text(a)
        If Not (Gen Is Nothing) Then
            If Gen.HidesName(Cm, nm) Then Exit Function
        End If
        e = FindEnum(nm, fm, amb)
        If e < 0 Then Exit Function
        If HidesEnum(nm, mEnumModule(e), fm) Then Exit Function
        If FindModule(nm, fm) >= 0 Then
            If Not NameHidesModule(nm, fm) Then Exit Function
        End If
        If amb Then Problem = "the Enum " & nm & " is in more than one module; give the module name": Exit Function
    ElseIf Cm.Kind(a) = ND_MEMBER Then
        If Cm.Kind(Cm.A(a)) <> ND_NAME Then Exit Function
        nm = Cm.Text(Cm.A(a))
        If Not (Gen Is Nothing) Then
            If Gen.HidesName(Cm, nm) Then Exit Function
        End If
        mi = FindModule(nm, fm)
        If mi < 0 Then Exit Function
        If NameHidesModule(nm, fm) Then Exit Function
        e = FindEnumInModule(Cm.Text(a), mi)
        If e < 0 Then Exit Function
        If Not (mEnumPublic(e) Or mi = fm) Then Exit Function
        If Not Visible(mi, fm) Then Exit Function
        nm = Cm.Text(a)
    Else
        Exit Function
    End If
    EnumMemberRef = FindEnumMember(e, Cm.Text(Node))
    ' (a variable or function with the Enum's name: its member)
    If EnumMemberRef < 0 And NameUsed(nm, mEnumModule(e)) Then Exit Function
    If EnumMemberRef < 0 Then Problem = "the Enum " & nm & " has no member " & Cm.Text(Node)
End Function

' A variable, constant or procedure named Name is nearer to code in FromModule than the Enum of that name in module M: the name is that, as in VB6.
Private Function HidesEnum(ByVal Name As String, ByVal M As Long, ByVal FromModule As Long) As Boolean
    Dim i As Long, amb As Boolean
    If M = FromModule Then Exit Function
    HidesEnum = NameUsed(Name, FromModule)
    If HidesEnum Or NameLevel(M, FromModule) < 2 Then Exit Function
    i = FindVar(Name, FromModule, amb)
    If i >= 0 Then HidesEnum = NameLevel(mVarModule(i), FromModule) = 1
    If Not HidesEnum And Not mMod(FromModule).IsLibrary Then HidesEnum = OwnCallable(LCase$(Name), FromModule)
End Function

' How near module M is to code in FromModule: 0 the module itself, 1 another of the program's, 2 std-lib, 3 a type library.
Private Function NameLevel(ByVal M As Long, ByVal FromModule As Long) As Long
    If M = FromModule Then
        NameLevel = 0
    ElseIf mMod(M).ComKind <> 0 Then
        NameLevel = 3
    ElseIf mMod(M).IsLibrary Then
        NameLevel = 2
    Else
        NameLevel = 1
    End If
End Function

Private Function ProcKindOf(ByVal mm As SourceModule, ByVal n As Long) As Long
    If mm.Kind(n) = ND_DECLARE Then ProcKindOf = PK_PLAIN: Exit Function
    If (mm.Flags(n) And PF_PROPGET) <> 0 Then
        ProcKindOf = PK_GET
    ElseIf (mm.Flags(n) And PF_PROPLET) <> 0 Then
        ProcKindOf = PK_LET
    ElseIf (mm.Flags(n) And PF_PROPSET) <> 0 Then
        ProcKindOf = PK_SET
    Else
        ProcKindOf = PK_PLAIN
    End If
End Function

' The name is that of a procedure, a variable or a constant of module M. Types and Enums have names of their own, as in VB6: those stand after As
' (vb6-lang/measure/m172-same-names).
Private Function NameUsed(ByVal Name As String, ByVal M As Long) As Boolean
    NameUsed = HasProc(Name, M)
    If Not NameUsed Then NameUsed = FindVarInModule(Name, M) >= 0 Or FindFieldIn(M, Name) >= 0
End Function

' Module M has a procedure or property of any kind named Name.
Public Function HasProc(ByVal Name As String, ByVal M As Long) As Boolean
    Dim k As Long
    For k = PK_PLAIN To PK_SET
        If FindProcKind(Name, M, k) >= 0 Then HasProc = True: Exit Function
    Next
End Function

' The name is that of a Type or an Enum of module M.
Private Function TypeNameUsed(ByVal Name As String, ByVal M As Long) As Boolean
    TypeNameUsed = FindUdtInModule(Name, M) >= 0 Or FindEnumInModule(Name, M) >= 0
End Function

Private Sub AddProc(ByVal Name As String, ByVal M As Long, ByVal Node As Long, ByVal IsDeclare As Boolean, _
    ByVal IsPublic As Boolean, ByVal Kind As Long)
    Dim k As Long
    If mProcCount > UBound(mProcName) Then
        k = mProcCount * 2 + 1
        ReDim Preserve mProcChain(0 To k)
        ReDim Preserve mProcName(0 To k): ReDim Preserve mProcModule(0 To k): ReDim Preserve mProcNode(0 To k)
        ReDim Preserve mProcIsDeclare(0 To k): ReDim Preserve mProcPublic(0 To k): ReDim Preserve mProcKind(0 To k)
    End If
    mProcName(mProcCount) = LCase$(Name)
    mProcModule(mProcCount) = M
    mProcNode(mProcCount) = Node
    mProcIsDeclare(mProcCount) = IsDeclare
    mProcPublic(mProcCount) = IsPublic
    mProcKind(mProcCount) = Kind
    k = NameSlot(mProcName(mProcCount))
    If mProcHead(k) < 0 Then mProcHead(k) = mProcCount Else mProcChain(mProcTail(k)) = mProcCount
    mProcTail(k) = mProcCount
    mProcChain(mProcCount) = -1
    mProcCount = mProcCount + 1
End Sub

Private Sub AddVar(ByVal Name As String, ByVal M As Long, ByVal Node As Long, ByVal IsPublic As Boolean, _
    ByVal IsConst As Boolean)
    Dim k As Long
    If mVarCount > UBound(mVarName) Then
        k = mVarCount * 2 + 1
        ReDim Preserve mVarChain(0 To k)
        ReDim Preserve mVarName(0 To k): ReDim Preserve mVarModule(0 To k): ReDim Preserve mVarNode(0 To k)
        ReDim Preserve mVarPublic(0 To k): ReDim Preserve mVarIsConst(0 To k): ReDim Preserve mVarSym(0 To k)
    End If
    mVarSym(mVarCount) = ""
    mVarName(mVarCount) = LCase$(Name)
    mVarModule(mVarCount) = M
    mVarNode(mVarCount) = Node
    mVarPublic(mVarCount) = IsPublic
    mVarIsConst(mVarCount) = IsConst
    k = NameSlot(mVarName(mVarCount))
    If mVarHead(k) < 0 Then mVarHead(k) = mVarCount Else mVarChain(mVarTail(k)) = mVarCount
    mVarTail(k) = mVarCount
    mVarChain(mVarCount) = -1
    mVarCount = mVarCount + 1
End Sub

' The list Name (in lower case) is in.
Private Function NameSlot(ByRef Name As String) As Long
    Dim n As Long
    n = Len(Name)
    If n = 0 Then Exit Function
    NameSlot = (AscW(Name) And 255&) + (AscW(Mid$(Name, n)) And 255&) * 7 + (AscW(Mid$(Name, n \ 2 + 1)) And 255&) * 61 + n * 211
    If n > 2 Then NameSlot = NameSlot + (AscW(Mid$(Name, n - 2)) And 255&) * 401 + (AscW(Mid$(Name, 3)) And 255&) * 17
    NameSlot = NameSlot Mod SLOTS
End Function

' The procedure a name calls or reads: a Sub, Function or Declare, else a Property Get.
Private Function FindProcInModule(ByVal Name As String, ByVal M As Long) As Long
    FindProcInModule = FindProcKind(Name, M, PK_PLAIN)
    If FindProcInModule < 0 Then FindProcInModule = FindProcKind(Name, M, PK_GET)
End Function

' The procedure of one kind (PK_*) with that name in module M, or -1.
Public Function FindProcKind(ByVal Name As String, ByVal M As Long, ByVal Kind As Long) As Long
    Dim i As Long
    Name = LCase$(Name)
    If Left$(Name, 1) = PROC_MARK Then Name = Mid$(Name, 2)
    i = mProcHead(NameSlot(Name))
    Do While i >= 0
        If mProcModule(i) = M Then If mProcKind(i) = Kind Then If mProcName(i) = Name Then FindProcKind = i: Exit Function
        i = mProcChain(i)
    Loop
    FindProcKind = -1
End Function

' The class of the elements of the control array Name of form M: what FormFile's property Name@ gives. -1: it is unknown.
Public Function ElementClass(ByVal M As Long, ByVal Name As String) As Long
    Dim i As Long
    ElementClass = -1
    i = FindProcKind(Name & "@", M, PK_GET)
    If i < 0 Then Exit Function
    If IsClassType(mMod(M).TypeId(mProcNode(i))) Then ElementClass = mMod(M).TypeId(mProcNode(i)) - TY_CLASS
End Function

Public Property Get ProcKind(ByVal i As Long) As Long
    ProcKind = mProcKind(i)
End Property

Private Function FindVarInModule(ByVal Name As String, ByVal M As Long) As Long
    Dim i As Long
    Name = LCase$(Name)
    i = mVarHead(NameSlot(Name))
    Do While i >= 0
        If mVarModule(i) = M Then If mVarName(i) = Name Then FindVarInModule = i: Exit Function
        i = mVarChain(i)
    Loop
    FindVarInModule = -1
End Function

' ---------------------------------------------------------------- lookups
' A name is looked up in the module itself, then in the public names of the program's modules, then
' in the public names of std-lib. Found twice at the same level: Ambiguous is set.

Public Function FindProc(ByVal Name As String, ByVal FromModule As Long, ByRef Ambiguous As Boolean) As Long
    FindProc = FindIn(True, Name, FromModule, Ambiguous)
End Function

Public Function FindVar(ByVal Name As String, ByVal FromModule As Long, ByRef Ambiguous As Boolean) As Long
    FindVar = FindIn(False, Name, FromModule, Ambiguous)
End Function

Private Function FindIn(ByVal Procs As Boolean, ByVal Name As String, ByVal FromModule As Long, _
    ByRef Ambiguous As Boolean) As Long
    Dim i As Long, found As Long, pass As Long, M As Long, pub As Boolean, same As Boolean
    Dim first As Long, reach As Boolean, slot As Long, last As Long, tl As String
    Name = LCase$(Name)
    Ambiguous = False
    If Procs Then If Left$(Name, 1) = PROC_MARK Then Name = Mid$(Name, 2)
    If Procs Then found = FindProcInModule(Name, FromModule) Else found = FindVarInModule(Name, FromModule)
    If found >= 0 Then FindIn = found: Exit Function
    ' (the module's own procedure or property of any kind is nearer than all that other modules have, in std-lib as in the program)
    If HasProc(Name, FromModule) Then FindIn = -1: Exit Function
    ' 1: the program's modules, 2: std-lib. Code in std-lib sees only std-lib, so a program's own
    ' procedure or variable never takes the place of one that std-lib calls.
    Levels Name, FromModule, first, last, tl
    slot = NameSlot(Name)
    For pass = first To last
        found = -1
        If Procs Then i = mProcHead(slot) Else i = mVarHead(slot)
        Do While i >= 0
            If Procs Then
                M = mProcModule(i): pub = mProcPublic(i): same = (mProcName(i) = Name)
            Else
                M = mVarModule(i): pub = mVarPublic(i): same = (mVarName(i) = Name)
            End If
            ' the members of a class are reached only through an object; the members of its Public
            ' Enums are names of the program (as VB6)
            reach = Not mMod(M).IsClass
            ' a name gives a value or is called: a Property Let or Set is reached only by assigning
            If reach And Procs Then reach = (mProcKind(i) = PK_PLAIN Or mProcKind(i) = PK_GET)
            If Not reach And Not Procs Then reach = (mMod(M).Flags(mVarNode(i)) And DF_ENUM) <> 0
            If same And Not Procs And Not reach Then
                If mVarSym(i) <> "" Then reach = SelfSeen(M, Name, FromModule)
            End If
            If same And pub And (M <> FromModule Or tl <> "") And reach Then
                If AtLevel(M, pass, tl) And Visible(M, FromModule) Then
                    If found < 0 Then
                        found = i
                        If pass = 3 Then Exit Do
                    ElseIf Procs Then
                        Ambiguous = True
                    ElseIf InVbrun(mVarModule(found)) Then
                        found = i           ' vbCancel and vbNormal are in VBA and in VBRUN: VBA's, as VB6
                    ElseIf Not InVbrun(M) Then
                        Ambiguous = True
                    End If
                End If
            End If
            If Procs Then i = mProcChain(i) Else i = mVarChain(i)
        Loop
        If found >= 0 Then
            If first = 1 And Not Procs And Not mOnlyVars Then
                If pass > 1 Then
                    If OwnCallable(Name, FromModule) Then found = -1
                ElseIf OwnCallable(Name, FromModule) Then
                    Ambiguous = True        ' a public variable of one module and a public procedure of another
                End If
            End If
            FindIn = found
            Exit Function
        End If
    Next
    FindIn = -1
End Function

' The program has a procedure or property of any kind named Name (in lower case) that code in module M sees: it is nearer than a library's variable
' or constant.
Private Function OwnCallable(ByVal Name As String, ByVal M As Long) As Boolean
    Dim i As Long, k As Long
    i = mProcHead(NameSlot(Name))
    Do While i >= 0
        If mProcName(i) = Name Then
            k = mProcModule(i)
            If k = M Then OwnCallable = True: Exit Function
            If mProcPublic(i) And Not mMod(k).IsLibrary And Not mMod(k).IsClass Then OwnCallable = True: Exit Function
        End If
        i = mProcChain(i)
    Loop
End Function

' Code in module M that calls Name, a function that the compiler makes itself, means a procedure of the program.
Public Function CallsOwn(ByVal Name As String, ByVal M As Long) As Boolean
    If Not mMod(M).IsLibrary Then CallsOwn = OwnCallable(LCase$(Name), M)
End Function

Private Function InVbrun(ByVal M As Long) As Boolean
    InVbrun = (mMod(M).SymbolName = "std~VBRUN")
End Function

' The Property Let or Set (Kind) Name of a standard module that code in FromModule assigns through: its
' own module's, then a Public one of the program's modules, then std-lib's. Found twice at one level:
' Ambiguous.
Public Function FindPropertyKind(ByVal Name As String, ByVal FromModule As Long, ByVal Kind As Long, _
    ByRef Ambiguous As Boolean) As Long
    Dim i As Long, pass As Long, found As Long, first As Long, M As Long, last As Long, tl As String
    Ambiguous = False
    FindPropertyKind = FindProcKind(Name, FromModule, Kind)
    If FindPropertyKind >= 0 Then Exit Function
    If HasProc(Name, FromModule) Then Exit Function         ' (its own one, which has no such kind, as VB6)
    Name = LCase$(Name)
    If Left$(Name, 1) = PROC_MARK Then Name = Mid$(Name, 2)
    Levels Name, FromModule, first, last, tl
    For pass = first To last
        found = -1
        i = mProcHead(NameSlot(Name))
        Do While i >= 0
            M = mProcModule(i)
            If mProcKind(i) = Kind And mProcName(i) = Name And mProcPublic(i) And M <> FromModule Then
                If Not mMod(M).IsClass And AtLevel(M, pass, tl) And Visible(M, FromModule) Then
                    If found < 0 Then found = i Else If pass < 3 Then Ambiguous = True
                End If
            End If
            i = mProcChain(i)
        Loop
        If found >= 0 Then FindPropertyKind = found: Exit Function
    Next
    FindPropertyKind = -1
End Function

' Module.Name: a public procedure of that module (or any of its own when FromModule is that module).
Public Function FindProcQualified(ByVal ModuleIndex As Long, ByVal Name As String, ByVal FromModule As Long) As Long
    Dim i As Long
    If mMod(ModuleIndex).IsClass Then FindProcQualified = -1: Exit Function
    i = FindProcInModule(Name, ModuleIndex)
    If i >= 0 Then
        If mProcPublic(i) Or ModuleIndex = FromModule Then
            If Visible(ModuleIndex, FromModule) Then FindProcQualified = i: Exit Function
        End If
    End If
    ' Interaction.MsgBox and its kin are in a module of each system's own library
    If mMod(ModuleIndex).IsLibrary And mMod(ModuleIndex).ModuleName = "Interaction" Then
        For i = 0 To mModCount - 1
            If mMod(i).IsLibrary And mMod(i).ModuleName = "Desktop" Then FindProcQualified = FindProcQualified(i, Name, FromModule): Exit Function
        Next
    End If
    FindProcQualified = -1
End Function

Public Function FindVarQualified(ByVal ModuleIndex As Long, ByVal Name As String, ByVal FromModule As Long) As Long
    Dim i As Long
    If mMod(ModuleIndex).IsClass Then FindVarQualified = -1: Exit Function
    i = FindVarInModule(Name, ModuleIndex)
    If i >= 0 Then
        If mVarPublic(i) Or ModuleIndex = FromModule Then
            If Visible(ModuleIndex, FromModule) Then FindVarQualified = i: Exit Function
        End If
    End If
    FindVarQualified = -1
End Function

' The language's own numeric constants (vbRed and so on), for the debugger's expressions: "|name=value|name=value|", names in lower case.
Public Function LibraryConstants() As String
    Dim i As Long, v As String, ty As Long, mm As SourceModule, sb As TextBuilder
    Set sb = New TextBuilder
    sb.Append "|"
    For i = 0 To mVarCount - 1
        If mVarIsConst(i) Then
            Set mm = mMod(mVarModule(i))
            If mm.IsLibrary And (mm.Flags(mVarNode(i)) And DF_ENUM) <> 0 Then
                If ConstValue(mm, mVarNode(i), v, ty, 0) Then
                    If ty = TY_LONG Then sb.Append LCase$(mm.Text(mVarNode(i))) & "=" & v & "|"
                End If
            End If
        End If
    Next
    ' (and std-lib's classes, for TypeOf: "%name=0")
    For i = 0 To mModCount - 1
        If mMod(i).IsClass And mMod(i).IsLibrary And Not mModInternal(i) Then sb.Append "%" & LCase$(mMod(i).ModuleName) & "=0|"
    Next
    LibraryConstants = sb.ToText()
End Function

' The program's constants and default values that no code has asked for, and its properties whose Get, Let and Set do not fit together
' (as VB6: Definitions of property procedures for the same property are inconsistent).
Public Sub CheckDeclarations(ByVal Diag As Diagnostics)
    Dim i As Long, v As String, ty As Long, mm As SourceModule, p As Long, g As Long, a As Long, b As Long, word As String
    For i = 0 To mVarCount - 1
        Set mm = mMod(mVarModule(i))
        If mVarIsConst(i) And Not mm.IsLibrary And (mm.Flags(mVarNode(i)) And DF_ENUM) = 0 Then
            If Not ConstValue(mm, mVarNode(i), v, ty, 0) Then Diag.Add mm.FileName, mm.NodeLine(mVarNode(i)), "the value of the constant " & mm.Text(mVarNode(i)) & " cannot be worked out"
        End If
    Next
    For i = 0 To mProcCount - 1
        Set mm = mMod(mProcModule(i))
        If Not mm.IsLibrary And Not mProcIsDeclare(i) Then
            p = mm.A(mProcNode(i))
            Do While p <> 0
                If mm.A(p) <> 0 And mm.Text3(p) = "optional" Then
                    If mm.Kind(mm.A(p)) <> ND_NOTHING Then
                        If Not ConstValue(mm, mm.A(p), v, ty, 0) Then
                            Diag.Add mm.FileName, mm.NodeLine(p), "the default value of " & mm.Text(p) & " is not a constant"
                        ElseIf mm.TypeId(p) <> TY_VARIANT And mm.TypeId(p) <> TY_STRING And Not IsClassType(mm.TypeId(p)) And ty <> mm.TypeId(p) Then
                            If Not ConstConvert(v, ty, mm.TypeId(p)) Then Diag.Add mm.FileName, mm.NodeLine(p), "the default value of " & mm.Text(p) & " does not fit its type"
                        End If
                    End If
                End If
                p = mm.NextNode(p)
            Loop
            g = -1
            If (mProcKind(i) = PK_LET Or mProcKind(i) = PK_SET) Then g = FindProcKind(mProcName(i), mProcModule(i), PK_GET)
            If g >= 0 Then
                word = "Let"
                If mProcKind(i) = PK_SET Then word = "Set"
                a = mm.A(mProcNode(g))
                b = mm.A(mProcNode(i))
                Do While a <> 0 And b <> 0
                    If mm.NextNode(b) = 0 Then Exit Do
                    If mm.TypeId(a) <> mm.TypeId(b) Or ((mm.Flags(a) Xor mm.Flags(b)) And (PM_BYVAL Or PM_PARAMARRAY)) <> 0 Or LCase$(mm.Text(a)) <> LCase$(mm.Text(b)) Then
                        Diag.Add mm.FileName, mm.NodeLine(b), "the parameter " & mm.Text(b) & " of Property " & word & " " & mm.Text(mProcNode(i)) & " is not the same as in Property Get (as VB6)"
                        Exit Do
                    End If
                    a = mm.NextNode(a)
                    b = mm.NextNode(b)
                Loop
                If a = 0 Then
                    If mm.NextNode(b) <> 0 Then
                        Diag.Add mm.FileName, mm.NodeLine(b), "Property " & word & " " & mm.Text(mProcNode(i)) & " has more parameters than Property Get and the value (as VB6)"
                    ElseIf mProcKind(i) = PK_LET And mm.TypeId(b) <> mm.TypeId(mProcNode(g)) Then
                        Diag.Add mm.FileName, mm.NodeLine(b), "the value of Property Let " & mm.Text(mProcNode(i)) & " must have the type that Property Get gives (as VB6)"
                    End If
                ElseIf mm.NextNode(b) = 0 Then
                    Diag.Add mm.FileName, mm.NodeLine(b), "Property " & word & " " & mm.Text(mProcNode(i)) & " lacks a parameter that Property Get has (as VB6)"
                End If
            End If
        End If
    Next
End Sub

' A procedure std-lib provides for the code the compiler makes (Runtime.StrConcat and the like).
' The same for one that the compiler cannot do without.
Public Function NeedRuntime(ByVal ModuleName As String, ByVal Name As String) As Long
    NeedRuntime = FindRuntime(ModuleName, Name)
    If NeedRuntime < 0 Then Lacks ModuleName & "." & Name
End Function

' The standard library is not one for this compiler (a copy of an older one, Library=): Driver.Main says it and ends.
Public Sub Lacks(ByVal What As String)
    Err.Raise ERR_LIBRARY, , What
End Sub

Public Function FindRuntime(ByVal ModuleName As String, ByVal Name As String) As Long
    Dim M As Long
    M = FindModule(ModuleName, -1)
    If M < 0 Then FindRuntime = -1: Exit Function
    FindRuntime = FindProcInModule(Name, M)
End Function

Public Property Get ProcModule(ByVal i As Long) As Long
    ProcModule = mProcModule(i)
End Property

Public Property Get ProcPublic(ByVal i As Long) As Boolean
    ProcPublic = mProcPublic(i)
End Property

Public Property Get ProcNode(ByVal i As Long) As Long
    ProcNode = mProcNode(i)
End Property

Public Property Get ProcIsDeclare(ByVal i As Long) As Boolean
    ProcIsDeclare = mProcIsDeclare(i)
End Property

Public Property Get ProcCount() As Long
    ProcCount = mProcCount
End Property

Public Property Get VarModule(ByVal i As Long) As Long
    VarModule = mVarModule(i)
End Property

Public Property Get VarNode(ByVal i As Long) As Long
    VarNode = mVarNode(i)
End Property

Public Property Get VarIsConst(ByVal i As Long) As Boolean
    VarIsConst = mVarIsConst(i)
End Property

' The symbol of a procedure in the LLVM code: "Module.Name"; a Declare's symbol is its entry name.
Public Function ProcSymbol(ByVal i As Long) As String
    Dim mm As SourceModule
    Set mm = mMod(mProcModule(i))
    If mProcIsDeclare(i) Then
        ProcSymbol = mm.Text3(mProcNode(i))
    Else
        Select Case mProcKind(i)
        Case PK_GET: ProcSymbol = mm.SymbolName & ".get." & mm.Text(mProcNode(i))
        Case PK_LET: ProcSymbol = mm.SymbolName & ".let." & mm.Text(mProcNode(i))
        Case PK_SET: ProcSymbol = mm.SymbolName & ".set." & mm.Text(mProcNode(i))
        Case Else: ProcSymbol = mm.SymbolName & "." & mm.Text(mProcNode(i))
        End Select
        If HasCopies Then
            If i <= UBound(mCopyMark) Then If mCopyMark(i) <> 0 Then ProcSymbol = ProcSymbol & IIf(mCopyMark(i) = 1, ".copy", ".version")
        End If
        ProcSymbol = EditSymbol(mm, ProcSymbol)
    End If
End Function

' With -edit a name that is only spelled in another way now, total for Total, is still that of the same thing.
Public Function EditSymbol(ByVal mm As SourceModule, ByVal Symbol As String) As String
    EditSymbol = Symbol
    If Edits And Not mm.IsLibrary Then EditSymbol = mm.SymbolName & LCase$(Mid$(Symbol, Len(mm.SymbolName) + 1))
End Function

Public Function VarSymbol(ByVal i As Long) As String
    Dim mm As SourceModule
    Set mm = mMod(mVarModule(i))
    VarSymbol = mVarSym(i)
    If VarSymbol = "" Then VarSymbol = mm.SymbolName & "." & mm.Text(mVarNode(i))
    VarSymbol = EditSymbol(mm, VarSymbol)
End Function

' ---------------------------------------------------------------- Static locals
' A Static local (01-language.md "Static") is a hidden module variable of a standard module (one copy,
' shared by every thread) or a hidden Private field of a class (one copy per object). Its name has a
' "|", which no name of a program can have.

Public Function StaticName(ByVal ProcNode As Long, ByVal Name As String) As String
    StaticName = "static|" & ProcNode & "|" & LCase$(Name)
End Function

' Variable i is the object of its own name that a predeclared class has.
Public Function VarIsSelf(ByVal i As Long) As Boolean
    If mVarSym(i) <> "" Then VarIsSelf = mMod(mVarModule(i)).IsClass
End Function

' The hidden module variable of Static local Name of procedure ProcNode of standard module M.
Public Function FindStaticVar(ByVal M As Long, ByVal ProcNode As Long, ByVal Name As String) As Long
    FindStaticVar = FindVarInModule(StaticName(ProcNode, Name), M)
End Function

Public Function VarIsStatic(ByVal i As Long) As Boolean
    VarIsStatic = (mVarSym(i) <> "")
End Function

Public Property Get VarCount() As Long
    VarCount = mVarCount
End Property

' Every Static local in the statements Node of procedure ProcNode of module M.
Private Sub CollectStatics(ByVal mm As SourceModule, ByVal M As Long, ByVal ProcNode As Long, ByVal Node As Long)
    Dim cs As Long, kind As String
    Do While Node <> 0
        Select Case mm.Kind(Node)
        Case ND_DIM
            If (mm.Flags(Node) And DF_STATIC) <> 0 And mm.Text2(Node) <> "const" Then
                If mm.IsClass Then
                    AddField StaticName(ProcNode, mm.Text(Node)), M, Node, False
                Else
                    AddVar StaticName(ProcNode, mm.Text(Node)), M, Node, False, False
                    If (mm.Flags(ProcNode) And PF_PROPGET) <> 0 Then
                        kind = ".get"
                    ElseIf (mm.Flags(ProcNode) And PF_PROPLET) <> 0 Then
                        kind = ".let"
                    ElseIf (mm.Flags(ProcNode) And PF_PROPSET) <> 0 Then
                        kind = ".set"
                    End If
                    If mm.IsCopied(ProcNode) Then kind = kind & ".copy"
                    mVarSym(mVarCount - 1) = mm.SymbolName & "." & mm.Text(ProcNode) & kind & ".static." & mm.Text(Node)
                End If
            End If
        Case ND_IF
            CollectStatics mm, M, ProcNode, mm.B(Node)
            CollectStatics mm, M, ProcNode, mm.C(Node)
        Case ND_FOR, ND_FOREACH
            CollectStatics mm, M, ProcNode, mm.E(Node)
        Case ND_DO, ND_WHILE, ND_WITH, ND_SYNCLOCK
            CollectStatics mm, M, ProcNode, mm.B(Node)
        Case ND_SELECT
            cs = mm.B(Node)
            Do While cs <> 0
                CollectStatics mm, M, ProcNode, mm.B(cs)
                cs = mm.NextNode(cs)
            Loop
        End Select
        Node = mm.NextNode(Node)
    Loop
End Sub

' ---- variables that are not declared
' A module without Option Explicit: a name in a procedure that nothing has is a new local variable, a Variant or what a Def
' statement gives its first letter. It is given a Dim at the start of the procedure (Static in a Static procedure), and a warning.
Public Sub AddImplicits(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, k As Long
    Set mImDiag = Diag
    For i = 0 To mModCount - 1
        If Not mMod(i).IsLibrary And Not mMod(i).Explicit Then
            Set mImMod = mMod(i)
            mImIndex = i
            n = mImMod.A(mImMod.RootNode)
            Do While n <> 0
                If mImMod.Kind(n) = ND_PROC Then
                    mImProc = n
                    mImFirst = 0
                    mImKnown = "|" & LCase$(mImMod.Text(n)) & "|null|empty|"
                    If mImMod.IsClass Then mImKnown = mImKnown & "me|"
                    k = mImMod.A(n)
                    Do While k <> 0
                        mImKnown = mImKnown & LCase$(mImMod.Text(k)) & "|"
                        k = mImMod.NextNode(k)
                    Loop
                    ImplicitBlock mImMod.B(n)
                    If mImFirst <> 0 Then
                        If (mImMod.Flags(n) And PF_STATIC) <> 0 Then CollectStatics mImMod, i, n, mImFirst
                        mImMod.NextNode(mImLast) = mImMod.B(n)
                        mImMod.B(n) = mImFirst
                    End If
                End If
                n = mImMod.NextNode(n)
            Loop
        End If
    Next
    Set mImMod = Nothing
    Set mImDiag = Nothing
End Sub

Private Sub ImplicitBlock(ByVal Node As Long)
    Dim mm As SourceModule, k As Long
    Set mm = mImMod
    Do While Node <> 0
        Select Case mm.Kind(Node)
        Case ND_DIM
            mImKnown = mImKnown & LCase$(mm.Text(Node)) & "|"
        Case ND_ASSIGN, ND_SET, ND_LSET, ND_PRINT, ND_INPUT, ND_ASSERT, ND_ERROR, ND_ONGOTO, ND_RAISE, ND_GETPUT
            ImplicitIn mm.A(Node)
            If mm.Kind(Node) <> ND_ONGOTO Then ImplicitList mm.B(Node)
            If mm.Kind(Node) = ND_GETPUT Then ImplicitIn mm.C(Node)
        Case ND_CALL, ND_CALLNEW
            ImplicitCallee mm.A(Node)
            ImplicitList mm.B(Node)
        Case ND_REDIM
            ImplicitList mm.B(Node)
            ImplicitCallee mm.A(Node)
            If mm.Kind(mm.A(Node)) = ND_NAME Then mImKnown = mImKnown & LCase$(mm.Text(mm.A(Node))) & "|"
        Case ND_ERASE
            k = mm.A(Node)
            Do While k <> 0
                ImplicitCallee mm.A(k)
                k = mm.NextNode(k)
            Loop
        Case ND_IF
            ImplicitIn mm.A(Node)
            ImplicitBlock mm.B(Node)
            ImplicitBlock mm.C(Node)
        Case ND_FOR
            ImplicitIn mm.A(Node)
            ImplicitIn mm.B(Node)
            ImplicitIn mm.C(Node)
            ImplicitIn mm.D(Node)
            ImplicitBlock mm.E(Node)
        Case ND_FOREACH
            ImplicitIn mm.A(Node)
            ImplicitIn mm.B(Node)
            ImplicitBlock mm.E(Node)
        Case ND_DO
            If (mm.Flags(Node) And DO_TEST_AT_END) = 0 Then ImplicitIn mm.A(Node)
            ImplicitBlock mm.B(Node)
            If (mm.Flags(Node) And DO_TEST_AT_END) <> 0 Then ImplicitIn mm.A(Node)
        Case ND_WHILE, ND_WITH, ND_SYNCLOCK
            ImplicitIn mm.A(Node)
            ImplicitBlock mm.B(Node)
        Case ND_SELECT
            ImplicitIn mm.A(Node)
            k = mm.B(Node)
            Do While k <> 0
                ImplicitList mm.A(k)
                ImplicitBlock mm.B(k)
                k = mm.NextNode(k)
            Loop
        End Select
        Node = mm.NextNode(Node)
    Loop
End Sub

Private Sub ImplicitList(ByVal Node As Long)
    Do While Node <> 0
        ImplicitIn Node
        Node = mImMod.NextNode(Node)
    Loop
End Sub

' What stands before (...), or a procedure called: a name alone there is no variable.
Private Sub ImplicitCallee(ByVal Node As Long)
    If mImMod.Kind(Node) <> ND_NAME Then ImplicitIn Node
End Sub

Private Sub ImplicitIn(ByVal Node As Long)
    Do While Node <> 0
        Select Case mImMod.Kind(Node)
        Case ND_BINARY, ND_BOUND, ND_CASEITEM
            ' (a & b & c ... goes down on the left: no recursion there)
            ImplicitIn mImMod.B(Node)
        Case ND_ITEMS
            ImplicitList mImMod.B(Node)
            Exit Sub
        Case ND_INDEX, ND_CALLNEW
            ImplicitCallee mImMod.A(Node)
            ImplicitList mImMod.B(Node)
            Exit Sub
        Case ND_MEMBER, ND_UNARY, ND_TYPEOF, ND_ARG, ND_NAMEDARG, ND_BYVAL
        Case ND_NAME
            ImplicitName Node
            Exit Sub
        Case Else
            Exit Sub
        End Select
        Node = mImMod.A(Node)
    Loop
End Sub

Private Sub ImplicitName(ByVal Node As Long)
    Dim nm As String, d As Long, ty As Long
    nm = mImMod.Text(Node)
    If InStr(mImKnown, "|" & LCase$(nm) & "|") > 0 Then Exit Sub
    If IsNamed(nm) Then Exit Sub
    ty = mImMod.TypeId(Node)
    If ty = TY_NONE Then ty = mImMod.DefaultType(nm)
    d = mImMod.NewNode(ND_DIM, mImMod.NodeLine(Node))
    mImMod.Text(d) = nm
    mImMod.TypeId(d) = ty
    If (mImMod.Flags(mImProc) And PF_STATIC) <> 0 Then mImMod.Flags(d) = DF_STATIC
    If mImFirst = 0 Then mImFirst = d Else mImMod.NextNode(mImLast) = d
    mImLast = d
    mImKnown = mImKnown & LCase$(nm) & "|"
    mImDiag.Warn mImMod.FileName, mImMod.NodeLine(Node), nm & " is not declared; it is a new variable of " & mImMod.Text(mImProc)
End Sub

' Something outside the procedure has the name Name in the module that AddImplicits looks at.
Private Function IsNamed(ByVal Name As String) As Boolean
    Dim amb As Boolean, v As String, ty As Long
    IsNamed = True
    If Left$(Name, 1) = STD_MARK Or Left$(Name, 1) = "@" Then Exit Function
    If FindFieldIn(mImIndex, Name) >= 0 Then Exit Function
    If FindVar(Name, mImIndex, amb) >= 0 Or amb Then Exit Function
    If FindProc(Name, mImIndex, amb) >= 0 Or amb Then Exit Function
    If PredefinedConst(Name, v, ty) Then Exit Function
    If FindEnum(Name, mImIndex, amb) >= 0 Or amb Then Exit Function
    If FindModule(Name, mImIndex) >= 0 Then Exit Function
    IsNamed = False
End Function

' ---------------------------------------------------------------- classes
' The layout of every class (compiler/DESIGN.md "Objects"): a header of 40 bytes, one vtable pointer
' per Implements, then the fields, 8 bytes each. The slots are the class's Public members in order.

Private Sub EnsureClassArrays()
    If mClassReady Then Exit Sub
    ReDim mClassFirstField(0 To mModCount): ReDim mClassFieldCount(0 To mModCount)
    ReDim mClassFirstSlot(0 To mModCount): ReDim mClassSlotCount(0 To mModCount)
    ReDim mClassFirstIface(0 To mModCount): ReDim mClassIfaceCount(0 To mModCount)
    ReDim mClassEnum(0 To mModCount)
    ReDim mClassDefault(0 To mModCount): ReDim mClassLet(0 To mModCount): ReDim mClassImplemented(0 To mModCount)
    ReDim mClassBase(0 To mModCount): ReDim mClassExtended(0 To mModCount): ReDim mClassBuilt(0 To mModCount): ReDim mIfaceStart(0 To mModCount)
    ReDim mSlotFriend(0 To 63): ReDim mSlotGone(0 To 63): ReDim mSlotAdded(0 To 63)
    ReDim mMoreAt(0 To mModCount): ReDim mHeld(0 To mModCount): ReDim mVtSlots(0 To mModCount): ReDim mOldProcs(0 To mModCount)
    Dim i As Long
    ReDim mInner(0 To mModCount)
    For i = 0 To mModCount: mClassBase(i) = -1: mInner(i) = -1: Next
    For i = 1 To mModCount - 1
        If Right$(mMod(i).ModuleName, 1) = "@" And mMod(i - 1).FormKind = OWN_CONTROL Then mInner(i) = i - 1: HasControls = True
    Next
    ReDim mFieldName(0 To 63): ReDim mFieldModule(0 To 63): ReDim mFieldNode(0 To 63): ReDim mFieldPublic(0 To 63)
    ReDim mSlotName(0 To 63): ReDim mSlotKind(0 To 63): ReDim mSlotProc(0 To 63): ReDim mSlotField(0 To 63)
    ReDim mIfaceModule(0 To 15): ReDim mIfaceNode(0 To 15)
    mClassReady = True
End Sub

Private Sub AddField(ByVal Name As String, ByVal M As Long, ByVal Node As Long, ByVal IsPublic As Boolean)
    EnsureClassArrays
    If mFieldCount > UBound(mFieldName) Then
        Dim k As Long
        k = mFieldCount * 2 + 1
        ReDim Preserve mFieldName(0 To k): ReDim Preserve mFieldModule(0 To k)
        ReDim Preserve mFieldNode(0 To k): ReDim Preserve mFieldPublic(0 To k)
    End If
    If mClassFieldCount(M) = 0 Then mClassFirstField(M) = mFieldCount
    mFieldName(mFieldCount) = LCase$(Name)
    mFieldModule(mFieldCount) = M
    mFieldNode(mFieldCount) = Node
    mFieldPublic(mFieldCount) = IsPublic
    mFieldCount = mFieldCount + 1
    mClassFieldCount(M) = mClassFieldCount(M) + 1
End Sub

' The field with that name in class M (its number among the class's fields), or -1.
Public Function FindFieldIn(ByVal M As Long, ByVal Name As String) As Long
    Dim k As Long
    FindFieldIn = -1
    If Not mClassReady Then Exit Function
    Name = LCase$(Name)
    For k = 0 To mClassFieldCount(M) - 1
        If mFieldName(mClassFirstField(M) + k) = Name Then FindFieldIn = k: Exit Function
    Next
End Function

Public Property Get ClassFieldCount(ByVal M As Long) As Long
    If mClassReady Then ClassFieldCount = mClassFieldCount(M)
End Property

Public Property Get FieldNode(ByVal M As Long, ByVal k As Long) As Long
    FieldNode = mFieldNode(mClassFirstField(M) + k)
End Property

Public Property Get FieldPublic(ByVal M As Long, ByVal k As Long) As Boolean
    FieldPublic = mFieldPublic(mClassFirstField(M) + k)
End Property

Public Property Get FieldOffset(ByVal M As Long, ByVal k As Long) As Long
    FieldOffset = mFieldOffset(mClassFirstField(M) + k)
End Property

Public Property Get ClassSize(ByVal M As Long) As Long
    ClassSize = mClassSize(M)
End Property

' The fields of class M after its header and vtable pointers, in order, each at its natural alignment
' (a user-defined type, a fixed-length String, a Variant, a Decimal and a Long128 take their own size; every other field 8 bytes); the
' size rounded up to 8.
Private Sub LayoutFields(ByVal M As Long, ByVal Diag As Diagnostics)
    Dim k As Long, off As Long, sz As Long, al As Long, mm As SourceModule, fn As Long
    Set mm = mMod(M)
    off = OBJ_HEADER
    If mClassBase(M) >= 0 Then off = mClassSize(mClassBase(M))
    mIfaceStart(M) = off
    If ManyHomes Then
        ' (right behind the header, so that std-lib finds it in every object: Carry.OBJ_HOME, and what it stands on, OBJ_ON and OBJ_NEXT)
        If mClassBase(M) >= 0 Then mHomeAt(M) = mHomeAt(mClassBase(M))
        If mHomeAt(M) = 0 And mm.IsLibrary And mClassBase(M) < 0 Then
            If mm.NoteOf("", "carriedby") <> "" And mm.NoteOf("", "homes") <> "-" Then
                mHomeAt(M) = off: off = off + 24
                mIfaceStart(M) = off
            End If
        End If
    End If
    off = off + 8 * mClassIfaceCount(M)
    ' a class with events: the address of its list of connections (compiler/DESIGN.md "Events")
    If mClassEventCount(M) > 0 Then
        If OwnsEventList(M) Then mEventListOffset(M) = off: off = off + 8 Else mEventListOffset(M) = mEventListOffset(mClassBase(M))
    End If
    If HasShape(M) Then
        mMoreAt(M) = off: off = off + 8
        If FitFields(M) Then Exit Sub
    End If
    For k = 0 To mClassFieldCount(M) - 1
        fn = mFieldNode(mClassFirstField(M) + k)
        If IsUdtType(mm.TypeId(fn)) Or IsFixStr(mm.TypeId(fn)) Or StoreSize(mm.TypeId(fn)) > 8 Then
            TypeLayout mm.TypeId(fn), sz, al, Diag
        Else
            sz = 8: al = 8      ' read and written as 8-byte aligned slots
        End If
        If Not PlaceNext(off, sz, al) Then
            Diag.Add mm.FileName, mm.NodeLine(fn), "the variables of " & mm.ModuleName & " take more than 2 GB"
            Exit Sub
        End If
        mFieldOffset(mClassFirstField(M) + k) = off - sz
    Next
    If Not PlaceNext(off, 0, 8) Then
        Diag.Add mm.FileName, 0, "the variables of " & mm.ModuleName & " take more than 2 GB"
        Exit Sub
    End If
    mClassSize(M) = off
End Sub

' ---- a class that is changed while the program runs (compiler/DESIGN.md "Changing code in break mode")
' With -edit every class of the project's own can get variables and members later. The objects that exist keep their shape, so a patch lays the class out
' as the program has it: ShapeText is written beside the program's texts, and the next patch reads it (Shapes).

Private Function HasShape(ByVal M As Long) As Boolean
    HasShape = Edits And Not mMod(M).IsLibrary And mMod(M).ComKind = 0
End Function

' The names of class M that a patch knows its fields by: a Static local has its procedure's too. Spelled: its own name as it is written.
Public Function FieldKey(ByVal M As Long, ByVal K As Long, Optional ByVal Spelled As Boolean = False) As String
    Dim w() As String, n As Long
    FieldKey = mFieldName(mClassFirstField(M) + K)
    If InStr(FieldKey, "|") = 0 Then Exit Function
    w = Split(FieldKey, "|")
    n = CLng(w(1))
    FieldKey = LCase$(mMod(M).Text(n)) & "." & ProcKindOf(mMod(M), n) & "." & IIf(Spelled, mMod(M).Text(FieldNode(M, K)), w(2))
End Function

' W: WithEvents, C: a control, else a dash.
Private Function FieldSort(ByVal M As Long, ByVal K As Long) As String
    Dim f As Long
    f = mMod(M).Flags(FieldNode(M, K))
    FieldSort = "-"
    If (f And DF_WITHEVENTS) <> 0 Then FieldSort = "W"
    If (f And DF_CONTROL) <> 0 Then FieldSort = "C"
End Function

Private Function EventText(ByVal M As Long) As String
    Dim k As Long
    For k = 0 To mClassEventCount(M) - 1
        EventText = EventText & LCase$(mMod(mEventModule(mClassFirstEvent(M) + k)).Text(mEventNode(mClassFirstEvent(M) + k))) & "|"
    Next
End Function

Private Function FaceText(ByVal M As Long) As String
    Dim k As Long
    For k = 0 To mClassIfaceCount(M) - 1
        FaceText = FaceText & mMod(mIfaceModule(mClassFirstIface(M) + k)).SymbolName & "|"
    Next
End Function

' The line of class M in Shapes: 1 its size, 2 where the variables are that came later, 3 its events, 4 its interfaces, 5 its variables "name>place>sort"
' (a place that begins with p: patch), 6 those that every object has, 7 its members "name>kind>symbol", 8 its event procedures.
Private Function ShapeOf(ByVal M As Long, ByRef W() As String) As Boolean
    Dim p As Long, e As Long
    If Shapes = "" Then Exit Function
    p = InStr(vbLf & Shapes, vbLf & mMod(M).SymbolName & vbTab)
    If p = 0 Then Exit Function
    e = InStr(p, Shapes, vbLf)
    W = Split(Mid$(Shapes, p, e - p), vbTab)
    ShapeOf = (UBound(W) = 8)
End Function

' Every field of class M gets the place that it has in the program; one that is new is no part of the object (FieldPart).
Private Function FitFields(ByVal M As Long) As Boolean
    Dim w() As String, k As Long, key As String, p As Long, x() As String, i As Long
    If Not ShapeOf(M, w) Then Exit Function
    FitFields = True
    mClassSize(M) = CLng(w(1))
    mHeld(M) = w(6)
    mOldProcs(M) = "|" & w(8)
    If CLng(w(2)) <> mMoreAt(M) Or w(3) <> EventText(M) Then ShapeFault = "the events of " & mMod(M).ModuleName & " have changed"
    If w(4) <> FaceText(M) Then ShapeFault = "what " & mMod(M).ModuleName & " implements has changed"
    For k = 0 To mClassFieldCount(M) - 1
        i = mClassFirstField(M) + k
        key = FieldKey(M, k)
        p = InStr("|" & w(5), "|" & key & ">")
        If p > 0 Then
            x = Split(Mid$(w(5), p, InStr(p, w(5), "|") - p), ">")
            If x(2) <> FieldSort(M, k) Then ShapeFault = "the declaration of " & mMod(M).Text(mFieldNode(i)) & " has changed"
            If Left$(x(1), 1) = "p" Then mFieldPart(i) = Mid$(x(1), 2): mFieldOffset(i) = mMoreAt(M) Else mFieldOffset(i) = CLng(x(1))
            w(5) = Left$(w(5), p - 1) & Mid$(w(5), InStr(p, w(5), "|") + 1)
        Else
            If FieldSort(M, k) = "W" Then ShapeFault = mMod(M).Text(mFieldNode(i)) & " is new, and WithEvents: the objects that exist have no place for its events"
            If FieldSort(M, k) = "C" Then ShapeFault = "the design of " & mMod(M).ModuleName & " has changed"
            mFieldPart(i) = CStr(PatchNumber)
            mFieldOffset(i) = mMoreAt(M)
        End If
    Next
    ' (what is left is gone from the text)
    x = Split(w(5), "|")
    For k = 0 To UBound(x)
        If InStr(x(k), ">W>") > 0 Then ShapeFault = Mid$(x(k), InStrRev(x(k), ">") + 1) & " is WithEvents and is gone: the objects that exist still get its events"
        If InStr(x(k), ">C>") > 0 Then ShapeFault = "the design of " & mMod(M).ModuleName & " has changed"
    Next
End Function

' The members of class M get the places that they have in its vtable: one that is gone keeps its own, new ones come after them.
Private Sub FitSlots(ByVal M As Long)
    Dim w() As String, x() As String, y() As String, first As Long, n As Long, k As Long, j As Long, i As Long
    Dim nm() As String, kd() As Long, pr() As Long, fl() As Long, fr() As Boolean, same As Boolean
    mVtSlots(M) = mClassSlotCount(M)
    If Not HasShape(M) Then Exit Sub
    If Not ShapeOf(M, w) Then Exit Sub
    n = 0
    If mClassBase(M) >= 0 Then n = mClassSlotCount(mClassBase(M))
    first = mClassFirstSlot(M) + n
    n = mClassSlotCount(M) - n
    x = Split(w(7), "|")                 ' (one more than there are)
    same = (UBound(x) = n Or (n = 0 And w(7) = ""))
    ReDim nm(0 To n): ReDim kd(0 To n): ReDim pr(0 To n): ReDim fl(0 To n): ReDim fr(0 To n)
    For k = 0 To n - 1
        i = first + k
        nm(k) = mSlotName(i): kd(k) = mSlotKind(i): pr(k) = mSlotProc(i): fl(k) = mSlotField(i): fr(k) = mSlotFriend(i)
        If same Then y = Split(x(k), ">"): If y(0) <> LCase$(nm(k)) Or CLng(y(1)) <> kd(k) Then same = False
    Next
    If same Then Exit Sub

    mSlotCount = first
    mClassSlotCount(M) = mClassSlotCount(M) - n
    For j = 0 To UBound(x)
        If x(j) <> "" Then
            y = Split(x(j), ">")
            For k = 0 To n - 1
                If kd(k) = CLng(y(1)) Then If LCase$(nm(k)) = y(0) Then Exit For
            Next
            If k < n Then
                AddSlot M, nm(k), kd(k), pr(k), fl(k)
                mSlotFriend(mSlotCount - 1) = fr(k)
                kd(k) = -1
            Else
                AddSlot M, "$gone", CLng(y(1)), -1, -1
                mSlotGone(mSlotCount - 1) = y(2)
            End If
        End If
    Next
    mVtSlots(M) = mClassSlotCount(M)
    For k = 0 To n - 1
        If kd(k) >= 0 Then
            AddSlot M, nm(k), kd(k), pr(k), fl(k)
            mSlotFriend(mSlotCount - 1) = fr(k)
            mSlotAdded(mSlotCount - 1) = True
        End If
    Next
End Sub

' The symbol of slot j of class M: that of its procedure, or of the Get, Let or Set of a Public variable.
Private Function SlotSym(ByVal M As Long, ByVal j As Long) As String
    Dim i As Long
    i = mClassFirstSlot(M) + j
    If mSlotGone(i) <> "" Then SlotSym = mSlotGone(i): Exit Function
    If mSlotProc(i) >= 0 Then SlotSym = ProcSymbol(mSlotProc(i)): Exit Function
    SlotSym = mMod(M).SymbolName & Choose(mSlotKind(i), ".get.", ".let.", ".set.") & FieldText(M, mSlotField(i))
End Function

' What the next patch must know of the project's classes.
Public Function ShapeText() As String
    Dim i As Long, k As Long, s As String, held As String, slots As String, procs As String, p As Long, v As String
    For i = 0 To mModCount - 1
        If mMod(i).IsClass Then
            If HasShape(i) Then
                s = "": held = mHeld(i): slots = "": procs = Mid$(mOldProcs(i), 2)
                For k = 0 To mClassFieldCount(i) - 1
                    v = FieldPart(i, k)
                    s = s & FieldKey(i, k) & ">" & IIf(v = "", CStr(FieldOffset(i, k)), "p" & v) & ">" & FieldSort(i, k) & ">" & mMod(i).Text(FieldNode(i, k)) & "|"
                    If mHeld(i) = "" Then held = held & FieldOffset(i, k) & " " & HeldKind(mMod(i).TypeId(FieldNode(i, k))) & "|"
                Next
                p = 0
                If mClassBase(i) >= 0 Then p = mClassSlotCount(mClassBase(i))
                For k = p To mVtSlots(i) - 1
                    v = LCase$(SlotName(i, k))
                    slots = slots & v & ">" & SlotKind(i, k) & ">" & SlotSym(i, k) & "|"
                Next
                For k = 0 To mProcCount - 1
                    If mProcModule(k) = i Then If InStr(mProcName(k), "_") > 0 Then If InStr("|" & procs, "|" & LCase$(mProcName(k)) & "|") = 0 Then procs = procs & LCase$(mProcName(k)) & "|"
                Next
                If held = "" Then held = "-"
                ShapeText = ShapeText & mMod(i).SymbolName & vbTab & mClassSize(i) & vbTab & mMoreAt(i) & vbTab & EventText(i) & vbTab & FaceText(i) & vbTab & s & vbTab & held & vbTab & slots & vbTab & procs & vbLf
            End If
        End If
    Next
End Function

' How a variable of type Ty is given back: s a String, o an object, a an array, v a Variant, u and the Type's symbol; "-": there is nothing to give back.
Public Function HeldKind(ByVal Ty As Long) As String
    HeldKind = "-"
    If Ty = TY_STRING Then
        HeldKind = "s"
    ElseIf IsClassType(Ty) Then
        HeldKind = "o"
    ElseIf IsArrayType(Ty) Then
        HeldKind = "a"
    ElseIf Ty = TY_VARIANT Then
        HeldKind = "v"
    ElseIf IsUdtType(Ty) Then
        If UdtHolds(Ty - TY_UDT, 3) Then HeldKind = "u" & mMod(mUdtModule(Ty - TY_UDT)).SymbolName & "." & mUdtName(Ty - TY_UDT)
    End If
End Function

' The variables that every object of class M has, when the text may have others: "place kind|place kind|".
Public Property Get HeldList(ByVal M As Long) As String
    If mClassReady Then HeldList = mHeld(M)
End Property

' The Type of module and name Name ("Module.name"), or -1.
Public Function UdtNamed(ByVal Name As String) As Long
    Dim i As Long
    UdtNamed = -1
    For i = 0 To mUdtCount - 1
        If mMod(mUdtModule(i)).SymbolName & "." & mUdtName(i) = Name Then UdtNamed = i: Exit Function
    Next
End Function

' Where an object of class M has the address of the variables that it got later, or 0.
Public Property Get MoreAt(ByVal M As Long) As Long
    If mClassReady Then MoreAt = mMoreAt(M)
End Property

' The symbol for a variable that came with a patch, by which its place is found (std-lib's DebugTalk.DebugPart); "": the object has it as always.
Public Function PartSymbol(ByVal M As Long, ByVal K As Long) As String
    If FieldPart(M, K) <> "" Then PartSymbol = mMod(M).SymbolName & ".$part" & FieldPart(M, K) & "." & FieldKey(M, K)
End Function

Private Function FieldPart(ByVal M As Long, ByVal K As Long) As String
    FieldPart = mFieldPart(mClassFirstField(M) + K)
End Function

' How many bytes field k of class M takes.
Public Function FieldSize(ByVal M As Long, ByVal K As Long) As Long
    Dim ty As Long
    ty = mMod(M).TypeId(FieldNode(M, K))
    FieldSize = 8
    If IsUdtType(ty) Or IsFixStr(ty) Or StoreSize(ty) > 8 Then FieldSize = StoreSize(ty)
End Function

' Field k of class M in the names of its Get, Let and Set: one that a patch brought is not one of that name that was there before.
Public Function FieldText(ByVal M As Long, ByVal K As Long) As String
    FieldText = mMod(M).Text(FieldNode(M, K))
    If FieldPart(M, K) <> "" Then FieldText = "$" & FieldPart(M, K) & "." & FieldText
End Function

' Slot j of class M is not in the vtable of the objects that exist: its procedure is called directly.
Public Property Get SlotAdded(ByVal M As Long, ByVal j As Long) As Boolean
    SlotAdded = mSlotAdded(mClassFirstSlot(M) + j)
End Property

Public Property Get SlotGone(ByVal M As Long, ByVal j As Long) As String
    SlotGone = mSlotGone(mClassFirstSlot(M) + j)
End Property

' How many members the vtable of class M has.
Public Property Get VtableSlots(ByVal M As Long) As Long
    VtableSlots = mVtSlots(M)
End Property

' PerThread variables have their place in the thread's block, after what Runtime keeps there (vb6-lang/03-threads.md "PerThread").
Public Sub PlaceThreadVars(ByVal Diag As Diagnostics)
    Dim i As Long, off As Long, sz As Long, al As Long, mm As SourceModule, n As Long, part As Long, places As Boolean
    ReDim mVarThreadAt(0 To mVarCount): ReDim mVarThreadSize(0 To mVarCount)
    If OwnPerThread Then
        ' (Static locals and the objects of predeclared classes too)
        For i = 0 To mVarCount - 1
            Set mm = mMod(mVarModule(i))
            If Not mm.IsLibrary And Not VarIsConst(i) Then mm.Flags(mVarNode(i)) = mm.Flags(mVarNode(i)) Or DF_PERTHREAD
        Next
    End If
    ' (where each thread has all of the program's those are together, in front: SysServe.HereEnd)
    For part = IIf(OwnPerThread, 0, 1) To 1
    For i = 0 To mVarCount - 1
        Set mm = mMod(mVarModule(i))
        n = mVarNode(i)
        If ManyHomes Then If (mm.Flags(n) And DF_FORMTHREAD) <> 0 Then mm.Flags(n) = mm.Flags(n) Or DF_PERTHREAD
        places = (mm.Flags(n) And DF_PERTHREAD) <> 0
        If OwnPerThread Then If mm.IsLibrary <> (part = 1) Then places = False
        If places Then
            TypeLayout mm.TypeId(n), sz, al, Diag
            If al < 8 Then al = 8               ' (as the other module variables)
            If Not PlaceNext(off, sz, al) Then Diag.Add mm.FileName, mm.NodeLine(n), "the PerThread variables take more than 2 GB": Exit Sub
            mVarThreadAt(i) = off - sz: mVarThreadSize(i) = sz
        End If
    Next
    If part = 0 Then OwnThreadBytes = off
    Next
    If Not PlaceNext(off, 0, 8) Then Exit Sub
    ThreadBytes = off
End Sub

' Where the lines of each module of the program are in the debugger's map (compiler/DESIGN.md "The debugger").
Public Sub PlaceDebug()
    Dim i As Long, k As Long, all As String, file As String
    ReDim mDebugAt(0 To mModCount)
    For i = 0 To mProcCount - 1
        ' (a Declare that gives an object: what its hidden procedure gives is Set)
        If Left$(mProcName(i), 9) = "$declare." Then
            If IsClassType(mMod(mProcModule(i)).TypeId(mProcNode(i))) Then mMod(mProcModule(i)).MakeSet mMod(mProcModule(i)).B(mProcNode(i))
        End If
    Next
    DebugBytes = 16
    Places = "|"
    For i = 0 To mModCount - 1
        If Debugged(i) Then
            mDebugAt(i) = DebugBytes
            If mMod(i).TokCount > 0 Then DebugBytes = DebugBytes + mMod(i).TokLine(mMod(i).TokCount - 1)
            If mMod(i).CodeLines > 0 Then DebugBytes = mDebugAt(i) + mMod(i).CodeLines
            If mMod(i).IsLibrary Then DebugBytes = mDebugAt(i) + mMod(i).TokLine(mMod(i).TokCount - 1) - mMod(i).CopyAt + 1
            DebugBytes = DebugBytes + 2
            Places = Places & i & ":" & mDebugAt(i) & ":" & (DebugBytes - mDebugAt(i)) & "|"
            If Moved <> "" And Not mMod(i).IsLibrary Then
                file = PathKey(mMod(i).FileName)
                k = InStr(vbLf & Moved, vbLf & file & vbTab)
                If k = 0 Then all = all & i & "=1-0>1|" Else all = all & i & "=" & Mid$(Moved, k + Len(file) + 1, InStr(k, Moved, vbLf) - k - Len(file) - 1) & "|"
            End If
        End If
    Next
    Moved = "|" & all
End Sub

Public Function DebugAt(ByVal M As Long) As Long
    DebugAt = mDebugAt(M)
End Function

' The debugger sees module M: one of the program's own, or of the library one with copies, of which it sees those.
Public Function Debugged(ByVal M As Long) As Boolean
    Debugged = DebugBuild And (Not mMod(M).IsLibrary Or mMod(M).CopyNode > 0) And mMod(M).ComKind = 0
End Function

Public Property Get VarThreadAt(ByVal i As Long) As Long
    VarThreadAt = mVarThreadAt(i)
End Property

' What the program's own code has to do with COM (compiler/DESIGN.md "COM"). What the library needs shows when it is made: NeedsCom.
Public Sub LookForCom()
    Dim i As Long, n As Long, p As Long, level As Long, mm As SourceModule, lib As String
    For i = 0 To mModCount - 1
        If Not mMod(i).IsLibrary Then
            If (IsComponent Or IsLive) And mMod(i).PageNames <> "" Then HasPages = True
            For n = 1 To mMod(i).NodeCount - 1
                If Not HasPages Then HasPages = (LCase$(mMod(i).Text(n)) = "showpropertypages")
                If Not mLooks Then
                    Select Case LCase$(mMod(i).Text(n))
                    Case "font", "stdfont", "picture", "stdpicture", "ifontdisp", "ipicturedisp", "loadpicture", "image", "icon": mLooks = True
                    End Select
                End If
                If mMod(i).Kind(n) = ND_NAME Or mMod(i).Kind(n) = ND_MEMBER Then
                    Select Case LCase$(mMod(i).Text(n))
                    Case "createobject", "getobject": level = 2: CreatesByName = True
                    Case "objptr": level = 2
                    End Select
                End If
            Next
        End If
    Next
    If mHasCom Or IsComponent Then level = 2
    ' a Declare that takes or gives objects or Variants, or writes to any variable
    For i = 0 To mProcCount - 1
        Set mm = mMod(mProcModule(i))
        If mProcIsDeclare(i) And Not mm.IsLibrary Then
            ' (VB6 has COM ready in every program; these libraries, which most programs use, never need it)
            lib = LCase$(mm.Text2(mProcNode(i)))
            If Right$(lib, 4) = ".dll" Then lib = Left$(lib, Len(lib) - 4)
            If InStr("|kernel32|user32|gdi32|advapi32|ntdll|winmm|msvcrt|ucrtbase|version|ws2_32|wsock32|psapi|", "|" & lib & "|") = 0 And _
                Not TargetLinux Then ComAtStart = True
            If MayGiveObject(mm.TypeId(mProcNode(i))) Then level = 2
            p = mm.A(mProcNode(i))
            Do While p <> 0
                If MayGiveObject(mm.TypeId(p)) Then level = 2
                If mm.Text2(p) = "any" And level = 0 Then level = 1
                p = mm.NextNode(p)
            Loop
        End If
    Next
    ' (a Declare As Any may be added while the program runs)
    If Edits And level = 0 Then level = 1
    ' (on Linux a Declare gets no objects of others: only UBE's components have them)
    If TargetLinux And Not (mHasCom Or IsComponent Or CreatesByName) Then level = 0
    ComLevel = level
    LooksAtStart = mLooks And (mHasCom Or CreatesByName) And level = 2
End Sub

' What was made needs COM (NeedsCom): it is made again with it.
Public Sub TakeCom()
    ComLevel = 2
    LooksAtStart = mLooks
End Sub

' Uses of windows by other threads than theirs are carried (std-lib's Carry). Of libraries (ActiveX DLL and OCX) only in those where each thread of
' the host has its own windows and that start threads themselves; not yet in what the IDE runs at design time.
' (LookForLocks is before the layout of the classes, which depends on it.)
Public Property Get Carries() As Boolean
    Carries = HasThreads And Not (IsLive Or Bare Or (IsComponent And Not OutOfProcess And Not OwnPerThread))
End Property

' Where an object of class M has the number of its thread (Carry.CarryHome), 0: none.
Public Property Get HomeAt(ByVal M As Long) As Long
    HomeAt = mHomeAt(M)
End Property

' An object of class M belongs to nobody when it is made, and to the thread that loads it: a form and what is on it.
Public Function LoadsHome(ByVal M As Long) As Boolean
    Do While M >= 0
        If LCase$(mMod(M).NoteOf("", "homes")) = "loads" Then LoadsHome = True: Exit Function
        M = mClassBase(M)
    Loop
End Function

' Each thread has windows of its own, and what the library knows of them (PerFormThread).
Public Property Get ManyHomes() As Boolean
    ManyHomes = OwnPerThread Or Carries
End Property

' Whether procedure Node of library module M is one of those: the door of the windows it belongs to ("module.procedure"), else "". Its class says it, or
' one that this extends: Attribute VB_Ext_KEY = "CarriedBy", "module.procedure" and "Carried", with the names of members that count though they are not Public
' (in a module: of all that count), "-" for none, "?" when no window is needed for them. Needs: nothing can be done before some thread has the windows.
Public Function DoorOf(ByVal M As Long, ByVal Node As Long, ByRef Needs As Boolean) As String
    Dim k As Long, marks As String, name As String
    If Not mMod(M).IsLibrary Then Exit Function
    If ManyHomes Then If mHomeAt(M) = 0 Then Exit Function
    k = M
    Do
        marks = LCase$(mMod(k).NoteOf("", "carried"))
        If marks <> "" Then Exit Do
        If Not mMod(k).IsClass Then Exit Function
        k = mClassBase(k)
        If k < 0 Then Exit Function
    Loop
    If marks = "-" Then Exit Function
    name = LCase$(mMod(M).Text(Node))
    Needs = InStr(marks, "?") = 0
    If mMod(M).IsClass And name = "class_terminate" Then
        ' (most objects can go on any thread, and who lets one go is not to wait for a busy one)
        If InStr(" " & marks & " ", " class_terminate ") = 0 Then If Not LoadsHome(M) Then Exit Function
        Needs = False
    ElseIf InStr(" " & marks & " ", " !" & name & " ") > 0 Then
        Exit Function                                       ' (it sees to that itself)
    ElseIf InStr(" " & marks & " ", " " & name & " ") = 0 Then
        If Not mMod(M).IsClass Or (mMod(M).Flags(Node) And PF_PUBLIC) = 0 Then Exit Function
    End If
    DoorOf = mMod(k).NoteOf("", "carriedby")
End Function

' What the program is made for, all of it: a patch must fit the program that runs (-edit).
Public Property Get Abilities() As String
    Abilities = ComLevel & "|" & IIf(ComAtStart, 1, 0) & "|" & IIf(LooksAtStart, 1, 0) & "|" & IIf(CreatesByName, 1, 0) & "|" & IIf(HasPages, 1, 0) & "|" & _
        IIf(HasLocks, 1, 0) & "|" & IIf(HasThreads, 1, 0) & "|" & ThreadFrees & "|" & ThreadBytes & ";" & ThreadText()
End Property

' The PerThread variables, each "name>type and size>place;". (A Static local is one where each thread has all variables for itself: OwnPerThread.)
Private Function ThreadText() As String
    Dim i As Long, sb As TextBuilder
    Set sb = New TextBuilder
    For i = 0 To mVarCount - 1
        If IsThreadVar(i) Then sb.Append LCase$(VarSymbol(i)) & ">" & ThreadSort(i) & ">" & mVarThreadAt(i) & ";"
    Next
    ThreadText = sb.ToText()
End Function

Private Function IsThreadVar(ByVal i As Long) As Boolean
    IsThreadVar = (mMod(mVarModule(i)).Flags(mVarNode(i)) And DF_PERTHREAD) <> 0
End Function

Private Function ThreadSort(ByVal i As Long) As String
    Dim ty As Long, mm As SourceModule
    Set mm = mMod(mVarModule(i))
    ty = mm.TypeId(mVarNode(i))
    If IsArrayType(ty) Then ThreadSort = "()": ty = ElemType(ty)
    ' (the number of a class or a Type may be another one after a change, its name is the same)
    If mm.TypeText(mVarNode(i)) = "" Then ThreadSort = ty & ThreadSort Else ThreadSort = LCase$(mm.TypeText(mVarNode(i))) & ThreadSort
    ThreadSort = ThreadSort & "," & mVarThreadSize(i)
End Function

' The threads that run have the block that they started with, Had: each PerThread variable is where it was, those that are gone leave their place empty.
' A new one has no place. The result: why the changed code does not fit.
Private Function FitThreadVars(ByVal Had As String) As String
    Dim i As Long, k As Long, w() As String, all As String
    all = ";" & Had
    For i = 0 To mVarCount - 1
        If IsThreadVar(i) Then
            k = InStr(all, ";" & LCase$(VarSymbol(i)) & ">")
            If k = 0 Then FitThreadVars = "its PerThread variables have changed": Exit Function
            w = Split(Mid$(all, k + 1, InStr(k + 1, all, ";") - k - 1), ">")
            If w(1) <> ThreadSort(i) Then FitThreadVars = "the declaration of " & mMod(mVarModule(i)).Text(mVarNode(i)) & " has changed": Exit Function
            mVarThreadAt(i) = CLng(w(2))
        End If
    Next
    ThreadBytes = CLng(Split(Had, ";")(0))
End Function

' The code is made for the program that runs, whose Abilities are Had: also when the changed code no longer needs one of them. The result: what
' the changed code needs and the program does not have.
Public Function FitTo(ByVal Had As String) As String
    Dim h() As String, now() As String, k As Long
    h = Split(Had, "|")
    now = Split(Abilities, "|")
    If UBound(h) <> UBound(now) Then FitTo = "its folder is of another compiler": Exit Function
    HadThreadFrees = h(7)
    For k = 6 To 0 Step -1
        If Val(now(k)) > Val(h(k)) Then FitTo = Split(NEW_ABILITIES, "|")(k)
    Next
    If FitTo <> "" Then Exit Function
    FitTo = FitThreadVars(h(8))
    If FitTo <> "" Then Exit Function
    ComLevel = Val(h(0))
    ComAtStart = (h(1) = "1")
    LooksAtStart = (h(2) = "1")
    CreatesByName = (h(3) = "1")
    HasPages = (h(4) = "1")
    HasLocks = (h(5) = "1")
    HasThreads = (h(6) = "1")
End Function

Private Function MayGiveObject(ByVal Ty As Long) As Boolean
    If IsArrayType(Ty) Then Ty = ElemType(Ty)
    MayGiveObject = (Ty = TY_VARIANT Or IsClassType(Ty))
End Function

' The program may lock an object: it has a SyncLock, or names Mutex.
Public Sub LookForLocks()
    Dim i As Long, n As Long
    If IsLive Then HasLocks = True: HasThreads = True
    ' (the objects of the program that runs have the shape that they have: FitTo)
    If HadAbilities <> "" Then If Split(HadAbilities, "|")(6) = "1" Then HasThreads = True
    For i = 0 To mModCount - 1
        If Not mMod(i).IsLibrary Then
            For n = 1 To mMod(i).NodeCount - 1
                If mMod(i).Kind(n) = ND_SYNCLOCK Then HasLocks = True
                If LCase$(Right$(mMod(i).TypeText(n), 5)) = "mutex" Then HasLocks = True
                If mMod(i).Kind(n) = ND_CALLNEW Then HasThreads = True
                ' (CreateThread and its like of the system)
                If mMod(i).Kind(n) = ND_DECLARE Then If InStr(LCase$(mMod(i).Text3(n)), "thread") > 0 Then HasThreads = True
            Next
        End If
    Next
End Sub

' Off moves up to a multiple of Al, then on by Sz. False when that passes 2 GB.
Private Function PlaceNext(ByRef Off As Long, ByVal Sz As Long, ByVal Al As Long) As Boolean
    If Off > MAX_SIZE - (Al - 1) Then Exit Function
    Off = ((Off + Al - 1) \ Al) * Al
    If Off > MAX_SIZE - Sz Then Exit Function
    Off = Off + Sz
    PlaceNext = True
End Function

Public Property Get ClassIfaceCount(ByVal M As Long) As Long
    ClassIfaceCount = mClassIfaceCount(M)
End Property

' The class module of the k-th interface class M implements.
Public Property Get ClassIface(ByVal M As Long, ByVal k As Long) As Long
    ClassIface = mIfaceModule(mClassFirstIface(M) + k)
End Property

Public Property Get ClassIfaceNode(ByVal M As Long, ByVal k As Long) As Long
    ClassIfaceNode = mIfaceNode(mClassFirstIface(M) + k)
End Property

' Where the vtable pointer of the k-th interface sits in the object.
Public Property Get IfaceOffset(ByVal M As Long, ByVal k As Long) As Long
    IfaceOffset = mIfaceStart(M) + 8 * k
End Property

Public Property Get ClassSlotCount(ByVal M As Long) As Long
    ClassSlotCount = mClassSlotCount(M)
End Property

Public Property Get SlotName(ByVal M As Long, ByVal j As Long) As String
    SlotName = mSlotName(mClassFirstSlot(M) + j)
End Property

Public Property Get SlotKind(ByVal M As Long, ByVal j As Long) As Long
    SlotKind = mSlotKind(mClassFirstSlot(M) + j)
End Property

' The procedure behind slot j, or -1 when the slot is the Get, Let or Set of a Public variable.
Public Property Get SlotProc(ByVal M As Long, ByVal j As Long) As Long
    SlotProc = mSlotProc(mClassFirstSlot(M) + j)
End Property

' The field (number among the class's fields) behind slot j, or -1.
Public Property Get SlotField(ByVal M As Long, ByVal j As Long) As Long
    SlotField = mSlotField(mClassFirstSlot(M) + j)
End Property

' Slot j of class M is a Friend member: only std-lib may name it.
Public Property Get SlotFriend(ByVal M As Long, ByVal j As Long) As Boolean
    SlotFriend = mSlotFriend(mClassFirstSlot(M) + j)
End Property

' The slot of member Name of kind Kind (PK_*) in class M, or -1. (From the end: a class's own members are found before what it inherits.)
Public Function FindSlot(ByVal M As Long, ByVal Name As String, ByVal Kind As Long) As Long
    Dim j As Long
    FindSlot = -1
    Name = LCase$(Name)
    For j = mClassSlotCount(M) - 1 To 0 Step -1
        If LCase$(mSlotName(mClassFirstSlot(M) + j)) = Name And mSlotKind(mClassFirstSlot(M) + j) = Kind Then
            FindSlot = j: Exit Function
        End If
    Next
End Function

' The same for code that std-lib or the compiler wrote (Made): of an ActiveX control what it inherits comes first, else its own members.
Public Function FindSlotFor(ByVal M As Long, ByVal Name As String, ByVal Kind As Long, ByVal Made As Boolean) As Long
    FindSlotFor = -1
    If Made Then If mMod(M).ComKind = 5 Then FindSlotFor = FindSlot(mClassBase(M), Name, Kind)
    If FindSlotFor < 0 Then FindSlotFor = FindSlot(M, Name, Kind)
    ' (o.[_Default], the hidden name that VB6's library has for the default member)
    If FindSlotFor < 0 Then If LCase$(Name) = "_default" Then If mMod(M).IsLibrary And mClassDefault(M) <> "" Then FindSlotFor = FindSlot(M, mClassDefault(M), Kind)
End Function

' ---- UserControls of the program (compiler/DESIGN.md "UserControls"): the class of the .ctl, and Name@, which forms see

' Class M is Name@: the class of the .ctl, whose members follow those of M. Else -1.
Public Function InnerOf(ByVal M As Long) As Long
    InnerOf = -1
    If mClassReady Then InnerOf = mInner(M)
End Function

' Class M or one that it extends is std-lib's class Name.
Public Function Extends(ByVal M As Long, ByVal Name As String) As Boolean
    Do While M >= 0
        If mMod(M).IsLibrary Then If mMod(M).ModuleName = Name Then Extends = True: Exit Function
        M = mClassBase(M)
    Loop
End Function

' Class M is that of a .ctl.
Public Function IsControlClass(ByVal M As Long) As Boolean
    IsControlClass = (mMod(M).FormKind = OWN_CONTROL)
End Function

' The properties that std-lib's property pages use by name: "name|name|".
Public Function LookNames() As String
    Dim i As Long
    For i = 0 To mModCount - 1
        LookNames = LookNames & mMod(i).LookNames
    Next
End Function

' The properties of UserControls that std-lib's data binding uses by name.
Public Function BoundNames() As String
    Dim i As Long
    For i = 0 To mModCount - 1
        BoundNames = BoundNames & mMod(i).BoundNames
        ' (what Feed asks of the records, which may be a class of the program)
        If mMod(i).IsLibrary And mMod(i).ModuleName = "Feed" Then If ClassWanted(i) Then BoundNames = BoundNames & "fields|value|type|bof|eof|editmode|"
    Next
End Function

' Class M is that of a .pag.
Public Function IsPageClass(ByVal M As Long) As Boolean
    IsPageClass = (mMod(M).FormKind = OWN_PAGE)
End Function

' Class M is that of a .dob.
Public Function IsDocClass(ByVal M As Long) As Boolean
    IsDocClass = (mMod(M).FormKind = OWN_DOC)
End Function

' Code in FromModule sees slot j of class M: of a UserControl others see only what its module declares, without the controls on it.
Public Function SlotSeen(ByVal M As Long, ByVal j As Long, ByVal FromModule As Long) As Boolean
    Dim k As Long
    SlotSeen = True
    If M = FromModule Then Exit Function
    If j < BehaviorSlots(M) Then If FromModule < 0 Then SlotSeen = False: Exit Function Else SlotSeen = mMod(FromModule).IsLibrary: Exit Function
    If Not IsControlClass(M) Then Exit Function
    If j < mClassSlotCount(mClassBase(M)) Then SlotSeen = False: Exit Function
    k = SlotField(M, j)
    If k >= 0 Then SlotSeen = (mMod(M).Flags(FieldNode(M, k)) And DF_CONTROL) = 0
End Function

' How many members class M has from the class of std-lib's that Persistable or a data behaviour made it extend (SourceModule.TakeBehaviors):
' PropertyChanged and such, which only the class itself sees, and which one that implements it does not have.
Public Function BehaviorSlots(ByVal M As Long) As Long
    Do While M >= 0
        If mMod(M).FormKind = "Class" Then BehaviorSlots = mClassSlotCount(mClassBase(M)): Exit Function
        M = mClassBase(M)
    Loop
End Function

' Event k of class M is one that the module of a UserControl declares itself.
Public Function EventIsOwn(ByVal M As Long, ByVal k As Long) As Boolean
    EventIsOwn = (EventModule(M, k) = M)
End Function

' Where an object of class M (Name@) keeps the address of its inner object.
Public Property Get InnerPlace(ByVal M As Long) As Long
    InnerPlace = FieldOffset(mClassBase(M), FindFieldIn(mClassBase(M), "mInside"))
End Property

' The number that event 0 of the inner class has, when counted with those of M, which come after them.
Public Property Get InnerEventShift(ByVal M As Long) As Long
    InnerEventShift = mClassEventCount(mClassBase(M)) - mClassEventCount(mClassBase(mInner(M)))
End Property

' What forms see of the UserControl of class M.
Public Function OuterOf(ByVal M As Long) As Long
    OuterOf = M + 1
End Function

' Class_Initialize or Class_Terminate of class M (a Private Sub without parameters), or -1.
Public Function ClassEvent(ByVal M As Long, ByVal Name As String) As Long
    Dim i As Long
    ' a form's are Form_Initialize and Form_Terminate
    ClassEvent = -1
    If mMod(M).FormKind <> "" Then
        If (IsControlClass(M) Or IsPageClass(M)) And LCase$(Name) = "class_initialize" Then Exit Function     ' (std-lib raises it, once the controls are there)
        If IsDocClass(M) And LCase$(Name) = "class_initialize" Then Name = "@born" Else Name = mMod(M).FormKind & Mid$(Name, 6)     ' (see FormFile.WriteDocument)
    End If
    i = FindProcKind(Name, M, PK_PLAIN)
    If i < 0 Then Exit Function
    If (mMod(M).Flags(mProcNode(i)) And PF_FUNCTION) <> 0 Then Exit Function
    ClassEvent = i
End Function

Public Function IsClassType(ByVal Ty As Long) As Boolean
    IsClassType = (Ty >= TY_CLASS And Ty < TY_FIXSTR)
End Function

' String * n (compiler/DESIGN.md "Fixed-length strings").
Public Function IsFixStr(ByVal Ty As Long) As Boolean
    IsFixStr = (Ty >= TY_FIXSTR And Ty < TY_UDT)
End Function

' n of the fixed-length String type Ty.
Public Function FixLen(ByVal Ty As Long) As Long
    FixLen = mFixLen(Ty - TY_FIXSTR)
End Function

' The type String * n (one type per length, made while ResolveTypes runs, only read afterwards).
Private Function FixStrType(ByVal N As Long) As Long
    Dim i As Long
    For i = 0 To mFixCount - 1
        If mFixLen(i) = N Then FixStrType = TY_FIXSTR + i: Exit Function
    Next
    If mFixCount > UBound(mFixLen) Then ReDim Preserve mFixLen(0 To 2 * mFixCount)
    mFixLen(mFixCount) = N
    FixStrType = TY_FIXSTR + mFixCount
    mFixCount = mFixCount + 1
End Function

Public Function IsUdtType(ByVal Ty As Long) As Boolean
    IsUdtType = (Ty >= TY_UDT)
End Function

' Arrays: "array of T" is the type -T - 1, so no test for a class or a number type takes it.
Public Function IsArrayType(ByVal Ty As Long) As Boolean
    IsArrayType = (Ty < 0)
End Function

Public Function ArrayOf(ByVal ElemTy As Long) As Long
    ArrayOf = -ElemTy - 1
End Function

Public Function ElemType(ByVal ArrayTy As Long) As Long
    ElemType = -ArrayTy - 1
End Function

' The program has a Type, Enum or class Name that code in module M sees (a LongLong or LongPtr of its own, as many programs for VB6 have).
Private Function HasOwnType(ByVal Name As String, ByVal M As Long) As Boolean
    Dim i As Long, amb As Boolean
    If mMod(M).IsLibrary Then Exit Function
    HasOwnType = True
    i = FindUdt(Name, M, amb)
    If i >= 0 Then If Not mMod(mUdtModule(i)).IsLibrary Then Exit Function
    i = FindEnum(Name, M, amb)
    If i >= 0 Then If Not mMod(mEnumModule(i)).IsLibrary Then Exit Function
    i = FindClass(Name, M)
    If i >= 0 Then If Not mMod(i).IsLibrary Then Exit Function
    HasOwnType = False
End Function

' Every type written as a name (As Class, New Class, TypeOf .. Is Class, Implements Class, As Type) becomes
' the class's or the user-defined type's type. Then the Types are laid out, and the slots, interfaces and
' fields of every class are made.
Public Sub ResolveTypes(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, mm As SourceModule, ci As Long, ui As Long, amb As Boolean, ty As Long
    Dim ei As Long, eamb As Boolean, el As Long, cl As Long, ul As Long
    Const FAR_LEVEL As Long = 9
    EnsureClassArrays
    ' As Object, and As IUnknown when the program has no class of that name
    mObjectClass = -1
    For i = 0 To mModCount - 1
        If mMod(i).IsClass And mMod(i).IsLibrary And mMod(i).ModuleName = "Object" Then mObjectClass = i
    Next
    If mObjectClass < 0 Then Lacks "the class Object"
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        For n = 1 To mm.NodeCount - 1
            If mm.TypeText(n) <> "" Then
                Select Case mm.TypeId(n)
                Case TY_LONGLONG, TY_LONG128, TY_DECIMAL
                    If HasOwnType(mm.TypeText(n), i) Then mm.TypeId(n) = TY_UNRESOLVED Else mm.TypeText(n) = ""
                Case ArrayOf(TY_LONGLONG), ArrayOf(TY_LONG128), ArrayOf(TY_DECIMAL)
                    If HasOwnType(mm.TypeText(n), i) Then mm.TypeId(n) = ArrayOf(TY_UNRESOLVED) Else mm.TypeText(n) = ""
                End Select
            End If
            If mm.TypeId(n) = TY_UNRESOLVED Or mm.TypeId(n) = ArrayOf(TY_UNRESOLVED) Then
                If LCase$(mm.TypeText(n)) = "iunknown" Then
                    If FindClass("iunknown", i) < 0 Then
                        If mm.TypeId(n) = TY_UNRESOLVED Then mm.TypeId(n) = TY_OBJECT Else mm.TypeId(n) = ArrayOf(TY_OBJECT)
                    End If
                End If
            End If
            If mm.TypeId(n) = TY_OBJECT Then
                mm.TypeId(n) = TY_CLASS + mObjectClass
                If mm.Kind(n) = ND_NEW Or (mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_NEW) <> 0) Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "Object cannot be made with New"
                End If
            ElseIf mm.TypeId(n) = ArrayOf(TY_OBJECT) Then
                mm.TypeId(n) = ArrayOf(TY_CLASS + mObjectClass)
            End If
            If mm.Kind(n) = ND_IMPLEMENTS Then
                If LCase$(mm.TypeText(n)) = "object" Then Diag.Add mm.FileName, mm.NodeLine(n), "Object cannot be implemented"
            End If
        Next
    Next
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        For n = 1 To mm.NodeCount - 1
            If InStr(mm.TypeText(n), ".") > 0 Then
                ResolveQualifiedType mm, i, n, Diag
            ElseIf mm.TypeId(n) = TY_UNRESOLVED Or mm.TypeId(n) = ArrayOf(TY_UNRESOLVED) Or mm.Kind(n) = ND_IMPLEMENTS Then
                ci = FindClass(mm.TypeText(n), i)
                ui = FindUdt(mm.TypeText(n), i, amb)
                ' a class, a Type and an Enum of one name: the nearest is meant (NameLevel)
                ei = FindEnum(mm.TypeText(n), i, eamb)
                If mm.Kind(n) = ND_IMPLEMENTS And ci >= 0 Then
                    ' of an interface of a type library: what a class of the program implements (ComTypes.WriteFace)
                    If mMod(ci).ComKind = 2 Then
                        ci = FindClass(mMod(ci).ModuleName & "!", i)
                        If ci < 0 Then Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " cannot be implemented: it has no table of members"
                    End If
                End If
                cl = FAR_LEVEL: ul = FAR_LEVEL: el = FAR_LEVEL
                If ci >= 0 Then cl = NameLevel(ci, i)
                If ui >= 0 Then ul = NameLevel(mUdtModule(ui), i)
                If ei >= 0 Then el = NameLevel(mEnumModule(ei), i)
                If cl > ul Or cl > el Then ci = -1
                If ul > cl Or ul > el Then ui = -1: amb = False
                If el > cl Or el > ul Then ei = -1: eamb = False
                ' (a class and an Enum of the program with one name: CheckEnums has the message)
                If ei >= 0 And ci >= 0 Then ei = -1: eamb = False
                ty = TY_NONE
                If eamb Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the Enum " & mm.TypeText(n) & " is in more than one module"
                ElseIf ei >= 0 And ui >= 0 And Not amb Then
                    Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is both a Type and an Enum"
                ElseIf ei >= 0 And Not amb Then
                    If mm.Kind(n) = ND_IMPLEMENTS Or mm.Kind(n) = ND_NEW Or mm.Kind(n) = ND_TYPEOF Then
                        Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is an Enum, not a class"
                    ElseIf mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_NEW) <> 0 Then
                        Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is an Enum, not a class"
                    ElseIf mm.Kind(n) = ND_REDIM And (mm.Flags(n) And 2) <> 0 Then
                        Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is an Enum, not a class"
                    Else
                        ty = TY_LONG
                    End If
                ElseIf amb Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the Type " & mm.TypeText(n) & " is in more than one module"
                ElseIf ci >= 0 And ui >= 0 Then
                    Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is both a class and a Type"
                ElseIf ui >= 0 Then
                    If mm.Kind(n) = ND_IMPLEMENTS Or mm.Kind(n) = ND_NEW Then
                        Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is a Type, not a class"
                    Else
                        ty = TY_UDT + ui
                    End If
                ElseIf ci >= 0 Then
                    ty = TY_CLASS + ci
                    If mMod(ci).NotCreatable And mMod(ci).IsLibrary And Not mm.IsLibrary And Not mm.IsMade(n) Then
                        If mm.Kind(n) = ND_NEW Or (mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_NEW) <> 0) Then
                            Diag.Add mm.FileName, mm.NodeLine(n), mMod(ci).ModuleName & " cannot be made with New"
                        End If
                    ElseIf mMod(ci).FormKind = OWN_CONTROL And Not mm.IsMade(n) Then
                        If mm.Kind(n) = ND_NEW Or (mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_NEW) <> 0) Then
                            Diag.Add mm.FileName, mm.NodeLine(n), "the control " & mMod(ci).ModuleName & " cannot be made with New: put it on a form, or use Controls.Add"
                        End If
                    End If
                ElseIf OleAlias(mm.TypeText(n)) <> TY_NONE And (mm.Kind(n) = ND_DIM Or mm.Kind(n) = ND_PARAM Or mm.Kind(n) = ND_PROC Or mm.Kind(n) = ND_DECLARE Or mm.Kind(n) = ND_REDIM) Then
                    ty = OleAlias(mm.TypeText(n))
                Else
                    Diag.Add mm.FileName, mm.NodeLine(n), "unknown type " & mm.TypeText(n)
                End If
                If ty <> TY_NONE Then
                    If mm.TypeId(n) = ArrayOf(TY_UNRESOLVED) Then mm.TypeId(n) = ArrayOf(ty) Else mm.TypeId(n) = ty
                End If
            End If
        Next
    Next
    ResolveFixedLengths Diag
    If Diag.Count > 0 Then Exit Sub
    CheckUdtUses Diag
    For ui = 0 To mUdtCount - 1
        LayoutUdt ui, Diag
    Next
    If Diag.Count > 0 Then Exit Sub
    WorkOutHolds
    ReDim mFieldOffset(0 To mFieldCount): ReDim mFieldPart(0 To mFieldCount): ReDim mClassSize(0 To mModCount)
    ReDim mClassFirstEvent(0 To mModCount): ReDim mClassEventCount(0 To mModCount)
    ReDim mHomeAt(0 To mModCount)
    ReDim mEventListOffset(0 To mModCount): ReDim mEventNode(0 To 15): ReDim mEventModule(0 To 15): ReDim mEventHidden(0 To 15): mEventCount = 0
    For i = 0 To mModCount - 1
        If mMod(i).IsClass Then BuildClass i, Diag
    Next
    LookForPrevious
End Sub

' Whether the program or std-lib names App.PrevInstance: a program that does takes its place at the start (CodeGen.GenerateEntry).
Private Sub LookForPrevious()
    Dim i As Long, n As Long, mm As SourceModule
    mAsksPrevious = False
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        For n = 1 To mm.NodeCount - 1
            If mm.Kind(n) = ND_MEMBER Then
                If Len(mm.Text(n)) = 12 Then If LCase$(mm.Text(n)) = "previnstance" Then mAsksPrevious = True: Exit Sub
            End If
        Next
    Next
End Sub

Public Property Get AsksPrevious() As Boolean
    AsksPrevious = mAsksPrevious
End Property

' Slot j of class M can be called: it stays in the vtable.
Public Function SlotWanted(ByVal M As Long, ByVal j As Long) As Boolean
    SlotWanted = True
    If Not SlotOfLibrary(M, j) Then Exit Function
    Do While M >= 0
        If j < mClassSlotCount(M) Then If mSlotCalled(mClassFirstSlot(M) + j) Then Exit Function
        M = mClassBase(M)
    Loop
    SlotWanted = False
End Function

Public Property Get SlotIndex(ByVal M As Long, ByVal j As Long) As Long
    SlotIndex = mClassFirstSlot(M) + j
End Property

Public Property Get SlotTotal() As Long
    SlotTotal = mSlotCount
End Property

' ---- what is used
' The program's own modules are made whole; of std-lib only the procedures, classes and vtable slots that something made so far
' refers to. The code generators note what they refer to (CodeGen.Want), and between their rounds it is taken over here.
Public Sub StartWants(ByVal Whole As Boolean)
    Dim i As Long, k As Long
    mWhole = Whole
    ReDim mProcWanted(0 To mProcCount): ReDim mProcNext(0 To mProcCount)
    ReDim mPendFirst(0 To mModCount): ReDim mPendLast(0 To mModCount)
    ReDim mClassWanted(0 To mModCount): ReDim mClassPending(0 To mModCount): ReDim mModWanted(0 To mModCount): ReDim mClassNamed(0 To mModCount)
    ReDim mDebugMade(0 To mModCount)
    ReDim mSlotCalled(0 To mSlotCount)
    For i = 0 To mModCount - 1
        mPendFirst(i) = -1: mPendLast(i) = -1
    Next
    ReDim mHad(0 To mModCount): ReDim mHadProc(0 To mProcCount): ReDim mHadClass(0 To mModCount)
    mHadAny = False: mHadLate = ""
    ' (making the code adds to them)
    ReDim mNodesRead(0 To mModCount)
    For i = 0 To mModCount - 1
        mNodesRead(i) = mMod(i).NodeCount
    Next
    If mHadText <> "" And Not Whole Then TakeHad
    For i = 0 To mModCount - 1
        If Whole Or Not mMod(i).IsLibrary Or mMod(i).ComRoot Then
            mModWanted(i) = True
            For k = 0 To mProcCount - 1
                If mProcModule(k) = i Then Take WANT_PROC, k
            Next
            If mMod(i).IsClass Then Take WANT_CLASS, i
        End If
    Next
    If Not HasCopies Then Exit Sub
    ' (the copies are the project's code: their errors are told also when nothing calls them)
    For k = 0 To mProcCount - 1
        If mMod(mProcModule(k)).IsCopied(mProcNode(k)) And Not IsVersion(k) Then Take WANT_PROC, k
    Next
End Sub

' What of std-lib this program has, for the patches that may follow (HadText): what the library makes of the program's handlers, the members called by
' name, then a line for each module.
Public Function MadeText(ByVal Late As String) As String
    Dim t As TextBuilder, i As Long, k As Long, s As String
    Set t = New TextBuilder
    t.AppendLine HandlerSign()
    t.AppendLine Late
    ReDim p1(0 To mModCount) As String
    For k = 0 To mProcCount - 1
        If mMod(mProcModule(k)).IsLibrary Then p1(mProcModule(k)) = p1(mProcModule(k)) & IIf(mProcWanted(k), "1", "0")
    Next
    For i = 0 To mModCount - 1
        If mMod(i).IsLibrary Then
            s = ""
            If mMod(i).IsClass Then
                For k = 0 To mClassSlotCount(i) - 1
                    s = s & IIf(mSlotCalled(mClassFirstSlot(i) + k), "1", "0")
                Next
            End If
            t.AppendLine mMod(i).SymbolName & " " & mNodesRead(i) & " " & IIf(mModWanted(i), "1", "0") & IIf(mClassWanted(i), "1", "0") & IIf(mClassNamed(i), "1", "0") & " p" & p1(i) & " s" & s
        End If
    Next
    MadeText = t.ToText()
End Function

' For a patch, before StartWants: the text of the program that runs.
Public Property Let HadText(ByVal Text As String)
    mHadText = Text
End Property

' What the library does for these handlers is a part of its own code (EventHandled).
Private Function HandlerSign() As String
    Dim i As Long, k As Long, n As Long, c As Long, all() As Boolean, s As String
    ReDim all(0 To mModCount)
    For i = 0 To mModCount - 1
        If Not mMod(i).IsLibrary And mMod(i).IsClass Then
            For k = 0 To ClassFieldCount(i) - 1
                n = FieldNode(i, k)
                If (mMod(i).Flags(n) And (DF_WITHEVENTS Or DF_CONTROL)) <> 0 Then
                    c = -1
                    If IsClassType(mMod(i).TypeId(n)) Then c = mMod(i).TypeId(n) - TY_CLASS Else If (mMod(i).Flags(n) And DF_CONTROL) <> 0 Then c = ElementClass(i, mMod(i).Text(n))
                    Do Until c < 0
                        If ChangesMuch(mMod(c).ModuleName, "") Then all(i) = True
                        c = mClassBase(c)
                    Loop
                End If
            Next
        End If
    Next
    HandlerSign = "|"
    For k = 0 To mProcCount - 1
        i = mProcModule(k)
        If Not mMod(i).IsLibrary And mMod(i).IsClass Then
            s = mMod(i).Text(mProcNode(k))
            If InStr(s, "_") > 0 Then If all(i) Or ChangesMuch("", Mid$(s, InStrRev(s, "_") + 1)) Then HandlerSign = HandlerSign & LCase$(ProcSymbol(k)) & "|"
        End If
    Next
End Function

' Everything of std-lib that the program has counts as made.
Private Sub TakeHad()
    Dim rows() As String, w() As String, i As Long, k As Long, r As Long, at() As Long
    ' (copies of procedures of the library are the project's code)
    If HasCopies Then Exit Sub
    rows = Split(Replace(mHadText, vbCr, ""), vbLf)
    If UBound(rows) < 2 Then Exit Sub
    If rows(0) <> HandlerSign() Then Exit Sub
    ' first whether it is this library
    r = 2
    ReDim at(0 To mModCount)
    For k = 0 To mProcCount - 1
        at(mProcModule(k)) = at(mProcModule(k)) + 1
    Next
    For i = 0 To mModCount - 1
        If mMod(i).IsLibrary Then
            If r > UBound(rows) Then Exit Sub
            w = Split(rows(r), " ")
            If UBound(w) <> 4 Then Exit Sub
            If w(0) <> mMod(i).SymbolName Or w(1) <> CStr(mNodesRead(i)) Or Len(w(3)) <> at(i) + 1 Then Exit Sub
            If mMod(i).IsClass Then If Len(w(4)) <> mClassSlotCount(i) + 1 Then Exit Sub
            r = r + 1
        End If
    Next
    mHadAny = True
    mHadLate = rows(1)
    r = 2
    ReDim p1(0 To mModCount) As String
    For i = 0 To mModCount - 1
        If mMod(i).IsLibrary Then
            w = Split(rows(r), " ")
            r = r + 1
            p1(i) = w(3)
            at(i) = 1
            If Left$(w(2), 1) = "1" Then
                mHad(i) = True: mModWanted(i) = True: mDebugMade(i) = True
                mClassWanted(i) = (Mid$(w(2), 2, 1) = "1"): mHadClass(i) = mClassWanted(i)
            End If
            mClassNamed(i) = (Mid$(w(2), 3, 1) = "1")
            For k = 2 To Len(w(4))
                If Mid$(w(4), k, 1) = "1" Then mSlotCalled(mClassFirstSlot(i) + k - 2) = True
            Next
        End If
    Next
    For k = 0 To mProcCount - 1
        i = mProcModule(k)
        If mMod(i).IsLibrary Then
            at(i) = at(i) + 1
            If Mid$(p1(i), at(i), 1) = "1" Then mProcWanted(k) = True: mHadProc(k) = True
        End If
    Next
End Sub

' The members that the program calls by name already.
Public Property Get HadLate() As String
    HadLate = mHadLate
End Property

' The program has module M as it is: no text of it is made.
Public Property Get IsHad(ByVal M As Long) As Boolean
    IsHad = mHad(M)
End Property

' And of its tables for members called by name none of std-lib's classes needs another.
Public Property Get LateIsHad() As Boolean
    Dim i As Long
    If Not mHadAny Then Exit Property
    For i = 0 To mModCount - 1
        If mMod(i).IsLibrary Then If mClassWanted(i) And Not mHad(i) Then Exit Property
    Next
    LateIsHad = True
End Property

' Something new of module M of std-lib is wanted: all of it is made, so that the next patch has its whole text to compare with.
Private Sub OpenHad(ByVal M As Long)
    Dim k As Long
    If Not mHad(M) Then Exit Sub
    mHad(M) = False
    mDebugMade(M) = False
    If mHadClass(M) Then mClassPending(M) = True
    For k = 0 To mProcCount - 1
        If mHadProc(k) Then If mProcModule(k) = M Then Queue k
    Next
End Sub

Private Sub Queue(ByVal At As Long)
    Dim M As Long
    M = mProcModule(At)
    mProcNext(At) = -1
    If mPendLast(M) >= 0 Then mProcNext(mPendLast(M)) = At Else mPendFirst(M) = At
    mPendLast(M) = At
End Sub

Public Sub Take(ByVal Kind As Long, ByVal At As Long)
    Dim M As Long, i As Long, b As Long
    Select Case Kind
    Case WANT_PROC
        If mProcWanted(At) Or mProcIsDeclare(At) Then Exit Sub
        mProcWanted(At) = True
        M = mProcModule(At)
        mModWanted(M) = True
        If mHadAny Then OpenHad M
        Queue At
    Case WANT_CLASS
        If mClassWanted(At) Then Exit Sub
        If mHadAny Then OpenHad At
        mClassWanted(At) = True
        mClassPending(At) = True
        mModWanted(At) = True
    Case WANT_MODULE
        mModWanted(At) = True
    Case WANT_SLOT
        If mHadAny And Not mSlotCalled(At) Then
            ' (it comes into the tables of the class and of all that extend it)
            For i = 0 To mModCount - 1
                If mHad(i) And mClassWanted(i) Then
                    b = i
                    Do While b >= 0
                        If At >= mClassFirstSlot(b) And At < mClassFirstSlot(b) + mClassSlotCount(b) Then OpenHad i: Exit Do
                        b = mClassBase(b)
                    Loop
                End If
            Next
        End If
        mSlotCalled(At) = True
    Case WANT_NAMED
        ' (another program's classes, and the program's own, are made as before)
        If Not mMod(At).IsLibrary Or mMod(At).ComKind <> 0 Or IsOutside(At) Then Take WANT_CLASS, At Else mClassNamed(At) = True
    Case WANT_COM
        NeedsCom = True
    End Select
End Sub

' The modules that have something still to be made, into Mods; how many.
Public Function PendingModules(ByRef Mods() As Long) As Long
    Dim i As Long, j As Long
    ' the members behind the slots that are called, in every class that is used
    For i = 0 To mModCount - 1
        If mClassWanted(i) Then
            For j = 0 To mClassSlotCount(i) - 1
                If SlotProc(i, j) >= 0 Then
                    If Not mProcWanted(SlotProc(i, j)) Then If SlotWanted(i, j) Then Take WANT_PROC, SlotProc(i, j)
                End If
            Next
        End If
    Next
    ReDim Mods(0 To mModCount)
    For i = 0 To mModCount - 1
        If mPendFirst(i) >= 0 Or mClassPending(i) Or (mModWanted(i) And Debugged(i) And Not mDebugMade(i)) Then Mods(PendingModules) = i: PendingModules = PendingModules + 1
    Next
End Function

' The first procedure of module M still to be made (the others by NextPending), or -1.
Public Property Get FirstPending(ByVal M As Long) As Long
    FirstPending = mPendFirst(M)
End Property

Public Property Get NextPending(ByVal Proc As Long) As Long
    NextPending = mProcNext(Proc)
End Property

Public Property Get ClassPending(ByVal M As Long) As Boolean
    ClassPending = mClassPending(M)
End Property

' Module M has made what was pending.
Public Sub PendingDone(ByVal M As Long)
    mPendFirst(M) = -1: mPendLast(M) = -1
    mClassPending(M) = False
    mDebugMade(M) = True
End Sub

Public Property Get ModuleWanted(ByVal M As Long) As Boolean
    ModuleWanted = mModWanted(M)
End Property

' Something asks whether an object is of class M of std-lib, but none is ever made.
Public Property Get ClassOnlyNamed(ByVal M As Long) As Boolean
    ClassOnlyNamed = mClassNamed(M) And Not mClassWanted(M)
End Property

Public Property Get ClassWanted(ByVal M As Long) As Boolean
    ClassWanted = mClassWanted(M)
End Property

' Slot j of class M is a member that std-lib wrote.
Public Function SlotOfLibrary(ByVal M As Long, ByVal j As Long) As Boolean
    If SlotProc(M, j) >= 0 Then SlotOfLibrary = mMod(mProcModule(SlotProc(M, j))).IsLibrary Else SlotOfLibrary = mMod(M).IsLibrary
End Function

' Another class implements or extends class M, so a variable As M may hold an object of that one.
Public Property Get ClassImplemented(ByVal M As Long) As Boolean
    ClassImplemented = mClassImplemented(M)
End Property

' Every String * length gets its type: the module's declarations and Type members first, then each
' procedure's declarations in order, so that its own constants (and every name it declares, which hides
' a module's constant) are known where they are written.
Private Sub ResolveFixedLengths(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, mm As SourceModule, fields As String, locs As String, p As Long
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        For n = 1 To mm.NodeCount - 1
            If mm.Kind(n) = ND_TYPE Then
                p = mm.A(n)
                Do While p <> 0
                    If mm.TypeId(p) = TY_FIXPEND Or mm.TypeId(p) = ArrayOf(TY_FIXPEND) Then ResolveFixed mm, p, "", Diag
                    p = mm.NextNode(p)
                Loop
            ElseIf mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_MODULE) <> 0 Then
                If mm.TypeId(n) = TY_FIXPEND Or mm.TypeId(n) = ArrayOf(TY_FIXPEND) Then ResolveFixed mm, n, "", Diag
            End If
        Next
        fields = "|"
        If mm.IsClass Then
            For n = 1 To mm.NodeCount - 1
                If mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_MODULE) <> 0 And mm.Text2(n) <> "const" Then
                    fields = fields & LCase$(mm.Text(n)) & "=0|"
                End If
            Next
        End If
        For n = 1 To mm.NodeCount - 1
            If mm.Kind(n) = ND_PROC Then
                locs = fields
                p = mm.A(n)
                Do While p <> 0
                    locs = locs & LCase$(mm.Text(p)) & "=0|"
                    p = mm.NextNode(p)
                Loop
                ResolveFixedIn mm, mm.B(n), locs, Diag
            End If
        Next
        ' anything else (none is expected)
        For n = 1 To mm.NodeCount - 1
            If mm.Kind(n) = ND_DIM Or mm.Kind(n) = ND_REDIM Then
                If mm.TypeId(n) = TY_FIXPEND Or mm.TypeId(n) = ArrayOf(TY_FIXPEND) Then ResolveFixed mm, n, "", Diag
            End If
        Next
    Next
End Sub

' The statements Node of a procedure, in order (the blocks CollectStatics walks). Locals: "|name=node|"
' for every name declared so far (node: a constant's ND_DIM, else 0).
Private Sub ResolveFixedIn(ByVal mm As SourceModule, ByVal Node As Long, ByRef Locals As String, ByVal Diag As Diagnostics)
    Dim cs As Long
    Do While Node <> 0
        Select Case mm.Kind(Node)
        Case ND_DIM
            If mm.TypeId(Node) = TY_FIXPEND Or mm.TypeId(Node) = ArrayOf(TY_FIXPEND) Then ResolveFixed mm, Node, Locals, Diag
            If mm.Text2(Node) = "const" Then
                Locals = Locals & LCase$(mm.Text(Node)) & "=" & Node & "|"
            Else
                Locals = Locals & LCase$(mm.Text(Node)) & "=0|"
            End If
        Case ND_REDIM
            If mm.TypeId(Node) = TY_FIXPEND Or mm.TypeId(Node) = ArrayOf(TY_FIXPEND) Then ResolveFixed mm, Node, Locals, Diag
            If mm.Kind(mm.A(Node)) = ND_NAME Then Locals = Locals & LCase$(mm.Text(mm.A(Node))) & "=0|"
        Case ND_IF
            ResolveFixedIn mm, mm.B(Node), Locals, Diag
            ResolveFixedIn mm, mm.C(Node), Locals, Diag
        Case ND_FOR, ND_FOREACH
            ResolveFixedIn mm, mm.E(Node), Locals, Diag
        Case ND_DO, ND_WHILE, ND_WITH
            ResolveFixedIn mm, mm.B(Node), Locals, Diag
        Case ND_SELECT
            cs = mm.B(Node)
            Do While cs <> 0
                ResolveFixedIn mm, mm.B(cs), Locals, Diag
                cs = mm.NextNode(cs)
            Loop
        End Select
        Node = mm.NextNode(Node)
    Loop
End Sub

' The length of String * length in declaration N (E(N): a number or a constant's name) and its type.
' As VB6 the length is at least 1; there is no upper limit of 65,526 (only that of a String's size).
Private Sub ResolveFixed(ByVal mm As SourceModule, ByVal N As Long, ByVal Locals As String, ByVal Diag As Diagnostics)
    Dim v As String, ty As Long, isArr As Boolean, ft As Long
    isArr = (mm.TypeId(N) = ArrayOf(TY_FIXPEND))
    ft = FixStrType(1)
    If Not ConstValue(mm, mm.E(N), v, ty, 0, Nothing, Locals) Then
        Diag.Add mm.FileName, mm.NodeLine(N), "the length of a fixed-length String must be a constant (" & mm.Text(mm.E(N)) & " is not one)"
    ElseIf Not ConstToLongLong(v, ty) Or ty = TY_BOOLEAN Then
        Diag.Add mm.FileName, mm.NodeLine(N), "the length of a fixed-length String must be a whole number"
    ElseIf CompareSigned(v, "1") < 0 Or CompareSigned(v, CStr(MAX_FIXLEN)) > 0 Then
        Diag.Add mm.FileName, mm.NodeLine(N), "the length of a fixed-length String must be 1 to " & MAX_FIXLEN & " (" & v & " is given)"
    Else
        ft = FixStrType(CLng(v))
    End If
    If isArr Then mm.TypeId(N) = ArrayOf(ft) Else mm.TypeId(N) = ft
End Sub

' As Module.Name: a Type or an Enum of that module (Public, or of the module itself).
Private Sub ResolveQualifiedType(ByVal mm As SourceModule, ByVal M As Long, ByVal n As Long, ByVal Diag As Diagnostics)
    Dim mi As Long, ui As Long, ei As Long, nm As String, ty As Long, k As Long
    k = InStr(mm.TypeText(n), ".")
    nm = Mid$(mm.TypeText(n), k + 1)
    mi = FindModule(Left$(mm.TypeText(n), k - 1), M)
    If mi >= 0 Then
        If Not Visible(mi, M) Then mi = -1
    End If
    If mi >= 0 Then
        ui = FindUdtInModule(nm, mi)
        If ui >= 0 Then
            If Not (mUdtPublic(ui) Or mi = M) Then ui = -1
        End If
        ei = FindEnumInModule(nm, mi)
        If ei >= 0 Then
            If Not (mEnumPublic(ei) Or mi = M) Then ei = -1
        End If
        If ui >= 0 Then
            ty = TY_UDT + ui
        ElseIf ei >= 0 Then
            ty = TY_LONG
        End If
    End If
    If ty = 0 Then Diag.Add mm.FileName, mm.NodeLine(n), "unknown type " & mm.TypeText(n): Exit Sub
    If mm.Kind(n) = ND_IMPLEMENTS Or mm.Kind(n) = ND_NEW Or mm.Kind(n) = ND_TYPEOF Or (mm.Kind(n) = ND_DIM And (mm.Flags(n) And DF_NEW) <> 0) _
        Or (mm.Kind(n) = ND_REDIM And (mm.Flags(n) And 2) <> 0) Then
        Diag.Add mm.FileName, mm.NodeLine(n), mm.TypeText(n) & " is not a class"
        Exit Sub
    End If
    If mm.TypeId(n) = ArrayOf(TY_UNRESOLVED) Then mm.TypeId(n) = ArrayOf(ty) Else mm.TypeId(n) = ty
End Sub

' Where a user-defined type may not go: ByVal and Optional parameters, a Declare's result (as VB6).
Private Sub CheckUdtUses(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, mm As SourceModule, ty As Long
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        For n = 1 To mm.NodeCount - 1
            ty = mm.TypeId(n)
            If IsUdtType(ty) Then
                Select Case mm.Kind(n)
                Case ND_PARAM
                    If (mm.Flags(n) And PM_BYVAL) <> 0 Then
                        Diag.Add mm.FileName, mm.NodeLine(n), "a user-defined type is passed ByRef only (as VB6): " & mm.Text(n)
                    ElseIf mm.Text3(n) = "optional" Then
                        Diag.Add mm.FileName, mm.NodeLine(n), "a user-defined type cannot be Optional (as VB6): " & mm.Text(n)
                    End If
                Case ND_DECLARE
                    Diag.Add mm.FileName, mm.NodeLine(n), "a Declare cannot give a user-defined type (as VB6)"
                End Select
            End If
        Next
    Next
End Sub

' The other names that stdole gives to types (vb6-lang/24-app-and-globals.md "OLE types and aliases").
Private Function OleAlias(ByVal Name As String) As Long
    OleAlias = TY_NONE
    Name = LCase$(Name)
    If Left$(Name, 4) <> "ole_" Then Exit Function
    Select Case Mid$(Name, 5)
    Case "color", "xpos_pixels", "ypos_pixels", "xsize_pixels", "ysize_pixels", "xpos_himetric", "ypos_himetric", "xsize_himetric", "ysize_himetric"
        OleAlias = TY_LONG
    Case "handle": OleAlias = TY_LONGLONG
    Case "xpos_container", "ypos_container", "xsize_container", "ysize_container": OleAlias = TY_SINGLE
    Case "optexclusive", "cancelbool", "enabledefaultbool": OleAlias = TY_BOOLEAN
    End Select
End Function

' A class module that code in FromModule may name, or -1.
' (As FindModule: a program's class hides a std-lib class of the same name.)
Public Function FindClass(ByVal Name As String, ByVal FromModule As Long) As Long
    Dim i As Long, pass As Long, first As Long, made As Boolean, last As Long, tl As String
    FindClass = -1
    Name = LCase$(Name)
    ' (the made code of a form also knows std-lib's inner classes)
    If Left$(Name, 1) = STD_MARK Then made = (mMod(FromModule).FirstMade > 0)
    ' a standard module is no type: only class modules are looked at, the program's first
    Levels Name, FromModule, first, last, tl
    For pass = first To last
        For i = 0 To mModCount - 1
            If pass = 3 Then
                If mMod(i).ComKind >= 2 Then If mMod(i).ComName = Name Then If AtLevel(i, 3, tl) Then If RightFace(i, FromModule, tl) Then FindClass = i: Exit Function
            ElseIf mMod(i).IsClass And AtLevel(i, pass, "") Then
                If LCase$(mMod(i).ModuleName) = Name Then If made Or Visible(i, FromModule) Then FindClass = i: Exit Function
            End If
        Next
    Next
    ' the other names of stdole's classes, and VB5's of two of VBRUN
    Select Case Name
    Case "picture", "ipicture", "ipicturedisp": FindClass = FindClass("StdPicture", FromModule)
    Case "font", "ifont", "ifontdisp": FindClass = FindClass("StdFont", FromModule)
    Case "propertybag_vb5": FindClass = FindClass("PropertyBag", FromModule)
    Case "asyncproperty_vb5": FindClass = FindClass("AsyncProperty", FromModule)
    End Select
End Function

' A class that extends another or is extended: only std-lib has those, and forms. (Not one that extends another for its behaviours alone.)
Private Function InFamily(ByVal Ty As Long) As Boolean
    If IsClassType(Ty) Then If mMod(Ty - TY_CLASS).FormKind = "Class" And Not mClassExtended(Ty - TY_CLASS) Then Exit Function
    If IsClassType(Ty) Then InFamily = mClassExtended(Ty - TY_CLASS) Or mClassBase(Ty - TY_CLASS) >= 0
End Function

Private Sub BuildClass(ByVal M As Long, ByVal Diag As Diagnostics)
    Dim mm As SourceModule, n As Long, pi As Long, k As Long
    If mClassBuilt(M) Then Exit Sub
    mClassBuilt(M) = True
    If mClassBase(M) >= 0 Then BuildClass mClassBase(M), Diag
    If mInner(M) >= 0 Then BuildClass mInner(M), Diag
    Set mm = mMod(M)
    mClassFirstSlot(M) = mSlotCount
    mClassFirstIface(M) = mIfaceCount
    mClassFirstEvent(M) = mEventCount
    If mClassBase(M) >= 0 Then TakeBase M: HideNames M, Diag
    If mInner(M) >= 0 Then TakeInnerEvents M
    n = mm.A(mm.RootNode)
    Do While n <> 0
        Select Case mm.Kind(n)
        Case ND_EVENT
            AddEvent M, n, Diag
        Case ND_IMPLEMENTS
            If mm.Flags(n) = 1 Then
                ' (Inherits: FindBases)
            ElseIf mClassExtended(M) Then
                Diag.Add mm.FileName, mm.NodeLine(n), "a class that others extend cannot have Implements"
            ElseIf mm.TypeId(n) - TY_CLASS = M Then
                Diag.Add mm.FileName, mm.NodeLine(n), "a class cannot implement itself"
            ElseIf IsClassType(mm.TypeId(n)) And IfaceListed(M, mm.TypeId(n) - TY_CLASS) Then
                Diag.Add mm.FileName, mm.NodeLine(n), "Implements " & mMod(mm.TypeId(n) - TY_CLASS).ModuleName & " is written twice"
            ElseIf InFamily(mm.TypeId(n)) Then
                Diag.Add mm.FileName, mm.NodeLine(n), mMod(mm.TypeId(n) - TY_CLASS).ModuleName & " cannot be implemented: it is a form or a control"
            Else
                AddIface M, mm.TypeId(n) - TY_CLASS, n
            End If
        Case ND_PROC
            If (mm.Flags(n) And PF_PUBLIC) <> 0 And (mm.Flags(n) And PF_FRIEND) = 0 Then
                pi = FindProcKind(mm.Text(n), M, ProcKindOf(mm, n))
                If pi >= 0 Then
                    If mProcNode(pi) = n Then AddMember M, n, pi, False, Diag
                End If
            ElseIf (mm.Flags(n) And PF_FRIEND) <> 0 And (mm.IsLibrary Or Left$(mm.Text(n), 1) = "@") And (mClassExtended(M) Or mClassBase(M) >= 0) _
                And Left$(mm.Text(n), 1) <> "$" Then
                ' a Friend member that other classes of std-lib may replace (note "Carried members": only a program where threads use each other's forms has it)
                pi = FindProcKind(mm.Text(n), M, ProcKindOf(mm, n))
                If mm.IsLibrary And Not Carries Then If InStr(" " & LCase$(mm.NoteOf("", "carried members")) & " ", " " & LCase$(mm.Text(n)) & " ") > 0 Then pi = -1
                If pi >= 0 Then
                    If mProcNode(pi) = n Then AddMember M, n, pi, True, Diag
                End If
            ElseIf Not mm.IsLibrary And InheritedName(M, mm.Text(n)) Then
                Diag.Add mm.FileName, mm.NodeLine(n), TakenName(M, mm.Text(n))
            End If
        Case ND_DECLARE
            If Not mm.IsLibrary And InheritedName(M, mm.Text(n)) Then Diag.Add mm.FileName, mm.NodeLine(n), TakenName(M, mm.Text(n))
        Case ND_DIM
            If (mm.Flags(n) And DF_CONTROL) <> 0 And MemberOfBase(M, mm.Text(n)) Then
                ' A control named Caption or Font (as VB6): the name stays the form's member; Me!Caption, Controls("Caption") and its events reach the control.
            ElseIf mm.Text2(n) <> "const" And (mm.Flags(n) And DF_PUBLIC) <> 0 And mClassExtended(M) Then
                Diag.Add mm.FileName, mm.NodeLine(n), "a class that others extend cannot have Public variables: " & mm.Text(n)
            ElseIf (Not mm.IsLibrary Or (mm.Text2(n) <> "const" And (mm.Flags(n) And DF_PUBLIC) <> 0)) And InheritedName(M, mm.Text(n)) Then
                Diag.Add mm.FileName, mm.NodeLine(n), TakenName(M, mm.Text(n))
            ElseIf (mm.Flags(n) And DF_CONTROL) <> 0 Then
                AddSlot M, mm.Text(n), PK_GET, -1, FindFieldIn(M, mm.Text(n))
            ElseIf mm.Text2(n) <> "const" And (mm.Flags(n) And DF_PUBLIC) <> 0 And IsUdtType(mm.TypeId(n)) Then
                ' its Get would give a copy, so obj.v.x = 1 would change nothing
                Diag.Add mm.FileName, mm.NodeLine(n), "a class cannot have a Public variable of a user-defined type (as VB6): " & mm.Text(n)
            ElseIf mm.Text2(n) <> "const" And (mm.Flags(n) And DF_PUBLIC) <> 0 Then
                k = FindFieldIn(M, mm.Text(n))
                AddSlot M, mm.Text(n), PK_GET, -1, k
                If mm.TypeId(n) = TY_VARIANT Then AddSlot M, mm.Text(n), PK_SET, -1, k      ' Let and Set
                If IsClassType(mm.TypeId(n)) Then
                    AddSlot M, mm.Text(n), PK_SET, -1, k
                Else
                    AddSlot M, mm.Text(n), PK_LET, -1, k
                End If
            End If
        End Select
        n = mm.NextNode(n)
    Loop
    ' the default member (Attribute Name.VB_UserMemId = 0): one name, Public
    Dim dn As String
    n = mm.A(mm.RootNode)
    Do While n <> 0
        If mm.Kind(n) = ND_PROC Then
            If (mm.Flags(n) And PF_NEWENUM) <> 0 Then
                If (mm.Flags(n) And PF_FUNCTION) = 0 Or mm.A(n) <> 0 Then
                    Diag.Add mm.FileName, mm.NodeLine(n), mm.Text(n) & " has VB_UserMemId = -4, so it must be a Function or Property Get without parameters"
                ElseIf (mm.Flags(n) And PF_PUBLIC) <> 0 And (mm.Flags(n) And PF_FRIEND) = 0 Then
                    mClassEnum(M) = mm.Text(n)
                End If
            End If
            If (mm.Flags(n) And PF_DEFAULT) <> 0 Then
                If (mm.Flags(n) And PF_PUBLIC) = 0 Or (mm.Flags(n) And PF_FRIEND) <> 0 Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "the default member " & mm.Text(n) & " must be Public"
                ElseIf dn <> "" And LCase$(dn) <> LCase$(mm.Text(n)) Then
                    Diag.Add mm.FileName, mm.NodeLine(n), "a class can have only one default member"
                Else
                    dn = mm.Text(n)
                End If
            End If
        End If
        n = mm.NextNode(n)
    Loop
    If mm.DefaultField <> "" Then
        k = FindFieldIn(M, mm.DefaultField)
        If k < 0 Then
            Diag.Add mm.FileName, 0, "VB_UserMemId names " & mm.DefaultField & ", which is not a variable of " & mm.ModuleName
        ElseIf Not FieldPublic(M, k) Then
            Diag.Add mm.FileName, mm.NodeLine(FieldNode(M, k)), "the default member " & mm.DefaultField & " must be Public"
        ElseIf dn <> "" Then
            Diag.Add mm.FileName, mm.NodeLine(FieldNode(M, k)), "a class can have only one default member"
        Else
            dn = mm.Text(FieldNode(M, k))
        End If
    End If
    If dn = "" And mClassBase(M) >= 0 And Not IsControlClass(M) Then dn = mClassDefault(mClassBase(M))
    mClassDefault(M) = dn
    If dn <> "" And Not mm.IsLibrary Then
        k = FindProcKind(dn, M, PK_GET)
        If k < 0 Then k = FindProcKind(dn, M, PK_PLAIN)
        If k >= 0 Then If mm.A(mProcNode(k)) <> 0 Then DefaultsTakeArgs = True
    End If
    mClassLet(M) = FindProcKind("$defaultlet", M, PK_PLAIN)
    If mClassLet(M) >= 0 Then
        If Not DefaultLetFits(M, dn) Then mm.B(mProcNode(mClassLet(M))) = 0: mClassLet(M) = -1
    End If
    FitSlots M
    LayoutFields M, Diag
End Sub

' The default member Name of class M takes a value without other arguments, of a type a Variant can be converted to.
Private Function DefaultLetFits(ByVal M As Long, ByVal Name As String) As Boolean
    Dim j As Long, p As Long, ty As Long
    If Name = "" Then Exit Function
    j = FindSlot(M, Name, PK_LET)
    If j < 0 Then Exit Function
    If SlotProc(M, j) >= 0 Then
        p = mMod(M).A(mProcNode(SlotProc(M, j)))
        If mMod(M).NextNode(p) <> 0 Then Exit Function
        ty = mMod(M).TypeId(p)
    Else
        ty = mMod(M).TypeId(FieldNode(M, SlotField(M, j)))
    End If
    If IsArrayType(ty) Or IsClassType(ty) Or IsUdtType(ty) Then Exit Function
    DefaultLetFits = (ty = TY_VARIANT Or IsFixStr(ty) Or VariantWord(ty) > 0)
End Function

' Class M's $defaultlet, or -1: its default member cannot be assigned to.
Public Property Get ClassDefaultLet(ByVal M As Long) As Long
    ClassDefaultLet = mClassLet(M)
End Property

' An Event of class M: not twice, and no user-defined type among its parameters (as VB6).
Private Sub AddEvent(ByVal M As Long, ByVal Node As Long, ByVal Diag As Diagnostics)
    Dim mm As SourceModule, p As Long, ty As Long
    Set mm = mMod(M)
    p = FindEvent(M, mm.Text(Node))
    ' (a UserControl's own event may have the name of one that it gets, and that of an ActiveX control the name of one that it does not show)
    If p >= 0 Then If IsControlClass(M) Or mm.ComKind = 5 Then If Not EventIsOwn(M, p) Then p = -1
    ' (and one of std-lib's that of a hidden one: Validate of the Data control)
    If p >= 0 Then If EventHidden(M, p) And Not EventIsOwn(M, p) Then p = -1
    If p >= 0 Then
        Diag.Add mm.FileName, mm.NodeLine(Node), "the event " & mm.Text(Node) & " is declared twice"
        Exit Sub
    End If
    p = mm.A(Node)
    Do While p <> 0
        ty = mm.TypeId(p)
        If IsArrayType(ty) Then ty = ElemType(ty)
        If IsUdtType(ty) Then
            Diag.Add mm.FileName, mm.NodeLine(p), "an event cannot take a user-defined type (as VB6): " & mm.Text(p)
        End If
        p = mm.NextNode(p)
    Loop
    PutEvent M, M, Node
End Sub

Private Sub PutEvent(ByVal M As Long, ByVal DeclaredIn As Long, ByVal Node As Long)
    If mEventCount > UBound(mEventNode) Then
        ReDim Preserve mEventNode(0 To mEventCount * 2 + 1)
        ReDim Preserve mEventModule(0 To mEventCount * 2 + 1)
        ReDim Preserve mEventHidden(0 To mEventCount * 2 + 1)
    End If
    mEventNode(mEventCount) = Node
    mEventModule(mEventCount) = DeclaredIn
    mEventHidden(mEventCount) = False
    mEventCount = mEventCount + 1
    mClassEventCount(M) = mClassEventCount(M) + 1
End Sub

Public Property Get EventCount(ByVal M As Long) As Long
    If M >= 0 And M <= UBound(mClassEventCount) Then EventCount = mClassEventCount(M)
End Property

' The ND_EVENT of the k-th event of class M.
Public Property Get EventNode(ByVal M As Long, ByVal k As Long) As Long
    EventNode = mEventNode(mClassFirstEvent(M) + k)
End Property

' Programs do not see it in class M (Hides).
Public Property Get EventHidden(ByVal M As Long, ByVal k As Long) As Boolean
    EventHidden = mEventHidden(mClassFirstEvent(M) + k)
End Property

' The module that declares it: M, or a class M extends.
Public Property Get EventModule(ByVal M As Long, ByVal k As Long) As Long
    EventModule = mEventModule(mClassFirstEvent(M) + k)
End Property

' The place for the list of connections comes with class M, not with one it extends.
Public Function OwnsEventList(ByVal M As Long) As Boolean
    If mClassEventCount(M) = 0 Then Exit Function
    OwnsEventList = True
    If mClassBase(M) >= 0 Then If mClassEventCount(mClassBase(M)) > 0 Then OwnsEventList = False
End Function

' The number of class M's event named Name, or -1. (From the end: its own come before those of what it extends.)
Public Function FindEvent(ByVal M As Long, ByVal Name As String) As Long
    Dim k As Long
    FindEvent = -1
    Name = LCase$(Name)
    For k = mClassEventCount(M) - 1 To 0 Step -1
        If LCase$(mMod(mEventModule(mClassFirstEvent(M) + k)).Text(mEventNode(mClassFirstEvent(M) + k))) = Name Then FindEvent = k: Exit Function
    Next
End Function

' The program has a handler for the event Name ("*": for any event) of std-lib's class ClassName, whatever variable, control or form it is of.
Public Function EventHandled(ByVal ClassName As String, ByVal Name As String) As Boolean
    Dim sc As Long, i As Long, k As Long, n As Long, c As Long
    EventHandled = True
    If mWhole Then Exit Function
    If ClassName = "@COM" Then EventHandled = (ComLevel > 0): Exit Function          ' (the program has to do with COM)
    If ClassName = "@FACES" Then EventHandled = (mHasCom Or IsComponent): Exit Function   ' (it knows interfaces of others)
    If ClassName = "@CARRY" Then EventHandled = IsComponent: Exit Function           ' (other programs may have its controls: Carrier)
    If ClassName = "@KEPT" Then                                                       ' (it has a class with Persistable = 1)
        EventHandled = False
        For i = 0 To mModCount - 1
            If mMod(i).Persists Then EventHandled = True: Exit Function
        Next
        Exit Function
    End If
    If Edits Then If Not ChangesMuch(ClassName, Name) Then Exit Function               ' (a handler may come later)
    sc = FindModule(ClassName, -1)
    For i = 0 To mModCount - 1
        If mMod(i).FormKind <> "" Then
            c = i
            Do Until c < 0 Or c = sc
                c = mClassBase(c)
            Loop
            If c >= 0 Then If HasHandler(i, mMod(i).FormKind, Name) Then Exit Function
        End If
        For k = 0 To ClassFieldCount(i) - 1
            n = FieldNode(i, k)
            c = -1
            If (mMod(i).Flags(n) And DF_WITHEVENTS) <> 0 Then
                If IsClassType(mMod(i).TypeId(n)) Then c = mMod(i).TypeId(n) - TY_CLASS
            ElseIf (mMod(i).Flags(n) And DF_CONTROL) <> 0 Then
                c = ElementClass(i, mMod(i).Text(n))
            End If
            Do Until c < 0 Or c = sc
                c = mClassBase(c)
            Loop
            If c >= 0 Then If HasHandler(i, mMod(i).Text(n), Name) Then Exit Function
        Next
    Next
    EventHandled = False
End Function

' What std-lib does for the event Name when a program has a handler for it changes more than that a handler is called: a debug build
' does not do it for a handler that may come later.
Private Function ChangesMuch(ByVal ClassName As String, ByVal Name As String) As Boolean
    If ClassName = "SysInfo" Or ClassName = "VBControlExtender" Then ChangesMuch = True: Exit Function
    ChangesMuch = InStr("|TouchDown|TouchMove|TouchUp|TouchCancel|Zoom|Rotate|DataReceived|DpiChanged|", "|" & Name & "|") > 0
End Function

Private Function HasHandler(ByVal M As Long, ByVal Source As String, ByVal Name As String) As Boolean
    Dim i As Long
    If Shapes <> "" Then
        ' (the program was made for these)
        If InStr(mOldProcs(M), "|" & LCase$(Source & "_" & IIf(Name = "*", "", Name & "|"))) > 0 Then HasHandler = True: Exit Function
    End If
    If Name <> "*" Then HasHandler = FindProcKind(Source & "_" & Name, M, PK_PLAIN) >= 0: Exit Function
    Source = LCase$(Source) & "_"
    For i = 0 To mProcCount - 1
        If mProcModule(i) = M Then If LCase$(Left$(mProcName(i), Len(Source))) = Source Then HasHandler = True: Exit Function
    Next
End Function

' Where an object of class M (one with events) keeps the address of its list of connections.
Public Property Get EventListOffset(ByVal M As Long) As Long
    EventListOffset = mEventListOffset(M)
End Property

' The name of the member of class M that For Each asks for an enumerator, or "".
Public Property Get ClassEnum(ByVal M As Long) As String
    ClassEnum = mClassEnum(M)
End Property

' The module of std-lib's class Object.
Public Property Get ObjectClass() As Long
    ObjectClass = mObjectClass
End Property

' The name of class M's default member, or "".
Public Property Get ClassDefault(ByVal M As Long) As String
    ClassDefault = mClassDefault(M)
End Property

Private Sub AddSlot(ByVal M As Long, ByVal Name As String, ByVal Kind As Long, ByVal Proc As Long, ByVal Field As Long)
    If mSlotCount > UBound(mSlotName) Then
        Dim k As Long
        k = mSlotCount * 2 + 1
        ReDim Preserve mSlotName(0 To k): ReDim Preserve mSlotKind(0 To k)
        ReDim Preserve mSlotProc(0 To k): ReDim Preserve mSlotField(0 To k): ReDim Preserve mSlotFriend(0 To k)
        ReDim Preserve mSlotGone(0 To k): ReDim Preserve mSlotAdded(0 To k)
    End If
    mSlotName(mSlotCount) = Name   ' as written (messages show it); FindSlot ignores case
    mSlotKind(mSlotCount) = Kind
    mSlotProc(mSlotCount) = Proc
    mSlotField(mSlotCount) = Field
    mSlotFriend(mSlotCount) = False
    mSlotGone(mSlotCount) = "": mSlotAdded(mSlotCount) = False
    mSlotCount = mSlotCount + 1
    mClassSlotCount(M) = mClassSlotCount(M) + 1
End Sub

' ---- inheritance (compiler/DESIGN.md "Inheritance")

' The class module that class M extends, or -1.
Public Property Get ClassBase(ByVal M As Long) As Long
    ClassBase = mClassBase(M)
End Property

Public Property Get ClassExtended(ByVal M As Long) As Boolean
    ClassExtended = mClassExtended(M)
End Property

' Which class each class extends. Then the names in such classes: one that means a member of the class or of what it extends, and
' that may be another class's by now, becomes Me.Name, so that the rest of the compiler has nothing to know.
Public Sub FindBases(ByVal Diag As Diagnostics)
    Dim i As Long, n As Long, b As Long, steps As Long, mm As SourceModule, over() As String, k As Long
    EnsureClassArrays
    For i = 0 To mModCount - 1
        Set mm = mMod(i)
        If mm.IsClass Then
            n = mm.A(mm.RootNode)
            Do While n <> 0
                If mm.Kind(n) = ND_IMPLEMENTS Then
                    If mm.Flags(n) = 1 Then
                        b = FindClass(mm.Text(n), i)
                        If b < 0 Then
                            Diag.Add mm.FileName, mm.NodeLine(n), "unknown class " & mm.Text(n)
                        ElseIf mClassBase(i) >= 0 Then
                            Diag.Add mm.FileName, mm.NodeLine(n), "a class can extend only one other"
                        Else
                            mClassBase(i) = b
                            mClassExtended(b) = True
                            mClassImplemented(b) = True
                        End If
                    End If
                End If
                n = mm.NextNode(n)
            Loop
        End If
    Next
    For i = 0 To mModCount - 1
        b = i: steps = 0
        Do While b >= 0
            b = mClassBase(b): steps = steps + 1
            If steps > mModCount Then Diag.Add mMod(i).FileName, 0, mMod(i).ModuleName & " extends itself": Exit Sub
        Loop
    Next
    If Diag.Count > 0 Then Exit Sub
    ' per class: its members that a class extending it has too
    ReDim over(0 To mModCount)
    For i = 0 To mModCount - 1: over(i) = "|": Next
    For k = 0 To mProcCount - 1
        i = mProcModule(k)
        If mMod(i).IsClass Then
            b = mClassBase(i)
            Do While b >= 0
                If IsMember(k) Then If FindProcKind(mProcName(k), b, mProcKind(k)) >= 0 Then over(b) = over(b) & mProcName(k) & "|"
                b = mClassBase(b)
            Loop
        End If
    Next
    For i = 0 To mModCount - 1
        If mMod(i).IsClass Then
            If mClassBase(i) >= 0 Or over(i) <> "|" Then NamesOfMe i, BaseNames(i), over(i)
        End If
    Next
End Sub

' Procedure k of a class is Public or Friend.
Private Function IsMember(ByVal k As Long) As Boolean
    Dim f As Long
    If mProcIsDeclare(k) Or Left$(mProcName(k), 1) = "$" Then Exit Function
    f = mMod(mProcModule(k)).Flags(mProcNode(k))
    IsMember = (f And (PF_PUBLIC Or PF_FRIEND)) <> 0
End Function

' "|name|name|" of what class M inherits: for std-lib also what programs do not see.
Private Function BaseNames(ByVal M As Long) As String
    Dim b As Long
    b = mClassBase(M)
    If b >= 0 Then BaseNames = MemberNames(b, mMod(M).IsLibrary) Else BaseNames = "|"
End Function

' The same of class M and what it extends.
Private Function MemberNames(ByVal M As Long, ByVal All As Boolean) As String
    Dim k As Long, n As Long, s As String, w As String, mm As SourceModule
    s = "|"
    If mClassBase(M) >= 0 Then s = MemberNames(mClassBase(M), All)
    Set mm = mMod(M)
    If Not All Then
        n = mm.A(mm.RootNode)
        Do While n <> 0
            If mm.Kind(n) = ND_HIDES Then
                w = "|" & LCase$(mm.Text(n)) & "|"
                s = Replace(s, w, "|")
                If mm.Flags(n) = 1 Then s = s & Mid$(w, 2)
            End If
            n = mm.NextNode(n)
        Loop
    End If
    For k = 0 To mProcCount - 1
        If mProcModule(k) = M Then
            If IsMember(k) Then
                If All Or (mm.Flags(mProcNode(k)) And PF_FRIEND) = 0 Then If InStr(s, "|" & mProcName(k) & "|") = 0 Then s = s & mProcName(k) & "|"
            End If
        End If
    Next
    MemberNames = s
End Function

Private Function IsFriendProc(ByVal Pi As Long) As Boolean
    If Pi >= 0 Then IsFriendProc = (mMod(mProcModule(Pi)).Flags(mProcNode(Pi)) And PF_FRIEND) <> 0
End Function

' What an object of class M says when its property Name (in lower case) is used in a way that it has not (compiler/DESIGN.md "Late binding"): -1 the
' class is none of those that stand for VB6's own forms, controls and objects, 0 an ordinary read-only property, 2 one that only the design sets
' (Attribute VB_Ext_KEY = "Fixed", "Name Name ..." of the class; "-": none), 3 one that cannot be read either ("Unread"). "": whether it is such a class.
Public Function Refuses(ByVal M As Long, ByVal Name As String) As Long
    Dim fixed As String, unread As String
    Refuses = -1
    Do While M >= 0
        If mMod(M).IsLibrary Then
            fixed = LCase$(mMod(M).NoteOf("", "fixed"))
            unread = LCase$(mMod(M).NoteOf("", "unread"))
            If fixed <> "" Then
                Refuses = 0
                If Name = "" Then Exit Function
                If InStr(" " & fixed & " ", " " & Name & " ") > 0 Then Refuses = 2: Exit Function
                If InStr(" " & unread & " ", " " & Name & " ") > 0 Then Refuses = 3: Exit Function
            End If
            If Name <> "" Then If HiddenIn(mMod(M), Name) Then Name = " "
        End If
        M = mClassBase(M)
    Loop
End Function

Private Function HiddenIn(ByVal Mm As SourceModule, ByVal Name As String) As Boolean
    Dim n As Long
    n = Mm.A(Mm.RootNode)
    Do While n <> 0
        If Mm.Kind(n) = ND_HIDES Then If Mm.Flags(n) = 0 Then If LCase$(Mm.Text(n)) = Name Then HiddenIn = True: Exit Function
        n = Mm.NextNode(n)
    Loop
End Function

' "Name Name ": those names of class M and of the classes that it extends.
Public Function RefusedNames(ByVal M As Long) As String
    Do While M >= 0
        If mMod(M).IsLibrary Then RefusedNames = RefusedNames & mMod(M).NoteOf("", "fixed") & " " & mMod(M).NoteOf("", "unread") & " "
        M = mClassBase(M)
    Loop
End Function

' Hides and Shows of std-lib's class M (being built): what it inherits under those names.
Private Sub HideNames(ByVal M As Long, ByVal Diag As Diagnostics)
    Dim n As Long, j As Long, w As String, mm As SourceModule, found As Boolean, i As Long
    Set mm = mMod(M)
    n = mm.A(mm.RootNode)
    Do While n <> 0
        If mm.Kind(n) = ND_HIDES Then
            w = LCase$(mm.Text(n))
            found = False
            For j = 0 To mClassSlotCount(M) - 1
                i = mClassFirstSlot(M) + j
                If LCase$(mSlotName(i)) = w Then mSlotFriend(i) = (mm.Flags(n) = 0 Or IsFriendProc(mSlotProc(i))): found = True
            Next
            For j = 0 To mClassEventCount(M) - 1
                i = mClassFirstEvent(M) + j
                If LCase$(mMod(mEventModule(i)).Text(mEventNode(i))) = w Then mEventHidden(i) = (mm.Flags(n) = 0): found = True
            Next
            If Not found Then Diag.Add mm.FileName, mm.NodeLine(n), mm.ModuleName & " inherits no " & mm.Text(n)
        End If
        n = mm.NextNode(n)
    Loop
End Sub

Private Function TakenName(ByVal M As Long, ByVal Name As String) As String
    TakenName = Name & " is already a member of " & mMod(mClassBase(M)).ModuleName & ", which " & mMod(M).ModuleName & " extends"
End Function

' In the procedures of class M: Name becomes Me.Name for what it inherits (Inherited) unless the class has the name itself, and for its
' own members that are replaced by classes that extend it (Replaced).
' The controls of a form are Me.Name too: a reference to one loads the form. A name with arguments may be a function of std-lib
' (Left(s, 2) in a form).
Private Sub NamesOfMe(ByVal M As Long, ByVal Inherited As String, ByVal Replaced As String)
    Dim mm As SourceModule, p As Long, n As Long, last As Long, total As Long, known As String, w As String, x As Long, called() As Boolean, kept As String
    Set mm = mMod(M)
    kept = "|"
    total = mm.NodeCount - 1
    If mm.FormKind = OWN_CONTROL Or mm.FormKind = OWN_PAGE Or mm.FormKind = OWN_DOC Then NamesOfControl mm, LCase$(mm.FormKind), Inherited
    If mm.FormKind <> "" Then
        For n = mm.FirstMade To total
            If mm.Kind(n) = ND_DIM Then
                If (mm.Flags(n) And DF_CONTROL) <> 0 Then
                    w = LCase$(mm.Text(n)) & "|"
                    If InStr(Inherited, "|" & w) > 0 Then kept = kept & w Else Replaced = Replaced & w
                End If
            End If
        Next
        total = mm.FirstMade - 1
        ReDim called(0 To mm.NodeCount)
        For n = 1 To total
            If mm.Kind(n) = ND_INDEX Or mm.Kind(n) = ND_CALL Then If mm.B(n) <> 0 Then called(mm.A(n)) = True
        Next
    End If
    p = mm.A(mm.RootNode)
    Do While p <> 0
        If mm.FormKind <> "" And p > total Then Exit Do
        If mm.Kind(p) = ND_PROC Then
            last = total
            If mm.NextNode(p) > p Then last = mm.NextNode(p) - 1
            If last > total Then last = total
            known = "|me|" & LCase$(mm.Text(p)) & "|"
            For n = p + 1 To last
                If mm.Kind(n) = ND_DIM Or mm.Kind(n) = ND_PARAM Then known = known & LCase$(mm.Text(n)) & "|"
            Next
            For n = p + 1 To last
                If mm.Kind(n) = ND_NAME Then
                    w = "|" & LCase$(mm.Text(n)) & "|"
                    If InStr(known, w) = 0 Then
                        x = 0
                        If InStr(Replaced, w) > 0 Then
                            x = 1
                        ElseIf InStr(Inherited, w) > 0 Then
                            If InStr(kept, w) > 0 Then x = 1 Else If Not NameUsed(mm.Text(n), M) Then x = 1
                            If x = 1 And mm.FormKind <> "" Then
                                If called(n) Then
                                    If IsStdFunction(mm.Text(n)) Then
                                        x = 0
                                        If InStr(kept, w) > 0 Then mm.Text(n) = STD_MARK & mm.Text(n)      ' (else it would be the control)
                                    End If
                                End If
                            End If
                        End If
                        If x <> 0 Then
                            mm.MakeOfMe n
                        End If
                    End If
                End If
            Next
        End If
        p = mm.NextNode(p)
    Loop
End Sub

' In the module of a UserControl (and so for a PropertyPage and a UserDocument): UserControl.Name is Me.Name for a control that stands on it, else what its class gets from std-lib's
' (also when a control has that name: NamesOfMe).
Private Sub NamesOfControl(ByVal mm As SourceModule, ByVal Kind As String, ByVal Inherited As String)
    Dim n As Long, own As String
    own = "|"
    For n = mm.FirstMade To mm.NodeCount - 1
        If mm.Kind(n) = ND_DIM Then If (mm.Flags(n) And DF_CONTROL) <> 0 Then If InStr(Inherited, "|" & LCase$(mm.Text(n)) & "|") = 0 Then own = own & LCase$(mm.Text(n)) & "|"
    Next
    For n = 1 To mm.NodeCount - 1
        If mm.Kind(n) = ND_MEMBER Then
            If mm.Kind(mm.A(n)) = ND_NAME Then
                If LCase$(mm.Text(mm.A(n))) = Kind Then mm.MakeMe mm.A(n), InStr(own, "|" & LCase$(mm.Text(n)) & "|") = 0
            End If
        End If
    Next
    For n = 1 To mm.NodeCount - 1
        If mm.Kind(n) = ND_NAME Then If LCase$(mm.Text(n)) = Kind Then mm.MakeMe n, True
    Next
End Sub

' Every program has std-lib's function Name.
Private Function IsStdFunction(ByVal Name As String) As Boolean
    Dim i As Long
    Name = LCase$(Name)
    For i = 0 To mProcCount - 1
        If mProcName(i) = Name And mProcPublic(i) Then
            If mMod(mProcModule(i)).IsLibrary And Not mMod(mProcModule(i)).IsClass And Not mModInternal(mProcModule(i)) Then
                If (mMod(mProcModule(i)).Flags(mProcNode(i)) And PF_FUNCTION) <> 0 Then IsStdFunction = True: Exit Function
            End If
        End If
    Next
End Function

' Class M (being built) starts with the slots and events of the class it extends.
Private Sub TakeBase(ByVal M As Long)
    Dim b As Long, j As Long, i As Long
    b = mClassBase(M)
    For j = 0 To mClassSlotCount(b) - 1
        i = mClassFirstSlot(b) + j
        AddSlot M, mSlotName(i), mSlotKind(i), mSlotProc(i), mSlotField(i)
        mSlotFriend(mSlotCount - 1) = mSlotFriend(i)
    Next
    For j = 0 To mClassEventCount(b) - 1
        PutEvent M, mEventModule(mClassFirstEvent(b) + j), mEventNode(mClassFirstEvent(b) + j)
        mEventHidden(mEventCount - 1) = mEventHidden(mClassFirstEvent(b) + j)
    Next
    If Not IsControlClass(M) Then mClassEnum(M) = mClassEnum(b)
End Sub

' Class M, which forms see of a UserControl, also has the events that the UserControl's module declares, but for those whose names M has.
Private Sub TakeInnerEvents(ByVal M As Long)
    Dim k As Long, b As Long, j As Long
    b = mInner(M)
    For k = 0 To mClassEventCount(b) - 1
        If EventIsOwn(b, k) Then
            j = FindEvent(M, mMod(b).Text(EventNode(b, k)))
            If j >= 0 Then If EventHidden(M, j) Then j = -1
            PutEvent M, b, EventNode(b, k)
            mEventHidden(mEventCount - 1) = (j >= 0)
        End If
    Next
End Sub

' Class M cannot have a procedure or variable Name of its own: what it extends has it. (Those of a UserControl may have any names.)
Private Function InheritedName(ByVal M As Long, ByVal Name As String) As Boolean
    If Not (IsControlClass(M) Or IsPageClass(M) Or IsDocClass(M)) Then InheritedName = MemberOfBase(M, Name)
End Function

' The class that M extends has a member Name (Friend members and hidden ones do not count).
Private Function MemberOfBase(ByVal M As Long, ByVal Name As String) As Boolean
    Dim j As Long, b As Long
    b = mClassBase(M)
    If b < 0 Then Exit Function
    Name = LCase$(Name)
    For j = 0 To mClassSlotCount(b) - 1
        If Not SlotFriend(b, j) Then If LCase$(SlotName(b, j)) = Name Then MemberOfBase = True: Exit Function
    Next
End Function

' The Public or Friend procedure Node (number Proc) of class M: a slot of its own, or in std-lib the place of the one it inherits.
Private Sub AddMember(ByVal M As Long, ByVal Node As Long, ByVal Proc As Long, ByVal IsFriend As Boolean, ByVal Diag As Diagnostics)
    Dim mm As SourceModule, j As Long
    Set mm = mMod(M)
    If mm.ComKind = 5 And Not IsFriend Then
        ' (an ActiveX control's own member never replaces one of HostControl's)
    ElseIf (mm.IsLibrary Or IsFriend) And mClassBase(M) >= 0 Then
        j = FindSlot(mClassBase(M), mm.Text(Node), mProcKind(Proc))
        If j >= 0 Then
            If IsFriend And Not SlotFriend(M, j) Then Diag.Add mm.FileName, mm.NodeLine(Node), mm.Text(Node) & " is Public in the class it extends"
            mSlotFriend(mClassFirstSlot(M) + j) = IsFriend
            mSlotProc(mClassFirstSlot(M) + j) = Proc
            Exit Sub
        End If
    ElseIf InheritedName(M, mm.Text(Node)) Then
        Diag.Add mm.FileName, mm.NodeLine(Node), TakenName(M, mm.Text(Node))
        Exit Sub
    End If
    AddSlot M, mm.Text(Node), mProcKind(Proc), Proc, -1
    mSlotFriend(mSlotCount - 1) = IsFriend
End Sub

' Class M (being built) already lists interface IfaceModule.
Private Function IfaceListed(ByVal M As Long, ByVal IfaceModule As Long) As Boolean
    Dim i As Long
    For i = mClassFirstIface(M) To mIfaceCount - 1
        If mIfaceModule(i) = IfaceModule Then IfaceListed = True: Exit Function
    Next
End Function

Private Sub AddIface(ByVal M As Long, ByVal IfaceModule As Long, ByVal Node As Long)
    Dim k As Long
    If mIfaceCount > UBound(mIfaceModule) Then
        ReDim Preserve mIfaceModule(0 To mIfaceCount * 2 + 1)
        ReDim Preserve mIfaceNode(0 To mIfaceCount * 2 + 1)
    End If
    mIfaceModule(mIfaceCount) = IfaceModule
    mClassImplemented(IfaceModule) = True
    If Shapes <> "" Then
        For k = mClassFirstSlot(IfaceModule) To mClassFirstSlot(IfaceModule) + mClassSlotCount(IfaceModule) - 1
            If mSlotGone(k) <> "" Or mSlotAdded(k) Then
                ShapeFault = "the Public members of " & mMod(IfaceModule).ModuleName & " have changed, and " & mMod(M).ModuleName & " implements it"
                ' (a class that others see: what stands between them is made of its members)
                If mMod(M).ComKind <> 0 Or mMod(M).ComOwn Then ShapeFault = "the Public members of " & mMod(IfaceModule).ModuleName & " have changed, and other programs see it"
            End If
        Next
    End If
    mIfaceNode(mIfaceCount) = Node
    mIfaceCount = mIfaceCount + 1
    mClassIfaceCount(M) = mClassIfaceCount(M) + 1
End Sub

' ---------------------------------------------------------------- user-defined types
' compiler/DESIGN.md "User-defined types". The members of a Type are laid out as C lays out a struct:
' each at its natural alignment (at most 8), the size rounded up to the largest. Strings, objects and
' dynamic arrays are 8-byte pointers; a fixed array and a nested Type are inline.

Private Sub AddUdt(ByVal mm As SourceModule, ByVal M As Long, ByVal Node As Long, ByVal Diag As Diagnostics)
    Dim k As Long, mem As Long, j As Long, twice As Boolean
    If mUdtCount > UBound(mUdtName) Then
        k = mUdtCount * 2 + 1
        ReDim Preserve mUdtName(0 To k): ReDim Preserve mUdtModule(0 To k): ReDim Preserve mUdtNode(0 To k)
        ReDim Preserve mUdtPublic(0 To k): ReDim Preserve mUdtSize(0 To k): ReDim Preserve mUdtAlign(0 To k): ReDim Preserve mUdtLen(0 To k)
        ReDim Preserve mUdtState(0 To k): ReDim Preserve mUdtFirstMember(0 To k): ReDim Preserve mUdtMemberCount(0 To k)
    End If
    mUdtName(mUdtCount) = LCase$(mm.Text(Node))
    mUdtModule(mUdtCount) = M
    mUdtNode(mUdtCount) = Node
    mUdtPublic(mUdtCount) = (mm.Flags(Node) And DF_PUBLIC) <> 0
    mUdtState(mUdtCount) = 0
    mUdtFirstMember(mUdtCount) = mMemCount
    mem = mm.A(Node)
    Do While mem <> 0
        twice = False
        For j = mUdtFirstMember(mUdtCount) To mMemCount - 1
            If LCase$(mm.Text(mMemNode(j))) = LCase$(mm.Text(mem)) Then twice = True
        Next
        If twice Then
            Diag.Add mm.FileName, mm.NodeLine(mem), "the member " & mm.Text(mem) & " is declared twice in the Type " & mm.Text(Node)
        Else
            If mMemCount > UBound(mMemNode) Then
                ReDim Preserve mMemNode(0 To mMemCount * 2 + 1): ReDim Preserve mMemOffset(0 To mMemCount * 2 + 1)
            End If
            mMemNode(mMemCount) = mem
            mMemCount = mMemCount + 1
        End If
        mem = mm.NextNode(mem)
    Loop
    mUdtMemberCount(mUdtCount) = mMemCount - mUdtFirstMember(mUdtCount)
    mUdtCount = mUdtCount + 1
End Sub

Private Function FindUdtInModule(ByVal Name As String, ByVal M As Long) As Long
    Dim i As Long
    Name = LCase$(Name)
    For i = 0 To mUdtCount - 1
        If mUdtModule(i) = M Then
            If mUdtName(i) = Name Then FindUdtInModule = i: Exit Function
        End If
    Next
    FindUdtInModule = -1
End Function

' The Type code in FromModule names: its own module's, then a Public one of the program's modules, then
' of std-lib (as FindVar). Found twice at one level: Ambiguous.
Public Function FindUdt(ByVal Name As String, ByVal FromModule As Long, ByRef Ambiguous As Boolean) As Long
    Dim i As Long, pass As Long, found As Long, M As Long, first As Long, last As Long, tl As String
    Ambiguous = False
    FindUdt = FindUdtInModule(Name, FromModule)
    If FindUdt >= 0 Then Exit Function
    Name = LCase$(Name)
    Levels Name, FromModule, first, last, tl           ' std-lib's code sees std-lib's Types only
    For pass = first To last
        found = -1
        For i = 0 To mUdtCount - 1
            M = mUdtModule(i)
            If mUdtName(i) = Name And mUdtPublic(i) And (M <> FromModule Or tl <> "") And (Not mMod(M).IsClass Or mMod(M).Exposed) Then
                If AtLevel(M, pass, tl) And Visible(M, FromModule) Then
                    If found < 0 Then found = i Else If pass < 3 Then Ambiguous = True
                End If
            End If
        Next
        If found >= 0 Then FindUdt = found: Exit Function
    Next
    FindUdt = -1
End Function

' The size and alignment of a value of type Ty where it is stored (a member, a field, an element).
Private Sub TypeLayout(ByVal Ty As Long, ByRef Size As Long, ByRef Align As Long, ByVal Diag As Diagnostics)
    If IsUdtType(Ty) Then
        LayoutUdt Ty - TY_UDT, Diag
        Size = mUdtSize(Ty - TY_UDT): Align = mUdtAlign(Ty - TY_UDT)
        Exit Sub
    End If
    If IsFixStr(Ty) Then Size = 2 * FixLen(Ty): Align = 2: Exit Sub     ' its characters inline
    If Ty = TY_VARIANT Then Size = 24: Align = 8: Exit Sub
    If Ty = TY_DECIMAL Then Size = 16: Align = 8: Exit Sub
    If Ty = TY_LONG128 Then Size = 16: Align = 16: Exit Sub
    Select Case Ty
    Case TY_BYTE: Size = 1
    Case TY_BOOLEAN, TY_INTEGER: Size = 2
    Case TY_LONG, TY_SINGLE: Size = 4
    Case Else: Size = 8      ' LongLong, Double, String, an object, a dynamic array's pointer
    End Select
    Align = Size
End Sub

Private Sub LayoutUdt(ByVal U As Long, ByVal Diag As Diagnostics)
    Dim k As Long, mm As SourceModule, mn As Long, ty As Long, sz As Long, al As Long, off As Long, maxAl As Long
    Dim cnt As Long, pk As Long
    If mUdtState(U) = 2 Then Exit Sub
    Set mm = mMod(mUdtModule(U))
    If mUdtState(U) = 1 Then
        Diag.Add mm.FileName, mm.NodeLine(mUdtNode(U)), "the Type " & mm.Text(mUdtNode(U)) & " contains itself"
        mUdtSize(U) = 8: mUdtAlign(U) = 8: mUdtState(U) = 2
        Exit Sub
    End If
    mUdtState(U) = 1
    off = 0: maxAl = 1
    For k = 0 To mUdtMemberCount(U) - 1
        mn = mMemNode(mUdtFirstMember(U) + k)
        ty = mm.TypeId(mn)
        If IsArrayType(ty) And mm.B(mn) <> 0 Then
            ' a fixed array: its elements inline
            TypeLayout ElemType(ty), sz, al, Diag
            cnt = FixedCount(mm, mn, Diag)
            If cnt < 0 Then mUdtSize(U) = 8: mUdtAlign(U) = 8: mUdtState(U) = 2: Exit Sub
            If sz > MAX_SIZE \ cnt Then
                Diag.Add mm.FileName, mm.NodeLine(mn), "the Type " & mm.Text(mUdtNode(U)) & " is larger than 2 GB"
                mUdtSize(U) = 8: mUdtAlign(U) = 8: mUdtState(U) = 2
                Exit Sub
            End If
            sz = sz * cnt
            pk = pk + PackedLen(ElemType(ty)) * cnt
        Else
            TypeLayout ty, sz, al, Diag
            pk = pk + PackedLen(ty)
        End If
        If Not PlaceNext(off, sz, al) Then
            Diag.Add mm.FileName, mm.NodeLine(mn), "the Type " & mm.Text(mUdtNode(U)) & " is larger than 2 GB"
            mUdtSize(U) = 8: mUdtAlign(U) = 8: mUdtState(U) = 2
            Exit Sub
        End If
        mMemOffset(mUdtFirstMember(U) + k) = off - sz
        If al > maxAl Then maxAl = al
    Next
    If Not PlaceNext(off, 0, maxAl) Then
        Diag.Add mm.FileName, mm.NodeLine(mUdtNode(U)), "the Type " & mm.Text(mUdtNode(U)) & " is larger than 2 GB"
        off = 8
    End If
    mUdtSize(U) = off: mUdtAlign(U) = maxAl: mUdtLen(U) = pk: mUdtState(U) = 2
End Sub

' What a member of type Ty counts in Len of a Type (after its layout): its size without gaps, but a
' String, an object or a dynamic array counts 4, as in VB6, so record lengths of files stay the same.
Private Function PackedLen(ByVal Ty As Long) As Long
    If IsUdtType(Ty) Then PackedLen = mUdtLen(Ty - TY_UDT): Exit Function
    If IsFixStr(Ty) Then PackedLen = FixLen(Ty): Exit Function        ' one byte a character, as VB6
    Select Case Ty
    Case TY_BYTE: PackedLen = 1
    Case TY_BOOLEAN, TY_INTEGER: PackedLen = 2
    Case TY_LONG, TY_SINGLE: PackedLen = 4
    Case TY_LONGLONG, TY_DOUBLE, TY_CURRENCY, TY_DATE: PackedLen = 8
    Case TY_VARIANT, TY_DECIMAL, TY_LONG128: PackedLen = 16
    Case Else: PackedLen = 4      ' a String, an object, a dynamic array
    End Select
End Function

' The number of elements of the fixed array member Mn (an ND_DIM with bounds), or -1 after an error.
' Every bound is a constant whole number and no upper bound is below its lower one (as VB6).
Private Function FixedCount(ByVal mm As SourceModule, ByVal Mn As Long, ByVal Diag As Diagnostics) As Long
    Dim k As Long, lo As String, hi As String, ty As Long, n As String, total As Long, cnt As Long
    FixedCount = -1
    total = 1
    k = mm.B(Mn)
    Do While k <> 0
        lo = CStr(mm.OptionBase)
        If mm.A(k) <> 0 Then
            If Not ConstWholeOf(mm, mm.A(k), lo) Then
                Diag.Add mm.FileName, mm.NodeLine(Mn), "the bounds of the member " & mm.Text(Mn) & " must be constant whole numbers"
                Exit Function
            End If
        End If
        If Not ConstWholeOf(mm, mm.B(k), hi) Then
            Diag.Add mm.FileName, mm.NodeLine(Mn), "the bounds of the member " & mm.Text(Mn) & " must be constant whole numbers"
            Exit Function
        End If
        n = AddSigned(AddSigned(hi, Negate(lo)), "1")
        If Left$(n, 1) = "-" Or n = "0" Then
            Diag.Add mm.FileName, mm.NodeLine(Mn), "the member " & mm.Text(Mn) & " has an upper bound below its lower bound (no elements)"
            Exit Function
        End If
        If Not FitsSigned(n, 32) Then
            Diag.Add mm.FileName, mm.NodeLine(Mn), "the member " & mm.Text(Mn) & " is larger than 2 GB"
            Exit Function
        End If
        cnt = CLng(n)
        If total > MAX_SIZE \ cnt Then
            Diag.Add mm.FileName, mm.NodeLine(Mn), "the member " & mm.Text(Mn) & " is larger than 2 GB"
            Exit Function
        End If
        total = total * cnt
        k = mm.NextNode(k)
    Loop
    FixedCount = total
End Function

Private Function ConstWholeOf(ByVal mm As SourceModule, ByVal Node As Long, ByRef Value As String) As Boolean
    Dim ty As Long
    If Not ConstValue(mm, Node, Value, ty, 0) Then Exit Function
    ConstWholeOf = ConstToLongLong(Value, ty)
End Function

Private Function IsWholeType(ByVal Ty As Long) As Boolean
    IsWholeType = (Ty = TY_BYTE Or Ty = TY_INTEGER Or Ty = TY_LONG Or Ty = TY_LONGLONG Or Ty = TY_LONG128 Or Ty = TY_BOOLEAN)
End Function

' The type a fraction or a text beside a number of type Ty is rounded to for \, Mod and the logical operators.
Public Function WholeBeside(ByVal Ty As Long) As Long
    If Ty = TY_LONG128 Then WholeBeside = TY_LONG128 Else WholeBeside = TY_LONGLONG
End Function

' A Single, a Double or a Date, which is a Double.
Public Function IsFloatType(ByVal Ty As Long) As Boolean
    IsFloatType = (Ty = TY_SINGLE Or Ty = TY_DOUBLE Or Ty = TY_DATE)
End Function

' A number type that holds fractions.
Public Function HasFraction(ByVal Ty As Long) As Boolean
    HasFraction = (IsFloatType(Ty) Or Ty = TY_CURRENCY Or Ty = TY_DECIMAL)
End Function

Private Function IsNumberType(ByVal Ty As Long) As Boolean
    IsNumberType = IsWholeType(Ty) Or HasFraction(Ty)
End Function

' The type of A Op B (+ - * /) when one of them has a fraction, and of A / B always (vb6-lang/01-language.md):
' + and - with a Currency, and * of a Currency with a Currency or a whole number, give a Currency; else Single
' for a Single with a Single, Byte, Integer or Boolean, and Double for everything else. A Decimal with any number
' gives a Decimal. A Date plus or minus a number is a Date, a Date minus a Date a Double, and it counts as a Double in
' everything else.
Public Function FractionResult(ByVal Op As String, ByVal A As Long, ByVal B As Long) As Long
    FractionResult = TY_DOUBLE
    If A = TY_DECIMAL Or B = TY_DECIMAL Then FractionResult = TY_DECIMAL: Exit Function
    If A = TY_DATE Or B = TY_DATE Then
        If Op = "+" Or (Op = "-" And A <> B) Then FractionResult = TY_DATE
        Exit Function
    End If
    If A = TY_CURRENCY Or B = TY_CURRENCY Then
        If Op = "+" Or Op = "-" Then
            FractionResult = TY_CURRENCY
        ElseIf Op = "*" And Not IsFloatType(A) And Not IsFloatType(B) Then
            FractionResult = TY_CURRENCY
        End If
        Exit Function
    End If
    If A <> TY_SINGLE And B <> TY_SINGLE Then Exit Function
    If A = TY_LONG Or A = TY_LONGLONG Or A = TY_LONG128 Or A = TY_DOUBLE Then Exit Function
    If B = TY_LONG Or B = TY_LONGLONG Or B = TY_LONG128 Or B = TY_DOUBLE Then Exit Function
    FractionResult = TY_SINGLE
End Function

' The type a String operand of a binary operator is converted to (TA, TB: the types of both); TY_NONE: it
' stays a String. Comparing with a Boolean makes it a Boolean, the logical operators, \ and Mod a LongLong (a Long128 beside one),
' comparing with a Currency, adding one and subtracting a Currency, everything but ^ beside a Decimal a Decimal,
' comparing with a Date and adding one a Date, anything else with a number a Double
' (vb6-lang/01-language.md, m96, m99).
Public Function TextOperand(ByVal Op As String, ByVal TA As Long, ByVal TB As Long) As Long
    If TA <> TY_STRING And Not IsNumberType(TA) Then Exit Function
    If TB <> TY_STRING And Not IsNumberType(TB) Then Exit Function
    Dim num As Long
    num = TY_DOUBLE
    If TA = TY_CURRENCY Or TB = TY_CURRENCY Then num = TY_CURRENCY
    If TA = TY_DECIMAL Or TB = TY_DECIMAL Then num = TY_DECIMAL
    If (TA = TY_DATE Or TB = TY_DATE) And Op <> "-" Then num = TY_DATE
    Select Case Op
    Case "=", "<>", "<", ">", "<=", ">="
        If TA = TB Then Exit Function
        If TA = TY_BOOLEAN Or TB = TY_BOOLEAN Then TextOperand = TY_BOOLEAN Else TextOperand = num
    Case "+": If TA <> TB Then TextOperand = num
    Case "-": TextOperand = num
    Case "*", "/": If num = TY_DECIMAL Then TextOperand = num Else TextOperand = TY_DOUBLE
    Case "^": TextOperand = TY_DOUBLE
    Case "\", "mod", "and", "or", "xor", "eqv", "imp"
        TextOperand = WholeBeside(TA)
        If TB = TY_LONG128 Then TextOperand = TB
    End Select
End Function

' The type of A And B (Or, Xor, Eqv, Imp) for whole numbers: the wider one, a Boolean counting as an Integer.
Public Function WiderInt(ByVal A As Long, ByVal B As Long) As Long
    If A = TY_BOOLEAN Then A = TY_INTEGER
    If B = TY_BOOLEAN Then B = TY_INTEGER
    If A = TY_LONG128 Or B = TY_LONG128 Then
        WiderInt = TY_LONG128
    ElseIf A = TY_LONGLONG Or B = TY_LONGLONG Then
        WiderInt = TY_LONGLONG
    ElseIf A = TY_LONG Or B = TY_LONG Then
        WiderInt = TY_LONG
    ElseIf A = TY_INTEGER Or B = TY_INTEGER Then
        WiderInt = TY_INTEGER
    Else
        WiderInt = TY_BYTE
    End If
End Function

' The type in which A and B are compared when one of them has a fraction: as FractionResult of +, but a
' Single with a Double as Singles (as VB6: CSng(0.1) = 0.1 is True), and a Decimal with a Single or Double as that.
' A Date is compared as a Double.
Public Function CompareType(ByVal A As Long, ByVal B As Long) As Long
    If A = TY_DATE Or B = TY_DATE Then CompareType = TY_DOUBLE: Exit Function
    CompareType = FractionResult("+", A, B)
    If (A = TY_SINGLE And B = TY_DOUBLE) Or (A = TY_DOUBLE And B = TY_SINGLE) Then CompareType = TY_SINGLE
    If CompareType = TY_DECIMAL Then
        If A = TY_SINGLE Or B = TY_SINGLE Then
            CompareType = TY_SINGLE
        ElseIf A = TY_DOUBLE Or B = TY_DOUBLE Then
            CompareType = TY_DOUBLE
        End If
    End If
End Function

' ---- what CodeGen asks about a Type (U: its index, Ty - TY_UDT)

Public Property Get UdtCount() As Long
    UdtCount = mUdtCount
End Property

Public Property Get UdtSize(ByVal U As Long) As Long
    UdtSize = mUdtSize(U)
End Property

' Len of the Type: the sum of its member sizes without gaps (VB6's numbers, see PackedLen).
Public Property Get UdtLen(ByVal U As Long) As Long
    UdtLen = mUdtLen(U)
End Property

Public Property Get UdtAlign(ByVal U As Long) As Long
    UdtAlign = mUdtAlign(U)
End Property

' The Type's name as written.
Public Property Get UdtName(ByVal U As Long) As String
    UdtName = mMod(mUdtModule(U)).Text(mUdtNode(U))
End Property

Public Property Get UdtPublic(ByVal U As Long) As Boolean
    UdtPublic = mUdtPublic(U)
End Property

Public Property Get UdtModule(ByVal U As Long) As Long
    UdtModule = mUdtModule(U)
End Property

Public Property Get UdtNode(ByVal U As Long) As Long
    UdtNode = mUdtNode(U)
End Property

Public Property Get UdtMemberCount(ByVal U As Long) As Long
    UdtMemberCount = mUdtMemberCount(U)
End Property

' The ND_DIM of member k (in module UdtModule(U)).
Public Property Get UdtMemberNode(ByVal U As Long, ByVal k As Long) As Long
    UdtMemberNode = mMemNode(mUdtFirstMember(U) + k)
End Property

Public Property Get UdtMemberOffset(ByVal U As Long, ByVal k As Long) As Long
    UdtMemberOffset = mMemOffset(mUdtFirstMember(U) + k)
End Property

' The member named Name of Type U (its number), or -1.
Public Function FindUdtMember(ByVal U As Long, ByVal Name As String) As Long
    Dim k As Long, mm As SourceModule
    Set mm = mMod(mUdtModule(U))
    Name = LCase$(Name)
    For k = 0 To mUdtMemberCount(U) - 1
        If LCase$(mm.Text(mMemNode(mUdtFirstMember(U) + k))) = Name Then FindUdtMember = k: Exit Function
    Next
    FindUdtMember = -1
End Function

' The type word of a Variant that holds a value of type Ty (VarType's numbers; of a Type 36, of an array 8192 + the
' word of its elements), or -1 when none can.
Public Function VariantWord(ByVal Ty As Long) As Long
    If IsClassType(Ty) Then VariantWord = 9: Exit Function
    If IsUdtType(Ty) Then VariantWord = 36: Exit Function
    If IsArrayType(Ty) Then
        If ElemType(Ty) = TY_VARIANT Then VariantWord = 12 Else VariantWord = VariantWord(ElemType(Ty))
        If VariantWord >= 0 Then VariantWord = VariantWord + 8192
        Exit Function
    End If
    Select Case Ty
    Case TY_INTEGER: VariantWord = 2
    Case TY_LONG: VariantWord = 3
    Case TY_SINGLE: VariantWord = 4
    Case TY_DOUBLE: VariantWord = 5
    Case TY_CURRENCY: VariantWord = 6
    Case TY_DATE: VariantWord = 7
    Case TY_STRING: VariantWord = 8
    Case TY_NOTHING: VariantWord = 9
    Case TY_BOOLEAN: VariantWord = 11
    Case TY_DECIMAL: VariantWord = 14
    Case TY_BYTE: VariantWord = 17
    Case TY_LONGLONG: VariantWord = 20
    Case TY_LONG128: VariantWord = 128
    Case Else: VariantWord = -1
    End Select
End Function

' The size of a value of type Ty where it is stored (after ResolveTypes).
Public Function StoreSize(ByVal Ty As Long) As Long
    If IsUdtType(Ty) Then StoreSize = mUdtSize(Ty - TY_UDT): Exit Function
    If IsFixStr(Ty) Then StoreSize = 2 * FixLen(Ty): Exit Function
    Select Case Ty
    Case TY_BYTE: StoreSize = 1
    Case TY_BOOLEAN, TY_INTEGER: StoreSize = 2
    Case TY_LONG, TY_SINGLE: StoreSize = 4
    Case TY_VARIANT: StoreSize = 24
    Case TY_DECIMAL, TY_LONG128: StoreSize = 16
    Case Else: StoreSize = 8
    End Select
End Function

Public Function StoreAlign(ByVal Ty As Long) As Long
    If IsUdtType(Ty) Then
        StoreAlign = mUdtAlign(Ty - TY_UDT)
    ElseIf IsFixStr(Ty) Then
        StoreAlign = 2
    ElseIf Ty = TY_VARIANT Or Ty = TY_DECIMAL Then
        StoreAlign = 8
    Else
        StoreAlign = StoreSize(Ty)
    End If
End Function

' Type U holds, anywhere inside (members, nested Types, arrays), a value of the kind What: 1 a String,
' 2 an object or a Variant, 3 anything that must be freed or copied (a String, an object, a dynamic array), 4 a
' fixed-length String, 5 an object variable, 6 a dynamic array. Worked
' out once in ResolveTypes (WorkOutHolds), so it is only read afterwards, from any thread.
Public Function UdtHolds(ByVal U As Long, ByVal What As Long) As Boolean
    Select Case What
    Case 1: UdtHolds = (mUdtHolds(U) And 1) <> 0
    Case 2: UdtHolds = (mUdtHolds(U) And 2) <> 0
    Case 4: UdtHolds = (mUdtHolds(U) And 8) <> 0
    Case 5: UdtHolds = (mUdtHolds(U) And 16) <> 0
    Case 6: UdtHolds = (mUdtHolds(U) And 32) <> 0
    Case Else: UdtHolds = (mUdtHolds(U) And 4) <> 0
    End Select
End Function

' What every Type holds. A dynamic array member may hold its own Type (Kids() As Node), so the answers
' are grown until they change no more, never followed as a recursion.
Private Sub WorkOutHolds()
    Dim u As Long, k As Long, ty As Long, mm As SourceModule, mn As Long, h As Long, changed As Boolean
    ReDim mUdtHolds(0 To mUdtCount)
    Do
        changed = False
        For u = 0 To mUdtCount - 1
            Set mm = mMod(mUdtModule(u))
            h = mUdtHolds(u)
            For k = 0 To mUdtMemberCount(u) - 1
                mn = mMemNode(mUdtFirstMember(u) + k)
                ty = mm.TypeId(mn)
                If IsArrayType(ty) Then
                    If mm.B(mn) = 0 Then h = h Or 36
                    ty = ElemType(ty)
                End If
                If IsUdtType(ty) Then
                    h = h Or mUdtHolds(ty - TY_UDT)
                ElseIf ty = TY_STRING Then
                    h = h Or 5
                ElseIf IsClassType(ty) Then
                    h = h Or 22
                ElseIf ty = TY_VARIANT Then
                    h = h Or 6      ' it may hold an object
                ElseIf IsFixStr(ty) Then
                    h = h Or 8
                End If
            Next
            If h <> mUdtHolds(u) Then mUdtHolds(u) = h: changed = True
        Next
    Loop While changed
End Sub

' ---------------------------------------------------------------- constants
' Works out a constant expression at compile time: Value is decimal text (whole numbers, Boolean -1/0),
' the bits of a Single or Double, a Decimal's number and scale (both as SoftFloat has them) or the text of a String. Node may be a Const's ND_DIM (its value and declared type) or an expression.
' Gen: the CodeGen of a procedure being written, whose local constants a name may mean (else Nothing).
Public Function ConstValue(ByVal Cm As SourceModule, ByVal Node As Long, ByRef Value As String, _
    ByRef Ty As Long, ByVal Depth As Long, Optional ByVal Gen As CodeGen = Nothing, Optional ByVal Locals As String) As Boolean
    Dim a As String, b As String, ta As Long, tb As Long, i As Long, amb As Boolean, cmi As Long, ln As Long
    Dim ln_s As String
    ' Depth counts the steps from one constant to another: more than 50 is a circle
    If Depth > 50 Then Exit Function
    Select Case Cm.Kind(Node)
    Case ND_DIM
        ' a module's constant means the names of its module, never a procedure's locals
        If (Cm.Flags(Node) And DF_MODULE) <> 0 Then Set Gen = Nothing: Locals = ""
        If Cm.A(Node) = 0 Then
            ' a member of an Enum without a value: the one before + 1 (the first: 0)
            If (Cm.Flags(Node) And DF_ENUM) = 0 Then Exit Function
            ln = Node: i = 0
            Do While Cm.A(ln) = 0 And Cm.D(ln) <> 0
                ln = Cm.D(ln): i = i + 1
            Loop
            If Cm.A(ln) = 0 Then
                Value = CStr(i)
            Else
                If Not ConstValue(Cm, ln, Value, Ty, Depth + 1) Then Exit Function
                Value = AddSigned(Value, CStr(i))
            End If
            Ty = TY_LONG
            ConstValue = FitsConst(Value, TY_LONG)
            Exit Function
        End If
        If Not ConstValue(Cm, Cm.A(Node), Value, Ty, Depth, Gen, Locals) Then Exit Function
        If Cm.TypeId(Node) <> TY_NONE And Cm.TypeId(Node) <> Ty Then
            If Cm.TypeId(Node) = TY_STRING Then
                Value = ConstText(Value, Ty)
            ElseIf Not ConstConvert(Value, Ty, Cm.TypeId(Node)) Then
                Exit Function
            End If
            Ty = Cm.TypeId(Node)
        End If
        ConstValue = True
    Case ND_NUM
        Value = Cm.Text(Node)
        If Cm.TypeId(Node) <> TY_NONE Then
            Ty = Cm.TypeId(Node)
            ConstValue = (Ty <> TY_CURRENCY)
            If Ty = TY_CURRENCY Then ConstValue = FitsConst(Value, Ty)
            Exit Function
        End If
        If Value = "9223372036854775808" And Cm.Text2(Node) = "" Then
            Ty = TY_LONGLONG
            ConstValue = ConstConvert(Value, Ty, TY_DOUBLE)
            Ty = TY_DOUBLE
            Exit Function
        End If
        Select Case Cm.Text2(Node)
        Case "%": Ty = TY_INTEGER
        Case "&": Ty = TY_LONG
        Case "^": Ty = TY_LONGLONG
        Case Else
            If FitsSigned(Value, 16) Then Ty = TY_INTEGER Else If FitsSigned(Value, 32) Then Ty = TY_LONG Else Ty = TY_LONGLONG
        End Select
        ConstValue = FitsSigned(Value, 64)
    Case ND_STR
        Value = Cm.Text(Node): Ty = TY_STRING: ConstValue = True
    Case ND_BOOL
        If Cm.Flags(Node) = 1 Then Value = "-1" Else Value = "0"
        Ty = TY_BOOLEAN: ConstValue = True
    Case ND_UNARY
        If Cm.Text(Node) = "-" And Cm.Kind(Cm.A(Node)) = ND_NUM Then
            ' the smallest LongLong and Currency: the digits alone are too large for one
            If Cm.Text(Cm.A(Node)) = "9223372036854775808" Then
                Ty = Cm.TypeId(Cm.A(Node))
                If Ty = TY_NONE Then Ty = TY_LONGLONG
                Value = "-9223372036854775808": ConstValue = True
                Exit Function
            End If
        End If
        If Not ConstValue(Cm, Cm.A(Node), a, ta, Depth, Gen, Locals) Then Exit Function
        ' a String where a number is wanted, as CodeGen.EvalUnary
        If ta = TY_STRING And Cm.Text(Node) <> "paren" Then
            If Cm.Text(Node) = "not" Then i = TY_LONGLONG Else i = TY_DOUBLE
            If Not ConstConvert(a, ta, i) Then Exit Function
            ta = i
        End If
        If Cm.Text(Node) = "paren" Then
            Value = a: Ty = ta: ConstValue = True
        ElseIf Cm.Text(Node) = "-" And IsFloatType(ta) Then
            Value = SfNegate(a): Ty = ta: ConstValue = True
            If Ty = TY_DATE Then ConstValue = DateFits(Value)
        ElseIf Cm.Text(Node) = "-" And ta = TY_DECIMAL Then
            Value = Negate(a): Ty = ta: ConstValue = True
        ElseIf Cm.Text(Node) = "-" And ta = TY_CURRENCY Then
            Value = Negate(a): Ty = ta: ConstValue = FitsConst(Value, Ty)
        ElseIf Cm.Text(Node) = "-" And IsWholeType(ta) Then
            ' the types are those of CodeGen.EvalUnary: -literal is one number, any other whole number a LongLong
            Value = Negate(a)
            Ty = WholeBeside(ta)
            If Cm.Kind(Cm.A(Node)) = ND_NUM Then
                If Cm.Text2(Cm.A(Node)) <> "" Then
                    Ty = ta
                ElseIf FitsSigned(Value, 16) Then
                    Ty = TY_INTEGER
                ElseIf FitsSigned(Value, 32) Then
                    Ty = TY_LONG
                End If
            End If
            ConstValue = FitsConst(Value, Ty)
        ElseIf Cm.Text(Node) = "not" And IsNumberType(ta) Then
            If Not ConstToWhole(a, ta, TY_LONGLONG) Then Exit Function
            Value = BitsOp(a, "0", "not")
            Ty = ta
            If Ty = TY_BYTE Then Value = BitsOp(Value, "255", "and")
            ConstValue = True
        End If
    Case ND_INDEX
        ConstValue = ConstCall(Cm, Node, Value, Ty, Depth, Gen, Locals)
    Case ND_BINARY
        If Not ConstValue(Cm, Cm.A(Node), a, ta, Depth, Gen, Locals) Then Exit Function
        If Not ConstValue(Cm, Cm.B(Node), b, tb, Depth, Gen, Locals) Then Exit Function
        If ta = TY_STRING Or tb = TY_STRING Then
            i = TextOperand(Cm.Text(Node), ta, tb)
            If i <> TY_NONE Then
                If ta = TY_STRING Then
                    If Not ConstConvert(a, ta, i) Then Exit Function
                    ta = i
                End If
                If tb = TY_STRING Then
                    If Not ConstConvert(b, tb, i) Then Exit Function
                    tb = i
                End If
            End If
        End If
        If Cm.Text(Node) = "^" Then
            If Not ConstConvert(a, ta, TY_DOUBLE) Then Exit Function
            If Not ConstConvert(b, tb, TY_DOUBLE) Then Exit Function
            Ty = TY_DOUBLE
            ConstValue = (SfPower(a, b, Value) = 0)
            Exit Function
        End If
        If IsNumberType(ta) And IsNumberType(tb) And (HasFraction(ta) Or HasFraction(tb) Or Cm.Text(Node) = "/") Then
            Select Case Cm.Text(Node)
            Case "+", "-", "*", "/"
                Ty = FractionResult(Cm.Text(Node), ta, tb)
                If Ty = TY_DECIMAL Then
                    If Not ConstConvert(a, ta, Ty) Then Exit Function
                    If Not ConstConvert(b, tb, Ty) Then Exit Function
                    ConstValue = (DcArith(a, Cm.Text(Node), b, Value) = 0)
                    Exit Function
                End If
                If Ty = TY_DATE Then
                    If Not ConstConvert(a, ta, TY_DOUBLE) Then Exit Function
                    If Not ConstConvert(b, tb, TY_DOUBLE) Then Exit Function
                    If SfArith(a, Cm.Text(Node), b, False, Value) = 0 Then ConstValue = DateFits(Value)
                    Exit Function
                End If
                If Ty = TY_CURRENCY Then
                    ' (a whole number may be beyond the Currencies: times 0.5@ it is not)
                    If IsFloatType(ta) Then
                        If Not ConstConvert(a, ta, Ty) Then Exit Function
                        ta = Ty
                    End If
                    If IsFloatType(tb) Then
                        If Not ConstConvert(b, tb, Ty) Then Exit Function
                        tb = Ty
                    End If
                    If CyArith(ConstUnits(a, ta), Cm.Text(Node), ConstUnits(b, tb), Value) <> 0 Then Exit Function
                    ConstValue = FitsConst(Value, Ty)
                    Exit Function
                End If
                If ta <> TY_CURRENCY Then
                    If Not ConstConvert(a, ta, Ty) Then Exit Function
                End If
                If tb <> TY_CURRENCY Then
                    If Not ConstConvert(b, tb, Ty) Then Exit Function
                End If
                If ta = TY_CURRENCY Or tb = TY_CURRENCY Then
                    ConstValue = (CyFloatArith(a, ta = TY_CURRENCY, Cm.Text(Node), b, tb = TY_CURRENCY, Value) = 0)
                    Exit Function
                End If
                ConstValue = (SfArith(a, Cm.Text(Node), b, Ty = TY_SINGLE, Value) = 0)
                Exit Function
            Case "\", "mod", "and", "or", "xor", "eqv", "imp"
                If Not ConstToWhole(a, ta, WholeBeside(tb)) Then Exit Function
                If Not ConstToWhole(b, tb, WholeBeside(ta)) Then Exit Function
            End Select
        End If
        Select Case Cm.Text(Node)
        Case "&"
            Value = ConstText(a, ta) & ConstText(b, tb): Ty = TY_STRING: ConstValue = True
        Case "+", "-", "*"
            If ta = TY_STRING And tb = TY_STRING Then Value = a & b: Ty = TY_STRING: ConstValue = True
            If IsWholeType(ta) And IsWholeType(tb) Then
                If Cm.Text(Node) = "+" Then
                    Value = AddSigned(a, b)
                ElseIf Cm.Text(Node) = "-" Then
                    Value = AddSigned(a, Negate(b))
                Else
                    Value = MulSigned(a, b)
                End If
                Ty = WholeBeside(ta)
                If tb = TY_LONG128 Then Ty = tb
                ConstValue = FitsConst(Value, Ty)
            End If
        Case "\", "mod"
            If IsWholeType(ta) And IsWholeType(tb) And b <> "0" Then
                Value = DivSigned(a, b, ln_s)
                If Cm.Text(Node) = "mod" Then Value = ln_s
                Ty = WiderInt(ta, tb)
                If Ty = TY_BYTE Or Ty = TY_INTEGER Then Ty = TY_LONG
                ConstValue = FitsConst(Value, Ty)
            End If
        Case "and", "or", "xor", "eqv", "imp"
            If IsWholeType(ta) And IsWholeType(tb) Then
                If Cm.Text(Node) = "eqv" Then
                    Value = BitsOp(BitsOp(a, b, "xor"), "0", "not")
                ElseIf Cm.Text(Node) = "imp" Then
                    Value = BitsOp(BitsOp(a, "0", "not"), b, "or")
                Else
                    Value = BitsOp(a, b, Cm.Text(Node))
                End If
                If ta = TY_BOOLEAN And tb = TY_BOOLEAN Then Ty = TY_BOOLEAN Else Ty = WiderInt(ta, tb)
                If Ty = TY_BYTE Then Value = BitsOp(Value, "255", "and")
                ConstValue = True
            End If
        Case "=", "<>", "<", ">", "<=", ">="
            i = 2
            If IsWholeType(ta) And IsWholeType(tb) Then
                i = CompareSigned(a, b)
            ElseIf ta = TY_STRING And tb = TY_STRING Then
                If a = b Then i = 0 Else If a < b Then i = -1 Else i = 1
            ElseIf IsNumberType(ta) And IsNumberType(tb) Then
                i = ConstCompare(a, ta, b, tb)
            End If
            If i <> 2 Then
                Select Case Cm.Text(Node)
                Case "=": amb = (i = 0)
                Case "<>": amb = (i <> 0)
                Case "<": amb = (i < 0)
                Case ">": amb = (i > 0)
                Case "<=": amb = (i <= 0)
                Case Else: amb = (i >= 0)
                End Select
                If amb Then Value = "-1" Else Value = "0"
                Ty = TY_BOOLEAN
                ConstValue = True
            End If
        End Select
    Case ND_NAME
        ' a local constant of the procedure being written, then one of the module or any visible one
        If Locals <> "" Then
            i = InStr(Locals, "|" & LCase$(Cm.Text(Node)) & "=")
            If i > 0 Then
                i = i + Len(Cm.Text(Node)) + 2
                ln = CLng(Mid$(Locals, i, InStr(i, Locals, "|") - i))
                If ln <> 0 Then ConstValue = ConstValue(Cm, ln, Value, Ty, Depth + 1, Nothing, Locals)
                Exit Function
            End If
        End If
        If Not (Gen Is Nothing) Then
            If Gen.LocalConst(Cm, Cm.Text(Node), ln) Then
                If ln <> 0 Then ConstValue = ConstValue(Cm, ln, Value, Ty, Depth + 1, Gen, Locals)
                Exit Function
            End If
        End If
        cmi = IndexOfModule(Cm)
        i = FindVar(Cm.Text(Node), cmi, amb)
        If i >= 0 And Not amb Then
            If mVarIsConst(i) Then
                ConstValue = ConstValue(mMod(mVarModule(i)), mVarNode(i), Value, Ty, Depth + 1)
            End If
        ElseIf i < 0 Then
            ConstValue = PredefinedConst(Cm.Text(Node), Value, Ty)
            If ConstValue Then If CallsOwn(Cm.Text(Node), cmi) Then ConstValue = False
        End If
    Case ND_MEMBER
        ' Enum.Member, Module.Enum.Member, Module.Const
        i = EnumMemberRef(Cm, Node, Gen, a)
        If i < 0 And a = "" Then
            If Cm.Kind(Cm.A(Node)) <> ND_NAME Then Exit Function
            b = Cm.Text(Cm.A(Node))
            If Not (Gen Is Nothing) Then
                If Gen.HidesName(Cm, b) Then Exit Function
            End If
            cmi = IndexOfModule(Cm)
            ln = FindModule(b, cmi)
            If ln < 0 Then Exit Function
            If NameHidesModule(b, cmi) Then Exit Function
            i = FindVarQualified(ln, Cm.Text(Node), cmi)
        End If
        If i >= 0 Then
            If mVarIsConst(i) Then ConstValue = ConstValue(mMod(mVarModule(i)), mVarNode(i), Value, Ty, Depth + 1)
        End If
    End Select
End Function

' Converts a constant between the number types, as a run-time conversion does. False: it does not fit, or
' it is no number.
Public Function ConstConvert(ByRef Value As String, ByVal FromTy As Long, ByVal ToTy As Long) As Boolean
    If FromTy = ToTy Then ConstConvert = True: Exit Function
    If FromTy = TY_STRING Then ConstConvert = ConstFromText(Value, ToTy): Exit Function
    If Not IsNumberType(FromTy) Or Not IsNumberType(ToTy) Then Exit Function
    If FromTy = TY_DATE Then
        ' its Double
        ConstConvert = ConstConvert(Value, TY_DOUBLE, ToTy)
        Exit Function
    ElseIf ToTy = TY_DATE Then
        If ConstConvert(Value, FromTy, TY_DOUBLE) Then ConstConvert = DateFits(Value)
        Exit Function
    End If
    If ToTy = TY_DECIMAL Then
        If IsFloatType(FromTy) Then
            ConstConvert = (DcFromFloat(Value, FromTy = TY_SINGLE, Value) = 0)
        Else
            ' (a Long128 may be beyond the Decimals, whose numbers are below 2^96)
            If Left$(Value, 1) = "-" Then ConstConvert = FitsSigned(Mid$(Value, 2), 97) Else ConstConvert = FitsSigned(Value, 97)
            If FromTy = TY_CURRENCY Then Value = Value & "|4" Else Value = Value & "|0"
        End If
        Exit Function
    ElseIf FromTy = TY_DECIMAL And IsFloatType(ToTy) Then
        Value = DcToFloat(Value, ToTy = TY_SINGLE)
        ConstConvert = True
        Exit Function
    ElseIf FromTy = TY_DECIMAL Then
        ' units of a Currency, 1 or 0 for a Boolean, else a whole number
        If ToTy = TY_BOOLEAN Then
            If Left$(Value, 2) = "0|" Then Value = "0" Else Value = "-1"
            ConstConvert = True
        ElseIf ToTy = TY_CURRENCY Then
            If DcToUnits(Value, 4, Value) = 0 Then ConstConvert = FitsConst(Value, ToTy)
        ElseIf DcToUnits(Value, 0, Value) = 0 Then
            ConstConvert = FitsConst(Value, ToTy)
        End If
        Exit Function
    End If
    If ToTy = TY_BOOLEAN Then
        If IsFloatType(FromTy) Then
            If SfIsZero(Value) Then Value = "0" Else Value = "-1"
        ElseIf Value <> "0" Then
            Value = "-1"
        End If
        ConstConvert = True
    ElseIf ToTy = TY_CURRENCY Then
        Value = ConstUnits(Value, FromTy)
        If Value <> "" Then ConstConvert = FitsConst(Value, ToTy)
    ElseIf IsFloatType(ToTy) Then
        If FromTy = TY_CURRENCY Then
            Value = CyToFloat(Value, ToTy = TY_SINGLE)
            ConstConvert = True
        ElseIf FromTy = TY_DOUBLE Then
            ConstConvert = (SfToSingle(Value, Value) = 0)
        ElseIf FromTy = TY_SINGLE Then
            ConstConvert = True
        Else
            ConstConvert = (SfFromWhole(Value, ToTy = TY_SINGLE, Value) = 0)
        End If
    Else
        If IsFloatType(FromTy) Then Value = SfToWhole(Value)
        If FromTy = TY_CURRENCY Then Value = CyToWhole(Value)
        If FromTy = TY_BOOLEAN And ToTy = TY_BYTE And Value = "-1" Then Value = "255"     ' as VB6
        ConstConvert = FitsConst(Value, ToTy)
    End If
End Function

' Function(constant) in a constant expression: Len, LenB, Abs, Int, Fix, Sgn and the conversions, as VB6 has them in array bounds, Enum
' and default values (m156).
Private Function ConstCall(ByVal Cm As SourceModule, ByVal Node As Long, ByRef Value As String, ByRef Ty As Long, ByVal Depth As Long, _
    ByVal Gen As CodeGen, ByVal Locals As String) As Boolean
    Dim fn As String, i As Long, amb As Boolean, a As String, ta As Long, neg As Boolean, w As String, b As String, k As Long
    If Cm.Kind(Cm.A(Node)) <> ND_NAME Or Cm.B(Node) = 0 Then Exit Function
    If Cm.Kind(Cm.B(Node)) <> ND_ARG Or Cm.NextNode(Cm.B(Node)) <> 0 Then Exit Function
    fn = LCase$(Cm.Text(Cm.A(Node)))
    If InStr(" len lenb abs int fix sgn cbool cbyte cint clng clnglng clngptr csng cdbl ccur cdate cdec cstr cvar ", " " & fn & " ") = 0 Then Exit Function
    i = FindProc(fn, IndexOfModule(Cm), amb)
    If amb Then Exit Function
    If i >= 0 Then If Not mMod(mProcModule(i)).IsLibrary Then Exit Function
    If Not ConstValue(Cm, Cm.A(Cm.B(Node)), a, ta, Depth, Gen, Locals) Then Exit Function
    Value = a
    Ty = ta
    Select Case fn
    Case "len", "lenb"
        If ta <> TY_STRING Then Exit Function
        Value = CStr(Len(a))
        If fn = "lenb" Then Value = CStr(Len(a) * 2)
        Ty = TY_LONG
        ConstCall = True
        Exit Function
    Case "cvar": ConstCall = True: Exit Function
    Case "cstr"
        If ta <> TY_STRING Then Value = ConstText(a, ta)
        Ty = TY_STRING
        ConstCall = True
        Exit Function
    Case "cbool": Ty = TY_BOOLEAN
    Case "cbyte": Ty = TY_BYTE
    Case "cint": Ty = TY_INTEGER
    Case "clng": Ty = TY_LONG
    Case "clnglng", "clngptr": Ty = TY_LONGLONG
    Case "csng": Ty = TY_SINGLE
    Case "cdbl": Ty = TY_DOUBLE
    Case "ccur": Ty = TY_CURRENCY
    Case "cdate": Ty = TY_DATE
    Case "cdec": Ty = TY_DECIMAL
    End Select
    If Left$(fn, 1) = "c" Then ConstCall = ConstConvert(Value, ta, Ty): Exit Function
    If ta = TY_STRING Then
        If Not ConstConvert(a, ta, TY_DOUBLE) Then Exit Function
        ta = TY_DOUBLE
    ElseIf ta = TY_BOOLEAN Then
        ta = TY_INTEGER
    End If
    Ty = ta
    Value = a
    If IsFloatType(ta) Then neg = (SfCompare(a, "0000000000000000") < 0) Else neg = (Left$(a, 1) = "-")
    Select Case fn
    Case "abs"
        If neg Then If IsFloatType(ta) Then Value = SfNegate(a) Else Value = Negate(a)
        If ta = TY_DECIMAL Or IsFloatType(ta) Then ConstCall = True Else ConstCall = FitsConst(Value, ta)
    Case "sgn"
        Ty = TY_INTEGER
        If neg Then
            Value = "-1"
        ElseIf IsFloatType(ta) Then
            If SfIsZero(a) Then Value = "0" Else Value = "1"
        ElseIf a = "0" Or Left$(a, 2) = "0|" Then
            Value = "0"
        Else
            Value = "1"
        End If
        ConstCall = True
    Case Else
        If ta = TY_DECIMAL Then Exit Function
        If ta = TY_CURRENCY Then
            w = CyToWhole(a)
            k = CompareSigned(MulSigned(w, "10000"), a)
        ElseIf IsFloatType(ta) Then
            w = SfToWhole(a)
            If SfFromWhole(w, False, b) <> 0 Then Exit Function
            k = SfCompare(b, a)
        End If
        ' w is the nearest whole number: one back when it lies beyond the number
        If k > 0 And Not (neg And fn = "fix") Then w = AddSigned(w, "-1")
        If k < 0 And neg And fn = "fix" Then w = AddSigned(w, "1")
        If ta = TY_CURRENCY Then
            Value = MulSigned(w, "10000")
            ConstCall = FitsConst(Value, ta)
        ElseIf IsFloatType(ta) Then
            ConstCall = (SfFromWhole(w, ta = TY_SINGLE, Value) = 0)
        Else
            ConstCall = True
        End If
    End Select
End Function

' A constant number in units of 1/10000, as large as it is; "": it is no number.
Private Function ConstUnits(ByVal Value As String, ByVal Ty As Long) As String
    If Ty = TY_CURRENCY Then
        ConstUnits = Value
    ElseIf IsFloatType(Ty) Then
        If CyFromFloat(Value, Value) Then ConstUnits = Value
    Else
        ConstUnits = MulSigned(Value, "10000")
    End If
End Function

' Text to a constant number, as a run-time conversion does. False: no number, or it does not fit.
Private Function ConstFromText(ByRef Value As String, ByVal ToTy As Long) As Boolean
    Dim t As String
    If ToTy = TY_DATE Then
        If DateFromText(Value, Value) Then
            ConstFromText = True
        ElseIf SfFromText(Value, False, Value) = 0 Then
            ConstFromText = DateFits(Value)
        End If
    ElseIf IsFloatType(ToTy) Then
        ConstFromText = (SfFromText(Value, ToTy = TY_SINGLE, Value) = 0)
    ElseIf ToTy = TY_DECIMAL Then
        ConstFromText = (DcFromText(Value, Value) = 0)
    ElseIf ToTy = TY_CURRENCY Then
        If CyFromText(Value, Value) = 0 Then ConstFromText = FitsConst(Value, ToTy)
    ElseIf ToTy = TY_BOOLEAN Then
        t = UCase$(TrimBlanks(Value))
        If t = "TRUE" Or t = "#TRUE#" Then
            Value = "-1"
        ElseIf t = "FALSE" Or t = "#FALSE#" Then
            Value = "0"
        ElseIf SfFromText(Value, False, Value) <> 0 Then
            Exit Function
        ElseIf SfIsZero(Value) Then
            Value = "0"
        Else
            Value = "-1"
        End If
        ConstFromText = True
    ElseIf IsWholeType(ToTy) Then
        Dim bits As Long
        bits = 64
        If ToTy = TY_LONG128 Then bits = 128
        If ToTy = TY_LONG Then bits = 32
        If ToTy = TY_INTEGER Or ToTy = TY_BYTE Then bits = 16
        If SfWholeFromText(Value, bits, Value) = 0 Then ConstFromText = FitsConst(Value, ToTy)
    End If
End Function

' A constant as text, as a run-time conversion to a String gives it.
Private Function ConstText(ByVal Value As String, ByVal Ty As Long) As String
    If Ty = TY_BOOLEAN Then
        If Value = "0" Then ConstText = "False" Else ConstText = "True"
    ElseIf Ty = TY_DATE Then
        ConstText = DateToText(Value)
    ElseIf IsFloatType(Ty) Then
        ConstText = SfToText(Value, Ty = TY_SINGLE)
    ElseIf Ty = TY_CURRENCY Then
        ConstText = CyToText(Value)
    ElseIf Ty = TY_DECIMAL Then
        ConstText = DcToText(Value)
    Else
        ConstText = Value
    End If
End Function

' A constant number as a whole number: a fraction is rounded half to even to the type Whole, a LongLong or Long128 (as VB6 rounds
' an array's bounds, an Enum's values and the length of a String * n).
Public Function ConstToWhole(ByRef Value As String, ByRef Ty As Long, ByVal Whole As Long) As Boolean
    If HasFraction(Ty) Then
        If Not ConstConvert(Value, Ty, Whole) Then Exit Function
        Ty = Whole
    End If
    ConstToWhole = IsWholeType(Ty)
End Function

' The same for a bound, a length or the value of an Enum: a Long128 must fit a LongLong.
Public Function ConstToLongLong(ByRef Value As String, ByRef Ty As Long) As Boolean
    If Not ConstToWhole(Value, Ty, TY_LONGLONG) Then Exit Function
    If Ty = TY_LONG128 Then Ty = TY_LONGLONG
    ConstToLongLong = FitsSigned(Value, 64)
End Function

' -1, 0 or 1: two numbers, at least one with a fraction, compared as CompareType says.
Private Function ConstCompare(ByVal A As String, ByVal TA As Long, ByVal B As String, ByVal TB As Long) As Long
    Dim ty As Long, t As String
    ty = CompareType(TA, TB)
    If ty = TY_DECIMAL Then
        If ConstConvert(A, TA, ty) And ConstConvert(B, TB, ty) Then
            ConstCompare = DcCompare(A, B)
        ElseIf TA = TY_LONG128 Then
            ' beyond the Decimals
            If Left$(A, 1) = "-" Then ConstCompare = -1 Else ConstCompare = 1
        Else
            If Left$(B, 1) = "-" Then ConstCompare = 1 Else ConstCompare = -1
        End If
        Exit Function
    End If
    If ty = TY_CURRENCY Then
        ' a Double is rounded to 4 decimals, a whole number stays exact, both without a limit
        ConstCompare = CompareSigned(ConstUnits(A, TA), ConstUnits(B, TB))
        Exit Function
    End If
    If Not IsFloatType(TA) Then t = A: If ConstConvert(t, TA, ty) Then A = t
    If Not IsFloatType(TB) Then t = B: If ConstConvert(t, TB, ty) Then B = t
    If ty = TY_SINGLE Then
        ' a Double beyond the Singles stays as it is: it is beyond the other number too
        If TA = TY_DOUBLE Then t = A: If ConstConvert(t, TA, ty) Then A = t
        If TB = TY_DOUBLE Then t = B: If ConstConvert(t, TB, ty) Then B = t
    End If
    ConstCompare = SfCompare(A, B)
End Function

' VB's built-in constants that the compiler knows itself.
Public Function PredefinedConst(ByVal Name As String, ByRef Value As String, ByRef Ty As Long) As Boolean
    PredefinedConst = True
    Ty = TY_STRING
    Select Case LCase$(PlainName(Name))
    Case "vbcrlf", "vbnewline": Value = vbCrLf
    Case "vbcr": Value = vbCr
    Case "vblf": Value = vbLf
    Case "vbtab": Value = vbTab
    Case "vbnullchar": Value = vbNullChar
    Case "vbnullstring": Value = ""
    Case "vbback": Value = Chr$(8)
    Case "vbformfeed": Value = Chr$(12)
    Case "vbverticaltab": Value = Chr$(11)
    Case "vbobjecterror": Ty = TY_LONG: Value = "-2147221504"
    Case Else: PredefinedConst = False
    End Select
End Function

Private Function FitsConst(ByVal Value As String, ByVal Ty As Long) As Boolean
    Select Case Ty
    Case TY_BYTE: FitsConst = FitsSigned(Value, 9) And Left$(Value, 1) <> "-"
    Case TY_INTEGER: FitsConst = FitsSigned(Value, 16)
    Case TY_LONG: FitsConst = FitsSigned(Value, 32)
    Case TY_LONG128: FitsConst = FitsSigned(Value, 128)
    Case Else: FitsConst = FitsSigned(Value, 64)
    End Select
End Function
