VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ComServer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What others see of a component (compiler/DESIGN.md "Components"). Describe takes the program after its types are resolved: it describes
' the Public classes, their events, Enums and Types as a type library (TypeLibWriter), and writes modules in UBE that go with it:
'   Class~      stands for an object of another program that has the interface of Class
'   Class*      hands the events of an object of Class on to another program
'   (server)    makes the objects, and has the functions that the DLL exports
' The compiler then reads the program again together with these and with what ComTypes makes of the library.
Option Explicit

Private Const FIRST_METHOD As Long = &H60030000
Private Const FIRST_PROPERTY As Long = &H68030000
Private Const FLAG_HIDDEN As Long = 64               ' of a member
Private Const FLAG_RESTRICTED As Long = 1

Public Problems As String                            ' warnings, one per line
Public LibGuid As String
Public HasMain As Boolean
Public Older As OldLibrary                           ' what it keeps of the component that CompatibleEXE32 names, Nothing: there is none
Public LicenseKey As String                          ' the key of its controls (compiler/DESIGN.md "License keys"), "": they need none
Public Bitmaps As String                             ' "|module|" of each control that has a bitmap for a toolbox, resource 30000 + module

Private c As Compilation
Private mWriter As TypeLibWriter
Private mLooks As Boolean                            ' one of their members has to do with a font or a picture
Private mControls As Boolean                         ' others see the UserControls too
Private mName As String                              ' the library's
Private mFile As String
Private mCount As Long                               ' the classes that others see
Private mClass() As Long                             ' the module,
Private mFace() As Long                              ' the numbers of its types in the library: the interface,
Private mSource() As Long                            ' the interface of its events, -1: none,
Private mCo() As Long                                ' the class
Private mFaceId() As String
Private mSourceId() As String
Private mKeeps As Boolean              ' one of them has Persistable = 1
Private mClassId() As String
Private mEnumType() As Long                          ' per Enum and per Type of the program its number in the library, -1: not in it
Private mTypeType() As Long
Private mSpecial As String                           ' the objects that the library only calls objects: "|class.member.kind.place=type|"
Private mSign As String                              ' what the interface being described looks like: its GUID follows from it
Private mLibGuid() As String                         ' the other libraries it refers to, and their numbers
Private mLibNumber() As Long
Private mLibs As Long
Private mTextName() As String
Private mTextOf() As String
Private mTextClass() As Boolean
Private mTextCount As Long

Private Sub Class_Initialize()
    ReDim mLibGuid(0 To 7): ReDim mLibNumber(0 To 7)
    ReDim mTextName(0 To 15): ReDim mTextOf(0 To 15): ReDim mTextClass(0 To 15)
End Sub

' ---------------------------------------------------------------- the description

' FileName: the name of the DLL that is made.
Public Sub Describe(ByVal Comp As Compilation, ByVal Proj As ProjectFile, ByVal FileName As String)
    Dim i As Long, k As Long, flags As Long, other As Long
    Set c = Comp
    mName = Proj.Name
    mFile = FileName
    LibGuid = NameGuid("library " & LCase$(mName))
    If Not Older Is Nothing Then LibGuid = Older.LibGuid
    Set mWriter = New TypeLibWriter
    mControls = Proj.OffersControls
    mWriter.OfControls = mControls
    If Older Is Nothing Then
        mWriter.Start mName, LibGuid, 1, 0, IIf(Proj.Description = "", mName, Proj.Description), Proj.HelpFile
    Else
        mWriter.Start mName, LibGuid, Older.Major, Older.Minor, IIf(Proj.Description = "", mName, Proj.Description), Proj.HelpFile
    End If
    ReDim mClass(0 To c.ModuleCount): ReDim mFace(0 To c.ModuleCount): ReDim mSource(0 To c.ModuleCount): ReDim mCo(0 To c.ModuleCount)
    ReDim mFaceId(0 To c.ModuleCount): ReDim mSourceId(0 To c.ModuleCount): ReDim mClassId(0 To c.ModuleCount)
    For i = 0 To c.ModuleCount - 1
        If IsSeen(i) Then mClass(mCount) = i: mCount = mCount + 1
    Next
    AddEnums
    AddRecords
    ' the types first: their members refer to each other
    For k = 0 To mCount - 1
        mFaceId(k) = KeptGuid("face _" & ClassName(k), WholeSignature(k, False))
        mFace(k) = mWriter.AddType(TKIND_DISPATCH, "_" & ClassName(k), mFaceId(k), &H10D0)
        mSource(k) = -1
        If DescribedEvents(k) > 0 Then
            mSourceId(k) = KeptGuid("face __" & ClassName(k), WholeSignature(k, True))
            mSource(k) = mWriter.AddType(TKIND_DISPATCH, "__" & ClassName(k), mSourceId(k), &H1090)
        End If
        mClassId(k) = KeptGuid("class " & ClassName(k), "class " & LCase$(mName & "." & ClassName(k)))
        c.Module(mClass(k)).KeptId = mClassId(k)
        If c.Module(mClass(k)).Persists Then mKeeps = True
        flags = 0
        If Not c.Module(mClass(k)).NotCreatable Then flags = 2: If c.Module(mClass(k)).GlobalNames Then flags = 11
        If IsControl(k) Then flags = flags Or &H20: If LicenseKey <> "" Then flags = flags Or 4      ' TYPEFLAG_FCONTROL, TYPEFLAG_FLICENSED
        mCo(k) = mWriter.AddType(TKIND_COCLASS, ClassName(k), mClassId(k), flags, c.Module(mClass(k)).NoteOf("", "vb_description"))
    Next
    AddFields
    For k = 0 To mCount - 1
        AddMembers k
        If mSource(k) >= 0 Then AddEvents k
        mWriter.AddImpl mCo(k), mFace(k), 1
        If mSource(k) >= 0 Then mWriter.AddImpl mCo(k), mSource(k), 3
        ' (what it implements of the component's own classes, as VB6)
        For i = 0 To c.ClassIfaceCount(mClass(k)) - 1
            other = NumberOf(c.ClassIface(mClass(k), i))
            If other >= 0 And other <> k Then mWriter.AddImpl mCo(k), mFace(other), 0
        Next
    Next
    ' the GUIDs that an interface had before it got more members (as VB6 names them)
    For k = 0 To mCount - 1
        AddFormer "_" & ClassName(k), mFace(k)
        If mSource(k) >= 0 Then AddFormer "__" & ClassName(k), mSource(k)
    Next
    For k = 0 To mCount - 1
        If Not OnlyOwn(k) Then WriteStandIn k
        If mSource(k) >= 0 Then WriteSender k
    Next
    WriteServer
End Sub

Private Sub AddFormer(ByVal Face As String, ByVal Meant As Long)
    Dim w() As String, i As Long
    w = Split(FormerOf(Face), ",")
    For i = 0 To UBound(w)
        mWriter.SetAlias mWriter.AddType(TKIND_ALIAS, Mid$(Face, 2) & "___v" & i, w(i), 0), "<own:" & Meant & ">"
    Next
End Sub

Private Function FormerOf(ByVal Face As String) As String
    If Not Older Is Nothing Then FormerOf = Older.FormerOf(Face)
End Function

' The GUID of a type: that of the older component as long as it fits, else one that follows from Text.
Private Function KeptGuid(ByVal Name As String, ByVal Text As String) As String
    If Older Is Nothing Then KeptGuid = NameGuid(Text): Exit Function
    KeptGuid = Older.GuidOf(Name, "")
    If KeptGuid <> "" Then Exit Function
    ' (one that begins with the older interface has its members in another order than one made anew)
    If Left$(Name, 5) = "face " Then
        If Older.BaseOf(Mid$(Name, 6)) <> "" Then Text = Text & vbLf & "after " & Older.BaseOf(Mid$(Name, 6))
        If Older.GuidOf("broken " & Mid$(Name, 6), "") <> "" Then Text = Text & vbLf & "instead of " & Older.GuidOf("broken " & Mid$(Name, 6), "")
    End If
    KeptGuid = NameGuid(Text)
End Function

Public Function ToBytes(ByRef Bytes() As Byte) As Long
    ToBytes = mWriter.ToBytes(Bytes)
    If mWriter.Problem <> "" Then Problems = Problems & "ubec: internal error: the type library: " & mWriter.Problem & vbLf
End Function

' What the marshaller goes by, when that is not the library itself; 0: it is.
Public Function ToWireBytes(ByRef Bytes() As Byte) As Long
    If Not mWriter.HasLists Then Exit Function
    mWriter.ForWire = True
    ToWireBytes = mWriter.ToBytes(Bytes)
    mWriter.ForWire = False
End Function

Public Property Get Count() As Long
    Count = mCount
End Property

' Class number K of those that others see.
Public Function ClassName(ByVal K As Long) As String
    ClassName = c.Module(mClass(K)).ModuleName
End Function

Public Property Get SourceGuid(ByVal K As Long) As String
    SourceGuid = mSourceId(K)
End Property

' Others see class module M.
Private Function IsSeen(ByVal M As Long) As Boolean
    With c.Module(M)
        IsSeen = .IsClass And .Exposed And Not .IsLibrary And (.FormKind = "" Or .FormKind = "Class" Or .FormKind = "UserDocument" Or (mControls And c.IsControlClass(M)))
    End With
End Function

' Of class K only the component's own objects exist here: a UserControl or a UserDocument has no class that stands for another program's.
Private Function OnlyOwn(ByVal K As Long) As Boolean
    OnlyOwn = IsControl(K) Or c.Module(mClass(K)).FormKind = "UserDocument"
End Function

' Others see slot J of class M: of a UserDocument, as of a UserControl, what its module declares.
Private Function Offered(ByVal M As Long, ByVal J As Long) As Boolean
    Dim k As Long
    Offered = c.SlotSeen(M, J, -1)
    If c.Module(M).FormKind <> "UserDocument" Then Exit Function
    If J < c.ClassSlotCount(c.ClassBase(M)) Then Offered = False: Exit Function
    k = c.SlotField(M, J)
    If k >= 0 Then Offered = (c.Module(M).Flags(c.FieldNode(M, k)) And DF_CONTROL) = 0
End Function

' Class K is a UserControl. Others see what its module declares, not what it has from std-lib's nor the controls on it.
Private Function IsControl(ByVal K As Long) As Boolean
    IsControl = c.IsControlClass(mClass(K))
End Function

' What a container is to know of the control K before it makes one (OLEMISC_...; Carriers.bas gives the same when it asks the control).
Private Function MiscOf(ByVal K As Long) As Long
    Dim f As FormFile
    MiscOf = &H20191                                 ' RECOMPOSEONRESIZE, CANTLINKINSIDE, INSIDEOUT, ACTIVATEWHENVISIBLE, SETCLIENTSITEFIRST
    Set f = c.Module(mClass(K)).FormData
    If f.Says("InvisibleAtRuntime", "True") Then MiscOf = MiscOf Or &H400
    If f.Says("DefaultCancel", "True") Then MiscOf = MiscOf Or &H1000
    If f.Says("ForwardFocus", "True") Then MiscOf = MiscOf Or &H2000
    If f.Says("CanGetFocus", "False") Then MiscOf = MiscOf Or &H4000
    If f.Says("Alignable", "True") Then MiscOf = MiscOf Or &H8000&
    If f.Says("ControlContainer", "True") Then MiscOf = MiscOf Or &H10000
End Function

' The number that Attribute VB_UserMemId gives the member or event Name: one of COM's own (BackColor is -501, Click -600), else 0.
Private Function StockId(ByVal Mm As SourceModule, ByVal Name As String) As Long
    Dim s As String
    s = Mm.NoteOf(Name, "vb_usermemid")
    If Left$(s, 1) = "-" And Len(s) < 7 Then StockId = Val(s)
    If StockId = -4 Then StockId = 0                 ' (the enumerator, which ClassEnum gives)
End Function

Private Function NumberOf(ByVal M As Long) As Long
    Dim k As Long
    NumberOf = -1
    For k = 0 To mCount - 1
        If mClass(k) = M Then NumberOf = k: Exit Function
    Next
End Function

Private Sub AddEnums()
    Dim e As Long, t As Long, n As Long, mm As SourceModule, node As Long, v As String, ty As Long
    ReDim mEnumType(0 To c.EnumCount)
    For e = 0 To c.EnumCount - 1
        mEnumType(e) = -1
        If c.EnumPublic(e) And IsSeen(c.EnumModule(e)) Then
            Set mm = c.Module(c.EnumModule(e))
            node = c.EnumNode(e)
            t = mWriter.AddType(TKIND_ENUM, mm.Text(node), KeptGuid("enum " & mm.Text(node), "enum " & LCase$(mName & "." & mm.Text(node))), 0)
            mEnumType(e) = t
            n = mm.A(node)
            Do While n <> 0
                If c.ConstValue(mm, n, v, ty, 0) Then mWriter.AddConst t, mm.Text(n), CLng(v)
                n = mm.NextNode(n)
            Loop
        End If
    Next
End Sub

Private Sub AddRecords()
    Dim u As Long, mm As SourceModule
    ReDim mTypeType(0 To c.UdtCount)
    For u = 0 To c.UdtCount - 1
        mTypeType(u) = -1
        If c.UdtPublic(u) And IsSeen(c.UdtModule(u)) Then
            If IsPlain(u) Then
                Set mm = c.Module(c.UdtModule(u))
                mTypeType(u) = mWriter.AddType(TKIND_RECORD, c.UdtName(u), KeptGuid("type " & c.UdtName(u), "type " & LCase$(mName & "." & c.UdtName(u)) & RecordText(u)), 0)
            Else
                Problems = Problems & c.Module(c.UdtModule(u)).FileName & ": warning: programs that use the component do not see the Type " & c.UdtName(u) & _
                    ": it has members of classes that they do not see, texts of a fixed length, or arrays of Types without fixed bounds" & vbLf
            End If
        End If
    Next
End Sub

Private Sub AddFields()
    Dim u As Long, k As Long, mm As SourceModule, n As Long, desc As String, dims As String, b As Long, lo As String, hi As String, el As Long
    For u = 0 To c.UdtCount - 1
        If mTypeType(u) >= 0 Then
            Set mm = c.Module(c.UdtModule(u))
            For k = 0 To c.UdtMemberCount(u) - 1
                n = c.UdtMemberNode(u, k)
                el = mm.TypeId(n)
                If c.IsArrayType(el) And mm.B(n) <> 0 Then
                    dims = ""
                    b = mm.B(n)
                    Do While b <> 0
                        BoundsOf mm, b, lo, hi
                        dims = dims & "," & CStr(CLng(hi) - CLng(lo) + 1) & ":" & lo
                        b = mm.NextNode(b)
                    Loop
                    el = c.ElemType(el)
                    desc = "CA(" & ValueDesc(el, mm, 0) & dims & ")"
                Else
                    desc = ValueDesc(el, mm, n)
                End If
                mWriter.AddField mTypeType(u), mm.Text(n), desc
            Next
        End If
    Next
End Sub

' The bounds of one dimension, node B of a declaration in Mm.
Private Sub BoundsOf(ByVal Mm As SourceModule, ByVal B As Long, ByRef Lo As String, ByRef Hi As String)
    Dim ty As Long
    Lo = CStr(Mm.OptionBase)
    If Mm.A(B) <> 0 Then If c.ConstValue(Mm, Mm.A(B), Lo, ty, 0) Then If c.ConstConvert(Lo, ty, TY_LONG) Then ty = TY_LONG
    Hi = "0"
    If c.ConstValue(Mm, Mm.B(B), Hi, ty, 0) Then If c.ConstConvert(Hi, ty, TY_LONG) Then ty = TY_LONG
End Sub

' Type U holds only what others can hold too.
Private Function IsPlain(ByVal U As Long) As Boolean
    Dim k As Long, mm As SourceModule, n As Long, ty As Long
    Set mm = c.Module(c.UdtModule(U))
    For k = 0 To c.UdtMemberCount(U) - 1
        n = c.UdtMemberNode(U, k)
        ty = mm.TypeId(n)
        If c.IsArrayType(ty) Then
            ty = c.ElemType(ty)
            If mm.B(n) = 0 Then If c.IsUdtType(ty) Then Exit Function
        End If
        If c.IsUdtType(ty) Then
            If Not c.UdtPublic(ty - TY_UDT) Or Not IsSeen(c.UdtModule(ty - TY_UDT)) Then Exit Function
            If Not IsPlain(ty - TY_UDT) Then Exit Function
        ElseIf c.IsClassType(ty) Then
            If ty - TY_CLASS <> c.ObjectClass Then
                If NumberOf(ty - TY_CLASS) < 0 Then
                    If Not c.IsComClass(ty - TY_CLASS) Then Exit Function
                    If OtherDesc(c.Module(ty - TY_CLASS)) = "9" Then Exit Function
                End If
            End If
        Else
            Select Case ty
            Case TY_BOOLEAN, TY_BYTE, TY_INTEGER, TY_LONG, TY_LONGLONG, TY_SINGLE, TY_DOUBLE, TY_DATE, TY_CURRENCY, TY_STRING, TY_VARIANT, TY_DECIMAL
            Case Else: Exit Function
            End Select
        End If
    Next
    IsPlain = c.UdtMemberCount(U) > 0
End Function

Private Function RecordText(ByVal U As Long) As String
    Dim k As Long, mm As SourceModule
    Set mm = c.Module(c.UdtModule(U))
    For k = 0 To c.UdtMemberCount(U) - 1
        RecordText = RecordText & " " & c.UdtMemberOffset(U, k) & ":" & Word(mm.TypeId(c.UdtMemberNode(U, k)))
    Next
    RecordText = RecordText & " " & c.UdtSize(U)
End Function

' ---------------------------------------------------------------- values

' The library's description of a value of type Ty; Node (0: none) has its name when it is an Enum. "": it has none.
Private Function ValueDesc(ByVal Ty As Long, ByVal Mm As SourceModule, ByVal Node As Long) As String
    Dim e As Long, amb As Boolean, k As Long
    If c.IsArrayType(Ty) Then
        Ty = c.ElemType(Ty)
        ' (of objects: As Object, the component's own classes that others see, those of other type libraries)
        If c.IsClassType(Ty) Then If Ty - TY_CLASS <> c.ObjectClass Then If NumberOf(Ty - TY_CLASS) < 0 And Not c.IsComClass(Ty - TY_CLASS) Then Exit Function
        If c.IsUdtType(Ty) Then Exit Function
        ValueDesc = ValueDesc(Ty, Mm, 0)
        If ValueDesc <> "" Then ValueDesc = "SA(" & ValueDesc & ")"
        Exit Function
    End If
    If c.IsUdtType(Ty) Then
        If mTypeType(Ty - TY_UDT) >= 0 Then ValueDesc = "<own:" & mTypeType(Ty - TY_UDT) & ">"
        Exit Function
    End If
    If c.IsFixStr(Ty) Then Exit Function
    If c.IsClassType(Ty) Then
        ValueDesc = "9"
        k = NumberOf(Ty - TY_CLASS)
        If k >= 0 Then ValueDesc = "*<own:" & mFace(k) & ">"
        If c.Module(Ty - TY_CLASS).IsLibrary Then
            ' (IFontDisp and IPictureDisp of stdole: FarLooks gives them)
            If c.Module(Ty - TY_CLASS).ModuleName = "StdFont" Then ValueDesc = "*<0:BEF6E003-A874-101A-8BBA-00AA00300CAB>": mLooks = True
            If c.Module(Ty - TY_CLASS).ModuleName = "StdPicture" Then ValueDesc = "*<0:7BF80981-BF32-101A-8BBB-00AA00300CAB>": mLooks = True
        End If
        If c.IsComClass(Ty - TY_CLASS) Then ValueDesc = OtherDesc(c.Module(Ty - TY_CLASS))
        Exit Function
    End If
    Select Case Ty
    Case TY_BOOLEAN: ValueDesc = "11"
    Case TY_BYTE: ValueDesc = "17"
    Case TY_INTEGER: ValueDesc = "2"
    Case TY_LONG
        ValueDesc = "3"
        If Node <> 0 Then
            If Mm.TypeText(Node) <> "" Then
                e = c.FindEnum(Mm.TypeText(Node), c.IndexOfModule(Mm), amb)
                If e >= 0 Then If mEnumType(e) >= 0 Then ValueDesc = "<own:" & mEnumType(e) & ">"
                ' (OLE_COLOR of stdole: designers know by it that the property is a color)
                If e < 0 And LCase$(Mm.TypeText(Node)) = "ole_color" Then ValueDesc = "<0:66504301-BE0F-101A-8BBB-00AA00300CAB:6:4:4>"
            End If
        End If
    Case TY_LONGLONG: ValueDesc = "20"
    Case TY_SINGLE: ValueDesc = "4"
    Case TY_DOUBLE: ValueDesc = "5"
    Case TY_CURRENCY: ValueDesc = "6"
    Case TY_DATE: ValueDesc = "7"
    Case TY_STRING: ValueDesc = "8"
    Case TY_VARIANT: ValueDesc = "12"
    Case TY_DECIMAL: ValueDesc = "14"
    End Select
End Function

' A class of another library.
Private Function OtherDesc(ByVal Other As SourceModule) As String
    Dim i As Long
    OtherDesc = "9"
    If Other.ComIid = "" Or Other.ComLibId = "" Then Exit Function
    For i = 0 To mLibs - 1
        If mLibGuid(i) = Other.ComLibId Then Exit For
    Next
    If i = mLibs Then
        If mLibs > UBound(mLibGuid) Then ReDim Preserve mLibGuid(0 To mLibs * 2): ReDim Preserve mLibNumber(0 To mLibs * 2)
        mLibGuid(i) = Other.ComLibId
        mLibNumber(i) = mWriter.ImportLib(Other.ComLibId, Other.ComVersion \ 65536, Other.ComVersion And &HFFFF&, 0, Other.ComFile)
        mLibs = mLibs + 1
    End If
    OtherDesc = "*<" & mLibNumber(i) & ":" & Other.ComIid & ">"
End Function

' The same type as UBE writes it in the modules made here, without the () of an array.
Private Function Word(ByVal Ty As Long) As String
    Dim mm As SourceModule
    If c.IsArrayType(Ty) Then Ty = c.ElemType(Ty)
    If c.IsUdtType(Ty) Then
        Set mm = c.Module(c.UdtModule(Ty - TY_UDT))
        Word = c.UdtName(Ty - TY_UDT)
        If mm.IsLibrary Then Word = "[" & Word & "]" Else Word = Own(Word)
        If mm.ComKind <> 0 Then Word = "[" & COM_MARK & mm.ComLib & COM_MARK & c.UdtName(Ty - TY_UDT) & "]"
        Exit Function
    End If
    If c.IsClassType(Ty) Then
        Set mm = c.Module(Ty - TY_CLASS)
        If Ty - TY_CLASS = c.ObjectClass Then
            Word = "Object"
        ElseIf mm.IsLibrary Then
            Word = "[" & mm.ModuleName & "]"         ' (of a type library: the marked name)
        Else
            Word = Own(mm.ModuleName)
        End If
        Exit Function
    End If
    Select Case Ty
    Case TY_BOOLEAN: Word = "Boolean"
    Case TY_BYTE: Word = "Byte"
    Case TY_INTEGER: Word = "Integer"
    Case TY_LONG: Word = "Long"
    Case TY_LONGLONG: Word = "LongLong"
    Case TY_SINGLE: Word = "Single"
    Case TY_DOUBLE: Word = "Double"
    Case TY_CURRENCY: Word = "Currency"
    Case TY_DATE: Word = "Date"
    Case TY_STRING: Word = "String"
    Case TY_DECIMAL: Word = "Decimal"
    Case TY_LONG128: Word = "Long128"
    Case Else: Word = "Variant"
    End Select
End Function

' The program's own Name, and Name of the modules made for the library, whatever others there are.
Private Function Own(ByVal Name As String) As String
    Own = "[" & COM_MARK & OWN_LIB & COM_MARK & Name & "]"
End Function

Private Function Made(ByVal Name As String) As String
    Made = "[" & COM_MARK & MADE_LIB & COM_MARK & Name & "]"
End Function

' ---------------------------------------------------------------- members

Private Function InvokeOf(ByVal Kind As Long) As Long
    Select Case Kind
    Case PK_GET: InvokeOf = 2
    Case PK_LET: InvokeOf = 4
    Case PK_SET: InvokeOf = 8
    Case Else: InvokeOf = 1
    End Select
End Function

' What the member behind slot J of class K cannot tell others, or "".
Private Function Hinders(ByVal K As Long, ByVal J As Long) As String
    Dim p As Long, mm As SourceModule, n As Long, M As Long
    M = mClass(K)
    If c.SlotProc(M, J) < 0 Then
        Set mm = c.Module(M)
        n = c.FieldNode(M, c.SlotField(M, J))
        If c.IsArrayType(mm.TypeId(n)) Or ValueDesc(mm.TypeId(n), mm, n) = "" Then Hinders = "its type"
        Exit Function
    End If
    Set mm = c.Module(c.ProcModule(c.SlotProc(M, J)))
    n = c.ProcNode(c.SlotProc(M, J))
    Hinders = BadParam(mm, mm.A(n))
    If Hinders <> "" Then Exit Function
    If (mm.Flags(n) And PF_FUNCTION) <> 0 Then If ValueDesc(mm.TypeId(n), mm, n) = "" Then Hinders = "the type of its result"
End Function

Private Function BadParam(ByVal Mm As SourceModule, ByVal P As Long) As String
    Do While P <> 0
        If ValueDesc(Mm.TypeId(P), Mm, P) = "" Then BadParam = "the type of its parameter " & Mm.Text(P): Exit Function
        P = Mm.NextNode(P)
    Loop
End Function

' The signature together with those of the component's classes and Types that the members hand over, and that these hand over: a caller uses
' an object that it gets by the table it was compiled for.
Private Function WholeSignature(ByVal K As Long, ByVal Events As Boolean) As String
    Dim i As Long, again As Boolean, seen() As Boolean, known() As Boolean
    WholeSignature = Signature(K, Events)
    ReDim seen(0 To mCount): ReDim known(0 To c.UdtCount)
    If Not Events Then seen(K) = True
    Do
        again = False
        For i = 0 To mCount - 1
            If Not seen(i) Then
                If InStr(WholeSignature, LCase$(Own(ClassName(i)))) > 0 Then WholeSignature = WholeSignature & vbLf & Signature(i, False): seen(i) = True: again = True
            End If
        Next
        For i = 0 To c.UdtCount - 1
            If mTypeType(i) >= 0 And Not known(i) Then
                If InStr(WholeSignature, LCase$(Own(c.UdtName(i)))) > 0 Then WholeSignature = WholeSignature & vbLf & LCase$(RecordText(i)): known(i) = True: again = True
            End If
        Next
    Loop While again
End Function

' The text that the GUID of the interface (Events: that of the events) of class K follows from: another one whenever a caller would have to
' be compiled again.
Private Function Signature(ByVal K As Long, ByVal Events As Boolean) As String
    Dim j As Long, M As Long, mm As SourceModule, n As Long
    M = mClass(K)
    Signature = IIf(Events, "events ", "interface ") & LCase$(mName & "." & ClassName(K))
    If Events Then
        For j = 0 To c.EventCount(M) - 1
            If OwnEvent(M, j) Then
                Set mm = EventMod(M, j)
                Signature = Signature & vbLf & LCase$(mm.Text(c.EventNode(M, j))) & ParamText(mm, mm.A(c.EventNode(M, j)))
                If StockId(mm, mm.Text(c.EventNode(M, j))) <> 0 Then Signature = Signature & " " & StockId(mm, mm.Text(c.EventNode(M, j)))
            End If
        Next
        Exit Function
    End If
    For j = 0 To c.ClassSlotCount(M) - 1
        If Offered(M, j) Then Signature = Signature & vbLf & LCase$(c.SlotName(M, j)) & " " & c.SlotKind(M, j)
        If Not Offered(M, j) Then
        ElseIf c.SlotProc(M, j) >= 0 Then
            Set mm = c.Module(c.ProcModule(c.SlotProc(M, j)))
            n = c.ProcNode(c.SlotProc(M, j))
            Signature = Signature & ParamText(mm, mm.A(n))
            If (mm.Flags(n) And PF_FUNCTION) <> 0 Then Signature = Signature & " " & LCase$(Word(mm.TypeId(n))) & IIf(c.IsArrayType(mm.TypeId(n)), "()", "")
        Else
            Set mm = c.Module(M)
            Signature = Signature & " " & LCase$(Word(mm.TypeId(c.FieldNode(M, c.SlotField(M, j)))))
        End If
        If StockId(c.Module(M), c.SlotName(M, j)) <> 0 And Offered(M, j) Then Signature = Signature & " " & StockId(c.Module(M), c.SlotName(M, j))
    Next
    Signature = Signature & vbLf & LCase$(c.ClassDefault(M))
End Function

Private Function ParamText(ByVal Mm As SourceModule, ByVal P As Long) As String
    Dim v As String, ty As Long
    ParamText = "("
    Do While P <> 0
        ParamText = ParamText & Mm.Flags(P) & Mm.Text3(P) & " " & LCase$(Word(Mm.TypeId(P))) & IIf(c.IsArrayType(Mm.TypeId(P)), "()", "")
        If Mm.Text3(P) = "optional" And Mm.A(P) <> 0 Then If c.ConstValue(Mm, Mm.A(P), v, ty, 0) Then ParamText = ParamText & "=" & v
        ParamText = ParamText & ","
        P = Mm.NextNode(P)
    Loop
    ParamText = ParamText & ")"
End Function

' The slots of class K in the order that its interface gets: those of the older component as they were there, then the others. Ids: the numbers
' that they had. Methods and Properties: how many numbers of each kind are taken.
Private Sub OrderMembers(ByVal K As Long, ByRef Order() As Long, ByRef Ids() As Long, ByRef Methods As Long, ByRef Properties As Long)
    Dim M As Long, n As Long, j As Long, i As Long, at As Long, id As Long, place() As Long
    M = mClass(K)
    n = c.ClassSlotCount(M)
    ReDim Order(0 To n): ReDim Ids(0 To n): ReDim place(0 To n)
    For j = 0 To n - 1
        place(j) = &H7FFFFFFF
        If Not Older Is Nothing Then
            If Older.FindMember("_" & ClassName(K), c.SlotName(M, j), InvokeOf(c.SlotKind(M, j)), id, at) Then
                place(j) = at
                If id > 0 Then Ids(j) = id
                If id >= FIRST_METHOD And id < FIRST_METHOD + 65536 And id - FIRST_METHOD >= Methods Then Methods = id - FIRST_METHOD + 1
                If id >= FIRST_PROPERTY And id < FIRST_PROPERTY + 65536 And id - FIRST_PROPERTY >= Properties Then Properties = id - FIRST_PROPERTY + 1
            End If
        End If
        i = j
        Do While i > 0
            If place(Order(i - 1)) <= place(j) Then Exit Do
            Order(i) = Order(i - 1)
            i = i - 1
        Loop
        Order(i) = j
    Next
End Sub

Private Sub AddMembers(ByVal K As Long)
    Dim M As Long, j As Long, i As Long, id As Long, methods As Long, properties As Long, mm As SourceModule, n As Long, f As Long, why As String, nm As String
    Dim ids() As Long, inv As Long, flags As Long, ty As Long, order() As Long, turn As Long
    M = mClass(K)
    OrderMembers K, order, ids, methods, properties
    For turn = 0 To c.ClassSlotCount(M) - 1
        j = order(turn)
        If Not c.SlotFriend(M, j) And Offered(M, j) Then
            nm = c.SlotName(M, j)
            why = Hinders(K, j)
            If why <> "" Then
                Problems = Problems & c.Module(M).FileName & ": warning: programs that use the component do not see " & ClassName(K) & "." & nm & _
                    ": COM has no form for " & why & vbLf
            Else
                ' (the functions of one property share a number)
                id = ids(j)
                For i = 0 To c.ClassSlotCount(M) - 1
                    If id <> 0 Then Exit For
                    If ids(i) <> 0 Then If LCase$(c.SlotName(M, i)) = LCase$(nm) Then id = ids(i)
                Next
                If id = 0 Then
                    If c.SlotKind(M, j) = PK_PLAIN Then
                        id = FIRST_METHOD + methods: methods = methods + 1
                    Else
                        id = FIRST_PROPERTY + properties: properties = properties + 1
                    End If
                End If
                ids(j) = id
                If StockId(c.Module(M), nm) <> 0 Then id = StockId(c.Module(M), nm)
                If LCase$(nm) = LCase$(c.ClassDefault(M)) Then id = 0
                flags = 0
                If LCase$(nm) = LCase$(c.ClassEnum(M)) Then id = -4: flags = FLAG_HIDDEN Or FLAG_RESTRICTED
                inv = InvokeOf(c.SlotKind(M, j))
                flags = flags Or NoteFlags(c.Module(M), nm)
                f = mWriter.AddMember(mFace(K), nm, id, inv, flags, CStr(VT_HRESULT), c.Module(M).NoteOf(nm, "vb_description"), Val(c.Module(M).NoteOf(nm, "vb_helpid")))
                If c.SlotProc(M, j) >= 0 Then
                    Set mm = c.Module(c.ProcModule(c.SlotProc(M, j)))
                    n = c.ProcNode(c.SlotProc(M, j))
                    AddParams f, mm, mm.A(n), "_" & ClassName(K) & "." & nm & "." & inv, inv >= 4
                    If (mm.Flags(n) And PF_FUNCTION) <> 0 Then ty = mm.TypeId(n) Else ty = TY_NONE
                Else
                    Set mm = c.Module(M)
                    n = c.FieldNode(M, c.SlotField(M, j))
                    ty = mm.TypeId(n)
                    If inv <> 2 Then
                        mWriter.AddParam f, "", ValueDesc(ty, mm, n), 1
                        NoteSpecial ty, "_" & ClassName(K) & "." & nm & "." & inv & ".0"
                        ty = TY_NONE
                    End If
                End If
                If ty <> TY_NONE Then
                    mWriter.AddParam f, "", "*" & ValueDesc(ty, mm, n), 10
                    NoteSpecial ty, "_" & ClassName(K) & "." & nm & "." & inv & ".r"
                End If
            End If
        End If
    Next
End Sub

' The parameters from node P on, for function F of the library. HasValue: the last one is the value of a Property Let or Set.
Private Sub AddParams(ByVal F As Long, ByVal Mm As SourceModule, ByVal P As Long, ByVal Place As String, ByVal HasValue As Boolean)
    Dim flags As Long, desc As String, v As TlbValue, none As TlbValue, k As Long, nm As String
    Do While P <> 0
        v = none
        desc = ValueDesc(Mm.TypeId(P), Mm, P)
        flags = 1
        If (Mm.Flags(P) And PM_BYVAL) = 0 Then desc = "*" & desc: flags = 3
        If Mm.Text3(P) = "optional" Then
            flags = flags Or 16
            DefaultOf Mm, P, v
        End If
        nm = Mm.Text(P)
        If HasValue And Mm.NextNode(P) = 0 Then nm = ""
        mWriter.AddParamValue F, nm, desc, flags, v
        If (Mm.Flags(P) And PM_PARAMARRAY) <> 0 Then mWriter.SetParamArray F
        NoteSpecial Mm.TypeId(P), Place & "." & k
        k = k + 1
        P = Mm.NextNode(P)
    Loop
End Sub

' An object of a class that the library only calls an object: ComTypes asks for its class (SpecialType).
Private Sub NoteSpecial(ByVal Ty As Long, ByVal Place As String)
    If Not c.IsClassType(Ty) Then Exit Sub
    If Ty - TY_CLASS = c.ObjectClass Or c.IsComClass(Ty - TY_CLASS) Then Exit Sub
    If NumberOf(Ty - TY_CLASS) >= 0 Then Exit Sub
    mSpecial = mSpecial & "|" & LCase$(Place) & "=" & Word(Ty) & "|"
End Sub

' The class of the object at Place ("_class.member.invoke.parameter", "r" for the result) as UBE writes it, or "".
Public Function SpecialType(ByVal Place As String) As String
    Dim p As Long
    Place = "|" & LCase$(Place) & "="
    p = InStr(mSpecial, Place)
    If p = 0 Then Exit Function
    p = p + Len(Place)
    SpecialType = Mid$(mSpecial, p, InStr(p, mSpecial, "|") - p)
End Function

' The default value of the Optional parameter P: a type other than Variant without one has its empty value.
Private Sub DefaultOf(ByVal Mm As SourceModule, ByVal P As Long, ByRef V As TlbValue)
    Dim s As String, ty As Long, want As Long
    want = Mm.TypeId(P)
    If c.IsClassType(want) Or c.IsUdtType(want) Or want = TY_DECIMAL Then Exit Sub
    If Mm.A(P) = 0 Then
        If want = TY_VARIANT Then Exit Sub
        ty = want
        If ty <> TY_STRING Then s = "0"
        If ty = TY_SINGLE Or ty = TY_DOUBLE Or ty = TY_DATE Then s = "0000000000000000"
    Else
        If Not c.ConstValue(Mm, Mm.A(P), s, ty, 0) Then Exit Sub
        If want <> TY_VARIANT Then If Not c.ConstConvert(s, ty, want) Then Exit Sub Else ty = want
    End If
    V.Vt = c.VariantWord(ty)
    Select Case ty
    Case TY_STRING
        V.Text = s
        If Not mWriter.Fits(s) Then Problems = Problems & Mm.FileName & "(" & Mm.NodeLine(P) & "): warning: programs that use the component get ? for characters of the default value of " & _
            Mm.Text(P) & ": a type library holds only those of code page 1252" & vbLf
    Case TY_SINGLE
        V.Low = SingleBits(s)
    Case TY_DOUBLE, TY_DATE
        V.Low = HexLong(Right$(s, 8)): V.High = HexLong(Left$(s, 8))
    Case TY_CURRENCY, TY_LONGLONG
        SplitWhole s, V.Low, V.High
    Case TY_BOOLEAN, TY_BYTE, TY_INTEGER, TY_LONG: V.Low = CLng(s)
    Case Else: V.Vt = 0
    End Select
End Sub

' The bits of a Single whose value has the bits S (16 digits) as a Double.
Private Function SingleBits(ByVal S As String) As Long
    Dim high As Long, e As Long, m As Long
    high = HexLong(Left$(S, 8))
    e = (high \ &H100000) And &H7FF&
    If high < 0 Then e = ((high And &H7FFFFFFF) \ &H100000) And &H7FF&
    m = (high And &HFFFFF) * 8 + Val("&H" & Mid$(S, 9, 1)) \ 2
    If e > 896 Then SingleBits = (e - 896) * &H800000 Or m
    If high < 0 Then SingleBits = SingleBits Or &H80000000
End Function

' The Long with the 8 hexadecimal digits S.
Private Function HexLong(ByVal S As String) As Long
    HexLong = Joined(Val("&H" & Left$(S, 4) & "&"), Val("&H" & Right$(S, 4) & "&"))
End Function

' The whole number S as two Longs.
Private Sub SplitWhole(ByVal S As String, ByRef Low As Long, ByRef High As Long)
    Dim i As Long, k As Long, part(0 To 3) As Long, carry As Long, minus As Boolean
    If Left$(S, 1) = "-" Then minus = True: S = Mid$(S, 2)
    For i = 1 To Len(S)
        carry = Val(Mid$(S, i, 1))
        For k = 0 To 3
            carry = part(k) * 10 + carry
            part(k) = carry And &HFFFF&
            carry = carry \ 65536
        Next
    Next
    If minus Then
        carry = 1
        For k = 0 To 3
            carry = (part(k) Xor &HFFFF&) + carry
            part(k) = carry And &HFFFF&
            carry = carry \ 65536
        Next
    End If
    Low = Joined(part(1), part(0))
    High = Joined(part(3), part(2))
End Sub

Private Function Joined(ByVal Upper As Long, ByVal Lower As Long) As Long
    Joined = (Upper And &H7FFF&) * 65536 Or Lower
    If (Upper And &H8000&) <> 0 Then Joined = Joined Or &H80000000
End Function

' ---------------------------------------------------------------- events

' Event E of class M is its own: a UserControl has those of std-lib's class too.
Private Function OwnEvent(ByVal M As Long, ByVal E As Long) As Boolean
    OwnEvent = Not c.Module(c.EventModule(M, E)).IsLibrary
    If c.IsControlClass(M) Or c.Module(M).FormKind = "UserDocument" Then OwnEvent = c.EventIsOwn(M, E)
End Function

Private Function EventFits(ByVal M As Long, ByVal E As Long) As Boolean
    If Not OwnEvent(M, E) Then Exit Function
    EventFits = (BadParam(EventMod(M, E), EventMod(M, E).A(c.EventNode(M, E))) = "")
End Function

' The module that declares event E of class M: its own, or that of a class it extends.
Private Function EventMod(ByVal M As Long, ByVal E As Long) As SourceModule
    Set EventMod = c.Module(c.EventModule(M, E))
End Function

Private Function DescribedEvents(ByVal K As Long) As Long
    Dim e As Long
    For e = 0 To c.EventCount(mClass(K)) - 1
        If EventFits(mClass(K), e) Then DescribedEvents = DescribedEvents + 1
    Next
End Function

' The numbers of the events of class K: COM's own, those of the older component, or the next ones from 1 on.
Private Sub EventIds(ByVal K As Long, ByRef Ids() As Long)
    Dim M As Long, e As Long, id As Long, at As Long, count As Long, mm As SourceModule
    M = mClass(K)
    ReDim Ids(0 To c.EventCount(M))
    If Not Older Is Nothing Then
        For e = 0 To c.EventCount(M) - 1
            Set mm = EventMod(M, e)
            If Older.FindMember("__" & ClassName(K), mm.Text(c.EventNode(M, e)), 1, id, at) Then
                Ids(e) = id
                If id > count And id < 65536 Then count = id
            End If
        Next
    End If
    For e = 0 To c.EventCount(M) - 1
        If OwnEvent(M, e) Then
            Set mm = EventMod(M, e)
            If Ids(e) = 0 Then count = count + 1: Ids(e) = count
            If StockId(mm, mm.Text(c.EventNode(M, e))) <> 0 Then Ids(e) = StockId(mm, mm.Text(c.EventNode(M, e)))
        End If
    Next
End Sub

' The events of a control with their parameters, "1,Click/2,Changed,OldValue,NewValue": on Linux there is nothing that reads a type library for a form
' that wants to know (ObjectEvent).
Private Function EventNames(ByVal K As Long) As String
    Dim e As Long, mm As SourceModule, node As Long, ids() As Long, p As Long
    If Not c.TargetLinux Or Not IsControl(K) Then Exit Function
    EventIds K, ids
    For e = 0 To c.EventCount(mClass(K)) - 1
        node = c.EventNode(mClass(K), e)
        If EventFits(mClass(K), e) Then
            Set mm = EventMod(mClass(K), e)
            EventNames = EventNames & IIf(EventNames = "", "", "/") & ids(e) & "," & mm.Text(node)
            p = mm.A(node)
            Do While p <> 0
                EventNames = EventNames & "," & mm.Text(p)
                p = mm.NextNode(p)
            Loop
        End If
    Next
End Function

' The flags that the attribute VB_MemberFlags of Member gives (hexadecimal: 40 is hidden).
Private Function NoteFlags(ByVal Mm As SourceModule, ByVal Member As String) As Long
    Dim s As String
    s = Mm.NoteOf(Member, "vb_memberflags")
    If s <> "" And Len(s) < 5 Then NoteFlags = Val("&H" & s & "&") And &H1FFF&
End Function

Private Sub AddEvents(ByVal K As Long)
    Dim e As Long, f As Long, mm As SourceModule, node As Long, ids() As Long
    EventIds K, ids
    For e = 0 To c.EventCount(mClass(K)) - 1
        node = c.EventNode(mClass(K), e)
        Set mm = EventMod(mClass(K), e)
        If EventFits(mClass(K), e) Then
            f = mWriter.AddMember(mSource(K), mm.Text(node), ids(e), 1, NoteFlags(mm, mm.Text(node)), CStr(VT_VOID), mm.NoteOf(mm.Text(node), "vb_description"), _
                Val(mm.NoteOf(mm.Text(node), "vb_helpid")))
            AddParams f, mm, mm.A(node), "__" & ClassName(K) & "." & mm.Text(node) & ".1", False
        ElseIf OwnEvent(mClass(K), e) Then
            Problems = Problems & mm.FileName & "(" & mm.NodeLine(node) & "): warning: programs that use the component do not get the event " & mm.Text(node) & _
                ": COM has no form for " & BadParam(mm, mm.A(node)) & vbLf
        End If
    Next
End Sub

' ---------------------------------------------------------------- the modules

Private Sub AddText(ByVal Name As String, ByVal Text As String, ByVal IsClass As Boolean)
    If mTextCount > UBound(mTextName) Then
        ReDim Preserve mTextName(0 To mTextCount * 2): ReDim Preserve mTextOf(0 To mTextCount * 2): ReDim Preserve mTextClass(0 To mTextCount * 2)
    End If
    mTextName(mTextCount) = Name
    mTextOf(mTextCount) = Text
    mTextClass(mTextCount) = IsClass
    mTextCount = mTextCount + 1
End Sub

Public Property Get TextCount() As Long
    TextCount = mTextCount
End Property

Public Property Get TextName(ByVal i As Long) As String
    TextName = mTextName(i)
End Property

Public Property Get TextOf(ByVal i As Long) As String
    TextOf = mTextOf(i)
End Property

Public Property Get TextClass(ByVal i As Long) As Boolean
    TextClass = mTextClass(i)
End Property

' "ByVal [@a1] As Long, ..." for the parameters from node P on, and the same as arguments.
Private Function Params(ByVal Mm As SourceModule, ByVal P As Long, ByRef Args As String, ByRef Last As String) As String
    Dim k As Long, one As String, list As String
    Args = ""
    Last = ""
    Do While P <> 0
        k = k + 1
        one = "[@a" & k & "]"
        If (Mm.Flags(P) And PM_PARAMARRAY) <> 0 Then one = "[@rest" & k & "]"
        If Last <> "" Then Args = Args & IIf(Args = "", "", ", ") & Last
        Last = one
        one = one & IIf(c.IsArrayType(Mm.TypeId(P)), "()", "") & " As " & Word(Mm.TypeId(P))
        If (Mm.Flags(P) And PM_PARAMARRAY) <> 0 Then
            one = "ParamArray " & one
        Else
            one = IIf((Mm.Flags(P) And PM_BYVAL) <> 0, "ByVal ", "ByRef ") & one
            If Mm.Text3(P) = "optional" Then one = "Optional " & one
        End If
        list = list & IIf(list = "", "", ", ") & one
        P = Mm.NextNode(P)
    Loop
    Params = list
End Function

' Class~: a program's class that implements Class by handing every call to the object [@p].
Private Sub WriteStandIn(ByVal K As Long)
    Dim t As String, M As Long, j As Long, mm As SourceModule, n As Long, args As String, last As String, list As String, head As String, body As String
    Dim nm As String, target As String, kind As Long, gives As Boolean, ty As Long, word_ As String
    M = mClass(K)
    t = "Implements " & Own(ClassName(K)) & vbLf & "Private [@p] As " & Made(ClassName(K)) & vbLf & _
        "Friend Sub [@start](ByVal [@o] As LongPtr)" & vbLf & "Dim [@x] As Object" & vbLf & "ComObject VarPtr([@x]), [@o]" & vbLf & "Set [@p] = [@x]" & vbLf & "End Sub" & vbLf & _
        "Friend Function [@held]() As " & Made(ClassName(K)) & vbLf & "Set [@held] = [@p]" & vbLf & "End Function" & vbLf
    For j = 0 To c.ClassSlotCount(M) - 1
        If Not c.SlotFriend(M, j) And j >= c.BehaviorSlots(M) Then
            kind = c.SlotKind(M, j)
            nm = "[" & ClassName(K) & "_" & c.SlotName(M, j) & "]"
            gives = (kind = PK_GET)
            If c.SlotProc(M, j) >= 0 Then
                Set mm = c.Module(c.ProcModule(c.SlotProc(M, j)))
                n = c.ProcNode(c.SlotProc(M, j))
                list = Params(mm, mm.A(n), args, last)
                If (mm.Flags(n) And PF_FUNCTION) <> 0 Then gives = True: ty = mm.TypeId(n)
                If kind = PK_PLAIN Or kind = PK_GET Then args = args & IIf(args = "" Or last = "", "", ", ") & last
            Else
                Set mm = c.Module(M)
                ty = mm.TypeId(c.FieldNode(M, c.SlotField(M, j)))
                args = "": last = "[@v]": list = ""
                If Not gives Then list = "ByVal [@v] As " & Word(ty)
            End If
            word_ = "Sub"
            If gives Then word_ = "Function"
            If kind = PK_GET Then word_ = "Property Get"
            If kind = PK_LET Then word_ = "Property Let"
            If kind = PK_SET Then word_ = "Property Set"
            head = "Private " & word_ & " " & nm & "(" & list & ")"
            If gives Then head = head & " As " & Word(ty) & IIf(c.IsArrayType(ty), "()", "")
            If InStr(word_, " ") > 0 Then word_ = "Property"
            target = "[@p].[" & c.SlotName(M, j) & "]" & IIf(args = "", "", "(" & args & ")")
            If Hinders(K, j) <> "" Then
                body = "RaiseNumber 438"
            ElseIf kind = PK_LET Then
                body = target & " = " & last
            ElseIf kind = PK_SET Then
                body = "Set " & target & " = " & last
            ElseIf gives Then
                body = nm & " = " & target
                If c.IsClassType(ty) Then body = "Set " & body
                If ty = TY_VARIANT Then body = "ComPut " & nm & ", " & target
            Else
                body = IIf(args = "", "", "Call ") & target
            End If
            t = t & head & vbLf & body & vbLf & "End " & word_ & vbLf
        End If
    Next
    AddText ClassName(K) & "~", t, True
End Sub

' Class*: has handlers for the events of an object of Class, which call the other program's object. It does not keep the source.
Private Sub WriteSender(ByVal K As Long)
    Dim t As String, e As Long, mm As SourceModule, node As Long, args As String, last As String, list As String, target As String
    t = "Private WithEvents [@s] As " & Own(ClassName(K)) & vbLf & "Private [@p] As " & Made("__" & ClassName(K)) & vbLf & _
        "Friend Sub [@start](ByVal [@source] As LongPtr, ByVal [@sink] As LongPtr)" & vbLf & "Dim [@x] As Object" & vbLf & "ComObject VarPtr([@p]), [@sink]" & vbLf & _
        "ComObject VarPtr([@x]), [@source]" & vbLf & "Set [@s] = [@x]" & vbLf & "ObjRelease [@source]" & vbLf & "End Sub" & vbLf & _
        "Friend Sub [@stop](ByVal [@alive] As Long)" & vbLf & "If [@alive] = 0 Then MemLongLong(VarPtr([@s])) = 0: Exit Sub" & vbLf & _
        "ObjAddRef ObjPtr([@s])" & vbLf & "Set [@s] = Nothing" & vbLf & "End Sub" & vbLf
    For e = 0 To c.EventCount(mClass(K)) - 1
        If EventFits(mClass(K), e) Then
            Set mm = EventMod(mClass(K), e)
            node = c.EventNode(mClass(K), e)
            list = Params(mm, mm.A(node), args, last)
            args = args & IIf(args = "" Or last = "", "", ", ") & last
            target = "[@p].[" & mm.Text(node) & "]" & IIf(args = "", "", "(" & args & ")")
            t = t & "Private Sub [@s_" & mm.Text(node) & "](" & list & ")" & vbLf & "On Error Resume Next" & vbLf & IIf(args = "", "", "Call ") & target & vbLf & "End Sub" & vbLf
        End If
    Next
    AddText ClassName(K) & "*", t, True
End Sub

' [@atake_Class]: the array A gets the objects of the SAFEARRAY S, as [@take_Class] gives them. [@agive_Class]: the place P gets a new SAFEARRAY of the
' objects in A, as others know them; F as Fresh in SysCom.ComArrayBack.
Private Function ArrayTurners(ByVal Nm As String, ByVal Half As String) As String
    ArrayTurners = "Public Sub [@atake_" & Nm & "]([@a]() As " & Own(Nm) & ", ByVal [@s] As LongPtr)" & vbLf & "Dim [@x] As " & Own(Nm) & ", [@d] As LongPtr, [@k] As LongLong" & vbLf & _
        "[@d] = ComListNew([@a], [@s])" & vbLf & "On Error GoTo [@failed]" & vbLf & "For [@k] = 0 To ComListCount([@s]) - 1" & vbLf & _
        "Set [@x] = [@take_" & Nm & "](ComListItem([@s], [@k]))" & vbLf & "ComListPut [@d], [@k], VarPtr([@x])" & vbLf & "Next" & vbLf & _
        "ComListInto [@a], [@d]" & vbLf & "Exit Sub" & vbLf & "[@failed]:" & vbLf & "ComListDrop [@d]" & vbLf & "End Sub" & vbLf & _
        "Public Sub [@agive_" & Nm & "](ByVal [@p] As LongPtr, [@a]() As " & Own(Nm) & ", ByVal [@f] As Long)" & vbLf & "Dim [@x] As " & Own(Nm) & ", [@g] As " & Made(Nm) & ", [@s] As LongPtr, [@k] As LongLong" & vbLf & _
        "If [@f] <> 2 Then [@s] = ComListOut([@a], " & Half & ")" & vbLf & "For [@k] = 0 To ComListCount([@s]) - 1" & vbLf & "Set [@x] = Nothing" & vbLf & _
        "ComListGet [@a], [@k], VarPtr([@x])" & vbLf & "Set [@g] = [@give_" & Nm & "]([@x])" & vbLf & "ComListSet [@s], [@k], VarPtr([@g])" & vbLf & "Next" & vbLf & _
        "ComListBack [@p], [@s], [@f]" & vbLf & "End Sub" & vbLf
End Function

' The standard module of the component.
Private Sub WriteServer()
    Dim t As String, k As Long, nm As String, half As String, table As String, make As String, send As String, halt As String, stand As String, real As String, creatable As Boolean, misc As String
    For k = 0 To mCount - 1
        nm = ClassName(k)
        half = "&H" & GuidHalf(mFaceId(k), False) & "^, &H" & GuidHalf(mFaceId(k), True) & "^"
        creatable = Not c.Module(mClass(k)).NotCreatable
        misc = ""
        If IsControl(k) Then misc = CStr(MiscOf(k))
        ' an object that comes in: this program's own, or one that stands for it; and one that goes out
        ' (a control that comes in is always one of its own)
        If OnlyOwn(k) Then t = t & "Public Function [@take_" & nm & "](ByVal [@o] As LongPtr) As " & Own(nm) & vbLf & _
            "Dim [@x] As Object" & vbLf & "If [@o] = 0 Then Exit Function" & vbLf & "If Not ComInside([@o], VarPtr([@x])) Then RaiseNumber 13" & vbLf & _
            "Set [@take_" & nm & "] = [@x]" & vbLf & "End Function" & vbLf & _
            "Public Function [@give_" & nm & "](ByVal [@o] As " & Own(nm) & ") As " & Made(nm) & vbLf & "If [@o] Is Nothing Then Exit Function" & vbLf & _
            "MemLongLong(VarPtr([@give_" & nm & "])) = ComOutside(ObjPtr([@o]), " & half & ")" & vbLf & "End Function" & vbLf
        If Not OnlyOwn(k) Then t = t & "Public Function [@take_" & nm & "](ByVal [@o] As LongPtr) As " & Own(nm) & vbLf & _
            "Dim [@x] As Object, [@n] As " & Made(nm & "~") & vbLf & "If [@o] = 0 Then Exit Function" & vbLf & _
            "If ComInside([@o], VarPtr([@x])) Then Set [@take_" & nm & "] = [@x]: Exit Function" & vbLf & _
            "Set [@n] = New " & Made(nm & "~") & vbLf & "[@n].[@start] [@o]" & vbLf & "Set [@take_" & nm & "] = [@n]" & vbLf & "End Function" & vbLf
        If Not OnlyOwn(k) Then t = t & "Public Function [@give_" & nm & "](ByVal [@o] As " & Own(nm) & ") As " & Made(nm) & vbLf & _
            "Dim [@n] As " & Made(nm & "~") & vbLf & "If [@o] Is Nothing Then Exit Function" & vbLf & _
            "If TypeOf [@o] Is " & Made(nm & "~") & " Then Set [@n] = [@o]: Set [@give_" & nm & "] = [@n].[@held](): Exit Function" & vbLf & _
            "MemLongLong(VarPtr([@give_" & nm & "])) = ComOutside(ObjPtr([@o]), " & half & ")" & vbLf & "End Function" & vbLf
        t = t & ArrayTurners(nm, half)
        If creatable Then make = make & "Case " & k & ": Set [@x] = " & IIf(IsControl(k), "CarryNew(New " & Own(nm & "@") & ", " & misc & ")", "New " & Own(nm)) & vbLf
        If mSource(k) >= 0 Then
            send = send & "Case " & k & vbLf & "Dim [@n" & k & "] As " & Made(nm & "*") & vbLf & "Set [@n" & k & "] = New " & Made(nm & "*") & vbLf & _
                "[@n" & k & "].[@start] [@source], [@sink]" & vbLf & "Set [@x] = [@n" & k & "]" & vbLf
            halt = halt & "Case " & k & vbLf & "Dim [@n" & k & "] As " & Made(nm & "*") & vbLf & "Set [@n" & k & "] = [@x]" & vbLf & "[@n" & k & "].[@stop] [@alive]" & vbLf
        End If
        If Not OnlyOwn(k) Then stand = stand & "Case " & k & ": Dim [@n" & k & "] As " & Made(nm & "~") & ": Set [@n" & k & "] = New " & Made(nm & "~") & ": [@n" & k & "].[@start] [@o]: Set [@x] = [@n" & k & "]" & vbLf
        If Not OnlyOwn(k) Then real = real & "If TypeOf [@x] Is " & Made(nm & "~") & " Then" & vbLf & "Dim [@m" & k & "] As " & Made(nm & "~") & vbLf & "Set [@m" & k & "] = [@x]" & vbLf & _
            "MemLongLong([@out]) = ObjPtr([@m" & k & "].[@held]())" & vbLf & "Exit Function" & vbLf & "End If" & vbLf
        table = table & IIf(k = 0, "", ";") & nm & "|" & mClassId(k) & "|" & IIf(creatable, IIf(c.OutOfProcess And c.Module(mClass(k)).SingleUse, "2", "1"), "0") & "|" & mSourceId(k) & _
            "|" & misc & "|" & IIf(InStr(Bitmaps, "|" & CStr(mClass(k)) & "|") > 0, CStr(30000 + mClass(k)), "") & "|" & EventNames(k)
        ' the GUIDs that its interfaces had before, for those who ask by them
        If FormerOf("_" & nm) & FormerOf("__" & nm) <> "" Then table = table & "|" & mFaceId(k) & "|" & FormerOf("_" & nm) & "|" & FormerOf("__" & nm)
    Next
    t = t & "Public Function [@take](ByVal [@o] As LongPtr) As Object" & vbLf & "ComObject VarPtr([@take]), [@o]" & vbLf & "End Function" & vbLf
    ' what SysServe calls: a new object of class number i, a sender for the events of an object, and its end
    t = t & "Public Function [@make](ByVal [@i] As Long, ByVal [@out] As LongPtr) As Long" & vbLf & "Dim [@x] As Object" & vbLf & "On Error GoTo [@failed]" & vbLf & _
        "Select Case [@i]" & vbLf & "Case -1" & vbLf & IIf(HasMain And (Not c.OutOfProcess Or c.OwnPerThread), Own("Main") & vbLf, "") & make & "End Select" & vbLf & _
        "If [@out] <> 0 Then ComObjectBack [@out], VarPtr([@x]), 1" & vbLf & "Exit Function" & vbLf & "[@failed]:" & vbLf & "[@make] = ComTell(0, 0)" & vbLf & "End Function" & vbLf
    t = t & "Public Function [@send](ByVal [@i] As Long, ByVal [@source] As LongPtr, ByVal [@sink] As LongPtr, ByVal [@out] As LongPtr) As Long" & vbLf & _
        "Dim [@x] As Object" & vbLf & "On Error GoTo [@failed]" & vbLf & "Select Case [@i]" & vbLf & send & "Case Else: Exit Function" & vbLf & "End Select" & vbLf & _
        "ObjAddRef ObjPtr([@x])" & vbLf & "MemLongLong([@out]) = ObjPtr([@x])" & vbLf & "Exit Function" & vbLf & "[@failed]:" & vbLf & "[@send] = ComTell(0, 0)" & vbLf & "End Function" & vbLf
    t = t & "Public Function [@halt](ByVal [@i] As Long, ByVal [@sender] As LongPtr, ByVal [@alive] As Long) As Long" & vbLf & "Dim [@x] As Object" & vbLf & _
        "On Error Resume Next" & vbLf & "MemLongLong(VarPtr([@x])) = [@sender]" & vbLf & "Select Case [@i]" & vbLf & halt & "Case Else: Exit Function" & vbLf & "End Select" & vbLf & "End Function" & vbLf
    t = t & "Public Function [@stand](ByVal [@i] As Long, ByVal [@o] As LongPtr, ByVal [@out] As LongPtr) As Long" & vbLf & "Dim [@x] As Object" & vbLf & _
        "On Error GoTo [@failed]" & vbLf & "If [@i] < 0 Then" & vbLf & "ObjAddRef [@o]" & vbLf & "MemLongLong(VarPtr([@x])) = [@o]" & vbLf & real & "Exit Function" & vbLf & "End If" & vbLf & _
        "Select Case [@i]" & vbLf & stand & "End Select" & vbLf & "MemLongLong([@out]) = ObjPtr([@x])" & vbLf & "MemLongLong(VarPtr([@x])) = 0" & vbLf & _
        "Exit Function" & vbLf & "[@failed]:" & vbLf & "[@stand] = ComTell(0, 0)" & vbLf & "End Function" & vbLf
    t = t & "Public Sub [@ready]()" & IIf(c.OutOfProcess, vbLf & "On Error GoTo [@failed]", "") & vbLf & IIf(mLooks, "LooksReady" & vbLf, "") & IIf(mKeeps, "KeptReady" & vbLf, "") & PagesText() & _
        IIf(LicenseKey <> "", "ServeLicense """ & LicenseId(mName) & """, """ & KeyMark() & """" & vbLf, "") & "ServeReady AddressOf [@make], AddressOf [@send], AddressOf [@halt], AddressOf [@stand], """ & mName & "|" & LibGuid & "|" & table & """" & vbLf & _
        IIf(c.OutOfProcess, "OfferStart " & c.Project.ServerThreads & vbLf & "Exit Sub" & vbLf & "[@failed]:" & vbLf, "") & "End Sub" & vbLf
    If c.OutOfProcess Then AddText "(server)", t, False: Exit Sub
    ' the functions of the DLL
    t = t & "Public Function DllGetClassObject(ByVal [@class] As LongPtr, ByVal [@iid] As LongPtr, ByVal [@out] As LongPtr) As Long" & vbLf & _
        "DllGetClassObject = ServeClass([@class], [@iid], [@out])" & vbLf & "End Function" & vbLf & _
        "Public Function DllCanUnloadNow() As Long" & vbLf & "DllCanUnloadNow = ServeIdle()" & vbLf & "End Function" & vbLf & _
        "Public Function UbeClassId(ByVal [@name] As LongPtr, ByVal [@out] As LongPtr) As Long" & vbLf & "UbeClassId = ServeName([@name], [@out])" & vbLf & "End Function" & vbLf & _
        "Public Function UbeLeave(ByVal [@ending] As LongPtr) As Long" & vbLf & "ServeLeave [@ending]" & vbLf & "End Function" & vbLf
    If c.TargetLinux Then
        t = t & "Public Function UbeShare(ByVal [@place] As LongPtr) As Long" & vbLf & "OleShare [@place]" & vbLf & "End Function" & vbLf
    Else
        t = t & "Public Function DllRegisterServer() As Long" & vbLf & "DllRegisterServer = ServeRegister(1, 0)" & vbLf & "End Function" & vbLf & _
            "Public Function DllUnregisterServer() As Long" & vbLf & "DllUnregisterServer = ServeRegister(0, 0)" & vbLf & "End Function" & vbLf & _
            "Public Function DllInstall(ByVal [@on] As LongPtr, ByVal [@how] As LongPtr) As Long" & vbLf & "DllInstall = ServeInstall([@on], [@how])" & vbLf & "End Function" & vbLf
    End If
    AddText "(server)", t, False
End Sub

' The property pages, for Ports.PagesReady: those of the program, and the standard ones that its controls name.
Private Function PagesText() As String
    Dim i As Long, k As Long, list As String, names() As String, seen As String
    For i = 0 To c.ModuleCount - 1
        If c.Module(i).PageNames <> "" Then seen = "|"
    Next
    If seen = "" Or Not mControls Then Exit Function         ' (as Compilation.HasPages)
    For i = 0 To c.ModuleCount - 1
        If c.IsPageClass(i) And Not c.Module(i).IsLibrary Then AddPage list, seen, c.Module(i).ModuleName
    Next
    For i = 0 To c.ModuleCount - 1
        names = Split(c.Module(i).PageNames, "|")
        For k = 0 To UBound(names)
            If InStr("|standardfont|standardcolor|standardpicture|", "|" & LCase$(names(k)) & "|") > 0 Then AddPage list, seen, names(k)
        Next
    Next
    PagesText = "PagesReady """ & mName & """, """ & list & """" & vbLf
End Function

Private Sub AddPage(ByRef List As String, ByRef Seen As String, ByVal Name As String)
    If InStr(Seen, "|" & LCase$(Name) & "|") > 0 Then Exit Sub
    Seen = Seen & LCase$(Name) & "|"
    List = List & IIf(List = "", "", ";") & Name & "|" & NameGuid("page " & LCase$(mName & "." & Name))
End Sub

' ---------------------------------------------------------------- GUIDs
' They follow from names, so that they are the same each time the component is made: version 3 of RFC 9562, which takes them from MD5.

Private Function NameGuid(ByVal Name As String) As String
    Dim d(0 To 3) As Long, s As String, i As Long, k As Long
    Digest "UBE " & Name, d
    For i = 0 To 3
        For k = 0 To 3
            s = s & Right$("0" & Hex$(ByteOf(d(i), k)), 2)
        Next
    Next
    NameGuid = Left$(s, 8) & "-" & Mid$(s, 9, 4) & "-3" & Mid$(s, 14, 3) & "-" & Hex$(8 + (Val("&H" & Mid$(s, 17, 1)) And 3)) & Mid$(s, 18, 3) & "-" & Right$(s, 12)
End Function

' The GUID under which the license key of the controls of the library Name is kept.
Public Function LicenseId(ByVal Name As String) As String
    LicenseId = NameGuid("license " & LCase$(Name))
End Function

' What the library has instead of the key (the same as Licensing.MarkOf).
Private Function KeyMark() As String
    Dim d(0 To 3) As Long, i As Long, k As Long
    Digest "UBE key " & LicenseKey, d
    For i = 0 To 3
        For k = 0 To 3
            KeyMark = KeyMark & Right$("0" & Hex$(ByteOf(d(i), k)), 2)
        Next
    Next
End Function

' The key of the library Name in the license file Path (.vbl, which regedit can add to the registry), "": it has none.
Public Function KeyIn(ByVal Path As String, ByVal Name As String) As String
    Dim w() As String, i As Long, k As Long
    If Not FileExists(Path) Then Exit Function
    w = Split(Replace(ReadTextFile(Path), vbCr, vbLf), vbLf)
    For i = 0 To UBound(w)
        k = InStr(1, w(i), "\Licenses\" & LicenseId(Name) & " =", vbTextCompare)
        If k > 0 Then KeyIn = Trim$(Mid$(w(i), InStr(k, w(i), "=") + 1)): Exit Function
    Next
End Function

' That file.
Public Function LicenseFile(ByVal Name As String) As String
    LicenseFile = "REGEDIT" & vbCrLf & "HKEY_CLASSES_ROOT\Licenses = Licensing: Copying the keys may be a violation of established copyrights." & vbCrLf & _
        "HKEY_CLASSES_ROOT\Licenses\" & LicenseId(Name) & " = " & LicenseKey & vbCrLf
End Function

' The CLSID of a class of the project that no type library tells of (with Persistable = 1).
Public Function IdOfClass(ByVal Project As String, ByVal Name As String) As String
    IdOfClass = NameGuid("class " & LCase$(Project & "." & Name))
End Function

' The first or second 8 bytes of a GUID as one number in hexadecimal.
Private Function GuidHalf(ByVal Guid As String, ByVal Upper As Boolean) As String
    Dim s As String, i As Long
    If Not Upper Then GuidHalf = Mid$(Guid, 15, 4) & Mid$(Guid, 10, 4) & Left$(Guid, 8): Exit Function
    s = Mid$(Guid, 20, 4) & Mid$(Guid, 25, 12)
    For i = 15 To 1 Step -2
        GuidHalf = GuidHalf & Mid$(s, i, 2)
    Next
End Function

Private Function ByteOf(ByVal V As Long, ByVal K As Long) As Long
    Select Case K
    Case 0: ByteOf = V And 255
    Case 1: ByteOf = (V And &HFF00&) \ 256
    Case 2: ByteOf = (V And &HFF0000) \ 65536
    Case Else
        ByteOf = (V And &H7F000000) \ 16777216
        If V < 0 Then ByteOf = ByteOf Or 128
    End Select
End Function

' MD5 of the characters of Text, two bytes each.
Private Sub Digest(ByVal Text As String, ByRef D() As Long)
    Dim w() As Long, n As Long, i As Long, k As Long, a As Long, b As Long, cc As Long, dd As Long, f As Long, g As Long, turn As Long, r As Long, u As Long, x As Double
    n = Len(Text)
    ReDim w(0 To ((n * 2 + 8) \ 64 + 1) * 16 - 1)
    For i = 0 To n
        u = 128
        If i < n Then u = AscW(Mid$(Text, i + 1, 1)) And &HFFFF&
        If (i And 1) = 0 Then w(i \ 2) = u Else w(i \ 2) = Joined(u, w(i \ 2))
    Next
    w(UBound(w) - 1) = n * 16
    D(0) = &H67452301: D(1) = &HEFCDAB89: D(2) = &H98BADCFE: D(3) = &H10325476
    For k = 0 To UBound(w) Step 16
        a = D(0): b = D(1): cc = D(2): dd = D(3)
        For i = 0 To 63
            Select Case i \ 16
            Case 0: f = (b And cc) Or ((Not b) And dd): g = i: turn = 7 + 5 * (i And 3)
            Case 1: f = (dd And b) Or ((Not dd) And cc): g = (5 * i + 1) And 15: turn = Val(Mid$("05091420", 1 + 2 * (i And 3), 2))
            Case 2: f = b Xor cc Xor dd: g = (3 * i + 5) And 15: turn = Val(Mid$("04111623", 1 + 2 * (i And 3), 2))
            Case Else: f = cc Xor (b Or (Not dd)): g = (7 * i) And 15: turn = Val(Mid$("06101521", 1 + 2 * (i And 3), 2))
            End Select
            x = Int(Abs(Sin(i + 1)) * 4294967296#)
            r = Int(x / 65536)
            u = Joined(r, CLng(x - r * 65536#))
            f = Sum(Sum(f, a), Sum(u, w(k + g)))
            a = dd: dd = cc: cc = b
            b = Sum(b, Turned(f, turn))
        Next
        D(0) = Sum(D(0), a): D(1) = Sum(D(1), b): D(2) = Sum(D(2), cc): D(3) = Sum(D(3), dd)
    Next
End Sub

' A + B without overflow.
Private Function Sum(ByVal A As Long, ByVal B As Long) As Long
    Dim low As Long, high As Long
    low = (A And &HFFFF&) + (B And &HFFFF&)
    high = ByteOf(A, 2) + ByteOf(A, 3) * 256 + ByteOf(B, 2) + ByteOf(B, 3) * 256 + low \ 65536
    Sum = Joined(high And &HFFFF&, low And &HFFFF&)
End Function

' V with its bits turned N places to the left.
Private Function Turned(ByVal V As Long, ByVal N As Long) As Long
    Dim i As Long
    For i = 1 To N
        If V < 0 Then
            V = V And &H7FFFFFFF
            If (V And &H40000000) <> 0 Then V = ((V And &H3FFFFFFF) * 2) Or &H80000001 Else V = V * 2 Or 1
        Else
            If (V And &H40000000) <> 0 Then V = ((V And &H3FFFFFFF) * 2) Or &H80000000 Else V = V * 2
        End If
    Next
    Turned = V
End Function
