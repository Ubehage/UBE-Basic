VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TypeLibWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Makes a type library (the file that begins with "MSFT", as the resource TYPELIB of a component) as bytes, on every system the
' same way. TypeLibrary.cls reads such files; DESIGN.md "Type libraries" describes the format. Start, then the types with their
' parts, then ToBytes. The same calls give the same bytes, and those are what Windows' own CreateTypeLib2 writes.
'
' A type's description (TypeDesc) is a text: a VT_ number ("3" is a Long), "*x" a pointer to x, "SA(x)" an array of x,
' "CA(x,3:0,5:1)" a fixed array in a record (of each dimension how many and from where), "<own:4>" type number 4 of this library, and
' "<1:guid:kind:size:align>" a type of library 1 (ImportLib; 0 is stdole2), of which kind (TKIND_), size and alignment may be left
' out: then it is an object. "*SA(<own:4>)" is an array of records ByRef, "**<own:0>" an object ByRef.
Option Explicit

Private Const SEG_TYPES As Long = 0
Private Const SEG_IMPORTS As Long = 1
Private Const SEG_FILES As Long = 2
Private Const SEG_REFS As Long = 3
Private Const SEG_GUIDHASH As Long = 4
Private Const SEG_GUIDS As Long = 5
Private Const SEG_NAMEHASH As Long = 6
Private Const SEG_NAMES As Long = 7
Private Const SEG_STRINGS As Long = 8
Private Const SEG_DESCS As Long = 9
Private Const SEG_ARRAYS As Long = 10
Private Const SEG_DATA As Long = 11
Private Const LAST_SEGMENT As Long = 14
Private Const SEG_PARTS As Long = 15             ' what stands behind the segments: the parts of all types
Private Const SEG_IDS As Long = 16              ' of the type being written: the numbers, names and places of its parts
Private Const SEG_PARTNAMES As Long = 17
Private Const SEG_PLACES As Long = 18
Private Const SEG_VALUES As Long = 19          ' where each value in SEG_DATA begins
Private Const LAST_BUFFER As Long = 19

Private Const SYS_WIN64 As Long = 3
Private Const TYPEFLAG_DUAL As Long = &H40
Private Const VT_I4 As Long = 3
Private Const VT_INT As Long = 22
Private Const VT_UINT As Long = 23
Private Const FLAT_USER As Long = &H7FFF&         ' the short form of a type: a VT_ number with these bits, or one of these two values
Private Const FLAT_OTHER As Long = &H7FFE&
Private Const FLAT_BYREF As Long = &H4000&
Private Const FLAT_ARRAY As Long = &H2000&
Private Const STDOLE_GUID As String = "00020430-0000-0000-C000-000000000046"
Private Const IUNKNOWN_GUID As String = "00000000-0000-0000-C000-000000000046"
Private Const IDISPATCH_GUID As String = "00020400-0000-0000-C000-000000000046"

' The letters of code page 1252 from 128 as the hash of names takes them: without accents, and V for W, U for Y
Private Const FOLD_128 As String = "7F7F8246848586877F89538B8C7F7F7F7F919293949596969899539B8C7F7F55" & _
    "A0A1A2A3A4A5A6A7A8A941ABAC96AEAFB0B13233B4B5B6B7B8314FBBBCBDBEBF" & _
    "41414141414141434545454549494949444E4F4F4F4F4FD74F5555555555DEDF" & _
    "41414141414141434545454549494949444E4F4F4F4F4FF74F5555555555DE55"

Private Type Buffer
    B() As Byte
    Size As Long
End Type

Private Type LibraryUse
    Guid As String
    Major As Long
    Minor As Long
    Lcid As Long
    FileName As String
    Place As Long                 ' in SEG_FILES; -1: not used yet
End Type

Private Type NewType
    Kind As Long
    Name As String
    Guid As String
    Flags As Long
    HelpText As String
    HelpContext As Long
    Means As String               ' an alias: what it means
    First As Long                 ' its parts, a chain through NewPart.Follows; -1: none
    Last As Long
    Size As Long                  ' -1: not worked out yet, -2: being worked out
    Align As Long
End Type

Private Type NewPart
    Kind As Long                  ' PART_
    Follows As Long
    Name As String
    Id As Long
    Invoke As Long
    Flags As Long
    Desc As String                ' a field's type or a function's result
    HelpText As String
    HelpContext As Long
    Value As Long                 ' a constant's value, or the type of an interface of a class
    First As Long                 ' a function's parameters, a chain through NewParam.Follows
    Last As Long
    ParamCount As Long
    HasArray As Boolean           ' its last parameter is a ParamArray
End Type
Private Const PART_CONST As Long = 1
Private Const PART_FIELD As Long = 2
Private Const PART_MEMBER As Long = 3
Private Const PART_IMPL As Long = 4

Private Type NewParam
    Follows As Long
    Name As String
    Desc As String
    Flags As Long
    Value As TlbValue
End Type

Private Type TypeWord             ' a description as the file has it
    Desc As Long
    Flat As Long                  ' its short form
    Extra As Long                 ' how many bytes Windows needs for what it points at (counted for 32 bits)
    Dims As Long                  ' of these: how many dimensions fixed arrays have
    Size As Long
    Align As Long
End Type

Private Type SingleBits
    Number As Single
End Type
Private Type DoubleBits
    Number As Double
End Type
Private Type CurrencyBits
    Number As Currency
End Type
#If UBE Then
Private Type LongLongBits
    Number As LongLong
End Type
#End If
Private Type OneLong
    Low As Long
End Type
Private Type TwoLongs
    Low As Long
    High As Long
End Type

Private mLibName As String
Private mLibGuid As String
Private mMajor As Long
Private mMinor As Long
Private mHelpText As String
Private mHelpFile As String
Private mHelpContext As Long
Public OfControls As Boolean      ' it describes ActiveX controls
Public ForWire As Boolean         ' it is for the marshaller alone: an array of a class counts as one of IDispatch (DESIGN.md "Arrays of classes")
Public HasLists As Boolean        ' it has arrays of classes
Private mLibs() As LibraryUse
Private mLibCount As Long
Private mTypes() As NewType
Private mTypeCount As Long
Private mParts() As NewPart
Private mPartCount As Long
Private mParams() As NewParam
Private mParamCount As Long
Private mProblem As String

Private mBuf(0 To LAST_BUFFER) As Buffer
Private mImported() As String     ' the types of other libraries: library and GUID, in the order of SEG_IMPORTS
Private mImportCount As Long
Private mNameCount As Long
Private mNameChars As Long
Private mFold(0 To 255) As Long
Private mText() As Byte           ' what Encode made

' ---------------------------------------------------------------- what the library holds

' Begins a new library. For a Linux program it is the same file: its sizes and places are those of 64 bits on both.
Public Sub Start(ByVal LibName As String, ByVal Guid As String, ByVal Major As Long, ByVal Minor As Long, Optional ByVal HelpText As String, Optional ByVal HelpFile As String, Optional ByVal HelpContext As Long)
    mLibName = LibName
    mLibGuid = Guid
    mMajor = Major
    mMinor = Minor
    mHelpText = HelpText
    mHelpFile = HelpFile
    mHelpContext = HelpContext
    ReDim mLibs(0 To 7): mLibCount = 0
    ReDim mTypes(0 To 15): mTypeCount = 0
    ReDim mParts(0 To 63): mPartCount = 0
    ReDim mParams(0 To 63): mParamCount = 0
    mProblem = ""
    ImportLib STDOLE_GUID, 2, 0, 0, "stdole2.tlb"
End Sub

' What is wrong with the descriptions of types that were given, known after ToBytes; "": nothing.
Public Property Get Problem() As String
    Problem = mProblem
End Property

' Gives the number for descriptions of another library's types. Only what is used comes into the file.
Public Function ImportLib(ByVal Guid As String, ByVal Major As Long, ByVal Minor As Long, ByVal Lcid As Long, ByVal FileName As String) As Long
    Dim i As Long
    For i = 0 To mLibCount - 1
        If StrComp(mLibs(i).Guid, Guid, vbTextCompare) = 0 And mLibs(i).Lcid = Lcid Then ImportLib = i: Exit Function
    Next
    If mLibCount > UBound(mLibs) Then ReDim Preserve mLibs(0 To mLibCount * 2)
    With mLibs(mLibCount)
        .Guid = Guid
        .Major = Major
        .Minor = Minor
        .Lcid = Lcid
        .FileName = Mid$(FileName, InStrRev(Replace(FileName, "/", "\"), "\") + 1)
    End With
    ImportLib = mLibCount
    mLibCount = mLibCount + 1
End Function

' Adds a type and gives its number (from 0). Kind is a TKIND_; TKIND_DISPATCH with the flag &H40 is a dual interface, without it one
' for late calls only (events). Its parts can be added at any time, also after other types that refer to it.
Public Function AddType(ByVal Kind As Long, ByVal Name As String, ByVal Guid As String, ByVal Flags As Long, Optional ByVal HelpText As String, Optional ByVal HelpContext As Long) As Long
    If mTypeCount > UBound(mTypes) Then ReDim Preserve mTypes(0 To mTypeCount * 2)
    With mTypes(mTypeCount)
        .Kind = Kind
        .Name = Name
        .Guid = Guid
        .Flags = Flags
        .HelpText = HelpText
        .HelpContext = HelpContext
        .Means = ""
        .First = -1
        .Last = -1
    End With
    AddType = mTypeCount
    mTypeCount = mTypeCount + 1
End Function

Public Sub SetAlias(ByVal TypeIndex As Long, ByVal TypeDesc As String)
    mTypes(TypeIndex).Means = TypeDesc
End Sub

' A member of an Enum.
Public Sub AddConst(ByVal TypeIndex As Long, ByVal Name As String, ByVal Value As Long, Optional ByVal HelpText As String)
    mParts(AddPart(TypeIndex, PART_CONST, Name, HelpText)).Value = Value
End Sub

' A member of a record. Its place follows from its type, aligned as everywhere in UBE.
Public Sub AddField(ByVal TypeIndex As Long, ByVal Name As String, ByVal TypeDesc As String, Optional ByVal HelpText As String)
    mParts(AddPart(TypeIndex, PART_FIELD, Name, HelpText)).Desc = TypeDesc
End Sub

' A function of an interface, and its number for AddParam. Its place in the table is behind the one added before.
' Invoke: 1 method, 2 Property Get, 4 Let, 8 Set; the functions of one property have the same Id.
Public Function AddMember(ByVal TypeIndex As Long, ByVal Name As String, ByVal Id As Long, ByVal Invoke As Long, ByVal Flags As Long, ByVal ReturnType As String, Optional ByVal HelpText As String, Optional ByVal HelpContext As Long) As Long
    Dim n As Long
    n = AddPart(TypeIndex, PART_MEMBER, Name, HelpText)
    With mParts(n)
        .Id = Id
        .Invoke = Invoke
        .Flags = Flags
        .Desc = ReturnType
        .HelpContext = HelpContext
    End With
    AddMember = n
End Function

' Adds a parameter to the function that AddMember gave. The value of a Property Let or Set, the last one, usually has the name "".
Public Sub AddParam(ByVal Member As Long, ByVal Name As String, ByVal TypeDesc As String, ByVal Flags As Long, Optional ByVal HasDefault As Boolean, Optional ByVal DefaultValue As Variant)
    Dim v As TlbValue
    If HasDefault Then ValueOf DefaultValue, v
    AddParamValue Member, Name, TypeDesc, Flags, v
End Sub

' The same, with the default value as TypeLibrary gives it (Vt 0: there is none).
Friend Sub AddParamValue(ByVal Member As Long, ByVal Name As String, ByVal TypeDesc As String, ByVal Flags As Long, ByRef Value As TlbValue)
    If mParamCount > UBound(mParams) Then ReDim Preserve mParams(0 To mParamCount * 2)
    With mParams(mParamCount)
        .Follows = -1
        .Name = Name
        .Desc = TypeDesc
        .Flags = Flags And Not PARAMFLAG_HASDEFAULT
        .Value = Value
        If Value.Vt <> 0 Then .Flags = .Flags Or PARAMFLAG_HASDEFAULT
    End With
    With mParts(Member)
        If .First < 0 Then .First = mParamCount Else mParams(.Last).Follows = mParamCount
        .Last = mParamCount
        .ParamCount = .ParamCount + 1
    End With
    mParamCount = mParamCount + 1
End Sub

' The function's last parameter is a ParamArray ("*SA(12)").
Public Sub SetParamArray(ByVal Member As Long)
    mParts(Member).HasArray = True
End Sub

' An interface of a class. ImplFlags: 1 the default one, 2 of events.
Public Sub AddImpl(ByVal CoclassIndex As Long, ByVal TypeIndex As Long, ByVal ImplFlags As Long)
    Dim n As Long
    n = AddPart(CoclassIndex, PART_IMPL, "", "")
    mParts(n).Value = TypeIndex
    mParts(n).Flags = ImplFlags
End Sub

Private Function AddPart(ByVal TypeIndex As Long, ByVal Kind As Long, ByVal Name As String, ByVal HelpText As String) As Long
    If mPartCount > UBound(mParts) Then ReDim Preserve mParts(0 To mPartCount * 2)
    With mParts(mPartCount)
        .Kind = Kind
        .Name = Name
        .HelpText = HelpText
        .Desc = ""
        .Follows = -1
        .First = -1
        .Last = -1
        .ParamCount = 0
        .HelpContext = 0
        .HasArray = False
    End With
    With mTypes(TypeIndex)
        If .First < 0 Then .First = mPartCount Else mParts(.Last).Follows = mPartCount
        .Last = mPartCount
    End With
    AddPart = mPartCount
    mPartCount = mPartCount + 1
End Function

Private Sub ValueOf(ByVal V As Variant, ByRef Value As TlbValue)
    Dim one As OneLong, two As TwoLongs, s As SingleBits, d As DoubleBits, c As CurrencyBits
#If UBE Then
    Dim q As LongLongBits
#End If
    Value.Vt = VarType(V)
    Select Case Value.Vt
        Case vbByte, vbInteger, vbLong, vbBoolean
            Value.Low = CLng(V)
        Case vbSingle
            s.Number = V
            LSet one = s
            Value.Low = one.Low
        Case vbDouble, vbDate, vbDecimal
            If Value.Vt = vbDecimal Then Value.Vt = VT_R8
            d.Number = CDbl(V)
            LSet two = d
            Value.Low = two.Low
            Value.High = two.High
        Case vbCurrency
            c.Number = V
            LSet two = c
            Value.Low = two.Low
            Value.High = two.High
#If UBE Then
        Case vbLongLong
            q.Number = V
            LSet two = q
            Value.Low = two.Low
            Value.High = two.High
#End If
        Case vbObject
            Value.Low = 0                       ' Nothing
        Case vbEmpty, vbNull
            Value.Vt = 0                        ' (Windows takes none of these)
        Case Else
            Value.Vt = VT_BSTR
            Value.Text = V & ""
    End Select
End Sub

' ---------------------------------------------------------------- the file

' Writes the library into Bytes and gives its size.
Public Function ToBytes(ByRef Bytes() As Byte) As Long
    Dim i As Long, k As Long, at As Long, place(0 To LAST_SEGMENT) As Long, disp As Long, head As Long, name As Long, guid As Long, help As Long, file As Long
    Clear
    name = AddName(mLibName, -1, 0)
    guid = AddGuid(mLibGuid, -2)
    help = AddText(mHelpText)
    file = AddText(mHelpFile)
    For i = 0 To mTypeCount - 1
        WriteType i
    Next
    For i = 0 To mTypeCount - 1
        WriteParts i
    Next
    ' the order of the segments is Windows' own; one without content has no place
    head = 84 + mTypeCount * 4 + (LAST_SEGMENT + 1) * 16
    at = head
    For i = 0 To LAST_SEGMENT
        k = Choose(i + 1, SEG_TYPES, SEG_GUIDHASH, SEG_GUIDS, SEG_REFS, SEG_IMPORTS, SEG_FILES, SEG_NAMEHASH, SEG_NAMES, SEG_STRINGS, SEG_DESCS, SEG_ARRAYS, SEG_DATA, 12, 13, 14)
        place(k) = -1
        If mBuf(k).Size > 0 Then place(k) = at
        at = at + mBuf(k).Size
    Next
    For i = 0 To mTypeCount - 1
        SetLong SEG_TYPES, i * 100 + 4, at + GetLong(SEG_TYPES, i * 100 + 4)
    Next
    ToBytes = at + mBuf(SEG_PARTS).Size
    ReDim Bytes(0 To ToBytes - 1)
    For i = 0 To LAST_SEGMENT
        If place(i) >= 0 Then CopyTo Bytes, place(i), i
    Next
    CopyTo Bytes, at, SEG_PARTS
    disp = -1
    For i = 0 To mImportCount - 1
        If mImported(i) = "0:" & IDISPATCH_GUID Then disp = i * 12 + 1
    Next
    ' the header is made in a buffer that is no longer needed
    mBuf(SEG_IDS).Size = 0
    AddLong SEG_IDS, &H5446534D                    ' "MSFT"
    AddLong SEG_IDS, &H10002
    AddLong SEG_IDS, guid
    AddLong SEG_IDS, &H409
    AddLong SEG_IDS, 0                             ' the language: neutral
    AddLong SEG_IDS, &H40 Or SYS_WIN64 Or IIf(file >= 0, 16, 0)
    AddWords SEG_IDS, mMajor, mMinor
    AddLong SEG_IDS, IIf(OfControls, 2, 0)         ' LIBFLAG_FCONTROL
    AddLong SEG_IDS, mTypeCount
    AddLong SEG_IDS, help
    AddLong SEG_IDS, 0
    AddLong SEG_IDS, mHelpContext
    AddLong SEG_IDS, mNameCount
    AddLong SEG_IDS, mNameChars
    AddLong SEG_IDS, name
    AddLong SEG_IDS, file
    AddLong SEG_IDS, -1
    AddLong SEG_IDS, 32
    AddLong SEG_IDS, 128
    AddLong SEG_IDS, disp
    AddLong SEG_IDS, mImportCount
    For i = 0 To mTypeCount - 1
        AddLong SEG_IDS, i * 100
    Next
    For i = 0 To LAST_SEGMENT
        AddLong SEG_IDS, place(i)
        AddLong SEG_IDS, mBuf(i).Size
        AddLong SEG_IDS, -1
        AddLong SEG_IDS, 15
    Next
    CopyTo Bytes, 0, SEG_IDS
End Function

Private Sub Clear()
    Dim i As Long
    For i = 0 To LAST_BUFFER
        ReDim mBuf(i).B(0 To 1023)
        mBuf(i).Size = 0
    Next
    For i = 1 To 32
        AddLong SEG_GUIDHASH, -1
    Next
    For i = 1 To 128
        AddLong SEG_NAMEHASH, -1
    Next
    For i = 0 To mLibCount - 1
        mLibs(i).Place = -1
    Next
    For i = 0 To mTypeCount - 1
        mTypes(i).Size = -1
    Next
    ReDim mImported(0 To 15)
    mImportCount = 0
    mNameCount = 0
    mNameChars = 0
    mProblem = ""
    For i = 0 To 255
        mFold(i) = i
        If i >= 97 And i <= 122 Then mFold(i) = i - 32
        If i >= 128 Then mFold(i) = CLng("&H" & Mid$(FOLD_128, (i - 128) * 2 + 1, 2))
    Next
    mFold(47) = 0
    mFold(87) = 86: mFold(119) = 86
    mFold(89) = 85: mFold(121) = 85
End Sub

' A type's record of 100 bytes. What its parts decide is filled in by WriteParts.
Private Sub WriteType(ByVal Index As Long)
    Dim name As Long, guid As Long, help As Long, count As Long, impls As Long, first As Long, rest As Long, table As Long, p As Long, most As Long
    With mTypes(Index)
        name = AddName(.Name, Index * 100, &H38)
        guid = AddGuid(.Guid, Index * 100)
        help = AddText(.HelpText)
        LayOut Index
        p = .First
        Do While p >= 0
            Select Case mParts(p).Kind
                Case PART_MEMBER: count = count + 1
                Case PART_IMPL: impls = impls + 1
                Case Else: count = count + 65536
            End Select
            p = mParts(p).Follows
        Loop
        first = -1
        most = 4
        Select Case .Kind
            Case TKIND_RECORD
                most = 8
            Case TKIND_COCLASS
                first = 0
            Case TKIND_INTERFACE
                impls = 1
                first = AddImport(0, IUNKNOWN_GUID, TKIND_INTERFACE)
                rest = Words(1, 3)                        ' it extends one interface, of three functions
                table = (3 + count) * 8
            Case TKIND_DISPATCH
                impls = 1
                first = AddImport(0, IDISPATCH_GUID, TKIND_INTERFACE)
                If IsDual(Index) Then
                    rest = Words(2, 7)
                    table = (7 + count) * 8
                Else
                    first = -1
                    table = count * 8
                End If
        End Select
        AddWords SEG_TYPES, .Kind Or 32 Or IIf(IsDual(Index), 16, 0) Or most * 64 Or IIf(.Kind = TKIND_RECORD Or .Align < 4, .Align, 4) * 2048, Index
        AddLong SEG_TYPES, 0
        AddLong SEG_TYPES, 0
        AddLong SEG_TYPES, 0
        AddLong SEG_TYPES, 3
        AddLong SEG_TYPES, 0
        AddLong SEG_TYPES, count
        For p = 1 To 4
            AddLong SEG_TYPES, 0
        Next
        AddLong SEG_TYPES, guid
        AddLong SEG_TYPES, .Flags
        AddLong SEG_TYPES, name
        AddLong SEG_TYPES, 1                                ' version 1.0
        AddLong SEG_TYPES, help
        AddLong SEG_TYPES, 0
        AddLong SEG_TYPES, .HelpContext
        AddLong SEG_TYPES, -1
        AddWords SEG_TYPES, impls, table
        AddLong SEG_TYPES, .Size
        AddLong SEG_TYPES, first
        AddLong SEG_TYPES, rest
        AddLong SEG_TYPES, 0
        AddLong SEG_TYPES, -1
    End With
End Sub

Private Function IsDual(ByVal Index As Long) As Boolean
    If mTypes(Index).Kind = TKIND_DISPATCH Then IsDual = (mTypes(Index).Flags And TYPEFLAG_DUAL) <> 0
End Function

' Works out size and alignment of a type, and of the types in it.
Private Sub LayOut(ByVal Index As Long)
    Dim p As Long, at As Long, size As Long, align As Long, w As TypeWord
    If mTypes(Index).Size >= 0 Then Exit Sub
    If mTypes(Index).Size = -2 Then Wrong "type " & mTypes(Index).Name & " is a part of itself": Exit Sub
    mTypes(Index).Size = -2
    align = 1
    Select Case mTypes(Index).Kind
        Case TKIND_ENUM
            size = 4
            align = 4
        Case TKIND_RECORD
            p = mTypes(Index).First
            Do While p >= 0
                at = 1
                ReadDesc mParts(p).Desc, at, False, w
                size = Aligned(size, w.Align) + w.Size
                If w.Align > align Then align = w.Align
                p = mParts(p).Follows
            Loop
            size = Aligned(size, align)
        Case TKIND_ALIAS
            at = 1
            ReadDesc mTypes(Index).Means, at, False, w
            size = w.Size
            align = w.Align
        Case Else
            size = 8
            align = 8
    End Select
    mTypes(Index).Size = size
    mTypes(Index).Align = align
End Sub

Private Function Aligned(ByVal N As Long, ByVal Align As Long) As Long
    Aligned = (N + Align - 1) And -Align
End Function

' Writes the parts of a type: a record for each, and behind all of them their numbers, names and places.
Private Sub WriteParts(ByVal Index As Long)
    Dim p As Long, at As Long, base As Long, count As Long, impls As Long, offset As Long, w As TypeWord
    base = mBuf(SEG_PARTS).Size
    SetLong SEG_TYPES, Index * 100 + 4, base
    mBuf(SEG_IDS).Size = 0
    mBuf(SEG_PARTNAMES).Size = 0
    mBuf(SEG_PLACES).Size = 0
    If mTypes(Index).Kind = TKIND_ALIAS Then
        at = 1
        ReadDesc mTypes(Index).Means, at, True, w
        SetLong SEG_TYPES, Index * 100 + &H54, w.Desc
        SetLong SEG_TYPES, Index * 100 + &H58, w.Extra - w.Dims * 4       ' (Windows counts less here)
    End If
    p = mTypes(Index).First
    Do While p >= 0
        If mParts(p).Kind = PART_IMPL Then
            at = mBuf(SEG_REFS).Size
            If impls = 0 Then SetLong SEG_TYPES, Index * 100 + &H54, at Else SetLong SEG_REFS, at - 4, at
            impls = impls + 1
            AddLong SEG_REFS, mParts(p).Value * 100
            AddLong SEG_REFS, mParts(p).Flags
            AddLong SEG_REFS, -1
            AddLong SEG_REFS, -1
        Else
            If count = 0 Then AddLong SEG_PARTS, 0              ' how long the records are, set below
            AddLong SEG_PLACES, mBuf(SEG_PARTS).Size - base - 4
            If mParts(p).Kind = PART_MEMBER Then
                WriteMember Index, mParts(p), count, base + 4
            Else
                WriteVariable Index, mParts(p), count, offset
            End If
            count = count + 1
        End If
        p = mParts(p).Follows
    Loop
    If count = 0 Then Exit Sub
    SetLong SEG_PARTS, base, mBuf(SEG_PARTS).Size - base - 4
    For at = SEG_IDS To SEG_PLACES
        For p = 0 To count - 1
            AddLong SEG_PARTS, GetLong(at, p * 4)
        Next
    Next
End Sub

' A constant or a field. Offset is where the field before it ends.
Private Sub WriteVariable(ByVal Index As Long, ByRef P As NewPart, ByVal Number As Long, ByRef Offset As Long)
    Dim help As Long, value As Long, at As Long, w As TypeWord, v As TlbValue
    If P.Kind = PART_CONST Then
        v.Vt = VT_I4                                      ' the value is a Long, the type INT, as VB6 does
        v.Low = P.Value
        value = AddValue(v)
        at = 1
        ReadDesc CStr(VT_INT), at, True, w
    Else
        at = 1
        ReadDesc P.Desc, at, True, w
        value = Aligned(Offset, w.Align)
        Offset = value + w.Size
    End If
    AddLong SEG_IDS, &H40000000 + Number
    AddLong SEG_PARTNAMES, AddName(P.Name, Index * 100, IIf(P.Kind = PART_CONST, &H30, &H10))
    help = AddText(P.HelpText)
    AddWords SEG_PARTS, IIf(help < 0, 20, 28), Number
    AddLong SEG_PARTS, w.Desc
    AddLong SEG_PARTS, 0
    If P.Kind = PART_CONST Then AddWords SEG_PARTS, VAR_CONST, 52 Else AddWords SEG_PARTS, 0, 36 + w.Extra
    AddLong SEG_PARTS, value
    If help >= 0 Then
        AddLong SEG_PARTS, 0
        AddLong SEG_PARTS, help
    End If
End Sub

' A function. Records is where the records of this type begin.
Private Sub WriteMember(ByVal Index As Long, ByRef P As NewPart, ByVal Number As Long, ByVal Records As Long)
    Dim i As Long, k As Long, at As Long, help As Long, bits As Long, extra As Long, linked As Long, size As Long, slot As Long, result As TypeWord, w() As TypeWord, value() As Long, names() As Long, defaults As Long
    ReDim w(0 To P.ParamCount)
    ReDim value(0 To P.ParamCount)
    ReDim names(0 To P.ParamCount)
    at = 1
    ReadDesc P.Desc, at, True, result
    extra = 52 + P.ParamCount * 16 + result.Extra
    k = P.First
    For i = 0 To P.ParamCount - 1
        at = 1
        ReadDesc mParams(k).Desc, at, True, w(i)
        extra = extra + w(i).Extra
        k = mParams(k).Follows
    Next
    k = P.First
    For i = 0 To P.ParamCount - 1
        value(i) = -1
        If mParams(k).Value.Vt <> 0 Then
            value(i) = AddValue(mParams(k).Value)
            defaults = defaults + 1
            extra = extra + 24
        End If
        If (mParams(k).Flags And PARAMFLAG_RETVAL) <> 0 Then bits = bits Or &H4000&
        k = mParams(k).Follows
    Next
    AddLong SEG_PARTNAMES, AddName(P.Name, Index * 100, 0)
    k = P.First
    For i = 0 To P.ParamCount - 1
        names(i) = AddName(mParams(k).Name, -1, 0)
        k = mParams(k).Follows
    Next
    help = AddText(P.HelpText)
    If defaults > 0 Then bits = bits Or &H1000&
    bits = bits Or P.Invoke * 8 Or &H400&                       ' &H400: stdcall
    slot = Number * 8
    Select Case mTypes(Index).Kind
        Case TKIND_INTERFACE: bits = bits Or 1: slot = slot + 24 + 1
        Case Else
            If IsDual(Index) Then bits = bits Or 1: slot = slot + 56 + 1 Else bits = bits Or 4
    End Select
    ' the functions of one property are a ring: each has the number of the one before it, the first that of the last
    linked = Number
    For i = 0 To Number - 1
        If GetLong(SEG_IDS, i * 4) = P.Id Then
            at = Records + GetLong(SEG_PLACES, i * 4) + 16
            k = GetLong(SEG_PARTS, at)
            linked = (k And &H7FFF0000) \ 65536
            SetLong SEG_PARTS, at, Words(k And &HFFFF&, Number)
            Exit For
        End If
    Next
    AddLong SEG_IDS, P.Id
    size = 24 + P.ParamCount * 12
    If help >= 0 Then size = size + 8 Else If P.HelpContext <> 0 Then size = size + 4
    If defaults > 0 Then size = size + P.ParamCount * 4
    AddWords SEG_PARTS, size, Number
    AddLong SEG_PARTS, result.Desc
    AddLong SEG_PARTS, P.Flags
    AddWords SEG_PARTS, slot, extra
    AddWords SEG_PARTS, bits, linked
    AddWords SEG_PARTS, P.ParamCount, IIf(P.HasArray, 65535, 0)
    If help >= 0 Or P.HelpContext <> 0 Then AddLong SEG_PARTS, P.HelpContext
    If help >= 0 Then AddLong SEG_PARTS, help
    If defaults > 0 Then
        For i = 0 To P.ParamCount - 1
            AddLong SEG_PARTS, value(i)
        Next
    End If
    k = P.First
    For i = 0 To P.ParamCount - 1
        AddLong SEG_PARTS, w(i).Desc
        AddLong SEG_PARTS, names(i)
        AddLong SEG_PARTS, mParams(k).Flags
        k = mParams(k).Follows
    Next
End Sub

' ---------------------------------------------------------------- types

' Reads the description that begins at At and moves At behind it. Writing: what it needs is put in the tables; else only the
' size and the alignment are worked out.
Private Sub ReadDesc(ByRef Text As String, ByRef At As Long, ByVal Writing As Boolean, ByRef W As TypeWord)
    Dim inner As TypeWord, c As String, k As Long, first As Long, place As Long, dims As Long, total As Long
    c = Mid$(Text, At, 1)
    W.Desc = 0
    W.Extra = 0
    W.Dims = 0
    W.Size = 8
    W.Align = 8
    Select Case c
        Case "*", "S"
            If c = "S" Then At = At + 3 Else At = At + 1        ' "SA("
            If c = "S" And Mid$(Text, At, 2) = "*<" Then HasLists = True: k = 1
            If k = 1 And ForWire Then
                At = InStr(At, Text, ">") + 1
                ReadDesc "9", k, Writing, inner
            Else
                ReadDesc Text, At, Writing, inner
            End If
            If c = "S" Then Expect Text, At, ")"
            W.Extra = 8 + inner.Extra
            W.Dims = inner.Dims
            W.Flat = inner.Flat
            If W.Flat < FLAT_OTHER Then
                k = W.Flat And (FLAT_BYREF Or FLAT_ARRAY)
                If c = "*" And k <= FLAT_ARRAY Then
                    W.Flat = W.Flat Or FLAT_BYREF
                ElseIf c = "S" And k = 0 Then
                    W.Flat = W.Flat Or FLAT_ARRAY
                Else
                    W.Flat = FLAT_OTHER
                End If
            End If
            If Writing Then W.Desc = AddDesc(Words(IIf(c = "S", VT_SAFEARRAY, VT_PTR), W.Flat), inner.Desc)
        Case "C"
            At = At + 3
            first = At
            ReadDesc Text, At, False, inner                    ' (the array's own entry comes before what its elements need)
            total = inner.Size
            place = mBuf(SEG_ARRAYS).Size
            If Writing Then AddLong SEG_ARRAYS, 0: AddLong SEG_ARRAYS, 0
            Do While Mid$(Text, At, 1) = ","
                At = At + 1
                k = ReadNumber(Text, At)
                total = total * k
                If Writing Then AddLong SEG_ARRAYS, k
                Expect Text, At, ":"
                k = ReadNumber(Text, At)
                If Writing Then AddLong SEG_ARRAYS, k
                dims = dims + 1
            Loop
            Expect Text, At, ")"
            If Writing Then
                ReadDesc Text, first, True, inner
                SetLong SEG_ARRAYS, place, inner.Desc
                SetLong SEG_ARRAYS, place + 4, Words(dims, dims * 8)
                W.Desc = AddDesc(Words(VT_CARRAY, FLAT_OTHER), place)
            End If
            W.Flat = FLAT_OTHER
            W.Extra = 12 + dims * 8 + inner.Extra
            W.Dims = dims + inner.Dims
            W.Size = total
            W.Align = inner.Align
        Case "<"
            k = InStr(At, Text, ">")
            If k = 0 Then k = Len(Text) + 1
            ReadUserType Mid$(Text, At + 1, k - At - 1), Writing, W
            At = k + 1
        Case "0" To "9"
            k = ReadNumber(Text, At)
            Select Case k
                Case 16, 17: W.Size = 1: W.Align = 1
                Case 2, 11, 18: W.Size = 2: W.Align = 2
                Case 3, 4, 10, 19, 22, 23, 25: W.Size = 4: W.Align = 4
                Case 12: W.Size = 24
                Case 14: W.Size = 16
            End Select
            Select Case k
                Case VT_INT: W.Flat = VT_I4
                Case VT_UINT: W.Flat = 19
                Case VT_VOID: W.Flat = 0
                Case 30, 31: W.Flat = FLAT_OTHER                ' C's own strings
                Case Else: W.Flat = k
            End Select
            W.Desc = Words(k, &H8000& Or W.Flat)
        Case Else
            Wrong "not a type: " & Text
            At = Len(Text) + 1
    End Select
End Sub

' What stands between < and >.
Private Sub ReadUserType(ByVal Text As String, ByVal Writing As Boolean, ByRef W As TypeWord)
    Dim part() As String, index As Long, kind As Long
    part = Split(Text, ":")
    W.Flat = FLAT_USER
    If UBound(part) < 1 Then Wrong "not a type: <" & Text & ">": Exit Sub
    index = Val(part(1))
    If part(0) = "own" Then
        If index >= mTypeCount Then Wrong "there is no type " & index: Exit Sub
        LayOut index
        If mTypes(index).Size >= 0 Then W.Size = mTypes(index).Size: W.Align = mTypes(index).Align
        If mTypes(index).Kind = TKIND_ENUM Then W.Flat = VT_I4
        If Writing Then W.Desc = AddDesc(Words(VT_USERDEFINED, W.Flat), index * 100)
        Exit Sub
    End If
    index = Val(part(0))
    If index >= mLibCount Then Wrong "there is no library " & index: Exit Sub
    kind = TKIND_DISPATCH
    If UBound(part) >= 2 Then kind = Val(part(2))
    If kind = TKIND_ENUM Then W.Size = 4: W.Align = 4: W.Flat = VT_I4
    If UBound(part) >= 4 Then W.Size = Val(part(3)): W.Align = Val(part(4))
    If Writing Then W.Desc = AddDesc(Words(VT_USERDEFINED, W.Flat), AddImport(index, part(1), kind))
End Sub

Private Function ReadNumber(ByRef Text As String, ByRef At As Long) As Long
    Dim first As Long
    first = At
    Do While InStr("-0123456789", Mid$(Text, At, 1)) > 0 And At <= Len(Text)
        At = At + 1
    Loop
    ReadNumber = Val(Mid$(Text, first, At - first))
End Function

Private Sub Expect(ByRef Text As String, ByRef At As Long, ByVal Sign As String)
    If Mid$(Text, At, 1) <> Sign Then Wrong "not a type: " & Text
    At = At + 1
End Sub

Private Sub Wrong(ByVal Text As String)
    If mProblem = "" Then mProblem = Text
End Sub

Private Function AddDesc(ByVal First As Long, ByVal Rest As Long) As Long
    Dim at As Long
    For at = 0 To mBuf(SEG_DESCS).Size - 8 Step 8
        If GetLong(SEG_DESCS, at + 4) = Rest Then
            If GetLong(SEG_DESCS, at) = First Then AddDesc = at: Exit Function
        End If
    Next
    AddDesc = mBuf(SEG_DESCS).Size
    AddLong SEG_DESCS, First
    AddLong SEG_DESCS, Rest
End Function

' The reference to a type of another library: its place in SEG_IMPORTS, with the lowest bit set.
Private Function AddImport(ByVal Library As Long, ByVal Guid As String, ByVal Kind As Long) As Long
    Dim i As Long, k As Long, key As String
    key = Library & ":" & UCase$(Replace(Replace(Guid, "{", ""), "}", ""))
    For i = 0 To mImportCount - 1
        If mImported(i) = key Then AddImport = i * 12 + 1: Exit Function
    Next
    With mLibs(Library)
        If .Place < 0 Then
            .Place = mBuf(SEG_FILES).Size
            AddLong SEG_FILES, AddGuid(.Guid, .Place + 2)
            AddLong SEG_FILES, .Lcid
            AddWords SEG_FILES, .Major, .Minor
            k = Encode(.FileName, False)
            AddByte SEG_FILES, (k * 4 + SYS_WIN64) And 255
            AddByte SEG_FILES, k \ 64
            AddEncoded SEG_FILES, k
        End If
        AddWords SEG_IMPORTS, mImportCount, 1 + Kind * 256        ' 1: it is told by its GUID
        AddLong SEG_IMPORTS, .Place
        AddLong SEG_IMPORTS, AddGuid(Guid, mImportCount * 12 + 1)
    End With
    If mImportCount > UBound(mImported) Then ReDim Preserve mImported(0 To mImportCount * 2)
    mImported(mImportCount) = key
    AddImport = mImportCount * 12 + 1
    mImportCount = mImportCount + 1
End Function

' ---------------------------------------------------------------- the tables

' Gives the place of a name. Owner: the type that it or its part belongs to, -1 for the library and for parameters. Marks: &H20 it can
' be used without its type's name, &H10 it means one thing only, 8 a type.
Private Function AddName(ByVal Text As String, ByVal Owner As Long, ByVal Marks As Long) As Long
    Dim n As Long, i As Long, at As Long, high As Long, low As Long, hash As Long, bits As Long
    AddName = -1
    If Len(Text) = 0 Then Exit Function
    n = Encode(Text, True)
    ' hash = hash * 37 + letter, in 32 bits held as two halves, and in the end the rest of a division by 65599
    high = &HDEA&
    low = &HDBEE&
    For i = 0 To n - 1
        low = low * 37 + mFold(mText(i))
        high = (high * 37 + low \ 65536) And &HFFFF&
        low = low And &HFFFF&
    Next
    hash = (low - high * 63) Mod 65599
    If hash < 0 Then hash = hash + 65599
    hash = hash And &HFFFF&
    at = GetLong(SEG_NAMEHASH, (hash And 127) * 4)
    Do While at >= 0
        If IsName(at, n) Then
            AddName = at
            If Owner < 0 Then Exit Function
            If GetLong(SEG_NAMES, at) < 0 Then
                SetLong SEG_NAMES, at, Owner
                bits = Marks
            Else
                bits = (mBuf(SEG_NAMES).B(at + 9) And &H28) Or (Marks And &H28)
            End If
            mBuf(SEG_NAMES).B(at + 9) = bits
            Exit Function
        End If
        at = GetLong(SEG_NAMES, at + 4)
    Loop
    AddName = mBuf(SEG_NAMES).Size
    AddLong SEG_NAMES, Owner
    AddLong SEG_NAMES, GetLong(SEG_NAMEHASH, (hash And 127) * 4)
    AddWords SEG_NAMES, n Or Marks * 256, hash
    AddEncoded SEG_NAMES, n
    SetLong SEG_NAMEHASH, (hash And 127) * 4, AddName
    mNameCount = mNameCount + 1
    mNameChars = mNameChars + n
End Function

' Is the name at At the one in mText? Large and small letters are the same.
Private Function IsName(ByVal At As Long, ByVal Count As Long) As Boolean
    Dim i As Long
    If mBuf(SEG_NAMES).B(At + 8) <> Count Then Exit Function
    For i = 0 To Count - 1
        If UpperCode(mBuf(SEG_NAMES).B(At + 12 + i)) <> UpperCode(mText(i)) Then Exit Function
    Next
    IsName = True
End Function

Private Function UpperCode(ByVal Code As Long) As Long
    UpperCode = Code
    Select Case Code
        Case 97 To 122, 224 To 246, 248 To 254: UpperCode = Code - 32
        Case 178, 179: UpperCode = Code - 128                   ' (a small raised digit is the digit to Windows)
        Case 185: UpperCode = 49
        Case 154, 156, 158: UpperCode = Code - 16
        Case 255: UpperCode = 159
    End Select
End Function

' A GUID with what it belongs to: a type's place, a library's or type's in the tables of the others (+2 and +1), -2 for this library.
Private Function AddGuid(ByVal Guid As String, ByVal Owner As Long) As Long
    Dim s As String, i As Long, at As Long, b(0 To 15) As Long, hash As Long, d As String
    AddGuid = -1
    s = Replace(Replace(Replace(Guid, "-", ""), "{", ""), "}", "")
    If Len(s) <> 32 Then Exit Function
    d = "03020100050407060809101112131415"                       ' the order of the bytes in memory
    For i = 0 To 15
        b(i) = Val("&H" & Mid$(s, Val(Mid$(d, i * 2 + 1, 2)) * 2 + 1, 2))
        If (i And 1) = 0 Then hash = hash Xor b(i)
    Next
    hash = (hash And 31) * 4
    AddGuid = mBuf(SEG_GUIDS).Size
    For i = 0 To 15
        AddByte SEG_GUIDS, b(i)
    Next
    AddLong SEG_GUIDS, Owner
    AddLong SEG_GUIDS, GetLong(SEG_GUIDHASH, hash)
    SetLong SEG_GUIDHASH, hash, AddGuid
End Function

' A help text. Each different text is there once.
Private Function AddText(ByVal Text As String) As Long
    Dim n As Long, i As Long, at As Long
    AddText = -1
    If Len(Text) = 0 Then Exit Function
    n = Encode(Text, False)
    If n > 32767 Then n = 32767
    Do While at < mBuf(SEG_STRINGS).Size
        i = mBuf(SEG_STRINGS).B(at) + mBuf(SEG_STRINGS).B(at + 1) * 256&
        If i = n Then
            For i = 0 To n - 1
                If mBuf(SEG_STRINGS).B(at + 2 + i) <> mText(i) Then Exit For
            Next
            If i = n Then AddText = at: Exit Function
            i = n
        End If
        at = at + IIf(i < 3, 8, Aligned(i + 2, 4))
    Loop
    AddText = at
    AddByte SEG_STRINGS, n And 255
    AddByte SEG_STRINGS, n \ 256
    AddEncoded SEG_STRINGS, n
    If n < 3 Then AddLong SEG_STRINGS, &H57575757                ' at least 8 bytes
End Function

' A default value or constant: small numbers are the result itself, others get a place in SEG_DATA, each different one once.
Private Function AddValue(ByRef Value As TlbValue) As Long
    Dim n As Long, i As Long, k As Long, at As Long, from As Long, small As Long
    small = -1
    Select Case Value.Vt
        Case 16, 17: small = Value.Low And 255
        Case 2, 11, 18: small = Value.Low And &HFFFF&
        Case 9, 13: small = 0                                   ' Nothing
        Case 3, 19, 22, 23
            If Value.Low >= 0 And Value.Low < &H4000000 Then small = Value.Low
    End Select
    If small >= 0 Then AddValue = &H80000000 Or Value.Vt * &H4000000 Or small: Exit Function
    from = mBuf(SEG_DATA).Size
    AddByte SEG_DATA, Value.Vt
    AddByte SEG_DATA, 0
    Select Case Value.Vt
        Case VT_BSTR
            n = Encode(Value.Text, False)
            AddLong SEG_DATA, n
            AddEncoded SEG_DATA, n
        Case VT_R8, VT_CY, VT_DATE, VT_I8, VT_UI8
            AddLong SEG_DATA, Value.Low
            AddLong SEG_DATA, Value.High
        Case Else
            AddLong SEG_DATA, Value.Low
    End Select
    Do While (mBuf(SEG_DATA).Size And 3) <> 0
        AddByte SEG_DATA, 87
    Loop
    n = mBuf(SEG_DATA).Size - from
    AddLong SEG_VALUES, from
    For i = 0 To mBuf(SEG_VALUES).Size - 8 Step 4
        at = GetLong(SEG_VALUES, i)
        If GetLong(SEG_VALUES, i + 4) - at = n Then
            For k = 0 To n - 1
                If mBuf(SEG_DATA).B(at + k) <> mBuf(SEG_DATA).B(from + k) Then Exit For
            Next
            If k = n Then
                mBuf(SEG_DATA).Size = from
                mBuf(SEG_VALUES).Size = mBuf(SEG_VALUES).Size - 4
                AddValue = at
                Exit Function
            End If
        End If
    Next
    AddValue = from
End Function

' A type library can hold every character of Text.
Public Function Fits(ByVal Text As String) As Boolean
    Dim i As Long, n As Long
    n = Encode(Text, False)
    For i = 0 To n - 1
        If mText(i) = 63 Then If Mid$(Text, i + 1, 1) <> "?" Then Exit Function
    Next
    Fits = True
End Function

' Puts Text into mText in code page 1252 and gives its length. What that page does not have becomes "?", in a name its number: "u0416",
' so that names stay names and different ones stay different. A name has at most 255 characters.
Private Function Encode(ByVal Text As String, ByVal AsName As Boolean) As Long
    Dim i As Long, k As Long, c As Long, n As Long, s As String
    ReDim mText(0 To Len(Text) * 5)
    For i = 1 To Len(Text)
        c = AscW(Mid$(Text, i, 1)) And &HFFFF&
        If c >= 128 And c < 160 Then
            Select Case c
                Case 129, 141, 143, 144, 157                    ' (the page has nothing else there)
                Case Else: c = &HFFFF&
            End Select
        ElseIf c > 255 Then
            k = InStr("20AC 201A 0192 201E 2026 2020 2021 02C6 2030 0160 2039 0152 017D 2018 2019 201C 201D 2022 2013 2014 02DC 2122 0161 203A 0153 017E 0178", Right$("000" & Hex$(c), 4))
            If k > 0 Then k = Val("&H" & Mid$("80   82   83   84   85   86   87   88   89   8A   8B   8C   8E   91   92   93   94   95   96   97   98   99   9A   9B   9C   9E   9F", k, 2))
            If k > 0 Then c = k
        End If
        If c < 256 Then
            mText(n) = c
            n = n + 1
        ElseIf AsName Then
            s = "u" & Right$("000" & Hex$(AscW(Mid$(Text, i, 1))), 4)
            For k = 1 To 5
                mText(n) = Asc(Mid$(s, k, 1))
                n = n + 1
            Next
        Else
            mText(n) = 63
            n = n + 1
        End If
    Next
    If AsName And n > 255 Then n = 255
    Encode = n
End Function

' ---------------------------------------------------------------- bytes

' Adds the first Count bytes of mText, and "W" up to a place that can be divided by 4.
Private Sub AddEncoded(ByVal Segment As Long, ByVal Count As Long)
    Dim i As Long
    For i = 0 To Count - 1
        AddByte Segment, mText(i)
    Next
    Do While (mBuf(Segment).Size And 3) <> 0
        AddByte Segment, 87
    Loop
End Sub

Private Sub AddByte(ByVal Segment As Long, ByVal Value As Long)
    With mBuf(Segment)
        If .Size > UBound(.B) Then ReDim Preserve .B(0 To .Size * 2)
        .B(.Size) = Value
        .Size = .Size + 1
    End With
End Sub

Private Sub AddLong(ByVal Segment As Long, ByVal Value As Long)
    With mBuf(Segment)
        If .Size + 3 > UBound(.B) Then ReDim Preserve .B(0 To .Size * 2)
        .Size = .Size + 4
        SetLong Segment, .Size - 4, Value
    End With
End Sub

Private Sub AddWords(ByVal Segment As Long, ByVal Low As Long, ByVal High As Long)
    AddLong Segment, Words(Low, High)
End Sub

Private Function Words(ByVal Low As Long, ByVal High As Long) As Long
    Words = (High And &H7FFF&) * 65536 Or (Low And &HFFFF&)
    If (High And &H8000&) <> 0 Then Words = Words Or &H80000000
End Function

Private Sub SetLong(ByVal Segment As Long, ByVal At As Long, ByVal Value As Long)
    With mBuf(Segment)
        .B(At) = Value And 255
        .B(At + 1) = (Value And &HFF00&) \ 256
        .B(At + 2) = (Value And &HFF0000) \ 65536
        .B(At + 3) = ((Value And &HFF000000) \ 16777216) And 255
    End With
End Sub

Private Function GetLong(ByVal Segment As Long, ByVal At As Long) As Long
    With mBuf(Segment)
        GetLong = .B(At) + .B(At + 1) * 256& + .B(At + 2) * 65536 + (.B(At + 3) And 127) * 16777216
        If .B(At + 3) > 127 Then GetLong = GetLong Or &H80000000
    End With
End Function

Private Sub CopyTo(ByRef Bytes() As Byte, ByVal At As Long, ByVal Segment As Long)
    Dim i As Long
    For i = 0 To mBuf(Segment).Size - 1
        Bytes(At + i) = mBuf(Segment).B(i)
    Next
End Sub
