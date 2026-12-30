VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TypeLibrary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A type library (.tlb, or the TYPELIB resource of a DLL, EXE or OCX), read from its bytes, so that it works the same on
' every system. The format is that of the files that begin with "MSFT"; DESIGN.md "Type libraries" describes it. The
' values are given as the file holds them: nothing is looked up in other libraries here.
Option Explicit

Private Const SEG_TYPES As Long = 0
Private Const SEG_IMPORTS As Long = 1
Private Const SEG_FILES As Long = 2
Private Const SEG_REFS As Long = 3
Private Const SEG_GUIDS As Long = 5
Private Const SEG_NAMES As Long = 7
Private Const SEG_STRINGS As Long = 8
Private Const SEG_DESCS As Long = 9
Private Const SEG_ARRAYS As Long = 10
Private Const SEG_DATA As Long = 11
Private Const LAST_SEGMENT As Long = 14
Private Const NO_GUID As String = "00000000-0000-0000-0000-000000000000"

Public FileName As String                       ' where it was read from, without the folder
Public FullName As String                       ' and with it

Private mB() As Byte
Private mSize As Long
Private mStart(0 To LAST_SEGMENT) As Long       ' where each segment starts in the file, and its length
Private mLength(0 To LAST_SEGMENT) As Long
Private mTypeCount As Long
Private mFault As Boolean

' Reads the library from the first Size bytes of Bytes. False: it is no type library of this format.
Public Function Load(ByRef Bytes() As Byte, ByVal Size As Long) As Boolean
    Dim i As Long, at As Long
    mFault = False
    mTypeCount = 0
    mB = Bytes
    mSize = Size
    If mSize < 84 Then Exit Function
    If LongAt(0) <> &H5446534D Then Exit Function          ' "MSFT"
    i = LongAt(&H20)
    If i < 0 Or i > mSize \ 100 Then Exit Function
    at = 84 + i * 4
    If (LongAt(&H14) And &H100) <> 0 Then at = at + 4      ' the name of the DLL with the help texts
    mTypeCount = i
    For i = 0 To LAST_SEGMENT
        mStart(i) = LongAt(at)
        mLength(i) = LongAt(at + 4)
        at = at + 16
    Next
    Load = Not mFault
    If mFault Then mTypeCount = 0
End Function

' Its bytes; gives how many.
Public Function ToBytes(ByRef Bytes() As Byte) As Long
    Bytes = mB
    ToBytes = mSize
End Function

' True: the file is damaged, something asked for was not where the file says it is.
Public Property Get Damaged() As Boolean
    Damaged = mFault
End Property

Public Property Get LibName() As String
    LibName = NameAt(LongAt(&H38))
End Property

Public Property Get LibGuid() As String
    LibGuid = GuidAt(LongAt(8))
End Property

Public Property Get Lcid() As Long
    Lcid = LongAt(&H10)
End Property

' 1: made for 32 bits, 3: for 64
Public Property Get System() As Long
    System = LongAt(&H14) And 15
End Property

Public Property Get Major() As Long
    Major = WordAt(&H18)
End Property

Public Property Get Minor() As Long
    Minor = WordAt(&H1A)
End Property

Public Property Get LibFlags() As Long
    LibFlags = LongAt(&H1C)
End Property

Public Property Get LibHelpText() As String
    LibHelpText = TextAt(LongAt(&H24))
End Property

Public Property Get LibHelpContext() As Long
    LibHelpContext = LongAt(&H2C)
End Property

Public Property Get LibHelpFile() As String
    LibHelpFile = TextAt(LongAt(&H3C))
End Property

Public Property Get TypeCount() As Long
    TypeCount = mTypeCount
End Property

' What the library says about its type Index (from 0); the parts of the type are read by ReadParts.
Friend Sub ReadType(ByVal Index As Long, ByRef T As TlbType)
    Dim at As Long, k As Long, n As Long
    at = mStart(SEG_TYPES) + Index * 100
    k = LongAt(at)
    T.Kind = k And 15
    T.Align = (k And &HF800&) \ 2048
    n = LongAt(at + &H18)
    T.FuncCount = n And &HFFFF&
    T.VarCount = HighWord(n)
    T.Guid = GuidAt(LongAt(at + &H2C))
    T.Flags = LongAt(at + &H30)
    T.Name = NameAt(LongAt(at + &H34))
    T.Major = WordAt(at + &H38)
    T.Minor = WordAt(at + &H3A)
    T.HelpText = TextAt(LongAt(at + &H3C))
    T.HelpContext = LongAt(at + &H44)
    n = LongAt(at + &H4C)
    T.ImplCount = n And &HFFFF&
    T.VftSize = HighWord(n)
    T.Size = LongAt(at + &H50)
    T.Base = -1
    T.DllName = ""
    T.First = -1
    n = LongAt(at + &H54)
    Select Case T.Kind
        Case TKIND_MODULE: T.DllName = TextAt(n)
        Case TKIND_COCLASS: T.First = n
        Case Else: T.Base = n
    End Select
End Sub

' The interfaces of a class: Ref and Flags of number Index (from 0) of type T.
Friend Sub ReadImpl(ByRef T As TlbType, ByVal Index As Long, ByRef Ref As Long, ByRef Flags As Long)
    Dim at As Long, i As Long
    at = T.First
    For i = 1 To Index
        If at < 0 Or mFault Then Exit For
        at = LongAt(mStart(SEG_REFS) + at + 12)
    Next
    If at < 0 Then
        Ref = -1
        Flags = 0
    Else
        Ref = LongAt(mStart(SEG_REFS) + at)
        Flags = LongAt(mStart(SEG_REFS) + at + 4)
    End If
End Sub

' The functions, their parameters and the variables of type Index. T is what ReadType gave.
Friend Sub ReadParts(ByVal Index As Long, ByRef T As TlbType, ByRef Funcs() As TlbFunc, ByRef Params() As TlbParam, ByRef Vars() As TlbVar)
    Dim base As Long, size As Long, table As Long, all As Long, i As Long, k As Long, at As Long, bits As Long, count As Long, extra As Long
    Dim e As Long, p As Long, d As Long, total As Long
    all = T.FuncCount + T.VarCount
    ReDim Funcs(0 To T.FuncCount)
    ReDim Vars(0 To T.VarCount)
    ReDim Params(0 To 15)
    If all = 0 Then Exit Sub
    base = LongAt(mStart(SEG_TYPES) + Index * 100 + 4)
    size = LongAt(base)
    base = base + 4
    table = base + size                       ' the numbers, the names and the places of all parts
    If size < 0 Or table + all * 12& > mSize Then mFault = True: Exit Sub
    For i = 0 To T.FuncCount - 1
        at = base + LongAt(table + (all + all + i) * 4)
        With Funcs(i)
            .MemId = LongAt(table + i * 4)
            .Name = NameAt(LongAt(table + (all + i) * 4))
            size = WordAt(at)
            .Result = LongAt(at + 4)
            .Flags = LongAt(at + 8)
            .Vft = WordAt(at + 12) And &HFFFC&      ' bit 0 is a mark
            bits = LongAt(at + 16)
            .Kind = bits And 7
            .Invoke = (bits And &H78&) \ 8
            .CallConv = (bits And &HF00&) \ 256
            count = WordAt(at + 20)
            .OptCount = WordAt(at + 22)
            If .OptCount > 32767 Then .OptCount = .OptCount - 65536
            .ParamCount = count
            .First = total
            p = at + size - count * 12        ' the parameters are the record's end, their default values stand before them
            d = 0
            If (bits And &H1000&) <> 0 Then d = p - count * 4
            extra = (size - 24 - count * 12) \ 4
            If d <> 0 Then extra = extra - count
            If extra < 0 Then mFault = True: Exit Sub
            .HelpContext = 0
            .HelpText = ""
            .Entry = ""
            .Ordinal = -1
            If extra > 0 Then .HelpContext = LongAt(at + 24)
            If extra > 1 Then .HelpText = TextAt(LongAt(at + 28))
            If extra > 2 Then
                e = LongAt(at + 32)
                If (bits And &H2000&) <> 0 Then
                    .Ordinal = e And &HFFFF&
                Else
                    .Entry = TextAt(e)
                End If
            End If
        End With
        If total + count > UBound(Params) Then ReDim Preserve Params(0 To (total + count) * 2)
        For k = 0 To count - 1
            With Params(total + k)
                .Desc = LongAt(p + k * 12)
                .Name = NameAt(LongAt(p + k * 12 + 4))
                .Flags = LongAt(p + k * 12 + 8)
                .Value.Vt = 0
                If (.Flags And PARAMFLAG_HASDEFAULT) <> 0 And d <> 0 Then ReadValue LongAt(d + k * 4), .Value
            End With
        Next
        total = total + count
        If mFault Then Exit Sub
    Next
    For i = 0 To T.VarCount - 1
        k = T.FuncCount + i
        at = base + LongAt(table + (all + all + k) * 4)
        With Vars(i)
            .MemId = LongAt(table + k * 4)
            .Name = NameAt(LongAt(table + (all + k) * 4))
            size = WordAt(at)
            .Desc = LongAt(at + 4)
            .Flags = LongAt(at + 8)
            .Kind = WordAt(at + 12)
            .Offset = 0
            .Value.Vt = 0
            If .Kind = VAR_CONST Then
                ReadValue LongAt(at + 16), .Value
            Else
                .Offset = LongAt(at + 16)
            End If
            .HelpContext = 0
            .HelpText = ""
            If size > 20 Then .HelpContext = LongAt(at + 20)
            If size > 24 Then .HelpText = TextAt(LongAt(at + 24))
        End With
        If mFault Then Exit Sub
    Next
End Sub

' A constant: small ones are in V itself, others in the data segment.
Private Sub ReadValue(ByVal V As Long, ByRef Value As TlbValue)
    Dim at As Long, n As Long
    Value.Text = ""
    Value.High = 0
    If V < 0 Then
        Value.Vt = (V And &H7C000000) \ &H4000000
        Value.Low = V And &H3FFFFFF
        Exit Sub
    End If
    at = mStart(SEG_DATA) + V
    Value.Vt = WordAt(at)
    Value.Low = LongAt(at + 2)
    Select Case Value.Vt
        Case VT_BSTR
            n = Value.Low
            If n > 0 Then Value.Text = Chars(at + 6, n)
        Case VT_R8, VT_CY, VT_DATE, VT_I8, VT_UI8
            Value.High = LongAt(at + 6)
    End Select
End Sub

' A type's description Desc: its VT_ number.
Public Function DescVt(ByVal Desc As Long) As Long
    If Desc < 0 Then
        DescVt = Desc And &HFFF&
    Else
        DescVt = WordAt(mStart(SEG_DESCS) + Desc)
    End If
End Function

' What a VT_PTR points at, or what a VT_SAFEARRAY or VT_CARRAY consists of.
Public Function DescInner(ByVal Desc As Long) As Long
    DescInner = LongAt(mStart(SEG_DESCS) + Desc + 4)
    If DescVt(Desc) = VT_CARRAY Then DescInner = LongAt(mStart(SEG_ARRAYS) + DescInner)
End Function

' The type a VT_USERDEFINED means (RefIndex, RefLibrary, RefGuid).
Public Function DescRef(ByVal Desc As Long) As Long
    DescRef = LongAt(mStart(SEG_DESCS) + Desc + 4)
End Function

Public Function DescDims(ByVal Desc As Long) As Long
    DescDims = WordAt(mStart(SEG_ARRAYS) + LongAt(mStart(SEG_DESCS) + Desc + 4) + 4)
End Function

Public Function DescCount(ByVal Desc As Long, ByVal Dimension As Long) As Long
    DescCount = LongAt(mStart(SEG_ARRAYS) + LongAt(mStart(SEG_DESCS) + Desc + 4) + 8 + Dimension * 8)
End Function

Public Function DescLower(ByVal Desc As Long, ByVal Dimension As Long) As Long
    DescLower = LongAt(mStart(SEG_ARRAYS) + LongAt(mStart(SEG_DESCS) + Desc + 4) + 12 + Dimension * 8)
End Function

' Is Ref a type of another library?
Public Function RefOutside(ByVal Ref As Long) As Boolean
    RefOutside = (Ref And 3) <> 0
End Function

' The number of the type Ref means, in this library or the other one; -1: the other library's type is told by RefGuid.
Public Function RefIndex(ByVal Ref As Long) As Long
    Dim at As Long
    If Not RefOutside(Ref) Then
        RefIndex = Ref \ 100
        Exit Function
    End If
    at = mStart(SEG_IMPORTS) + (Ref And &HFFFFFFFC)
    RefIndex = -1
    If (LongAt(at) And &H10000) = 0 Then RefIndex = LongAt(at + 8)
End Function

Public Function RefGuid(ByVal Ref As Long) As String
    RefGuid = GuidAt(LongAt(mStart(SEG_IMPORTS) + (Ref And &HFFFFFFFC) + 8))
End Function

' The other library: its GUID, its version and the name of its file.
Public Sub RefLibrary(ByVal Ref As Long, ByRef Guid As String, ByRef MajorNr As Long, ByRef MinorNr As Long, ByRef FileName As String)
    Dim at As Long
    at = mStart(SEG_FILES) + LongAt(mStart(SEG_IMPORTS) + (Ref And &HFFFFFFFC) + 4)
    Guid = GuidAt(LongAt(at))
    MajorNr = WordAt(at + 8)
    MinorNr = WordAt(at + 10)
    FileName = Chars(at + 14, WordAt(at + 12) \ 4)
End Sub

Private Function NameAt(ByVal At As Long) As String
    If At < 0 Then Exit Function
    NameAt = Chars(mStart(SEG_NAMES) + At + 12, LongAt(mStart(SEG_NAMES) + At + 8) And 255)
End Function

Private Function TextAt(ByVal At As Long) As String
    If At < 0 Then Exit Function
    TextAt = Chars(mStart(SEG_STRINGS) + At + 2, WordAt(mStart(SEG_STRINGS) + At))
End Function

Private Function GuidAt(ByVal At As Long) As String
    Dim s As String, i As Long
    GuidAt = NO_GUID
    If At < 0 Then Exit Function
    At = At + mStart(SEG_GUIDS)
    If At < 0 Or At > mSize - 16 Then mFault = True: Exit Function
    s = Hex2(At + 3) & Hex2(At + 2) & Hex2(At + 1) & Hex2(At) & "-" & Hex2(At + 5) & Hex2(At + 4) & "-" & Hex2(At + 7) & Hex2(At + 6) & "-"
    For i = 8 To 15
        s = s & Hex2(At + i)
        If i = 9 Then s = s & "-"
    Next
    GuidAt = s
End Function

Private Function Hex2(ByVal At As Long) As String
    Hex2 = Right$("0" & Hex$(mB(At)), 2)
End Function

Private Function Chars(ByVal At As Long, ByVal Count As Long) As String
    Dim s As String, i As Long
    If Count <= 0 Then Exit Function
    If At < 0 Or At > mSize - Count Then mFault = True: Exit Function
    s = Space$(Count)
    For i = 1 To Count
#If UBE Then
        Mid$(s, i, 1) = ChrA$(mB(At + i - 1))
#Else
        Mid$(s, i, 1) = Chr$(mB(At + i - 1))
#End If
    Next
    Chars = s
End Function

Private Function HighWord(ByVal N As Long) As Long
    HighWord = ((N And &HFFFF0000) \ 65536) And &HFFFF&
End Function

Private Function WordAt(ByVal At As Long) As Long
    If At < 0 Or At > mSize - 2 Then mFault = True: Exit Function
    WordAt = mB(At) + mB(At + 1) * 256&
End Function

Private Function LongAt(ByVal At As Long) As Long
    If At < 0 Or At > mSize - 4 Then mFault = True: Exit Function
    LongAt = mB(At) + mB(At + 1) * 256& + mB(At + 2) * 65536 + (mB(At + 3) And 127) * 16777216
    If mB(At + 3) > 127 Then LongAt = LongAt Or &H80000000
End Function
