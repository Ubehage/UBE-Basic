VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "OldLibrary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a component keeps of the older one that CompatibleEXE32 names (compiler/DESIGN.md "Components"): its library's and classes' GUIDs always;
' those of an interface, and the numbers and places of its members, as long as a program that was compiled for the older one can go on using it.
' Compare takes both type libraries: the new one is made without this first (ComServer.Describe).
Option Explicit

Public LibGuid As String
Public Major As Long
Public Minor As Long
Public Broken As String              ' a line for each class that older programs cannot use any more, and why
Private mOld As TypeLibrary
Private mNew As TypeLibrary
Private mName() As String            ' "kind name", small letters, and the older GUID
Private mGuid() As String
Private mFormer() As String          ' of an interface: the GUIDs that it had before, oldest first, "," between them
Private mCount As Long
Private mMember() As String          ' "interface.member.invoke", small letters,
Private mNumber() As Long                ' its number and its place
Private mPlace() As Long
Private mMembers As Long
Private mBroken As String           ' "[_foo][__foo]": the interfaces that older programs cannot use any more

Private Sub Class_Initialize()
    ReDim mName(0 To 31): ReDim mGuid(0 To 31): ReDim mFormer(0 To 31)
    ReDim mMember(0 To 63): ReDim mNumber(0 To 63): ReDim mPlace(0 To 63)
End Sub

' Strict: binary compatibility (CompatibleMode 2), which answers programs that ask for an older interface, and counts the version.
Public Sub Compare(ByVal Old As TypeLibrary, ByVal Made As TypeLibrary, ByVal Strict As Boolean)
    Dim i As Long, j As Long, t As TlbType, o As TlbType, more As Boolean
    Set mOld = Old
    Set mNew = Made
    LibGuid = Old.LibGuid
    CompareFaces
    For i = 0 To Made.TypeCount - 1
        Made.ReadType i, t
        j = FindType(Old, t.Name, t.Kind)
        If j < 0 Then
            If t.Kind = TKIND_COCLASS Then more = True
        Else
            Old.ReadType j, o
            Select Case t.Kind
            Case TKIND_COCLASS
                Keep "class " & t.Name, o.Guid, ""
                If (o.Flags And 2) <> 0 And (t.Flags And 2) = 0 Then Breaks t.Name, "others can no longer make objects of it"
            Case TKIND_ENUM
                Keep "enum " & t.Name, o.Guid, ""
            Case TKIND_RECORD
                If Layout(Old, j, 0) = Layout(Made, i, 0) Then Keep "type " & t.Name, o.Guid, ""
            Case TKIND_DISPATCH, TKIND_INTERFACE
                If InStr(mBroken, "[" & LCase$(t.Name) & "]") = 0 Then KeepFace j, i, t.Name, o.Guid, Strict, more Else Keep "broken " & t.Name, o.Guid, ""
            End Select
        End If
    Next
    For j = 0 To Old.TypeCount - 1
        Old.ReadType j, o
        If o.Kind = TKIND_COCLASS Then If FindType(Made, o.Name, TKIND_COCLASS) < 0 Then Breaks o.Name, "there is no such class now"
    Next
    Major = Old.Major
    Minor = Old.Minor
    If Not Strict Then Exit Sub
    If Broken <> "" Then
        Major = Major + 1: Minor = 0
    ElseIf more Then
        Minor = Minor + 1
    End If
End Sub

' The older GUID of a type, "class Foo", or Otherwise. ("broken _Foo": that of an interface that is not kept.)
Public Function GuidOf(ByVal Name As String, ByVal Otherwise As String) As String
    Dim k As Long
    GuidOf = Otherwise
    k = PlaceOf(Name)
    If k >= 0 Then If mGuid(k) <> "" Then GuidOf = mGuid(k)
End Function

' The older interface that this one, which has more members, begins with, or "": the GUID that it gets tells of it.
Public Function BaseOf(ByVal Face As String) As String
    BaseOf = GuidOf("base " & Face, "")
End Function

' The GUIDs that the interface Name had in older versions and that it still answers to.
Public Function FormerOf(ByVal Name As String) As String
    Dim k As Long
    k = PlaceOf("face " & Name)
    If k >= 0 Then FormerOf = mFormer(k)
End Function

' The older place of a member and its number; False: it is new.
Public Function FindMember(ByVal Face As String, ByVal Member As String, ByVal Invoke As Long, ByRef Id As Long, ByRef Place As Long) As Boolean
    Dim k As Long, w As String
    w = LCase$(Face & "." & Member & "." & Invoke)
    For k = 0 To mMembers - 1
        If mMember(k) = w Then Id = mNumber(k): Place = mPlace(k): FindMember = True: Exit Function
    Next
End Function

Private Function PlaceOf(ByVal Name As String) As Long
    Dim k As Long
    Name = LCase$(Name)
    PlaceOf = -1
    For k = 0 To mCount - 1
        If mName(k) = Name Then PlaceOf = k: Exit Function
    Next
End Function

Private Sub Keep(ByVal Name As String, ByVal Guid As String, ByVal Former As String)
    If mCount > UBound(mName) Then ReDim Preserve mName(0 To mCount * 2): ReDim Preserve mGuid(0 To mCount * 2): ReDim Preserve mFormer(0 To mCount * 2)
    mName(mCount) = LCase$(Name)
    mGuid(mCount) = Guid
    mFormer(mCount) = Former
    mCount = mCount + 1
End Sub

Private Sub KeepMember(ByVal Name As String, ByVal Id As Long, ByVal Place As Long)
    If mMembers > UBound(mMember) Then ReDim Preserve mMember(0 To mMembers * 2): ReDim Preserve mNumber(0 To mMembers * 2): ReDim Preserve mPlace(0 To mMembers * 2)
    mMember(mMembers) = LCase$(Name)
    mNumber(mMembers) = Id
    mPlace(mMembers) = Place
    mMembers = mMembers + 1
End Sub

Private Sub Breaks(ByVal Class As String, ByVal Why As String)
    Broken = Broken & Class & ": " & Why & vbLf
End Sub

' Fills mBroken: the interfaces that lack something of the older ones, and those whose members hand over an object of such a one: the caller
' uses that by the table it knows.
Private Sub CompareFaces()
    Dim i As Long, j As Long, k As Long, t As TlbType, o As TlbType, why As String, used() As String, names() As String, count As Long, again As Boolean, w() As String
    ReDim used(0 To mNew.TypeCount): ReDim names(0 To mNew.TypeCount)
    For i = 0 To mNew.TypeCount - 1
        mNew.ReadType i, t
        If t.Kind = TKIND_DISPATCH Or t.Kind = TKIND_INTERFACE Then
            j = FindType(mOld, t.Name, t.Kind)
            If j >= 0 Then
                why = Lacking(j, i, t.Name, used(count))
                names(count) = t.Name
                If why <> "" Then BreaksFace t.Name, why
                count = count + 1
            End If
        End If
    Next
    Do
        again = False
        w = Split(mBroken, "]")
        For i = 0 To count - 1
            If InStr(mBroken, "[" & LCase$(names(i)) & "]") = 0 Then
                For k = 0 To UBound(w) - 1
                    If InStr(used(i), w(k) & "]") > 0 Then
                        For j = 0 To count - 1
                            If "[" & LCase$(names(j)) = w(k) Then Exit For
                        Next
                        BreaksFace names(i), "it hands over objects of " & ClassOf(names(j))
                        again = True
                        Exit For
                    End If
                Next
            End If
        Next
    Loop While again
End Sub

Private Sub BreaksFace(ByVal Name As String, ByVal Why As String)
    mBroken = mBroken & "[" & LCase$(Name) & "]"
    Breaks ClassOf(Name), Why
End Sub

Private Function ClassOf(ByVal Face As String) As String
    ClassOf = Face
    Do While Left$(ClassOf, 1) = "_": ClassOf = Mid$(ClassOf, 2): Loop
End Function

' What interface NewType of the new library lacks of OldType of the older one, or "". Used: the interfaces in its members, "[_foo]".
Private Function Lacking(ByVal OldType As Long, ByVal NewType As Long, ByVal Name As String, ByRef Used As String) As String
    Dim o As TlbType, n As TlbType, f() As TlbFunc, p() As TlbParam, v() As TlbVar, g() As TlbFunc, q() As TlbParam, w() As TlbVar
    Dim i As Long, j As Long, why As String, s As String, low As Long, high As Long
    mOld.ReadType OldType, o: mOld.ReadParts OldType, o, f, p, v
    mNew.ReadType NewType, n: mNew.ReadParts NewType, n, g, q, w
    For i = 0 To o.FuncCount - 1
        For j = 0 To n.FuncCount - 1
            If f(i).Invoke = g(j).Invoke Then If LCase$(f(i).Name) = LCase$(g(j).Name) Then Exit For
        Next
        If j = n.FuncCount Then
            why = Word(Name, f(i)) & " is gone"
        Else
            s = Shape(mOld, f(i), p)
            Used = Used & s
            If s <> Shape(mNew, g(j), q) Then why = Word(Name, f(i)) & " has other parameters or another type"
            If why = "" And f(i).MemId <> g(j).MemId And (f(i).MemId <= 0 Or g(j).MemId <= 0) Then why = Word(Name, f(i)) & " has the number " & g(j).MemId & " (VB_UserMemId), which was " & f(i).MemId
        End If
        If why <> "" Then Lacking = why: Exit Function
        If i = 0 Or f(i).Vft < low Then low = f(i).Vft
        If f(i).Vft > high Then high = f(i).Vft
    Next
    ' (a table with places that no member has: something that is not told about)
    If Left$(Name, 2) <> "__" And o.FuncCount > 0 Then If (high - low) \ IIf(mOld.System = 3, 8, 4) <> o.FuncCount - 1 And high - low <> 8 * (o.FuncCount - 1) Then Lacking = "its table has places without a name"
End Function

Private Sub KeepFace(ByVal OldType As Long, ByVal NewType As Long, ByVal Name As String, ByVal Guid As String, ByVal Strict As Boolean, ByRef More As Boolean)
    Dim o As TlbType, n As TlbType, f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, former As String
    mOld.ReadType OldType, o: mOld.ReadParts OldType, o, f, p, v
    mNew.ReadType NewType, n
    For i = 0 To o.FuncCount - 1
        KeepMember Name & "." & f(i).Name & "." & f(i).Invoke, f(i).MemId, f(i).Vft * 4096 + i
    Next
    former = FormerFaces(OldType, Name)
    If n.FuncCount = o.FuncCount Then Keep "face " & Name, Guid, former: Exit Sub
    More = True
    ' one with more members is another interface; it begins with the older one, so it also does for those who ask for that
    Keep "base " & Name, Guid, ""
    If Strict Then Keep "face " & Name, "", former & IIf(former = "", "", ",") & Guid
End Sub

Private Function Word(ByVal Face As String, ByRef F As TlbFunc) As String
    Word = IIf(Left$(Face, 2) = "__", "the event ", "") & F.Name
End Function

' The older library names the GUIDs that its interface had before as aliases, Foo___v0, Foo___v1 (as VB6).
Private Function FormerFaces(ByVal OldType As Long, ByVal Name As String) As String
    Dim i As Long, k As Long, t As TlbType, base As String
    base = LCase$(Mid$(Name, 2)) & "___v"
    For k = 0 To mOld.TypeCount - 1
        i = FindType(mOld, base & k, TKIND_ALIAS)
        If i < 0 Then Exit For
        mOld.ReadType i, t
        FormerFaces = FormerFaces & IIf(FormerFaces = "", "", ",") & t.Guid
    Next
End Function

Private Function FindType(ByVal Tl As TypeLibrary, ByVal Name As String, ByVal Kind As Long) As Long
    Dim i As Long, t As TlbType, same As Boolean
    FindType = -1
    Name = LCase$(Name)
    For i = 0 To Tl.TypeCount - 1
        Tl.ReadType i, t
        same = (t.Kind = Kind)
        If (t.Kind = TKIND_DISPATCH Or t.Kind = TKIND_INTERFACE) And (Kind = TKIND_DISPATCH Or Kind = TKIND_INTERFACE) Then same = True
        If same Then If LCase$(t.Name) = Name Then FindType = i: Exit Function
    Next
End Function

' ---------------------------------------------------------------- what a caller was compiled for, as text

Private Function Shape(ByVal Tl As TypeLibrary, ByRef F As TlbFunc, ByRef P() As TlbParam) As String
    Dim k As Long
    Shape = TypeText(Tl, F.Result, 0) & IIf(F.OptCount = -1, " rest", "")
    For k = F.First To F.First + F.ParamCount - 1
        ' (names and default values do not matter: a caller has its own copy of these)
        Shape = Shape & "," & (P(k).Flags And 27) & " " & TypeText(Tl, P(k).Desc, 0)
    Next
End Function

Private Function TypeText(ByVal Tl As TypeLibrary, ByVal Desc As Long, ByVal Depth As Long) As String
    Dim vt As Long, k As Long, ref As Long, t As TlbType
    vt = Tl.DescVt(Desc)
    TypeText = CStr(vt)
    If Desc < 0 Or Depth > 20 Then Exit Function
    Select Case vt
    Case VT_PTR
        TypeText = "*" & TypeText(Tl, Tl.DescInner(Desc), Depth + 1)
    Case VT_SAFEARRAY
        TypeText = "()" & TypeText(Tl, Tl.DescInner(Desc), Depth + 1)
    Case VT_CARRAY
        For k = 0 To Tl.DescDims(Desc) - 1
            TypeText = TypeText & ":" & Tl.DescLower(Desc, k) & "+" & Tl.DescCount(Desc, k)
        Next
        TypeText = TypeText & TypeText(Tl, Tl.DescInner(Desc), Depth + 1)
    Case VT_USERDEFINED
        ref = Tl.DescRef(Desc)
        If Tl.RefOutside(ref) Then
            k = Tl.RefIndex(ref)
            If k < 0 Then TypeText = Tl.RefGuid(ref) Else TypeText = "outside " & k
            Exit Function
        End If
        k = Tl.RefIndex(ref)
        If k < 0 Or k >= Tl.TypeCount Then Exit Function
        Tl.ReadType k, t
        Select Case t.Kind
        Case TKIND_ENUM: TypeText = "3"
        Case TKIND_ALIAS: TypeText = TypeText(Tl, t.Base, Depth + 1)
        Case TKIND_RECORD: TypeText = Layout(Tl, k, Depth + 1)
        Case TKIND_COCLASS: TypeText = "[_" & LCase$(t.Name) & "]"
        Case Else: TypeText = "[" & LCase$(t.Name) & "]"
        End Select
    End Select
End Function

Private Function Layout(ByVal Tl As TypeLibrary, ByVal Index As Long, ByVal Depth As Long) As String
    Dim t As TlbType, f() As TlbFunc, p() As TlbParam, v() As TlbVar, k As Long
    If Depth > 20 Then Exit Function
    Tl.ReadType Index, t
    Tl.ReadParts Index, t, f, p, v
    Layout = "{"
    For k = 0 To t.VarCount - 1
        Layout = Layout & TypeText(Tl, v(k).Desc, Depth + 1) & ";"
    Next
    Layout = Layout & "}"
End Function
