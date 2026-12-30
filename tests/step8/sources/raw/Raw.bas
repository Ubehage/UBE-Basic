Attribute VB_Name = "Raw"
Option Explicit
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal At As LongPtr, ByVal Slot As LongPtr, ByVal Conv As Long, ByVal Gives As Integer, ByVal Count As Long, Types As Integer, Args As LongPtr, Result As Variant) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal Text As LongPtr, Id As Any) As Long
Private Declare PtrSafe Function SysAllocString Lib "oleaut32" (ByVal S As LongPtr) As LongPtr
Private Declare PtrSafe Sub SysFreeString Lib "oleaut32" (ByVal S As LongPtr)
Private Declare PtrSafe Function SysStringLen Lib "oleaut32" (ByVal S As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (To1 As Any, From1 As Any, ByVal N As Long)
Private Const S_SOURCE = "{7C0FFAB3-CD84-11D0-949A-00A0C91110ED}"
Private Const S_LISTENER = "{7C0FFAB2-CD84-11D0-949A-00A0C91110ED}"
Private Const S_CPC = "{B196B284-BAB4-101A-B69C-00AA00341D07}"
Private Const S_NOTIFY = "{9BFBBC02-EFF1-101A-84ED-00AA00341D07}"
Private Const S_UNKNOWN = "{00000000-0000-0000-C000-000000000046}"
Private Const S_DISPATCH = "{00020400-0000-0000-C000-000000000046}"
Private Const S_ROWSET = "{0C733A7C-2A1C-11CE-ADE5-00AA0044773D}"
Private Const S_RECORDSET = "{00000556-0000-0010-8000-00AA006D2EA4}"
Private mTable(0 To 5) As LongPtr, mSink(0 To 1) As LongPtr, mAnswer As Long, mWants As String, mHeld As Long

Public Sub Say(ByVal S As String)
    Open App.Path & "\Raw.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

' Method Slot of the interface at P with Longs.
Private Function Ask(ByVal P As LongPtr, ByVal Slot As Long, ParamArray A() As Variant) As Long
    Dim v(0 To 7) As Variant, t(0 To 7) As Integer, q(0 To 7) As LongPtr, i As Long, r As Variant
    For i = 0 To UBound(A)
        v(i) = CLngPtr(A(i)): t(i) = 20: q(i) = VarPtr(v(i))
    Next
    Ask = DispCallFunc(P, Slot * 8, 4, vbLong, UBound(A) + 1, t(0), q(0), r)
    If Ask = 0 Then Ask = r
End Function

Private Function Face(ByVal P As LongPtr, ByVal Iid As String) As LongPtr
    Dim g(0 To 3) As Long
    If P = 0 Then Exit Function
    CLSIDFromString StrPtr(Iid), g(0)
    If Ask(P, 0, VarPtr(g(0)), VarPtr(Face)) < 0 Then Face = 0
End Function

Private Function Same(ByVal A As LongPtr, ByVal B As LongPtr) As Boolean
    Dim x As LongPtr, y As LongPtr
    x = Face(A, S_UNKNOWN): y = Face(B, S_UNKNOWN)
    Same = (x = y And x <> 0)
    If x <> 0 Then Ask x, 2
    If y <> 0 Then Ask y, 2
End Function

Private Sub Has(ByVal What As String, ByVal O As Object)
    Dim s As String, w As Variant, p As LongPtr, r() As String
    For Each w In Array("DataSource " & S_SOURCE, "Listener " & S_LISTENER, "ConnectionPoints " & S_CPC, "ProvideClassInfo {B196B283-BAB4-101A-B69C-00AA00341D07}", _
        "PersistStreamInit {7FD52380-4E07-101B-AE2D-08002B2EC713}", "PersistPropertyBag {37D84F60-42CB-11CE-8135-00AA004BB851}", "SupportErrorInfo {DF0B3D60-548F-101B-8E65-08002B2BD119}")
        r = Split(w, " ")
        p = Face(ObjPtr(O), r(1))
        If p <> 0 Then s = s & r(0) & " ": Ask p, 2
    Next
    p = Face(ObjPtr(O), S_CPC)
    If p <> 0 Then
        Dim g(0 To 3) As Long, c As LongPtr
        CLSIDFromString StrPtr(S_NOTIFY), g(0)
        s = s & "/ FindConnectionPoint(IPropertyNotifySink) " & Hex$(Ask(p, 4, VarPtr(g(0)), VarPtr(c)))
        If c <> 0 Then Ask c, 2
        Ask p, 2
    End If
    Say What & " has: " & s
End Sub

Private Sub Get1(ByVal P As LongPtr, ByVal Name As String, ByVal Iid As String, ByVal What As String, ByVal Give As Object)
    Dim g(0 To 3) As Long, o As LongPtr, hr As Long, s As String, b As LongPtr
    CLSIDFromString StrPtr(Iid), g(0)
    o = -1
    b = SysAllocString(StrPtr(Name))
    hr = Ask(P, 3, b, VarPtr(g(0)), VarPtr(o))
    SysFreeString b
    s = "getDataMember [" & Name & "] as " & What & ": " & Hex$(hr) & ", out " & IIf(o = 0, "0", IIf(o = -1, "untouched", "an object"))
    If o <> 0 And o <> -1 Then
        If Not Give Is Nothing Then s = s & ", the same as given " & Same(o, ObjPtr(Give))
        Ask o, 2
    End If
    Say s
End Sub

Private Function NameAt(ByVal P As LongPtr, ByVal I As Long) As String
    Dim s As LongPtr, hr As Long, t As String
    s = -1
    hr = Ask(P, 4, I, VarPtr(s))
    NameAt = Hex$(hr)
    If s = -1 Then NameAt = NameAt & " untouched": Exit Function
    t = TextAt(s)
    NameAt = NameAt & " " & IIf(s = 0, "[]", t)
End Function

' ---- a listener and a notify sink made by hand: mSink(0) the table
Public Function SQuery(ByVal This As LongPtr, ByVal Iid As LongPtr, ByVal Out As LongPtr) As Long
    CopyMemory ByVal Out, This, 8
End Function
Public Function SAdd(ByVal This As LongPtr) As Long
    mHeld = mHeld + 1: SAdd = 5
End Function
Public Function SRelease(ByVal This As LongPtr) As Long
    mHeld = mHeld - 1: SRelease = 5
End Function
Private Function TextAt(ByVal S As LongPtr) As String
    Dim t As String
    If S = 0 Then TextAt = "null": Exit Function
    t = String$(SysStringLen(S), 0)
    If Len(t) > 0 Then CopyMemory ByVal StrPtr(t), ByVal S, 2 * Len(t)
    TextAt = "[" & t & "]"
End Function
Public Function LChanged(ByVal This As LongPtr, ByVal S As LongPtr) As Long
    Say "    heard dataMemberChanged " & TextAt(S)
End Function
Public Function LAdded(ByVal This As LongPtr, ByVal S As LongPtr) As Long
    Say "    heard dataMemberAdded " & TextAt(S)
End Function
Public Function LRemoved(ByVal This As LongPtr, ByVal S As LongPtr) As Long
    Say "    heard dataMemberRemoved " & TextAt(S)
End Function
Public Function NChanged(ByVal This As LongPtr, ByVal Id As Long) As Long
    Say "    heard OnChanged " & IIf(Id = -1, "-1 (all)", IIf(Id > &H10000, "a number of a member", CStr(Id)))
End Function
Public Function NAsked(ByVal This As LongPtr, ByVal Id As Long) As Long
    Say "    heard OnRequestEdit " & IIf(Id = -1, "-1 (all)", IIf(Id > &H10000, "a number of a member", CStr(Id)))
    NAsked = mAnswer
End Function
Private Function Addr(ByVal A As LongPtr) As LongPtr
    Addr = A
End Function

Private Sub Consumer(ByVal C As Object, ByVal What As String)
    Dim cpc As LongPtr, cp As LongPtr, cook As Long, g(0 To 3) As Long
    Say "== " & What
    cpc = Face(ObjPtr(C), S_CPC)
    If cpc = 0 Then Say "no connection points": Exit Sub
    CLSIDFromString StrPtr(S_NOTIFY), g(0)
    If Ask(cpc, 4, VarPtr(g(0)), VarPtr(cp)) < 0 Then Say "no IPropertyNotifySink": Exit Sub
    mTable(0) = Addr(AddressOf SQuery): mTable(1) = Addr(AddressOf SAdd): mTable(2) = Addr(AddressOf SRelease): mTable(3) = Addr(AddressOf NChanged): mTable(4) = Addr(AddressOf NAsked)
    mSink(0) = VarPtr(mTable(0))
    mHeld = 0
    Say "Advise " & Hex$(Ask(cp, 5, VarPtr(mSink(0)), VarPtr(cook)))
    Say "it holds the sink " & mHeld & " times"
    mAnswer = 0
    Say "Age = 5": C.Age = 5
    mAnswer = 1
    Say "Age = 6, OnRequestEdit answers S_FALSE": C.Age = 6
    mAnswer = 0
    Say "PropertyChanged ""nix""": Say "  " & Try(C, "nix")
    Say "PropertyChanged """"": Say "  " & Try(C, "")
    Say "PropertyChanged without a name": C.TellAll
    Say "CanPropertyChange ""nix"": " & C.May("nix")
    Say "Unadvise " & Hex$(Ask(cp, 6, cook))
    Say "held " & mHeld
    Say "Age = 7, nobody listens": C.Age = 7
    Ask cp, 2: Ask cpc, 2
End Sub

Private Function Try(ByVal C As Object, ByVal N As String) As String
    On Error Resume Next
    C.Tell N
    Try = "error " & Err.Number
End Function

Private Sub Kinds(ByVal What As String, ByVal Give As Object)
    Dim w As Variant, r() As String, s As Src, p As LongPtr
    Say "== " & What
    For Each w In Array("IUnknown " & S_UNKNOWN, "IDispatch " & S_DISPATCH, "_Recordset " & S_RECORDSET, "IRowset " & S_ROWSET, "ADORecordsetConstruction {00000283-0000-0010-8000-00AA006D2EA4}", "IRowPosition {0C733A94-2A1C-11CE-ADE5-00AA0044773D}")
        r = Split(w, " ")
        Set s = New Src
        Set s.Give = Give
        p = Face(ObjPtr(s), S_SOURCE)
        Get1 p, "One", r(1), r(0), Give
        Ask p, 2
    Next
End Sub

Sub Main()
    Dim s As New Src, p As LongPtr, n As Long, rs As Object, pl As New Plain, c1 As New Con1, c2 As New Con2, q As Long
    Say "== what they have"
    Has "Src", s: Has "Con1", c1: Has "Con2", c2: Has "Plain", pl
    p = Face(ObjPtr(s), S_SOURCE)
    Say "== names"
    Say "count " & Hex$(Ask(p, 5, VarPtr(n))) & " " & n
    Say "name 0 " & NameAt(p, 0): Say "name 1 " & NameAt(p, 1): Say "name 2 " & NameAt(p, 2): Say "name -1 " & NameAt(p, -1)
    Ask p, 2
    Set rs = CreateObject("ADODB.Recordset")
    rs.Fields.Append "Name", 200, 20
    Kinds "an own object without anything", pl
    Kinds "Nothing", Nothing
    Kinds "a Recordset that is closed", rs
    rs.Open: rs.AddNew "Name", "Ann": rs.AddNew "Name", "Bob": rs.MoveFirst
    Kinds "a Recordset that is open", rs
    Set s = New Src
    p = Face(ObjPtr(s), S_SOURCE)
    Set s.Give = rs
    Say "== when the event comes"
    Get1 p, "One", S_ROWSET, "IRowset", rs
    Get1 p, "ONE", S_ROWSET, "IRowset", rs
    Get1 p, "Two", S_ROWSET, "IRowset", rs
    Get1 p, "nix", S_ROWSET, "IRowset", rs
    Get1 p, "", S_ROWSET, "IRowset", rs
    Get1 p, vbNullString, S_ROWSET, "IRowset", rs
    Say "after DataMemberChanged one": s.Tell "one"
    Get1 p, "One", S_ROWSET, "IRowset", rs
    Get1 p, "Two", S_ROWSET, "IRowset", rs
    Say "after DataMembers.Add": s.More "Six"
    Get1 p, "One", S_ROWSET, "IRowset", rs
    Say "== the listener"
    mTable(0) = Addr(AddressOf SQuery): mTable(1) = Addr(AddressOf SAdd): mTable(2) = Addr(AddressOf SRelease): mTable(3) = Addr(AddressOf LChanged): mTable(4) = Addr(AddressOf LAdded): mTable(5) = Addr(AddressOf LRemoved)
    mSink(0) = VarPtr(mTable(0))
    mHeld = 0
    Say "add " & Hex$(Ask(p, 6, VarPtr(mSink(0))))
    Say "it holds the listener " & mHeld & " times"
    Say "DataMemberChanged One": s.Tell "One"
    Say "DataMemberChanged nix": s.Tell "nix"
    Say "DataMemberChanged of no name": s.Tell ""
    Say "DataMembers.Add Three": s.More "Three"
    Say "DataMembers.Remove Two": s.Less "Two"
    Say "names " & s.Names
    Say "DataMembers.Clear": s.None
    Say "names " & s.Names
    Say "add again " & Hex$(Ask(p, 6, VarPtr(mSink(0))))
    Say "DataMemberChanged One": s.Tell "One"
    Say "remove " & Hex$(Ask(p, 7, VarPtr(mSink(0))))
    Say "DataMemberChanged One": s.Tell "One"
    Say "held " & mHeld
    Say "remove " & Hex$(Ask(p, 7, VarPtr(mSink(0))))
    Say "remove " & Hex$(Ask(p, 7, VarPtr(mSink(0))))
    Say "DataMemberChanged One": s.Tell "One"
    Say "held after all removes " & mHeld
    Ask p, 6, VarPtr(mSink(0))
    Say "added again: held " & mHeld
    Ask p, 2
    Say "== ADO takes the class as its source"
    Set s = Nothing
    Say "the source is gone: held " & mHeld
    Set s = New Src: Set s.Give = rs
    Dim r2 As Object
    Set r2 = CreateObject("ADODB.Recordset")
    On Error Resume Next
    r2.DataMember = "One"
    Set r2.DataSource = s
    Say "error " & Err.Number & " " & Err.Description
    Say "record " & r2.Fields("Name").Value & " of " & r2.RecordCount
    r2.MoveNext
    Say "after its MoveNext: " & r2.Fields("Name").Value & ", the given one " & rs.Fields("Name").Value
    rs.MoveFirst: rs.MoveNext
    Say "after the given one's: " & r2.Fields("Name").Value & " / " & rs.Fields("Name").Value
    Err.Clear
    On Error GoTo 0
    Consumer c1, "DataBindingBehavior 1"
    Consumer c2, "DataBindingBehavior 2"
    Say "end"
End Sub
