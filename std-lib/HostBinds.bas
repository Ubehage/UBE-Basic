Attribute VB_Name = "HostBinds"
' The properties of an ActiveX control that can show a field of a record (compiler/DESIGN.md "Data binding"): its type information names them, and it
' tells when one has changed (IPropertyNotifySink). Only programs that bind such a control have this.
Option Explicit

Private Const TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^
Private Const NOTIFY_LO As LongLong = &H101AEFF19BFBBC02^     ' IPropertyNotifySink
Private Const NOTIFY_HI As LongLong = &H071D3400AA00ED84^
Private Const E_NOINTERFACE As Long = &H80004002

Private mTable(0 To 4) As LongLong

' "name|name|" of the control with the IDispatch Disp, the default one first.
Public Function BindableOf(ByVal Disp As LongLong) As String
    Dim t As LongLong, a As LongLong, f As LongLong, i As Long, n As Long, id As Long, flags As Long, kind As Long, name As String, hr As Long
    If Disp = 0 Then Exit Function
    If ComCall(Disp, 4, 0, 0, VarPtr(t)) < 0 Or t = 0 Then Exit Function
    If ComCall(t, 3, VarPtr(a)) >= 0 Then
        n = MemInteger(a + 48)
        For i = 0 To n - 1
            If ComCall(t, 5, i, VarPtr(f)) >= 0 Then
                id = MemLong(f): kind = MemLong(f + 28): flags = MemInteger(f + 80)
                hr = ComCall(t, 20, f)
                If kind = 2 Then One t, id, flags, BindableOf                              ' INVOKE_PROPERTYGET
            End If
        Next
        n = MemInteger(a + 50)
        For i = 0 To n - 1
            If ComCall(t, 6, i, VarPtr(f)) >= 0 Then
                id = MemLong(f): flags = MemInteger(f + 56)
                hr = ComCall(t, 21, f)
                One t, id, flags, BindableOf
            End If
        Next
        hr = ComCall(t, 19, a)
    End If
    ObjRelease t
End Function

' (FUNCFLAG_FBINDABLE is 4, FUNCFLAG_FDEFAULTBIND &H20.)
Private Sub One(ByVal T As LongLong, ByVal Id As Long, ByVal Flags As Long, ByRef Names As String)
    Dim s As LongLong, name As String
    If (Flags And 4) = 0 Then Exit Sub
    If ComCall(T, 12, Id, VarPtr(s), 0, 0, 0) < 0 Or s = 0 Then Exit Sub
    name = StrTake(OwnText(s))
    SysFreeString s
    If InStr(1, "|" & Names, "|" & name & "|", vbTextCompare) > 0 Then Exit Sub
    If (Flags And &H20) <> 0 Then Names = name & "|" & Names Else Names = Names & name & "|"
End Sub

' The number of its member Name, as the control itself says it.
Public Function NumberOf(ByVal Disp As LongLong, ByVal Name As String) As Long
    Dim g As Guid, at As LongLong
    at = StrPtr(Name)
    If Disp = 0 Then Exit Function
    If ComCall(Disp, 5, VarPtr(g), VarPtr(at), 1, SysTextLcid(), VarPtr(NumberOf)) < 0 Then NumberOf = 0
End Function

' ---------------------------------------------------------------- what the control tells
' The object that it calls: +0 the table, +8 the count, +16 the HostControl or the Binding (0: over), +24 the connection point, +32 its cookie,
' +40 what is told of a change (HostHears, BindingHears).

Public Function NoteNew(ByVal Host As LongLong, ByVal Obj As LongLong, ByVal Hears As LongPtr) As LongLong
    Dim g As Guid, c As LongLong, p As LongLong
    g.Lo = &H101ABAB4B196B284^: g.Hi = CP_TAIL                                              ' IConnectionPointContainer
    c = SysComQuery(Obj, VarPtr(g))
    If c = 0 Then Exit Function
    g.Lo = NOTIFY_LO: g.Hi = NOTIFY_HI
    If ComCall(c, 4, VarPtr(g), VarPtr(p)) < 0 Then p = 0
    ObjRelease c
    If p = 0 Then Exit Function
    mTable(0) = AddressOf NoQuery: mTable(1) = AddressOf EnumAddRef: mTable(2) = AddressOf NoRelease
    mTable(3) = AddressOf NoChanged: mTable(4) = AddressOf NoAsked
    NoteNew = MemAlloc(48)
    MemLongLong(NoteNew + 40) = Hears
    MemLongLong(NoteNew) = VarPtr(mTable(0))
    MemLongLong(NoteNew + 8) = 1
    MemLongLong(NoteNew + 16) = Host
    MemLongLong(NoteNew + 24) = p
    If ComCall(p, 5, NoteNew, NoteNew + 32) < 0 Then MemLong(NoteNew + 32) = 0
End Function

Public Sub NoteEnd(ByVal Note As LongLong)
    Dim k As Long
    MemLongLong(Note + 16) = 0
    If MemLong(Note + 32) <> 0 Then k = ComCall(MemLongLong(Note + 24), 6, MemLong(Note + 32))
    ObjRelease MemLongLong(Note + 24)
    k = NoRelease(Note)
End Sub

Public Function NoRelease(ByVal This As LongLong) As Long
    NoRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If NoRelease = 0 Then MemFree This
End Function

Public Function NoQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    If Not (MemLongLong(Iid) = 0 And MemLongLong(Iid + 8) = TAIL) Then
        If MemLongLong(Iid) <> NOTIFY_LO Or MemLongLong(Iid + 8) <> NOTIFY_HI Then NoQuery = E_NOINTERFACE: Exit Function
    End If
    MemLongLong(Out) = This
    NoQuery = EnumAddRef(This) And 0
End Function

Public Function NoChanged(ByVal This As LongLong, ByVal Id As Long) As Long
    If MemLongLong(This + 16) <> 0 Then NoChanged = ComCall(MemLongLong(This + 40), -1, MemLongLong(This + 16), Id)
End Function

Public Function HostHears(ByVal Host As LongLong, ByVal Id As Long) As Long
    Dim h As HostControl
    Set h = VisualAt(Host)
    On Error GoTo Failed
    h.IdChanged Id
Failed:
End Function

Public Function BindingHears(ByVal At As LongLong, ByVal Id As Long) As Long
    Dim b As Binding
    ObjAddRef At
    MemLongLong(VarPtr(b)) = At
    On Error GoTo Failed
    b.Heard Id
Failed:
End Function

Public Function NoAsked(ByVal This As LongLong, ByVal Id As Long) As Long
End Function
