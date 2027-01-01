Attribute VB_Name = "PrintData"
' What the printers share: the list of those that are in a document, for the end of the program.
Option Explicit

Private mFirst As LongLong        ' the first of them (Printer.NextOpen)
Private mLock As LongLong

Public Sub PrintsOpen(ByVal P As Printer)
    PrintAtEnd = AddressOf PrintsEnd
    SysLockEnter mLock
    P.NextOpen = mFirst
    mFirst = ObjPtr(P)
    SysLockLeave mLock
    If ProjectCarried Then JobEnd = AddressOf JobsEnd: JobOpened ObjPtr(P)
End Sub

Public Sub PrintsClosed(ByVal P As Printer)
    Dim a As LongLong, before As LongLong, q As Printer
    SysLockEnter mLock
    a = mFirst
    If ProjectCarried Then
        ' (not counted: another thread may be letting one of them go, which waits here)
        Do While a <> 0 And a <> ObjPtr(P)
            before = a
            MemLongLong(VarPtr(q)) = a
            a = q.NextOpen
        Loop
        If a <> 0 Then If before = 0 Then mFirst = P.NextOpen Else q.NextOpen = P.NextOpen
        MemLongLong(VarPtr(q)) = 0
    Else
        Do While a <> 0 And a <> ObjPtr(P)
            before = a
            a = PrinterAt(a).NextOpen
        Loop
        If a <> 0 Then If before = 0 Then mFirst = P.NextOpen Else PrinterAt(before).NextOpen = P.NextOpen
    End If
    SysLockLeave mLock
    ' (last: another thread may have it after this)
    If ProjectCarried Then JobClosed ObjPtr(P)
End Sub

' (Carry.CarryLeave) The thread ends that has begun this document.
Public Function JobsEnd(ByVal Address As LongLong) As Long
    Dim p As Printer
    On Error Resume Next
    Set p = PrinterAt(Address)
    p.EndDoc
    JobClosed Address
End Function

' The program ends: what is not finished is printed.
Public Function PrintsEnd(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim at As LongLong
    On Error Resume Next
    Do While mFirst <> 0
        at = mFirst
        If ProjectCarried Then JobTaken at
        PrinterAt(at).EndDoc
        If mFirst = at Then Exit Do
    Loop
End Function

Private Function PrinterAt(ByVal Address As LongLong) As Printer
    Dim p As Printer
    MemLongLong(VarPtr(p)) = Address      ' borrowed
    Set PrinterAt = p
    MemLongLong(VarPtr(p)) = 0
End Function

' The name of the font that Windows takes for a name on a device; "" when it does not say.
Public Function FaceOn(ByVal Dc As LongLong, ByVal Given As String) As String
    Dim h As LongLong, old As LongLong, got As String, n As Long
    If Given = "" Then Exit Function
    h = Win32.CreateFontW(-100, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr(Given))
    old = Win32.SelectObject(Dc, h)
    got = Space$(64)
    n = Win32.GetTextFaceW(Dc, 64, StrPtr(got))
    Win32.SelectObject Dc, old
    Win32.DeleteObject h
    If n > 1 Then FaceOn = Strings.Left$(got, n - 1)
End Function
