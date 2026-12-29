Attribute VB_Name = "RuntimeMemory"
Option Explicit
Private Type Rec
    N As Long
    S As String
    D() As Long
End Type
Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (a() As Any) As LongPtr
Private Declare Function VarPtrStr Lib "msvbvm60.dll" Alias "VarPtr" (ByRef s As Any) As LongPtr
Private Declare Sub GetMem1 Lib "msvbvm60" (ByVal a As LongPtr, ByRef v As Any)
Private Declare Sub GetMem2 Lib "msvbvm60" (ByVal a As LongPtr, ByRef v As Integer)
Private Declare Sub GetMem4 Lib "msvbvm60" (ByVal a As LongPtr, ByRef v As Long)
Private Declare Function GetMem8 Lib "MSVBVM60" (ByRef a As Any, ByRef v As Any) As Long
Private Declare Sub PutMem1 Lib "msvbvm60" (ByVal a As LongPtr, ByVal v As Byte)
Private Declare Sub PutMem2 Lib "msvbvm60" (ByVal a As LongPtr, ByVal v As Integer)
Private Declare Sub PutMem4 Lib "msvbvm60.dll" (ByVal a As LongPtr, ByVal v As Long)
Private Declare Sub PutSng Lib "msvbvm60.dll" Alias "PutMem4" (ByVal a As LongPtr, ByVal v As Single)
Private Declare Sub PutMem8 Lib "msvbvm60" (ByVal a As LongPtr, ByVal v As Currency)
Private Declare Sub PutPair Lib "msvbvm60" Alias "PutMem8" (ByVal a As LongPtr, ByVal lo As Long, ByVal hi As Long)
Private Declare Sub GetMemStr Lib "msvbvm60" (ByRef a As Any, ByRef b As Any)
Private Declare Sub PutMemStr Lib "msvbvm60" (ByRef a As Any, ByVal p As LongPtr)
Private Declare Sub SetMemObj Lib "msvbvm60" (ByRef a As Any, ByVal p As LongPtr)
Private Declare Sub GetMemObj Lib "msvbvm60" (ByRef a As Any, ByRef b As Any)
Private Declare Sub PutMemVar Lib "msvbvm60" (ByRef a As Variant, ByRef b As Variant)
Private Declare Sub SetMemVar Lib "msvbvm60" (ByRef a As Variant, ByRef b As Variant)
Private Declare Sub rtcBeep Lib "msvbvm60" ()
Private Fails As Long

Private Sub T(ByVal Name As String, ByVal Ok As Boolean)
    If Not Ok Then Fails = Fails + 1: Console.WriteLine "FAIL " & Name
End Sub

Sub Main()
    Dim a As Long, b As Long, i As Integer, y As Byte, d As Double, e As Double, c As Currency, s As String, z As String
    Dim x() As Long, w(2) As Long, st() As String, r() As Rec, p As LongPtr, f As Single, q As LongLong
    Dim o As Collection, k As Collection, v As Variant, u As Variant
    Console.Show
    a = &H12345678
    GetMem4 VarPtr(a), b: T "g4", b = a
    GetMem2 VarPtr(a), i: T "g2", i = &H5678
    GetMem1 VarPtr(a) + 1, y: T "g1", y = &H56
    d = 1.5
    T "g8", GetMem8(d, e) = 0 And e = 1.5
    PutMem4 VarPtr(a), -5: T "p4", a = -5
    PutMem2 VarPtr(a), 7: T "p2", a = &HFFFF0007
    PutMem1 VarPtr(a) + 3, 0: T "p1", a = &HFF0007
    PutSng VarPtr(f), 2.25: T "ps", f = 2.25
    PutMem8 VarPtr(c), 12.5: T "p8", c = 12.5
    PutPair VarPtr(q), -1, 2: T "pair", q = &H2FFFFFFFF^
    T "arr0", ArrPtr(x) <> 0
    GetMem8 ByVal ArrPtr(x), p: T "arr1", p = 0
    ReDim x(3)
    GetMem8 ByVal ArrPtr(x), p: T "arr2", p <> 0
    T "arr3", ArrPtr(w) <> 0
    ReDim st(1): st(1) = "h" & ChrW(960)
    GetMem8 ByVal ArrPtr(st), p: T "arr4", p <> 0 And st(1) = "h" & ChrW(960)
    ReDim r(1)
    GetMem8 ByVal ArrPtr(r), p: T "arr5", p <> 0
    s = "abc"
    T "vps", VarPtrStr(s) = VarPtr(s)
    GetMemStr s, z: T "gs", z = "abc" And StrPtr(z) <> StrPtr(s)
    PutMemStr z, StrPtr("xy"): T "pstr", z = "xy"
    PutMemStr z, 0: T "pstr0", z = "" And StrPtr(z) <> 0
    Set o = New Collection: o.Add 5
    SetMemObj k, ObjPtr(o): T "so", k Is o
    SetMemObj k, 0: T "so0", k Is Nothing
    GetMemObj o, k: T "go", k(1) = 5
    v = 3: PutMemVar u, v: T "pv", u = 3
    Set v = o: SetMemVar u, v: T "sv", u Is o
    On Error Resume Next
    SetMemVar u, 5: Console.WriteLine "sv5 " & Err.Number
    Err.Clear
    rtcBeep: Console.WriteLine "beep " & Err.Number & " " & Err.Description
    Console.WriteLine "fails " & Fails
End Sub
