Attribute VB_Name = "ComUse"
' Objects of other programs (COM): what is not in ComCalls (which is compared with VB6): objects that live and die, ByRef arguments of
' scripts, For Each both ways, arrays of all types, Declares with objects, threads. With "mem" it does most of it 3000 times.
Option Explicit

Public Counting As New Mutex     ' (threads make objects at the same time)
Public Made As Long
Public Gone As Long
Private mChecks As Long
Private mFailed As Long
Private mVbs As Object

Private Type GuidParts
    A As LongLong
    B As LongLong
End Type
Private Declare Function CLSIDFromProgID Lib "ole32" (ByVal P As LongPtr, ByRef G As GuidParts) As Long
Private Declare Function CoCreateInstance Lib "ole32" (ByRef Clsid As GuidParts, ByVal Outer As LongPtr, ByVal Ctx As Long, ByRef Iid As GuidParts, _
    ByRef Obj As Any) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal Obj As LongPtr, ByVal Offset As LongPtr, ByVal cc As Long, ByVal Vt As Integer, _
    ByVal N As Long, ByVal Types As LongPtr, ByVal Args As LongPtr, ByVal Result As LongPtr) As Long
Private Declare Function lstrcmpW Lib "kernel32" (ByVal A As LongPtr, ByVal B As LongPtr) As Long
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal S As LongPtr)

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    mChecks = mChecks + 1
    If VarType(Got) = VarType(Want) Then If Got = Want Then Exit Sub
    mFailed = mFailed + 1
    If mFailed < 50 Then Console.WriteLine "FAILED " & What & ": " & TypeName(Got) & " " & Got & ", wanted " & TypeName(Want) & " " & Want
End Sub

' No object of the program is left from the part that ran.
Private Sub Left0(ByVal What As String)
    Check What & ": objects left", CLng(Made - Gone), 0&
End Sub

Public Sub Main()
    Dim i As Long, w As Object
    Console.Show
    Set w = Script()
    If Command$ = "mem" Then
        For i = 1 To 3000
            Call Lives: Call Arrays: Call Loops: Call Values: Call Declared: Call Errors: Scripts w
        Next
        Call Left0("Rounds")
    End If
    Call Lives: Left0 "Lives"
    Call Arrays: Left0 "Arrays"
    Call Loops: Left0 "Loops"
    Call Values: Left0 "Values"
    Call Declared: Left0 "Declared"
    Call Errors: Left0 "Errors"
    Scripts w: Left0 "Scripts"
    Call Numbers: Left0 "Numbers"
    Call Bytes: Left0 "Bytes"
    Call Threads: Left0 "Threads"
    Console.WriteLine mChecks & " checks, " & mFailed & " failed"
End Sub

Private Function Script() As Object
    Set Script = RunScript("function jEach(c){var s='';for(var e=new Enumerator(c);!e.atEnd();e.moveNext())s+=e.item()+';';return s}" & _
        "function jCell(o){o.Cell(3)='set';return o.Cell(3)+o(3)} function jKeep(o){kept=o} function jDrop(){kept=null;CollectGarbage()}" & _
        "function jList(o){return o.List.Count+o.List.Item('k')} function jSum(o){return o.Sum(1,2.5,3)} function jNone(o){return o.Sum()}", True)
    Set mVbs = RunScript("Function vRef(o): Dim x: x = 5: o.Change x: vRef = x: End Function" & vbLf & _
        "Function vText(o): Dim x: x = ""t"": o.Change x: o.Change x: vText = x: End Function" & vbLf & _
        "Function vArr(o): Dim a(2): a(0) = 1: a(1) = ""one"": o.ChangeArray a: vArr = a(1): End Function" & vbLf & _
        "Function vNums(o): Dim a: a = o.Numbers(4): vNums = TypeName(a) & UBound(a): End Function" & vbLf & _
        "Function vMe(o): vMe = CInt(o.Me1 Is o) & TypeName(o): End Function" & vbLf & _
        "Sub vSet(o, x): Set o.Cell(1) = x: End Sub" & vbLf & _
        "Function vEach(o): Dim v: For Each v In o: vEach = vEach & v: Next: End Function" & vbLf & _
        "Function vErr(o): On Error Resume Next: o.Fail 1234: vErr = Err.Number & Err.Source & Err.Description: End Function" & vbLf & _
        "Function vLong(o): On Error Resume Next: Dim x: x = 5: o.ChangeLong x: vLong = Err.Number: Err.Clear: o.ChangeLong (x): vLong = vLong & "","" & Err.Number: End Function" & vbLf & _
        "Function vPlus(o): vPlus = o(1) + 1: End Function" & vbLf & _
        "Function vOpt(o): vOpt = o.Opt(1) & o.Opt(1, , 3) & o.Opt(1, 2): End Function", False)
End Function

Private Sub Lives()
    Dim d As Object, p As ComPart, n As Long, q As Object, v As Variant
    n = Gone
    Set d = CreateObject("Scripting.Dictionary")
    Set p = New ComPart: p.Name = "one"
    Set d("p") = p
    Set p = Nothing: Check "held by the dictionary", CLng(Gone - n), 0&
    Check "its name", d("p").Name, "one"
    Set q = d("p")
    d.RemoveAll: Check "held by q", CLng(Gone - n), 0&
    Set q = Nothing: Check "gone with q", CLng(Gone - n), 1&
    d.Add "x", New ComPart: Check "a temporary", CLng(Gone - n), 1&
    d.Remove "x": Check "gone with Remove", CLng(Gone - n), 2&
    d.Add "y", New ComPart: Set d = Nothing: Check "gone with the dictionary", CLng(Gone - n), 3&
    ' the program's own class by name
    Set p = CreateObject("comuse.COMPART"): p.Name = "own": Check "own class", TypeName(p) & p.Name, "ComPartown"
    Set v = GetObject("", "ComUse.ComPart"): Check "own class, GetObject", TypeOf v Is ComPart, True
    ' a dictionary in the program's object
    Set p.Items = CreateObject("Scripting.Dictionary")
    Set p.Cell(1) = CreateObject("Scripting.Dictionary")
    p.Cell(1).Add "a", 5: Check "p.Cell(1)", p.Cell(1)("a"), 5
    Set q = p.Cell(1): Check "Is", q Is p.Cell(1), True: Check "Is not", q Is p, False: Check "not Nothing", q Is Nothing, False
End Sub

Private Sub Arrays()
    Dim d As Object, X As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    ReDim b(0 To 3) As Byte: b(2) = 200: d("b") = b: X = d("b"): Check "Byte", X(2), CByte(200): Check "Byte()", TypeName(X), "Byte()"
    ReDim n(-1 To 3) As Integer: n(-1) = -5: d("n") = n: X = d("n"): Check "Integer", X(-1), -5: Check "LBound", LBound(X), -1^
    ReDim s(0 To 1, 1 To 2, 0 To 0) As Single: s(1, 2, 0) = 1.5: d("s") = s: X = d("s"): Check "Single", X(1, 2, 0), 1.5!
    ReDim t(0 To 2) As Date: t(1) = #1/2/2003#: d("t") = t: X = d("t"): Check "Date", X(1), #1/2/2003#
    ReDim c(0 To 2) As Currency: c(1) = 1.25: d("c") = c: X = d("c"): Check "Currency", X(1), 1.25@
    ReDim f(0 To 2) As Boolean: f(1) = True: d("f") = f: X = d("f"): Check "Boolean", X(1), True: Check "Boolean 2", X(2), False
    ReDim q(0 To 2) As LongLong: q(1) = 5000000000^: d("q") = q: X = d("q"): Check "LongLong", X(1), 5000000000^
    ReDim m(0 To 2) As Decimal: m(1) = CDec("1.5"): d("m") = m: X = d("m"): Check "Decimal", X(1), CDec("1.5")
    ReDim v(0 To 2) As Variant: v(0) = Array(1, "in"): Set v(1) = New ComPart: d("v") = v: X = d("v")
    Check "nested", X(0)(1), "in": Check "an object", TypeName(X(1)), "ComPart": Check "Empty", IsEmpty(X(2)), True
    ReDim u(1 To 4) As String: For i = 1 To 4: u(i) = String$(i, "x"): Next: d("u") = u: X = d("u"): Check "String", Join(X, ","), "x,xx,xxx,xxxx"
    d("e") = Array(): X = d("e"): Check "no elements", UBound(X), -1^
    Check "Join(Keys)", Join(d.Keys, ""), "bnstcfqmvue"
End Sub

Private Sub Loops()
    Dim d As Object, p As ComPart, k As Variant, s As String, o As Object, v As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    For i = 1 To 5: d.Add "k" & i, i: Next
    For Each k In d: s = s & k: Next: Check "For Each", s, "k1k2k3k4k5"
    s = "": For Each k In d.Items: s = s & k: Next: Check "Items", s, "12345"
    s = "": For Each k In d: If k = "k3" Then Exit For
        s = s & k: Next: Check "Exit For", s, "k1k2"
    ' the program's object gives the dictionary's enumerator
    Set p = New ComPart: Set p.Items = d
    s = "": For Each k In p: s = s & k: Next: Check "through NewEnum", s, "k1k2k3k4k5"
    Set v = p: s = "": For Each k In v: For Each o In Things(): s = s & o.Name: Next: Next: Check "two loops", s, "ababababab"
End Sub

Private Function Things() As Collection
    Dim p As ComPart
    Set Things = New Collection
    Set p = New ComPart: p.Name = "a": Things.Add p
    Set p = New ComPart: p.Name = "b": Things.Add p
End Function

Private Sub Values()
    Dim d As Object, v As Variant, l As Long, s As String, k As Variant, p As ComPart, x As Double
    Set d = CreateObject("Scripting.Dictionary")
    d("n") = 5: d("s") = "text": d("n") = d("n") + 1
    Check "d(n) + 1", d("n"), 6: Check "VarType", VarType(d), 9&: Check "IsObject", IsObject(d), True
    l = d("n"): Check "a Long", l, 6&: s = d("s") & d("n"): Check "&", s, "text6"
    k = "n": d(k) = 7: Check "a Variant as key", d("n"), 7: s = "n": d(s) = 8: Check "a String as key", d(s), 8
    Set v = d: v("w") = 1: v!z = 2: Check "v!z", v!z + v("w"), 3
    With v
        .Item("w") = 9: Check "With", !w, 9
    End With
    Check "IIf", IIf(d.Exists("n"), "yes", "no"), "yes"
    Check "CallByName", CallByName(d, "Exists", VbMethod, "s"), True
    Check "TypeOf", TypeOf d Is ComPart, False: Check "TypeOf Object", TypeOf d Is Object, True: Check "TypeOf Variant", TypeOf v Is Collection, False
    Set p = New ComPart: Set p.Tag = d: Check "p.Tag", p.Tag("n"), 8: Check "TypeName", TypeName(p.Tag), "Dictionary"
    p.Tag("n") = 1: Check "p.Tag(n) =", d("n"), 1
    d.CompareMode = d.CompareMode: x = d.Count: Check "Count", x, 4#
End Sub

Private Sub Errors()
    Dim d As Object, p As ComPart, l As Long, v As Variant, o As Object, c As Collection
    Set d = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    d.Nowhere = 1: Check "438", Err.Number, 438&: Err.Clear
    d.Add "a", 1: d.Add "a", 2: Check "457", Err.Number, 457&: Err.Clear
    Set p = d: Check "13", Err.Number, 13&: Err.Clear
    Set c = d: Check "13 Collection", Err.Number, 13&: Err.Clear
    l = d: Check "450", Err.Number, 450&: Err.Clear
    SyncLock d
        l = 5
    End SyncLock
    Check "SyncLock", Err.Number, 13&: Err.Clear
    Set o = d("a"): Check "Set of a number", Err.Number, 424&: Err.Clear
    For Each v In CreateObject("Scripting.FileSystemObject"): l = 6: Next
    Check "For Each over none", Err.Number <> 0, True: Err.Clear
    Err.Raise 77: l = VarType(d): Check "Err stays", Err.Number, 77&: Err.Clear
    d.Add "u", 1^ * 5000000000^: Check "LongLong", d("u"), 5000000000^
    d.Add "z", CVErr(3): Check "Error", IsError(d("z")), True
End Sub

' COM's own functions, with an object variable for the result.
Private Sub Declared()
    Dim g As GuidParts, i As GuidParts, o As Object, hr As Long
    Dim t(0 To 5) As Integer, a(0 To 5) As LongLong, v(0 To 5) As Variant, k As Long, r As Variant, name As String, names(0 To 1) As LongLong, ids(0 To 1) As Long
    Dim disp(0 To 2) As LongLong, args(0 To 1) As Variant, ei(0 To 7) As LongLong, p As ComPart, nil As GuidParts, param As String, res(0 To 2) As LongLong, un As Long
    hr = CLSIDFromProgID(StrPtr("Scripting.Dictionary"), g): Check "CLSIDFromProgID", hr, 0&
    i.A = &H20400^: i.B = &H46000000000000C0^
    hr = CoCreateInstance(g, 0, 1, i, o): Check "CoCreateInstance", hr, 0&
    o.Add 1, 2: Check "o(1)", o(1), 2
    ' the program's object called as other programs do: GetIDsOfNames(Opt, c), Invoke with the third argument named
    Set p = New ComPart
    name = "OPT": param = "C": names(0) = StrPtr(name): names(1) = StrPtr(param)
    v(0) = VarPtr(nil): v(1) = VarPtr(names(0)): v(2) = 2&: v(3) = 0&: v(4) = VarPtr(ids(0))
    For k = 0 To 4: a(k) = VarPtr(v(k)): t(k) = VarType(v(k)): Next
    hr = DispCallFunc(ObjPtr(p), 40, 4, 3, 5, VarPtr(t(0)), VarPtr(a(0)), VarPtr(r)): Check "GetIDsOfNames", hr, 0&: Check "its value", r, 0&
    Check "the place of c", ids(1), 2&
    args(0) = 5: args(1) = 11: un = ids(1)
    disp(0) = VarPtr(args(0)): disp(1) = VarPtr(un): disp(2) = 2 + 4294967296^
    v(0) = ids(0): v(1) = VarPtr(nil): v(2) = 0&: v(3) = 1: v(4) = VarPtr(disp(0)): v(5) = VarPtr(res(0))
    ReDim t2(0 To 7) As Integer, a2(0 To 7) As LongLong
    Dim v2(0 To 7) As Variant
    For k = 0 To 5: v2(k) = v(k): Next
    v2(6) = VarPtr(ei(0)): v2(7) = 0^
    For k = 0 To 7: a2(k) = VarPtr(v2(k)): t2(k) = VarType(v2(k)): Next
    hr = DispCallFunc(ObjPtr(p), 48, 4, 3, 8, VarPtr(t2(0)), VarPtr(a2(0)), VarPtr(r)): Check "Invoke", hr, 0&: Check "Invoke's value", r, 0&
    Check "11,7,False", res(0) = 8 And lstrcmpW(res(1), StrPtr("11,7,False")) = 0, True: Call SysFreeString(res(1))
    un = 9: hr = DispCallFunc(ObjPtr(p), 48, 4, 3, 8, VarPtr(t2(0)), VarPtr(a2(0)), VarPtr(r)): Check "a wrong number", r <> 0, True
End Sub

Private Sub Scripts(ByVal w As Object)
    Dim p As ComPart, c As Collection, d As Object, n As Long, k As Long
    Set p = New ComPart
    Check "vRef", mVbs.vRef(p), "5!": Check "vText", mVbs.vText(p), "t!!": Check "vArr", mVbs.vArr(p), "changed"
    Check "vNums", mVbs.vNums(p), "Long()4": Check "vMe", mVbs.vMe(p), "-1Object"
    Check "vErr", mVbs.vErr(p), "1234ComPartfailed with 1234": Check "vLong", mVbs.vLong(p), "13,0"
    Check "vOpt", mVbs.vOpt(p), "1,7,True1,7,False1,2,True"
    p.Cell(1) = 4: Check "vPlus", mVbs.vPlus(p), 5
    mVbs.vSet p, p.List: Check "vSet", p.Cell(1) Is p.List, True: p.Cell(1) = 0
    Set d = CreateObject("Scripting.Dictionary"): d("a") = 1: d("b") = 2
    Set p.Items = d: Check "vEach", mVbs.vEach(p), "ab": Check "vEach, a dictionary", mVbs.vEach(d), "ab"
    Set c = New Collection: c.Add 1: c.Add "two", "k": c.Add 3
    Check "vEach, a Collection", mVbs.vEach(c), "1two3"
    Check "jEach, a Collection", w.jEach(c), "1;two;3;": Check "jEach", w.jEach(p), "a;b;"
    Check "jCell", w.jCell(p), "setset"
    p.List.Add "listed", "k": Check "jList", w.jList(p), "1listed"
    Check "jSum", w.jSum(p), 6.5: Check "jNone", w.jNone(p) = 0, True
    ' a script holds an object
    n = Gone
    w.jKeep New ComPart: Check "kept", CLng(Gone - n), 0&
    For k = 1 To 20: w.jDrop: If Gone > n Then Exit For
    Next: Check "dropped", Gone > n, True
End Sub

' Things that need no repeating: WMI has types VB does not.
Private Sub Numbers()
    Dim w As Object, s As Object, n As Long, v As Variant
    Set w = GetObject("winmgmts:")
    For Each s In w.ExecQuery("select Name, NumberOfLogicalProcessors, TotalPhysicalMemory, Domain, Roles from Win32_ComputerSystem")
        n = n + 1
        Check "a number of WMI", s.NumberOfLogicalProcessors >= 1, True
        Check "its type", TypeName(s.NumberOfLogicalProcessors), "Long"
        Check "Name", s.Name, Environ$("COMPUTERNAME")
        Check "an array", UBound(s.Roles) >= 0, True
        Check "Properties_", s.Properties_("Name").Value, s.Name
    Next
    Check "one computer", n, 1&
End Sub

Private Sub Bytes()
    Dim s As Object, b() As Byte, v As Variant, i As Long
    Set s = CreateObject("ADODB.Stream")
    s.Type = 1: s.Open
    ReDim b(0 To 299)
    For i = 0 To 299: b(i) = i And 255: Next
    s.Write b: Check "Size", CLng(s.Size), 300&
    s.Position = 250: v = s.Read(10): Check "Read", TypeName(v) & UBound(v), "Byte()9": Check "v(9)", v(9), CByte(3)
    b = v: Check "b = v", b(5), CByte(255)
    s.Position = 0: s.SetEOS: s.Close: s.Type = 2: s.Charset = "utf-8": s.Open
    s.WriteText "זרו €": s.Position = 0: Check "ReadText", s.ReadText, "זרו €"
    s.Close
End Sub

Private Sub Threads()
    Dim t(1 To 6) As Thread, i As Long
    For i = 1 To 6: Set t(i) = CallNew Worker(i): Next
    For i = 1 To 6
        t(i).Wait: Check "thread " & i, t(i).Result, CLng(1000 * i)
    Next
End Sub

Private Function Worker(ByVal n As Long) As Long
    Dim d As Object, i As Long, p As ComPart, k As Variant, r As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set r = CreateObject("VBScript.RegExp"): r.Pattern = "^x\d+$"
    For i = 1 To 1000
        Set p = New ComPart: p.Name = "x" & i
        Set d(i) = p
    Next
    Set p = Nothing
    For Each k In d.Items
        If r.Test(k.Name) Then Worker = Worker + n
    Next
End Function
