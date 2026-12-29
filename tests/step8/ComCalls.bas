Attribute VB_Name = "ComCalls"
' Objects of other programs (COM), late bound: compiled by VB6 (m133) and by UBE, whose output is compared.
Option Explicit

Private Declare Function GetActiveWindow Lib "user32" () As Long

Private Sub Dict()
    Dim d As Object, X As Variant, t As ComThing, k As Variant, v As Variant, s As String, p As Object, e As Object, i As Long, dt As Date, b As Boolean
    On Error Resume Next
    Note "Dictionary"
    Err.Clear: X = Empty: Set d = CreateObject("Scripting.Dictionary"): R "CreateObject", TypeName(d)
    Err.Clear: X = Empty: X = VarType(d): R "VarType(d)", X
    Err.Clear: d.Add "a", 1: R "d.Add", d.Count
    Err.Clear: d.Add "b", "two": R "d.Add b", d.Count
    Err.Clear: d.Add "a", 3: R "d.Add a again", d.Count
    Err.Clear: X = Empty: X = d("a"): R "d(a)", X
    Err.Clear: X = Empty: X = d!z9: R "d!z9", X
    Err.Clear: X = Empty: X = d.Item("b"): R "d.Item(b)", X
    Err.Clear: d("c") = 3.5: R "d(c) =", d("c")
    Err.Clear: d!e = #1/2/2020#: R "d!e =", d("e")
    Err.Clear: d.Item("f") = True: R "d.Item(f) =", d("f")
    Err.Clear: d("g") = CCur("1.25"): R "Currency", d("g")
    Err.Clear: d("h") = CDec("12345678901234567890.5"): R "Decimal", d("h")
    Err.Clear: d("i") = CByte(7): R "Byte", d("i")
    Err.Clear: d("j") = CSng(1.5): R "Single", d("j")
    Err.Clear: d("k") = Null: R "Null", d("k")
    Err.Clear: d("l") = Empty: R "Empty", d("l")
    Err.Clear: d("m") = "": R "an empty text", d("m")
    Err.Clear: d("n") = CVErr(5): R "CVErr", d("n")
    Err.Clear: X = Empty: X = d.Exists("a"): R "Exists a", X
    Err.Clear: X = Empty: X = d.Exists("zz"): R "Exists zz", X
    Err.Clear: X = Empty: X = d.Exists(1): R "Exists 1", X
    Err.Clear: d.Key("a") = "aa": R "d.Key(a) =", d.Exists("aa")
    Err.Clear: X = d.Keys: R "Keys", X(0) & X(1) & UBound(X) & TypeName(X)
    Err.Clear: X = Empty: X = d.Items()(1): R "Items()(1)", X
    Err.Clear: X = "": For Each k In d: X = X & k: Next: R "For Each", X
    Err.Clear: X = Empty: X = d.Nowhere: R "d.Nowhere", X
    Err.Clear: X = Empty: X = d.Add("only"): R "d.Add with one", X
    Err.Clear: d.Add 1, 2, 3: R "d.Add with three", d.Count
    Err.Clear: d.Add Item:=5, Key:="named": R "d.Add named", d("named")
    Err.Clear: d.Add Nix:=5, Key:="named2": R "d.Add wrong name", d.Count
    Err.Clear: d.Count = 5: R "d.Count =", d.Count
    Err.Clear: d.Remove "nothing there": R "d.Remove", d.Count
    Err.Clear: d.CompareMode = 1: R "d.CompareMode = 1", d.CompareMode
    Err.Clear: X = Empty: X = d: R "X = d", X
    Err.Clear: X = Empty: X = d + 1: R "d + 1", X
    Note "objects in it"
    Set t = New ComThing: t.Name = "mine"
    Err.Clear: Set d("t") = t: R "Set d(t) =", d("t").Name
    Err.Clear: X = Empty: X = d("t") Is t: R "Is", X
    Err.Clear: d("t").Name = "changed": R "d(t).Name =", t.Name
    Err.Clear: X = Empty: X = TypeName(d("t")): R "TypeName", X
    Err.Clear: Set e = CreateObject("Scripting.Dictionary"): Set d("e2") = e: e.Add 1, "one": R "nested", d("e2")(1)
    Err.Clear: X = Empty: X = (d("e2") Is e): R "nested Is", X
    Err.Clear: X = Empty: X = (d Is e): R "d Is e", X
    Err.Clear: d("t2") = t: R "d(t2) = t", d("t2")
    Err.Clear: d("nothing") = Empty: Set d("nothing") = Nothing: R "Nothing", d("nothing")
    Err.Clear: Set t = d("t"): R "Set t = d(t)", t.Name
    Err.Clear: Set t = d("e2"): R "Set t = d(e2)", t.Name
    Err.Clear: Set t = d: R "Set t = d", t.Name
    Err.Clear: X = Empty: X = TypeOf d Is ComThing: R "TypeOf d Is ComThing", X
    Err.Clear: X = Empty: X = TypeOf d Is Object: R "TypeOf d Is Object", X
    Note "arrays in it"
    Err.Clear: d("arr") = Array(1, "x", 2.5): R "Array", d("arr")(1)
    X = d("arr"): Err.Clear: R "LBound, UBound", LBound(X) & UBound(X)
    ReDim l(1 To 2, 0 To 1) As Long: l(2, 1) = 77
    Err.Clear: d("l2") = l: X = d("l2"): R "Longs", X(2, 1) & TypeName(X) & LBound(X, 1) & UBound(X, 2)
    ReDim st(0 To 1) As String: st(1) = "text"
    Err.Clear: d("s2") = st: X = d("s2"): R "Strings", X(1) & "|" & X(0) & "|" & TypeName(X)
    ReDim ob(0 To 1) As Object: Set ob(1) = t
    Err.Clear: d("o2") = ob: X = d("o2"): R "Objects", X(1).Name & TypeName(X)
    Note "Variants"
    Set v = d
    Err.Clear: X = Empty: X = v("b"): R "v(b)", X
    Err.Clear: v("v") = 1: R "v(v) =", d("v")
    Err.Clear: X = Empty: X = v.Count > 5: R "v.Count", X
    Err.Clear: X = 0: For Each k In v: X = X + 1: Next: R "For Each in v", X = d.Count
    With d
        Err.Clear: .Item("w") = 5: R "With", !w
    End With
    s = "b": Err.Clear: X = Empty: X = d(s): R "d(s)", X
    k = "b": Err.Clear: X = Empty: X = d(k): R "d(k)", X
    i = 3: dt = #5/6/2021#: b = True
    d(i) = i: d(dt) = dt: d(b) = b
    Err.Clear: X = Empty: X = d(3): R "d(3)", X
    Err.Clear: X = Empty: X = d(dt): R "d(dt)", X
    Err.Clear: X = Empty: X = d(True): R "d(True)", X
    Err.Clear: X = Empty: X = CallByName(d, "Item", VbGet, "b"): R "CallByName", X
    Err.Clear: CallByName d, "Item", VbLet, "b", "by name": R "CallByName, Let", d("b")
    Err.Clear: CallByName d, "RemoveAll", VbMethod: R "CallByName, method", d.Count
    Err.Clear: X = Empty: X = CallByName(d, "Nix", VbGet): R "CallByName, Nix", X
    Set d = Nothing
    Err.Clear: X = Empty: X = d.Count: R "Nothing.Count", X
End Sub

Private Sub Files()
    Dim f As Object, X As Variant, g As Object, ts As Object
    On Error Resume Next
    Note "FileSystemObject"
    Set f = CreateObject("Scripting.FileSystemObject")
    Err.Clear: X = Empty: X = TypeName(f): R "TypeName", X
    Err.Clear: X = Empty: X = f.BuildPath("c:\a", "b.txt"): R "BuildPath", X
    Err.Clear: X = Empty: X = f.GetExtensionName("c:\a\b.txt"): R "GetExtensionName", X
    Err.Clear: X = Empty: X = f.FileExists("c:\no such\file"): R "FileExists", X
    Err.Clear: Set g = f.GetFile("c:\no such\file"): R "GetFile", 0: Rem the error
    Err.Clear: f.GetFile "c:\no such\file": X = Err.Source & "|" & Err.HelpContext: Err.Clear: R "its Source", X
    Err.Clear: X = Empty: X = f.GetFolder("c:\windows").Name: R "GetFolder", X
    Err.Clear: X = Empty: X = f.GetFolder("c:\windows"): R "its default", X
    Err.Clear: X = Empty: X = f.GetFolder("c:\windows").Files.Count > 3: R "Files.Count", X
    Err.Clear: X = 0: For Each g In f.GetFolder("c:\windows").SubFolders: If LCase$(g.Name) = "system32" Then X = X + 1
    Next: R "For Each", X
    Err.Clear: Set ts = f.OpenTextFile("c:\no such\file", 1): R "OpenTextFile", 0
    Err.Clear: X = Empty: X = f.Drives("C").DriveLetter: R "Drives(C)", X
End Sub

Private Sub Regs()
    Dim re As Object, m As Object, X As Variant, ms As Object
    On Error Resume Next
    Note "RegExp"
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True: re.IgnoreCase = 1
    Err.Clear: re.Pattern = "(\w)(\d+)": R "Pattern", re.Pattern
    Err.Clear: X = Empty: X = re.Test("abc123"): R "Test", X
    Err.Clear: X = Empty: X = re.Replace("a1 b22 c333", "$2$1"): R "Replace", X
    Err.Clear: X = Empty: Set ms = re.Execute("a1 b22 c333"): R "Execute", ms.Count
    Err.Clear: X = "": For Each m In ms: X = X & m.Value & "," & m.FirstIndex & "," & m.SubMatches(1) & " ": Next: R "matches", X
    Err.Clear: X = Empty: X = ms(1): R "ms(1)", X
    Err.Clear: X = Empty: X = ms(1).Length: R "ms(1).Length", X
    Err.Clear: X = Empty: X = ms(9): R "ms(9)", X
    Err.Clear: re.Pattern = "(": X = re.Test("a"): R "a wrong pattern", X
End Sub

' JScript in a web page object: it calls the program's own object by name.
Private Sub Scripts()
    Dim doc As Object, w As Object, X As Variant, t As ComThing, o As Object, l As Long, s As String, v As Variant
    On Error Resume Next
    Note "JScript"
    Err.Clear: Set doc = CreateObject("htmlfile"): R "htmlfile", TypeName(doc)
    Set w = doc.parentWindow
    Err.Clear: w.execScript "function jsTwice(o,n){return o.Twice(n)} function jsName(o){return o.Name} function jsSetName(o,s){o.Name=s; return o.Name}", "JScript": R "execScript", 1
    w.execScript "function jsCell(o,i){return o.Cell(i)} function jsDflt(o){return ''+o} function jsNone(o){return o.Nowhere(1)} function jsTyp(x){return typeof x}", "JScript"
    w.execScript "function jsFail(o){try{o.Fail(1000)}catch(e){return e.number+'|'+e.description}} function jsSelf(o){return o.Self()===o.Self()}", "JScript"
    w.execScript "function jsOpt(o){return o.Opt(1)+o.Opt(1,2)+o.Opt(1,2,'x')} function jsMany(o){return o.Many(1,2,'3',4.5)} function jsFew(o){try{o.Twice()}catch(e){return e.number+'|'+e.description}}", "JScript"
    w.execScript "function jsWrong(o){try{o.Twice('abc')}catch(e){return e.number+'|'+e.description}} function jsGiveBack(o){return o} function jsSums(o){var s=0;for(var i=0;i<1000;i++)s+=o.Twice(i);return s}", "JScript"
    w.execScript "function jsMany2(o){try{o.Twice(1,2)}catch(e){return e.number+'|'+e.description}} function jsSet3(o){o.Any1=[1,2]; return typeof o.Any1} function jsKinds(o){return o.Kind(1)+o.Kind('s')+o.Kind(1.5)+o.Kind(true)+o.Kind(null)+o.Kind(undefined)+o.Kind(o)}", "JScript"
    Set t = New ComThing: t.Name = "thing"
    Err.Clear: X = Empty: X = w.jsTwice(t, 21): R "o.Twice", X
    Err.Clear: X = Empty: X = w.jsName(t): R "o.Name", X
    Err.Clear: X = Empty: X = w.jsSetName(t, "new"): R "o.Name =", X & t.Name
    Err.Clear: X = Empty: X = w.jsCell(t, 2): R "o.Cell", X
    Err.Clear: X = Empty: X = w.jsDflt(t): R "default", X
    Err.Clear: X = Empty: X = w.jsNone(t): R "o.Nowhere", X
    Err.Clear: X = Empty: X = w.jsFail(t): R "o.Fail", X
    Err.Clear: X = Empty: X = w.jsSelf(t): R "o.Self", X
    Err.Clear: X = Empty: X = w.jsOpt(t): R "o.Opt", X
    Err.Clear: X = Empty: X = w.jsMany(t): R "o.Many", X
    Err.Clear: X = Empty: X = w.jsFew(t): R "too few", X
    Err.Clear: X = Empty: X = w.jsMany2(t): R "too many", X
    Err.Clear: X = Empty: X = w.jsWrong(t): R "wrong type", X
    Err.Clear: X = Empty: X = w.jsKinds(t): R "o.Kind", X
    Err.Clear: X = Empty: X = w.jsSet3(t): R "o.Any1 = a JScript object", X
    Err.Clear: X = Empty: X = TypeName(t.Any1): R "TypeName of it", X
    Err.Clear: X = Empty: X = t.Any1.length: R "its length", X
    Err.Clear: Set o = w.jsGiveBack(t): X = o Is t: R "back again", X
    Err.Clear: X = Empty: X = w.jsSums(t): R "1000 calls", X
    Err.Clear: X = Empty: X = w.jsTyp(5) & w.jsTyp("s") & w.jsTyp(Nothing) & w.jsTyp(t) & w.jsTyp(Empty) & w.jsTyp(Null) & w.jsTyp(True): R "typeof", X
End Sub

Private Sub Creating()
    Dim o As Object, X As Variant
    On Error Resume Next
    Note "CreateObject, GetObject"
    Err.Clear: Set o = CreateObject("No.Such.Class"): R "No.Such.Class", 0
    Err.Clear: Set o = CreateObject(""): R "an empty name", 0
    Err.Clear: Set o = CreateObject("{EE09B103-97E0-11CF-978F-00A02463E06F}"): R "a CLSID", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = CreateObject("new:{EE09B103-97E0-11CF-978F-00A02463E06F}"): R "a moniker", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject("new:{EE09B103-97E0-11CF-978F-00A02463E06F}"): R "GetObject, a moniker", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject("", "Scripting.Dictionary"): R "GetObject("""", class)", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject(, "Scripting.Dictionary"): R "GetObject(, class)", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject(, "No.Such.Class"): R "GetObject(, no class)", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject("c:\no such\file.xyz"): R "GetObject(no file)", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject("c:\no such\file.xyz", "Scripting.Dictionary"): R "GetObject(no file, class)", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject(): R "GetObject()", TypeName(o)
    Err.Clear: Set o = Nothing: Set o = GetObject("winmgmts:"): R "GetObject(winmgmts:)", TypeName(o)
    Err.Clear: X = "": X = CreateObject("Scripting.Dictionary").Count: R "a temporary", X
End Sub

Public Sub Main()
    OpenReport
    Dict
    Files
    Regs
    Scripts
    Creating
    CloseReport
End Sub
