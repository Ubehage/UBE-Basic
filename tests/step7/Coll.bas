Attribute VB_Name = "Coll"
' The Collection. VB6 and UBE compile this same file (vb6-lang/measure/m120-collection holds VB6's output).
Option Explicit

Private Type Pt
    X As Long
End Type
Private mFn As Collection
Private mCalls As Long

Private Function All(ByVal C As Collection) As String
    Dim i As Long
    For i = 1 To C.Count
        If IsObject(C(i)) Then All = All & "obj " Else All = All & C(i) & " "
    Next
    All = All & "(" & C.Count & ")"
End Function

Private Function Three() As Collection
    Set Three = New Collection
    Three.Add "a", "ka": Three.Add "b", "kb": Three.Add "c", "kc"
End Function

Private Property Get Store() As Collection
    mCalls = mCalls + 1
    If mFn Is Nothing Then Set mFn = Three
    Set Store = mFn
End Property

Private Sub Change(ByRef V As Variant)
    V = "changed"
End Sub

Private Sub Adding()
    Dim c As Collection, X As Variant, i As Long
    On Error Resume Next
    Note "Add"
    Set c = Three
    c.Add "d": R "Add at the end", All(c)
    c.Add "0", , 1: R "Before 1", All(c)
    c.Add "z", , , 5: R "After 5", All(c)
    c.Add "m", "km", "kb": R "Before kb", All(c)
    c.Add "n", After:="KM": R "After KM", All(c)
    c.Add Item:="o", Key:="ko", Before:=c.Count: R "Before Count", All(c)
    Err.Clear: X = Empty: c.Add "x", , 1, 2: R "both", X
    Err.Clear: X = Empty: c.Add "x", , 0: R "Before 0", X
    Err.Clear: X = Empty: c.Add "x", , c.Count + 1: R "Before Count + 1", X
    Err.Clear: X = Empty: c.Add "x", , , 0: R "After 0", X
    Err.Clear: X = Empty: c.Add "x", , , c.Count + 1: R "After Count + 1", X
    Err.Clear: X = Empty: c.Add "x", , "nokey": R "Before nokey", X
    Err.Clear: X = Empty: c.Add "x", "ka": R "key again", X
    Err.Clear: X = Empty: c.Add "x", "KA", 99: R "key again, Before 99", X
    Err.Clear: X = Empty: c.Add "x", "new1", 99: R "new key, Before 99", X
    Err.Clear: X = Empty: X = c("new1"): R "is new1 there", X
    Err.Clear: X = Empty: c.Add "x", Null: R "key Null", X
    Err.Clear: X = Empty: c.Add "x", Empty: R "key Empty", X
    Err.Clear: X = Empty: c.Add "x", , Null: R "Before Null", X
    Err.Clear: X = Empty: c.Add "x", , Empty: R "Before Empty", X
    Err.Clear: X = Empty: c.Add "x", , "": R "Before empty text", X
    Err.Clear: X = Empty: c.Add "x", , "1": R "Before text 1", X
    Err.Clear: c.Add "half", , 2.5: R "Before 2.5", All(c)
    Err.Clear: c.Add "true", , True: R "Before True", All(c)
    Err.Clear: X = Empty: X = c.Count: R "Count", X
    Set c = New Collection
    Err.Clear: X = Empty: c.Add "x", , 1: R "Before 1 in an empty one", X
    Err.Clear: X = Empty: c.Add "x", , "k": R "Before k in an empty one", X
    Err.Clear: X = Empty: X = c.Count: R "Count", X
End Sub

Private Sub Items()
    Dim c As Collection, X As Variant, a(0 To 2) As Long, s As String, V As Variant, o As Collection, k As String, d As Date
    On Error Resume Next
    Note "Item"
    Set c = Three
    Err.Clear: X = Empty: X = c(1): R "c(1)", X
    Err.Clear: X = Empty: X = c("KB"): R "c(KB)", X
    Err.Clear: X = Empty: X = c!kc: R "c!kc", X
    Err.Clear: X = Empty: X = c![ka]: R "c![ka]", X
    Err.Clear: X = Empty: X = c.Item(3): R "c.Item(3)", X
    Err.Clear: X = Empty: X = c.Item(Index:=2): R "c.Item(Index:=2)", X
    Err.Clear: X = Empty: X = c(2.5): R "c(2.5)", X
    Err.Clear: X = Empty: X = c(3.5): R "c(3.5)", X
    Err.Clear: X = Empty: X = c(0): R "c(0)", X
    Err.Clear: X = Empty: X = c(4): R "c(4)", X
    Err.Clear: X = Empty: X = c(-1): R "c(-1)", X
    Err.Clear: X = Empty: X = c("nokey"): R "c(nokey)", X
    Err.Clear: X = Empty: X = c("1"): R "c(text 1)", X
    Err.Clear: X = Empty: X = c(Null): R "c(Null)", X
    Err.Clear: X = Empty: X = c(Empty): R "c(Empty)", X
    Err.Clear: X = Empty: X = c(True): R "c(True)", X
    Err.Clear: X = Empty: X = c(CVErr(2)): R "c(CVErr(2))", X
    Err.Clear: X = Empty: X = c(a): R "c(array)", X
    Err.Clear: X = Empty: X = c(CByte(2)): R "c(CByte(2))", X
    Err.Clear: X = Empty: X = c(CDec(2)): R "c(CDec(2))", X
    d = 2: Err.Clear: X = Empty: X = c(d): R "c(a Date 2)", X
    V = "kb": Err.Clear: X = Empty: X = c(V): R "c(Variant kb)", X
    k = "kb": Err.Clear: X = Empty: X = c(k): R "c(String kb)", X
    Err.Clear: X = Empty: X = c(c): R "c(c)", X
    Err.Clear: X = Empty: X = (c(1) = "a"): R "c(1) = a", X
    Err.Clear: X = Empty: X = c(1) & c("kb") & c!kc & Len(c(1)): R "joined", X
    X = Store(2) & Store.Item(3) & Store!ka & mCalls: R "Store(2) & Store.Item(3) & Store!ka", X
    With c
        Err.Clear: X = Empty: X = !ka & .Item(2) & .Count: R "With", X
    End With
    Change c(1): R "after Change c(1)", All(c)
    V = "v": c.Add V: V = "w": R "a copy of V", c(4)
    a(1) = 5: c.Add a: a(1) = 6: X = c(5): R "a copy of the array", X(1)
    c.Add c, "self": R "TypeName of an object", TypeName(c("self"))
    Err.Clear: X = Empty: X = c("self"): R "an object by Let", X
    Err.Clear: Set o = c("self"): R "Set o = c(self)", (o Is c)
    Err.Clear: X = Empty: Set X = c(1): R "Set X = c(1)", X
    c.Remove "self"
    c.Add Empty: c.Add Null: c.Add Nothing: c.Add CVErr(7)
    R "Empty", IsEmpty(c(6)): R "Null", IsNull(c(7)): R "Nothing", c(8) Is Nothing: R "Error", c(9)
    Err.Clear: X = Empty: s = c(7): R "String = Null item", s
    Set o = Nothing
    Err.Clear: X = Empty: X = o(1): R "Nothing(1)", X
    Err.Clear: X = Empty: X = o.Count: R "Nothing.Count", X
    R "TypeName", TypeName(c)
    X = c.Count: R "Count", X
End Sub

Private Sub Removing()
    Dim c As Collection, X As Variant
    On Error Resume Next
    Note "Remove"
    Set c = Three
    Err.Clear: c.Remove 2: R "Remove 2", All(c)
    Err.Clear: X = Empty: X = c("kb"): R "c(kb)", X
    Err.Clear: X = Empty: X = c("kc"): R "c(kc)", X
    Err.Clear: c.Remove "KC": R "Remove KC", All(c)
    Err.Clear: X = Empty: c.Remove 2: R "Remove 2", X
    Err.Clear: X = Empty: c.Remove 0: R "Remove 0", X
    Err.Clear: X = Empty: c.Remove "kc": R "Remove kc", X
    Err.Clear: c.Remove 1: R "Remove 1", All(c)
    Err.Clear: X = Empty: c.Remove 1: R "Remove 1 of none", X
    Err.Clear: X = Empty: X = c(1): R "c(1) of none", X
    Err.Clear: c.Add "a", "ka": R "Add again", All(c)
End Sub

Private Sub Loops()
    Dim c As Collection, V As Variant, s As String, n As Long, o As Collection, W As Variant, d As Collection
    On Error Resume Next
    Note "For Each"
    Set c = Three: s = ""
    For Each V In c: s = s & V: Next
    R "all", s: R "V after the loop", V
    Set o = New Collection
    For Each V In o: s = s & "?": Next
    R "none", s: R "V after the loop", V
    s = "": n = 0
    For Each V In c
        s = s & V: n = n + 1
        If V = "c" Then c.Add "d"
        If n > 9 Then Exit For
    Next
    R "Add at the end while on the last one", s
    Set c = Three: s = "": n = 0
    For Each V In c
        s = s & V: n = n + 1
        If V = "a" Then c.Add "a2", , , 1
        If n > 9 Then Exit For
    Next
    R "Add after the current one", s
    Set c = Three: s = "": n = 0
    For Each V In c
        s = s & V: n = n + 1
        If V = "b" Then c.Add "b0", , 2
        If n > 9 Then Exit For
    Next
    R "Add before the current one", s
    Set c = Three: s = ""
    For Each V In c
        s = s & V: c.Remove 1
    Next
    R "Remove each while on it", s & c.Count
    Set c = Three: s = ""
    For Each V In c
        s = s & V: If V = "c" Then c.Remove "kc": c.Add "d"
    Next
    R "Remove the last one while on it, then Add", s
    Set c = Three: s = ""
    For Each V In c
        s = s & V: If V = "b" Then c.Remove "kb": c.Add "B", , 2
    Next
    R "Remove b while on it, then Add before c", s
    Set c = Three: s = ""
    For Each V In c
        s = s & V: If V = "b" Then c.Remove "ka": c.Remove "kb"
    Next
    R "Remove a and b while on b", s
    Set c = Three: s = ""
    For Each V In c
        s = s & V: Set c = New Collection
    Next
    R "c changed in the loop", s
    Set c = Three: s = ""
    For Each V In c
        For Each W In c: s = s & V & W & " ": Next
    Next
    R "two loops", s
    Set c = Three: s = ""
    For Each V In Three
        V = V & "!": s = s & V
    Next
    R "a function's result", s
    Set c = New Collection: c.Add Three: c.Add New Collection: s = ""
    For Each o In c: s = s & o.Count & " ": Next
    R "objects", s: R "o after the loop", o
    c.Add "text": s = ""
    Err.Clear
    For Each o In c: s = s & "x": n = Err.Number: Next
    R "a text among them", s
    Set d = Nothing: s = "": Err.Clear
    For Each V In d: s = s & "x": Next
    R "Nothing", s
    s = ""
    For Each V In Three
        s = s & V: If V = "b" Then Exit For
    Next
    R "Exit For", s & V
End Sub

Public Sub Main()
    On Error Resume Next
    OpenReport
    Adding
    Items
    Removing
    Loops
    CloseReport
End Sub
