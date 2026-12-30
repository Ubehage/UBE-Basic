Attribute VB_Name = "PersistMain"
' Objects of classes with Persistable = 1 in a PropertyBag. The classes are the program's own (Own.vbp) or a component's (UseDll.ube, UseFar.ube).
Option Explicit

#If Dirty And Win32 Then
' What a container asks: IPersistStreamInit::IsDirty, 0 (changed) or 1.
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal At As LongPtr, ByVal Slot As LongPtr, ByVal Conv As Long, ByVal Gives As Integer, _
    ByVal Count As Long, ByRef Types As Integer, ByRef Args As LongPtr, ByRef Result As Variant) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal Text As LongPtr, ByRef Id As Long) As Long

Private Function IsDirty(ByVal P As Person) As Long
    Dim id(0 To 3) As Long, face As LongPtr, v(0 To 1) As Variant, t(0 To 1) As Integer, a(0 To 1) As LongPtr, r As Variant
    CLSIDFromString StrPtr("{7FD52380-4E07-101B-AE2D-08002B2EC713}"), id(0)
    v(0) = VarPtr(id(0)): v(1) = VarPtr(face)
    t(0) = VarType(v(0)): t(1) = VarType(v(1))
    a(0) = VarPtr(v(0)): a(1) = VarPtr(v(1))
    DispCallFunc ObjPtr(P), 0, 4, vbLong, 2, t(0), a(0), r
    If r <> 0 Then IsDirty = -1: Exit Function
    DispCallFunc face, 32, 4, vbLong, 0, t(0), a(0), r
    IsDirty = r
    DispCallFunc face, 16, 4, vbLong, 0, t(0), a(0), r
End Function
#End If

Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    If Got = Want Then
        mGood = mGood + 1
    Else
        mWrong = mWrong + 1
        Console.WriteLine "WRONG " & What & ": " & Got & ", not " & Want
    End If
End Sub

' What is in a bag, as another bag has it after its Contents went there.
Private Function Copied(ByVal B As PropertyBag) As PropertyBag
    Set Copied = New PropertyBag
    Copied.Contents = B.Contents
End Function

Private Function StoreError(ByVal O As Object) As Long
    Dim b As New PropertyBag
    On Error Resume Next
    b.WriteProperty "It", O
    StoreError = Err.Number
End Function

Public Sub Main()
    Dim b As PropertyBag, c As PropertyBag, p As Person, q As Person, r As Person, o As Object, e As Empty_, s As Source, v As Variant, n As Long, late As New Person
    Console.Show
    Set p = New Person
    Check "new", p.Log, "IN"
    Check "new, name", p.Name, "nobody"
    p.Name = "Ann": p.Age = 41
    Set b = New PropertyBag
    b.WriteProperty "Who", p
    Check "written", p.Log, "INW"
    p.Name = "changed later"
    Set q = b.ReadProperty("Who")
    Check "read", q.Log, "IR!"
    Check "read, name", q.Name, "Ann"
    Check "read, age", q.Age, 41
    Check "another object", q Is p, False
    Set r = b.ReadProperty("Who")
    Check "a new one each time", r Is q, False
    Check "its type", TypeName(b.ReadProperty("Who")), "Person"
    Check "IsObject", IsObject(b.ReadProperty("Who")), True

    Set c = Copied(b)
    Set q = c.ReadProperty("Who")
    Check "through Contents", q.Name & q.Age & q.Log, "Ann41IR!"
    Set c = Copied(Copied(b))
    Set q = c.ReadProperty("Who")
    Check "through two bags", q.Name & q.Age & q.Log, "Ann41IR!"

    Set p = New Person: p.Name = "Bo"
    Set p.Friend_ = New Person
    p.Friend_.Name = "Cy": p.Friend_.Age = 7
    Set b = New PropertyBag
    b.WriteProperty "First", "text"
    b.WriteProperty "Who", p
    b.WriteProperty "Nobody", Nothing
    b.WriteProperty "Last", 12.5
    Set c = Copied(b)
    Set q = c.ReadProperty("Who")
    Check "nested", q.Name & q.Friend_.Name & q.Friend_.Age & q.Friend_.Log, "BoCy7IR!"
    Check "nested, end", q.Friend_.Friend_ Is Nothing, True
    Check "before", c.ReadProperty("First"), "text"
    Check "after", c.ReadProperty("Last"), 12.5
    Check "Nothing", c.ReadProperty("Nobody") Is Nothing, True
    Set o = c.ReadProperty("None", Nothing)
    Check "default", o Is Nothing, True

    Set e = New Empty_
    e.Name = "lost"
    Set b = New PropertyBag
    b.WriteProperty "E", e
    Set e = Copied(b).ReadProperty("E")
    Check "without events", e.Name, ""
    Set s = New Source
    s.Table = "Goods"
    b.WriteProperty "S", s
    Set s = Copied(b).ReadProperty("S")
    Check "data source", s.Table, "Goods"

    Check "a class without it", StoreError(New Plain), 330
    Check "a Collection", StoreError(New Collection), 330
#If Dirty And Win32 Then
    Set p = New Person
    Check "a new one is changed", IsDirty(p), 0
    Set b = New PropertyBag
    b.WriteProperty "Who", p
    Check "one that is stored is not", IsDirty(p), 1
    Set q = b.ReadProperty("Who")
    Check "one read back is not", IsDirty(q), 1
    q.Rename "good"
    Check "after PropertyChanged", IsDirty(q), 0
#End If
#If Pets Then
    Set b = New PropertyBag
    Set o = CreateObject(App.Title & ".Pet")
    Check "the program's own by name", o.Log, "IN"
    Set o.Owner = New Person
    o.Owner.Name = "Di"
    b.WriteProperty "Pet", o
    Set o = Copied(b).ReadProperty("Pet")
    Check "its own with a component's in it", TypeName(o) & o.Log & o.Owner.Name & o.Owner.Log, "PetIRDiIR!"
#End If
    Check "As New", late.Name & late.Log, "nobodyIN"
    Set p = New Twin
    p.Name = "twin"
    Check "Implements", p.Name & p.Age, "twin7"
    Check "one that implements it", StoreError(p), 330

    Set b = New PropertyBag
    For n = 1 To 300
        Set p = New Person
        p.Name = String$(n, "x"): p.Age = n
        b.WriteProperty "P" & n, p
    Next
    Set c = Copied(b)
    For n = 1 To 300
        Set p = c.ReadProperty("P" & n)
        If Len(p.Name) <> n Or p.Age <> n Then Check "many", n, 0
    Next
    Check "many, last", p.Age, 300
    v = b.Contents
    Console.WriteLine "bytes: " & UBound(v) + 1
    Console.WriteLine mGood + mWrong & " checks, " & mWrong & " wrong"
End Sub
