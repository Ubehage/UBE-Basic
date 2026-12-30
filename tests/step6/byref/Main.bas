Attribute VB_Name = "MainMod"
Option Explicit
Private Type Holder
    C As CThing
    I As IThing
End Type
Private mC As CThing

Public Sub Say(ByVal S As String)
    Console.WriteLine S
End Sub

Private Function Ask(T As IThing) As Long
    If T Is Nothing Then Ask = -1 Else Ask = T.Number
End Function

Private Sub ToOther(T As IThing)
    Dim o As New COther
    o.Tag = "given back"
    Set T = o
End Sub

Private Sub ToSame(T As IThing)
    Dim o As New CThing
    o.Tag = "new one"
    Set T = o
End Sub

Private Sub ToNothing(T As IThing)
    Set T = Nothing
End Sub

Private Sub Global1(T As IThing)
    Say "  global is the same: " & (T Is mC)
    Set mC = Nothing
    Say "  still there: " & T.Number
End Sub

Private Sub Class1(C As CThing)
    If C Is Nothing Then Say "  class: Nothing" Else Say "  class: " & C.Tag
End Sub

Private Sub ClassNew(C As CThing)
    Set C = New CThing
    C.Tag = "from class"
End Sub

Private Sub Raises(T As IThing)
    ToSame T
    Err.Raise 1234
End Sub

Private Function Tagged(C As CThing) As String
    If Not C Is Nothing Then Tagged = " " & C.Tag
End Function

Private Function What(ByVal O As Object) As String
    If O Is Nothing Then What = "Nothing" Else What = TypeName(O)
End Function

Sub Main()
    Dim c As CThing, i As IThing, a(1) As CThing, h As Holder, n As New CThing, o As Object, v As Variant, e As Long
    Console.Show
    On Error Resume Next
    Say "Nothing " & Ask(c)
    Set c = New CThing: c.Tag = "first"
    Say "variable " & Ask(c)
    Set a(1) = c: Say "element " & Ask(a(1))
    Set h.C = c: Say "member " & Ask(h.C)
    Say "As New " & Ask(n)
    Say "in brackets " & Ask((c))
    Set a(1) = Nothing: Set h.C = Nothing
    Err.Clear: ToSame c: Say "ToSame " & Err.Number & " " & What(c) & Tagged(c)
    Err.Clear: ToOther c: e = Err.Number: Say "ToOther " & e & " " & What(c) & Tagged(c)
    Err.Clear: ToNothing c: Say "ToNothing " & Err.Number & " " & What(c) & Tagged(c)
    Err.Clear: ToSame a(0): Say "element ToSame " & Err.Number & " " & What(a(0)) & Tagged(a(0))
    Err.Clear: ToSame h.C: Say "member ToSame " & Err.Number & " " & What(h.C) & Tagged(h.C)
    Set c = New CThing: c.Tag = "before the error"
    Err.Clear: Raises c: Say "Raises " & Err.Number & " " & What(c) & Tagged(c)
    Set mC = New CThing: mC.Tag = "global"
    Err.Clear: Global1 mC: Say "Global1 " & Err.Number & " " & What(mC) & Tagged(mC)
    Say "-- the other way"
    Set i = c
    Err.Clear: Class1 i: Say "Class1 " & Err.Number
    Set i = New COther
    Err.Clear: Class1 i: Say "Class1 of another " & Err.Number
    Set i = c
    Err.Clear: ClassNew i: e = Err.Number: Say "ClassNew " & e & " " & What(i): Class1 i
    Set o = c
    Err.Clear: Say "Object " & Ask(o) & " " & Err.Number
    Err.Clear: ToOther o: Say "Object ToOther " & Err.Number & " " & What(o)
    Say "-- end"
    Set c = Nothing: Set i = Nothing: Set o = Nothing: Set n = Nothing: Set h.C = Nothing: Erase a
End Sub
