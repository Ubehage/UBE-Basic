Attribute VB_Name = "Uses"
' Classes of a type library that a Reference= line names, with typed variables.
Option Explicit

Private mLines As Long

Private Sub Say(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Public Sub Main()
#If UBE Then
    Console.Show
#Else
    Open App.Path & "\Uses.txt" For Output As #1
#End If
    Dictionaries
    Files
    Expressions
    Errors
    Casts
    Say "end"
End Sub

Private Sub Dictionaries()
    Dim d As New Dictionary, e As Scripting.Dictionary, k As Variant, n As Long, s As String, v As Variant, c As Collection
    d.CompareMode = TextCompare
    Say "mode " & d.CompareMode & " " & Scripting.TextCompare & " " & CompareMethod.BinaryCompare & " " & Scripting.CompareMethod.DatabaseCompare
    d.Add "One", 1
    d.Add Key:="Two", Item:="zwei"
    d.Add Item:=3.5, Key:=3
    d("Four") = True
    s = "Five"
    d(s) = #1/2/2003#
    n = 6
    d.Item(n) = "six"
    Say d.Count & " " & d("one") & " " & d.Item("TWO") & " " & d(3) & " " & d(s) & " " & d(n)
    Say d.Exists("oNe") & " " & d.Exists("none")
    For Each k In d.Keys
        Say TypeName(k) & " " & k
    Next
    For Each k In d
        Say "each " & k
    Next
    v = d.Items
    Say LBound(v) & " " & UBound(v) & " " & v(1)
    d.Key("One") = "Uno"
    Say d.Exists("One") & " " & d.Exists("Uno")
    Set c = New Collection
    c.Add "in it"
    Set d("coll") = c
    Say TypeName(d("coll")) & " " & d("coll")(1) & " " & (d("coll") Is c)
    d.Remove "coll"
    Set e = New Dictionary
    Set d.Item("inner") = e
    e("x") = "deep"
    Say d("inner")("x") & " " & d!inner!x
    d("arr") = Array(1, "b", 3)
    v = d("arr")
    Say v(1) & UBound(v)
    d.RemoveAll
    Say d.Count
    With d
        .Add "w", "with"
        Say .Item("w") & .Count
    End With
End Sub

Private Sub Files()
    Dim fso As FileSystemObject, ts As TextStream, f As File, fo As Folder, p As String, dr As Drive, sf As Folder, n As Long
    Set fso = New FileSystemObject
    p = fso.BuildPath(fso.GetSpecialFolder(TemporaryFolder).Path, "ube reference test")
    If fso.FolderExists(p) Then fso.DeleteFolder p, True
    Set fo = fso.CreateFolder(p)
    Say fo.Name & " " & fo.Files.Count
    Set ts = fso.CreateTextFile(fso.BuildPath(p, "a.txt"), True)
    ts.WriteLine "line 1"
    ts.WriteLine "line 2"
    ts.Write "tail"
    ts.WriteBlankLines 1
    ts.Close
    Set ts = fso.OpenTextFile(p & "\a.txt", ForReading)
    Do Until ts.AtEndOfStream
        Say ts.Line & ": " & ts.ReadLine
    Loop
    ts.Close
    Set f = fso.GetFile(p & "\a.txt")
    Say f.Name & " " & f.Size & " " & f.ShortName & " " & (f.DateCreated > #1/1/2020#) & " " & (f.Attributes And Archive)
    f.Attributes = f.Attributes Or ReadOnly
    Say f.Attributes And ReadOnly
    f.Attributes = Normal
    For Each f In fo.Files
        Say "file " & f.Name & " in " & f.ParentFolder.Name
    Next
    fo.SubFolders.Add "sub1"
    fo.SubFolders.Add "sub2"
    For Each sf In fo.SubFolders
        n = n + 1
        Say "folder " & sf.Name
    Next
    Say n & " " & fo.IsRootFolder
    Set dr = fso.GetDrive("C:")
    Say dr.DriveLetter & " " & (dr.DriveType = Fixed) & " " & dr.IsReady & " " & (dr.TotalSize > 1000000)
    Say fso.GetExtensionName("x.abc") & fso.GetBaseName("c:\q\x.abc") & fso.FileExists(p & "\none")
    fso.DeleteFolder p
    Say fso.FolderExists(p)
End Sub

Private Sub Expressions()
    Dim re As RegExp, m As Match, ms As MatchCollection, sm As SubMatches
    Set re = New RegExp
    re.Pattern = "(\w)(\d+)"
    re.Global = True
    re.IgnoreCase = True
    Say re.Test("a12 b3") & " " & re.Replace("a12 b3", "$2$1") & " " & re.Global & re.MultiLine
    Set ms = re.Execute("a12 b3 c456")
    Say ms.Count
    For Each m In ms
        Say m.FirstIndex & " " & m.Length & " " & m.Value & " " & m & " " & m.SubMatches(1) & " " & m.SubMatches.Count
    Next
    Set sm = ms(2).SubMatches
    Say sm(0) & " " & ms.Item(1).Value
End Sub

Private Sub Errors()
    Dim d As Dictionary, fso As New FileSystemObject, ts As TextStream, x As Variant
    On Error Resume Next
    x = d.Count
    Say Err.Number & " " & Err.Description
    Err.Clear
    Set d = New Dictionary
    d.Add 1, 1
    d.Add 1, 2
    Say Err.Number & " " & Err.Description & " | " & Err.Source
    Err.Clear
    d.Remove "gone"
    Say Err.Number & " " & Err.Description & " | " & Err.Source
    Err.Clear
    Set ts = fso.OpenTextFile("c:\no\such\file.txt")
    Say Err.Number & " " & Err.Description & " | " & Err.Source & " " & (ts Is Nothing)
    Err.Clear
    Say Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Sub TakesObject(ByRef O As Object, ByVal P As Object, ByRef V As Variant)
    Say TypeName(O) & " " & TypeName(P) & " " & TypeName(V) & " " & (O Is P)
    Set O = Nothing
End Sub

Private Function Made() As Dictionary
    Set Made = New Dictionary
    Made.Add "made", 1
End Function

Private Sub Casts()
    Dim d As Dictionary, o As Object, v As Variant, i As IDictionary, u As IUnknown, f As FileSystemObject, a(1 To 2) As Dictionary
    Set d = Made
    Set o = d
    Set v = o
    Set i = v
    Set u = i
    Say o.Count & v.Count & i.Count & " " & (u Is d) & (o Is i)
    Say (TypeOf o Is Dictionary) & " " & (TypeOf o Is FileSystemObject) & " " & (TypeOf v Is IDictionary) & " " & TypeName(d) & TypeName(i)
    On Error Resume Next
    Set f = o
    Say Err.Number & " " & Err.Description & " " & (f Is Nothing)
    Err.Clear
    Set f = New Collection
    Say Err.Number & " " & Err.Description
    Err.Clear
    On Error GoTo 0
    Set a(1) = d
    Set a(2) = New Dictionary
    a(2)("q") = a(1)("made") + 1
    Say a(2)("q")
    o.Add "late", 5
    Say d("late")
    TakesObject o, d, v
    Say o Is Nothing
End Sub
