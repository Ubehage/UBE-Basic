Attribute VB_Name = "Bind"
Option Explicit
Private bc As BindingCollection, e As Ear, rs As Object, p As Pers

Public Sub Say(ByVal S As String)
    Open App.Path & "\Bind.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

Private Function NewRows() As Object
    Dim i As Long
    Set NewRows = CreateObject("ADODB.Recordset")
    With NewRows
        .CursorLocation = 3
        .Fields.Append "Name", 202, 30, 32 + 64
        .Fields.Append "Points", 3, 4, 32 + 64
        .Fields.Append "Quick", 202, 30, 32 + 64
        .Open , , 3, 3
        For i = 1 To 3
            .AddNew
            .Fields("Name").Value = "n" & i: .Fields("Points").Value = i: .Fields("Quick").Value = "q" & i
            .Update
        Next
        .MoveFirst
    End With
End Function

Private Function Row() As String
    On Error Resume Next
    Row = "row " & rs.AbsolutePosition & ": " & rs.Fields("Name").Value & "/" & rs.Fields("Points").Value & "/" & rs.Fields("Quick").Value & " edit " & rs.EditMode
End Function

Private Function Obj(ByVal O As Object) As String
    Obj = "object: " & O.Name & "/" & O.Points & "/" & O.Quick & "/" & O.Silent
End Function

Private Sub Fails(ByVal What As String)
    Say What & ": " & IIf(Err.Number = 0, "fine", "error " & Err.Number & " [" & Err.Description & "]")
    Err.Clear
End Sub

Private Sub Begin(ByVal Title As String, Optional ByVal Mode As Long = -1)
    Say "== " & Title
    Set p = Nothing
    Set bc = Nothing
    Set e = New Ear
    Set rs = NewRows()
    Set bc = New BindingCollection
    Set e.B = bc
    If Mode >= 0 Then bc.UpdateMode = Mode
    Set p = New Pers
End Sub

Private Sub Modes(ByVal Mode As Long)
    Begin "UpdateMode " & Mode, Mode
    Set bc.DataSource = rs
    bc.Add p, "Name", "Name", , "k1": bc.Add p, "Points", "Points", , "k2": bc.Add p, "Quick", "Quick", , "k3"
    Say Obj(p) & "; " & Row()
    Say "Name = new": p.Name = "new": Say "  " & Row() & ", DataChanged " & bc("k1").DataChanged
    Say "Quick = new": p.Quick = "newq": Say "  " & Row() & ", DataChanged " & bc("k3").DataChanged
    Say "MoveNext": rs.MoveNext: Say "  " & Obj(p) & "; " & Row()
    Say "MovePrevious": rs.MovePrevious: Say "  " & Obj(p) & "; " & Row()
    Say "Points = 9, DataChanged = False, MoveNext": p.Points = 9: bc("k2").DataChanged = False: rs.MoveNext: rs.MovePrevious: Say "  " & Obj(p) & "; " & Row()
    Say "Name = up, Update": p.Name = "up": rs.Update: Say "  " & Row() & ", DataChanged " & bc("k1").DataChanged
    Say "Name = rst, UpdateControls": p.Name = "rst": bc.UpdateControls: Say "  " & Obj(p) & "; " & Row() & ", DataChanged " & bc("k1").DataChanged
    Say "the program changes the field": rs.Fields("Name").Value = "code": Say "  " & Obj(p) & "; " & Row()
    Say "CanPropertyChange " & p.May
End Sub

Sub Main()
    Dim b As Binding, v As Variant, pl As Pla, s As Src, i As Long, p2 As Pers, r2 As Object, t As String
    On Error Resume Next
    Begin "defaults"
    Say "UpdateMode " & bc.UpdateMode & ", Count " & bc.Count & ", DataMember [" & bc.DataMember & "], DataSource Is Nothing " & (bc.DataSource Is Nothing)
    Set b = bc.Add(p, "Name", "Name"): Fails "Add before the source"
    Say "Key [" & b.Key & "] DataField [" & b.DataField & "] PropertyName [" & b.PropertyName & "] DataChanged " & b.DataChanged & " Object is it " & (b.Object Is p) & " TypeName " & TypeName(b) & " " & TypeName(bc)
    Say "DataFormat " & TypeName(b.DataFormat)
    Set bc.DataSource = rs: Fails "the source": Say Obj(p)
    Set b = bc.Add(p): Fails "Add with only the object": Say "PropertyName [" & b.PropertyName & "] DataField [" & b.DataField & "]"
    Set b = Nothing: Set b = bc.Add(p, "Points"): Fails "Add without a field": Say "PropertyName [" & b.PropertyName & "] DataField [" & b.DataField & "]; " & Obj(p)
    b.DataField = "Points": Fails "DataField": Say Obj(p)
    Say "Count " & bc.Count
    bc.Add p, "Name", "Name": Fails "the same once more"
    bc.Add p, "Name", "Quick", , "x": Fails "the same property, another field": Say Obj(p)
    bc.Add p, "Quick", "Quick", , "X": Fails "a key again (X after x)"
    bc.Add p, "Nix", "Name", , "nix": Fails "no such property"
    bc.Add p, "Quick", "Nix", , "nix2": Fails "no such field"
    bc.Add Nothing, "Name", "Name": Fails "Nothing"
    bc.Add p, "Silent", "Name", , "sil": Fails "a property that is not bindable": Say Obj(p)
    Say "Count " & bc.Count
    For Each v In bc: t = t & "[" & v.PropertyName & ">" & v.DataField & ">" & v.Key & "]": Next: Say t
    Say "Item(0) " & bc(0).PropertyName: Fails " Item(0)"
    Say "Item(1) " & bc(1).PropertyName: Fails " Item(1)"
    Say "Item(99) " & bc(99).PropertyName: Fails " Item(99)"
    Say "Item(""zz"") " & bc("zz").PropertyName: Fails " Item zz"
    Say "Item(""X"") " & bc("X").PropertyName: Fails " Item X"
    bc.Remove "zz": Fails "Remove zz"
    bc.Remove 1: Fails "Remove 1": Say "Count " & bc.Count & " now first " & bc(1).PropertyName
    bc.Remove "sil": Fails "Remove sil": Say "Count " & bc.Count
    rs.MoveNext: Say "after MoveNext " & Obj(p)
    bc.Clear: Fails "Clear": Say "Count " & bc.Count & ", source is nothing " & (bc.DataSource Is Nothing)
    rs.MoveNext: Say "after MoveNext " & Obj(p)
    Set b = Nothing: Set v = Nothing
    For i = 0 To 2: Modes i: Next
    bc.UpdateMode = 3: Fails "UpdateMode 3"
    Begin "a class without DataBindingBehavior", 2
    Set pl = New Pla
    Set bc.DataSource = rs
    bc.Add pl, "Name", "Name", , "k": bc.Add pl, "Points", "Points"
    Fails "Add": Say Obj(pl)
    pl.Name = "changed": Say "DataChanged " & bc("k").DataChanged
    rs.MoveNext: Say Obj(pl) & "; " & Row(): rs.MovePrevious: Say Obj(pl) & "; " & Row()
    pl.Name = "changed": bc("k").DataChanged = True
    rs.MoveNext: Say Obj(pl) & "; " & Row(): rs.MovePrevious: Say Obj(pl) & "; " & Row()
    Begin "values that do not fit", 2
    Set bc.DataSource = rs
    bc.Add p, "Points", "Points", , "k"
    Say "the property refuses 13": rs.Fields("Points").Value = 13: Fails "field = 13": Say Obj(p)
    rs.Fields("Points").Value = Null: Fails "Null in the field": Say Obj(p)
    rs.CancelUpdate: rs.MoveNext: Fails "MoveNext": Say Obj(p) & "; " & Row()
    bc("k").DataField = "Name": Fails "a text for a Long": Say Obj(p)
    bc("k").DataField = "Points": Fails "back": Say Obj(p)
    p.Points = 77: Say "Points 77": rs.MoveNext: Say Obj(p) & "; " & Row()
    rs.AddNew: Fails "AddNew": Say Obj(p) & "; " & Row()
    rs.CancelUpdate: rs.MoveLast: rs.MoveNext: Fails "past the end": Say Obj(p) & " EOF " & rs.EOF
    Begin "a text into a number field", 2
    Set bc.DataSource = rs
    bc.Add p, "Name", "Points", , "k": Say Obj(p)
    p.Name = "abc": rs.MoveNext: Fails "MoveNext with abc": Say Obj(p) & "; " & Row()
    p.Name = "5": rs.MoveNext: Fails "MoveNext with 5": rs.MovePrevious: Say Obj(p) & "; " & Row()
    Begin "a class as the source", 2
    Set s = New Src: Set s.Give = rs
    bc.DataMember = "One"
    Set bc.DataSource = s: Fails "source"
    bc.Add p, "Name", "Name", , "k": Fails "Add": Say Obj(p)
    rs.MoveNext: Say Obj(p)
    Set r2 = NewRows(): r2.Fields("Name").Value = "other": Set s.Give = r2
    s.Tell "One": Say "after DataMemberChanged " & Obj(p)
    bc.DataMember = "Two": Fails "DataMember = Two": Say Obj(p) & " Count " & bc.Count
    Say "the source given twice": Set bc.DataSource = s: Fails "again": Say Obj(p)
    Set bc.DataSource = Nothing: Fails "no source": Say Obj(p) & " Count " & bc.Count
    r2.MoveNext: Say Obj(p)
    Set bc.DataSource = New Collection: Fails "a Collection"
    Begin "two collections and who holds what", 2
    Set bc.DataSource = rs
    bc.Add p, "Name", "Name"
    Say "the program lets the object go": Set p = Nothing
    Say "Clear": bc.Clear
    Set p = New Pers: bc.Add p, "Name", "Name": Set p = Nothing
    Say "the collection goes": Set e = Nothing: Set bc = Nothing
    Begin "what waits when things end", 2
    Set bc.DataSource = rs
    bc.Add p, "Name", "Name", , "k"
    p.Name = "wait": bc.Remove "k": Say "after Remove " & Row()
    bc.Add p, "Name", "Name", , "k": p.Name = "wait": Set bc.DataSource = Nothing: Say "after DataSource = Nothing " & Row()
    Set bc.DataSource = rs: Say Obj(p)
    p.Name = "wait": p.TellAll: Say "PropertyChanged without a name: DataChanged " & bc("k").DataChanged
    bc("k").DataField = "Quick": Say "after another DataField " & Row() & "; " & Obj(p)
    bc("k").PropertyName = "Quick": Fails "PropertyName": Say Obj(p)
    Set bc("k").Object = New Pla: Fails "Object": Say Obj(bc("k").Object)
    Set p = Nothing: Set bc = Nothing: Set e = Nothing
    Say "end"
End Sub
