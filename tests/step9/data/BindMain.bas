Attribute VB_Name = "BindMain"
' Controls that show the fields of records without a Data control. "stay": the form is left open to look at.
Option Explicit

Private Function All() As String
    With Binds
        All = .Text1.Text & "/" & .Text2(0).Text & "/" & .Check1.Value & "/" & .Label1.Caption & "/" & .Combo1.Text & "/" & .List1.ListIndex & "/" & .Meter1.Points
    End With
End Function

Sub Main()
    Dim p As New People, one As New Person, i As Long, s As Variant, before As String
    On Error Resume Next
    Kill App.Path & "/" & App.Title & ".txt"
    On Error GoTo 0
    Binds.List1.AddItem "one": Binds.List1.AddItem "two"
    Binds.Show
    ' ---- sources and fields from the .frm
    Order "events of the first record", "Text1 one, Check1 1"
    Check "first record", All(), "one/1/1/one/one/-1/1"
    Binds.Giver1.MoveTo 2
    Order "events of the second", "Text1 two, Check1 0"
    Check "second record", All(), "two/2/0/two/two/1/2"
    Binds.Giver1.MoveTo 3
    Check "a record without values", All(), "//1///-1/0"
    Order "its events", "Text1 , Check1 1"
    Binds.Giver1.MoveTo 1
    Settle: Quiet = True: Quiet = False
    Order "back", "Text1 one"
    ' ---- changes go into the program's own records at once
    Binds.Text1.Text = "uno"
    Check "field", Binds.Giver1.Rows.Fields("Name").Value, "uno"
    Check "DataChanged", Binds.Text1.DataChanged, False
    Binds.Check1.Value = 0
    Check "field of the CheckBox", TypeName(Binds.Giver1.Rows.Fields("Active").Value) & " " & CStr(Binds.Giver1.Rows.Fields("Active").Value), "Boolean False"
    Binds.Meter1.Points = 77
    Check "field of the UserControl", Binds.Giver1.Rows.Fields("Points").Value, 77
    Binds.Text2(0).Text = "abc"
    Check "a value that does not fit stays", Binds.Text2(0).DataChanged & " " & Binds.Giver1.Rows.Fields("Points").Value, "True 77"
    Binds.Giver1.MoveTo 1
    Check "shown again", All(), "uno/77/0/uno/uno/-1/77"
    ' ---- members
    Check "source", TypeName(Binds.Text1.DataSource) & " " & Binds.Text1.DataField & " " & (Binds.Text1.DataSource Is Binds.Giver1), "Giver Name True"
    Check "DataFormat", TypeName(Binds.Text1.DataFormat), "StdDataFormat"
    Load Binds.Text2(1)
    Check "an element made by Load", Binds.Text2(1).Text & " " & Binds.Text2(1).DataField, "77 Points"
    Binds.Giver1.MoveTo 2
    Check "and it follows", Binds.Text2(1).Text, "2"
    Unload Binds.Text2(1)
    Binds.Giver1.MoveTo 1
    ' ---- DataBindings
    Check "bindable properties", Binds.Meter1.DataBindings.Count, 2
    For Each s In Binds.Meter1.DataBindings
        before = before & s.PropertyName & "=" & s.DataField & ";"
    Next
    Check "their names", before, "Points=Points;Title=;"
    With Binds.Meter1.DataBindings("Title")
        Set .DataSource = Binds.Giver1
        .DataField = "Name"
    End With
    Check "a second one", Binds.Meter1.Title & " " & Binds.Meter1.Points, "uno 77"
    Binds.Giver1.MoveTo 2
    Check "both follow", Binds.Meter1.Title & " " & Binds.Meter1.Points, "two 2"
    ' ---- a class as the source
    Order "so far", "Text1 uno, Check1 0, Text1 two, Text1 uno, Text1 two"
    Binds.Free.DataMember = "Men": Binds.Free.DataField = "Name"
    Set Binds.Free.DataSource = p
    Order "the class", "asked for Men"
    Check "Men", Binds.Free.Text, "Adam"
    p.GoTo1 2
    Check "DataMemberChanged", Binds.Free.Text, "Bob"
    Binds.Free.DataMember = "Women"
    Check "Women", Binds.Free.Text, "Eve"
    Check "DataMembers", p.Names, "2 Women Men"
    one.Name = "x"
    Check "a class that can be bound", one.Name, "x"
    ' ---- errors
    On Error Resume Next
    Set Binds.Free.DataSource = New Collection
    Check "a Collection is no source", Err.Number, 13
    Err.Clear
    Binds.Free.DataField = "Nix"
    Check "an unknown field", Err.Number & " " & Err.Description, "545 Unable to bind to field or DataMember: 'Nix'"
    Err.Clear
    Set Binds.Free.DataSource = Nothing
    Check "no source any more", Err.Number & " " & (Binds.Free.DataSource Is Nothing) & " " & Binds.Free.Text, "0 True Eve"
    On Error GoTo 0
    Ado
    Finish
    Binds.Caption = "Binds: done"
    If Trim$(Command$) = "stay" Then Exit Sub
    Unload Binds
End Sub

Private Function Names(ByVal RS As Object) As String
    Dim c As Object
    Set c = RS.Clone
    c.MoveFirst
    Do Until c.EOF
        Names = Names & "[" & c.Fields("Name").Value & "]"
        c.MoveNext
    Loop
End Function

' Windows' own ADO, with records that are only in memory.
Private Sub Ado()
    Dim rs As Object, k As Long, b() As Byte, q As Object, lost As Long
    On Error Resume Next
    Set rs = CreateObject("ADODB.Recordset")
    On Error GoTo 0
    If rs Is Nothing Then Say "(no ADO here)": Exit Sub
    rs.CursorLocation = 3
    rs.Fields.Append "Name", 202, 50
    rs.Fields.Append "Pic", 205, 100000, 32 + 64
    rs.Open , , 3, 3
    For k = 1 To 3
        rs.AddNew: rs.Fields("Name").Value = "row" & k: rs.Update
    Next
    rs.MoveFirst
    With Binds.Free
        .DataMember = "": .DataField = "Name"
        Set .DataSource = rs
        Check "ADO: bound", .Text & " " & .DataChanged & " " & TypeName(.DataSource), "row1 False Recordset"
        .Text = "edit1"
        Check "changed", .DataChanged & " " & rs.Fields("Name").Value, "True row1"
        rs.MoveNext
        Check "moved", .Text & " " & .DataChanged & " " & Names(rs), "row2 False [edit1][row2][row3]"
        .Text = "edit2": .DataChanged = False
        rs.MoveNext
        Check "not written", .Text & " " & Names(rs), "row3 [edit1][row2][row3]"
        rs.MoveFirst
        .Text = "edit4": rs.Update
        Check "Update writes nothing", .DataChanged & " " & rs.Fields("Name").Value, "True edit1"
        .DataChanged = False
        rs.Fields("Name").Value = "fromcode"
        Check "the program changes the field", .Text, "fromcode"
        rs.Update
        rs.AddNew
        Check "AddNew", .Text, ""
        rs.CancelUpdate
        Check "CancelUpdate", .Text, "fromcode"
        ' (on another thread than the windows' ADO tells of it by a message: that may come while the value is set)
        For k = 1 To 500
            rs.Fields("Name").Value = "undone"
            rs.CancelUpdate
            .Text = "at once"
            If k Mod 50 = 0 Then Settle 0.05
            If .Text <> "at once" Or Not .DataChanged Then lost = lost + 1
            .DataChanged = False
        Next
        Check "changed right after CancelUpdate, lost", lost, 0
        rs.MoveLast: rs.MoveNext
        Check "past the end", .Text & " " & rs.EOF, " True"
        rs.MoveFirst
        ' ---- a picture
        Binds.Picture1.DataField = "Pic"
        Set Binds.Picture1.DataSource = rs
        Check "no picture", Binds.Picture1.Picture.Handle = 0, True
        Set Binds.Picture1.Picture = Binds.Icon
        rs.MoveNext
        Check "the next has none", Binds.Picture1.Picture.Handle = 0, True
        rs.MovePrevious
        Check "the picture came back", Binds.Picture1.Picture.Handle <> 0, True
        Set q = rs
        Set rs = Nothing
        Set .DataSource = Nothing
        q.MoveLast
        Check "unbound", .Text, "fromcode"
    End With
End Sub
