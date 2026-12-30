Attribute VB_Name = "TakeMain"
' Controls that show what the data sources of another library give (UbeGive.ocx, UbeGive.so). "stay": the form is left open to look at.
Option Explicit
Private mPad As New Pad

Private Function Both() As String
    Both = TakeForm.Free1.Text & "/" & TakeForm.Free2.Text
End Function

Sub Main()
    On Error Resume Next
    Kill App.Path & "/" & App.Title & ".txt"
    On Error GoTo 0
    With TakeForm
        .Show
        ' ---- a control as the source, from the .frm
        Check "first record", .Text1.Text & "/" & .Text2.Text, "one/1"
        .Tap1.MoveTo 2
        Check "second record", .Text1.Text & "/" & .Text2.Text, "two/2"
        .Text2.Text = "22"
        Check "a change goes into the field", .Tap1.Rows.Fields("Points").Value, 22
        Check "its source", TypeName(.Text1.DataSource), "Tap"
        AClass New UbeGive.Store
        Order "nothing holds the source", "Store is gone"
        Settle
        If Trim$(Command$) = "stay" Then Finish: Exit Sub
    End With
    Unload TakeForm
    Finish
End Sub

Private Sub AClass(ByVal S As UbeGive.Store)
    Dim c As New UbeGive.Card, rs As Object, r2 As Object
    Set S.Watcher = mPad
    With TakeForm
        .Free1.DataMember = "Men": .Free1.DataField = "Name"
        Set .Free1.DataSource = S
        Check "a class as the source", Both, "Adam/"
        .Free2.DataMember = "men": .Free2.DataField = "Points"
        Set .Free2.DataSource = S
        Check "a second control", Both, "Adam/5"
        Check "the event comes once for a name", S.TakeLog, "<Men>"
        S.GoTo1 2
        Check "DataMemberChanged", Both, "Bob/6"
        Check "and the event once more", LCase$(S.TakeLog), "<men>"
        .Free1.Text = "Bill"
        Check "a change goes into the field", S.Men.Fields("Name").Value, "Bill"
        .Free1.DataMember = "Women"
        Check "another member", Both, "Eve/6"
        S.GoTo1 1
        Check "only the controls of that member", Both, "Eve/5"
        On Error Resume Next
        .Free1.DataMember = "Nix"
        Check "a member that gives nothing", Err.Number, 13
        Err.Clear
        .Free1.DataMember = "Self"
        Check "one that gives no records", Err.Number, 13
        Err.Clear
        On Error GoTo 0
        Set .Free1.DataSource = Nothing
        ' ---- records of ADO, shared
        On Error Resume Next
        Set rs = CreateObject("ADODB.Recordset")
        On Error GoTo 0
        If rs Is Nothing Then
            Say "(no ADO here)"
        Else
            rs.CursorLocation = 3
            rs.Fields.Append "Name", 202, 50
            rs.Open , , 3, 3
            rs.AddNew "Name", "Ann": rs.AddNew "Name", "Ben": rs.MoveFirst
            S.Give rs
            .Free1.DataMember = "Other"
            Set .Free1.DataSource = S
            Check "a Recordset through the source", .Free1.Text, "Ann"
            rs.MoveNext
            Check "the control moves with it", .Free1.Text, "Ben"
            .Free1.Text = "Bo"
            rs.MoveFirst
            rs.MoveNext
            Check "a change is written when it moves", rs.Fields("Name").Value, "Bo"
            Set r2 = CreateObject("ADODB.Recordset")
            r2.DataMember = "Other"
            Set r2.DataSource = S
            Check "ADO takes the class as its source", r2.Fields("Name").Value & " " & r2.RecordCount, "Bo 2"
            r2.MoveFirst
            Check "and shares the current record", rs.Fields("Name").Value & " " & .Free1.Text, "Ann Ann"
            Set r2 = Nothing
            Set r2 = CreateObject("ADODB.Recordset")
            r2.Fields.Append "Name", 202, 50
            r2.Open
            r2.AddNew "Name", "New"
            S.Give r2
            Check "the source gives another one", .Free1.Text, "New"
            S.Give Nothing
            Set .Free1.DataSource = Nothing
        End If
        Set .Free2.DataSource = Nothing
        Forget
    End With
    c.Name = "x"
    Check "a class that can be bound", c.Name, "x"
    Set c.Watcher = mPad
    Collected S, c
    Order "what the collection held", "card given back"
    Set c = Nothing
    Order "nothing holds the card", "Card is gone"
End Sub

' Classes that show records, by a BindingCollection.
Private Sub Collected(ByVal S As UbeGive.Store, ByVal C As UbeGive.Card)
    Dim all As New BindingCollection, one As New Person, b As MSBind.Binding
    S.Men.Fields("Name").Value = "Adam"
    all.DataMember = "Men"
    Set all.DataSource = S
    Set b = all.Add(C, "Name", "Name", , "card")
    all.Add C, "Points", "Points"
    all.Add one, "Name", "Name", , "own"
    Check "classes show a record", C.Name & "/" & C.Points & "/" & one.Name & " " & all.Count, "Adam/5/Adam 3"
    S.GoTo1 2
    Check "and the next", C.Name & "/" & C.Points & "/" & one.Name, "Bill/6/Bill"
    C.Points = 66
    Check "the library's class tells of a change", S.Men.Fields("Points").Value, 66
    one.Name = "Will"
    Check "the program's own too", S.Men.Fields("Name").Value, "Will"
    Check "the Binding", b.PropertyName & " " & b.DataField & " " & b.Key & " " & (b.Object Is C) & " " & TypeName(b) & " " & TypeName(all), "Name Name card True Binding BindingCollection"
    On Error Resume Next
    all.Add C, "Nix", "Name"
    Check "no such property", Err.Number, 438
    Err.Clear
    all.Add C, "Name", "Nix"
    Check "no such field", Err.Number & " " & Err.Description & " " & all.Count, "42000 Invalid field name supplied 3"
    Err.Clear
    Set all.DataSource = New Collection
    Check "a Collection is no source", Err.Number, 13
    On Error GoTo 0
    all.Remove "own"
    S.GoTo1 1
    Check "one that was removed", C.Name & "/" & one.Name, "Adam/Will"
    Tell "card given back"
End Sub
