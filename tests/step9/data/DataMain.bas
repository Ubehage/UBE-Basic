Attribute VB_Name = "DataMain"
' The Data control, with a small database that the program makes itself. "stay": the form is left open to look at.
Option Explicit
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function WindowFromPoint Lib "user32" (ByVal P As LongLong) As LongPtr
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, P As Long) As Long

Private mEngine As Object

Private Sub Try(ByVal Title As String, ByVal Number As Long)
    Check Title, Err.Number, Number
    Err.Clear
End Sub

Private Function State() As String
    With DataForm
        State = .Text1.Text & "/" & .Text2.Text & "/" & .Check1.Value & "/" & .Label1.Caption & "/" & .Combo1.Text & "/" & .List1.ListIndex
    End With
End Function

' A click on button Number (1 to 4) of Data1, as the user's: down and up reach its window.
Private Sub Press(ByVal Number As Long)
#If Win32 Then
    Dim p(0 To 1) As Long, h As LongPtr, x As Long
    x = Choose(Number, 10, 30, 172, 190)
    p(0) = 8 + x: p(1) = 19
    ClientToScreen DataForm.hWnd, p(0)
    h = WindowFromPoint(p(0) + p(1) * &H100000000^)
    SendMessageW h, 513, 1, x + 11 * 65536
    SendMessageW h, 514, 0, x + 11 * 65536
#End If
End Sub

Private Function MakeFile(ByVal Path As String) As Boolean
    Dim db As Object
    On Error Resume Next
    Kill Path
    Err.Clear
    Set mEngine = CreateObject("DAO.DBEngine.120")
    If mEngine Is Nothing Then Exit Function
    On Error GoTo 0
    Set db = mEngine.CreateDatabase(Path, ";LANGID=0x0409;CP=1252;COUNTRY=0", 64)
    db.Execute "CREATE TABLE T (Id INTEGER CONSTRAINT k PRIMARY KEY, [Name] TEXT(20), Num INTEGER, Flag BIT, Pic LONGBINARY)"
    db.Execute "INSERT INTO T VALUES (1, 'one', 11, -1, NULL)"
    db.Execute "INSERT INTO T VALUES (2, 'two', 22, 0, NULL)"
    db.Execute "INSERT INTO T VALUES (3, NULL, NULL, -1, NULL)"
    db.Execute "CREATE TABLE F (Id INTEGER, Price CURRENCY, Born DATETIME, Flag BIT, Size DOUBLE)"
    db.Execute "INSERT INTO F VALUES (1, 1234.5, #2/3/2001 4:05:06 PM#, -1, 0.25)"
    db.Execute "INSERT INTO F VALUES (2, NULL, NULL, 0, 1500)"
    db.Close
    MakeFile = True
End Function

Sub Main()
    Dim path As String
    On Error Resume Next
    Kill App.Path & "/" & App.Title & ".txt"
    On Error GoTo 0
    path = App.Path & "/people.mdb"
    DataForm.WantAction = 99: DataForm.WantSave = 99
    If MakeFile(path) Then DataForm.File = path
    DataForm.List1.AddItem "one": DataForm.List1.AddItem "two"
    DataForm.Show
    Settle
    Plain
    If mEngine Is Nothing Then
        Say "(no database engine here)"
        NoEngine
    Else
        Records
        Changing
        Stopping
        Buttons
        Sharing
        Pictures
        Formats
    End If
    If Trim$(Command$) <> "stay" Then Leave
    Finish
End Sub

' What needs no database.
Private Sub Plain()
    With DataForm.Narrow
        Check "defaults", .BOFAction & .EOFAction & .RecordsetType & .Options & .DefaultType & .DefaultCursorType & .EditMode & .ReadOnly & .Exclusive, "001020" & "0FalseFalse"
        Check "Connect", .Connect, "Access 2000;"
        Check "Caption", .Caption & " " & DataForm.Narrow, "narrow narrow"
        Check "no recordset", .Recordset Is Nothing, True
        On Error Resume Next
        .UpdateControls: Try "UpdateControls without one", 91
        .UpdateRecord: Try "UpdateRecord without one", 91
        .EOFAction = 3: Try "EOFAction 3", 380
        .BOFAction = 2: Try "BOFAction 2", 380
        .RecordsetType = 3: Try "RecordsetType 3", 380
        .Refresh: Try "Refresh without a name", 0
        Set .Recordset = New Collection: Try "a Collection is no recordset", 13
        On Error GoTo 0
    End With
End Sub

Private Sub NoEngine()
    On Error Resume Next
    Order "events", "Low_Resize"
    DataForm.Data1.DatabaseName = "people.mdb"
    DataForm.Data1.Refresh: Try "Refresh without the engine", 429
    Press 3
    Forget
    DataForm.Data1.Width = 2700
    DataForm.Data1.Width = 3000
    Order "a new size", "Resize, Resize"
End Sub

Private Sub Records()
    With DataForm
        Order "it opens by itself after Load", "Text1 one, Reposition, Low_Resize"
        Check "first record", State(), "one/11/1/one/one/-1"
        .Data1.Recordset.MoveNext
        Order "MoveNext", "Validate 3 0, Text1 two, Reposition"
        Check "second record", State(), "two/22/0/two/two/1"
        .Data1.Recordset.MoveNext
        Check "Null", State(), "//1///-1"
        .Data1.Recordset.MovePrevious: .Data1.Recordset.MoveLast: .Data1.Recordset.MoveFirst: .Data1.Recordset.Move 1
        .Data1.Recordset.FindFirst "Id = 1"
        .Data1.Recordset.AbsolutePosition = 1
        Order "every way", "Validate 3 0, Text1 , Reposition, Validate 2 0, Text1 two, Reposition, Validate 4 0, Text1 , Reposition, Validate 1 0, Text1 one, Reposition, " & _
            "Validate 15 0, Text1 two, Reposition, Validate 8 0, Text1 one, Reposition, Validate 29 0, Text1 two, Reposition"
        On Error Resume Next
        .Data1.Recordset.MoveFirst: .Data1.Recordset.MovePrevious
        Check "before the first", .Data1.Recordset.BOF & " " & State(), "True //0///-1"
        Err.Clear
        .Data1.Recordset.MovePrevious: Try "and before that", 3021
        On Error GoTo 0
        .Data1.Recordset.MoveFirst
        Check "source", TypeName(.Text1.DataSource) & " " & (.Text1.DataSource Is .Data1), "Data True"
        Order "all that", "Validate 1 0, Text1 one, Reposition, Validate 2 0, Text1 , Reposition, Validate 2 0, Validate 1 0, Text1 one, Reposition"
    End With
End Sub

Private Sub Changing()
    With DataForm
        .Text1.Text = "ONE"
        Check "DataChanged", .Text1.DataChanged & " " & .Text2.DataChanged, "True False"
        .Data1.Recordset.MoveNext
        Order "a changed text is saved by the move", "Text1 ONE, Validate 3 -1, Text1 two, Reposition"
        .Data1.Recordset.MovePrevious
        Check "saved", .Data1.Recordset.Fields("Name").Value, "ONE"
        .Text1.Text = "uno": .Data1.UpdateRecord
        Check "UpdateRecord", .Data1.Recordset.Fields("Name").Value & " " & .Text1.DataChanged, "uno False"
        .Text1.Text = "x": .Data1.UpdateControls
        Check "UpdateControls", .Text1.Text & " " & .Text1.DataChanged, "uno False"
        Quiet = True: Order "(so far)", "Validate 2 0, Text1 ONE, Reposition, Text1 uno, Text1 x, Text1 uno"
        .Data1.Recordset.Edit
        .Data1.Recordset.Fields("Num").Value = 12
        .Data1.Recordset.Update
        Check "Edit and Update by the program", .Text2.Text, "12"
        .Data1.Recordset.AddNew
        Check "AddNew", State() & " " & .Data1.EditMode, "//0///-1 2"
        .Data1.Recordset.Fields("Id").Value = 4
        .Text1.Text = "four": .Text2.Text = "44"
        .Data1.Recordset.MoveFirst
        Check "a new record is saved by the move", .Data1.Recordset.RecordCount & " " & State(), "4 uno/12/1/uno/uno/-1"
        .Data1.Recordset.AddNew
        .Data1.Recordset.CancelUpdate
        Check "CancelUpdate", State(), "uno/12/1/uno/uno/-1"
        .Data1.Recordset.MoveLast
        .Data1.Recordset.Delete
        Check "Delete leaves what is shown", .Text1.Text, "four"
        .Data1.Recordset.MoveFirst
        On Error Resume Next
        .Text2.Text = "abc"
        .Data1.Recordset.MoveNext: Try "a value that does not fit stops the move", 3426
        Check "it stays", .Text2.Text & " " & .Text2.DataChanged & " " & .Data1.Recordset.Fields("Id").Value, "abc True 1"
        .Data1.UpdateRecord: Try "UpdateRecord", 524
        .Data1.UpdateControls
        .Text1.Text = String$(30, "x")
        .Data1.UpdateRecord: Try "a text that is too long", 524
        .Data1.UpdateControls
        .Text1.DataField = "Nix": Try "an unknown field", 545
        .Text1.DataField = "Num"
        Check "another field", .Text1.Text, "12"
        .Text1.DataField = "Name"
        Quiet = False
        On Error GoTo 0
    End With
End Sub

Private Sub Stopping()
    With DataForm
        Order "(so far)", ""
        .WantAction = 0
        .Data1.Recordset.MoveNext
        Check "Action = 0", .Data1.Recordset.Fields("Id").Value, 1
        .WantAction = 4
        .Data1.Recordset.MoveNext
        Check "Action = 4", .Data1.Recordset.Fields("Id").Value, 3
        .WantAction = 99: .WantSave = 0
        .Data1.Recordset.MoveFirst
        .Text1.Text = "lost"
        .Data1.Recordset.MoveNext
        .WantSave = 99
        .Data1.Recordset.MoveFirst
        Check "Save = 0", .Text1.Text, "uno"
        Order "events", "Validate 3 0, Validate 3 0, Text1 , Reposition, Validate 1 0, Text1 uno, Reposition, Text1 lost, Validate 3 -1, Text1 two, Reposition, Validate 1 0, Text1 uno, Reposition"
    End With
End Sub

Private Sub Buttons()
    With DataForm
        Press 3
        Order "next", "down, up, Validate 3 0, Text1 two, Reposition"
        Press 4
        Order "last", "down, up, Validate 4 0, Text1 , Reposition"
        Press 3
        Order "next on the last one", "down, up"
        Press 2: Press 1
        Order "previous, first", "down, up, Validate 2 0, Text1 two, Reposition, down, up, Validate 1 0, Text1 uno, Reposition"
        Press 2
        Order "previous on the first one", "down, up"
        .Data1.BOFAction = 1
        Press 2
        Check "BOFAction 1", .Data1.Recordset.BOF, True
        Press 2: Press 1
        Order "events", "down, up, Validate 2 0, Text1 , Reposition, down, up, down, up, Validate 1 0, Text1 uno, Reposition"
        .Data1.EOFAction = 2
        Press 4: Press 3
        Check "EOFAction 2", .Data1.EditMode, 2
        Press 2
        Check "back from the new one", .Data1.EditMode & " " & .Data1.Recordset.Fields("Id").Value, "0 3"
        .Data1.EOFAction = 0: .Data1.BOFAction = 0
        Press 1
        Order "events", "down, up, Validate 4 0, Text1 , Reposition, down, up, Validate 3 0, Reposition, Validate 5 0, Reposition, down, up, Validate 2 0, Reposition, down, up, Validate 1 0, Text1 uno, Reposition"
        .Text2.Text = "abc"
        Press 3
        Order "a value that does not fit", "down, up, Validate 3 -1, Error 3421 3426"
        .Data1.UpdateControls
        .Data1.Recordset.CancelUpdate
        .Data1.Width = 2700: .Data1.Width = 3000
        Order "a new size", "Resize, Resize"
    End With
End Sub

Private Sub Sharing()
    Dim db As Object, rs As Object
    With DataForm
        Set .Data2.Recordset = .Data1.Recordset
        Check "two with one recordset", .Text3.Text, "uno"
        .Data2.Recordset.MoveNext
        Check "both go on", .Text1.Text & " " & .Text3.Text, "two two"
        Set .Data2.Recordset = Nothing
        Check "the other keeps it", .Data1.Recordset.Fields("Id").Value & " " & (.Data2.Recordset Is Nothing), "2 True"
        ' one that the program made, and moves itself
        Set db = mEngine.Workspaces(0).OpenDatabase(.File)
        Set rs = db.OpenRecordset("SELECT * FROM T ORDER BY Id", 2)
        Set .Data2.Recordset = rs
        Check "the program's own", .Text3.Text & " " & .Data2.RecordSource, "uno SELECT * FROM T ORDER BY Id"
        rs.MoveNext
        Settle
        Check "moved by the program", .Text3.Text, "two"
        .Text3.Text = "zwei"
        rs.MoveFirst
        Settle
        Check "what was changed is saved", .Text3.Text & " " & db.OpenRecordset("SELECT Name FROM T WHERE Id = 2").Fields(0).Value, "uno zwei"
        Set .Data2.Recordset = Nothing
        rs.Close: db.Close
        .Data1.RecordSource = "SELECT * FROM T WHERE Id > 100": .Data1.EOFAction = 2: .Data1.Refresh
        Check "no records and EOFAction 2", .Data1.EditMode, 2
        .Data1.EOFAction = 0: .Data1.RecordSource = "T": .Data1.RecordsetType = 0: .Data1.Refresh
        Check "a table", .Data1.Recordset.Type & " " & .Text1.Text, "1 uno"
        .Data1.RecordsetType = 2: .Data1.Refresh
        Check "a snapshot", .Data1.Recordset.Type & " " & .Data1.Recordset.Updatable, "4 False"
        .Data1.RecordsetType = 1: .Data1.Refresh
        Check "Database", TypeName(.Data1.Database), "Database"
        On Error Resume Next
        .Data1.RecordSource = "Nix": .Data1.Refresh: Try "a table that is not there", 3078
        .Data1.DatabaseName = "nowhere.mdb": .Data1.Refresh: Try "a file that is not there", 3024
        .Data1.Connect = "Nix;": .Data1.Refresh: Try "an unknown Connect", 3170
        .Data1.Connect = "Access": .Data1.DatabaseName = .File: .Data1.RecordSource = "T": .Data1.Refresh: Try "and again", 0
        Quiet = True: Settle: Quiet = False
    End With
End Sub

Private Sub Pictures()
    With DataForm
        Set .Picture1.Picture = .Icon
        .Data1.Recordset.MoveNext
        Check "no picture", .Picture1.Picture.Handle = 0, True
        .Data1.Recordset.MoveFirst
        Check "the picture came back", .Picture1.Picture.Handle <> 0, True
    End With
End Sub

' A bound control's DataFormat with the fields of the engine: what is shown, and what comes back into the field.
Private Sub Formats()
    With DataForm
        Set .Text3.DataFormat = New StdDataFormat
        .Text3.DataField = ""
        .Data2.DatabaseName = .File: .Data2.RecordSource = "F": .Data2.Refresh
        Formatted "money", "Price", "#,##0.00", Format$(1234.5, "#,##0.00"), Format$(9876.25, "#,##0.00"), "Currency " & CStr(CCur(9876.25))
        Formatted "nothing", "Price", "#,##0.00", Format$(9876.25, "#,##0.00"), "", "Null"
        Formatted "a date", "Born", "Long Date", Format$(#2/3/2001#, "Long Date"), Format$(#11/5/2003#, "Long Date"), "Date " & CStr(#11/5/2003#)
        Formatted "a number", "Size", "0.000", Format$(0.25, "0.000"), Format$(2.5, "0.000"), "Double " & CStr(2.5)
        .Text3.DataFormat.Type = fmtBoolean
        .Text3.DataFormat.TrueValue = "Yes": .Text3.DataFormat.FalseValue = "No"
        Formatted "yes or no", "Flag", "", "Yes", "No", "Boolean False"
        .Data2.Recordset.MoveNext
        Check "the next record", .Text3.Text, "No"
    End With
End Sub

' Field Name of the first record is shown as Shown; Typed makes it Held.
Private Sub Formatted(ByVal Title As String, ByVal Name As String, ByVal Look As String, ByVal Shown As String, ByVal Typed As String, ByVal Held As String)
    Dim v As Variant
    With DataForm
        If Look <> "" Then .Text3.DataFormat.Format = Look
        .Text3.DataField = Name
        Check Title, .Text3.Text, Shown
        .Text3.Text = Typed
        .Data2.Recordset.MoveNext
        .Data2.Recordset.MoveFirst
        v = .Data2.Recordset.Fields(Name).Value
        If IsNull(v) Then Check Title & ", back", "Null", Held Else Check Title & ", back", TypeName(v) & " " & CStr(v), Held
    End With
End Sub

Private Sub Leave()
    Forget
    DataForm.WantAction = 0
    Unload DataForm
    Order "Action = 0 keeps the form", IIf(mEngine Is Nothing, "QueryUnload", "Validate 11 0")
    DataForm.WantAction = 99
    If Not mEngine Is Nothing Then Unload DataForm: Order "Unload", "Validate 11 0, QueryUnload"
    Check "forms", Forms.Count, 0
End Sub
