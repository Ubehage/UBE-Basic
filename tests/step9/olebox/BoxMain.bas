Attribute VB_Name = "BoxMain"
' The OLE container: with the test server on Windows, and what is left of it on Linux.
Option Explicit

#If Linux = 0 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
Private Declare Function RegisterClipboardFormatA Lib "user32" (ByVal Name As String) As Long
Private Declare Function GetMenu Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function GetMenuItemCount Lib "user32" (ByVal hMenu As LongPtr) As Long
Private Declare Function GetMenuStringA Lib "user32" (ByVal hMenu As LongPtr, ByVal Id As Long, ByVal Text As String, ByVal Most As Long, ByVal Flags As Long) As Long

' The names on the form's menu bar.
Private Function Bar() As String
    Dim h As LongPtr, k As Long, n As Long, s As String
    h = GetMenu(BoxForm.hWnd)
    For k = 0 To GetMenuItemCount(h) - 1
        s = Space$(50)
        n = GetMenuStringA(h, k, s, 50, &H400)
        Bar = Bar & Left$(s, n)
    Next
End Function

' The mouse at a place in the control, in pixels.
Private Sub Go(ByVal C As Control, ByVal X As Long, ByVal Y As Long)
    Dim edge As Single
    edge = (BoxForm.Width - BoxForm.ScaleWidth) / 2
    SetCursorPos X + (BoxForm.Left + edge + C.Left) / Screen.TwipsPerPixelX, _
        Y + (BoxForm.Top + BoxForm.Height - BoxForm.ScaleHeight - edge + C.Top) / Screen.TwipsPerPixelY
    mouse_event 1, 0, 0, 0, 0
    Settle 0.1
End Sub

Private Sub Click(Optional ByVal Times As Long = 1)
    Do While Times > 0
        mouse_event 2, 0, 0, 0, 0
        mouse_event 4, 0, 0, 0, 0
        Times = Times - 1
    Loop
    Settle 0.5
End Sub

Public Function NamedFormat(ByVal Name As String) As Integer
    Dim k As Long
    k = RegisterClipboardFormatA(Name)
    NamedFormat = k - 65536
End Function

' The mouse on its way, while the drag waits for it.
Public Sub Drag(ByVal Step1 As Long)
    Dim edge As Single
    edge = (BoxForm.Width - BoxForm.ScaleWidth) / 2
    If Step1 < 5 Then
        SetCursorPos (BoxForm.Left + edge + BoxForm.Many(1).Left) / Screen.TwipsPerPixelX + 160 - 10 * Step1, _
            (BoxForm.Top + BoxForm.Height - BoxForm.ScaleHeight - edge + BoxForm.Many(1).Top) / Screen.TwipsPerPixelY + 60
        mouse_event 1, 0, 0, 0, 0
    Else
        mouse_event 4, 0, 0, 0, 0
    End If
End Sub

Private Sub Dropping()
    Dim c As OLE
    Set c = BoxForm.Many(1)
    c.Delete
    BoxForm.txtNote.SetFocus
    Forget
    Go BoxForm.Source, 20, 15
    mouse_event 2, 0, 0, 0, 0
    Settle 2
    Check "a file is dropped", c.OLEType & " " & c.Class, "1 Paint.Picture"
    Order "and heard", "Many(1) Resize, dropped 1"
    c.OLEDropAllowed = False
    c.Delete
    Forget
    Go BoxForm.Source, 20, 15
    mouse_event 2, 0, 0, 0, 0
    Settle 2
    Check "OLEDropAllowed off", c.OLEType, 3
    Order "nothing taken", "dropped 0"
    c.OLEDropAllowed = True
End Sub

' An object in a field of a database, when there is an engine.
Private Sub Bound()
    Dim e As Object, db As Object, f As String, b() As Byte, k As Long
    f = App.Path & "\boxes.mdb"
    On Error Resume Next
    Kill f
    Set e = CreateObject("DAO.DBEngine.120")
    On Error GoTo 0
    If e Is Nothing Then Say "(no database engine here)": Exit Sub
    Set db = e.CreateDatabase(f, ";LANGID=0x0409;CP=1252;COUNTRY=0", 64)
    db.Execute "CREATE TABLE T (Id INTEGER, Thing LONGBINARY)"
    db.Execute "INSERT INTO T VALUES (1, NULL)"
    db.Execute "INSERT INTO T VALUES (2, NULL)"
    db.Close
    BoxForm.Data1.DatabaseName = f
    BoxForm.Data1.RecordSource = "SELECT * FROM T ORDER BY Id"
    BoxForm.Data1.Refresh
    Check "an empty field", BoxForm.Field.OLEType, 3
    BoxForm.Field.CreateEmbed "", "UbeTest.Box"
    BoxForm.Field.object.Text = "kept"
    BoxForm.Data1.Recordset.MoveNext
    Settle
    Check "the next record", BoxForm.Field.OLEType, 3
    BoxForm.Field.CreateEmbed App.Path & "\Picture.bmp"
    BoxForm.Data1.Recordset.MovePrevious
    Settle
    Check "the object of the first", BoxForm.Field.OLEType & " " & BoxForm.Field.Class, "1 UbeTest.Box"
    If BoxForm.Field.OLEType = 1 Then Check "as it was", BoxForm.Field.object.Text, "kept"
    b = BoxForm.Data1.Recordset.Fields("Thing").Value
    Check "as Access writes it", Hex$(b(1)) & Hex$(b(0)), "1C15"
    BoxForm.Data1.Recordset.MoveNext
    Settle
    Check "a picture", BoxForm.Field.Class, "Paint.Picture"
End Sub

Private Sub Press(ByVal Text As String)
    SendKeys Text, True
    Settle 0.3
End Sub
#End If

' The number of the error of an operation.
Private Function Fails(ByVal C As OLE, ByVal What As String, Optional ByVal Arg As Variant) As Long
    Dim x As Variant
    On Error Resume Next
    Select Case What
    Case "CreateEmbed": C.CreateEmbed "", Arg
    Case "CreateLink": C.CreateLink Arg
    Case "Paste": C.Paste
    Case "Copy": C.Copy
    Case "Read": C.ReadFromFile Arg
    Case "Save": C.SaveToFile Arg
    Case "DoVerb": C.DoVerb Arg
    Case "InsertObjDlg": C.InsertObjDlg
    Case "PasteSpecialDlg": C.PasteSpecialDlg
    Case "Action": C.Action = Arg
    Case "Runs": C.AppIsRunning = True
    Case "DataText": x = C.DataText
    End Select
    Fails = Err.Number
End Function

Sub Main()
    If Dir$(App.Path & "/OleTest.txt") <> "" Then Kill App.Path & "/OleTest.txt"
    BoxForm.Show
    Settle 1
    Forget
#If Linux Then
    OnLinux
#Else
    SetWindowPos BoxForm.hWnd, -1, 0, 0, 0, 0, 3
    Settle 0.5
    If Trim$(Command$) = "dialogs" Then
        Dialogs
    Else
        Made
        Data
        Files
        Links
        InPlace
        Pointing
        Dropping
        Bound
    End If
#End If
    Finish
    Settle 2
    Quiet = True
    Unload BoxForm
End Sub

#If Linux Then
Private Sub OnLinux()
    Dim c As OLE, k As Variant
    Set c = BoxForm.Drawn
    Check "the object of the .frx is not loaded", c.OLEType & " " & c.Class, "3 "
    Set c = BoxForm.Box
    c.Class = "Paint.Picture": c.SourceDoc = "x.bmp": c.SourceItem = "part": c.HostName = "me": c.SizeMode = 3: c.AutoActivate = 1: c.UpdateOptions = 2
    Check "settings are kept", c.Class & " " & c.SourceDoc & " " & c.SourceItem & " " & c.HostName & " " & c.SizeMode & " " & c.AutoActivate & " " & c.UpdateOptions, "Paint.Picture x.bmp part me 3 1 2"
    Check "what it has", c.OLEType & " " & c.PasteOK & " " & c.ObjectVerbsCount & " " & c.ObjectGetFormatsCount & " " & c.ObjectAcceptFormatsCount & " " & (c.object Is Nothing) & " " & c.AppIsRunning & " " & c.LpOleObject & " " & c.hWnd, "3 False 0 0 0 True False 0 0"
    For Each k In Array("CreateEmbed", "CreateLink", "Paste", "Copy", "Read", "Save", "DoVerb", "InsertObjDlg", "PasteSpecialDlg", "Action", "Runs", "DataText")
        Check k, Fails(c, k, 1), 429
    Next
    c.SetFocus
    Order "its events", "GotFocus"
    c.BackColor = vbCyan
    Check "BackColor", c.BackColor, vbCyan
    BoxForm.Many(1).Move 3300, 2300, 2000, 2000
    Check "a control array", BoxForm.Many.Count & " " & BoxForm.Many(1).Width, "2 2000"
End Sub
#Else

' Objects that the program makes.
Private Sub Made()
    Dim c As OLE
    Check "the object of the .frx", BoxForm.Drawn.OLEType & " " & BoxForm.Drawn.Class, "1 Paint.Picture"
    Set c = BoxForm.Box
    c.CreateEmbed "", "UbeTest.Box"
    Check "made", c.OLEType & " " & c.Class & " " & TypeName(c.object) & " " & c.object.Text, "1 UbeTest.Box Box box"
    Order "Resize", "Resize 1200 2325"
    Check "HostNames", c.object.Heard, "hostOleTest/Box"
    Check "verbs", c.ObjectVerbsCount & c.ObjectVerbs(0) & c.ObjectVerbs(1) & c.ObjectVerbs(2) & c.ObjectVerbFlags(2), "3&Edit&Edit&Second0"
    Check "a verb that is not there", Fails(c, "DoVerb", 3), 31034
    c.DoVerb 2
    Check "the second verb", c.object.Text & " " & c.object.Heard, "verb one verb1"
    Order "it looks different", "Updated 0"
    c.object.Tell 1: c.object.Tell 3: c.object.Tell 2
    Order "saved, renamed, closed", "Updated 1, Updated 3, Updated 2"
    BoxForm.WideNew = 3000
    c.SizeMode = 2
    Check "autosize", c.Width & " " & c.Height, "2325 1200"
    c.CreateEmbed "", "UbeTest.Box"
    Check "autosize takes what Resize says", c.Width & " " & c.Height, "3000 1200"
    BoxForm.WideNew = 0
    Forget
    c.object.Grow 5000, 3000
    Order "a larger object", "Resize 1755 2895, Updated 0"
    Check "autosize follows it", c.Width & " " & c.Height, "2895 1755"
    c.object.Grow 4000, 2000
    c.SizeMode = 1
    c.Move 3300, 120, 3000, 2000
    Check "Picture", c.Picture.Type, vbPicTypeMetafile
    Forget
    BoxForm.Many(1).CreateEmbed App.Path & "\Picture.bmp"
    Check "embedded from a file", BoxForm.Many(1).OLEType & " " & BoxForm.Many(1).Class, "1 Paint.Picture"
    Order "of a control array", "Many(1) Resize"
    Check "only links", Fails(BoxForm.Many(0), "CreateEmbed", "UbeTest.Box"), 31032
End Sub

' Formats and the Clipboard.
Private Sub Data()
    Dim c As OLE, d As OLE
    Set c = BoxForm.Box
    Set d = BoxForm.Many(1)
    Check "it gives", c.ObjectGetFormatsCount & " " & c.ObjectGetFormats(0) & " " & c.ObjectGetFormats(1), "2 CF_TEXT CF_UNICODETEXT"
    Check "it takes", c.ObjectAcceptFormatsCount & " " & c.ObjectAcceptFormats(0), "1 CF_UNICODETEXT"
    c.Format = "CF_UNICODETEXT"
    c.DataText = "a " & ChrW$(960) & ChrW$(230)
    Check "DataText goes there", c.object.Text = "a " & ChrW$(960) & ChrW$(230), True
    Check "and comes back", c.DataText = "a " & ChrW$(960) & ChrW$(230), True
    Check "Data", c.Data <> 0, True
    c.object.Text = "r" & ChrW$(248) & "d"
    c.Format = "CF_TEXT"
    Check "as CF_TEXT", c.DataText = "r" & ChrW$(248) & "d", True
    c.Format = "CF_BITMAP"
    Check "a format that it does not have", Fails(c, "DataText"), 31017
    Clipboard.Clear
    Check "nothing to paste", d.PasteOK & " " & Fails(d, "Paste"), "False 31007"
    c.Copy
    Check "PasteOK", d.PasteOK, True
    d.Paste
    Check "pasted", d.OLEType & " " & d.Class & " " & (d.object.Text = "r" & ChrW$(248) & "d"), "1 UbeTest.Box True"
    Check "not where only links may be", BoxForm.Many(0).PasteOK, False
    Clipboard.Clear
    Forget
End Sub

' SaveToFile and ReadFromFile, in the middle of a file.
Private Sub Files()
    Dim c As OLE, d As OLE, s As String, f As String
    Set c = BoxForm.Box
    Set d = BoxForm.Many(1)
    c.object.Text = "filed"
    f = App.Path & "\Box.tmp"
    If Dir$(f) <> "" Then Kill f
    Open f For Binary As #7
    s = "head": Put #7, , s
    c.SaveToFile 7
    s = "tail": Put #7, , s
    Check "FileNumber", c.FileNumber, 7
    c.object.Text = "after"
    d.Delete
    Check "deleted", d.OLEType, 3
    Seek #7, 5
    d.ReadFromFile 7
    Check "read", d.object.Text, "filed"
    s = Space$(4): Get #7, , s
    Check "and then", s, "tail"
    Close #7
    Kill f
    BoxForm.Drawn.SaveToFile FreeFile1(f)
    Close
    Open f For Binary As #8
    d.Action = 10
    d.FileNumber = 8
    d.Action = 12
    Close #8
    Check "Action 12, a picture", d.OLEType & " " & d.Class, "1 Paint.Picture"
    Kill f
    BoxForm.Drawn.SaveToOle1File FreeFile1(f)
    Close
    Open f For Binary As #8
    d.ReadFromFile 8
    Close #8
    Check "in OLE 1's format", d.OLEType & " " & d.Class, "1 Paint.Picture"
    Kill f
    Forget
End Sub

Private Function FreeFile1(ByVal File As String) As Integer
    FreeFile1 = FreeFile
    Open File For Binary As #FreeFile1
End Function

Private Sub Links()
    Dim c As OLE, f As String, was As Long
    Set c = BoxForm.Many(0)
    f = App.Path & "\Linked.bmp"
    FileCopy App.Path & "\Picture.bmp", f
    c.UpdateOptions = 2
    c.CreateLink f
    Check "a link", c.OLEType & " " & c.Class & " " & (LCase$(c.SourceDoc) = LCase$(f)), "0 Paint.Picture True"
    Forget
    c.Update
    Settle 1
    Check "Update", c.OLEType, 0
    Forget
    Check "a link to nothing", Fails(BoxForm.Many(1), "CreateLink", App.Path & "\none.bmp"), 31031
End Sub

' The server's window in the form.
Private Sub InPlace()
    Dim c As OLE, s As String
    Set c = BoxForm.Box
    c.object.Text = "box"
    Go BoxForm.txtNote, 20, 10
    Click
    Check "the form is the active window", BoxForm.ActiveControl.Name, "txtNote"
    Forget
    s = c.object.Heard
    Check "the form's menus", Bar(), "&File&Mine&View&Help"
    c.DoVerb 0
    Settle 0.3
    Check "in place", (c.hWnd <> 0) & " " & BoxForm.ActiveControl.Name, "True Box"
    Order "the focus", "GotFocus"
    Check "the menus together", Bar(), "&File&Box&View&Help"
    Check "what the server heard", Left$(c.object.Heard, 16), "verb0 menus1,1,1"
    Settle 0.5
    Press "xy"
    Check "typing in it", c.object.Text, "boxxy"
    Press "{F5}"
    Check "a key that the server takes", c.object.Heard, "F5"
    Press "%fo"
    Forget1 "a menu of the form", "Open"
    Press "%bc"
    Check "a menu of the server", c.object.Text & " " & c.object.Heard, "chosen menu1001"
    Forget
    c.object.Move 10, 12, 100, 60
    Order "ObjectMove", "ObjectMove 3450 300 1560 960"
    c.object.Move 0, 0, 100, 60
    Forget
    s = c.object.Heard
    c.Move 3300, 120, 2500, 1500
    Check "the control's size", Len(c.object.Heard) > 0, True
    c.Move 3300, 120, 3000, 2000
    BoxForm.txtNote.SetFocus
    Settle 0.3
    Check "the focus elsewhere", (c.hWnd <> 0) & " " & Bar(), "False &File&Mine&View&Help"
    Check "LostFocus", InStr(Seen(), "LostFocus") > 0, True
    c.DoVerb -5
    Check "in place without menus", (c.hWnd <> 0) & " " & Bar(), "True &File&Mine&View&Help"
    c.DoVerb -3
    Check "hidden", c.hWnd <> 0, False
    c.MiscFlags = 2
    Check "MiscFlags 2: not in place", Fails(c, "DoVerb", 0) & " " & (c.hWnd <> 0), "31027 False"
    c.MiscFlags = 0
    s = c.object.Heard
    Forget
End Sub

' What was heard, forgotten.
Private Function Seen() As String
    Seen = TakeSeen()
End Function

' (Updated events may come between)
Private Sub Forget1(ByVal Title As String, ByVal Want As String)
    Check Title, InStr(TakeSeen(), Want) > 0, True
End Sub

' The mouse and the keyboard on the control.
Private Sub Pointing()
    Dim c As OLE, s As String
    Set c = BoxForm.Box
    BoxForm.txtNote.SetFocus
    Settle 0.3: Forget: s = c.object.Heard
    Go c, 100, 60
    Click
    Order "a click", "GotFocus, Click"
    Settle 0.6
    Click 2
    Check "a double click activates", c.hWnd <> 0, True
    Check "with its message", Left$(c.object.Heard, 9), "verb0m203"
    Check "DblClick does not come then", InStr(TakeSeen(), "DblClick"), 0
    BoxForm.txtNote.SetFocus
    Settle 0.3
    c.AutoActivate = 0
    Go c, 100, 60
    Click 2
    Check "AutoActivate 0", c.hWnd <> 0, False
    Forget1 "but DblClick", "DblClick"
    c.AutoActivate = 1
    BoxForm.txtNote.SetFocus
    Settle 0.3
    c.SetFocus
    Settle 0.3
    Check "AutoActivate 1: with the focus", c.hWnd <> 0, True
    BoxForm.txtNote.SetFocus
    Settle 0.3
    c.AutoActivate = 2
    c.SetFocus
    Settle 0.3: s = c.object.Heard
    Press "{ENTER}"
    Check "Enter", c.hWnd <> 0, True
    BoxForm.txtNote.SetFocus
    Settle 0.3
    c.object.Text = "box": s = c.object.Heard
    Go c, 100, 60
    mouse_event 8, 0, 0, 0, 0
    mouse_event 16, 0, 0, 0, 0
    SendKeys "s", False
    Settle 0.7
    Check "the menu of verbs", c.object.Text & " " & c.object.Heard, "verb one verb1"
    c.AutoVerbMenu = False
    c.object.Text = "box"
    mouse_event 8, 0, 0, 0, 0
    mouse_event 16, 0, 0, 0, 0
    Settle 0.5
    Check "AutoVerbMenu off", c.object.Text, "box"
    c.AutoVerbMenu = True
End Sub

' The person at the machine: Escape, and then twice Enter.
Private Sub Dialogs()
    Dim k As Long
    BoxForm.Box.CreateEmbed "", "UbeTest.Box"
    BoxForm.Box.Copy
    Go BoxForm.txtNote, 20, 10
    Click
    k = BoxForm.Many(1).OLEType
    BoxForm.Many(1).InsertObjDlg
    Check "cancelled", BoxForm.Many(1).OLEType, k
    BoxForm.Many(1).InsertObjDlg
    Check "the first in the list", BoxForm.Many(1).Class, "Paint.Picture"
    BoxForm.Many(1).PasteSpecialDlg
    Check "Paste Special", BoxForm.Many(1).Class, "UbeTest.Box"
End Sub
#End If
