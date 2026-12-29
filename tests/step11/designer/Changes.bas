Attribute VB_Name = "Changes"
' Changes a form as the designer's windows do, without a window, and looks at the text that comes out. The form that is left goes with its .frx and
' a project into the folder of the command line, so that UBE and VB6 can build it (README.md).
Option Explicit

Private mGood As Long, mWrong As Long
Private mDesk As Desk
Private d As Designer

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Replace(Found, vbCrLf, "/") & " | expected " & Replace(Expected, vbCrLf, "/")
End Sub

' The lines of a control, without its first and last line, "|" between them and with single blanks.
Private Function Lines(ByVal Name As String) As String
    Dim s As String, w() As String, k As Long
    s = d.Tree.TextOf(d.Tree.Named(Name))
    w = Split(s, vbCrLf)
    For k = 1 To UBound(w) - 2
        Lines = Lines & IIf(k > 1, "|", "") & Trim$(w(k))
    Next
    Do While InStr(Lines, "  ") > 0
        Lines = Replace(Lines, "  ", " ")
    Loop
End Function

Private Function OrderOn(ByVal Name As String) As String
    Dim it As FormItem
    For Each it In d.Tree.Named(Name).Kids
        OrderOn = OrderOn & it.FullName & " "
    Next
End Function

Private Function Place(ByVal Name As String) As String
    Dim x As Double, y As Double, w As Double, h As Double
    d.GetPlace d.Tree.Named(Name), x, y, w, h
    Place = x & "," & y & "," & w & "," & h
End Function

Private Sub PickThem(ByVal Names As String)
    Dim w() As String, k As Long
    w = Split(Names, " ")
    d.Pick Nothing
    For k = 0 To UBound(w)
        d.PickAlso d.Tree.Named(w(k))
    Next
End Sub

Public Sub Main()
    Dim start As String, s As String, it As FormItem, h1 As String, h2 As String, k As Long, folder As String, steps As Long
    Console.Show
    Set mDesk = New Desk
    Set d = mDesk.Design
    start = NewModuleText("form", "Form1")
    start = Left$(start, HeadSize(start, k))
    d.BinName = "Form1.frx"
    Same "take", d.Take(start), ""
    Same "a new form", start, "VERSION 5.00" & vbCrLf & "Begin VB.Form Form1 " & vbCrLf & "   Caption         =   ""Form1""" & vbCrLf & "   ClientHeight    =   3195" & vbCrLf & _
        "   ClientLeft      =   60" & vbCrLf & "   ClientTop       =   345" & vbCrLf & "   ClientWidth     =   4680" & vbCrLf & "   LinkTopic       =   ""Form1""" & vbCrLf & _
        "   ScaleHeight     =   3195" & vbCrLf & "   ScaleWidth      =   4680" & vbCrLf & "   StartUpPosition =   3  'Windows Default" & vbCrLf & "End" & vbCrLf & _
        "Attribute VB_Name = ""Form1""" & vbCrLf & "Attribute VB_GlobalNameSpace = False" & vbCrLf & "Attribute VB_Creatable = False" & vbCrLf & "Attribute VB_PredeclaredId = True" & vbCrLf & _
        "Attribute VB_Exposed = False" & vbCrLf

    ' ---- new controls
    Set it = d.AddControl("VB.CommandButton", d.Root, 120, 240, 1215, 495)
    Same "button", Lines("Command1"), "Caption = ""Command1""|Height = 495|Left = 120|TabIndex = 0|Top = 240|Width = 1215"
    Set it = d.AddControl("VB.TextBox", d.Root, 120, 960, 1215, 495)
    Same "text box", Lines("Text1"), "Height = 495|Left = 120|TabIndex = 1|Text = ""Text1""|Top = 960|Width = 1215"
    Set it = d.AddControl("VB.Label", d.Root, 1500, 240, 1215, 255)
    Set it = d.AddControl("VB.Frame", d.Root, 2400, 960, 2055, 1575)
    Set it = d.AddControl("VB.CheckBox", it, 120, 240, 1335, 255)
    Same "on the frame", Lines("Frame1"), "Caption = ""Frame1""|Height = 1575|Left = 2400|TabIndex = 3|Top = 960|Width = 2055|Begin VB.CheckBox Check1|Caption = ""Check1""|" & _
        "Height = 255|Left = 120|TabIndex = 4|Top = 240|Width = 1335|End"
    Set it = d.AddControl("VB.PictureBox", d.Root, 120, 1560, 1215, 495)
    Same "picture box", Lines("Picture1"), "Height = 495|Left = 120|ScaleHeight = 435|ScaleWidth = 1155|TabIndex = 5|Top = 1560|Width = 1215"
    Set it = d.AddControl("VB.Timer", d.Root, 3000, 120, 420, 420)
    Same "timer", Lines("Timer1"), "Left = 3000|Top = 120"
    Set it = d.AddControl("VB.Line", d.Root, 1500, 2400, 600, -300)
    Same "line", Lines("Line1"), "X1 = 1500|X2 = 2100|Y1 = 2400|Y2 = 2100"
    Set it = d.AddControl("VB.CommandButton", d.Root, 1500, 1560, 735, 495)
    Same "second name", it.Name, "Command2"
    Same "front to back", OrderOn("Form1"), "Command2 Timer1 Picture1 Frame1 Text1 Command1 Line1 Label1 "

    ' ---- moving, sizing, aligning
    PickThem "Command1 Text1"
    d.MoveBy 120, 0
    Same "moved", Place("Command1") & " " & Place("Text1"), "240,240,1215,495 240,960,1215,495"
    d.SizeBy 120, 120
    Same "sized", Place("Command1") & " " & Place("Text1"), "240,240,1335,615 240,960,1335,615"
    PickThem "Label1 Command2 Command1"
    d.AlignTo "tops"
    Same "tops", Place("Label1") & " " & Place("Command2"), "1500,240,1215,255 1500,240,735,495"
    d.Undo
    Same "undone", Place("Command2"), "1500,1560,735,495"
    d.AlignTo "lefts"
    Same "lefts", Place("Label1") & " " & Place("Command2"), "240,240,1215,255 240,1560,735,495"
    d.Undo
    d.SameSize "both"
    Same "same size", Place("Label1") & " " & Place("Command2"), "1500,240,1335,615 1500,1560,1335,615"
    d.Undo
    PickThem "Command1 Text1 Picture1"
    d.PutGaps True, "none"
    Same "no gaps", Place("Command1") & " " & Place("Text1") & " " & Place("Picture1"), "240,330,1335,615 240,945,1335,615 120,1560,1215,495"
    d.PutGaps True, "more"
    Same "more gaps", Place("Command1") & " " & Place("Text1") & " " & Place("Picture1"), "240,90,1335,615 240,825,1335,615 120,1560,1215,495"
    d.Undo: d.Undo
    d.PutGaps True, "equal"
    Same "equal gaps", Place("Command1") & " " & Place("Text1") & " " & Place("Picture1"), "240,240,1335,615 240,900,1335,615 120,1560,1215,495"
    d.Undo
    PickThem "Frame1"
    d.Center False
    Same "centred", Place("Frame1"), "1320,960,2055,1575"
    d.Undo
    d.PutOrder True
    Same "to front", OrderOn("Form1"), "Frame1 Command2 Timer1 Picture1 Text1 Command1 Line1 Label1 "
    d.PutOrder False
    Same "to back", OrderOn("Form1"), "Command2 Timer1 Picture1 Text1 Command1 Frame1 Line1 Label1 "
    d.Undo: d.Undo

    ' ---- arrow keys join into one step
    PickThem "Command1"
    h1 = d.Head
    d.MoveBy 120, 0, "keys": d.MoveBy 120, 0, "keys": d.MoveBy 0, 120, "keys"
    Same "keys", Place("Command1"), "480,360,1335,615"
    d.Undo
    Same "one step", IIf(d.Head = h1, "yes", "no"), "yes"
    Same "selected again", d.Lead.Name, "Command1"

    ' ---- properties
    Same "caption", d.SetProp("Caption", "Say ""Hi"""), ""
    Same "caption", Lines("Command1"), "Caption = ""Say """"Hi""""""|Height = 615|Left = 240|TabIndex = 0|Top = 240|Width = 1335"
    Same "default", d.SetProp("Default", "t"), ""
    Same "enabled", d.SetProp("Enabled", "False") & d.SetProp("Style", "1") & d.SetProp("BackColor", "&HFF&"), ""
    Same "properties", Lines("Command1"), "BackColor = &H000000FF&|Caption = ""Say """"Hi""""""|Default = -1 'True|Enabled = 0 'False|Height = 615|Left = 240|Style = 1 'Graphical|TabIndex = 0|Top = 240|Width = 1335"
    Same "back to the default", d.SetProp("Enabled", "True"), ""
    Same "no line", CStr(d.Tree.Named("Command1").Has("Enabled")), "False"
    h1 = d.Head
    Same "bad flag", d.SetProp("Enabled", "maybe"), "Invalid property value"
    Same "bad colour", d.SetProp("BackColor", "&HGG"), "Invalid property value"
    Same "bad name", d.SetProp("(Name)", "1x"), "Not a legal object name: '1x'"
    Same "nothing changed", IIf(d.Head = h1, "yes", "no"), "yes"
    PickThem "Command2"
    Same "one default", d.SetProp("Default", "True"), ""
    Same "only one", CStr(d.Tree.Named("Command1").Has("Default")), "False"
    PickThem "Text1"
    Same "multi", d.SetProp("MultiLine", "True"), ""
    Same "text beside", d.Tree.Named("Text1").Value("Text"), """Form1.frx"":0000"
    Same "lines", d.SetProp("Text", "One" & vbCrLf & "Two" & vbCrLf & "Three"), ""
    Same "bars", d.SetProp("ScrollBars", "2 - Vertical"), ""
    Same "read back", d.Shown(d.Lead, "Text"), "One" & vbCrLf & "Two" & vbCrLf & "Three"
    Same "shown", d.Shown(d.Lead, "ScrollBars") & "; " & d.Shown(d.Lead, "Locked") & "; " & d.Shown(d.Lead, "BackColor") & "; " & d.Shown(d.Lead, "Font"), "2 - Vertical; False; &H80000005&; MS Sans Serif"
    PickThem "Command2 Text1"
    d.SetFont "Tahoma", 9.75, 0, 700, False, True, False
    Same "font", Lines("Command2"), "Caption = ""Command2""|Default = -1 'True|BeginProperty Font|Name = ""Tahoma""|Size = 9.75|Charset = 0|Weight = 700|Underline = 0 'False|Italic = -1 'True|" & _
        "Strikethrough = 0 'False|EndProperty|Height = 495|Left = 1500|TabIndex = 6|Top = 1560|Width = 735"
    PickThem "Frame1"
    Same "flat", d.SetProp("Appearance", "0"), ""
    Same "flat", Left$(Lines("Frame1"), 101), "Appearance = 0 'Flat|BackColor = &H80000005&|Caption = ""Frame1""|ForeColor = &H80000008&|Height = 1575"
    d.Undo

    ' ---- TabIndex
    PickThem "Command2"
    Same "tab", d.SetProp("TabIndex", "0"), ""
    s = ""
    For Each it In d.ControlsByTab(False)
        s = s & it.Name & it.Value("TabIndex") & " "
    Next
    Same "tab order", s, "Command20 Command11 Text12 Label13 Frame14 Check15 Picture16 "

    ' ---- units
    d.Pick Nothing
    Same "pixels", d.SetProp("ScaleMode", "3"), ""
    Same "in pixels", Lines("Command2"), "Caption = ""Command2""|Default = -1 'True|BeginProperty Font|Name = ""Tahoma""|Size = 9.75|Charset = 0|Weight = 700|Underline = 0 'False|Italic = -1 'True|" & _
        "Strikethrough = 0 'False|EndProperty|Height = 33|Left = 100|TabIndex = 0|Top = 104|Width = 49"
    Same "the frame's stay", Place("Check1"), "120,240,1335,255"
    Same "form", d.Root.Value("ScaleWidth") & " " & d.Root.Value("ScaleMode") & " " & d.Root.Value("ClientWidth"), "312 3 4680"
    d.SizeForm 6000, 3600
    Same "form larger", d.Root.Value("ScaleWidth") & " " & d.Root.Value("ScaleHeight") & " " & d.Shown(d.Root, "Width"), "400 240 6240"
    Same "own units", d.SetProp("ScaleWidth", "100"), ""
    Same "own units", d.Root.Value("ScaleMode") & " " & Place("Command2") & " " & d.Tree.Named("Command2").Value("Left"), "0 1500,1560,735,495 25"
    Same "back", d.SetProp("ScaleMode", "1"), ""
    Same "twips again", Place("Command2") & " " & d.Root.Value("ScaleWidth"), "1500,1560,735,495 6000"
    Same "fixed", d.SetProp("BorderStyle", "3"), ""
    Same "fixed", d.Root.Value("MaxButton") & d.Root.Value("MinButton") & d.Root.Value("ShowInTaskbar"), "000"
    Same "sizable", d.SetProp("BorderStyle", "2") & CStr(d.Root.Has("MaxButton")) & CStr(d.Root.Has("BorderStyle")), "FalseFalse"

    ' ---- lists
    Set it = d.AddControl("VB.ListBox", d.Root, 4560, 240, 1215, 1230)
    Same "items", d.SetProp("List", "Red" & vbCrLf & "Green" & vbCrLf & "Blue"), ""
    Same "data", d.SetProp("ItemData", "1" & vbCrLf & "2" & vbCrLf & "3"), ""
    Same "items read", Replace(d.LinesOf(d.Lead, "List") & "," & d.LinesOf(d.Lead, "ItemData"), vbCrLf, " "), "Red Green Blue,1 2 3"
    Same "boxes", d.SetProp("Style", "1"), ""
    Same "not both", d.SetProp("MultiSelect", "1"), "MultiSelect must be 0 - None when Style is 1 - Checkbox"

    ' ---- copies
    PickThem "Command1"
    s = d.CopyText()
    mDesk.WantArray = True
    Same "paste", d.Paste(s, d.Bin), ""
    Same "array", d.Lead.FullName & " " & mDesk.Asked & " " & Place("Command1(1)") & " " & d.Lead.Value("TabIndex") & " " & CStr(d.Tree.Named("Command1") Is Nothing), "Command1(1) 1 0,0,1335,615 8 True"
    Same "paste again", d.Paste(s, d.Bin) & d.Lead.FullName & " " & mDesk.Asked, "Command1(2) 1"
    d.MoveBy 4560, 1920
    mDesk.WantArray = False
    PickThem "Frame1"
    s = d.CopyText()
    Same "a frame", d.Paste(s, d.Bin) & d.Lead.FullName & " on " & d.Lead.Parent.Name & " with " & d.Lead.Kids(1).Name, "Frame2 on Frame1 with Check2"
    d.Undo
    Same "undone", d.Lead.Name & " " & CStr(d.Tree.Named("Frame2") Is Nothing), "Frame1 True"
    d.Pick Nothing
    PickThem "Text1"
    s = d.CopyText()
    PickThem "Frame1"
    Same "into the frame", d.Paste(s, d.Bin) & d.Lead.FullName & " on " & d.Lead.Parent.Name & " " & Replace(d.Shown(d.Lead, "Text"), vbCrLf, " "), "Text2 on Frame1 One Two Three"
    d.SetProp "Top", "600"
    Same "index", d.SetProp("Index", "4") & Lines("Text2(4)"), Lines("Text2(4)")
    Same "index gone", d.SetProp("Index", "") & CStr(d.Lead.Has("Index")), "False"
    PickThem "Command1(1)"
    Same "index taken", d.SetProp("Index", "2"), "Array already has control at index '2'"
    Same "index stays", d.SetProp("Index", ""), "Can't clear Index property without changing Name"

    ' ---- names
    PickThem "Label1"
    Same "rename", d.SetProp("(Name)", "lblName") & d.Lead.Name, "lblName"
    Same "other kind", d.SetProp("(Name)", "Text1"), "Control must be same type as rest of array"
    d.Pick Nothing
    Same "form name", d.SetProp("(Name)", "Text1"), "'Text1' is a control name"
    Same "form name", d.SetProp("(Name)", "FMade") & CStr(InStr(d.Head, "Attribute VB_Name = ""FMade""") > 0), "True"

    ' ---- deleting
    PickThem "Command1(1)"
    d.Delete
    Same "deleted", CStr(d.Tree.Named("Command1(1)") Is Nothing) & " " & d.Lead.Name, "True FMade"
    k = 0
    For Each it In d.ControlsByTab(False)
        If it.Num("TabIndex", -1) <> k Then k = -1000
        k = k + 1
    Next
    Same "no gaps in the tab order", CStr(k), "10"
    d.AddControl "VB.PictureBox", d.Root, 0, 0, 1215, 495
    Same "align", d.SetProp("Align", "2") & Place("Picture2"), "0,3105,6000,495"
    d.Pick Nothing
    d.PutLocked True
    Same "locked", CStr(d.Locked), "True"

    ' ---- all the way back and forth
    h2 = d.Head
    Do While d.UndoLabel <> ""
        d.Undo
        steps = steps + 1
    Loop
    Same "undone to the start", IIf(d.Head = start, "yes", "no"), "yes"
    Do While d.RedoLabel <> ""
        d.Redo
    Loop
    Same "done again", IIf(d.Head = h2, "yes", "no"), "yes"

    ' ---- a control of a library: first what every control has, then its own lines
    d.AddControl "UbeKnobs.Knob", d.Root, 360, 720, 4200, 1560
    d.SetProp "Tag", "a"
    Same "of a library", Lines("Knob1"), "Height = 1560|Left = 360|TabIndex = 11|Tag = ""a""|Top = 720|Width = 4200|_ExtentX = 7408|_ExtentY = 2752"
    d.Undo: d.Undo
    Console.WriteLine steps & " steps, " & mGood & " good, " & mWrong & " wrong"
    folder = Trim$(Replace(Command$, """", ""))
    If folder <> "" Then WriteIt folder
End Sub

Private Sub WriteIt(ByVal Folder As String)
    Dim b() As Byte, n As Long, h As String, enc As Long, s As String
    h = d.Bin.Compact(d.Head, "FMade.frx", b, n)
    WriteBytesFile JoinPath(Folder, "FMade.frx"), b, n
    s = SaveText(JoinPath(Folder, "FMade.frm"), h & "Option Explicit" & vbCrLf, enc)
    s = s & SaveText(JoinPath(Folder, "Made.vbp"), "Type=Exe" & vbCrLf & "Form=FMade.frm" & vbCrLf & "Startup=""FMade""" & vbCrLf & "ExeName32=""Made.exe""" & vbCrLf & "Name=""Made""" & vbCrLf, enc)
    Console.WriteLine "written " & s
End Sub
