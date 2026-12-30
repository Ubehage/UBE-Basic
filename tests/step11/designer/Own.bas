Attribute VB_Name = "Own"
' The properties that only a control knows (ide/DESIGN.md "Live controls"), without a window: the sheet that the compiler's model gives of a control of a
' project, their lines in the form's file, and what a live control is asked and answers. Here a class plays the live control.
Option Explicit

Private mGood As Long, mWrong As Long

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Replace(Found, vbCrLf, "/") & " | expected " & Replace(Expected, vbCrLf, "/")
End Sub

Public Sub Main()
    Console.Show
    Sheets
    Lines
    Formats
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

Private Function RowOf(ByVal Sheet As String, ByVal Name As String) As String
    Dim p As Long
    p = InStr(vbLf & Sheet, vbLf & Name & vbTab)
    If p > 0 Then RowOf = Replace(Mid$(Sheet, p, InStr(p, Sheet, vbLf) - p), vbTab, ";")
End Function

' DataFormat, with the lines that VB6 writes for it.
Private Sub Formats()
    Dim b As Desk, d As Designer, it As FormItem, s As String, f As StdDataFormat, before As String, v As String
    Set b = New Desk
    Set d = b.Design
    s = NewModuleText("form", "Form1")
    Same "form for formats", d.Take(Left$(s, InStr(s, "Option Explicit") - 1)), ""
    Set it = d.AddControl("VB.TextBox", d.Root, 240, 360, 1215, 495)
    before = d.Head
    Same "no format", LineOf(it, "DataFormat") & d.FormatOf(it).Format, ""
    Set f = d.FormatOf(it)
    f.Type = fmtCustom: f.Format = "0.00"
    d.SetFormat f
    v = "BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} /   Type            =   1/   Format          =   ""0.00""/   HaveTrueFalseNull=   0/" & _
        "   FirstDayOfWeek  =   0/   FirstWeekOfYear =   0/   LCID            =   1033/   SubFormatType   =   1/EndProperty/"
    Same "number", Replace(LineOf(it, "DataFormat"), vbCrLf, "/"), v
    Same "read again", d.FormatOf(it).Format & d.FormatOf(it).Type, "0.00" & fmtCustom
    Set f = New StdDataFormat
    f.Type = fmtBoolean: f.TrueValue = "Yes": f.FalseValue = "No": f.NullValue = "?"
    d.SetFormat f
    Set f = d.FormatOf(it)
    Same "Boolean", f.Type & f.TrueValue & f.FalseValue & f.NullValue, fmtBoolean & "YesNo?"
    d.Undo
    Set it = d.Tree.Named("Text1")
    Same "undone to the number", Replace(LineOf(it, "DataFormat"), vbCrLf, "/"), v
    d.Undo
    Same "no lines again", IIf(d.Head = before, "same", "another"), "same"
End Sub

' meters/Meter.ctl
Private Sub Sheets()
    Dim own As ModuleDoc, p As ProjectDoc, missing As String, f As Compilation, m As CodeModel, d As ModuleDoc, s As String, info As PropInfo, said As String
    Set p = New ProjectDoc
    Same "project", p.Load(FullPath(CurDir$, "tests/step11/designer/meters/Meters.ube"), missing), ""
    said = Analyse(p.PlaceForCompiler, PathSeparator() = "/", 4, f)
    If f Is Nothing Then Same "check", said, "a compilation": Exit Sub
    Set m = New CodeModel
    Set m.Compiled = f
    For Each d In p.Docs
        If d.Name = "Meter" Then Same "text", d.OpenText(), "": s = m.SheetOf("Meters.Meter", Replace(d.FileText(), vbCrLf, vbLf))
    Next
    ' the same after a text of the library was asked about, which does not see the project's classes
    Set own = New ModuleDoc
    own.Kind = "module": own.Name = "Interaction": own.FromLibrary = True: own.Path = FullPath(CurDir$, "std-lib/Interaction.bas")
    Same "library text", own.OpenText(), ""
    m.Stand own, 0
    For Each d In p.Docs
        If d.Name = "Meter" Then Same "from the library", IIf(m.SheetOf("Meters.Meter", Replace(d.FileText(), vbCrLf, vbLf)) = s, "same", "other"), "same"
    Next
    Same "Value", RowOf(s, "Value"), "Value;3;;MeterPage;Data;How far the bar goes, 0 to 100."
    Same "BarColor", RowOf(s, "BarColor"), "BarColor;6;;;;The colour of the bar."
    Same "Edge", RowOf(s, "Edge"), "Edge;11;0 - meNone|1 - meLine;;;Whether a line stands around the control."
    Same "Caption", RowOf(s, "Caption"), "Caption;1;;;;The text on the bar."
    Same "Font", RowOf(s, "Font"), "Font;7;;;;The font of the text."
    Same "no method", RowOf(s, "Refresh"), ""
    Same "nothing of the UserControl", RowOf(s, "BackColor") & RowOf(s, "ScaleMode"), ""
    Same "not known", IIf(HasSheet("Meters.Meter"), "known", "not"), "not"
    PutSheet "Meters.Meter", s
    Same "known", IIf(HasSheet("meters.meter"), "known", "not"), "known"
    Same "own", IIf(FindProp("Meters.Meter", "edge", info), info.Name & info.IsOwn, ""), "EdgeTrue"
    Same "shared", IIf(FindProp("Meters.Meter", "TabIndex", info), info.Name & info.IsOwn, ""), "TabIndexFalse"
    Same "others", IIf(FindProp("*", "Edge", info), "found", "none"), "none"
End Sub

Private Function LineOf(ByVal It As FormItem, ByVal Name As String) As String
    Dim k As Long
    For k = 0 To It.Count - 1
        If It.Key(k) = LCase$(Name) Then LineOf = It.Raw(k)
    Next
End Function

Private Sub Lines()
    Dim b As Desk, d As Designer, it As FormItem, s As String, q As PropertyBag, f As StdFont, before As String, a As PropertyBag
    Set b = New Desk
    Set d = b.Design
    d.BinName = "Form1.frx"
    s = NewModuleText("form", "Form1")
    Same "form", d.Take(Left$(s, InStr(s, "Option Explicit") - 1)), ""
    Set it = d.AddControl("Meters.Meter", d.Root, 240, 360, 1215, 495)
    Same "name", it.Name, "Meter1"
    Same "nothing yet", d.Shown(it, "Value"), ""
    ' nobody lives: the line is written
    Same "without a live one", d.SetProp("Value", "7"), ""
    Same "its line", LineOf(it, "Value"), "Value           =   7" & vbCrLf
    Same "shown", d.Shown(it, "Value"), "7"
    d.Undo
    Set it = d.Tree.Named("Meter1")
    ' a live one answers
    b.Lives = True
    before = d.Head
    Same "set", d.SetProp("Value", "65"), ""
    Same "asked", b.Said, "Value=65"
    Same "lines", LineOf(it, "Value") & LineOf(it, "Caption") & LineOf(it, "Flat"), "Value           =   65" & vbCrLf & "Caption         =   ""Fuel """"\""""""" & vbCrLf & "Flat            =   -1  'True" & vbCrLf
    Same "no old line", LineOf(it, "Gone"), ""
    Same "told", d.Shown(it, "Value") & "," & d.Shown(it, "Edge") & "," & d.Shown(it, "BarColor"), "65,1 - meLine,&H00C8A050&"
    Same "choice", d.SetProp("Edge", "meNone"), ""
    Same "asked for a choice", b.Said, "Edge=0"
    Same "a wrong one", d.SetProp("Edge", "9"), "Invalid property value"
    Same "colour", d.SetProp("BarColor", "&HFF&"), ""
    Same "asked for a colour", b.Said, "BarColor=255"
    before = d.Head
    Same "refused", d.SetProp("Value", "900"), "Invalid property value (900)"
    Same "nothing changed", IIf(d.Head = before, "same", "another"), "same"
    ' a font
    Set it = d.Tree.Named("Meter1")
    d.SetFont "Arial", 12, 0, 700, False, True, False, "Font"
    Same "font asked", b.Said, "Font=Arial 12"
    Same "font line", Replace(Left$(LineOf(it, "Font"), 60), vbCrLf, "/"), "BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} /"
    Same "font shown", d.Shown(it, "Font"), "Arial"
    ' what a new live control is told
    Set q = New PropertyBag
    d.ReadOwn it, q
    Same "names", q.ReadProperty("names"), "value|caption|flat|font"
    Same "values", q.ReadProperty("v:value") & "," & q.ReadProperty("v:caption") & "," & q.ReadProperty("v:flat"), "65,Fuel ""\"",-1"
    Set f = q.ReadProperty("v:font")
    Same "a font", f.Name & " " & f.Size & " " & f.Bold & " " & f.Italic, "Arial 12 True True"
    ' objects with lines of their own stay
    it.AddRaw "Panels", "BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} " & vbCrLf & "   NumPanels = 1" & vbCrLf & "EndProperty" & vbCrLf
    Same "blocks", IIf(d.HasBlocks(it), "yes", "no"), "yes"
    Same "set beside them", d.SetProp("Value", "11"), ""
    Same "its line beside them", LineOf(it, "Value") & Left$(LineOf(it, "Panels"), 20), "Value           =   11" & vbCrLf & "BeginProperty Panels"
    ' all of it goes back
    Do While d.UndoLabel <> "": d.Undo: Loop
    Same "undone", IIf(d.Head & "Option Explicit" = Left$(s, InStr(s, "Option Explicit") + 14), "as before", "not"), "as before"
    ' a new one that chose its size and has made itself
    Set it = d.AddControl("Meters.Meter", d.Root, 240, 360, 1215, 495)
    Set a = New PropertyBag
    a.WriteProperty "names", "Caption"
    a.WriteProperty "o:Caption", it.Name
    d.TakeBorn it, a, 1500, 600
    Same "born", it.Value("Width") & " " & it.Value("Height") & " " & it.Value("Caption") & " " & it.Value("_ExtentX"), "1500 600 ""Meter1"" 2646"
    d.Undo: d.Redo
    Set it = d.Tree.Named("Meter1")
    Same "still so after Undo and Redo", it.Value("Width") & it.Value("Caption"), "1500""Meter1"""
End Sub
