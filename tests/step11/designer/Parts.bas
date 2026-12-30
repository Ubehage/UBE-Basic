Attribute VB_Name = "Parts"
' UserControls, property pages and documents in the designer, without a window: what a new one is, changing it, its property pages, and the text that comes
' out. With a folder: two projects of them (README.md).
Option Explicit

Private mGood As Long, mWrong As Long
Private mFolder As String

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Replace(Found, vbCrLf, "/") & " | expected " & Replace(Expected, vbCrLf, "/")
End Sub

Private Function Made(ByVal Kind As String, ByVal Name As String, ByVal Ending As String) As Designer
    Dim s As String
    Set Made = New Designer
    Made.BinName = Name & "." & Ending
    s = NewModuleText(Kind, Name)
    Same Kind, Made.Take(Left$(s, InStr(s, "Option Explicit") - 1)), ""
    Same Kind & " unchanged", IIf(Made.Head & "Option Explicit" & vbCrLf & vbCrLf = s, "yes", "no"), "yes"
End Function

Private Sub Change(ByVal D As Designer)
    Dim it As FormItem, was As String
    was = D.Head
    Set it = D.AddControl("VB.CommandButton", D.Root, 240, 360, 1215, 495)
    Same "button", it.Name & " " & it.Value("Width"), "Command1 1215"
    Set it = D.AddControl("VB.TextBox", D.Root, 240, 1200, 1215, 495)
    Set it = D.AddControl("VB.Frame", D.Root, 2400, 360, 1815, 1215)
    Set it = D.AddControl("VB.OptionButton", it, 120, 240, 1215, 255)
    Same "on the frame", it.Parent.Name, "Frame1"
    Same "OLE", IIf(D.MayStandOn("VB.OLE", D.Root) = "", "may", "may not"), "may not"
    D.Pick Nothing
    D.SizeForm 4500, 2700
    Same "size", D.Root.Value("ClientWidth") & " " & D.Root.Value("ScaleHeight") & " " & D.Shown(D.Root, "Width") & " " & D.Shown(D.Root, "Height"), "4500 2700 4500 2700"
    Same "outside", D.SetProp("Width", "4800") & D.Root.Value("ClientWidth"), "4800"
    Same "colour", D.SetProp("BackColor", "&H00C0FFFF&") & D.Root.Value("BackColor"), "&H00C0FFFF&"
    Same "pixels", D.SetProp("ScaleMode", "3") & D.Root.Value("ScaleWidth") & " " & D.Tree.Named("Command1").Value("Left"), "320 16"
    Do While D.UndoLabel <> "": D.Undo: Loop
    Same "undone", IIf(D.Head = was, "yes", "no"), "yes"
    Do While D.RedoLabel <> "": D.Redo: Loop
End Sub

Private Function Bitmap() As String
    Dim k As Long
    ' 16 x 15 dots of 24 bits
    Bitmap = "BM" & Le4(54 + 720) & Le4(0) & Le4(54) & Le4(40) & Le4(16) & Le4(15) & ChrW$(1) & ChrW$(0) & ChrW$(24) & ChrW$(0) & Le4(0) & Le4(720) & Le4(0) & Le4(0) & Le4(0) & Le4(0)
    For k = 0 To 239
        If (k \ 16) > 2 And (k \ 16) < 12 And (k Mod 16) > 2 And (k Mod 16) < 13 Then Bitmap = Bitmap & ChrW$(40) & ChrW$(60) & ChrW$(200) Else Bitmap = Bitmap & String$(3, 192)
    Next
End Function

Private Function Le4(ByVal Number As Long) As String
    Le4 = ChrW$(Number And 255) & ChrW$((Number \ 256) And 255) & ChrW$((Number \ 65536) And 255) & ChrW$(0)
End Function

Private Sub WriteIt(ByVal D As Designer, ByVal Ending As String, ByVal Code As String)
    Dim b() As Byte, n As Long, h As String, enc As Long, s As String
    If mFolder = "" Then Exit Sub
    h = D.Bin.Compact(D.Head, D.BinName, b, n)
    If n > 0 Then WriteBytesFile JoinPath(mFolder, D.BinName), b, n
    If Ending = "ctl" Then h = Replace(h, "VB_Exposed = False", "VB_Exposed = True")          ' (a control project needs one that is Public)
    s = SaveText(JoinPath(mFolder, D.Root.Name & "." & Ending), h & "Option Explicit" & vbCrLf & Code, enc)
    If s <> "" Then Console.WriteLine s
End Sub

Public Sub Main()
    Dim d As Designer, p As Designer, k As Long, h As String, s As String
    Console.Show
    mFolder = Trim$(Replace(Command$, """", ""))

    Set d = Made("usercontrol", "Meter", "ctx")
    Change d
    ' ---- the pages: their names in their order
    d.Pick Nothing
    Same "no pages", d.Shown(d.Root, "PropertyPages"), "(None)"
    d.PutPages "MeterPage|StandardColor|StandardFont"
    Same "pages", d.Pages & " " & d.Shown(d.Root, "PropertyPages"), "MeterPage|StandardColor|StandardFont MeterPage, StandardColor, StandardFont"
    h = d.Head
    d.PutPages "StandardFont|MeterPage"
    d.Undo
    Same "pages undone", IIf(d.Head = h, "yes", "no") & " " & d.Pages, "yes MeterPage|StandardColor|StandardFont"
    d.PutPages ""
    Same "pages gone", CStr(d.Root.Has("PropertyPages")), "False"
    d.Undo
    d.SetPicture "ToolboxBitmap", Bitmap()
    Same "bitmap", d.Shown(d.Root, "ToolboxBitmap"), "(Bitmap)"
    Same "container", d.SetProp("ControlContainer", "True") & d.Root.Value("ControlContainer"), "-1"
    WriteIt d, "ctl", ""

    Set p = Made("propertypage", "MeterPage", "pgx")
    Change p
    Same "caption", p.SetProp("Caption", "General") & p.Root.Value("Caption"), """General"""
    WriteIt p, "pag", ""

    Set d = Made("userdocument", "MeterDoc", "dox")
    Change d
    Same "scrolling", d.SetProp("HScrollSmallChange", "300") & d.Root.Value("HScrollSmallChange"), "300"
    Same "bars", d.SetProp("ScrollBars", "2") & d.Root.Value("ScrollBars"), "2"
    WriteIt d, "dob", ""

    Console.WriteLine mGood & " good, " & mWrong & " wrong"
    If mFolder = "" Then Exit Sub
    s = SaveText(JoinPath(mFolder, "Parts.vbp"), "Type=Control" & vbCrLf & "UserControl=Meter.ctl" & vbCrLf & "PropertyPage=MeterPage.pag" & vbCrLf & "Startup=""(None)""" & vbCrLf & "ExeName32=""Parts.ocx""" & vbCrLf & "Name=""Parts1""" & vbCrLf, k)
    s = s & SaveText(JoinPath(mFolder, "Papers.vbp"), "Type=OleDll" & vbCrLf & "UserDocument=MeterDoc.dob" & vbCrLf & "Startup=""(None)""" & vbCrLf & "ExeName32=""Papers.dll""" & vbCrLf & "Name=""Papers1""" & vbCrLf, k)
    If s <> "" Then Console.WriteLine s
End Sub
