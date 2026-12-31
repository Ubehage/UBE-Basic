Attribute VB_Name = "GapsMain"
' What VB6's type library has and std-lib had not (vb6-lang/measure/m186-type-library). VB6 compiles the same source.
Option Explicit
Private fresh As New StdFont
Private own As New Thing

Public Sub Failed(ByVal What As String, ByVal Number As Long, Optional ByVal Text As String)
    Check What, Err.Number, Number
    If Text <> "" Then Check What & ", the text", Err.Description, Text
    Err.Clear
End Sub

Sub Main()
    LogName = "Gaps.txt"
    If Dir$(App.Path & "/" & LogName) <> "" Then Kill App.Path & "/" & LogName
    FGaps.Show
#If Carried Then
    ' GapsThread.ube: a second thread does all of it with Main's form
    Dim worker As Thread
    Set worker = CallNew Everything
    If Command$ <> "wait" Then Do While worker.Running: DoEvents: Loop
    worker.Wait
#Else
    Everything
#End If
    Unload FGaps
End Sub

Public Sub Everything()
    OfForm FGaps
    FGaps.Spot1.Look FGaps
    OfControls FGaps.Check1, FGaps.Label1, FGaps.Line1, FGaps.Shape1, FGaps.Timer1, FGaps
    Unknown New Collection, Err, New StdFont, LoadPicture(), FGaps.Spot1
    LateTexts FGaps
    LateIndexes FGaps
    LateLists FGaps
    LateObjects FGaps
    Minimized FGaps
    ClearedForm FGaps
    WidthOfFile
    NewOnes
    Names
    Say Good & " good, " & Wrong & " wrong"
End Sub

Private Sub OfForm(ByVal F As VB.Form)
    Dim p As StdPicture
    Check "Palette of the file", F.Palette.Type, 1
    Check "PaletteMode of the file", F.PaletteMode, 2
    Set p = F.Palette
    Check "the same picture", F.Palette Is p, True
    Set F.Palette = F.Icon
    Check "an icon is no palette", F.Palette.Type, 0
    F.Palette = p
    Check "a bitmap is", F.Palette Is p, True
    Set F.Palette = Nothing
    Check "none", F.Palette.Type, 0
    Set F.Palette = p
    On Error Resume Next
    F.PaletteMode = 3
    Failed "PaletteMode 3", 380
    F.PaletteMode = -1
    Failed "PaletteMode -1", 380
    F.PaletteMode = 0
    Failed "PaletteMode 0", 0
    Check "_Default", TypeName(F.[_Default]), TypeName(F.Controls)
End Sub

Private Sub OfControls(C As VB.CheckBox, L As VB.Label, N As VB.Line, S As VB.Shape, T As VB.Timer, ByVal Late As Object)
    On Error Resume Next
    C.AddItem "a", 0
    Failed "CheckBox.AddItem", 438
    L.Clear
    Failed "Label.Clear", 438
    T.RemoveItem 0
    Failed "Timer.RemoveItem", 438
    Late.Label1.AddItem "a"
    Failed "late Label.AddItem", 438
    N.Drag 0
    Failed "Line.Drag", 0
    S.Drag 1
    Failed "Shape.Drag", 0
    Late.Line1.Drag 0
    Failed "late Line.Drag", 0
    C.[_Default] = 1
    Check "CheckBox._Default", C.Value & C.[_Default], "11"
    Check "Label._Default", L.[_Default], "here"
End Sub

Private Sub Unknown(C As Collection, E As ErrObject, F As StdFont, P As StdPicture, X As VBControlExtender)
    Dim v As Variant
    On Error Resume Next
    C.Nonesuch 1
    Failed "Collection.Nonesuch", 438
    v = E.Nonesuch
    Failed "Err.Nonesuch", 438
    F.Nonesuch = 1
    Failed "StdFont.Nonesuch", 438
    v = P.Nonesuch
    Failed "StdPicture.Nonesuch", 438
    v = X.Nonesuch
    Failed "VBControlExtender.Nonesuch", 438
    Check "VBControlExtender.Seven", X.Seven, 7
End Sub

Private Sub LateTexts(ByVal F As Object)
    Dim v As Variant
    On Error Resume Next
    F.hWnd = 1
    Failed "hWnd =", 383, "'hWnd' property is read-only"
    F.ControlBox = True
    Failed "ControlBox =", 382, "'ControlBox' property cannot be set at run time"
    v = F.ClientLeft
    Failed "ClientLeft", 394, "'ClientLeft' property is write-only"
    v = F.Timer1.Left
    Failed "Timer1.Left", 393, "'Left' property cannot be read at run time"
    CallByName F, "hWnd", VbLet, 1
    Failed "CallByName hWnd", 383, "Set not supported (read-only property)"
End Sub

' As New variables that nothing has used yet, given to a procedure.
Private Sub NewOnes()
    Dim here As New StdFont, thing1 As New Thing
    On Error Resume Next
    Check "font of the module", FontOf(fresh), "MS Sans Serif"
    Check "class of the module", ThingOf(own), 5
    Check "font of the procedure", FontOf(here), "MS Sans Serif"
    Check "class of the procedure", ThingOf(thing1), 5
End Sub

Private Function FontOf(F As StdFont) As String
    On Error Resume Next
    FontOf = "error 91"
    FontOf = F.Name
End Function

Private Function ThingOf(T As Thing) As Long
    On Error Resume Next
    ThingOf = -91
    ThingOf = T.Five
End Function

Private Sub LateIndexes(ByVal F As Object)
    Dim v As Variant, o As Object
    On Error Resume Next
    v = F.Caption(1)
    Failed "Caption(1)", 385, "Must specify index when using property array"
    F.Caption(1) = "x"
    Failed "Caption(1) =", 385
    F.hWnd(1) = 1
    Failed "hWnd(1) =", 385
    v = CallByName(F, "Caption", VbGet, 1)
    Failed "CallByName Caption, 1", 385, "Need property array index"
    F.Label1.Parent = 1
    Failed "Parent =", 438
    F.Controls = 1
    Failed "Controls =", 438
    v = F.TextWidth
    Failed "TextWidth without text", 450
    v = F.Part
    Failed "a property of the program without its index", 449
    v = F.Three(1)
    Failed "a property of the program with an index too many", 451
    F.Three(1) = 1
    Failed "the same set", 451
    F.Tag = ""
    Set o = F.Label1
    For v = 0 To F.Controls.Count - 1
        If F.Controls(v) Is o Then Exit For
    Next
    F.Controls(v) = "set"
    Failed "Controls(n) =", 0
    Check "the default property of a control in Controls", F.Label1.Caption, "set"
    F.Controls(v) = "here"
End Sub

' Forms, Controls, fonts and pictures used in ways that they have not.
Private Sub LateLists(ByVal F As Object)
    Dim v As Variant, o As Object
    On Error Resume Next
    Set o = Forms
    o.Count = 1
    Failed "Forms.Count =", 380
    v = o.Count(1)
    Failed "Forms.Count(1)", 450
    o.Item = 1
    Failed "Forms.Item =", 450
    F.Controls.Count = 1
    Failed "Controls.Count =", 380
    F.Controls.Item = 1
    Failed "Controls.Item =", 438
    v = F.Controls(1, 2)
    Failed "Controls(1, 2)", 344, "Must specify index for object array"
    F.Label1.Parent(1, 2) = 1
    Failed "Parent(1, 2) =", 344
    v = F.Label1(1)
    Failed "Label1(1) of a control in no array", 344
    CallByName F, "Label1", VbLet, "set"
    Failed "CallByName Label1", 0
    Check "the default property by CallByName", F.Label1.Caption, "set"
    F.Label1.Caption = "here"
    Set F.Label1 = o
    Failed "Set Label1", 438
    v = F.Label1.Index(1)
    Failed "Index(1)", 385
    Check "Font.Name(1)", F.Font.Name(1), F.Font.Name
    Check "Font(1)", F.Font(1), F.Font.Name
    F.Font.Name(1) = "x"
    Failed "Font.Name(1) =", 451
    v = F.Icon.Type(1)
    Failed "Icon.Type(1)", 450
    v = F.Icon(1)
    Failed "Icon(1)", 385
    Screen.MousePointer = 0
    Set o = Screen
    o.Fonts(1) = "x"
    Failed "Screen.Fonts(1) =", 382, "'Fonts' property cannot be set at run time"
    o.Fonts(1, 2) = "x"
    Failed "Screen.Fonts(1, 2) =", 450
    Set o = Err
    o.LastDllError = 1
    Failed "Err.LastDllError =", 450
End Sub

' Methods without a value, wrong objects.
Private Sub LateObjects(ByVal F As Object)
    Dim v As Variant, o As Object
    On Error Resume Next
    v = F.Refresh
    Failed "a value of Refresh", 438
    v = F.Label1.Move(1)
    Failed "a value of Move", 438
    F.Refresh(1) = 1
    Failed "Refresh(1) =", 438
    Set o = New Collection
    Set F.Icon = o
    Failed "Set Icon to a Collection", 481
    Set F.Palette = o
    Failed "Set Palette to a Collection", 481
    Set F.Label1.MouseIcon = o
    Failed "Set MouseIcon to a Collection", 481
    Set F.Icon(1) = o
    Failed "Set Icon(1)", 385
    F.Image = 1
    Failed "Image = 1", 13
    Set F.Three = o
    Failed "Set of a property of the program without one", 450
    F.Icon = o
    Failed "Icon = a Collection", 481
    Set o = F.Label1
    v = o(1)
    Failed "an index for a control", 344
End Sub

' A minimized form has a control with the focus, the screen none.
Private Sub Minimized(ByVal F As Form)
    F.Check1.SetFocus
    Check "Screen.ActiveControl", Screen.ActiveControl.Name, "Check1"
    F.WindowState = vbMinimized
    Check "Screen.ActiveControl, minimized", Screen.ActiveControl Is Nothing, True
    Check "ActiveControl of the form", F.ActiveControl.Name, "Check1"
    F.WindowState = vbNormal
    DoEvents
    Check "and again", Screen.ActiveControl.Name, "Check1"
End Sub

' Cls and at once AutoRedraw = False: the screen shows the cleared form.
Private Sub ClearedForm(ByVal F As VB.Form)
    F.AutoRedraw = True
    F.Line (3000, 1300)-(3500, 1700), vbRed, BF
    Settle 1
    F.Cls
    F.AutoRedraw = False
    Check "Cls and AutoRedraw = False", F.Point(3200, 1500) = vbRed, False
    Settle 0.5
    Check "and later", F.Point(3200, 1500) = vbRed, False
End Sub

Private Sub WidthOfFile()
    Dim f As Integer, s As String
    f = FreeFile
    Open App.Path & "/Gaps.tmp" For Output As #f
    VBA.Width f, 5
    Print #f, "abc"; "def"
    Close #f
    Open App.Path & "/Gaps.tmp" For Input As #f
    Line Input #f, s
    Close #f
    Kill App.Path & "/Gaps.tmp"
    Check "VBA.Width", s, "abc"
End Sub

Private Sub Names()
    Check "Val", Val(String:="5x"), 5
    Check "Sqr", Sqr(Number:=4), 2
    Check "Error$", Error$(ErrorNumber:=5), "Invalid procedure call or argument"
    Check "CDec", CDec(Expression:=3), 3
    Check "CVDate", CDbl(CVDate(Expression:=2)), 2
    Check "VB.Global", VB.Global.Forms.Count & (VB.Global.Screen.TwipsPerPixelX = Screen.TwipsPerPixelX), "1True"
    Check "vbCancel", vbCancel & VBRUN.vbCancel, "20"
End Sub
