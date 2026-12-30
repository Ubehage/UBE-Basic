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
    OfForm FGaps
    FGaps.Spot1.Look FGaps
    OfControls FGaps.Check1, FGaps.Label1, FGaps.Line1, FGaps.Shape1, FGaps.Timer1, FGaps
    Unknown New Collection, Err, New StdFont, LoadPicture(), FGaps.Spot1
    LateTexts FGaps
    LateIndexes FGaps
    ClearedForm FGaps
    WidthOfFile
    NewOnes
    Names
    Say Good & " good, " & Wrong & " wrong"
    Unload FGaps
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
