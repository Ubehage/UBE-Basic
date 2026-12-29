Attribute VB_Name = "FormUse"
' Forms and their first controls: the same source is compiled by VB6 and by UBE, and both write results.txt (see README.md).
' Runs without help, but shows windows and takes the focus: in the virtual machine only.
Option Explicit
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal h As Long, ByVal m As Long, ByVal w As Long, ByVal l As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal h As Long, ByVal m As Long, ByVal w As Long, ByVal l As Long) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal h As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private S As String

Public Sub Ev(ByVal E As String)
    S = S & " " & E
End Sub

Public Sub Out(ByVal T As String)
    Print #1, T
End Sub

Public Sub Got(ByVal What As String)
    Out What & " |" & S
    S = ""
End Sub

Public Sub R(ByVal What As String, ByVal V As Variant)
    If Err.Number <> 0 Then
        Out What & " -> error " & Err.Number & " (" & Err.Description & ")"
        Err.Clear
    Else
        Out What & " -> " & V
    End If
End Sub

Public Sub Pump(ByVal ms As Long)
    Dim t As Single
    t = Timer
    Do
        DoEvents
        Sleep 5
    Loop While (Timer - t) * 1000 < ms
End Sub

Public Sub CloseLater(ByVal F As Form)
    PostMessage F.hWnd, 16, 0, 0
End Sub

Private Function Names(ByVal L As Object) As String
    Dim c As Object
    For Each c In L
        Names = Names & " " & c.Name
    Next
End Function

Private Function FormOfAny(ByVal F As Form) As String
    FormOfAny = F.Name & "/" & F.Caption & "/" & F.Text1.Text & "/" & F.Number & "/" & F.Twice(21)
End Function

Private Function TextOfAny(ByVal C As Control) As String
    TextOfAny = TypeName(C) & " " & C.Name & " " & C.Text & " " & C.Width
End Function

Sub Main()
    Dim X As Variant, A As FMain, B As FMain, F As Form, i As Long, O As Object, W As Watcher, C As Control
    Open App.Path & "\results.txt" For Output As #1
    On Error Resume Next
    ' ---- collections
    R "Forms.Count at first", Forms.Count
    X = Empty: X = Screen.ActiveForm Is Nothing: R "no active form", X
    Load FMain
    R "Forms", Names(Forms)
    R "Controls", Names(FMain.Controls)
    R "Count", FMain.Count & " " & FMain.Controls.Count
    R "Controls(1), (""text2"")", FMain.Controls(1).Name & " " & FMain.Controls("text2").Name
    X = Empty: X = FMain.Controls("nothing").Name: R "Controls(""nothing"")", X
    X = Empty: X = FMain.Controls(99).Name: R "Controls(99)", X
    X = Empty: X = FMain.Controls(-1).Name: R "Controls(-1)", X
    X = Empty: X = Forms(5).Name: R "Forms(5)", X
    R "FMain!Text1, FMain(""Text2"")", FMain!Text1 & " " & FMain("Text2")
    R "FMain.Label1 as a value", FMain.Label1
    X = Empty: X = FMain.ActiveControl Is Nothing: R "ActiveControl is Nothing before Show", X
    R "TypeName, TypeOf", TypeName(FMain) & " " & TypeName(FMain.Text1) & " " & (TypeOf FMain Is Form) & " " & (TypeOf FMain.Text1 Is TextBox) & " " & (TypeOf FMain.Text1 Is Label)
    R "Parent, Container", FMain.Text1.Parent.Name & " " & FMain.Text1.Container.Name & " " & (FMain.Text1.Parent Is FMain)
    R "As Form", FormOfAny(FMain)
    R "As Control", TextOfAny(FMain.Text2)
    Set O = FMain
    X = Empty: X = O.NoSuch: R "late: no such member", X
    O.Text1.Text = "late": R "late", O.Text1.Text & " " & O.Caption
    O.Text1.Move 100, 200, 300, 400: R "late Move", FMain.Text1.Left & " " & FMain.Text1.Top & " " & FMain.Text1.Width & " " & FMain.Text1.Height
    S = "": Unload FMain: Got "Unload"
    R "Forms.Count", Forms.Count
    R "Text1 after another load", FMain.Text1.Text & " " & FMain.Text1.Left
    R "Number stays", FMain.Number
    S = ""
    ' ---- two instances and the class variable
    Set A = New FMain: Set B = New FMain
    Got "two new"
    A.Caption = "A": B.Caption = "B"
    A.Text1 = "in A": B.Text1 = "in B"
    R "each has its own", A.Caption & A.Text1 & B.Caption & B.Text1 & FMain.Caption & FMain.Text1
    R "Forms.Count", Forms.Count
    S = "": Set A = Nothing: Got "A = Nothing while loaded"
    Unload B: Got "Unload B"
    Set B = Nothing: Got "B = Nothing"
    For Each F In Forms
        Unload F
    Next
    Got "For Each: Unload"
    R "Forms.Count", Forms.Count
    Set F = Nothing
    Set FMain = Nothing
    Got "FMain = Nothing"
    ' ---- events caught by another class
    Set W = New Watcher
    Set W.Box = FMain.Text1: Set W.Button = FMain.Command1: Set W.Win = FMain
    S = "": FMain.Text1.Text = "seen": Got "Text1 changed"
    FMain.Command1.Value = True: Got "Value = True"
    R "Value after", FMain.Command1.Value
    FMain.Caption = "w": Unload FMain: Got "Unload"
    Set W = Nothing
    ' ---- modal, owner
    FMain.Show: Pump 200: S = ""
    FDialog.Mode = 1: FDialog.Show vbModal: Got "after a modal form that hid itself"
    R "still loaded, Answer", Forms.Count & " " & FDialog.Answer
    Unload FDialog: S = ""
    FDialog.Mode = 2: FDialog.Show vbModal, FMain: Pump 100: Got "after one that was closed"
    FDialog.Mode = 0: FDialog.Show , FMain: Pump 100: Got "owned form"
    X = Empty: FDialog.Show vbModal: R "Show vbModal of a visible form", X
    S = "": FDialog.NoClose = True: Unload FMain: Got "owner unloaded, the owned says no"
    R "Forms.Count, Visible", Forms.Count & " " & FMain.Visible & FDialog.Visible
    FDialog.NoClose = False: Unload FMain: Got "owner unloaded"
    R "Forms.Count", Forms.Count
    X = Empty: FMain.NoLoad = True: FMain.Show: R "Show of a form that unloads itself in Load", X
    Got "x": FMain.NoLoad = False: Unload FMain: S = ""
    ' ---- TextBox
    FMain.Show: Pump 200: S = ""
    With FMain.Text1
        .Text = "0123456789"
        .SelStart = 3: .SelLength = 4: R "selection", .SelStart & " " & .SelLength & " " & .SelText
        Got "x": .SelText = "ab": Got "SelText = ab": R "text, selection", .Text & " " & .SelStart & " " & .SelLength
        .SelStart = 100: R "SelStart = 100", .SelStart
        X = Empty: .SelStart = -1: R "SelStart = -1", X
        .SelStart = 2: .SelLength = 100: R "SelLength = 100", .SelLength
        X = Empty: .SelLength = -1: R "SelLength = -1", X
        .SelText = "": R "SelText = nothing", .Text
        S = "": .Text = .Text: Got "the same text again"
        .MaxLength = 5: R "MaxLength 5 with a longer text", .Text
        .Text = "abcdefghij": R "Text longer than MaxLength", .Text
        .SelStart = 5: .SelText = "xyz": R "SelText beyond MaxLength", .Text
        X = Empty: .MaxLength = -1: R "MaxLength = -1", X
        .MaxLength = 0
        .PasswordChar = "*": .Text = "secret": R "PasswordChar", .PasswordChar & " " & .Text: .PasswordChar = ""
        .Locked = True: .Text = "by code": R "Locked, set by code", .Text: .Locked = False
        X = Empty: .Alignment = 3: R "Alignment = 3", X
        .Alignment = 2: R "Alignment", .Alignment & " " & .Text: .Alignment = 0
        SendMessage .hWnd, 258, 65, 0: Got "WM_CHAR A": R "text", .Text
        .Text = "a" & vbCrLf & "b": R "two lines in a single-line box", Len(.Text)
        .Text = ""
    End With
    FMain.Text2.Text = "a" & vbCrLf & "b": R "two lines, MultiLine", Len(FMain.Text2.Text)
    X = Empty: CallByName FMain.Text2, "MultiLine", VbLet, False: R "MultiLine = False", X
    S = ""
    ' ---- Label
    With FMain.Label1
        .Caption = "x": Got "Label1 changed": .Caption = "x": Got "the same"
        .AutoSize = True: i = .Width: R "AutoSize: smaller, left", (i < 1000) & " " & .Left
        .Caption = "a longer text than before": R "wider", .Width > i
        R "AutoSize width, height", .Width & " " & .Height
        .Alignment = 1: i = .Left + .Width: .Caption = "short": R "right side stays", .Left + .Width - i
        .Alignment = 0: .Font.Size = 14: R "larger font", .Width & " " & .Height
        .FontSize = 8: .WordWrap = True: .Width = 700: .Caption = "some words that need lines": R "WordWrap", .Width & " " & .Height
        .BorderStyle = 1: R "with a border", .Width & " " & .Height
        .AutoSize = False
    End With
    ' ---- CommandButton
    FMain.Command1.Default = True: FMain.Command2.Default = True: R "one Default", FMain.Command1.Default & " " & FMain.Command2.Default
    FMain.Command1.Cancel = True: FMain.Command2.Cancel = True: R "one Cancel", FMain.Command1.Cancel & " " & FMain.Command2.Cancel
    FMain.Command2.Enabled = False: S = "": FMain.Command2.Value = True: Got "Value = True while disabled"
    FMain.Command1.Visible = False: FMain.Command1.Value = True: Got "Value = True while invisible"
    ' ---- places
    FMain.ScaleMode = 3
    FMain.Text1.Left = 10.4: FMain.Text1.Top = 20: FMain.Text1.Width = 50: R "in pixels", FMain.Text1.Left & " " & FMain.Text1.Top & " " & FMain.Text1.Width
    FMain.ScaleMode = 1: R "in twips", FMain.Text1.Left & " " & FMain.Text1.Top & " " & FMain.Text1.Width
    FMain.Text1.Left = 101: R "Left = 101", FMain.Text1.Left
    FMain.Text1.Left = 100.6: R "Left = 100.6", FMain.Text1.Left
    For Each C In FMain.Controls
        If TypeOf C Is TextBox Then X = X & " " & C.Name
    Next
    R "text boxes", X
    FMain.Tag = "t": R "Tag", FMain.Tag
    ' ---- validation
    FMain.ScaleMode = 1: FMain.Text1.SetFocus: Pump 50: FMain.No = True
    X = Empty: FMain.ValidateControls: R "ValidateControls, Validate cancels", X
    FMain.No = False: FMain.ValidateControls: R "Validate accepts", X
    S = ""
    ' ---- the end
    FMain.NoClose = True: SendMessage FMain.hWnd, 16, 0, 0: Got "WM_CLOSE, cancelled": R "Visible", FMain.Visible
    FMain.NoClose = False: SendMessage FMain.hWnd, 16, 0, 0: Got "WM_CLOSE"
    FLast.Show: Got "FLast"
    Out "Main ends"
End Sub
