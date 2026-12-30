Attribute VB_Name = "Menus"
' The menu editor without its window: the lines, what it does not let through, and the text that comes out. With a folder: the form and a project (README.md).
Option Explicit

Private mGood As Long, mWrong As Long
Private mDesk As Desk
Private d As Designer
Private m As MenuPlan

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Replace(Found, vbCrLf, "/") & " | expected " & Replace(Expected, vbCrLf, "/")
End Sub

Private Function Lines() As String
    Dim k As Long
    For k = 0 To m.Count - 1
        Lines = Lines & IIf(k > 0, " ", "") & String$(m.Depth(k), ".") & Replace(m.Caption(k), "&", "")
    Next
End Function

Private Sub Add(ByVal Depth As Long, ByVal Caption As String, Optional ByVal Keys As String, Optional ByVal Name As String)
    m.Insert m.Count, Depth
    m.Put m.Count - 1, "Caption", Caption
    If Keys <> "" Then Same "keys " & Keys, m.Put(m.Count - 1, "Shortcut", Keys), ""
    m.Put m.Count - 1, "(Name)", IIf(Name = "", m.NameFor(m.Count - 1), Name)
End Sub

Private Function Wrong() As String
    Dim at As Long, p As String
    Wrong = m.Problem(at, p)
    If Wrong <> "" Then Wrong = at & " " & p & ": " & Wrong
End Function

Public Sub Main()
    Dim start As String, k As Long, s As String, w() As String, folder As String, h2 As String
    Console.Show
    ' ---- the keys
    w = Split(AllKeys(), "|")
    Same "how many keys", CStr(UBound(w)), "75"
    For k = 0 To UBound(w)
        If KeysShown(KeysFile(w(k))) <> w(k) Then s = s & w(k) & " "
    Next
    Same "there and back", s, ""
    Same "file", KeysFile("Shift+Ctrl+F2") & KeysFile("Ctrl+N") & KeysFile("Ctrl+Ins") & KeysFile("Alt+Bksp") & KeysFile("Del"), "+^{F2}^N^{INSERT}%{BKSP}{DEL}"
    Same "either order", KeysShown("^+{F2}"), "Shift+Ctrl+F2"

    Set mDesk = New Desk
    Set d = mDesk.Design
    start = NewModuleText("form", "Form1")
    start = Left$(start, HeadSize(start, k))
    Same "take", d.Take(start), ""
    d.AddControl "VB.CommandButton", d.Root, 0, 0, 1215, 495
    Set m = New MenuPlan
    m.Take d
    Same "none yet", CStr(m.Count), "0"
    Add 0, "&File"
    Add 1, "&New", "Ctrl+N"
    Add 1, "Save &As..."
    Add 1, "-"
    Add 1, "&Recent"
    Add 2, "One", , "mnuOne"
    Add 2, "Two", , "mnuOne"
    Add 1, "E&xit"
    Add 0, "&Help"
    Add 1, "&About", "F1"
    Same "names", m.Item(0).Name & " " & m.Item(1).Name & " " & m.Item(2).Name & " " & m.Item(3).Name & " " & m.Item(9).Name, "mnuFile mnuFileNew mnuFileSaveAs mnuFileBar1 mnuHelpAbout"
    ' ---- what is not let through
    Same "array", Wrong(), "6 Index: Menu control array element must have an index"
    m.Put 5, "Index", "4": m.Put 6, "Index", "2"
    Same "order", Wrong(), "6 Index: Menu control array indexes must be in ascending order"
    m.Put 5, "Index", "0": m.Put 6, "Index", "1"
    Same "all right", Wrong(), ""
    Same "index", m.Put(5, "Index", "x"), "Invalid property value"
    m.Put 9, "Shortcut", "Ctrl+N": Same "keys twice", Wrong(), "9 Shortcut: Shortcut key already assigned"
    m.Put 9, "Shortcut", "(None)"
    m.Put 0, "Shortcut", "F2": Same "keys at the top", Wrong(), "0 Shortcut: Can't assign shortcut key to a top level menu"
    m.Put 0, "Shortcut", "": m.Put 4, "Checked", "True": Same "check mark", Wrong(), "4 Checked: Can't put check mark here"
    m.Put 4, "Checked", "False": m.Put 3, "Enabled", "False": Same "bar", Wrong(), "3 Shortcut: Separator may not be checked or disabled, or have a shortcut key"
    m.Put 3, "Enabled", "True": m.Put 9, "Visible", "False": Same "all hidden", Wrong(), "9 Visible: At least one submenu item must be visible"
    m.Put 9, "Visible", "True": m.Item(2).Name = "Command1": Same "a control's name", Wrong(), "2 (Name): 'Command1' is a control name"
    m.Item(2).Name = "2x": Same "no name", Wrong(), "2 (Name): Not a legal object name: '2x'"
    m.Item(2).Name = "": Same "none", Wrong(), "2 (Name): Menu control must have a name"
    m.Item(2).Name = "mnuFileSaveAs"
    m.Put 0, "WindowList", "True": m.Put 8, "WindowList", "True": Same "two lists", Wrong(), "8 WindowList: Can't have more than one Window List menu"
    m.Put 0, "WindowList", "False": m.Put 8, "WindowList", "False"
    ' ---- moving
    Same "lines", Lines(), "File .New .Save As... .- .Recent ..One ..Two .Exit Help .About"
    Same "down over a submenu", m.MoveIt(3, 1) & " " & Lines(), "6 File .New .Save As... .Recent ..One ..Two .- .Exit Help .About"
    Same "up again", m.MoveIt(6, -1) & " " & Lines(), "3 File .New .Save As... .- .Recent ..One ..Two .Exit Help .About"
    Same "with its submenu", m.MoveIt(4, -1) & " " & Lines(), "3 File .New .Save As... .Recent ..One ..Two .- .Exit Help .About"
    m.MoveIt 3, 1
    Same "into the next menu", m.MoveIt(7, 1) & " " & Lines(), "8 File .New .Save As... .- .Recent ..One ..Two Help .Exit .About"
    Same "and back", m.MoveIt(8, -1) & " " & Lines(), "7 File .New .Save As... .- .Recent ..One ..Two .Exit Help .About"
    Same "a whole menu", m.MoveIt(8, -1) & " " & Lines(), "0 Help .About File .New .Save As... .- .Recent ..One ..Two .Exit"
    Same "back", m.MoveIt(0, 1) & " " & Lines(), "8 File .New .Save As... .- .Recent ..One ..Two .Exit Help .About"
    Same "the first of a submenu", m.MoveIt(1, -1) & " " & Lines(), "0 New File .Save As... .- .Recent ..One ..Two .Exit Help .About"
    Same "never too deep", IIf(m.MayShift(0, 1), "yes", "no") & IIf(m.MayShift(2, 1), "yes", "no") & IIf(m.MayShift(3, 1), "yes", "no"), "nonoyes"
    Same "down", m.MoveIt(0, 1) & " " & Lines(), "7 File .Save As... .- .Recent ..One ..Two .Exit New Help .About"
    m.Take d
    Same "taken again", CStr(m.Count), "0"
    Add 0, "&File"
    Add 1, "&New", "Ctrl+N"
    Add 1, "&Recent"
    Add 2, "One", , "mnuOne": m.Put 3, "Index", "0"
    Add 2, "Two", , "mnuOne": m.Put 4, "Index", "1"
    Add 1, "-"
    Add 1, "E&xit", "Shift+Ctrl+F2"
    Add 0, "&Help"
    m.Put 7, "NegotiatePosition", "3 - Right"
    m.Put 2, "Enabled", "False": m.Put 1, "Checked", "True": m.Put 6, "HelpContextID", "12"
    m.Shift 2, 1
    Same "deeper with its submenu", Lines(), "File .New ..Recent ...One ...Two .- .Exit Help"
    m.Shift 2, -1
    m.Insert 5, 1
    Same "an empty line does not count", Wrong(), ""
    m.Delete 5
    Same "all right again", Wrong(), ""
    ' ---- the form
    m.Give
    s = d.Tree.TextOf(d.Tree.Named("mnuFile")) & d.Tree.TextOf(d.Tree.Named("mnuHelp"))
    Same "text", s, "Begin VB.Menu mnuFile " & vbCrLf & "   Caption         =   ""&File""" & vbCrLf & _
        "   Begin VB.Menu mnuFileNew " & vbCrLf & "      Caption         =   ""&New""" & vbCrLf & "      Checked         =   -1  'True" & vbCrLf & "      Shortcut        =   ^N" & vbCrLf & "   End" & vbCrLf & _
        "   Begin VB.Menu mnuFileRecent " & vbCrLf & "      Caption         =   ""&Recent""" & vbCrLf & "      Enabled         =   0   'False" & vbCrLf & _
        "      Begin VB.Menu mnuOne " & vbCrLf & "         Caption         =   ""One""" & vbCrLf & "         Index           =   0" & vbCrLf & "      End" & vbCrLf & _
        "      Begin VB.Menu mnuOne " & vbCrLf & "         Caption         =   ""Two""" & vbCrLf & "         Index           =   1" & vbCrLf & "      End" & vbCrLf & "   End" & vbCrLf & _
        "   Begin VB.Menu mnuFileBar1 " & vbCrLf & "      Caption         =   ""-""" & vbCrLf & "   End" & vbCrLf & _
        "   Begin VB.Menu mnuFileExit " & vbCrLf & "      Caption         =   ""E&xit""" & vbCrLf & "      HelpContextID   =   12" & vbCrLf & "      Shortcut        =   +^{F2}" & vbCrLf & "   End" & vbCrLf & "End" & vbCrLf & _
        "Begin VB.Menu mnuHelp " & vbCrLf & "   Caption         =   ""&Help""" & vbCrLf & "   NegotiatePosition=   3  'Right" & vbCrLf & "End" & vbCrLf
    h2 = d.Head
    m.Take d: m.Give
    Same "nothing changed", IIf(d.Head = h2, "yes", "no") & " " & d.UndoLabel, "yes Menus"
    ' ---- the Properties window
    d.Pick d.Tree.Named("mnuFileExit")
    Same "shown", d.Shown(d.Lead, "Shortcut"), "Shift+Ctrl+F2"
    Same "keys taken", d.SetProp("Shortcut", "Ctrl+N"), "Shortcut key already assigned"
    Same "keys", d.SetProp("Shortcut", "ctrl+q") & d.Lead.Value("Shortcut"), "^Q"
    Same "no keys", d.SetProp("Shortcut", "Ctrl+1"), "Invalid property value"
    d.Pick d.Tree.Named("mnuHelp")
    Same "top level", d.SetProp("Checked", "True"), "Can't put check mark here"
    d.Undo
    Same "undone", IIf(d.Head = h2, "yes", "no"), "yes"
    d.Undo
    Same "all undone", CStr(d.Tree.Named("mnuFile") Is Nothing), "True"
    d.Redo
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
    folder = Trim$(Replace(Command$, """", ""))
    If folder <> "" Then
        s = SaveText(JoinPath(folder, "FMenus.frm"), Replace(d.Head, "Form1", "FMenus") & "Option Explicit" & vbCrLf, k)
        s = s & SaveText(JoinPath(folder, "Menus.vbp"), "Type=Exe" & vbCrLf & "Form=FMenus.frm" & vbCrLf & "Startup=""FMenus""" & vbCrLf & "ExeName32=""Menus.exe""" & vbCrLf & "Name=""Menus1""" & vbCrLf, k)
    End If
End Sub
