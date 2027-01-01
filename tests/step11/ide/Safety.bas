Attribute VB_Name = "Safety"
' That the IDE loses nothing, without a window: Safety <empty folder>. The numbers of the lines, files that somebody else changes, saving, recovery.
Option Explicit

Private mGood As Long
Private mWrong As Long
Private mFiles As Long               ' forms with a file beside them that were looked at
Private mAt As String                 ' the folder for the files
Private mSteps As Long                ' -die: after how many steps with files this process ends itself; 0: never

#If Linux Then
Private Declare Function CSetEnv Lib "libc.so.6" Alias "setenv" (ByVal Name As LongPtr, ByVal Value As LongPtr, ByVal Over As Long) As Long
Private Declare Function CChmod1 Lib "libc.so.6" Alias "chmod" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function CKill1 Lib "libc.so.6" Alias "kill" (ByVal Pid As Long, ByVal Signal As Long) As Long
#Else
Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal Name As LongPtr, ByVal Value As LongPtr) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal Process As LongPtr, ByVal Code As Long) As Long
#End If

' (the compiler's Driver has it: where a form's pictures are read from)
Public Function PieceAt(ByVal Path As String) As String
    PieceAt = Path
End Function

' (the IDE's check has it: the file beside a form, as the compiler names it)
Public Function PlaceBeside(ByVal Doc As ModuleDoc) As String
    PlaceBeside = Doc.BinaryPath
End Function

' (IdeFiles says it after each file that was written, renamed or deleted)
Public Sub StepDone()
    Dim rc As Long
    If mSteps = 0 Then Exit Sub
    mSteps = mSteps - 1
    If mSteps > 0 Then Exit Sub
#If Linux Then
    rc = CKill1(ProcessId(), 9)
#Else
    rc = TerminateProcess(-1, 77)
#End If
End Sub

Public Sub Main()
    Dim w() As String
    mAt = Replace(Command$, """", "")
    If Left$(mAt, 5) = "-die " Then
        w = Split(mAt, " ", 3)
        mAt = w(2)
        StateAt
        TwoRounds Val(w(1))
        Exit Sub
    End If
    If mAt = "-wait" Then PortSleep 20000: Exit Sub
    Console.Show
    If Left$(mAt, 8) = "-pieces " Then AllWhole Mid$(mAt, 9): Console.WriteLine mFiles & " files with pieces, " & mWrong & " not whole": Exit Sub
    mAt = FullPath(CurDir$, mAt)
    If Not FolderExists(mAt) Then MakeFolder mAt
    StateAt
    OutsideChanges
    OutsideProject
    OutsidePieces
    BrokenFiles
    PiecesCut
    FormsCut
    LostPieces
    LossInTheIde
    UndoOverOutside
    GuardedFiles
    FailedSaves
    Recovery
    OnlyCapitals
    Rnd -1: Randomize 7
    LinesKeepTheirNumbers
    TestChanges
    TestSpeed
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

Private Sub Check(ByVal What As String, ByVal Is1 As Variant, ByVal Ought As Variant)
    If Is1 = Ought Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    If mWrong < 40 Then Console.WriteLine "WRONG " & What & ": " & Left$(Is1, 300) & " | " & Left$(Ought, 300)
End Sub

' The IDE's own folder is one of the test's.
Private Sub StateAt()
    Dim rc As Long, s As String
    s = JoinPath(mAt, "state")
    If Not FolderExists(s) Then MakeFolder s
#If Linux Then
    Dim a() As Byte, b() As Byte
    a = CText("XDG_STATE_HOME"): b = CText(s)
    rc = CSetEnv(VarPtr(a(0)), VarPtr(b(0)), 1)
#Else
    rc = SetEnvironmentVariableW(StrPtr("LOCALAPPDATA"), StrPtr(s))
#End If
End Sub

Private Sub PutFile(ByVal File As String, ByVal Text As String)
    WriteText JoinPath(mAt, File), Replace(Text, "/", vbCrLf)
End Sub

Private Function Got(ByVal File As String) As String
    Dim enc As Long
    Got = Replace(LoadText(JoinPath(mAt, File), enc), vbCrLf, "/")
End Function

Private Sub CopyPieces()
    Dim f As Variant, b() As Byte, n As Long
    For Each f In Array("FLetters.frm", "FLetters.frx")
        n = ReadBytesFile(JoinPath(JoinPath(JoinPath(JoinPath(CurDir$, "tests"), "step11"), "texts"), CStr(f)), b)
        WriteBytesFile JoinPath(mAt, CStr(f)), b, n
    Next
End Sub

' A project with two modules, a form with pictures, and its texts open.
Private Function Opened() As Session
    Dim missing As String, d As ModuleDoc
    PutFile "P.ube", "Type=Exe/Module=A; A.bas/Module=B; B.bas/Form=FLetters.frm/Startup=""Sub Main""/Name=""P""/"
    PutFile "A.bas", "Attribute VB_Name = ""A""/Option Explicit/Public Sub Main()/    x = 1/    x = 2/    x = 3/End Sub/"
    PutFile "B.bas", "Attribute VB_Name = ""B""/Public Sub Other()/End Sub/"
    CopyPieces
    Set Opened = New Session
    Check "opened", Opened.OpenFile(JoinPath(mAt, "P.ube"), missing) & missing, ""
    For Each d In Opened.Projects(1).Docs: Check "open " & d.Name, d.OpenText(), "": Next
End Function

' What LookOutside finds: how many were read again, are changed on both sides, are gone; and "!" for each that is not whole.
Private Function Look(ByVal s As Session, Optional ByVal Fully As Boolean = True) As String
    Dim a As Collection, b As Collection, g As Collection, k As Collection, said As String
    Set a = New Collection: Set b = New Collection: Set g = New Collection: Set k = New Collection
    s.LookOutside Fully, Nothing, a, b, g, k, said
    Look = a.Count & " " & b.Count & " " & g.Count & String$(k.Count, "!") & said
End Function

' ---------------------------------------------------------------- files that arrive broken, and Undo over one that was read again

Private Function BytesOf(ByVal File As String) As String
    Dim b() As Byte, n As Long, k As Long
    If Not FileExists(JoinPath(mAt, File)) Then BytesOf = "none": Exit Function
    n = ReadBytesFile(JoinPath(mAt, File), b)
    BytesOf = Space$(n)
    For k = 0 To n - 1: Mid$(BytesOf, k + 1, 1) = ChrW$(b(k)): Next
End Function

Private Sub PutBytes(ByVal File As String, ByVal Bytes As String)
    Dim b() As Byte, k As Long
    ReDim b(0 To Len(Bytes))
    For k = 1 To Len(Bytes): b(k - 1) = AscW(Mid$(Bytes, k, 1)): Next
    WriteBytesFile JoinPath(mAt, File), b, Len(Bytes)
End Sub

Private Function FourOpened(ByRef Was() As String) As Session
    Dim missing As String, d As ModuleDoc, k As Long, c As String
    PutFile "W.ube", "Type=Exe/Module=A; A.bas/Class=K; K.cls/UserControl=U.ctl/Form=FLetters.frm/Startup=""Sub Main""/Name=""W""/"
    PutFile "A.bas", "Attribute VB_Name = ""A""/Option Explicit/Public Sub Main()/    x = 1/End Sub/"
    c = "Attribute VB_GlobalNameSpace = False/Attribute VB_Creatable = True/Attribute VB_PredeclaredId = False/Attribute VB_Exposed = False/Option Explicit/Public X As Long/' the end/"
    PutFile "K.cls", "VERSION 1.0 CLASS/BEGIN/  MultiUse = -1  'True/END/Attribute VB_Name = ""K""/" & c
    PutFile "U.ctl", "VERSION 5.00/Begin VB.UserControl U /   ClientHeight    =   3600/   ScaleHeight     =   3600/   Begin VB.Label L /      Caption         =   ""one""/      Height          =   255/   End/End/Attribute VB_Name = ""U""/" & c
    CopyPieces
    Set FourOpened = New Session
    Check "opened", FourOpened.OpenFile(JoinPath(mAt, "W.ube"), missing) & missing, ""
    ReDim Was(0 To 5)
    For k = 0 To 5: Was(k) = BytesOf(FourFile(k)): Next
    For Each d In FourOpened.Projects(1).Docs: Check "open " & d.Name, d.OpenText(), "": Next
End Function

Private Function FourFile(ByVal K As Long) As String
    FourFile = Array("A.bas", "K.cls", "U.ctl", "FLetters.frm", "FLetters.frx", "W.ube")(K)
End Function

Private Sub BrokenFiles()
    Dim s As Session, d As ModuleDoc, was() As String, k As Long, cut As Long, at As Long, f As String, l As Long, c As Long, what As String, n As Long, drawn As Long, other As String, frx As String, t As String, e As Long
    For drawn = 0 To 1
        For k = 0 To 3
            f = FourFile(k)
            ' every place in the head where the file may end, from nothing
            For n = 0 To 8
                Set s = FourOpened(was)
                Set d = s.DocAt(JoinPath(mAt, f))
                If drawn = 1 And d.HasForm Then Check "drawn", d.OpenDesign(), ""
                e = InStr(was(k), "Option Explicit") - 1
                If e < 0 Then e = InStrRev(was(k), "Attribute VB_Exposed")
                cut = n * (e - 3) \ 8
                what = f & " cut at " & cut & " "
                PutBytes f, Left$(was(k), cut)
                Check what & "is not taken", Look(s), "0 0 0!"
                Check what & "is not saved", d.Dirty & d.IsOnlyKept, "TrueTrue"
                Check what & "told once", Look(s), "0 0 0"
                If n Mod 3 = 1 Then d.Buffer.Undo l, c
                If n Mod 3 = 2 Then
                    PutBytes f, was(k)
                    Check what & "whole again: no question", Look(s) & d.Dirty, "1 0 0False"
                Else
                    Check what & "Save", d.Save(), ""
                End If
                Check what & "the file is what it was", BytesOf(f) = was(k) And BytesOf("FLetters.frx") = was(4), True
            Next
        Next
    Next
    ' changed here as well
    Set s = FourOpened(was)
    Set d = s.DocAt(JoinPath(mAt, "K.cls"))
    d.Buffer.Change 2, 0, 2, 0, "' mine "
    PutBytes "K.cls", ""
    Check "mine and an empty one", Look(s) & d.IsOnlyKept, "0 0 0!False"
    PutBytes "K.cls", was(1)
    Check "then a whole one: asked", Look(s), "0 1 0"
    ' the pieces of a form that were cut, and the form with them
    For n = 0 To 3
        Set s = FourOpened(was)
        Set d = s.DocAt(JoinPath(mAt, "FLetters.frm"))
        If n >= 2 Then Check "drawn", d.OpenDesign(), ""
        PutBytes "FLetters.frx", ""
        If n Mod 2 = 1 Then PutBytes "FLetters.frm", ""
        Check "the pieces are gone", Look(s), "0 0 0!"
        Check "saved", d.Save(), ""
        Check "both are there", BytesOf("FLetters.frm") = was(3) And BytesOf("FLetters.frx") = was(4), True
    Next
    ' the project
    For n = 0 To Len(was(5)) - 1 Step 11
        Set s = FourOpened(was)
        PutBytes "W.ube", Left$(was(5), n)
        If InStr(vbCrLf, Mid$(was(5), n + 1, 1)) = 0 And Right$(Left$(was(5), n), 1) <> vbLf Or n = 0 Then
            Check "the project cut at " & n, Look(s) & s.Projects(1).Docs.Count & s.Projects(1).Dirty, "0 0 0!4True"
            If n Mod 2 = 1 Then
                PutBytes "W.ube", was(5)
                Check "whole again", Look(s) & s.Projects(1).Docs.Count & s.Projects(1).Dirty, "1 0 04False"
            Else
                Check "saved", s.Projects(1).Save(), ""
            End If
            Check "the project is what it was", BytesOf("W.ube") = was(5), True
        End If
    Next
End Sub

' ---------------------------------------------------------------- a file beside the form that is cut

' A bitmap of Side pixels each way.
Private Function Bitmap(ByVal Side As Long) As String
    Dim s As String, n As Long, k As Long, v As Variant
    n = Side * ((Side * 3 + 3) And Not 3)
    s = "BM"
    For Each v In Array(54 + n, 0, 54, 40, Side, Side, &H180001, 0, n, 0, 0, 0, 0)
        For k = 0 To 3: s = s & ChrW$((v \ 256 ^ k) And 255): Next
    Next
    Bitmap = s & String$(n, ChrW$(200))
End Function

' The piece of each kind, what has it, and its line.
Private Function KindOf(ByVal K As Long, ByRef Kind As String, ByRef Key As String) As String
    Dim b As New FormBin, s As String
    Kind = "VB.Form"
    Select Case K
    Case 0: Key = "Picture": KindOf = b.PackPicture(Bitmap(8))
    Case 1: Key = "Icon": KindOf = b.PackPicture("")
    Case 2: Kind = "VB.ListBox": Key = "List": KindOf = b.PackList("one" & vbLf & "" & vbLf & "three")
    Case 3: Kind = "VB.ComboBox": Key = "ItemData": KindOf = b.PackList("")
    Case 4: Kind = "VB.TextBox": Key = "Text": KindOf = b.PackText("short")
    Case 5: Kind = "VB.TextBox": Key = "Text": KindOf = b.PackText(String$(300, "x"))
    Case 6: Kind = "VB.Label": Key = "Caption": KindOf = b.PackLong("two" & vbCrLf & "lines")
    Case 7: Kind = "VB.UserControl": Key = "PropertyPages": KindOf = b.PackPages("One|Two")
    Case 8: Kind = "VB.OLE": Key = "OleObjectBlob": KindOf = ChrW$(24) & vbNullChar & Left$(b.PackBytes(String$(40, "y")), 4) & String$(18, vbNullChar) & String$(40, "y")
    Case 9: Kind = "Far.Thing": Key = "OleObjectBlob": KindOf = b.PackBytes(String$(50, "z"))
    Case 10: Kind = "Far.Thing": Key = "Picture": KindOf = b.PackPicture(Bitmap(4))
    Case 11: Kind = "Far.Thing": Key = "Data": KindOf = b.PackBytes(String$(20, "q"))          ' (nobody knows how this one tells its length)
    End Select
End Function

Private Function LinesFor(ByVal K As Long, ByVal Place As Long) As String
    Dim kind As String, key As String, s As String
    s = KindOf(K, kind, key)
    LinesFor = "Begin " & kind & " It" & K & " " & vbCrLf & "   " & key & "  =   " & IIf(K = 6, "$", "") & """F.frx"":" & Right$("000" & Hex$(Place), 4) & "  " & vbCrLf & "End" & vbCrLf
End Function

Private Sub ToBytes(ByVal Text As String, ByRef Bytes() As Byte)
    Dim k As Long
    ReDim Bytes(0 To Len(Text))
    For k = 1 To Len(Text): Bytes(k - 1) = AscW(Mid$(Text, k, 1)): Next
End Sub

' The reader of the pieces alone: cut at every byte.
Private Sub PiecesCut()
    Dim k As Long, kind As String, key As String, s As String, head As String, all As String, heads As String, b() As Byte, n As Long, r As New FormBin, first(0 To 12) As Long, lost As Long, moved As String, j As Long, bad As Long
    For k = 0 To 11
        s = KindOf(k, kind, key): head = LinesFor(k, 0)
        ToBytes s, b
        bad = 0
        For n = 0 To Len(s) - 1
            If r.Lacking(head, "F.frx", b, n, head, "F.frx", b, Len(s)) <> Mid$("$", 1, -(k = 6)) & """F.frx"":0000" & vbTab & key & " of It" & k & vbLf Then bad = bad + 1
            ' without the file as it was
            If k < 10 Or n = 0 Then If r.Lacking(head, "F.frx", b, n, "", "", b, 0) = "" Then bad = bad + 1
        Next
        Check "kind " & k & " cut", bad, 0
        Check "kind " & k & " whole", r.Lacking(head, "F.frx", b, Len(s), head, "F.frx", b, Len(s)) & r.Lacking(head, "F.frx", b, Len(s), "", "", b, 0), ""
        first(k) = Len(all)
        heads = heads & LinesFor(k, Len(all)): all = all & s
    Next
    first(12) = Len(all)
    ToBytes all, b
    bad = 0
    For n = 0 To Len(all)
        lost = 0
        For k = 0 To 11
            If first(k + 1) > n Then lost = lost + 1
        Next
        If UBound(Split(r.Lacking(heads, "f.FRX", b, n, heads, "F.frx", b, Len(all)) & " ", vbLf)) <> lost Then bad = bad + 1
    Next
    Check "all in one, cut at each byte", bad, 0
    Check "the pieces of another file", r.Lacking(heads, "G.frx", b, 0, "", "", b, 0), ""
    AllWhole JoinPath(CurDir$, "tests"): AllWhole JoinPath(CurDir$, "ide")
End Sub

' Every form below Folder has its pieces, and lacks one when the file is cut (without the file as it was, as far as the kind is known).
Private Sub AllWhole(ByVal Folder As String)
    Dim f As String, folders As New Collection, v As Variant, other As String, b() As Byte, n As Long, enc As Long, t As String, lines As Long, r As New FormBin, s As String, k As Long, bad As Long, head As String
    On Error Resume Next
    f = Dir$(JoinPath(Folder, "*"), vbDirectory Or vbHidden Or vbSystem)
    Do While f <> ""
        If f <> "." And f <> ".." Then
            If (GetAttr(JoinPath(Folder, f)) And vbDirectory) <> 0 Then folders.Add f
            other = ""
            Select Case LCase$(Extension(f))
            Case "frm": other = "frx"
            Case "ctl": other = "ctx"
            Case "pag": other = "pgx"
            Case "dob": other = "dox"
            End Select
            If other <> "" Then
                other = Left$(f, Len(f) - 3) & other
                If FileExists(JoinPath(Folder, other)) Then
                    n = ReadBytesFile(JoinPath(Folder, other), b)
                    t = LoadText(JoinPath(Folder, f), enc)
                    head = Left$(t, HeadSize(t, lines))
                    If InStr(1, head, """" & other & """:", vbTextCompare) > 0 Then
                        mFiles = mFiles + 1
                        s = r.Lacking(head, other, b, n, "", "", b, 0)
                        Check JoinPath(Folder, f) & " has all", s, ""
                        bad = 0
                        If n > 0 And s = "" And f <> "KnobDoc.dob" Then         ' (that one has bytes at its end that nothing names)
                            For k = 0 To 40
                                If r.Lacking(head, other, b, IIf(k < 20, IIf(k < n, n - 1 - k, 0), (n - 1) * (k - 20) \ 20), head, other, b, n) = "" Then bad = bad + 1
                            Next
                            Check JoinPath(Folder, f) & " cut", bad, 0
                        End If
                    End If
                End If
            End If
        End If
        f = Dir$()
    Loop
    For Each v In folders: AllWhole JoinPath(Folder, v): Next
End Sub

' A form with Count pictures, open in the IDE.
Private Function RigOpened(ByVal Count As Long) As Session
    Dim b As New FormBin, k As Long, s As String, all As String, missing As String
    PutFile "R.ube", "Type=Exe/Form=Rig.frm/Startup=""Rig""/Name=""R""/"
    s = "VERSION 5.00" & vbCrLf & "Begin VB.Form Rig " & vbCrLf & "   Caption         =   ""Rig""" & vbCrLf & "   ClientHeight    =   3000" & vbCrLf & "   ClientWidth     =   4000" & vbCrLf
    For k = 1 To Count
        s = s & "   Begin VB.PictureBox P" & k & " " & vbCrLf & "      Height          =   900" & vbCrLf & "      Left            =   " & k * 1000 - 900 & vbCrLf & "      Picture         =   ""Rig.frx"":" & Right$("000" & Hex$(Len(all)), 4) & vbCrLf & _
            "      Top             =   120" & vbCrLf & "      Width           =   900" & vbCrLf & "   End" & vbCrLf
        all = all & b.PackPicture(Bitmap(10 + 20 * k))
    Next
    PutBytes "Rig.frm", s & "End" & vbCrLf & Replace("Attribute VB_Name = ""Rig""/Attribute VB_GlobalNameSpace = False/Attribute VB_Creatable = False/Attribute VB_PredeclaredId = True/Attribute VB_Exposed = False/Option Explicit/' the code/", "/", vbCrLf)
    PutBytes "Rig.frx", all
    Set RigOpened = New Session
    Check "opened", RigOpened.OpenFile(JoinPath(mAt, "R.ube"), missing) & missing, ""
    Check "read", RigOpened.Projects(1).Docs(1).OpenText(), ""
End Function

' The same in the IDE: beside a form of one and of three pictures; with another head; and a form that is opened when it is cut already.
Private Sub FormsCut()
    Dim s As Session, d As ModuleDoc, n As Long, cut As Variant, was As String, frx As String, l As Long, c As Long, what As String, way As Long, size As Long, last As Long, rig As String
    For n = 1 To 3 Step 2
        For way = 0 To 3                   ' 0: the code; 1: drawn; 2: a control moved after it; 3: another text in the form's file as well
            Set s = RigOpened(n)
            was = BytesOf("Rig.frm"): frx = BytesOf("Rig.frx"): size = Len(frx)
            last = InStrRev(frx, "lt" & vbNullChar & vbNullChar) - 5
            For Each cut In Array(last - 1, last, last + 1, last + 3, last + 4, last + 8, last + 11, last + 12, last + 13, (last + size) \ 2, size - 2, size - 1)
                If cut >= 0 Then
                    Set s = RigOpened(n)
                    Set d = s.DocAt(JoinPath(mAt, "Rig.frm"))
                    what = n & " pictures, way " & way & ", cut at " & cut & ": "
                    If way = 1 Or way = 2 Then Check what & "drawn", d.OpenDesign() & d.DesignFault, ""
                    PutBytes "Rig.frx", Left$(frx, cut)
                    If way = 3 Then PutBytes "Rig.frm", was & "' theirs" & vbCrLf
                    Check what & "is not taken", Look(s), "0 0 0!"
                    Check what & "the file beside it is named", d.Changed1, JoinPath(mAt, "Rig.frx")
                    If way = 2 Then
                        d.Design.RenameRoot "Rig2"
                    ElseIf cut Mod 2 = 1 Then
                        d.Buffer.Undo l, c
                    End If
                    Check what & "saved", d.Save(), ""
                    Check what & "the pictures are there", BytesOf("Rig.frx") = frx, True
                    If way <> 2 Then Check what & "and the form", BytesOf("Rig.frm") = was, True
                End If
            Next
        Next
    Next
    ' another picture, whole
    Set s = RigOpened(3)
    Set d = s.DocAt(JoinPath(mAt, "Rig.frm"))
    frx = BytesOf("Rig.frx")
    PutBytes "Rig.frx", frx & "more"
    Check "a longer one is taken", Look(s), "1 0 0"
    PutBytes "Rig.frx", frx
    Check "and the shorter one", Look(s), "1 0 0"
    ' it was cut before the IDE saw it
    Set s = RigOpened(3)
    frx = BytesOf("Rig.frx")
    PutBytes "Rig.frx", Left$(frx, Len(frx) - 7)
    Set s = New Session
    Check "opened", s.OpenFile(JoinPath(mAt, "R.ube"), what), ""
    Set d = s.DocAt(JoinPath(mAt, "Rig.frm"))
    Check "it is drawn", d.OpenDesign(), ""
    Check "and told", InStr(d.DesignFault, "not whole") > 0 And InStr(d.DesignFault, "Picture of P3") > 0 And InStr(d.DesignFault, "P2") = 0, True
    PutBytes "Rig.frm", BytesOf("Rig.frm") & "' theirs" & vbCrLf
    Check "the form of another program is taken: nothing is lost by it", Look(s), "1 0 0"
    PutBytes "Rig.frx", frx
    Check "and the whole file", Look(s) & d.OpenDesign() & d.DesignFault, "1 0 0"
End Sub

' ---------------------------------------------------------------- new pieces beside lost ones

' The places that Head names in the file F.Ext, a line each: the value.
Private Function NamedIn(ByVal Head As String) As String()
    Dim w() As String, k As Long, s As String
    w = Split(Head, vbCrLf)
    For k = 0 To UBound(w)
        If InStr(w(k), """:") > 0 Then s = s & "|" & Trim$(Mid$(w(k), InStr(w(k), "=") + 1))
    Next
    NamedIn = Split(Mid$(s, 2), "|")
End Function

' Forms with pieces of all kinds whose file is missing, empty or cut; new pieces, saved many times; the right file comes back while the form is open, or later.
Private Sub LostPieces()
    Dim ext As Variant, round1 As Long, n As Long, k As Long, j As Long, kinds(0 To 7) As Long, old(0 To 7) As String, now1(0 To 7) As String, isLost(0 To 7) As Boolean, isNew1(0 To 7) As Boolean, kind As String, key As String
    Dim head As String, all As String, cut As Long, bin As FormBin, b() As Byte, size As Long, packed As String, step1 As Long, v() As String, first() As String, was As String, r As FormBin, back() As Byte, what As String, bad As Long
    Dim start(0 To 8) As Long, other As FormBin, miss As String, names() As String, i As Long, copies As Long, isGone As Boolean, filled As FormBin, small As Long
    For Each ext In Array("frx", "ctx", "pgx", "dox")
        For round1 = 1 To 150
            n = 2 + Int(Rnd * 6): head = "": all = ""
            For k = 0 To n - 1
                ' (of the last kind nobody can tell where it ends: it is never the last one, and may get the bytes behind it that nothing names any more)
                kinds(k) = Int(Rnd * IIf(k = n - 1, 11, 12))
                old(k) = KindOf(kinds(k), kind, key)
                start(k) = Len(all)
                head = head & Replace(LinesFor(kinds(k), Len(all)), "F.frx", "F." & ext)
                all = all & old(k)
                now1(k) = old(k): isLost(k) = False: isNew1(k) = False
            Next
            start(n) = Len(all)
            ToBytes all, back
            isGone = (round1 Mod 5 = 0)
            Select Case round1 Mod 5
            Case 0, 1: cut = 0
            Case 2: cut = start(Int(Rnd * n))
            Case Else
                Do
                    cut = Int(Rnd * Len(all))
                    For k = 0 To n - 1
                        If cut > start(k) And cut < start(k + 1) And (kinds(k) = 11 Or kinds(k) = 10 And cut < start(k) + 12) Then cut = -1
                    Next
                Loop Until cut >= 0
            End Select
            For k = 0 To n - 1: isLost(k) = (start(k + 1) > cut): Next
            what = ext & " " & round1 & " cut at " & cut & " of " & Len(all) & ": "
            first = NamedIn(head)
            Set bin = New FormBin
            bin.Give "F." & ext, back, cut, isGone
            miss = bin.Load(head, "")
            bad = 0
            For k = 0 To n - 1
                If bin.Lacks(first(k)) <> isLost(k) Then bad = bad + 1
                If Not isLost(k) Then If bin.Piece(first(k)) <> old(k) Then bad = bad + 1
            Next
            Check what & "lost is what is lost", bad, 0
            For step1 = 1 To 1 + Int(Rnd * 5)
                v = NamedIn(head)
                ' one or two lines get another piece; sometimes a second line the same one
                For j = 0 To Int(Rnd * 2)
                    k = Int(Rnd * n)
                    now1(k) = KindOf(kinds(k), kind, key)
                    Select Case kinds(k)
                    Case 2, 3: now1(k) = bin.PackList("new" & step1 & vbLf & Rnd)
                    Case 4, 5: now1(k) = bin.PackText(String$(Int(Rnd * 400), "n"))
                    Case 6: now1(k) = bin.PackLong(Rnd & vbCrLf)
                    Case 7: now1(k) = bin.PackPages("New" & step1)
                    Case 0, 1, 10: now1(k) = bin.PackPicture(Bitmap(3 + step1))
                    Case 9, 11: now1(k) = bin.PackBytes(String$(Int(Rnd * 90), "b"))
                    End Select
                    isLost(k) = False: isNew1(k) = True
                    was = Split(head, vbCrLf)(3 * k + 1)
                    names = Split(head, vbCrLf)
                    names(3 * k + 1) = Left$(was, InStr(was, "=")) & "   " & IIf(kinds(k) = 6, "$", "") & bin.Keep(now1(k), "F." & ext) & "  "
                    head = Join(names, vbCrLf)
                Next
                packed = bin.Compact(head, "F." & ext, b, size)
                v = NamedIn(packed)
                bad = 0: small = 0
                For k = 0 To n - 1
                    If isLost(k) Then
                        If v(k) <> first(k) Then bad = bad + 1
                    Else
                        small = small + 1
                    End If
                    For j = 0 To k - 1
                        If Replace(v(k), "$", "") = Replace(v(j), "$", "") Then bad = bad + 1
                    Next
                Next
                Check what & "names after save " & step1, bad, 0
                ' the saved form is opened
                Set r = New FormBin
                r.Give "F." & ext, b, size, size = 0
                miss = r.Load(packed, "")
                bad = 0
                For k = 0 To n - 1
                    If r.Lacks(v(k)) <> isLost(k) Then bad = bad + 1
                    If isLost(k) Then
                        If r.Piece(v(k)) <> bin.Piece(v(k)) And size > 0 Then bad = bad + 1
                    ElseIf r.Piece(v(k)) <> now1(k) Then
                        bad = bad + 1
                    End If
                Next
                Check what & "opened after save " & step1, bad, 0
                If small > 0 Then Check what & "says what is lost", UBound(Split(r.Lacking(packed, "F." & ext, b, size, "", "", b, 0) & " ", vbLf)), n - small
                ' the right file is put in its place while nobody looks
                Set other = New FormBin
                other.Give "F." & ext, back, Len(all), False
                miss = other.Load(packed, "")
                bad = 0
                For k = 0 To n - 1
                    If isLost(k) Then
                        If other.Lacks(v(k)) Or Left$(other.Piece(v(k)), Len(old(k))) <> old(k) Then bad = bad + 1
                    ElseIf isNew1(k) And small < n Then
                        If Not other.Lacks(v(k)) Then If v(k) <> first(k) Then bad = bad + 1
                    ElseIf small < n Then
                        If v(k) <> first(k) Or other.Lacks(v(k)) Or Left$(other.Piece(v(k)), Len(old(k))) <> old(k) Then bad = bad + 1
                    End If
                Next
                If small < n Then Check what & "the right file later, after save " & step1, bad, 0
                ' half of the time the form is closed and opened again
                If Rnd < 0.5 And size > 0 Then Set bin = r: head = packed
            Next
            ' it comes back while the form is open
            copies = bin.HasLost() And small < n
            If copies <> 0 Then
                Check what & "comes back", bin.Fill("F." & ext, back, Len(all)), True
                packed = bin.Compact(head, "F." & ext, b, size)
                v = NamedIn(packed)
                Set filled = New FormBin
                filled.Give "F." & ext, b, size, False
                miss = filled.Load(packed, "")
                bad = 0
                For k = 0 To n - 1
                    If filled.Lacks(v(k)) Or IIf(kinds(k) = 11, Left$(filled.Piece(v(k)), Len(now1(k))), filled.Piece(v(k))) <> now1(k) Then bad = bad + 1
                Next
                Check what & "everything is there", bad & filled.LostRows & InStr(BytesText(b, size), "<UBE"), "00"
            End If
            If mWrong > 30 Then Exit Sub
        Next
    Next
End Sub

Private Function BytesText(ByRef Bytes() As Byte, ByVal Size As Long) As String
    Dim k As Long
    BytesText = Space$(Size)
    For k = 0 To Size - 1: Mid$(BytesText, k + 1, 1) = ChrW$(Bytes(k)): Next
End Function

' A form, a UserControl, a PropertyPage or a UserDocument with a list, its numbers and a text with two lines, open and drawn.
Private Function LossOpened(ByVal Ext As String, ByVal Beside As String, ByVal Cut As Long, ByRef Whole As String) As Session
    Dim b As New FormBin, s As String, missing As String, l1 As Long, l2 As Long, kind As String, row As String
    Select Case Ext
    Case "frm": kind = "VB.Form": row = "Form=P.frm"
    Case "ctl": kind = "VB.UserControl": row = "UserControl=P.ctl"
    Case "pag": kind = "VB.PropertyPage": row = "PropertyPage=P.pag"
    Case "dob": kind = "VB.UserDocument": row = "UserDocument=P.dob"
    End Select
    Whole = b.PackList("1" & vbLf & "2"): l1 = Len(Whole)
    Whole = Whole & b.PackList("red" & vbLf & "green"): l2 = Len(Whole)
    Whole = Whole & b.PackText("old" & vbCrLf & "text")
    PutFile "L.ube", "Type=Exe/" & row & "/Startup=""Sub Main""/Name=""L""/"
    s = "VERSION 5.00/Begin " & kind & " P /   ClientHeight    =   3000/   ClientWidth     =   4000/   Begin VB.TextBox T2 /      Height          =   495/      Left            =   2000/      MultiLine       =   -1  'True/      Top             =   1000/      Width           =   1200/   End/" & _
        "   Begin VB.ListBox L1 /      Height          =   900/      ItemData        =   ""P." & Beside & """:0000/      Left            =   120/      List            =   ""P." & Beside & """:" & Right$("000" & Hex$(l1), 4) & _
        "/      Top             =   120/      Width           =   1200/   End/   Begin VB.TextBox T1 /      Height          =   495/      Left            =   2000/      MultiLine       =   -1  'True/      Text            =   ""P." & Beside & """:" & Right$("000" & Hex$(l2), 4) & _
        "/      Top             =   120/      Width           =   1200/   End/End/Attribute VB_Name = ""P""/Attribute VB_GlobalNameSpace = False/Attribute VB_Creatable = False/Attribute VB_PredeclaredId = True/Attribute VB_Exposed = False/Option Explicit/"
    PutBytes "P." & Ext, Replace(s, "/", vbCrLf)
    If Cut < 0 Then
        If FileExists(JoinPath(mAt, "P." & Beside)) Then Kill JoinPath(mAt, "P." & Beside)
    Else
        PutBytes "P." & Beside, Left$(Whole, Cut)
    End If
    Set LossOpened = New Session
    Check "opened", LossOpened.OpenFile(JoinPath(mAt, "L.ube"), missing) & missing, ""
End Function

Private Sub TypeText(ByVal D As ModuleDoc, ByVal Name As String, ByVal Prop As String, ByVal Text As String)
    Dim it As FormItem
    For Each it In D.Design.Tree.All()
        If it.Name = Name Then D.Design.Pick it
    Next
    Check "a text is typed", D.Design.SetProp(Prop, Text), ""
End Sub

Private Function ShownOf(ByVal D As ModuleDoc, ByVal Name As String, ByVal Prop As String) As String
    Dim it As FormItem
    For Each it In D.Design.Tree.All()
        If it.Name = Name Then ShownOf = Replace(D.Design.LinesOf(it, Prop), vbCrLf, "/")
    Next
End Function

Private Function LastKept(ByRef Folder As String) As String
    Dim s As New Session
    Folder = s.LeftBehind(): LastKept = Folder
End Function

Private Function RefsIn(ByVal File As String) As String
    Dim v As Variant
    For Each v In NamedIn(BytesOf(File)): RefsIn = RefsIn & Mid$(v, InStr(v, ":")): Next
End Function

Private Sub LossInTheIde()
    Dim i As Long, e As String, x As String, cut As Variant, s As Session, d As ModuleDoc, whole As String, what As String, v() As String, was As String, missing As String, k As Long, refs As String, l As Long, c As Long, way As Long, f As String, r As String, said As String
    For i = 0 To 3
        e = Array("frm", "ctl", "pag", "dob")(i): x = Array("frx", "ctx", "pgx", "dox")(i)
        For Each cut In Array(-1, 0, 10, 20, 30, 1000)
            For way = 0 To 3                ' 0: the right file comes back when all is saved and closed; 1: open and saved; 2: open and not saved; 3: after a recovery
                Set s = LossOpened(e, x, cut, whole)
                what = e & " cut at " & cut & " way " & way & ": "
                Set d = s.DocAt(JoinPath(mAt, "P." & e))
                Check what & "drawn", d.OpenDesign(), ""
                refs = RefsIn("P." & e)
                was = d.DesignFault
                Check what & "told", (was <> "") = (cut < Len(whole)), True
                TypeText d, "T2", "Text", "new" & vbCrLf & "text"
                Check what & "is shown", ShownOf(d, "T2", "Text"), "new/text"
                If way <> 2 And way <> 3 Then
                    For k = 1 To 3
                        Check what & "saved", d.Save(), ""
                        v = NamedIn(BytesOf("P." & e))
                        If cut < Len(whole) Then Check what & "the other names stay", Mid$(RefsIn("P." & e), 7), refs
                        Check what & "four names", v(0) <> v(1) And v(0) <> v(2) And v(0) <> v(3), True
                        d.Design.RenameRoot "P" & k
                        TypeText d, "T2", "Text", "new" & k & vbCrLf & "text"
                    Next
                    d.Design.Undo
                    TypeText d, "T2", "Text", "new" & vbCrLf & "text"
                    Check what & "saved", d.Save(), ""
                End If
                If way = 0 Then PutBytes "P." & x, BytesOf("P." & x)
                If way = 3 Then
                    Check what & "kept", s.KeepTexts(way * 100 + k), ""
                    Set s = New Session
                    f = LastKept(f)
                    Check what & "restored", s.Restore(f), ""
                    Set d = s.DocAt(JoinPath(mAt, "P." & e))
                    Check what & "drawn again", d.OpenDesign(), ""
                    Check what & "still shown", ShownOf(d, "T2", "Text"), "new/text"
                    s.PutAside f
                End If
                If way = 0 Then
                    Set s = New Session
                    Check "opened", s.OpenFile(JoinPath(mAt, "L.ube"), missing), ""
                    Set d = s.DocAt(JoinPath(mAt, "P." & e))
                    Check what & "drawn", d.OpenDesign(), ""
                    Check what & "told again", (d.DesignFault <> "") = (cut < Len(whole)), True
                    Check what & "it is there", ShownOf(d, "T2", "Text"), "new/text"
                End If
                If cut < Len(whole) Then
                    PutBytes "P." & x, whole
                    Check what & "the right file is back", Look(s), "1 0 0"
                    Check what & "drawn", d.OpenDesign() & d.DesignFault, ""
                    Check what & "to be saved", d.Dirty, True
                    Check what & "once", Look(s), "0 0 0"
                End If
                Check what & "all is shown", ShownOf(d, "T2", "Text") & " " & ShownOf(d, "T1", "Text") & " " & ShownOf(d, "L1", "List") & " " & ShownOf(d, "L1", "ItemData"), "new/text old/text red/green 1/2"
                Check what & "saved", d.Save(), ""
                Check what & "one piece each, no more", Len(BytesOf("P." & x)) & InStr(BytesOf("P." & x), "<UBE"), Len(whole) + 10 & "0"
                If way = 2 And cut < Len(whole) Then
                    d.Design.Undo
                    Check what & "Undo", ShownOf(d, "T2", "Text") & d.Save() & Len(BytesOf("P." & x)), CStr(Len(whole))
                End If
                If mWrong > 30 Then Exit Sub
            Next
        Next
    Next
    ' only the code is open, and it is changed; then the file comes back
    Set s = LossOpened("frm", "frx", -1, whole)
    Set d = s.DocAt(JoinPath(mAt, "P.frm"))
    Check "read", d.OpenText(), ""
    d.Buffer.Change 0, 0, 0, 0, "' mine" & vbCrLf
    PutBytes "P.frx", whole
    Check "no question", Look(s) & d.Dirty, "1 0 0True"
    Check "nothing is missing", d.OpenDesign() & d.DesignFault & ShownOf(d, "L1", "List"), "red/green"
    was = BytesOf("P.frx")
    Check "saved", d.Save() & (InStr(BytesOf("P.frm"), "' mine") > 0), "True"
    Check "beside it is what was there", BytesOf("P.frx") = was, True
    ' another file than the right one asks
    Set s = LossOpened("frm", "frx", 20, whole)
    Set d = s.DocAt(JoinPath(mAt, "P.frm"))
    Check "drawn", d.OpenDesign(), ""
    TypeText d, "T2", "Text", "new" & vbCrLf & "text"
    PutBytes "P.frx", Replace(whole, "1", "7")
    Check "another one asks", Look(s), "0 1 0"
    d.KeepMine
    Check "mine is saved", d.Save() & RefsIn("P.frm"), ":10000:0000:000A:001A"
    ' a control without its lost piece: cut and paste keep the name, a copy has none
    Set s = LossOpened("frm", "frx", -1, whole)
    Set d = s.DocAt(JoinPath(mAt, "P.frm"))
    Check "drawn", d.OpenDesign(), ""
    TypeText d, "T1", "Left", "1900"
    f = d.Design.CopyText()
    Check "a copy", d.Design.Paste(f, d.Design.Bin) & UBound(NamedIn(d.Design.Head)), "2"
    d.Design.Undo
    TypeText d, "T1", "Left", "1800"
    d.Design.Delete
    Check "cut", UBound(NamedIn(d.Design.Head)), 1
    Check "pasted", d.Design.Paste(f, d.Design.Bin) & UBound(NamedIn(d.Design.Head)), "2"
    Check "a form with lost pieces alone", d.Save() & FileExists(JoinPath(mAt, "P.frx")) & RefsIn("P.frm"), "False:001A:0000:000A"
    ' a new list, and new numbers, where the old ones are lost
    TypeText d, "L1", "List", "a" & vbCrLf & "b"
    Check "the numbers keep their name", InStr(d.Design.Head, """P.frx"":0000") > 0 And InStr(d.Design.Head, """P.frx"":000A") = 0, True
    d.Design.Undo
    TypeText d, "L1", "ItemData", "5" & vbCrLf & "6"
    Check "the list keeps its name", InStr(d.Design.Head, """P.frx"":0000") = 0 And InStr(d.Design.Head, """P.frx"":000A") > 0, True
    Check "the numbers are there", ShownOf(d, "L1", "ItemData"), "5/6"
    ' a recovery of a form whose file is whole does not say that it is not
    Set s = LossOpened("frm", "frx", 1000, whole)
    Set d = s.DocAt(JoinPath(mAt, "P.frm"))
    Check "read", d.OpenText(), ""
    d.Buffer.Change 0, 0, 0, 0, "' mine" & vbCrLf
    Check "kept", s.KeepTexts(999), ""
    Set s = New Session
    Check "restored", s.Restore(LastKept(f)), ""
    s.PutAside f
    Set d = s.DocAt(JoinPath(mAt, "P.frm"))
    Check "it is whole", d.OpenDesign() & d.DesignFault & ShownOf(d, "T1", "Text"), "old/text"
End Sub

Private Sub UndoOverOutside()
    Dim s As Session, d As ModuleDoc, was() As String, k As Long, f As String, l As Long, c As Long, n As Long, way As Long, other As String, frx As String, mine As String, drawn As Long, what As String
    For way = 0 To 2                       ' 0: other code and head; 1: the head alone; 2: LF line ends and UTF-8 besides
        For drawn = 0 To 1
            For k = 0 To 3
                Set s = FourOpened(was)
                f = FourFile(k): what = f & " " & way & drawn & " "
                Set d = s.DocAt(JoinPath(mAt, f))
                If drawn = 1 And d.HasForm Then Check "drawn", d.OpenDesign(), ""
                other = was(k)
                If way <> 1 Or k = 0 Then other = other & "' theirs" & IIf(way = 2, ChrW$(&HC3) & ChrW$(&HB8), "") & vbCrLf
                If k = 1 Then other = Replace(other, "Creatable = True", "Creatable = False")
                If k = 2 Then other = Replace(other, """one""", """two""")
                If k = 3 Then other = Replace(other, "ScaleHeight ", "ScaleHeight  ")
                If way = 2 Then other = ChrW$(&HEF) & ChrW$(&HBB) & ChrW$(&HBF) & Replace(other, vbCrLf, vbLf)
                frx = was(4)
                If k = 3 Then frx = was(4) & "more": PutBytes "FLetters.frx", frx
                PutBytes f, other
                Check what & "taken", Look(s) & d.Dirty, "1 0 0False"
                If drawn = 1 And d.HasForm Then Check what & "drawn", d.OpenDesign() & d.DesignFault, ""
                Check what & "Undo", d.Buffer.Undo(l, c) & d.Dirty, "TrueTrue"
                If drawn = 1 And d.HasForm Then Check what & "has its form", d.Design Is Nothing, False
                Check what & "Save", d.Save(), ""
                Check what & "is what it was", BytesOf(f) = was(k) And BytesOf("FLetters.frx") = was(4), True
                Check what & "Redo", d.Buffer.Redo(l, c) & d.Dirty, "TrueTrue"
                Check what & "Save", d.Save(), ""
                Check what & "is the other", BytesOf(f) = other And BytesOf("FLetters.frx") = frx, True
                Check what & "nothing more", Look(s) & d.Dirty, "0 0 0False"
                Check what & "Undo and Redo", d.Buffer.Undo(l, c) & d.Dirty & d.Buffer.Redo(l, c) & d.Dirty, "TrueTrueTrueFalse"
                ' changes before it and after it
                d.Buffer.Change 0, 0, 0, 0, "'1"
                If d.HasForm Then If d.OpenDesign() = "" Then d.Design.RenameRoot "FMine"
                mine = d.FileText()
                PutBytes f, was(k): If k = 3 Then PutBytes "FLetters.frx", was(4)
                Check what & "asked", Look(s), "0 1 0"
                Check what & "theirs", d.ReadAgain() & d.Dirty, "False"
                d.Buffer.Change 0, 0, 0, 0, "'2"
                d.Buffer.Undo l, c: d.Buffer.Undo l, c
                Check what & "mine is back", d.FileText() = mine, True
                Check what & "saved", d.Save(), ""
                If k = 3 Then
                    Check what & "under another name", d.Save(JoinPath(mAt, "FElse.frm")), ""
                    d.Buffer.Redo l, c
                    Check what & "theirs there", d.Save() & InStr(BytesOf("FElse.frm"), """FLetters.frx"""), "0"
                    Check what & "with its pieces", InStr(BytesOf("FElse.frm"), """FElse.frx""") > 0 And Len(BytesOf("FElse.frx")) > Len(was(4)) \ 2, True
                End If
            Next
        Next
    Next
    ' no head, no writing
    Set s = FourOpened(was)
    Set d = s.DocAt(JoinPath(mAt, "K.cls"))
    d.Buffer.Head = ""
    Check "a class without a head is not written", InStr(d.Save(), "not saved") > 0 And BytesOf("K.cls") = was(1), True
End Sub

' ---------------------------------------------------------------- files that another program changes

Private Sub OutsideChanges()
    Dim s As Session, a As ModuleDoc, b As ModuleDoc, t As String, l As Long, c As Long, list As String, enc As Long, f As String
    Set s = Opened()
    Set a = s.DocAt(JoinPath(mAt, "A.bas")): Set b = s.DocAt(JoinPath(mAt, "B.bas"))
    Check "nothing has changed", Look(s), "0 0 0"
    t = Got("A.bas")
    PutFile "A.bas", t
    Check "the same text was written", Look(s, False), "0 0 0"
    a.Buffer.Mark(3) = 2: a.CaretL = 4: a.CaretC = 2
    PutFile "A.bas", Replace(t, "Option Explicit/", "Option Explicit/' one/' two/")
    Check "another text", Look(s, False), "1 0 0"
    Check "it is here", Replace(a.FileText(), vbCrLf, "/"), Got("A.bas")
    Check "the breakpoint is at its line", a.Buffer.Mark(5) & a.Buffer.Mark(3) & " " & a.Buffer.Item(5), "20     x = 2"
    Check "the cursor too", a.CaretL & " " & a.Dirty, "6 False"
    Check "once", Look(s), "0 0 0"
    a.Buffer.Undo l, c
    Check "Undo has the old text, not saved", Replace(a.FileText(), vbCrLf, "/") & a.Dirty, t & "True"
    a.Buffer.Redo l, c
    Check "and Redo the file's", a.Dirty, False
    ' changed on both sides
    a.Buffer.Change 5, 4, 5, 5, "mine"
    PutFile "A.bas", t
    Check "both", Look(s), "0 1 0"
    Check "Save refuses", InStr(a.Save(), "another program") > 0, True
    Check "and has written nothing", Got("A.bas"), t
    a.KeepMine
    Check "known now", Look(s), "0 0 0"
    Check "mine is saved", a.Save(), ""
    Check "as it was here", InStr(Got("A.bas"), "mine = 2") > 0, True
    Check "its own writing is not one from outside", Look(s), "0 0 0"
    a.Buffer.Change 0, 0, 0, 0, "'"
    PutFile "A.bas", t
    Check "both again", Look(s), "0 1 0"
    Check "the one of the disk", a.ReadAgain() & a.Dirty & Replace(a.FileText(), vbCrLf, "/"), "False" & t
    ' gone
    Kill JoinPath(mAt, "B.bas")
    Check "gone", Look(s), "0 0 1"
    Check "once", Look(s), "0 0 0"
    Check "the text is here and not saved", b.Dirty & InStr(s.Unsaved(), "B.bas"), "True" & InStr(s.Unsaved(), "B.bas")
    PutFile "B.bas", "Attribute VB_Name = ""B""/'another/"
    Check "there again, another one", Look(s), "0 1 0"
    b.KeepMine
    Check "saved", b.Save() & InStr(Got("B.bas"), "Other") , InStr(Got("B.bas"), "Other") & ""
    ' the compiler gets all that is open
    f = JoinPath(mAt, "job"): If Not FolderExists(f) Then MakeFolder f
    list = LoadText(s.TextsFor(s.Projects(1), f), enc)
    Check "the compiler's texts", UBound(Split(list, vbLf)), 4
    PutFile "A.bas", "nothing/"
    Check "as the editor shows them", InStr(Replace(Got("job" & PathSeparator() & "1.txt"), vbCrLf, "/"), "x = 2") > 0, True
    On Error Resume Next
    s.TextsFor s.Projects(1), JoinPath(mAt, "nowhere")
    Check "a folder that cannot be written is an error", Err.Number <> 0, True
End Sub

Private Sub OutsideProject()
    Dim s As Session, p As ProjectDoc, a As ModuleDoc, b As ModuleDoc, t As String
    Set s = Opened(): Set p = s.Projects(1)
    Set a = s.DocAt(JoinPath(mAt, "A.bas")): Set b = s.DocAt(JoinPath(mAt, "B.bas"))
    t = Got("P.ube")
    PutFile "C.bas", "Attribute VB_Name = ""C""/"
    a.Buffer.Change 0, 0, 0, 0, "' mine "
    PutFile "P.ube", Replace(t, "Module=B; B.bas", "Module=C; C.bas")
    Check "the project's file", Look(s), "1 0 0"
    Check "another module, and the text that was open", p.Docs.Count & (p.Docs(1) Is a) & p.Docs(2).Name & a.Dirty & p.Dirty, "3TrueCTrueFalse"
    PutFile "P.ube", Replace(Replace(t, "Module=B; B.bas/", ""), "Module=A; A.bas/", "")
    Check "again", Look(s), "1 0 0"
    Check "the module that is not saved stays", p.Docs.Count & (p.Docs(2) Is a) & p.Dirty & InStr(p.FileText(), "Module=A; A.bas"), "2TrueTrue" & InStr(p.FileText(), "Module=A; A.bas")
    PutFile "P.ube", t
    Check "both", Look(s), "0 1 0"
    Check "Save refuses", InStr(p.Save(), "another program") > 0 And Got("P.ube") = t, True
    p.KeepMine
    Check "then not", p.Save(), ""
End Sub

Private Sub OutsidePieces()
    Dim s As Session, d As ModuleDoc, b() As Byte, n As Long
    Set s = Opened()
    Set d = s.DocAt(JoinPath(mAt, "FLetters.frm"))
    Check "drawn", d.OpenDesign(), ""
    n = ReadBytesFile(d.BinaryPath, b)
    b(n - 1) = b(n - 1) Xor 1
    WriteBytesFile d.BinaryPath, b, n
    Check "the file beside a form", Look(s), "1 0 0"
    Check "it is read again when it is drawn", d.Design Is Nothing, True
    Check "drawn again", d.OpenDesign(), ""
    d.Design.RenameRoot "FOther"
    b(n - 1) = b(n - 1) Xor 1
    WriteBytesFile d.BinaryPath, b, n
    Check "both", Look(s), "0 1 0"
    Check "Save refuses", InStr(d.Save(), "another program") > 0, True
End Sub

' A file that the user may not write (Mode 1), or that cannot be read now (2); 0: as usual.
Private Sub Guard(ByVal File As String, ByVal Mode As Long)
#If Linux Then
    Dim a() As Byte, rc As Long
    a = CText(JoinPath(mAt, File))
    rc = CChmod1(VarPtr(a(0)), Array(&H1B4, &H124, 0)(Mode))
#Else
    Close #9
    SetAttr JoinPath(mAt, File), IIf(Mode = 1, vbReadOnly, vbNormal)
    If Mode = 2 Then Open JoinPath(mAt, File) For Binary Access Read Write Lock Read Write As #9
#End If
End Sub

Private Sub GuardedFiles()
    Dim s As Session, d As ModuleDoc, was() As String, k As Long, mode As Long, f As String, what As String, n As Long, r As String, other As String
    For mode = 1 To 2
        For k = 0 To 5
            Set s = FourOpened(was)
            f = FourFile(k): what = f & " guarded " & mode & " "
            For n = 0 To 3
                Set d = s.DocAt(JoinPath(mAt, FourFile(n)))
                If d.HasForm Then If d.OpenDesign() = "" Then d.Design.RenameRoot "FMine"
                d.Buffer.Change 0, 0, 0, 0, "' mine "
            Next
            s.Projects(1).PutSetting "Title", "mine", True
            other = was(k)
            ' (a change that the IDE cannot look at)
            If mode = 2 And k < 4 Then other = other & "' theirs" & vbCrLf: PutBytes f, other
            Guard f, mode
            Check what & "looked at", Look(s), "0 0 0"
            If k = 5 Then
                r = s.Projects(1).Save(): n = s.Projects(1).Dirty
            Else
                Set d = s.DocAt(JoinPath(mAt, IIf(k = 4, "FLetters.frm", f)))
                r = d.Save(): n = d.Dirty
            End If
            Check what & "Save says so", InStr(r, JoinPath(mAt, f) & IIf(mode = 1, " could not be saved", " cannot be read now")) > 0, True
            Check what & "it is still not saved", n, -1
            Guard f, 0
            Check what & "the file is as it was", BytesOf(f) = other, True
            If k = 3 Or k = 4 Then Check what & "and the one beside it", BytesOf(FourFile(7 - k)) = was(7 - k), True
            Check what & "nothing is left", FileExists(JoinPath(mAt, f) & ".ube-new"), False
            If mode = 2 And k < 4 Then
                Check what & "then it is asked", Look(s), "0 1 0"
            ElseIf k < 5 Then
                Check what & "then it is saved", d.Save() & d.Dirty, "False"
            Else
                Check what & "then it is saved", s.Projects(1).Save() & s.Projects(1).Dirty, "False"
            End If
        Next
    Next
End Sub

' ---------------------------------------------------------------- saving that fails

Private Sub FailedSaves()
    Dim s As Session, p As ProjectDoc, d As ModuleDoc, t As String, text As String, f As String, k As Long
    Set s = Opened(): Set p = s.Projects(1)
    t = p.FileText()
    Check "a project into a folder that is not there", InStr(p.SaveAs(JoinPath(JoinPath(mAt, "nowhere"), "Q.vbp")), "could not be saved") > 0, True
    Check "it is where it was", p.Path & p.Folder & p.Dirty & p.FileText() & p.Docs(1).Written, JoinPath(mAt, "P.ube") & mAt & "False" & t & "A.bas"
    p.PutSetting "Title", "other", True
    Check "and is saved there", p.Save() & InStr(Got("P.ube"), "Title=""other"""), InStr(Got("P.ube"), "Title=""other""") & ""
    f = JoinPath(mAt, "sub"): If Not FolderExists(f) Then MakeFolder f
    Check "into another folder", p.SaveAs(JoinPath(f, "Q.ube")) & p.Docs(1).Written, "..\A.bas"
    ' a form with pictures: both files or none
    For k = 1 To 2
        Set d = s.DocAt(JoinPath(mAt, "FLetters.frm"))
        Check "drawn", d.OpenDesign(), ""
        If k = 2 Then d.Design.RenameRoot "FNext"
        text = d.FileText()
        f = JoinPath(mAt, "Wall.frm"): If Not FolderExists(f) Then MakeFolder f
        Check "a form as a file that cannot be written", InStr(d.Save(f), "could not be saved") > 0, True
        Check "no file beside it is left", FileExists(JoinPath(mAt, "Wall.frx")) & FileExists(f & ".ube-new") & FileExists(JoinPath(mAt, "Wall.frx.ube-new")), "FalseFalseFalse"
        Check "the form is the one it was", d.Path & d.Dirty & (d.FileText() = text), JoinPath(mAt, "FLetters.frm") & (k = 2) & "True"
    Next
    Check "and is saved", d.Save() & InStr(Got("FLetters.frm"), "FNext") & (d.FileText() = text), InStr(Got("FLetters.frm"), "FNext") & "True"
    Check "as another one", d.Save(JoinPath(mAt, "FNew.frm")) & FileExists(JoinPath(mAt, "FNew.frx")) & InStr(Got("FNew.frm"), "FNew.frx"), "True" & InStr(Got("FNew.frm"), "FNew.frx")
End Sub

' ---------------------------------------------------------------- the texts for a recovery

Private Sub Edit1(ByVal s As Session, ByVal Round As Long)
    Dim d As ModuleDoc, l As Long, c As Long
    For Each d In s.Projects(1).Docs
        If d.Kind = "module" Then d.Buffer.Change 0, 0, 0, Len(d.Buffer.Item(0)), "' round " & Round
    Next
    Set d = s.Projects(1).Docs(3)
    If d.OpenDesign() = "" Then d.Design.RenameRoot "FRound" & Round
    s.Projects(1).PutSetting "Title", "round " & Round, True
    If Round = 3 Then s.Projects(1).Docs(2).Buffer.Undo l, c
End Sub

' What a process does that is ended at one of its steps: it keeps its texts three times, and then all is saved.
Private Sub TwoRounds(ByVal Steps As Long)
    Dim s As Session, k As Long, d As ModuleDoc
    Set s = Opened()
    Edit1 s, 1
    If s.KeepTexts(1) <> "" Then Err.Raise 5
    WriteText JoinPath(mAt, "said.txt"), "1"
    mSteps = Steps
    For k = 2 To 3
        Edit1 s, k
        If s.KeepTexts(k) <> "" Then Err.Raise 5
    Next
    mSteps = mSteps + 1                  ' (this one is not the IDE's)
    WriteText JoinPath(mAt, "said.txt"), "3"
    s.ForgetTextsKept
End Sub

Private Function RoundsOf(ByVal s As Session) As String
    Dim d As ModuleDoc, p As ProjectDoc, w As String, k As Long
    If s.Projects.Count <> 1 Then RoundsOf = s.Projects.Count & " projects": Exit Function
    Set p = s.Projects(1)
    w = Right$(p.Setting("Title"), 1)
    For Each d In p.Docs
        If d.OpenText() <> "" Then RoundsOf = "not open: " & d.Name: Exit Function
        If d.Kind = "form" Then
            w = w & Right$(AttributeOf(d.Buffer.Head, "VB_Name"), 1)
            If d.OpenDesign() <> "" Or d.DesignFault <> "" Then w = w & "?"
        Else
            w = w & Right$(d.Buffer.Item(0), 1)
        End If
    Next
    RoundsOf = w
End Function

Private Sub Recovery()
    Dim n As Long, h As LongPtr, id As Long, code As Long, s As Session, f As String, r As String, said As String, exe As String, t As Double, seen As String, lost As Long
    exe = JoinPath(App.Path, App.EXEName)
    If PathSeparator() = "\" And InStr(App.EXEName, ".") = 0 Then exe = exe & ".com"
    For n = 1 To 200
        h = PortStart(exe, "-die " & n & " " & mAt, CurDir$, "", id, True)
        If h = 0 Then Check exe & " is started", False, True: Exit Sub
        t = Timer
        Do Until PortEnded(h, code)
            PortSleep 2
            If Timer - t > 20 Then PortKill h: Check "step " & n & " ends", False, True: Exit Do
        Loop
        PortClose h
        said = Got("said.txt")
        Set s = New Session
        f = s.LeftBehind()
        If f = "" Then
            ' (only when all was saved)
            If said <> "3" Then lost = lost + 1: Check "step " & n & ": texts are there", said, "3"
        Else
            r = s.Restore(f)
            Check "step " & n & ": restored", r, ""
            r = RoundsOf(s)
            If InStr(seen, r) = 0 Then seen = seen & r & " "
            If r <> "1111" And r <> "2222" And r <> "3323" Then lost = lost + 1: Check "step " & n & ": one round, whole", r, "1111, 2222 or 3323"
            If r = "1111" And said = "3" Then Check "step " & n & ": the newest one", r, "3323"
            Check "it is not saved", s.Projects(1).Dirty & s.Projects(1).Docs(1).Dirty, "TrueTrue"
            s.PutAside f
            Check "it is not offered again", s.LeftBehind(), ""
        End If
        If code = 0 Then Exit For
    Next
    Check "steps until the end (" & n & "), rounds seen: " & seen, n > 20 And n < 200 And Len(seen) = 15, True
    Console.WriteLine "recovery: ended at each of " & n - 1 & " steps, rounds found: " & seen & "; lost " & lost
    FailedRound
End Sub

' A round that cannot be written says so, and leaves the one before.
Private Sub FailedRound()
    Dim s As Session, f As String, g As String, r As String, t As Session, d As ModuleDoc
    Set s = Opened()
    Edit1 s, 1
    Check "kept", s.KeepTexts(1), ""
    f = JoinPath(StateFolder(), "recover-" & ProcessId())
    ' (a folder is where the next round wants a file)
    MakeFolder JoinPath(f, "2-3.txt")
    Edit1 s, 2
    Check "the second round says why not", s.KeepTexts(2) <> "", True
    RemoveFolder JoinPath(f, "2-3.txt")
    Set t = New Session
    Check "the first is still there", t.Restore(f) & RoundsOf(t), "1111"
    Check "the next call tries again", s.KeepTexts(2), ""
    Set t = New Session
    Check "and there it is", t.Restore(f) & RoundsOf(t), "2222"
    ' the project's file has gone, and a module that it did not have
    Kill JoinPath(mAt, "P.ube")
    Set t = New Session
    Check "without the project's file", t.Restore(f) & RoundsOf(t), "2222"
    Check "what the disk had is remembered", Look(t), "0 0 1"
    Set s = Opened()
    Check "one project that was saved", s.KeepTexts(5), ""
    s.Projects(1).Docs(1).Buffer.Change 0, 0, 0, 0, "'"
    Check "a module alone", s.KeepTexts(6), ""
    PutFile "P.ube", "Type=Exe/Name=""P""/"
    f = JoinPath(StateFolder(), "recover-" & ProcessId())
    Set t = New Session
    Check "the project does not have it any more", t.Restore(JoinPath(StateFolder(), "recover-" & ProcessId() & "-2")) & t.Projects(1).Docs.Count, "1"
    s.ForgetTextsKept
    ForgetFolder f
    ' the files of texts that were kept are not missed
    Set s = Opened()
    Edit1 s, 1
    Check "kept", s.KeepTexts(1), ""
    f = JoinPath(StateFolder(), "recover-" & ProcessId())
    For Each d In s.Projects(1).Docs: Kill d.Path: Next
    Kill JoinPath(mAt, "P.ube")
    Set t = New Session
    Check "nothing is said to be missing", t.Restore(f) & RoundsOf(t), "1111"
    Set s = Opened()
    s.Projects(1).Docs(1).Buffer.Change 0, 0, 0, 0, "'"
    Check "A alone", s.KeepTexts(2), ""
    Kill JoinPath(mAt, "A.bas"): Kill JoinPath(mAt, "B.bas")
    f = JoinPath(StateFolder(), "recover-" & ProcessId() & "-2")
    Set t = New Session
    r = t.Restore(f)
    Check "B is missing, A is not", InStr(r, "B.bas") > 0 And InStr(r, "A.bas") = 0, True
    OtherProcess f
End Sub

' Another program has the number of the IDE that left the texts in Folder.
Private Sub OtherProcess(ByVal Folder As String)
    Dim exe As String, h As LongPtr, id As Long, f As String, s As Session, t As String, enc As Long, k As Long, birth As String
    exe = JoinPath(App.Path, App.EXEName)
    If PathSeparator() = "\" And InStr(App.EXEName, ".") = 0 Then exe = exe & ".com"
    h = PortStart(exe, "-wait", CurDir$, "", id, True)
    Check "a second process", h <> 0, True
    birth = ProcessBirth(id)
    Check "its birth", birth <> "" And birth = ProcessBirth(id) And birth <> ProcessBirth(ProcessId()), True
    Check "none of a process that is not there", ProcessBirth(2147480000), ""
    f = JoinPath(StateFolder(), "recover-" & id)
    MakeFolder f
    t = LoadText(JoinPath(Folder, "list.txt"), enc)
    ForgetFolder Folder
    ForgetFolder JoinPath(StateFolder(), "recover-" & ProcessId())
    WriteText JoinPath(f, "list.txt"), t
    Set s = New Session
    Check "its number, but the texts are another's", s.LeftBehind(), f
    k = InStrRev(t, vbTab)
    WriteText JoinPath(f, "list.txt"), Left$(t, k) & birth & vbLf
    Check "its own", s.LeftBehind(), ""
    WriteText JoinPath(f, "list.txt"), Left$(t, InStrRev(t, vbLf & "ide"))
    Check "of an older IDE: the number alone", s.LeftBehind(), ""
    PortKill h
    ' (Linux: its number is free only when somebody has asked for its end)
    Do Until PortEnded(h, k): PortSleep 2: Loop
    PortClose h
    Check "and gone", s.LeftBehind(), f
    ForgetFolder f
End Sub

Private Sub ForgetFolder(ByVal Path As String)
    If FolderExists(Path) Then RemoveFolder Path
End Sub

' ---------------------------------------------------------------- two names that differ in capitals only

Private Sub OnlyCapitals()
    Dim s As Session, missing As String, d As ModuleDoc
    If PathSeparator() = "\" Then Exit Sub
    PutFile "Two.ube", "Type=Exe/Module=One; One.bas/Module=Uno; one.bas/Startup=""Sub Main""/Name=""Two""/"
    PutFile "One.bas", "Attribute VB_Name = ""One""/' big/"
    PutFile "one.bas", "Attribute VB_Name = ""Uno""/' small/"
    Set s = New Session
    Check "opened", s.OpenFile(JoinPath(mAt, "Two.ube"), missing) & missing, ""
    Check "each has its module", s.DocAt(JoinPath(mAt, "One.bas")).Name & s.DocAt(JoinPath(mAt, "one.bas")).Name, "OneUno"
    For Each d In s.Projects(1).Docs: Check "open", d.OpenText(), "": d.Buffer.Change 0, 0, 0, 0, "'" & d.Name: Next
    Check "kept", s.KeepTexts(1), ""
    Set s = New Session
    Check "restored", s.Restore(JoinPath(StateFolder(), "recover-" & ProcessId())), ""
    Check "each its own", s.Projects(1).Docs(1).Buffer.Item(0) & s.Projects(1).Docs(2).Buffer.Item(0), "'One' big'Uno' small"
End Sub

Private Function Any1(ByVal N As Long) As Long
    Any1 = Int(Rnd * N)
End Function

' ---------------------------------------------------------------- the numbers of the lines

Private Function Numbers(ByVal b As TextBuffer) As String
    Dim k As Long
    For k = 0 To b.Count - 1
        Numbers = Numbers & b.LineId(k) & "." & b.Mark(k) & " "
    Next
End Function

Private Function Sample(ByVal N As Long) As String
    Dim k As Long
    For k = 1 To N
        Sample = Sample & "    row" & k & " = " & k & vbCrLf
        If k Mod 7 = 0 Then Sample = Sample & vbCrLf
    Next
End Function

Private Sub LinesKeepTheirNumbers()
    Dim b As TextBuffer, s As String, id As Long, id2 As Long, l As Long, c As Long
    Set b = New TextBuffer
    b.Take Sample(10)
    b.Mark(4) = 2
    id = b.LineId(4)
    b.Change 2, 0, 2, 0, "one" & vbCrLf & "two" & vbCrLf, , , True
    Check "pushed down", b.LineOf(id) & "," & b.Mark(6), "6,2"
    b.Change 6, 4, 6, 8, "other"
    Check "edited", b.LineOf(id) & "," & b.Mark(6), "6,2"
    b.Change 6, 0, 6, 0, vbCrLf
    Check "Enter before it", b.LineOf(id) & "," & b.Mark(7) & b.Mark(6), "7,20"
    b.Change 7, Len(b.Item(7)), 7, Len(b.Item(7)), vbCrLf
    Check "Enter after it", b.LineOf(id) & "," & b.Mark(7) & b.Mark(8), "7,20"
    s = b.Part(7, 0, 9, 0)
    b.Change 7, 0, 9, 0, ""
    Check "cut", b.LineOf(id), -1
    b.Change 1, 0, 1, 0, s
    Check "pasted elsewhere", b.LineOf(id) & "," & b.Mark(1), "1,2"
    b.Change 5, 0, 5, 0, s
    Check "pasted again", b.LineOf(id) & "," & b.Mark(5), "1,0"
    b.Undo l, c: b.Undo l, c
    Check "undone", b.LineOf(id), -1
    b.Undo l, c
    Check "back where it was", b.LineOf(id) & "," & b.Mark(7), "7,2"
    b.Redo l, c: b.Redo l, c
    Check "and again", b.LineOf(id) & "," & b.Mark(1), "1,2"
    ' a comment for a block, its indent, a line with Backspace
    Set b = New TextBuffer
    b.Take Sample(10)
    b.Mark(3) = 2: id = b.LineId(3): id2 = b.LineId(4)
    b.Change 2, 0, 5, Len(b.Item(5)), "'" & b.Item(2) & vbCrLf & "'" & b.Item(3) & vbCrLf & "'" & b.Item(4) & vbCrLf & "'" & b.Item(5)
    Check "a block as remarks", b.LineOf(id) & "," & b.LineOf(id2) & "," & b.Mark(3), "3,4,2"
    b.Change 2, Len(b.Item(2)), 3, 0, ""
    Check "joined to the one before", b.LineOf(id) & "," & b.LineOf(id2), "-1,3"
    b.Undo l, c
    Check "and back", b.LineOf(id) & "," & b.Mark(3), "3,2"
    b.ForgetLost 2
    b.Change 3, 0, 4, 0, ""
    b.ForgetLost 2
    b.Undo l, c
    Check "all breakpoints were cleared meanwhile", b.LineOf(id) & "," & b.Mark(3), "3,0"
End Sub

Private Sub OneEdit(ByVal b As TextBuffer, ByRef Clip As String)
    Dim a As Long, n As Long, k As Long, l As Long, c As Long, s As String
    Static no As Long
    no = no + 1
    a = Any1(b.Count)
    n = Any1(4): If a + n > b.Count - 1 Then n = b.Count - 1 - a
    Select Case Any1(11)
    Case 0: b.Change a, Any1(Len(b.Item(a)) + 1), a, Len(b.Item(a)), "x" & no
    Case 1: b.Change a, 0, a + n, 0, ""
    Case 2: b.Change a, 0, a, 0, "new" & no & vbCrLf & vbCrLf
    Case 3: k = Any1(Len(b.Item(a)) + 1): b.Change a, k, a, k, vbCrLf
    Case 4: Clip = b.Part(a, 0, a + n, 0): b.Change a, 0, a + n, 0, ""
    Case 5: If Clip <> "" Then b.Change a, 0, a, 0, Clip
    Case 6: For k = 1 To Any1(4) + 1: b.Undo l, c: Next
    Case 7: For k = 1 To Any1(4) + 1: b.Redo l, c: Next
    Case 8: If a > 0 Then b.Change a - 1, Len(b.Item(a - 1)), a, 0, ""
    Case 9
        For k = a To a + n: s = s & "  " & b.Item(k) & IIf(k < a + n, vbCrLf, ""): Next
        b.Change a, 0, a + n, Len(b.Item(a + n)), s
    Case 10: b.Change a, Len(b.Item(a)), a, Len(b.Item(a)), "q", , , True
    End Select
End Sub

Private Function AllDifferent(ByVal b As TextBuffer) As String
    Dim k As Long
    For k = 0 To b.Count - 1
        If b.LineId(k) = 0 Or b.LineOf(b.LineId(k)) <> k Then AllDifferent = "line " & k & " has " & b.LineId(k) & ", which is at " & b.LineOf(b.LineId(k)): Exit Function
    Next
End Function

Private Sub TestChanges()
    Dim round As Long, b As TextBuffer, other As TextBuffer, clip As String, k As Long, l As Long, c As Long, kept As String, keptNo As String, was As String, wasNo As String, s As String, bad As String, n As Long
    Dim seen As Long, lost As Long
    For round = 1 To 300
        Set b = New TextBuffer: b.HidesNotes = True
        b.Take Sample(5 + Any1(30)) & IIf(Any1(2) = 0, "Public Property Get Item() As Long" & vbCrLf & "Attribute Item.VB_UserMemId = 0" & vbCrLf & "End Property" & vbCrLf, "")
        For k = 0 To 5: b.Mark(Any1(b.Count)) = 2: Next
        clip = ""
        For k = 1 To Any1(12): OneEdit b, clip: Next
        kept = b.Whole(): keptNo = PlainNumbers(b)
        b.Keep
        Check "nothing has moved", b.Moves() & b.IsOther, "False"
        For k = 1 To Any1(25) + 1
            OneEdit b, clip
            If bad = "" Then bad = AllDifferent(b): If bad <> "" Then bad = "round " & round & " edit " & k & ": " & bad
        Next
        Check "each line has a number of its own", bad, "": bad = ""
        ' lines that were not touched are found by what they say
        For k = 0 To b.Count - 1
            If Left$(b.Item(k), 7) = "    row" Then
                s = b.Item(k): n = 0
                For l = 0 To b.KeptCount - 1
                    If b.KeptItem(l) = s Then n = n + 1: c = l
                Next
                For l = 0 To b.Count - 1
                    If b.Item(l) = s Then n = n + 1
                Next
                ' (a line that was joined to another one and parted again is a new one: in a few cases out of a hundred it may be)
                If n = 2 Then seen = seen + 1: If b.LineThere(k) <> c + 1 Or b.LineShown(c + 1) <> k Then lost = lost + 1
            End If
        Next
        was = b.Whole(): wasNo = PlainNumbers(b)
        b.PutKeptBack
        Check "the program's text is back", b.Whole(), kept
        Check "with its numbers", PlainNumbers(b), keptNo
        Check "it is the program's", b.IsOther, False
        If kept <> was Then b.Undo l, c
        Check "one Undo brings the changes back", b.Whole(), was
        Check "with theirs", PlainNumbers(b), wasNo
        ' the file is another one now
        Set other = New TextBuffer: other.HidesNotes = True
        other.Take was
        clip = ""
        For k = 1 To Any1(6): OneEdit other, clip: Next
        b.TakeAgain other.Whole()
        Check "the text of the file", b.Whole(), other.Whole()
        Check "is saved", b.Dirty, False
        Check "its numbers", AllDifferent(b), ""
        If other.Whole() <> was Then b.Undo l, c: Check "Undo brings the old text back", b.Whole(), was: Check "which is not saved", b.Dirty, True
    Next
    Check "lines found by their text (" & lost & " of " & seen & " not)", seen > 1000 And lost * 100 < seen, True
End Sub

Private Function PlainNumbers(ByVal b As TextBuffer) As String
    Dim k As Long
    For k = 0 To b.Count - 1: PlainNumbers = PlainNumbers & b.LineId(k) & " ": Next
End Function

Private Sub TestSpeed()
    Dim b As TextBuffer, k As Long, t As Double, s As String, l As Long, c As Long, w() As String
    Set b = New TextBuffer
    For k = 1 To 20000: s = s & "    Value" & k & " = " & k & vbCrLf: Next
    b.Take s
    t = Timer: b.Keep: Took "Keep, 20,000 lines", t
    t = Timer
    For k = 1 To 200: b.Change 10 + k, 0, 10 + k, 0, "a", , , True: l = b.LineShown(19000): Next
    Took "200 letters and LineShown after each", t
    b.Change 50, 0, 60, 0, ""
    Check "LineShown", b.LineShown(19000), 18989
    t = Timer: s = b.Moves(): Took "Moves", t
    t = Timer: l = b.IsOther: Took "IsOther", t
    t = Timer: b.PutKeptBack: Took "PutKeptBack", t
    w = Split(b.Whole(), vbCrLf)
    For k = 5 To 19000 Step 100: w(k) = "changed" & k: w(k + 20) = w(k + 20) & vbCrLf & "more": Next
    t = Timer: b.TakeAgain Join(w, vbCrLf): Took "TakeAgain with 380 differences", t
    Check "TakeAgain", b.Whole(), Join(w, vbCrLf)
End Sub

Private Sub Took(ByVal What As String, ByVal Since As Double)
    Console.WriteLine What & ": " & Format$((Timer - Since) * 1000, "0") & " ms"
End Sub
