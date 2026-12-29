VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Assist"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The help while writing: the list after a dot, the parameters of a call, the ends of procedures, and the two fields over the text.
Option Explicit

Private Const GENERAL As String = "(General)"
Private Const DECLARATIONS As String = "(Declarations)"

Public Model As CodeModel
Private mTipIsCall As Boolean            ' the tip shows the parameters

Private Sub Class_Initialize()
    Set Model = New CodeModel
End Sub

Private Sub Stand(ByVal Box As CodeBox, ByVal Doc As ModuleDoc)
    Model.Stand Doc, Box.CaretL
End Sub

' ---------------------------------------------------------------- after a letter

Public Sub Typed(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal Letter As String)
    Dim w As String, t As String
    Select Case Letter
    Case vbCr
        EndProc Box
    Case ".", "!"
        If OptMembers Then ShowMembers Box, Doc, False
    Case " "
        If OptMembers Then
            t = Left$(Box.Buffer.Item(Box.CaretL), Box.CaretC - 1)
            w = LCase$(Right$(" " & LTrim$(t), 4))
            If w = " new" Then ShowTypes Box, Doc, True: Exit Sub
            If Right$(w, 3) = " as" Then If Not InText(t) Then ShowTypes Box, Doc, False: Exit Sub
        End If
        ShowCall Box, Doc, False
    Case "(", ",", ")", vbBack
        ShowCall Box, Doc, False
    End Select
End Sub

' The text ends inside a comment or a string.
Private Function InText(ByVal Text As String) As Boolean
    Dim p() As Piece, n As Long, s As String
    n = Pieces(Text, p)
    If n = 0 Then Exit Function
    If p(n - 1).Kind = PC_COMMENT Then InText = True: Exit Function
    If p(n - 1).Kind = PC_STRING Then
        s = Mid$(Text, p(n - 1).At)
        InText = Len(s) = 1 Or Right$(s, 1) <> """"
    End If
End Function

Private Sub ShowTypes(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal OnlyClasses As Boolean)
    Dim a() As String, k() As Long, n As Long
    Stand Box, Doc
    n = Model.TypeNames(OnlyClasses, a, k)
    Box.ShowList 1, a, k, n, -1, Box.CaretC
End Sub

' The list for the word at the cursor: what can follow a dot before it, else every name. Whole: a word that only one name can end is ended at once.
Public Sub ShowMembers(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal Whole As Boolean)
    Dim t As String, c As Long, p() As Piece, n As Long, chain As String, a() As String, k() As Long, i As Long, w As String, found As Long, hits As Long
    t = Left$(Box.Buffer.Item(Box.CaretL), Box.CaretC)
    If InText(t) Then Exit Sub
    c = Len(t)
    Do While c > 0
        If Not IsNameChar(AscW(Mid$(t, c, 1))) Then Exit Do
        c = c - 1
    Loop
    w = LCase$(Mid$(t, c + 1))
    t = Left$(t, c)
    Stand Box, Doc
    If Right$(t, 1) = "." Or Right$(t, 1) = "!" Then
        n = Pieces(t, p)
        If n = 0 Then Exit Sub
        If p(n - 1).Kind <> PC_SIGN Then Exit Sub
        chain = "."
        If n > 1 Then
            If p(n - 2).At + p(n - 2).Size = p(n - 1).At Then
                If p(n - 2).Kind <> PC_SIGN Or Mid$(t, p(n - 2).At, 1) = ")" Then chain = ChainTo(t, p, n - 2)
            End If
        End If
        n = Model.MembersOf(chain, a, k)
    Else
        n = Model.AllNames(a, k)
    End If
    If Whole And w <> "" Then
        For i = 0 To n - 1
            If LCase$(Left$(a(i), Len(w))) = w Then found = i: hits = hits + 1
        Next
        If hits = 1 Then
            Box.SelectRange Box.CaretL, c, Box.CaretL, c + Len(w)
            Box.SelText = a(found)
            Exit Sub
        End If
    End If
    If n > 0 Then Box.ShowList 1, a, k, n, -1, c
End Sub

' The parameters of the call that the cursor is in. Asked: the user wants them, whatever the options say.
Public Sub ShowCall(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal Asked As Boolean)
    Dim t As String, l As Long, who As String, which As Long, s As String, a As Long, n As Long, c As Long
    If Not OptParams And Not Asked Then Exit Sub
    l = Box.CaretL
    t = Left$(Box.Buffer.Item(l), Box.CaretC)
    c = Len(t)
    Do While l > 0
        If Not GoesOn(Box.Buffer.Item(l - 1)) Then Exit Do
        l = l - 1
        t = Left$(Box.Buffer.Item(l), Len(Box.Buffer.Item(l)) - 1) & t
    Loop
    If Not InText(t) Then who = CallAt(t, which)
    If who <> "" Then
        Stand Box, Doc
        s = Model.CallShown(who, which, a, n)
    End If
    If s <> "" Then
        l = InStrRev(Left$(Box.Buffer.Item(Box.CaretL), c), who)
        Box.ShowTip s, Box.CaretL, IIf(l > 0, l - 1, 0), True, a, n
        mTipIsCall = True
    ElseIf mTipIsCall Then
        Box.HideTip
        mTipIsCall = False
    End If
End Sub

' Enter behind the first line of a procedure: its last line follows.
Private Sub EndProc(ByVal Box As CodeBox)
    Dim b As TextBuffer, l As Long, k As Long, kind As String, c As Long
    Set b = Box.Buffer
    l = Box.CaretL
    c = Box.CaretC
    If l = 0 Then Exit Sub
    kind = ProcStart(b.Item(l - 1))
    If kind = "" Or Trim$(b.Item(l)) <> "" Then Exit Sub
    If Left$(StartWords(b.Item(l - 1), 1), 7) = "declare" Then Exit Sub
    If EndsProc(b.Item(l - 1)) Then Exit Sub          ' (all of it stands on one line)
    For k = l To b.Count - 1
        If IsProcEnd(b.Item(k)) Then Exit Sub
        If ProcStart(b.Item(k)) <> "" Then Exit For
    Next
    If Left$(kind, 8) = "property" Then kind = "property"
    b.Change l, Len(b.Item(l)), l, Len(b.Item(l)), vbCrLf & "End " & UCase$(Left$(kind, 1)) & Mid$(kind, 2)
    Box.GoToLine l, c
End Sub

' ---------------------------------------------------------------- the names in the text

' ---------------------------------------------------------------- the two fields

' The object that a procedure's name belongs to, and the event; "" for a procedure of the user.
Private Function ObjectOf(ByVal ProcName As String, ByRef EventName As String) As String
    Dim a() As String, k() As Long, n As Long, i As Long, o As String
    If InStr(ProcName, "_") = 0 Then Exit Function
    n = Model.ObjectNames(a, k)
    For i = -1 To n - 1
        If i < 0 Then o = Model.SelfName Else o = a(i)
        If o <> "" And LCase$(Left$(ProcName, Len(o) + 1)) = LCase$(o) & "_" Then
            EventName = EventOf(o, Mid$(ProcName, Len(o) + 2))
            If EventName <> "" Then ObjectOf = o: Exit Function
        End If
    Next
End Function

Private Function EventOf(ByVal ObjectName As String, ByVal Name As String) As String
    Dim a() As String, k() As Long, n As Long, i As Long
    n = Model.EventNames(ObjectName, a, k)
    For i = 0 To n - 1
        If LCase$(a(i)) = LCase$(Name) Then EventOf = a(i): Exit Function
    Next
End Function

Private Function ProcShown(ByVal Kind As String, ByVal Name As String) As String
    ProcShown = Name
    If Left$(Kind, 8) = "property" Then ProcShown = Name & " [Property" & UCase$(Mid$(Kind, 10, 1)) & Mid$(Kind, 11) & "]"
End Function

Public Sub ShowHeads(ByVal Box As CodeBox, ByVal Doc As ModuleDoc)
    Dim top As Long, kind As String, nm As String, o As String, e As String
    top = Model.ProcTop(Box.Buffer, Box.CaretL)
    If top < 0 Then Box.SetHeads GENERAL, DECLARATIONS: Exit Sub
    kind = ProcStart(Box.Buffer.Item(top), nm)
    Stand Box, Doc
    o = ObjectOf(nm, e)
    If o <> "" Then Box.SetHeads o, e Else Box.SetHeads GENERAL, ProcShown(kind, nm)
End Sub

' Opens the list under a field: 1 the objects, 2 the procedures of the object that is shown.
Public Sub ListHead(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal Which As Long)
    Dim a() As String, k() As Long, n As Long, i As Long, o As String, e As String, chosen As Long, nm As String, kind As String, items() As String, kinds() As Long, m As Long, j As Long
    Stand Box, Doc
    ReDim items(0 To 15): ReDim kinds(0 To 15)
    If Which = 1 Then
        items(0) = GENERAL: m = 1
        If Model.SelfName <> "" Then items(1) = Model.SelfName: m = 2
        n = Model.ObjectNames(a, k)
        ReDim Preserve items(0 To n + 2): ReDim Preserve kinds(0 To n + 2)
        For i = 0 To n - 1
            items(m) = a(i): m = m + 1
        Next
    ElseIf Box.Heads(0) = GENERAL Then
        items(0) = DECLARATIONS: m = 1
        For i = 0 To Box.Buffer.Count - 1
            nm = ""
            kind = ProcStart(Box.Buffer.Item(i), nm)
            If kind <> "" Then
                If ObjectOf(nm, e) = "" Then
                    If m > UBound(items) Then ReDim Preserve items(0 To 2 * m): ReDim Preserve kinds(0 To 2 * m)
                    nm = ProcShown(kind, nm)
                    ' (in the order of the alphabet, as VB6)
                    j = m
                    Do While j > 1
                        If LCase$(items(j - 1)) <= LCase$(nm) Then Exit Do
                        items(j) = items(j - 1)
                        j = j - 1
                    Loop
                    items(j) = nm
                    m = m + 1
                End If
            End If
        Next
    Else
        m = Model.EventNames(Box.Heads(0), items, kinds)
        For i = 0 To m - 1
            kinds(i) = IIf(FindProc(Box.Buffer, Box.Heads(0) & "_" & items(i)) >= 0, 1, 0)
        Next
    End If
    For i = 0 To m - 1
        If items(i) = Box.Heads(Which - 1) Then chosen = i
    Next
    Box.ShowList Which + 1, items, kinds, m, chosen
End Sub

' The first line of the procedure with this name (as ProcShown writes it), or -1.
Public Function FindProc(ByVal Buffer As TextBuffer, ByVal Name As String) As Long
    Dim i As Long, kind As String, nm As String
    For i = 0 To Buffer.Count - 1
        nm = ""
        kind = ProcStart(Buffer.Item(i), nm)
        If kind <> "" Then If LCase$(ProcShown(kind, nm)) = LCase$(Name) Then FindProc = i: Exit Function
    Next
    FindProc = -1
End Function

' A choice in one of the two lists. The line to go to; a new procedure is written if there is none yet.
Public Sub TakeHead(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal Which As Long, ByVal Text As String)
    Dim o As String, a() As String, k() As Long, n As Long, i As Long, e As String, l As Long
    Stand Box, Doc
    If Which = 1 Then
        If Text = GENERAL Then Box.GoToLine 0, 0: Exit Sub
        o = Text
        n = Model.EventNames(o, a, k)
        If n = 0 Then Box.SetHeads o, "": Exit Sub
        For i = 0 To n - 1
            l = FindProc(Box.Buffer, o & "_" & a(i))
            If l >= 0 Then Box.GoToLine l, 0: Exit Sub
        Next
        e = a(0)
        For i = n - 1 To 0 Step -1
            Select Case a(i)
            Case "Load", "Initialize", "Timer", "Change": e = a(i)
            End Select
        Next
        If o <> Model.SelfName Then If EventOf(o, "Click") <> "" And EventOf(o, "Change") = "" Then e = "Click"
    Else
        If Text = DECLARATIONS Then Box.GoToLine 0, 0: Exit Sub
        If Box.Heads(0) = GENERAL Then
            l = FindProc(Box.Buffer, Text)
            If l >= 0 Then Box.GoToLine l, 0
            Exit Sub
        End If
        o = Box.Heads(0): e = Text
        l = FindProc(Box.Buffer, o & "_" & e)
        If l >= 0 Then Box.GoToLine l, 0: Exit Sub
    End If
    WriteProc Box, Model.EventHeader(o, e), "End Sub"
End Sub

' The procedure of an event of the control Name; Class: what it is, for one that is newer than the last check.
Public Sub WriteEvent(ByVal Box As CodeBox, ByVal Doc As ModuleDoc, ByVal Name As String, ByVal EventName As String, ByVal Class As String, ByVal IsGroup As Boolean)
    Stand Box, Doc
    WriteProc Box, Model.EventHeader(Name, EventName, Class, IsGroup), "End Sub"
End Sub

' Writes a new procedure at the end and goes into it.
Public Sub WriteProc(ByVal Box As CodeBox, ByVal First As String, ByVal Last As String)
    Dim n As Long, t As String
    n = Box.Buffer.Count - 1
    If Trim$(Box.Buffer.Item(n)) <> "" Then t = vbCrLf & vbCrLf Else If n > 0 Then If Trim$(Box.Buffer.Item(n - 1)) <> "" Then t = vbCrLf
    Box.SelectRange n, Len(Box.Buffer.Item(n)), n, Len(Box.Buffer.Item(n))
    Box.SelText = t & First & vbCrLf & vbCrLf & Last & vbCrLf
    n = Box.CaretL
    Box.GoToLine n - 2, 0
End Sub
