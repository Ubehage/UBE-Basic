Attribute VB_Name = "ChangeCheck"
' While a program is stopped: whether a line that was changed needs a restart, told when the cursor leaves it, as VB6 does (ide/DESIGN.md "Changing code in
' break mode"). Only what is certain from the text is told here; the rest is found by the compiler, when the program goes on.
Option Explicit

' Why the lines First to Last of the module need a restart, or "". Kind: the module's (ModuleDoc.Kind). Running: "|name|name|" in small letters, the
' procedures of this module that are on a call stack.
Public Function ChangeProblem(ByVal Buffer As TextBuffer, ByVal Kind As String, ByVal First As Long, ByVal Last As Long, ByVal Running As String) As String
    Dim k As Long, top As Long, name As String, text As String, nowRows() As String, kept As String, j As Long, w() As String, was As String
    If Buffer.KeptCount = 0 Then Exit Function
    k = First
    Do While k > 0
        If Not GoesOn(Buffer.Item(k - 1)) Then Exit Do
        k = k - 1
    Loop
    Do While k <= Last And k < Buffer.Count And ChangeProblem = ""
        text = Joined(Buffer, k, False, j)
        top = TopOf(Buffer, k)
        kept = "": name = ""
        If top >= 0 Then
            ProcStart Joined(Buffer, top, False, 0), name
            If InStr(Running, "|" & LCase$(name) & "|") > 0 Then
                kept = KeptOfProc(Buffer, ProcStart(Buffer.Item(top)), name)
                ' (a procedure that is new, or has another name now, is no matter of the one that runs)
                If kept <> "" Then
                    If k = top Then
                        If IsOtherHeader(Declared(text, True, HasDefs(Buffer)), Split(kept, vbCr)(0)) Then ChangeProblem = "the declaration of " & name & " has changed, and it is running"
                    Else
                        ChangeProblem = Differs(Declared(text, False, HasDefs(Buffer)), Replace(kept, vbCr, vbLf), "")
                    End If
                End If
            End If
        Else
            name = TypeAround(Buffer, k)
            If name <> "" Then
                was = TypeText(Buffer, name, True)
                If was <> "" And was <> TypeText(Buffer, name, False) Then ChangeProblem = "the Type " & name & " has changed"
            Else
                ChangeProblem = Differs(Declared(text, False, HasDefs(Buffer)), KeptOfModule(Buffer), IIf(" " & StartWords(text, 2) & " " Like "* withevents *", "a WithEvents variable is new, and there may be objects without it: ", ""))
            End If
        End If
        k = j + 1
    Loop
End Function

' Another number of parameters, or one with another type. (Their names, ByVal and the rest are the compiler's matter.)
Private Function IsOtherHeader(ByVal NowRows As String, ByVal Kept As String) As Boolean
    Dim a() As String, b() As String, k As Long, s As String, t As String
    a = Split(NowRows, vbLf): b = Split(Kept, vbLf)
    If UBound(a) <> UBound(b) Then IsOtherHeader = True: Exit Function
    For k = 0 To UBound(a)
        s = Mid$(a(k), InStr(a(k), ":") + 1): t = Mid$(b(k), InStr(b(k), ":") + 1)
        If s <> t And Left$(s, 1) <> "?" And Left$(t, 1) <> "?" Then IsOtherHeader = True: Exit Function
    Next
End Function

' A line with those that it goes on in, on one line; Past: the last of them. Kept: of the text that the program has.
Private Function Joined(ByVal Buffer As TextBuffer, ByVal L As Long, ByVal Kept As Boolean, ByRef Past As Long) As String
    Dim n As Long
    n = IIf(Kept, Buffer.KeptCount, Buffer.Count)
    If Kept Then Joined = Buffer.KeptItem(L) Else Joined = Buffer.Item(L)
    Past = L
    Do While GoesOn(Joined) And Past < n - 1
        Past = Past + 1
        Joined = RTrim$(Joined)
        Joined = Left$(Joined, Len(Joined) - 1)
        If Kept Then Joined = Joined & Trim$(Buffer.KeptItem(Past)) Else Joined = Joined & Trim$(Buffer.Item(Past))
    Loop
End Function

Private Function TopOf(ByVal Buffer As TextBuffer, ByVal L As Long) As Long
    Dim k As Long
    For k = L To 0 Step -1
        If k < L Then If IsProcEnd(Buffer.Item(k)) Then Exit For
        If ProcStart(Buffer.Item(k)) <> "" Then TopOf = k: Exit Function
    Next
    TopOf = -1
End Function

' DefInt and its like give names a type that is not beside them.
Private Function HasDefs(ByVal Buffer As TextBuffer) As Boolean
    Dim k As Long, s As String
    For k = 0 To Buffer.Count - 1
        s = LCase$(LTrim$(Buffer.Item(k)))
        If Left$(s, 3) = "def" Then If StartWords(s, 1) Like "def[a-z][a-z]*" Then HasDefs = True: Exit Function
        If s <> "" Then If ProcStart(s) <> "" Then Exit Function
    Next
End Function

' The variables that the line declares: a row for each, name:type. With IsHeader the parameters, and the result as the name "".
Public Function Declared(ByVal Text As String, ByVal IsHeader As Boolean, ByVal DefsThere As Boolean) As String
    Dim p() As Piece, n As Long, k As Long, low As String, depth As Long, name As String, ty As String, isArr As Boolean, nowType As Boolean, isDone As Boolean, s As String, isInside As Boolean, given As String
    n = Pieces(Text, p)
    If n = 0 Then Exit Function
    If IsHeader Then
        ' behind the procedure's name; the type of the result may be a sign at its end
        If ProcStart(Text) Like "*[tn]" Then given = IIf(DefsThere, "?", "variant")
        Do While k < n
            If p(k).Kind = PC_NAME Then
                If SignType(Mid$(Text, p(k).At, p(k).Size)) <> "" Then given = SignType(Mid$(Text, p(k).At, p(k).Size))
                k = k + 1
                Exit Do
            End If
            k = k + 1
        Loop
    Else
        low = LCase$(Mid$(Text, p(0).At, p(0).Size))
        If InStr(" dim static private public global ", " " & low & " ") = 0 Or low = "" Then Exit Function
        If InStr(" const declare type enum event ", " " & StartWords(Text, 1) & " ") > 0 And StartWords(Text, 1) <> "" Then Exit Function
        If ProcStart(Text) <> "" Then Exit Function
    End If
    For k = k To n
        If k < n Then s = Mid$(Text, p(k).At, p(k).Size) Else s = ","
        low = LCase$(s)
        If k < n Then If p(k).Kind = PC_COMMENT Or s = ":" And depth = 0 Then s = ",": low = s: isDone = True
        If s = "(" Then
            depth = depth + 1
            If IsHeader And depth = 1 And name = "" And Not nowType Then isInside = True Else If name <> "" And Not nowType Then isArr = True
        ElseIf s = ")" And depth > 0 Then
            depth = depth - 1
        End If
        If s = "," And depth = IIf(isInside, 1, 0) Or s = ")" And isInside And depth = 0 Then
            If name <> "" Or ty <> "" Then
                If SignType(name) <> "" Then
                    ty = SignType(name): name = Left$(name, Len(name) - 1)
                ElseIf ty = "" Then
                    ty = IIf(DefsThere, "?", "variant")
                End If
                Declared = Declared & name & ":" & Mid$(ty, InStrRev(ty, ".") + 1) & IIf(isArr, "()", "") & vbLf
            End If
            name = "": ty = "": isArr = False: nowType = False
            If s = ")" Then isInside = False
            If isDone Then Exit For
        ElseIf low = "as" And depth = IIf(isInside, 1, 0) Then
            nowType = True
        ElseIf s = "=" Then
            nowType = False
        ElseIf nowType And s <> "(" And s <> ")" Then
            If low <> "new" Then ty = ty & low
        ElseIf name = "" And depth = IIf(isInside, 1, 0) And k < n Then
            If p(k).Kind = PC_NAME Then name = s
        End If
    Next
    If given <> "" And Right$(vbLf & Declared, 1) = vbLf Then If InStr(vbLf & Declared, vbLf & ":") = 0 Then Declared = Declared & ":" & given & vbLf
End Function

' The type that the sign at the end of a name says, "" without one.
Private Function SignType(ByVal Name As String) As String
    Dim p As Long
    If Len(Name) > 1 Then p = InStr("%&!#@$^", Right$(Name, 1))
    If p > 0 Then SignType = Split("integer long single double currency string longlong", " ")(p - 1)
End Function

' What the procedure had when the program took the text: its header's variables, vbCr, those of its Dim and Static lines. "": it was not there.
Private Function KeptOfProc(ByVal Buffer As TextBuffer, ByVal Kind As String, ByVal Name As String) As String
    Dim k As Long, nm As String, t As String, past As Long
    For k = 0 To Buffer.KeptCount - 1
        If ProcStart(Buffer.KeptItem(k), nm) = Kind Then
            If LCase$(nm) = LCase$(Name) Then
                KeptOfProc = Declared(Joined(Buffer, k, True, past), True, HasDefs(Buffer)) & vbCr
                For k = past + 1 To Buffer.KeptCount - 1
                    t = Buffer.KeptItem(k)
                    If IsProcEnd(t) Then Exit Function
                    KeptOfProc = KeptOfProc & Declared(Joined(Buffer, k, True, past), False, HasDefs(Buffer))
                Next
                Exit Function
            End If
        End If
    Next
End Function

Private Function KeptOfModule(ByVal Buffer As TextBuffer) As String
    Dim k As Long, past As Long, t As String, w As String, isIn As Boolean
    For k = 0 To Buffer.KeptCount - 1
        t = Buffer.KeptItem(k)
        If t <> "" Then
            If ProcStart(t) <> "" Then Exit Function
            KeptOfModule = KeptOfModule & Declared(Joined(Buffer, k, True, past), False, HasDefs(Buffer))
            k = past
        End If
    Next
End Function

' The first variable of NowRows that Kept has with another type. NewOne: what is said of one that Kept does not have, "": it may be new.
Private Function Differs(ByVal NowRows As String, ByVal Kept As String, ByVal NewOne As String) As String
    Dim rows() As String, k As Long, p As Long, q As Long, name As String, a As String, b As String
    rows = Split(NowRows, vbLf)
    Kept = vbLf & LCase$(Kept)
    For k = 0 To UBound(rows)
        p = InStr(rows(k), ":")
        If p > 1 Then
            name = Left$(rows(k), p)
            q = InStr(Kept, vbLf & LCase$(name))
            If q = 0 Then
                If NewOne <> "" Then Differs = NewOne & Left$(name, p - 1): Exit Function
            Else
                a = Mid$(rows(k), p + 1)
                b = Mid$(Kept, q + 1 + p)
                b = Left$(b, InStr(b, vbLf) - 1)
                If a <> b And Left$(a, 1) <> "?" And Left$(b, 1) <> "?" And Not (IsOpen(a) And Left$(b, 7) = "string*") And Not (IsOpen(b) And Left$(a, 7) = "string*") Then
                    Differs = "the declaration of " & Left$(name, p - 1) & " has changed"
                    Exit Function
                End If
            End If
        End If
    Next
End Function

' String * n, with a constant for n: how long it is does not show in the text.
Private Function IsOpen(ByVal TypeText As String) As Boolean
    If Left$(TypeText, 7) = "string*" Then IsOpen = Not (Mid$(TypeText, 8) Like "#*")
End Function

' The Type whose block line L is in, "": in none.
Private Function TypeAround(ByVal Buffer As TextBuffer, ByVal L As Long) As String
    Dim k As Long, w As String
    For k = L To 0 Step -1
        w = StartWords(Buffer.Item(k), 3)
        If w Like "end type*" Then If k < L Then Exit Function
        TypeAround = TypeNameIn(w, Buffer.Item(k))
        If TypeAround <> "" Then Exit Function
        If w <> "" Then If ProcStart(Buffer.Item(k)) <> "" Or w Like "end *" And Not w Like "end type*" Then Exit Function
    Next
End Function

Private Function TypeNameIn(ByVal Words As String, ByVal Text As String) As String
    Dim p() As Piece, n As Long, k As Long
    If Not (Words & " " Like "type *" Or Words & " " Like "public type *" Or Words & " " Like "private type *") Then Exit Function
    n = Pieces(Text, p)
    For k = 0 To n - 1
        If p(k).Kind = PC_NAME Then TypeNameIn = Mid$(Text, p(k).At, p(k).Size): Exit Function
    Next
End Function

' The words of the block of a Type, without remarks; "": there is none.
Private Function TypeText(ByVal Buffer As TextBuffer, ByVal Name As String, ByVal Kept As Boolean) As String
    Dim k As Long, j As Long, n As Long, t As String, isIn As Boolean, p() As Piece, m As Long
    For k = 0 To IIf(Kept, Buffer.KeptCount, Buffer.Count) - 1
        If Kept Then t = Buffer.KeptItem(k) Else t = Buffer.Item(k)
        If isIn Then
            If StartWords(t, 2) = "end type" Then Exit Function
        Else
            isIn = LCase$(TypeNameIn(StartWords(t, 3), t)) = LCase$(Name)
            If isIn Then TypeText = "type": t = ""
        End If
        If isIn And t <> "" Then
            m = Pieces(t, p)
            For j = 0 To m - 1
                If p(j).Kind <> PC_COMMENT Then TypeText = TypeText & " " & LCase$(Mid$(t, p(j).At, p(j).Size))
            Next
            If m > 0 Then TypeText = TypeText & ";"
        End If
    Next
End Function
