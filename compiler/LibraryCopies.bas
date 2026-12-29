Attribute VB_Name = "LibraryCopies"
' The project's copies of procedures of the library (LibraryCopy=; compiler/DESIGN.md "Library copies"): what of a copy file is the
' library's own and what is changed, the text that is compiled for the library's module, and what the IDE needs to make such a file.
Option Explicit

Public Const COPY_SAME As Long = 0       ' the library's own: the text there now counts
Public Const COPY_CHANGED As Long = 1    ' a changed procedure
Public Const COPY_NEW As Long = 2        ' the library's file has nothing of that name
Public Const COPY_GONE As Long = 3       ' it was the library's, which no longer has it
Public Const COPY_REFUSED As Long = 4    ' a declaration that differs from the library's

' Functions whose text in the library is not what runs: the compiler makes them itself.
Private Const MADE_ITSELF As String = " interaction.array interaction.iif strings.len strings.lenb strings.join strings.filter math.abs math.sgn math.sqr math.round " & _
    "conversion.int conversion.fix conversion.str conversion.hex conversion.oct "

' Where the lines of copies are in the text of the library's modules, for messages (Diagnostics): set before the modules are parsed.
Private mPlaces As Long
Private mPlaceFile() As String
Private mPlaceAt() As Long
Private mPlaceCopy() As String

Public Sub ForgetCopyPlaces()
    mPlaces = 0
End Sub

Public Sub AddCopyPlace(ByVal LibraryFile As String, ByVal At As Long, ByVal CopyFile As String)
    ReDim Preserve mPlaceFile(0 To mPlaces): ReDim Preserve mPlaceAt(0 To mPlaces): ReDim Preserve mPlaceCopy(0 To mPlaces)
    mPlaceFile(mPlaces) = LibraryFile: mPlaceAt(mPlaces) = At: mPlaceCopy(mPlaces) = CopyFile
    mPlaces = mPlaces + 1
End Sub

' A line of the library's file FileName that stands for one of a copy becomes that one.
Public Sub FindCopyPlace(ByRef FileName As String, ByRef LineNo As Long)
    Dim k As Long
    For k = 0 To mPlaces - 1
        If LineNo >= mPlaceAt(k) Then
            If mPlaceFile(k) = FileName Then LineNo = LineNo - mPlaceAt(k) + 1: FileName = mPlaceCopy(k): Exit Sub
        End If
    Next
End Sub

' Why the procedure Name of the library's module Module cannot be changed in a project, or "".
Public Function CopyRefusal(ByVal Module As String, ByVal Name As String) As String
    If InStr(MADE_ITSELF, " " & LCase$(Module) & "." & LCase$(Name) & " ") > 0 Then
        CopyRefusal = Name & " is made by the compiler itself, so a copy of it would never run; a Function " & Name & " in a module of the program is used instead of it"
    ElseIf LCase$(Name) = "class_initialize" Or LCase$(Name) = "class_terminate" Then
        CopyRefusal = Name & " belongs to every object of the class, the library's own too, so it cannot be changed for the project alone; Library= names another library"
    End If
End Function

' What part I of the copy C is (COPY_...). J: the library's part, or -1. Newer: the library's has been changed since the copy was made.
Public Function CopyState(ByVal Lib As SourceParts, ByVal C As SourceParts, ByVal I As Long, ByRef J As Long, ByRef Newer As Boolean) As Long
    Dim k As Long, own As String, was As String, nm() As String
    J = -1: Newer = False
    If C.Kind(I) = "other" Then
        CopyState = COPY_REFUSED
        If C.Says(I) = "option explicit" Then CopyState = COPY_SAME
        For k = 0 To Lib.Count - 1
            If Lib.Kind(k) = "other" Then If Lib.Says(k) = C.Says(I) Then CopyState = COPY_SAME: J = k
        Next
        Exit Function
    End If
    J = Lib.Find(C.Name(I), C.Kind(I))
    was = C.CopyOf(I)
    If J < 0 Then
        CopyState = COPY_NEW
        If was <> "" Then CopyState = COPY_GONE: Exit Function
        nm = Split(C.Names(I), "|")
        For k = 1 To UBound(nm) - 1
            If Lib.FindAny(nm(k)) >= 0 Then J = Lib.FindAny(nm(k)): CopyState = COPY_REFUSED
        Next
        Exit Function
    End If
    If C.Says(I) = Lib.Says(J) Then Exit Function
    If was <> "" Then
        own = C.Fingerprint(I)
        If own = was Then Newer = True: Exit Function
        Newer = (Lib.Fingerprint(J) <> was)
    End If
    If C.IsProc(I) Then CopyState = COPY_CHANGED Else CopyState = COPY_REFUSED
End Function

' The text of a module of the library with the project's copies after it (from line At): of the copy only what is changed or new; its other lines stay
' as empty ones. NewNames: "|a|b|", the names that only the copy has. "" when the copy has nothing changed.
Public Function WithCopies(ByVal LibText As String, ByVal CopyText As String, ByVal CopyPath As String, ByVal Module As String, ByVal Diag As Diagnostics, _
    ByRef At As Long, ByRef NewNames As String) As String
    Dim l As SourceParts, c As SourceParts, i As Long, j As Long, k As Long, state As Long, newer As Boolean, found As Boolean, w As String
    Dim out() As String, states() As Long, nm() As String
    Set l = New SourceParts: l.Read LibText
    Set c = New SourceParts: c.Read CopyText
    NewNames = "|"
    ReDim out(0 To c.LineCount - 1)
    ReDim states(0 To c.Count)
    For i = 0 To c.Count - 1
        state = CopyState(l, c, i, j, newer)
        states(i) = state
        k = c.StartLine(i) + 1
        Select Case state
        Case COPY_CHANGED
            found = True
            w = CopyRefusal(Module, Spelled(c, i))
            If w <> "" Then
                Diag.Add CopyPath, k, w
            ElseIf c.Heading(i) <> l.Heading(j) Then
                Diag.Add CopyPath, k, "the copy of " & Spelled(c, i) & " must keep the library's first line: " & HeadingText(l, j)
            ElseIf newer Then
                Diag.Warn CopyPath, k, Spelled(c, i) & " of the library has changed since this copy was made; the program uses the copy"
            End If
        Case COPY_NEW
            found = True
            NewNames = NewNames & Mid$(c.Names(i), 2)
            If c.Kind(i) = "event" Then Diag.Add CopyPath, k, "an Event cannot be added to a class of the library by a copy"
        Case COPY_GONE
            Diag.Add CopyPath, k, "this library no longer has " & Spelled(c, i) & ", which the copy was made with"
        Case COPY_REFUSED
            If c.Kind(i) = "other" Then
                Diag.Add CopyPath, k, Trim$(c.Line(c.StartLine(i))) & " does not count here: the copies are compiled as a part of the library's module, which does not have it"
            Else
                Diag.Add CopyPath, k, "the library's " & Spelled(l, j) & " cannot be another one in a copy, where only procedures can be changed; use another name here"
            End If
        End Select
    Next
    ' a new name that is also a parameter of a changed procedure: a caller could not name the argument any more
    For i = 0 To c.Count - 1
        If states(i) = COPY_CHANGED Then
            nm = Split(NewNames, "|")
            w = Mid$(c.Heading(i), InStr(c.Heading(i) & "(", "(") + 1)
            For k = 1 To UBound(nm) - 1
                If HasName(w, nm(k)) Then Diag.Add CopyPath, c.StartLine(i) + 1, Spelled(c, c.FindAny(nm(k))) & " is a parameter of " & Spelled(c, i) & ", so nothing new in the copies can have that name"
            Next
        End If
    Next
    If Not found Then Exit Function
    ' (conditions outside the parts stay, for what is new in them)
    For i = 0 To c.LineCount - 1
        If Left$(LTrim$(c.Line(i)), 1) = "#" Then out(i) = c.Line(i)
    Next
    For i = 0 To c.Count - 1
        For k = c.StartLine(i) To c.LastLine(i)
            out(k) = ""
            If states(i) = COPY_CHANGED Or states(i) = COPY_NEW Then If Not IsCopyMark(c.Line(k)) Then out(k) = c.Line(k)
        Next
    Next
    If Right$(LibText, 1) <> vbLf Then LibText = LibText & vbCrLf
    At = Len(LibText) - Len(Replace(LibText, vbLf, "")) + 1
    WithCopies = LibText & Join(out, vbCrLf) & vbCrLf
End Function

Private Function IsCopyMark(ByVal Line As String) As Boolean
    Line = LCase$(Replace(Replace(Line, " ", ""), vbTab, ""))
    If Left$(Line, 9) = "attribute" Then IsCopyMark = InStr(Line, ".ube_copyof=") > 0
End Function

Private Function HasName(ByVal Text As String, ByVal Name As String) As Boolean
    Dim k As Long
    k = InStr(Text, Name)
    Do While k > 0 And Not HasName
        HasName = Not (Mid$(" " & Text, k, 1) Like "[a-z0-9_]") And Not (Mid$(Text & " ", k + Len(Name), 1) Like "[a-z0-9_]")
        k = InStr(k + 1, Text, Name)
    Loop
End Function

' The name of part I as it is written.
Private Function Spelled(ByVal P As SourceParts, ByVal I As Long) As String
    Dim t As String, k As Long, n As Long
    Spelled = P.Name(I)
    For n = P.StartLine(I) To P.HeadingEnd(I)
        t = P.Line(n)
        k = InStr(1, t, Spelled, vbTextCompare)
        Do While k > 0
            If Not (Mid$(" " & t, k, 1) Like "[A-Za-z0-9_]") And Not (Mid$(t & " ", k + Len(Spelled), 1) Like "[A-Za-z0-9_]") Then Spelled = Mid$(t, k, Len(Spelled)): Exit Function
            k = InStr(k + 1, t, Spelled, vbTextCompare)
        Loop
    Next
End Function

Private Function HeadingText(ByVal P As SourceParts, ByVal I As Long) As String
    Dim n As Long, t As String
    For n = P.StartLine(I) To P.HeadingEnd(I)
        t = Trim$(P.Line(n))
        If n < P.HeadingEnd(I) Then t = RTrim$(Left$(t, Len(t) - 1)) & " "
        HeadingText = HeadingText & t
    Next
End Function

' ---------------------------------------------------------------- for the IDE

' What the procedure Name of kind Kind ("sub" for a Sub or Function, "get", "let", "set") of a module file of the library needs of that file, itself
' included: a line "kind name" for each part, in the file's order. "": there is no such procedure.
Public Function CopyNeeds(ByVal LibText As String, ByVal Module As String, ByVal Name As String, ByVal Kind As String) As String
    Dim l As SourceParts, need() As Boolean, i As Long
    Set l = New SourceParts: l.Read LibText
    If Not Needs(l, LCase$(Module), LCase$(Name), Kind, need) Then Exit Function
    For i = 0 To l.Count - 1
        If need(i) Then CopyNeeds = CopyNeeds & l.Kind(i) & " " & Spelled(l, i) & vbLf
    Next
End Function

Private Function Needs(ByVal L As SourceParts, ByVal Module As String, ByVal Name As String, ByVal Kind As String, ByRef Need() As Boolean) As Boolean
    Dim i As Long, k As Long, j As Long, more As Boolean, said() As String, done() As Boolean, nm() As String
    ReDim Need(0 To L.Count): ReDim done(0 To L.Count)
    i = L.Find(Name, Kind)
    If i < 0 Then Exit Function
    Needs = True
    Need(i) = True
    Do
        more = False
        For i = 0 To L.Count - 1
            If Need(i) And Not done(i) Then
                done(i) = True: more = True
                Name = L.Mentions(i, Module)
                For k = 0 To L.Count - 1
                    If Not Need(k) And L.Kind(k) <> "other" Then
                        nm = Split(L.Names(k), "|")
                        For j = 1 To UBound(nm) - 1
                            If InStr(Name, "|" & nm(j) & "|") > 0 Then Need(k) = True
                        Next
                    End If
                Next
            End If
        Next
    Loop While more
End Function

' The text of the project's copy file with the library's procedure Name in it, and what it needs: CopyText is what the file has so far, "" for none. File: how the
' library's file is named in LibraryCopy=. The procedure is as in the library; the IDE then makes the change in it.
Public Function CopyFileText(ByVal LibText As String, ByVal CopyText As String, ByVal File As String, ByVal Module As String, ByVal Name As String, ByVal Kind As String) As String
    Dim l As SourceParts, c As SourceParts, need() As Boolean, i As Long, k As Long, decls As String, procs As String, head As String, at As Long, tail As String
    Set l = New SourceParts: l.Read LibText
    Set c = New SourceParts: c.Read CopyText
    If Not Needs(l, LCase$(Module), LCase$(Name), Kind, need) Then CopyFileText = CopyText: Exit Function
    For i = 0 To l.Count - 1
        If need(i) Then
            If c.Find(l.Name(i), l.Kind(i)) < 0 Then
                If l.IsProc(i) Then procs = procs & vbCrLf & PartText(l, i) Else decls = decls & PartText(l, i)
            End If
        End If
    Next
    If CopyText = "" Then
        For k = 0 To l.HeadEnd - 1
            head = head & l.Line(k) & vbCrLf
        Next
        head = head & "' This project's copy of procedures of the library (" & File & "). What is unchanged here stays the library's own." & vbCrLf
        For i = 0 To l.Count - 1
            If l.Kind(i) = "other" Then head = head & l.Line(l.StartLine(i)) & vbCrLf
        Next
        CopyFileText = head & IIf(decls = "", "", vbCrLf) & decls & procs
        Exit Function
    End If
    at = c.HeadEnd
    For i = 0 To c.Count - 1
        If Not c.IsProc(i) Then at = c.LastLine(i) + 1
    Next
    For k = 0 To c.LineCount - 1
        If k < at Then head = head & c.Line(k) & vbCrLf Else tail = tail & c.Line(k) & IIf(k < c.LineCount - 1, vbCrLf, "")
    Next
    If tail <> "" And Right$(tail, 1) <> vbLf Then tail = tail & vbCrLf
    CopyFileText = head & decls & tail & procs
End Function

' Part I of the library with its comment and its fingerprint.
Private Function PartText(ByVal L As SourceParts, ByVal I As Long) As String
    Dim k As Long, after As Long
    after = L.LastLine(I)
    If L.IsProc(I) Then after = L.HeadingEnd(I)
    For k = L.FirstLine(I) To L.LastLine(I)
        PartText = PartText & L.Line(k) & vbCrLf
        If k = after Then PartText = PartText & MarkLine(L, I, L.Fingerprint(I)) & vbCrLf
    Next
End Function

Private Function MarkLine(ByVal P As SourceParts, ByVal I As Long, ByVal Mark As String) As String
    MarkLine = "Attribute " & Spelled(P, I) & ".UBE_CopyOf = """ & Mark & """"
End Function

' The copy beside the library's file, a line for each part of the copy: state (same, changed, new, gone, refused), kind, name, its lines in the copy (first and
' last, from 1), those in the library's file (0: none), and "newer" when the library's has changed since; a blank between them.
Public Function CompareCopy(ByVal LibText As String, ByVal CopyText As String) As String
    Dim l As SourceParts, c As SourceParts, i As Long, j As Long, state As Long, newer As Boolean, a As Long, b As Long
    Set l = New SourceParts: l.Read LibText
    Set c = New SourceParts: c.Read CopyText
    For i = 0 To c.Count - 1
        state = CopyState(l, c, i, j, newer)
        If c.Kind(i) <> "other" Then
            a = 0: b = 0
            If j >= 0 Then a = l.StartLine(j) + 1: b = l.LastLine(j) + 1
            CompareCopy = CompareCopy & Split("same changed new gone refused", " ")(state) & " " & c.Kind(i) & " " & Spelled(c, i) & " " & (c.StartLine(i) + 1) & " " & (c.LastLine(i) + 1) & _
                " " & a & " " & b & IIf(newer, " newer", "") & vbLf
        End If
    Next
End Function

' The copy's text when its author has seen that the library's procedure Name is another now, and keeps the copy: the build says it no more.
Public Function KeepCopy(ByVal LibText As String, ByVal CopyText As String, ByVal Name As String, ByVal Kind As String) As String
    Dim l As SourceParts, c As SourceParts, i As Long, j As Long, k As Long
    Set l = New SourceParts: l.Read LibText
    Set c = New SourceParts: c.Read CopyText
    KeepCopy = CopyText
    i = c.Find(LCase$(Name), Kind): j = l.Find(LCase$(Name), Kind)
    If i < 0 Or j < 0 Then Exit Function
    KeepCopy = ""
    For k = 0 To c.LineCount - 1
        If k >= c.StartLine(i) And k <= c.LastLine(i) And IsCopyMark(c.Line(k)) Then
            KeepCopy = KeepCopy & MarkLine(c, i, l.Fingerprint(j))
        Else
            KeepCopy = KeepCopy & c.Line(k)
        End If
        If k < c.LineCount - 1 Then KeepCopy = KeepCopy & vbCrLf
    Next
End Function
