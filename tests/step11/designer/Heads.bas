Attribute VB_Name = "Heads"
' Reads every form below a folder, writes it again from the tree, and again from nothing but the values of its lines: both must be the file,
' byte for byte, and so must the file with the pictures (README.md).
Option Explicit

Private mGood As Long, mWrong As Long, mFiles As Long, mOdd As Long

Private Sub Check(ByVal Ok As Boolean, ByVal What As String)
    If Ok Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What
End Sub

Public Sub Main()
    Dim folder As String
    Console.Show
    folder = Command$
    If Left$(folder, 1) = """" Then folder = Mid$(folder, 2, Len(folder) - 2)
    If folder = "" Then folder = "."
    Walk folder
    Console.WriteLine mFiles & " files, " & mOdd & " not written by VB6's rules"
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

Private Sub Walk(ByVal Folder As String)
    Dim f As String, more As String, w() As String, k As Long
    f = Dir$(JoinPath(Folder, "*"), vbDirectory)
    Do While f <> ""
        If f <> "." And f <> ".." Then
            If (GetAttr(JoinPath(Folder, f)) And vbDirectory) <> 0 Then
                If LCase$(f) <> "temp" And LCase$(f) <> ".git" Then more = more & f & vbLf
            ElseIf InStr("|frm|ctl|pag|dob|", "|" & LCase$(Extension(f)) & "|") > 0 Then
                One JoinPath(Folder, f), Folder
            End If
        End If
        f = Dir$()
    Loop
    w = Split(more, vbLf)
    For k = 0 To UBound(w) - 1
        Walk JoinPath(Folder, w(k))
    Next
End Sub

Private Sub One(ByVal Path As String, ByVal Folder As String)
    Dim text As String, enc As Long, head As String, n As Long, lines As Long, tree As FormTree, why As String, again As String, bin As FormBin
    Dim b() As Byte, size As Long, was() As Byte, wasSize As Long, k As Long, f As String, at As Long, name As String, same As Boolean
    text = LoadText(Path, enc)
    n = HeadSize(text, lines)
    head = Left$(text, n)
    mFiles = mFiles + 1
    Set tree = New FormTree
    why = tree.Take(head)
    Check why = "", Path & ": " & why
    If why <> "" Then Exit Sub
    again = tree.Text()
    ' (a tab or an empty line in a head that was written by hand does not come back)
    If again <> head Then mOdd = mOdd + 1: Console.WriteLine "odd    " & Path & ": " & Differs(head, again)
    Rebuild tree
    If tree.Text() <> again Then mOdd = mOdd + 1: Console.WriteLine "values " & Path & ": " & Differs(again, tree.Text())
    ' the pieces
    Set bin = New FormBin
    why = bin.Load(head, Folder)
    If why <> "" Then Console.WriteLine "no file " & why: Exit Sub
    name = FirstFile(head)
    If name = "" Then Exit Sub
    again = bin.Compact(head, name, b, size)
    f = JoinPath(Folder, Replace(name, "\", PathSeparator()))
    wasSize = ReadBytesFile(f, was)
    same = (wasSize = size) And again = head
    If same Then
        For k = 0 To size - 1
            If b(k) <> was(k) Then same = False: Exit For
        Next
    End If
    If Not same Then mOdd = mOdd + 1: Console.WriteLine "pieces " & Path & ": " & wasSize & " bytes, now " & size & " " & Differs(head, again) Else mGood = mGood + 1
End Sub

Private Function FirstFile(ByVal Head As String) As String
    Dim p As Long, q As Long
    p = InStr(1, Head, "x"":", vbTextCompare)
    If p = 0 Then Exit Function
    q = InStrRev(Head, """", p)
    FirstFile = Mid$(Head, q + 1, p - q)
End Function

' Every line made anew from its name and value, put in in another order.
Private Sub Rebuild(ByVal Tree As FormTree)
    Dim it As FormItem, k As Long, info As PropInfo, names() As String, values() As String, n As Long, v As String
    For Each it In Tree.All()
        n = 0
        ReDim names(0 To it.Count): ReDim values(0 To it.Count)
        For k = 0 To it.Count - 1
            If LCase$(Left$(it.Raw(k), 14)) <> "beginproperty " And it.OwnClass1 <> "" Then
                names(n) = Trim$(Left$(it.Raw(k), InStr(it.Raw(k), "=") - 1))
                values(n) = it.Value(names(n))
                n = n + 1
            End If
        Next
        For k = 0 To n - 1
            it.PutValue names(k), ""
        Next
        For k = 0 To n - 1
            v = values((k * 7 + n \ 2) Mod n)
            If n Mod 7 = 0 Then v = values(n - 1 - k): it.PutValue names(n - 1 - k), v, NoteFor(it, names(n - 1 - k), v), Tree.LineEnd Else it.PutValue names((k * 7 + n \ 2) Mod n), v, NoteFor(it, names((k * 7 + n \ 2) Mod n), v), Tree.LineEnd
        Next
    Next
End Sub

Private Function NoteFor(ByVal It As FormItem, ByVal Name As String, ByVal Value As String) As String
    Dim info As PropInfo
    If Not FindProp(It.OwnClass1, Name, info) Then Console.WriteLine "unknown " & It.Class & "." & Name: Exit Function
    If info.Kind = PK_FLAG Then NoteFor = IIf(Val(Value) = 0, "False", "True")
    If info.Kind = PK_CHOICE Then NoteFor = ValueName(info.Values, Val(Value))
End Function

Private Function Differs(ByVal A As String, ByVal B As String) As String
    Dim x() As String, y() As String, k As Long
    x = Split(A, vbLf): y = Split(B, vbLf)
    For k = 0 To UBound(x)
        If k > UBound(y) Then Differs = "line " & k + 1 & " is missing: " & x(k): Exit Function
        If x(k) <> y(k) Then Differs = "line " & k + 1 & ": " & Replace(x(k), vbCr, "") & " | " & Replace(y(k), vbCr, ""): Exit Function
    Next
    If UBound(y) > UBound(x) Then Differs = "more lines"
End Function
