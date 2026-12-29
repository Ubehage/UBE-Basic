Attribute VB_Name = "WriteLib"
' Makes type libraries with the compiler's writer (compiler/TypeLibWriter.cls) from texts that describe them ("specs"), which Oracle.cs
' gives to Windows' own CreateTypeLib2; specs.pl writes the specs, run.sh does it all.
' Write folder     makes x.tlb from each x.txt in it, twice, to see that the bytes are the same
' A spec has a line for each call, its parts between tabs: lib, import, type, alias, const, field, member, param, paramarray, impl.
Option Explicit

Function Main() As Long
    Dim file As String
    Console.Show
    file = Dir$(Trim$(Command$) & "\*.txt")
    Do While Len(file) > 0
        One Trim$(Command$) & "\" & file
        file = Dir$
    Loop
End Function

Private Sub One(ByVal Path As String)
    Dim w As TypeLibWriter, again As TypeLibWriter, n As Long, a() As Byte, b() As Byte
    Set w = New TypeLibWriter
    Set again = New TypeLibWriter
    n = Fill(w, Path, a)
    If w.Problem <> "" Then Console.WriteLine Path & ": " & w.Problem
    If w.ToBytes(b) <> n Or Not Same(a, b, n) Then Console.WriteLine Path & ": the second ToBytes gives other bytes"
    If Fill(again, Path, b) <> n Or Not Same(a, b, n) Then Console.WriteLine Path & ": a second run gives other bytes"
    WriteBytesFile Left$(Path, Len(Path) - 4) & ".tlb", a, n
    Console.WriteLine Path & ": " & n & " bytes"
End Sub

Private Function Same(ByRef A() As Byte, ByRef B() As Byte, ByVal Count As Long) As Boolean
    Dim i As Long
    For i = 0 To Count - 1
        If A(i) <> B(i) Then Exit Function
    Next
    Same = True
End Function

Private Function Fill(ByVal W As TypeLibWriter, ByVal Path As String, ByRef Bytes() As Byte) As Long
    Dim s As String, f() As String, h As Long, handle() As Long, owner() As Long, count As Long, v As TlbValue
    ReDim handle(0 To 9999): ReDim owner(0 To 9999)
    h = FreeFile
    Open Path For Input As #h
    Do While Not EOF(h)
        Line Input #h, s
        f = Split(s, vbTab)
        If UBound(f) >= 0 Then
            Select Case f(0)
                Case "lib": W.Start Plain(f(1)), f(2), CLng(f(3)), CLng(f(4)), Plain(f(5)), Plain(f(6)), CLng(f(7))
                Case "import": W.ImportLib f(1), CLng(f(2)), CLng(f(3)), CLng(f(4)), f(5)
                Case "type": W.AddType CLng(f(1)), Plain(f(2)), f(3), CLng(Val("&H" & f(4) & "&")), Plain(f(5))
                Case "alias": W.SetAlias CLng(f(1)), f(2)
                Case "const": W.AddConst CLng(f(1)), Plain(f(2)), CLng(Mid$(f(3), 3)), Plain(f(4))
                Case "field": W.AddField CLng(f(1)), Plain(f(2)), f(3), Plain(f(4))
                Case "member"
                    handle(count) = W.AddMember(CLng(f(1)), Plain(f(2)), CLng(Val("&H" & f(3) & "&")), CLng(f(4)), CLng(Val("&H" & f(5) & "&")), f(6), Plain(f(7)), CLng(f(8)))
                    owner(count) = CLng(f(1))
                    count = count + 1
                Case "param"
                    If f(6) = "" Then
                        W.AddParam handle(Find(owner, f)), Plain(f(3)), f(4), CLng(Val("&H" & f(5) & "&"))
                    ElseIf InStr(" 9 10 13 16 18 19 21 22 23 ", " " & Val(f(6)) & " ") > 0 Then       ' what no Variant of VB6 holds
                        v.Vt = Val(f(6))
                        v.Low = CLng(Mid$(f(6), InStr(f(6), ":") + 1))
                        W.AddParamValue handle(Find(owner, f)), Plain(f(3)), f(4), CLng(Val("&H" & f(5) & "&")), v
                    Else
                        W.AddParam handle(Find(owner, f)), Plain(f(3)), f(4), CLng(Val("&H" & f(5) & "&")), True, ValueOf(f(6))
                    End If
                Case "paramarray": W.SetParamArray handle(Find(owner, f))
                Case "impl": W.AddImpl CLng(f(1)), CLng(f(2)), CLng(f(3))
            End Select
        End If
    Loop
    Close #h
    Fill = W.ToBytes(Bytes)
End Function

' The function number f(2) of type f(1).
Private Function Find(ByRef Owner() As Long, ByRef F() As String) As Long
    Dim t As Long, n As Long, i As Long
    t = CLng(F(1))
    n = CLng(F(2))
    For i = 0 To UBound(Owner)
        If Owner(i) = t Then
            If n = 0 Then Find = i: Exit Function
            n = n - 1
        End If
    Next
End Function

Private Function ValueOf(ByVal Text As String) As Variant
    Dim s As String
    s = Mid$(Text, InStr(Text, ":") + 1)
    Select Case Val(Text)
        Case 2: ValueOf = CInt(s)
        Case 3: ValueOf = CLng(s)
        Case 4: ValueOf = CSng(Val(s))
        Case 5: ValueOf = Val(s)
        Case 6: ValueOf = CCur(Val(s))
        Case 7: ValueOf = CDate(Val(s))
        Case 8: ValueOf = Plain(s)
        Case 9: Set ValueOf = Nothing
        Case 11: ValueOf = CBool(Val(s))
        Case 17: ValueOf = CByte(s)
        Case 20: ValueOf = CLngLng(s)
    End Select
End Function

Private Function Plain(ByVal Text As String) As String
    Dim i As Long, c As String
    i = 1
    Do While i <= Len(Text)
        c = Mid$(Text, i, 1)
        If c = "\" Then
            i = i + 1
            c = Mid$(Text, i, 1)
            If c = "u" Then
                c = ChrW$(CLng("&H" & Mid$(Text, i + 1, 4)))
                i = i + 4
            ElseIf c = "r" Then
                c = vbCr
            ElseIf c = "n" Then
                c = vbLf
            End If
        End If
        Plain = Plain & c
        i = i + 1
    Loop
End Function
