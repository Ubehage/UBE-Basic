Attribute VB_Name = "FileFns"
Option Explicit
' Files: VB6 and UBE compile this same file, and their outputs are compared (vb6-lang/measure/m117-files holds VB6's). Only
' ASCII is written, so UTF-8 and the ANSI code page give the same bytes. Everything happens in the folder "work" in the
' program's own folder (UBE: the current one).
Private Type Inner
    I As Integer
    S As String
End Type

Private Type Rec
    B As Byte
    L As Long
    S As String
    F As String * 3
    A(1 To 2) As Integer
    D() As Long
    N As Inner
    V As Variant
    E(0 To 1) As Inner
End Type

Private Type Flat
    B As Byte
    D As Double
    I As Integer
End Type

Private Folder As String

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    ' opened each time, because the tests close every file
    Open App.Path & "\results.txt" For Append As #99
    Print #99, Text
    Close #99
#End If
End Sub

Private Sub Said(ByVal What As String)
    If Err.Number <> 0 Then W What & " = error " & Err.Number Else W What & " = ok"
    Err.Clear
End Sub

Private Function HexOf(ByVal Name As String) As String
    Dim b() As Byte, i As Long, s As String
    Open Folder & Name For Binary Access Read As #90
    If LOF(90) > 0 Then
        ReDim b(0 To LOF(90) - 1)
        Get #90, 1, b
        For i = 0 To UBound(b)
            s = s & Right$("0" & Hex$(b(i)), 2)
        Next
    End If
    Close #90
    HexOf = s
End Function

Private Function TextOf(ByVal Name As String) As String
    Dim s As String
    Open Folder & Name For Binary Access Read As #90
    s = Space$(LOF(90))
    Get #90, , s
    Close #90
    s = Replace(Replace(s, vbCr, "\r"), vbLf, "\n")
    s = Replace(Replace(Replace(s, Chr$(0), "\0"), vbTab, "\t"), Chr$(26), "\z")
    TextOf = "[" & s & "]"
End Function

Private Sub Make(ByVal Name As String, ByVal Text As String)
    Text = Replace(Replace(Replace(Replace(Replace(Text, "\r", vbCr), "\n", vbLf), "\0", Chr$(0)), "\t", vbTab), "\z", Chr$(26))
    Open Folder & Name For Output As #90
    Print #90, Text;
    Close #90
End Sub

Private Function Show(V As Variant) As String
    If IsNull(V) Then
        Show = "Null"
    ElseIf IsEmpty(V) Then
        Show = "Empty"
    ElseIf IsError(V) Then
        Show = "Error"
    ElseIf VarType(V) = vbDate Then
        Show = "Date " & Format$(V, "yyyy\-mm\-dd hh\:nn\:ss")
    Else
        Show = TypeName(V) & " " & Replace(CStr(V), ",", ".")
    End If
End Function

' ---------------------------------------------------------------- text out

Private Sub Prints()
    Dim v As Variant, i As Long, s As String
    Open Folder & "p.txt" For Output As #1
    Print #1, "a", "b", "c"
    Print #1, "abcdefghijklmn", "x"
    Print #1, "abcdefghijklm", "x"
    Print #1, 1, 2, -3
    Print #1, 1; 2; -3
    Print #1, "a"; "b"; "c";
    Print #1, "d",
    Print #1, "e"
    Print #1,
    Print #1, , "x"
    Print #1, , , "x"; ; "y"
    Print #1, Tab(5); "x"; Tab(3); "y"; Tab(20); "z"
    Print #1, Spc(3); "x"; Spc(0); "y"; Spc(-2); "z"; Spc(2);
    Print #1, "|"
    Print #1, "ab"; Tab; "c"; Tab; "d"
    Print #1, Tab(0); "a"; Tab(-5); "b"; Tab(1); "c"
    Print #1, "a" & vbCrLf & "bc", "d"
    Print #1, "a" & vbCr & "bc", "d"
    Print #1, "a" & vbLf & "bc", "d"
    Print #1, "a" & vbTab & "bc", "d"
    Print #1, CByte(5); CInt(-7); 100000; CCur(12); CDec(33); True; False
    v = Null: Print #1, v; "|"
    v = Empty: Print #1, v; "|"
    v = CVErr(2007): Print #1, v; "|"
    v = "text": Print #1, v; v
    v = 5: Print #1, v; v
    Print #1, "a"; Spc(3); Tab(10); "b"
    Print #1, "a"; Spc(3), "b"
    Print #1, "a"; Tab(3), "b"
    Close #1
    W "print " & TextOf("p.txt")
    For i = 0 To 30 Step 5
        Open Folder & "p.txt" For Output As #1
        Width #1, i
        Print #1, "abcdef"; "ghijkl"; "mnopqrstuvw"
        Print #1, "abcdef", "ghijkl", "mnopqrstuvw"
        Print #1, "ab"; Tab(12); "cd"; Tab(4); "ef"; Spc(8); "gh"
        Print #1, "ab"; Spc(31); "cd"; Tab(31); "ef"; Tab(62); "g"
        Print #1, 1; 2; 3; 4; 5; 6; 7
        Print #1, "ab" & vbCrLf & "cdefgh"; "ijk"
        Close #1
        W "width " & i & " " & TextOf("p.txt")
    Next
    On Error Resume Next
    Open Folder & "p.txt" For Output As #1
    Width #1, -1: Said "width -1"
    Width #2, 1: Said "width of a closed file"
    Set v = Nothing
    Print #1, v: Said "print a Variant with Nothing"
    v = Array(1, 2)
    Print #1, v: Said "print an array"
    Print #1, "a"; v; "b": Said "print an array between"
    Print #2, "a": Said "print to a closed file"
    Print #0, "a": Said "print to 0"
    Print #600, "a": Said "print to 600"
    Close #1
    W "after errors " & TextOf("p.txt")
End Sub

Private Sub Writes()
    Dim v As Variant, b(0 To 1) As Byte
    Open Folder & "w.txt" For Output As #1
    Write #1, "a", 1, -2.5, 0.25, -0.75
    Write #1, "a"; 1; "b"
    Write #1, "a",
    Write #1, "b";
    Write #1, "c"
    Write #1,
    Write #1, , 5
    Write #1, 5, , 6
    Write #1, "say ""hi""", "", " x "
    Write #1, True, False, Null, Empty, CVErr(13)
    v = "v": Write #1, v
    v = 0.5: Write #1, v
    v = Null: Write #1, v, v
    Write #1, 1E+20, 1.5E-10, CSng(0.1), CCur(0.5), CDec(-0.5), 1E+15, 123456789012345#
    Write #1, #1/2/2003#, #1/2/2003 4:05:06 AM#, #4:05:06 AM#, #12/30/1899#
    Write #1, #1/1/100#, #12/31/9999 11:59:59 PM#
    Write #1, "a" & vbCrLf & "b"
    Close #1
    W "write " & TextOf("w.txt")
    Open Folder & "w.txt" For Append As #1
    W "append loc " & Loc(1) & " seek " & Seek(1) & " lof " & LOF(1) & " eof " & EOF(1)
    Width #1, 10
    Write #1, "abcdefgh", "ijklmnop"
    W "append loc " & Loc(1) & " seek " & Seek(1) & " lof " & LOF(1) & " eof " & EOF(1)
    Close #1
    W "appended " & Right$(TextOf("w.txt"), 40)
End Sub

' ---------------------------------------------------------------- text in

Private Sub Fields(ByVal Text As String)
    Dim s As String, v As Variant, n As Long, i As Integer, d As Double, t As Date, b As Boolean, c As Currency, y As Byte, k As Long, g As Single
    On Error Resume Next
    Make "i.txt", Text
    For k = 1 To 10
        Open Folder & "i.txt" For Input As #1
        For n = 1 To 40
            If EOF(1) Then Exit For
            Err.Clear
            Select Case k
            Case 1: s = "?": Input #1, s: v = s
            Case 2: v = "?": Input #1, v
            Case 3: i = 99: Input #1, i: v = i
            Case 4: d = 99: Input #1, d: v = d
            Case 5: t = 1: Input #1, t: v = t
            Case 6: b = True: Input #1, b: v = b
            Case 7: c = 99: Input #1, c: v = c
            Case 8: y = 99: Input #1, y: v = y
            Case 9: s = "?": Line Input #1, s: v = s
            Case 10: g = 99: Input #1, g: v = g
            End Select
            If Err.Number <> 0 Then
                W "field " & Text & " " & k & "." & n & " = error " & Err.Number & " " & Show(v)
            Else
                W "field " & Text & " " & k & "." & n & " = " & Show(v)
            End If
        Next
        W "field " & Text & " " & k & " loc " & Loc(1) & " seek " & Seek(1)
        Close #1
    Next
End Sub

Private Sub Inputs()
    Dim s As String, t As String, i As Integer, v As Variant, a(0 To 3) As Integer, f As String * 4, r As Inner, l As Long
    Fields "1,2,3"
    Fields "1 2 3\r\n4"
    Fields "a b , c d\r\n  e  ,\r\n"
    Fields "\r\n\r\nx\r\n"
    Fields ",,x,"
    Fields """a"",""b c"" , "" d """
    Fields """a"" x,y"
    Fields "a""b"",c"
    Fields "1.5,-2.5,+3,.5,5.,1e3,1E+2,1d2,-.5e-1"
    Fields "&HFF,&HFFFF,&HFFFFF,&O17,&H1F&,&HZZ,&"
    Fields "12%,12&,1.5!,1.5#,1.5@,1.5%,12x,x12,1.23456@"
    Fields "40000,3000000000,1e40,1e400,300,-1,123456789012345678901234567890"
    Fields "#TRUE#,#FALSE#,#NULL#,#ERROR 5#,#true#,#x#"
    Fields "#2003-01-02#,#2003-01-02 04:05:06#,#04:05:06#,#1/2/2003#,2003-01-02"
    Fields "\t1\t,\t\t2 \t3"
    Fields "1,5;6"
    Fields "1-2,1+2,1$,$1,(1),1 000"
    Fields "abc"
    Fields " "
    Fields ""
    On Error Resume Next
    Make "i.txt", "2,7,8,9\r\nabcdef,gh\r\n5,name\r\n"
    Open Folder & "i.txt" For Input As #1
    Input #1, i, a(i), a(1)
    Said "index read before it": W i & " " & a(0) & " " & a(1) & " " & a(2)
    Input #1, l
    Input #1, f, s: Said "fixed text": W "[" & f & "][" & s & "]"
    Input #1, r.I, r.S: Said "members": W r.I & " " & r.S
    s = "kept": t = "kept"
    Input #1, s, t: Said "past the end": W s & " " & t
    Line Input #1, s: Said "line past the end": W s
    s = Input(1, 1): Said "Input past the end"
    Close #1
    Make "i.txt", "line one\r\nline two\r\r\nthree"
    Open Folder & "i.txt" For Input As #1
    Do While Not EOF(1)
        Line Input #1, v
        W "line " & Show(v) & " loc " & Loc(1) & " seek " & Seek(1)
    Loop
    Close #1
    Make "i.txt", "0123456789ABCDEF"
    Open Folder & "i.txt" For Input As #1
    W "Input " & Input(3, 1) & " " & Input$(2, #1) & " " & Seek(1) & " " & Loc(1)
    Seek #1, 2
    W "after Seek " & Input(2, 1) & " " & Seek(1)
    Input #1, s: W "rest " & s & " " & EOF(1)
    s = "kept": s = Input(1, 1): Said "Input at the end": W s
    Seek #1, 15
    s = Input(5, 1): Said "Input beyond the end": W s & " " & Seek(1)
    s = Input(-1, 1): Said "Input -1"
    s = Input(0, 1): Said "Input 0": W "[" & s & "]"
    Seek #1, 100: Said "Seek beyond": W Seek(1) & " " & EOF(1)
    Seek #1, 0: Said "Seek 0"
    Close #1
End Sub

' Text statements and EOF in Binary mode.
Private Sub BinaryText()
    Dim s As String, n As Long, b As Byte, l As Long
    On Error Resume Next
    Make "b.txt", "one\r\ntwo,2\r\nthree"
    Open Folder & "b.txt" For Binary As #1
    W "binary start eof " & EOF(1) & " loc " & Loc(1) & " seek " & Seek(1)
    For n = 1 To 6
        Err.Clear
        s = "?"
        Line Input #1, s
        W "binary line " & n & " " & s & " error " & Err.Number & " eof " & EOF(1) & " loc " & Loc(1) & " seek " & Seek(1)
    Next
    Seek #1, 1
    Input #1, s: W "binary field " & s & " eof " & EOF(1) & " seek " & Seek(1)
    Input #1, s, l: W "binary field " & s & l & " eof " & EOF(1) & " seek " & Seek(1)
    s = Input(3, 1): W "binary Input " & s & " eof " & EOF(1) & " seek " & Seek(1)
    s = Input(30, 1): Said "binary Input over the end": W s & " eof " & EOF(1) & " seek " & Seek(1)
    s = Input(3, 1): Said "binary Input at the end": W "[" & s & "] eof " & EOF(1) & " seek " & Seek(1)
    Seek #1, 1
    Do While Not EOF(1)
        Get #1, , b
        n = n + 1
        If n > 100 Then Exit Do
    Loop
    W "bytes " & n & " seek " & Seek(1) & " last " & b
    l = 77
    Get #1, 14, l: W "short Long " & Hex$(l) & " eof " & EOF(1) & " seek " & Seek(1)
    Get #1, 17, l: W "short Long " & Hex$(l) & " eof " & EOF(1) & " seek " & Seek(1)
    s = "????": Get #1, 16, s: W "short String [" & Replace(s, Chr$(0), "0") & "] eof " & EOF(1) & " seek " & Seek(1)
    s = "": Get #1, 1, s: W "empty String [" & s & "] eof " & EOF(1) & " seek " & Seek(1)
    Print #1, "x": Said "Print in Binary"
    Write #1, "x": Said "Write in Binary"
    Close #1
    Open Folder & "b.txt" For Input As #1
    Get #1, , l: Said "Get in Input"
    Put #1, , l: Said "Put in Input"
    Print #1, "x": Said "Print in Input"
    Close #1
    Open Folder & "b.txt" For Append As #1
    Line Input #1, s: Said "Line Input in Append"
    Input #1, s: Said "Input in Append"
    s = Input(1, 1): Said "Input() in Append"
    Close #1
End Sub

' ---------------------------------------------------------------- records

Private Sub Records()
    Dim r As Rec, q As Rec, i As Long, s As String, v As Variant, l As Long, d() As Long, e() As String, x(1 To 2, 0 To 1) As Integer
    Dim f As Flat, g As Flat, k As String * 5, h(0 To 1) As String * 2, y() As Integer, z() As Flat, j As Integer, m As Date, o() As Byte
    On Error Resume Next
    r.B = 1: r.L = 2: r.S = "abc": r.F = "de": r.A(1) = 3: r.A(2) = 4: r.N.I = 5: r.N.S = "f": r.V = 1.5: r.E(1).S = "zz"
    Kill Folder & "r.bin"
    Open Folder & "r.bin" For Random As #1 Len = 100
    Put #1, 1, r: Said "put record"
    ReDim r.D(1 To 2): r.D(1) = 8: r.D(2) = 9
    Put #1, , r: Said "put record 2"
    W "records " & Loc(1) & " " & Seek(1) & " " & LOF(1)
    Get #1, 1, q: Said "get record"
    W q.B & q.L & q.S & "[" & q.F & "]" & q.A(1) & q.A(2) & q.N.I & q.N.S & Show(q.V) & q.E(1).S
    l = UBound(q.D): Said "array not there"
    Get #1, 2, q: Said "get record 2"
    W LBound(q.D) & " " & UBound(q.D) & " " & q.D(1) & q.D(2) & " eof " & EOF(1)
    Get #1, 1, q: Said "get record 1 again"
    l = UBound(q.D): Said "array gone"
    Get #1, 3, q: Said "get record 3": W q.B & q.L & "[" & q.S & "][" & Len(q.F) & "] eof " & EOF(1) & " " & Seek(1)
    Get #1, 0, q: Said "get record 0"
    Put #1, -1, r: Said "put record -1"
    s = String$(98, "x"): Put #1, 1, s: Said "98 of 100"
    s = String$(99, "x"): Put #1, 1, s: Said "99 of 100"
    s = "": Get #1, 1, s: Said "text of a record": W Len(s) & " " & Seek(1)
    v = "abc": Put #1, 4, v
    v = 5: Put #1, 5, v
    v = Null: Put #1, 6, v
    v = CDec(7): Put #1, 7, v: Said "decimal"
    v = #1/2/2003#: Put #1, 8, v
    v = CVErr(9): Put #1, 9, v
    For i = 4 To 11
        v = "?": Get #1, i, v: Said "get Variant " & i: W Show(v) & " eof " & EOF(1)
    Next
    Set v = Nothing: Put #1, 1, v: Said "put Nothing"
    Close #1
    W "random " & HexOf("r.bin")

    Kill Folder & "r.bin"
    Open Folder & "r.bin" For Binary As #1
    ReDim d(1 To 3): d(1) = 1: d(3) = 3
    Put #1, , d: Said "put array"
    Put #1, , x: Said "put fixed array"
    ReDim e(0 To 2): e(0) = "p": e(2) = "qr"
    Put #1, , e: Said "put String array"
    k = "ab": Put #1, , k: Said "put fixed text"
    h(0) = "hi": h(1) = "j": Put #1, , h: Said "put array of fixed texts"
    f.B = 1: f.D = 1: f.I = 2: Put #1, , f: Said "put flat"
    ReDim z(0 To 1): z(1).I = 7: Put #1, , z: Said "put array of flats"
    Put #1, , "lit": Put #1, , 5: Put #1, , 5&: Put #1, , 1.5: Said "put values"
    Put #1, , True: Put #1, , #1/2/2003#: Put #1, , CCur(1)
    Put #1, , y: Said "put array without elements"
    v = d: Put #1, , v: Said "put array in Variant"
    W "binary " & Loc(1) & " " & Seek(1) & " " & LOF(1)
    Seek #1, 1
    ReDim d(0 To 2): Get #1, , d: Said "get array": W d(0) & d(1) & d(2)
    x(1, 0) = 5: Get #1, , x: Said "get fixed array": W x(1, 0) & " " & Seek(1)
    ReDim e(0 To 2): Get #1, , e: Said "get String array": W e(0) & "|" & e(1) & "|" & e(2)
    k = "?": Get #1, , k: Said "get fixed text": W "[" & k & "]"
    Get #1, , h: Said "get fixed texts": W "[" & h(0) & "][" & h(1) & "]"
    Get #1, , g: Said "get flat": W g.B & " " & g.D & " " & g.I
    ReDim z(0 To 1): Get #1, , z: Said "get flats": W z(1).I
    s = "???": Get #1, , s: Get #1, , j: W s & j
    Get #1, 1, y: Said "get array without elements": W Seek(1)
    Close #1
    W "bytes " & HexOf("r.bin")

    Kill Folder & "r.bin"
    Open Folder & "r.bin" For Random As #1 Len = 60
    ReDim d(1 To 3): d(1) = 1: d(3) = 3
    Put #1, 1, d: Said "random array"
    Put #1, 2, x: Said "random fixed array"
    Put #1, 3, e: Said "random String array"
    Put #1, 4, y: Said "random array without elements"
    Put #1, 5, k: Said "random fixed text"
    Put #1, 6, h: Said "random fixed texts"
    Put #1, 7, z: Said "random flats"
    Put #1, 8, "literal": Said "random literal"
    v = d: Put #1, 9, v: Said "random array in Variant"
    Erase d
    Get #1, 1, d: Said "random get array": W LBound(d) & " " & UBound(d) & " " & d(1) & d(3)
    ReDim d(0 To 9)
    Get #1, 1, d: Said "random get into another size": W LBound(d) & " " & UBound(d)
    Get #1, 2, x: Said "random get fixed array"
    Get #1, 1, x: Said "random get another array"
    Get #1, 3, e: Said "random get String array": W e(0) & "|" & e(2)
    Get #1, 4, d: Said "random get nothing": l = UBound(d): Said "bound of it"
    Get #1, 6, h: Said "random get fixed texts": W h(0)
    Get #1, 9, v: Said "random get Variant array": W TypeName(v) & " " & LBound(v) & " " & UBound(v) & " " & v(3)
    ReDim o(0 To 57): Put #1, 1, o: Said "array too large"
    ReDim o(0 To 49): Put #1, 1, o: Said "array that fits"
    ReDim o(0 To 50): Put #1, 1, o: Said "array one too large"
    Close #1
    W "random arrays " & HexOf("r.bin")
    Kill Folder & "r.bin"
    Open Folder & "r.bin" For Random As #1
    s = String$(126, "a"): Put #1, 1, s: Said "default length"
    s = String$(127, "a"): Put #1, 1, s: Said "default length + 1"
    Put #1, 3, 7: W "lof " & LOF(1) & " loc " & Loc(1)
    Seek #1, 2: W "seek " & Seek(1) & " loc " & Loc(1) & " eof " & EOF(1)
    Get #1, , i: W "hole " & i & " eof " & EOF(1)
    Get #1, 3, i: W "short " & i & " eof " & EOF(1)
    Seek #1, 0: Said "seek 0"
    Close #1
End Sub

' ---------------------------------------------------------------- opening

Private Sub Opened(ByVal What As String, ByVal Number As Long)
    If Err.Number <> 0 Then
        W What & " = error " & Err.Number
    Else
        W What & " = mode " & FileAttr(Number, 1)
    End If
    Err.Clear
    Close #Number
End Sub

Private Sub Opens()
    Dim f As String, i As Long, n As Long
    On Error Resume Next
    f = Folder & "o.txt"
    Kill f: Err.Clear
    Open f For Input As #1: Opened "input of no file", 1
    Open f For Binary Access Read As #1: Opened "binary read of no file", 1
    W "made " & FileLen(f)
    Kill f
    Open f For Append As #1: Opened "append of no file", 1
    Open f For Append Access Write As #1: Opened "append write", 1
    Open f As #1: Opened "no mode", 1
    Open f As 1: Opened "no #", 1
    Open f For Random As #1 Len = 0: Opened "Len 0", 1
    Open f For Random As #1 Len = -1: Opened "Len -1", 1
    Open f For Random As #1 Len = 32767: Opened "Len 32767", 1
    Open f For Input As #1 Len = 1: Opened "input Len 1", 1
    Open f For Output As #0: Opened "number 0", 1
    n = -1: Open f For Output As #n: Opened "number -1", 1
    Open f For Output As #512: Opened "number 512", 512
    Open Folder & "none\o.txt" For Output As #1: Opened "no folder", 1
    Open Folder & "none\o.txt" For Input As #1: Opened "no folder, input", 1
    Open Folder For Input As #1: Opened "a folder", 1
    Open Folder & "o*.txt" For Input As #1: Opened "wildcard", 1
    Open "" For Input As #1: Opened "no name", 1
    For i = 1 To 5
        For n = 1 To 5
            Err.Clear
            Select Case i
            Case 1: Open f For Input As #1
            Case 2: Open f For Output As #1
            Case 3: Open f For Append As #1
            Case 4: Open f For Random As #1
            Case 5: Open f For Binary As #1
            End Select
            If Err.Number <> 0 Then Said "first " & i
            Select Case n
            Case 1: Open f For Input As #2
            Case 2: Open f For Output As #2
            Case 3: Open f For Append As #2
            Case 4: Open f For Random As #2
            Case 5: Open f For Binary As #2
            End Select
            Opened "two " & i & n, 2
            Close
        Next
    Next
    Open f For Output As #1
    Open f For Output As #1: Said "same number"
    W "free " & FreeFile & " " & FreeFile(0) & " " & FreeFile(1)
    W "attr " & FileAttr(1, 1)
    i = FileAttr(1, 3): Said "attr 3"
    i = FileAttr(2, 1): Said "attr of a closed file"
    Kill f: Said "kill open"
    Name f As Folder & "p2.txt": Said "name open"
    FileCopy f, Folder & "p2.txt": Said "copy open"
    FileCopy Folder & "p.txt", f: Said "copy onto open"
    SetAttr f, vbNormal: Said "attr of open"
    W "len of open " & FileLen(f)
    Print #1, "abc"
    W "len of open " & FileLen(f) & " " & LOF(1) & " " & FileLen(f)
    Close #1, #2
    Close #0: Said "close 0"
    Close #513: Said "close 513"
    n = -1: Close #n: Said "close -1"
    Close #7: Said "close 7"
    i = LOF(1): Said "lof closed"
    i = Loc(1): Said "loc closed"
    i = Seek(1): Said "seek closed"
    i = EOF(1): Said "eof closed"
    Seek #1, 1: Said "seek statement closed"
    Lock #1: Said "lock closed"
    Open f For Input As #1
    FileCopy f, Folder & "p2.txt": Said "copy open for input"
    SetAttr f, vbNormal: Said "attr of open for input"
    Kill f: Said "kill open for input"
    Reset
    i = LOF(1): Said "after Reset"
    Open f For Binary As #1
    Open f For Binary As #2
    Lock #1, 1 To 2: Said "lock"
    Unlock #1, 1 To 2: Said "unlock"
    Lock #1, 3: Said "lock one"
    Unlock #1, 3: Said "unlock one"
    Lock #1, To 5: Said "lock to"
    Unlock #1, To 5: Said "unlock to"
    Lock #1: Said "lock all"
    Unlock #1: Said "unlock all"
    Lock #1, 0 To 2: Said "lock 0"
    Lock #1, 3 To 2: Said "lock 3 to 2"
    Lock #1, 1 To 2
    Dim b As Byte
    Get #2, 1, b: Said "get locked"
    Get #2, 3, b: Said "get beside the lock"
    Put #2, 2, b: Said "put locked"
    Get #1, 1, b: Said "get own lock"
    Unlock #1, 1 To 2
    Get #2, 1, b: Said "get unlocked"
    Close
End Sub

' ---------------------------------------------------------------- the file system

Private Function List(ByVal Pattern As String, Optional ByVal Attributes As Long = 0) As String
    Dim s As String
    On Error Resume Next
    s = Dir(Pattern, Attributes)
    If Err.Number <> 0 Then List = "error " & Err.Number: Exit Function
    Do While s <> ""
        List = List & s & "|"
        s = Dir
    Loop
End Function

Private Sub Folders()
    Dim s As String, i As Long, v As Variant, a As String, b As String
    On Error Resume Next
    a = Folder & "a.txt": b = Folder & "b2.txt"
    Kill b: Err.Clear
    Make "a.txt", "hello"
    W "len " & FileLen(a) & " attr " & GetAttr(a) & " folder " & GetAttr(Folder)
    W "date " & (Abs(DateDiff("s", FileDateTime(a), Now)) < 10)
    i = FileLen(Folder & "none"): Said "len of none"
    i = FileLen(Folder & "none/x"): Said "len in no folder"
    i = FileLen(Folder & "*.txt"): Said "len of wildcard"
    i = FileLen(""): Said "len of nothing"
    i = GetAttr(Folder & "none"): Said "attr of none"
    i = GetAttr(Folder & "none/x"): Said "attr in no folder"
    i = GetAttr(Folder & "a?txt"): Said "attr of wildcard"
    i = GetAttr(""): Said "attr of nothing"
    v = FileDateTime(Folder & "none"): Said "date of none"
    v = FileDateTime(""): Said "date of nothing"
    SetAttr a, vbReadOnly: Said "read-only": W GetAttr(a) And 1
    Kill a: Said "kill read-only"
    Open a For Output As #1: Opened "output read-only", 1
    Open a For Append As #1: Opened "append read-only", 1
    Open a For Binary As #1: Opened "binary read-only", 1
    Open a For Binary Access Write As #1: Opened "binary write read-only", 1
    Open a For Binary Access Read Write As #1: Opened "binary read write read-only", 1
    Open a For Input As #1: Opened "input read-only", 1
    SetAttr a, vbNormal: Said "normal"
    SetAttr a, vbDirectory: Said "attr folder"
    SetAttr a, 64: Said "attr 64"
    SetAttr Folder & "none", vbNormal: Said "attr of none"
    SetAttr "", vbNormal: Said "attr of nothing"
    FileCopy a, b: Said "copy": W TextOf("b2.txt") & " " & (FileDateTime(a) = FileDateTime(b))
    FileCopy a, b: Said "copy onto it": FileCopy a, a: Said "copy onto itself"
    FileCopy Folder & "none", b: Said "copy none": W FileLen(b)
    FileCopy a, Folder & "none/x": Said "copy to no folder"
    FileCopy a, Folder & "*.txt": Said "copy wildcard"
    Name a As b: Said "name onto a file"
    Name a As a: Said "name onto itself"
    Name a As Folder & "A.TXT": Said "name in capitals": W List(Folder & "a.*")
    Name Folder & "A.TXT" As a
    Kill b
    Name a As b: Said "name": W List(Folder & "*2.txt")
    Name a As b: Said "name of none"
    Name b As Folder & "none/x": Said "name to no folder"
    Name b As Folder & "?": Said "name wildcard"
    MkDir Folder & "d": Said "mkdir"
    MkDir Folder & "d": Said "mkdir again"
    MkDir Folder & "e/f": Said "mkdir two"
    MkDir "": Said "mkdir nothing"
    Name b As Folder & "d/b2.txt": Said "name into folder"
    RmDir Folder & "d": Said "rmdir full"
    RmDir Folder & "none": Said "rmdir none"
    RmDir Folder & "d/b2.txt": Said "rmdir a file"
    Kill Folder & "d": Said "kill folder"
    Kill Folder & "none": Said "kill none"
    Kill Folder & "none/x": Said "kill in no folder"
    Kill "": Said "kill nothing"
    v = Null: Kill v: Said "kill Null"
    v = 5: Kill v: Said "kill 5"
    Name Folder & "d" As Folder & "g": Said "name folder"
    W "dir " & List(Folder & "g/*") & " " & List(Folder & "g/", vbDirectory) & " " & List(Folder & "g") & " " & List(Folder & "g", vbDirectory)
    Make "g/x1.a", "1": Make "g/x2.a", "2": Make "g/x3.b", "3"
    Kill Folder & "g/*.a": Said "kill some": W List(Folder & "g/*.*")
    SetAttr Folder & "g/x3.b", vbHidden + vbSystem
    W "hidden " & List(Folder & "g/*") & " " & List(Folder & "g/*", vbHidden) & " " & List(Folder & "g/*", vbHidden + vbSystem)
    Kill Folder & "g/x3.b": Said "kill hidden"
    SetAttr Folder & "g/x3.b", vbNormal
    Kill Folder & "g/*": Said "kill rest"
    s = Dir: Said "dir after the end"
    s = Dir(Folder & "none/*"): Said "dir of no folder": W s
    s = Dir(Folder & "none*"): Said "dir of nothing": W s
    s = Dir: Said "dir after nothing"
    s = Dir(Folder & "*", 64): Said "dir 64"
    s = Dir(Folder & "*", -1): Said "dir -1"
    v = Null: s = Dir(v): Said "dir Null"
    v = 5: s = Dir(v): Said "dir 5"
    RmDir Folder & "g": Said "rmdir"
    s = CurDir
    ChDir Folder: Said "chdir": W (Len(CurDir) - Len(s)) & " " & Right$(CurDir, 4)
    Open "rel.txt" For Output As #1: Close #1
    W "relative " & List(Folder & "rel.*")
    ChDir "..": Said "chdir up": W (CurDir = s)
    ChDir Folder & "none": Said "chdir none"
    ChDir "": Said "chdir nothing"
    ChDrive "": Said "chdrive nothing"
    ChDrive "1": Said "chdrive 1"
    s = CurDir("1"): Said "curdir 1"
    s = CurDir(""): Said "curdir nothing": W s = CurDir
    v = 1: s = CurDir(v): Said "curdir number"
    v = Null: s = CurDir(v): Said "curdir Null"
End Sub

Public Sub Main(): Console.Show
    Dim s As String
#If UBE Then
    Folder = CurDir & "/work/"
#Else
    ChDrive App.Path: ChDir App.Path
    Open App.Path & "\results.txt" For Output As #99: Close #99
    Folder = App.Path & "/work/"
#End If
    On Error Resume Next
    MkDir Folder
    On Error GoTo 0
    W "== print": Prints
    W "== write": Writes
    W "== input": Inputs
    W "== binary": BinaryText
    W "== records": Records
    W "== open": Opens
    W "== folders": Folders
    s = Dir(Folder & "*")
    Do While s <> ""
        W "left " & s
        Kill Folder & s
        s = Dir(Folder & "*")
    Loop
    RmDir Folder
    Close
End Sub
