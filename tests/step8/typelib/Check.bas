Attribute VB_Name = "Check"
' Writes what the compiler's reader of type libraries (compiler/TypeLibrary.cls) finds, in the form that Dump.cs writes
' what Windows says; compare.pl compares the two.
' Check folder     writes x.own for each x.tlb in it
Option Explicit

Private mLib As TypeLibrary

Function Main() As Long
    Dim file As String
    Console.Show
    file = Dir$(Trim$(Command$) & "\*.tlb")
    Do While Len(file) > 0
        One Trim$(Command$) & "\" & file
        file = Dir$
    Loop
End Function

Private Sub One(ByVal Path As String)
    Dim b() As Byte, n As Long, i As Long, f As Long
    n = ReadBytesFile(Path, b)
    Set mLib = New TypeLibrary
    If Not mLib.Load(b, n) Then
        Console.WriteLine Path & ": not read"
        Exit Sub
    End If
    f = FreeFile
    Open Left$(Path, Len(Path) - 4) & ".own" For Output As #f
    With mLib
        Print #f, "library " & .LibName & " guid " & .LibGuid & " version " & .Major & "." & .Minor & " lcid " & Hex$(.Lcid) & " sys " & .System & " flags " & Hex$(.LibFlags) & _
            " help " & Hex$(.LibHelpContext) & " " & Quoted(.LibHelpText) & " " & Quoted(Mid$(.LibHelpFile, InStrRev(.LibHelpFile, "\") + 1))
        For i = 0 To .TypeCount - 1
            WriteType f, i
        Next
        If .Damaged Then Console.WriteLine Path & ": damaged"
    End With
    Close #f
End Sub

Private Function Quoted(ByVal Text As String) As String
    Quoted = "-"
    If Len(Text) > 0 Then Quoted = """" & Replace(Replace(Replace(Text, "\", "\\"), vbCr, "\r"), vbLf, "\n") & """"
End Function

Private Function RefText(ByVal Ref As Long) As String
    Dim g As String, ma As Long, mi As Long, f As String
    If Ref = -1 Then RefText = "none": Exit Function
    If Not mLib.RefOutside(Ref) Then
        RefText = "own:" & mLib.RefIndex(Ref)
        Exit Function
    End If
    mLib.RefLibrary Ref, g, ma, mi, f
    If mLib.RefIndex(Ref) >= 0 Then
        RefText = g & ":i" & mLib.RefIndex(Ref)
    Else
        RefText = g & ":g" & mLib.RefGuid(Ref)
    End If
End Function

Private Function DescText(ByVal D As Long) As String
    Dim i As Long, s As String
    Select Case mLib.DescVt(D)
        Case VT_PTR: DescText = "*" & DescText(mLib.DescInner(D))
        Case VT_SAFEARRAY: DescText = "SA(" & DescText(mLib.DescInner(D)) & ")"
        Case VT_CARRAY
            s = "CA(" & DescText(mLib.DescInner(D))
            For i = 0 To mLib.DescDims(D) - 1
                s = s & "," & mLib.DescCount(D, i) & ":" & mLib.DescLower(D, i)
            Next
            DescText = s & ")"
        Case VT_USERDEFINED: DescText = "<" & RefText(mLib.DescRef(D)) & ">"
        Case Else: DescText = CStr(mLib.DescVt(D))
    End Select
End Function

Private Function Digits(ByVal N As Long, ByVal Count As Long) As String
    Digits = Right$("0000000" & Hex$(N), Count)
End Function

Private Function ValueText(ByRef V As TlbValue) As String
    Dim s As String
    Select Case V.Vt
        Case 0, 1
        Case VT_BSTR: s = Quoted(V.Text): If s = "-" Then s = """"""
        Case 2, 11, 18: s = Digits(V.Low, 4)
        Case 16, 17: s = Digits(V.Low, 2)
        Case 3, 4, 10, 19, 22, 23, 25: s = Digits(V.Low, 8)
        Case 9, 13: s = IIf(V.Low = 0, "0", "x")
        Case Else: s = Digits(V.High, 8) & Digits(V.Low, 8)
    End Select
    ValueText = V.Vt & ":" & s
End Function

Private Sub WriteType(ByVal F As Long, ByVal Index As Long)
    Dim t As TlbType, fu() As TlbFunc, pa() As TlbParam, va() As TlbVar, i As Long, k As Long, ref As Long, flags As Long
    mLib.ReadType Index, t
    Print #F, "type " & Index & " " & t.Name & " kind " & t.Kind & " guid " & t.Guid & " flags " & Hex$(t.Flags) & " version " & t.Major & "." & t.Minor & " size " & t.Size & " align " & t.Align & _
        " vft " & t.VftSize & " funcs " & t.FuncCount & " vars " & t.VarCount & " impls " & t.ImplCount & " help " & Hex$(t.HelpContext) & " " & Quoted(t.HelpText)
    If t.Kind = TKIND_ALIAS Then
        Print #F, "  alias " & DescText(t.Base)
    ElseIf t.Kind = TKIND_COCLASS Then
        For i = 0 To t.ImplCount - 1
            mLib.ReadImpl t, i, ref, flags
            Print #F, "  impl " & RefText(ref) & " flags " & flags
        Next
    ElseIf t.Base <> -1 Then
        Print #F, "  impl " & RefText(t.Base) & " flags 0"
    End If
    mLib.ReadParts Index, t, fu, pa, va
    For i = 0 To t.VarCount - 1
        With va(i)
            Print #F, "  var " & Dash(.Name) & " id " & Digits(.MemId, 8) & " kind " & .Kind & " flags " & Hex$(.Flags) & " type " & DescText(.Desc) & _
                IIf(.Kind = VAR_CONST, " = " & ValueText(.Value), " at " & .Offset) & " help " & Hex$(.HelpContext) & " " & Quoted(.HelpText)
        End With
    Next
    For i = 0 To t.FuncCount - 1
        With fu(i)
            Print #F, "  func " & Dash(.Name) & " id " & Digits(.MemId, 8) & " kind " & .Kind & " invoke " & .Invoke & " call " & .CallConv & " flags " & Hex$(.Flags) & " vft " & .Vft & _
                " opt " & .OptCount & " returns " & DescText(.Result) & _
                IIf(t.Kind = TKIND_MODULE, " dll " & IIf(Quoted(t.DllName) = "-", """""", Quoted(t.DllName)) & " entry " & IIf(.Ordinal >= 0, "#" & .Ordinal, Quoted(.Entry)), "") & _
                " help " & Hex$(.HelpContext) & " " & Quoted(.HelpText)
            For k = .First To .First + .ParamCount - 1
                Print #F, "    param " & Dash(pa(k).Name) & " " & DescText(pa(k).Desc) & " flags " & Hex$(pa(k).Flags) & IIf((pa(k).Flags And PARAMFLAG_HASDEFAULT) <> 0, " = " & ValueText(pa(k).Value), "")
            Next
        End With
    Next
End Sub

Private Function Dash(ByVal Text As String) As String
    Dash = IIf(Len(Text) = 0, "-", Text)
End Function
