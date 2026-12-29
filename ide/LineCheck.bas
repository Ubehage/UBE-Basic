Attribute VB_Name = "LineCheck"
' The syntax of one line, as VB6 looks at it when the cursor leaves it: the compiler's own parser reads it between the lines it needs.
Option Explicit

' What is wrong with the line Text (with the lines it goes on in, vbCrLf between them), or "". InProcedure: it stands inside a procedure.
Public Function LineProblem(ByVal Text As String, ByVal InProcedure As Boolean) As String
    Dim w As String, w2 As String, before As String, after As String, sm As SourceModule, lx As Lexer, ps As Parser, d As Diagnostics, p As Long, consts As CondTable
    Dim pieces1() As Piece, n As Long, last As String, k As Long, first As String
    w = StartWords(Text, 2)
    If w = "" Then
        If InStr(Text, """") = 0 Then Exit Function
    End If
    w2 = w & " "
    first = Left$(w2, InStr(w2, " ") - 1)
    If first = "attribute" Or first = "asm" Then Exit Function
    n = Pieces(Text, pieces1)
    If n = 0 Then Exit Function
    If pieces1(0).Kind = PC_COMMENT Then Exit Function
    If Left$(Mid$(Text, pieces1(0).At), 1) = "#" And pieces1(0).Kind = PC_WORD Then Exit Function
    For k = n - 1 To 0 Step -1
        If pieces1(k).Kind <> PC_COMMENT Then last = LCase$(Mid$(Text, pieces1(k).At, pieces1(k).Size)): Exit For
    Next
    If InStr(Text, vbCrLf) > 0 Then last = LastWord(Text)
    If ProcStart(Text) <> "" Then
        p = InStr(w2, " ")
        after = "End " & IIf(first = "sub", "Sub", IIf(first = "function", "Function", "Property"))
        If EndsProc(Text) Then after = ""
        InProcedure = False
    ElseIf InProcedure Then
        before = "Sub ChecksOneLine()": after = "End Sub"
        If InStr(1, Text, "Exit Function", vbTextCompare) > 0 Then before = "Function ChecksOneLine()": after = "End Function"
        If InStr(1, Text, "Exit Property", vbTextCompare) > 0 Then before = "Property Get ChecksOneLine()": after = "End Property"
        before = before & vbCrLf & "With 0" & vbCrLf: after = "End With" & vbCrLf & after
        Select Case first
        Case "if": If last = "then" Then after = "End If" & vbCrLf & after
        Case "elseif": before = before & "If 1 Then" & vbCrLf: after = "End If" & vbCrLf & after
        Case "else": before = before & "If 1 Then" & vbCrLf: after = "End If" & vbCrLf & after
        Case "for": If InStr(LCase$(Text), "next") = 0 Then after = "Next" & vbCrLf & after
        Case "next": before = before & "Dim ChecksOne As Long" & vbCrLf & "For ChecksOne = 1 To 2" & vbCrLf: Text = "Next"
        Case "do": If InStr(LCase$(Text), "loop") = 0 Then after = "Loop" & vbCrLf & after
        Case "loop": before = before & "Do" & vbCrLf
        Case "while": If InStr(LCase$(Text), "wend") = 0 Then after = "Wend" & vbCrLf & after
        Case "wend": before = before & "While 1" & vbCrLf
        Case "select": after = "End Select" & vbCrLf & after
        Case "case": before = before & "Select Case 1" & vbCrLf: after = "End Select" & vbCrLf & after
            If StartWords(Text, 2) = "case else" Then after = after
        Case "with": after = "End With" & vbCrLf & after
        Case "synclock": after = "End SyncLock" & vbCrLf & after
        Case "end"
            If w <> "end" Then Exit Function
        Case "exit", "goto", "gosub", "resume", "on", "return": Exit Function
        End Select
    Else
        Select Case first
        Case "type", "enum": after = IIf(first = "type", "ChecksOne As Long" & vbCrLf & "End Type", "ChecksOne" & vbCrLf & "End Enum")
        Case "dim", "const", "declare", "option", "event", "implements", "withevents":
        Case Else: Exit Function          ' (a member of a Type or Enum)
        End Select
        If Left$(w2, 11) = "option base" Then Exit Function
    End If
    Set sm = New SourceModule
    sm.FileName = "?"
    sm.ModuleName = "LineCheck"
    sm.SymbolName = "LineCheck"
    sm.IsClass = Not (first = "type" Or first = "const" Or first = "declare" Or first = "enum")
    Set d = New Diagnostics
    Set consts = New CondTable
    Set lx = New Lexer
    On Error GoTo Quiet
    lx.Tokenize sm, before & Text & vbCrLf & after & vbCrLf, d, consts
    If d.Count = 0 Then
        Set ps = New Parser
        ps.ParseModule sm, d
    End If
    If d.Count > 0 Then
        LineProblem = d.Item(0)
        p = InStr(LineProblem, "error: ")
        If p > 0 Then LineProblem = Mid$(LineProblem, p + 7)
        ' (blocks that begin or end on other lines are not looked at)
        If InStr(LineProblem, " without ") > 0 Then LineProblem = ""
    End If
Quiet:
End Function

' "... End Sub" at the end of the line: the whole procedure stands on it.
Public Function EndsProc(ByVal Text As String) As Boolean
    Dim p() As Piece, k As Long
    k = Pieces(Text, p) - 1
    If k < 1 Then Exit Function
    If p(k).Kind = PC_COMMENT Then k = k - 1
    If k < 1 Then Exit Function
    Select Case LCase$(Mid$(Text, p(k).At, p(k).Size))
    Case "sub", "function", "property": EndsProc = (LCase$(Mid$(Text, p(k - 1).At, p(k - 1).Size)) = "end")
    End Select
End Function

Private Function LastWord(ByVal Text As String) As String
    Dim p() As Piece, n As Long, k As Long
    Text = Mid$(Text, InStrRev(Text, vbCrLf) + 2)
    n = Pieces(Text, p)
    For k = n - 1 To 0 Step -1
        If p(k).Kind <> PC_COMMENT Then LastWord = LCase$(Mid$(Text, p(k).At, p(k).Size)): Exit Function
    Next
End Function
