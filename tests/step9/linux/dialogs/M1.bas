Attribute VB_Name = "M1"
' Boxes for the tests: M1 kind values... ; writes the answer.
Option Explicit
Option Console
Sub Main()
    Dim a() As String, r As Long, s As String, t As String, i As Long
    Console.Show
    a = Split(Command$, "/")
    If UBound(a) < 0 Then ReDim a(0)
    Select Case a(0)
    Case "": r = MsgBox("Measuring run: this box closes itself.", vbYesNoCancel + vbExclamation, "MsgBox m46")
    Case "s": r = MsgBox("Style " & a(1) & "?", Val(a(1)), "Styles")
    Case "h": r = MsgBox("With help", Val(a(1)), "Help", "/usr/share/nothing.html", 5)
    Case "long"
        For i = 1 To Val(a(1)): t = t & "word" & i & IIf(i Mod 7 = 0, ", ", " "): Next
        r = MsgBox(t, Val(a(2)), "A long text")
    Case "lines"
        For i = 1 To Val(a(1)): t = t & "Line " & i & vbCrLf: Next
        r = MsgBox(t & "the end", vbInformation, "Lines")
    Case "one": r = MsgBox(String$(Val(a(1)), "W"), 0, "One word")
    Case "none": r = MsgBox("", 0, "")
    Case "title": r = MsgBox("p", 0, "A title that is much longer than the text of the box, as it can happen")
    Case "app": r = MsgBox("no title, " & ChrW$(&H20AC) & vbTab & "tab && amp & " & ChrW$(&H65E5) & ChrW$(&H672C))
    Case "input", "inpos", "inhelp"
        If a(0) = "input" Then s = InputBox("Prompt line one of the measuring run, long enough to wrap onto a second line of the box.", "Title m46", "default text")
        If a(0) = "inpos" Then s = InputBox("p", , , 1500, 3000)
        If a(0) = "inhelp" Then s = InputBox("p" & vbLf & "q", "t", "abc", , , "/usr/share/nothing.html", 5)
        Console.WriteLine "[" & s & "] null " & (StrPtr(s) = 0)
        Exit Sub
    End Select
    Console.WriteLine "answer " & r
End Sub
