Attribute VB_Name = "P6"
Option Explicit
Option Console
Const M1 = "A=&Restore~gp09|&Move|&Size|Mi&nimize~p11|Ma&ximize~p10|-|&Close^Ctrl+F4~dp08|-|Nex&t^Ctrl+F6" & vbLf & "bar=&File~>A"
Const M2 = "A=&Restore~p09|Mi&nimize~p11g|Ma&ximize~p10g|&Close^Alt+F4~p08g" & vbLf & "bar=&File~>A"
Sub Main()
    Dim f As String, s As String, a() As String
    a = Split(Command$ & " 0  ", " ")
    MenuStart "out/p6.txt", Val(a(1))
    MenuBench.mTrace = Len(Trim$(a(2))) > 0
    Open a(0) For Input As #5
    Do Until EOF(5)
        Line Input #5, s
        a = Split(s, "|")
        ReDim Preserve a(0 To 3)
        If a(3) = "" Then a(3) = "100,100,400,300"
        If a(2) <> "" Then MenuBench.Compare a(0), IIf(Left$(a(0), 1) = "2", M2, M1), a(1), a(2), a(3)
    Loop
    MenuEnd
End Sub
