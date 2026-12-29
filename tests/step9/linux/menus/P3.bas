Attribute VB_Name = "P3"
Option Explicit
Option Console
Const M1 = "A=One|-" & vbLf & "B=-|Only|-|-" & vbLf & "C=&Save|Some|Some more|&Last|Longer|Zero|Go" & vbLf & "E=&Ab~g|&Ac|&Ba|&Bc~g|&Da~g|&Db~g|Ea~g|Eb|F|&Fa~g" & vbLf & "D=Show|Some|S&end|Sit~>A|Cut|C&ut|Go|C&all" & vbLf & "bar=A~>A|B~>B|&C~>C|Copy|Zoom"
Const M2 = "S=1 a|2 b|3 c|4 d|5 e|6 f|7 g~c|8 h|9 i|10 j|11 k|-|12 l" & vbLf & "T=First|&Second|-|-|&Third~>S|S&econd|Last~>S" & vbLf & "bar=T~>T|S~>S|A long title that needs room~>T|Another &one~>S|One && more|Last~>T"
Sub Main()
    Dim f As String, s As String, a() As String
    a = Split(Command$ & " 0  ", " ")
    MenuStart "out/p.txt", Val(a(1))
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
