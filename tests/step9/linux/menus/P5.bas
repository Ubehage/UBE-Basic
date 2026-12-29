Attribute VB_Name = "P5"
Option Explicit
Option Console
Const M0 = "D=Entry 1|Entry 2|Entry 3|Entry 4|Entry 5|Entry 6|Entry 7|Entry 8|Entry 9|Entry 10|Entry 11|Entry 12|Entry 13|Entry 14|Entry 15|Entry 16|Entry 17|Entry 18|Entry 19|Entry 20|Entry 21|Entry 22|Entry 23|Entry 24|Entry 25|Entry 26|Entry 27|Entry 28|Entry 29|Entry 30|Entry 31|Entry 32|Entry 33|Entry 34|Entry 35|Entry 36|Entry 37|Entry 38|Entry 39|Entry 40|Entry 41|Entry 42|Entry 43|Entry 44|Entry 45|Entry 46|Entry 47|Entry 48|Entry 49|Entry 50|Entry 51|Entry 52|Entry 53|Entry 54|Entry 55|Entry 56|Entry 57|Entry 58|Entry 59|Entry 60"
Const M1 = M0 & vbLf & "E=x|y~>D" & vbLf & "A=Item 1|Item 2|Item 3|Item 4|Item 5|Item 6|Item 7~g|Item 8|Item 9~>D|Item 10|Item 11|Item 12|Item 13|Item 14~g|Item 15|Item 16|Item 17|Item 18~>D|Item 19|Item 20|Item 21~g|Item 22|Item 23|Item 24|Item 25|Item 26|Item 27~>D|Item 28~g|Item 29|Item 30|Item 31|Item 32|Item 33|Item 34|Item 35~g|Item 36~>D|Item 37|Item 38|Item 39|Item 40|Item 41|Item 42~g|Item 43|Item 44|Item 45~>D|Item 46|Item 47|Item 48|Item 49~g|Item 50|Item 51|Item 52|Item 53|Item 54~>D|Item 55|Item 56~g|Item 57|Item 58|Item 59|Item 60|Item 61|Item 62|Item 63~>D|Item 64|Item 65|Item 66|Item 67|Item 68|Item 69|Item 70~g" & vbLf & "C=L1|L2|L3|L4|-|L6|L7|L8|L9|L10|L11|L12|L13|L14|L15|L16|L17|L18|L19|L20|L21|L22|L23|L24|L25|L26|L27|L28|L29|L30|L31|L32|L33|L34|L35|L36|L37|L38|L39|L40|L41|L42|L43|L44|L45|L46|L47|L48|L49|L50|L51|L52|L53|L54|L55|L56|L57|L58" & vbLf & "B=Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|Mid|End" & vbLf & "F=more~>B" & vbLf & "bar=Long~>A|Two~>C|Three~>D|Four~>B"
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
