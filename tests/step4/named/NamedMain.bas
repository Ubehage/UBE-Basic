Attribute VB_Name = "NamedMain"
Option Explicit
' Step 4: named arguments, Name:=value (01-language.md "Named arguments"). Worked out left to right, in
' the order written (owner 2026-12-10). Every check prints "ok name" or "FAIL name".

Private Type Pair
    X As Long
    Y As Long
End Type

Private Fails As Long

Sub Main(): Console.Show
    Dim s As String, w As Long, p As Pair, sh As New Shape, t As Thread
    Chk "all named", Thrice(C:=3, A:=1, B:=2), "1,2,3"
    Chk "position then name", Thrice(1, C:=3, B:=2), "1,2,3"
    Chk "case of the name", Thrice(1, b:=2, c:=3), "1,2,3"
    Order = ""
    s = Thrice(C:=Mark("c", 3), A:=Mark("a", 1), B:=Mark("b", 2))
    Chk "left to right", Order & " " & s, "cab 1,2,3"
    Chk "optional skipped", Opts(Last:="z"), "a|b|z"
    Chk "optional middle", Opts("x", Last:="z"), "x|b|z"
    Chk "left out then name", Opts(, Middle:="m"), "a|m|c"
    Chk "module name", NamedLib.Thrice(B:=5, A:=4, C:=6), "4,5,6"
    Bump Amount:=5, Target:=w
    Bump Target:=w, Amount:=2
    Chk "byref by name", w, "7"
    Call Bump(Amount:=1, Target:=w)
    Chk "call statement", w, "8"
    Swap Last:=p.Y, First:=p.X
    Chk "byref members", p.X & " " & p.Y, "2 1"
    Chk "method", sh.Area(Height:=3, Width:=4) & " " & sh.Area(Width:=5), "12 5"
    sh.Cell(Col:=2, Row:=3) = 9
    Chk "property let", sh.Cell(3, 2) & " " & sh.Cell(Col:=2, Row:=3), "9 9"
    Chk "string", String(Number:=3, Character:="xy") & String(Character:=65, Number:=2), "xxxAA"
    Order = ""
    s = String(Character:=Mark("c", 66), Number:=Mark("n", 2))
    Chk "string left to right", Order & " " & s, "cn BB"
    Chk "mid", Mid$(Start:=2, String:="hello", Length:=3) & Mid(String:="hello", Start:=4), "elllo"
    Chk "left right trim case", Left$(Length:=2, String:="abc") & Right(String:="abc", Length:=1) & Trim$(String:=" d ") & UCase(String:="e") & LCase$(String:="F"), "abcdEf"
    Chk "asc chr", Asc(String:="A") & " " & Chr$(CharCode:=66) & AscW(String:="C"), "65 B67"
    Chk "split join", Join(SourceArray:=Split(Expression:="a b c", Limit:=2), Delimiter:="+"), "a+b c"
    Chk "instrrev", InStrRev(StringMatch:="a", StringCheck:="banana"), "6"
    Chk "varptr", (VarPtr(Ptr:=w) = VarPtr(w)) & " " & (StrPtr(Ptr:=s) = StrPtr(s)), "True True"
    Chk "err.raise", RaiseNamed(), "7 me"
    Chk "replace", Replace(Expression:="a-b-c", Find:="-", Replace:="+", Count:=1), "a+b-c"
    Order = ""
    Set t = CallNew Store(C:=9, B:=8, A:=7)
    t.Wait
    Chk "callnew", Order, "7,8,9"
    Console.WriteLine "fails " & Fails
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub

Function Opts(Optional ByVal First As String = "a", Optional ByVal Middle As String = "b", _
    Optional ByVal Last As String = "c") As String
    Opts = First & "|" & Middle & "|" & Last
End Function

Sub Bump(Target As Long, ByVal Amount As Long)
    Target = Target + Amount
End Sub

Sub Swap(First As Long, Last As Long)
    First = 2
    Last = 1
End Sub

Function RaiseNamed() As String
    On Error Resume Next
    Err.Raise Source:="me", Number:=7
    RaiseNamed = Err.Number & " " & Err.Source
End Function
