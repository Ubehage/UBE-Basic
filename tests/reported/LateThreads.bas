Attribute VB_Name = "LateThreads"
Option Explicit
Private Function Try1(ByVal t As Thread) As String
    On Error Resume Next
    t.Wait
    Try1 = Err.Number & " " & TypeName(t.Result) & " " & t.Result
End Function
Sub Main()
    Dim o As Object, v As Variant, w As CnWork, t As Thread, s As String, x As Variant, k As Long, list(20) As Thread
    Dim c As New Collection, e As Object
    Console.Show
    Set w = New CnWork: Set o = w: Set v = w
    Set t = CallNew o.Add(5): Console.WriteLine "1 " & Try1(t)
    Set t = CallNew v.Add(5, C:=7): Console.WriteLine "2 " & Try1(t)
    Set t = CallNew v.Add(5, , 1): Console.WriteLine "3 " & Try1(t)
    s = "abc": x = 5
    Set t = CallNew o.Put(s, x): Console.WriteLine "4 " & Try1(t)
    Console.WriteLine s & " " & x & " " & w.Seen
    Set t = CallNew o.Sum(1, 2.5, k): Console.WriteLine "5 " & Try1(t)
    Set t = CallNew o.Fail(1234): Console.WriteLine "6 " & Try1(t)
    Set t = CallNew o.Nix(1): Console.WriteLine "7 " & Try1(t)
    Set t = CallNew o.Add(): Console.WriteLine "8 " & Try1(t)
    Set t = CallNew o.Seen: Console.WriteLine "9 " & Try1(t)
    c.Add w
    Set t = CallNew c(1).Add(1, 1): Console.WriteLine "10 " & Try1(t)
    For k = 0 To 20: Set list(k) = CallNew v.Slow(k * 100000): Next
    For k = 0 To 20: list(k).Wait: s = list(k).Result: If s <> "done " & k * 100000 Then Console.WriteLine "BAD " & s
    Next
    With v
        Set t = CallNew .Add(2, 2): Console.WriteLine "11 " & Try1(t)
    End With
    On Error Resume Next
    CallNew e.Add(1): Console.WriteLine "12 " & Err.Number: Err.Clear
    x = Empty
    CallNew x.Add(1): Console.WriteLine "13 " & Err.Number: Err.Clear
    Set t = CallNew v.Slow(30000000)
    Set c = Nothing: Set w = Nothing: Set o = Nothing: Set v = Nothing
    Console.WriteLine "let go"
    Console.WriteLine "14 " & Try1(t)
    Set t = Nothing
    Console.WriteLine "end"
End Sub
