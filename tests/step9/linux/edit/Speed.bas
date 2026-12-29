Attribute VB_Name = "Speed"
Option Explicit
' Speed letters: how long things take in a big text, Windows' control and ours (milliseconds)
Private Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private mClass As String

Sub Main()
    Dim s As String, i As Long, n As Long, c As Variant, one As String
    PlayStart
    n = Command$
    For i = 0 To 99
        one = one & Left$("Line " & i & " with some words of text, more or less, to look like a text", 20 + (i * 7) Mod 45) & vbCrLf
    Next
    s = Space$(n)
    For i = 1 To n - Len(one) Step Len(one): Mid$(s, i) = one: Next
    For Each c In Array("EDIT", "UBE.Edit")
        mClass = c
        Console.WriteLine mClass & ", no wrapping"
        Run "make 3000C4 0 400 300 1 x", s
        Console.WriteLine mClass & ", wrapping"
        Run "make 200044 0 400 300 1 x", s
        If n <= 2000000 Then
            Console.WriteLine mClass & ", one line"
            Run "make 80 0 400 25 1 x", Replace(s, vbCrLf, "--")
        End If
    Next
End Sub

Private Sub Run(ByVal Make As String, ByVal Text As String)
    Dim t As String
    PlayQuiet mClass, Make
    PlayQuiet mClass, "f 1"
    PlayQuiet mClass, "m C5 0 0"
    Take "set text", 1, 12, 0, StrPtr(Text)
    t = String$(Len(Text) + 1, "x")
    Take "get text", 5, 13, Len(t), StrPtr(t)
    Take "length", 1000, 14, 0, 0
    Take "type at the start", 50, 258, 65, 1
    Take "select the end", 1, 177, Len(Text), Len(Text)
    Take "type at the end", 50, 258, 65, 1
    Take "line breaks at the end", 20, 258, 13, 1
    Take "select the start", 1, 177, 0, 0
    Take "line breaks at the start", 20, 258, 13, 1
    Take "undo", 1, 199, 0, 0
    Take "line of a place", 1000, 201, Len(Text) \ 2, 0
    Take "place of a line", 1000, 187, 1000, 0
    Take "place in the window", 1000, 214, 10, 0
    Take "scroll by pages", 100, 277, 3, 0
    Take "scroll by rows", 100, 277, 1, 0
    Take "to the end", 1, 277, 7, 0
    Take "keys up", 50, 256, 38, 1
    Take "select all, delete", 1, 177, 0, -1
    Take "delete", 1, 258, 8, 1
    Take "bring back", 1, 199, 0, 0
End Sub

Private Sub Take(ByVal What As String, ByVal Times As Long, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim i As Long, t As Double
    t = Timer
    For i = 1 To Times
        ProbeW.SendMessageW PlayWnd, Msg, W, L
        UpdateWindow PlayWnd
    Next
    t = Timer - t
    Console.WriteLine "  " & Left$(What & Space$(26), 26) & Format$(t / Times * 1000, "0.000")
End Sub
