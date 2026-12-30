Attribute VB_Name = "Wo"
Option Explicit
' Where Ctrl+arrow and the wrapping of a text box stop, for every text of three of some characters: Windows' own control and ours.
' The argument: more characters.
Private Declare Function GetCaretPos Lib "user32" (ByVal p As LongPtr) As Long
Private mLab(0 To 60) As String, mVal(0 To 60) As String, mN As Long
Private mText As String

Private Sub Note(ByVal Label As String, ByVal Value As String)
    mLab(mN) = Label: mVal(mN) = Value: mN = mN + 1
End Sub

Private Function Sm(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Sm = ProbeW.SendMessageW(PlayWnd, Msg, W, L)
End Function

Private Function CaretAt() As String
    Dim p(0 To 1) As Long
    GetCaretPos VarPtr(p(0))
    CaretAt = p(0) & IIf(p(1) <> 1 And p(1) <> 4, "/" & p(1), "")
End Function

Private Function SelNow() As String
    Dim a As Long, b As Long
    Sm &HB0, VarPtr(a), VarPtr(b)
    If a = b Then SelNow = a Else SelNow = a & "-" & b
End Function

Private Function Key(ByVal Line As String) As String
    Dim s As String, i As Long, n As Long
    n = Len(mText)
    For i = 0 To n
        Sm &HB1, i, i
        PlayQuiet mClass, Line
        s = s & " " & SelNow() & "@" & CaretAt()
    Next
    Key = s
End Function

Private mClass As String

' Style, Ex: hexadecimal. Two: also click and drag at two heights.
Private Function Stops(ByVal Class As String, ByVal T As String) As String
    Dim last As String, i As Long
    PlayQuiet Class, "make 80 0 200 22 4 " & Shown(T)
    PlayQuiet Class, "f 1"
    mText = T
    Sm &HB1, 0, 0
    For i = 1 To Len(T)
        PlayQuiet Class, "k 39 0 2"
        If SelNow() = last Then Exit For
        last = SelNow(): Stops = Stops & " " & last
    Next
End Function

Sub Main()
    Dim c As String, i As Long, j As Long, k As Long, t As String, w As String, o As String, n As Long
    PlayStart
    c = ChrW$(&H5D0) & ChrW$(&H628) & "a1" & IIf(Command$ = "", "-(.,/", Command$)
    For i = 1 To Len(c): For j = 1 To Len(c): For k = 1 To Len(c)
        t = Mid$(c, i, 1) & Mid$(c, j, 1) & Mid$(c, k, 1)
        w = Stops("EDIT", t): o = Stops("UBE.Edit", t): n = n + 1
        If w <> o Then Console.WriteLine Shown(t) & "  Windows" & w & "  ours" & o
    Next: Next: Next
    Console.WriteLine n & " texts"
End Sub
