Attribute VB_Name = "RE"
Option Explicit
' What a text box does with Hebrew: places, caret, clicks, keys, pictures, for Windows' own control and for ours (compiled for Windows).
' RE show            the fixed samples, Windows' way (and where ours differs)
' RE fuzz seed n     random texts and styles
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
Private Sub Look(ByVal Class As String, ByVal Style As String, ByVal Ex As String, ByVal Wide As Long, ByVal High As Long, ByVal Font As Long, ByVal Text As String, ByVal Pic As String)
    Dim i As Long, n As Long, s As String, r As LongLong, last As String, t As String, k As Long, x As Long, y As Long
    mN = 0: mClass = Class
    PlayQuiet Class, "make " & Style & " " & Ex & " " & Wide & " " & High & " " & Font & " " & Shown(Text)
    PlayQuiet Class, "f 1"
    mText = Text: n = Len(Text)
    s = ""
    For i = 0 To n: r = Sm(&HD6, i, 0): s = s & " " & IIf(r = -1, "-", (r And 65535) & IIf((r \ 65536 And 65535) > 6, "/" & (r \ 65536 And 65535), "")): Next
    Note "places", s
    s = ""
    For i = 0 To n: Sm &HB1, i, i: s = s & " " & CaretAt(): Next
    Note "caret", s
    For y = 5 To High - 10 Step 16
        s = "": last = ""
        For x = 0 To Wide - 1
            r = Sm(&HD7, 0, x Or y * 65536^)
            t = IIf(r = -1, "-", (r And 65535) & IIf(y > 16, "/" & (r \ 65536 And 65535), ""))
            If t <> last Then s = s & " " & x & ":" & t: last = t
        Next
        Note "under" & y, s
        s = "": last = ""
        For x = 0 To Wide - 1
            Sm &H201, 1, x Or y * 65536^: Sm &H202, 0, x Or y * 65536^
            t = SelNow() & "@" & CaretAt()
            If t <> last Then s = s & " " & x & ":" & t: last = t
        Next
        Note "click" & y, s
        If High < 40 Then Exit For
    Next
    Note "right", Key("k 39 0 0")
    Note "left", Key("k 37 0 0")
    Note "home", Key("k 36 0 0")
    Note "end", Key("k 35 0 0")
    Note "ctrl-right", Key("k 39 0 2")
    Note "ctrl-left", Key("k 37 0 2")
    Note "shift-right", Key("k 39 0 1")
    Note "shift-left", Key("k 37 0 1")
    If High >= 40 Then Note "down", Key("k 40 0 0"): Note "up", Key("k 38 0 0")
    ' from the ends, one key after the other
    For k = 37 To 39 Step 2
        s = "": Sm &HB1, 0, 0
        For i = 0 To n + 1: PlayQuiet mClass, "k " & k & " 0 0": s = s & " " & SelNow() & "@" & CaretAt(): Next
        Note "from 0 key " & k, s
        s = "": Sm &HB1, n, n
        For i = 0 To n + 1: PlayQuiet mClass, "k " & k & " 0 0": s = s & " " & SelNow() & "@" & CaretAt(): Next
        Note "from " & n & " key " & k, s
        s = "": Sm &HB1, n \ 2, n \ 2
        For i = 0 To n + 1: PlayQuiet mClass, "k " & k & " 0 1": s = s & " " & SelNow() & "@" & CaretAt(): Next
        Note "shift from " & n \ 2 & " key " & k, s
    Next
    PlayQuiet Class, "f 0"
    Sm &HB1, 0, 0
    s = Hex$(Picture(False))
    If Pic <> "" Then PictureSave Pic & "0.bmp"
    PlayQuiet Class, "f 1"
    Sm &HB1, 1, n - 1
    s = s & " " & Hex$(Picture(False))
    If Pic <> "" Then PictureSave Pic & "1.bmp"
    Sm &HB1, n \ 3, n \ 2 + 1
    s = s & " " & Hex$(Picture(False))
    If Pic <> "" Then PictureSave Pic & "2.bmp"
    Note "pictures", s
End Sub

Private Sub Both(ByVal Name As String, ByVal Style As String, ByVal Ex As String, ByVal Wide As Long, ByVal High As Long, ByVal Font As Long, ByVal Text As String, ByVal Show As Boolean, ByRef Bad As Long)
    Dim lab(0 To 60) As String, them(0 To 60) As String, n As Long, i As Long, headed As Boolean
    Look "EDIT", Style, Ex, Wide, High, Font, Text, IIf(Show, "w" & Name & "_", "")
    n = mN
    For i = 0 To n - 1: lab(i) = mLab(i): them(i) = mVal(i): Next
    Look "UBE.Edit", Style, Ex, Wide, High, Font, Text, IIf(Show, "u" & Name & "_", "")
    For i = 0 To n - 1
        If Show Or them(i) <> mVal(i) Then
            If Not headed Then headed = True: Console.WriteLine "==== " & Name & " style " & Style & " ex " & Ex & " " & Wide & "x" & High & " font " & Font & " |" & Shown(Text) & "|"
            If them(i) = mVal(i) Then
                Console.WriteLine "  " & lab(i) & " (same):" & them(i)
            Else
                Console.WriteLine "  " & lab(i) & " Windows:" & them(i)
                Console.WriteLine "  " & lab(i) & "    ours:" & mVal(i)
            End If
        End If
    Next
    If headed Then Bad = Bad + 1
End Sub

Sub Main()
    Dim a() As String, bad As Long, i As Long, k As Long, n As Long, s As String, h As String, st As String, ex As String, many As Boolean, wide As Long
    a = Split(Command$ & "  ", " ")
    PlayStart
    h = ChrW$(&H5E9) & ChrW$(&H5DC) & ChrW$(&H5D5) & ChrW$(&H5DD)
    If a(0) = "show" Then
        Both "a", "80", "0", 200, 22, 4, h & " abc", True, bad
        Both "b", "80", "6000", 200, 22, 4, h & " abc", True, bad
        Both "c", "80", "6000", 200, 22, 4, "text one.", True, bad
        Both "d", "82", "6000", 200, 22, 4, "ab " & h & " 12.", True, bad
        Both "e", "4", "6200", 120, 60, 4, h & " abc." & vbCrLf & "one 12", True, bad
        Both "g", "80", "0", 70, 22, 4, h & " abc def " & h, False, bad
        Both "r1", "80", "1000", 200, 22, 4, h & " abc.", True, bad
        Both "r2", "44", "7000", 200, 60, 4, h & " abc." & vbCrLf & "x", True, bad
        Both "k0", "4", "0", 90, 60, 4, "ab" & vbCrLf & "cd" & vbCrLf & "ef" & vbCrLf & "gh" & vbCrLf & "ij", False, bad
        Both "h", "80", "6000", 70, 22, 4, h & " abc def " & h, True, bad
        Both "i", "80", "6000", 70, 22, 4, "a long text in Latin.", True, bad
        Both "k", "44", "6200", 90, 60, 4, h & vbTab & "abc" & vbCrLf & "ab" & vbTab & h & vbTab & "c", False, bad
        Both "m", "C0", "6000", 90, 60, 4, h & " abc def " & h & vbCrLf & "ab", True, bad
    Else
        Rnd -1: Randomize Val(a(1))
        For i = 1 To Val(a(2))
            n = 1 + Int(Rnd * 12): s = "": many = Rnd < 0.3
            For k = 1 To n
                Select Case Int(Rnd * 10)
                Case 0 To 3: s = s & ChrW$(&H5D0 + Int(Rnd * 27))
                Case 4, 5: s = s & Chr$(97 + Int(Rnd * 26))
                Case 6: s = s & Chr$(48 + Int(Rnd * 10))
                Case 7, 8: s = s & " "
                Case 9: If many And Rnd < 0.4 Then s = s & vbCrLf Else s = s & Mid$(".,()-", 1 + Int(Rnd * 5), 1)
                End Select
            Next
            st = Choose(1 + Int(Rnd * 4), "0", "0", "1", "2")
            If many Then st = IIf(Rnd < 0.5, "44", "C4"): If Rnd < 0.3 Then st = "46"
            If Not many Then st = "8" & st
            ex = IIf(Rnd < 0.5, "0", "6000")
            wide = IIf(Rnd < 0.5, 200, 50 + Int(Rnd * 40))
            Both "f" & i, st, ex, wide, IIf(many, 60, 22), Choose(1 + Int(Rnd * 4), 4, 4, 1, 3), s, False, bad
        Next
        Console.WriteLine "done " & Val(a(2)) & ", differ " & bad
    End If
End Sub
