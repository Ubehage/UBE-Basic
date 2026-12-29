Attribute VB_Name = "DesktopData"
' What MsgBox, InputBox, AppActivate and SendKeys do alike on every system (vb6-lang/14-interaction-info-errors.md). Desktop.bas of win-lib and
' lin-lib have the rest; SysKeys.bas there knows the keyboard. Only std-lib sees these names.
Option Explicit

' ---------------------------------------------------------------- MsgBox and InputBox

Public Const NOWHERE As LongLong = -9223372036854775807^      ' InputBox's place when none is given

' A value with an impossible part counts as 0.
Public Function BoxStyle(ByVal Buttons As Long) As Long
    If (Buttons And 15) <= 5 And (Buttons And 240) <= 64 And (Buttons And 3840) <= 768 Then BoxStyle = Buttons
End Function

' HelpFile and Context come together or not at all.
Public Sub HelpArgs(HelpFile As Variant, Context As Variant, ByRef File As String, ByRef Topic As LongLong)
    If IsMissing(HelpFile) <> IsMissing(Context) Then RaiseNumber 5
    If IsMissing(HelpFile) Then Exit Sub
    File = HelpFile
    Topic = Context
End Sub

' What a program made for unattended use gets for the buttons of a box, whatever the default one (VB6's own answers).
Public Function UnattendedAnswer(ByVal Style As Long) As Long
    Select Case Style
    Case vbOKCancel, vbYesNo, vbRetryCancel: UnattendedAnswer = 6
    Case vbAbortRetryIgnore, vbYesNoCancel: UnattendedAnswer = 5
    End Select
End Function

' ---------------------------------------------------------------- AppActivate

' The windows of the desktop, the front one first.
Public Type WindowList
    Count As LongLong
    Data As LongLong                               ' where the handles go: Items(0)
    Items() As LongLong
    Titles() As String                             ' in capitals, when a title is looked for
    Ids() As Long                                  ' the processes, when a process is
    Usable() As Boolean                            ' it can be seen and is not disabled
End Type

' What AppActivate was given: a title in capitals, or a process.
Public Sub WindowWanted(Title As Variant, ByRef Name As String, ByRef Id As Long)
    If VarType(Title) = vbString Then
        Name = UCase$(Title)
        If Name = "" Then RaiseNumber 5
    Else
        Id = Title
    End If
End Sub

' The number of the window with this title (else the first that starts with it, else the first that ends with it), or of a window of this
' process. Each way first among the windows that can be used at once, then among all. Error 5 when there is none.
Public Function FindWindow(ByRef List As WindowList, ByVal Name As String, ByVal Id As Long) As LongLong
    Dim pass As Long, k As LongLong, found As Boolean
    For pass = 0 To 5
        For k = 0 To List.Count - 1
            If pass Mod 2 = 1 Or List.Usable(k) Then
                If Name = "" Then
                    found = (List.Ids(k) = Id)
                Else
                    Select Case pass \ 2
                    Case 0: found = (List.Titles(k) = Name)
                    Case 1: found = (Left$(List.Titles(k), Len(Name)) = Name)
                    Case 2: found = (Right$(List.Titles(k), Len(Name)) = Name)
                    End Select
                End If
                If found Then FindWindow = k: Exit Function
            End If
        Next
    Next
    RaiseNumber 5
End Function

' ---------------------------------------------------------------- SendKeys

Private Const NEXT_KEY As Long = 10                 ' a modifier that is let go after the next key; 1 to 3: after that group
Private Const KEY_NAMES As String = "|ENTER 13|TAB 9|ESC 27|ESCAPE 27|HOME 36|END 35|LEFT 37|RIGHT 39|UP 38|DOWN 40|PGUP 33|PGDN 34|" & _
    "NUMLOCK 144|SCROLLLOCK 145|PRTSC 44|BREAK 3|BACKSPACE 8|BKSP 8|BS 8|CLEAR 12|CAPSLOCK 20|INSERT 45|INS 45|DEL 46|DELETE 46|" & _
    "HELP 47|F1 112|F2 113|F3 114|F4 115|F5 116|F6 117|F7 118|F8 119|F9 120|F10 121|F11 122|F12 123|F13 124|F14 125|F15 126|F16 127|"
Private Const JAPANESE_NAMES As String = "|KANA 21|KANJI 25|CONVERT 28|NONCONVERT 29|ACCEPT 30|MODECHANGE 31|"
Private Const KOREAN_NAMES As String = "|HANGEUL 21|JUNJA 23|HANJA 25|FINAL 24|"

Public Const KEY_UP As Long = 65536
Public Const KEY_CHAR As Long = 131072

Public Type KeyList
    Count As LongLong
    Keys() As Long                                 ' a key, + KEY_UP; or KEY_CHAR + a character. A key is Windows' virtual key or one of SysCharKey's
    Held(0 To 2) As Long                           ' Shift, Ctrl, Alt: 0 up, NEXT_KEY, or the group it is held for
    Layout As LongLong                             ' the keyboard in use (SysKeys)
End Type

' The keys that a text of SendKeys means: + Shift, ^ Ctrl, % Alt (for one key or a group in parentheses), ~ Enter, {NAME}, {NAME count},
' {c} for a character with a meaning. Every fault in the text is error 5. Q.Layout is known already.
Public Sub KeysOf(Text As String, ByRef Q As KeyList)
    Dim i As LongLong, j As LongLong, n As LongLong, c As String, k As Long, depth As Long, name As String, times As Long, vk As Long
    ReDim Q.Keys(0 To 63)
    n = Len(Text)
    i = 1
    Do While i <= n
        c = Mid$(Text, i, 1)
        Select Case c
        Case "+", "^", "%"
            k = InStr(1, "+^%", c) - 1
            If Q.Held(k) <> 0 Then RaiseNumber 5
            Hold Q, k
        Case "("
            depth = depth + 1
            If depth > 3 Then RaiseNumber 5
            For k = 0 To 2
                If Q.Held(k) = NEXT_KEY Then Q.Held(k) = depth
            Next
        Case ")"
            If depth = 0 Then RaiseNumber 5
            LetGo Q, depth
            depth = depth - 1
        Case "~"
            PressKey Q, 13, 1
        Case "}"
            RaiseNumber 5
        Case "{"
            j = i + 1
            If Mid$(Text, j, 1) = "}" Then j = j + 1
            j = InStr(j, Text, "}")
            If j = 0 Then RaiseNumber 5
            name = Mid$(Text, i + 1, j - i - 1)
            times = 1
            k = InStr(2, name, " ")
            If k > 0 Then times = CountOf(Mid$(name, k + 1)): name = Left$(name, k - 1)
            If Len(name) = 1 Then
                PressChar Q, name, times
            Else
                vk = KeyNamed(name)
                If vk > 0 Then PressKey Q, vk, times
            End If
            i = j
        Case Else
            PressChar Q, c, 1
        End Select
        i = i + 1
    Loop
    If depth > 0 Then RaiseNumber 5
    LetGo Q, NEXT_KEY
End Sub

Private Function CountOf(ByVal Digits As String) As Long
    Dim i As LongLong, u As Long
    Digits = LTrim$(Digits)
    If Digits = "" Then RaiseNumber 5
    For i = 1 To Len(Digits)
        u = AscW(Mid$(Digits, i, 1))
        If u < 48 Or u > 57 Then RaiseNumber 5
        CountOf = CountOf * 10 + u - 48
        If CountOf >= 8176 Then RaiseNumber 5
    Next
End Function

' The virtual key; 0 for one that only a Japanese or Korean keyboard has, elsewhere.
Private Function KeyNamed(ByVal Name As String) As Long
    Dim tongue As Long
    Name = UCase$(Name)
    If InStr(1, Name, "|") > 0 Or InStr(1, Name, " ") > 0 Or Name = "" Then RaiseNumber 5
    KeyNamed = KeyIn(KEY_NAMES, Name)
    If KeyNamed <> 0 Then Exit Function
    tongue = SysKeyTongue()
    KeyNamed = KeyIn(JAPANESE_NAMES, Name)
    If KeyNamed <> 0 Then
        If tongue <> 17 Then KeyNamed = 0
        Exit Function
    End If
    KeyNamed = KeyIn(KOREAN_NAMES, Name)
    If KeyNamed = 0 Then RaiseNumber 5
    If tongue <> 18 Then KeyNamed = 0
End Function

Private Function KeyIn(Names As String, Name As String) As Long
    Dim i As LongLong
    i = InStr(1, Names, "|" & Name & " ")
    If i > 0 Then KeyIn = Val(Mid$(Names, i + Len(Name) + 2, 3))
End Function

Private Sub Add(ByRef Q As KeyList, ByVal Key As Long)
    If Q.Count > UBound(Q.Keys) Then ReDim Preserve Q.Keys(0 To Q.Count * 2)
    Q.Keys(Q.Count) = Key
    Q.Count = Q.Count + 1
End Sub

Private Sub Hold(ByRef Q As KeyList, ByVal Which As Long)
    Add Q, 16 + Which                              ' VK_SHIFT, VK_CONTROL, VK_MENU
    Q.Held(Which) = NEXT_KEY
End Sub

' Lets go of the modifiers held for that reason.
Private Sub LetGo(ByRef Q As KeyList, ByVal Reason As Long)
    Dim k As Long
    For k = 0 To 2
        If Q.Held(k) = Reason Then Add Q, (16 + k) Or KEY_UP: Q.Held(k) = 0
    Next
End Sub

Private Sub PressKey(ByRef Q As KeyList, ByVal Key As Long, ByVal Times As Long)
    Dim k As Long
    For k = 1 To Times
        Add Q, Key
        Add Q, Key Or KEY_UP
    Next
    LetGo Q, NEXT_KEY
End Sub

' The key that gives the character on the keyboard in use; one without a key goes as the character itself.
Private Sub PressChar(ByRef Q As KeyList, ByVal C As String, ByVal Times As Long)
    Dim key As Long, held As Long, k As Long, u As Long
    u = AscW(C) And 65535
    key = SysCharKey(u, Q.Layout, held)
    If key = 0 Then
        For k = 1 To Times
            Add Q, KEY_CHAR + u
        Next
        LetGo Q, NEXT_KEY
    Else
        For k = 0 To 2
            If (held And 2 ^ k) <> 0 And Q.Held(k) = 0 Then Hold Q, k
        Next
        PressKey Q, key, Times
    End If
End Sub
