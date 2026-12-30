Attribute VB_Name = "TextsMain"
' Hebrew, Arabic and Latin text in controls with RightToLeft: where the caret goes and what the mouse meets (README.md of the folder above).
' With the argument "show" the form stays on the screen for 12 seconds instead.
Option Explicit
#If Win32 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal Wnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal How As Long) As Long
#End If

' Where the caret of a text box is after each of its Count keys Vk.
Private Function Walk(ByVal Which As Long, ByVal From As Long, ByVal Vk As Long, ByVal Count As Long, Optional ByVal With1 As Long) As String
    Dim i As Long
    Texts.T(Which).SetFocus
    Texts.T(Which).SelStart = From
    For i = 1 To Count
        KeyPress Vk, With1
        DoEvents
        Walk = Walk & " " & Texts.T(Which).SelStart
        If With1 = 16 Then Walk = Walk & "+" & Texts.T(Which).SelLength
    Next
End Function

' Where it is after clicks on the cells of the text from the left, each one letter wide; First: the left side of the first, in pixels.
Private Function Clicks(ByVal Which As Long, ByVal First As Long, ByVal Count As Long) As String
    Dim i As Long, c As Object, x As Long, y As Long
    Set c = Texts.T(Which)
    x = (Texts.Left + (Texts.Width - Texts.ScaleWidth) \ 2 + c.Left) \ 15
    y = (Texts.Top + Texts.Height - Texts.ScaleHeight - (Texts.Width - Texts.ScaleWidth) \ 2 + c.Top) \ 15 + 10
    For i = 0 To Count - 1
        ClickAt 1, x + First + i * 8 + 2, y
        DoEvents
        Clicks = Clicks & " " & c.SelStart
    Next
End Function

Private Function Picks(ByVal L As Object) As String
    Dim i As Long, x As Long, y As Long
    x = (Texts.Left + (Texts.Width - Texts.ScaleWidth) \ 2 + L.Left) \ 15
    y = (Texts.Top + Texts.Height - Texts.ScaleHeight - (Texts.Width - Texts.ScaleWidth) \ 2 + L.Top) \ 15 + 26
    For i = 150 To 20 Step -40
        ClickAt 1, x + i, y
        DoEvents
        Picks = Picks & " " & L.ListIndex
    Next
End Function

Sub Main()
    Dim i As Long, t As Single
    Console.Show
    Texts.Show
    DoEvents
    Pause 700
    DoEvents
#If Win32 Then
    SetWindowPos Texts.hWnd, -1, 0, 0, 0, 0, 3                   ' in front of the console
#End If
    ClickAt 1, (Texts.Left + 3000) \ 15, Texts.Top \ 15 + 14
    DoEvents
    If Command$ = "show" Then
        Texts.T(1).SetFocus: Texts.T(1).SelStart = 2: Texts.T(1).SelLength = 5
        t = Timer
        Do While Timer < t + 6: DoEvents: Pause 10: Loop
        Texts.T(5).SetFocus: Texts.T(5).SelStart = 3: Texts.T(5).SelLength = 14
        Do While Timer < t + 12: DoEvents: Pause 10: Loop
        Unload Texts
        Exit Sub
    End If
    For i = 0 To 3
        Console.WriteLine "box " & i & " Left:" & Walk(i, 0, 37, 13) & "  Right:" & Walk(i, Len(Texts.T(i).Text), 39, 13)
        Console.WriteLine "  Shift+Left:" & Walk(i, 5, 37, 3, 16) & "  Shift+Right:" & Walk(i, 5, 39, 3, 16)
        Console.WriteLine "  Ctrl+Left:" & Walk(i, 0, 37, 4, 17) & "  Ctrl+Right:" & Walk(i, Len(Texts.T(i).Text), 39, 4, 17)
    Next
    Console.WriteLine "too wide, Left:" & Walk(4, 0, 37, 34)
    Console.WriteLine "lines, Down:" & Walk(5, 2, 40, 5) & "  Up:" & Walk(5, 40, 38, 5) & "  Left:" & Walk(5, 5, 37, 9)
    Console.WriteLine "clicks:" & Clicks(0, 3, 13)
    Console.WriteLine "clicks:" & Clicks(2, 3, 13)
    Console.WriteLine "columns:" & Picks(Texts.Lc)
    Texts.Lc.SetFocus: Texts.Lc.ListIndex = 0
    KeyPress 37: DoEvents: Console.WriteLine "Left " & Texts.Lc.ListIndex
    KeyPress 39: DoEvents: Console.WriteLine "Right " & Texts.Lc.ListIndex
    Unload Texts
    Console.WriteLine "end"
End Sub
