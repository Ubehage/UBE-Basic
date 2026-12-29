Attribute VB_Name = "Touch1"
' Fingers on a form and its controls. Only in a virtual machine.
Option Explicit

Public Lock1 As New Mutex
Public Told As String
Private mLast As String
Public IsOver As Boolean
Public Takes As Boolean
Public X0 As Long, Y0 As Long

Sub Main()
    Dim t As Thread
    Console.Show
    FTouch.Show
    Pump 1000
    X0 = FTouch.Left \ 15 + (FTouch.Width - FTouch.ScaleWidth) \ 30
    Y0 = FTouch.Top \ 15 + (FTouch.Height - FTouch.ScaleHeight) \ 15 - (FTouch.Width - FTouch.ScaleWidth) \ 30
    Set t = CallNew Drive
    Do Until IsOver
        DoEvents
        Pause 5
    Loop
    t.Wait
    Unload FTouch
End Sub

Public Sub Pump(ByVal ms As Long)
    Dim t As Double
    t = Timer
    Do
        DoEvents
        Pause 5
    Loop While (Timer - t) * 1000 < ms
End Sub

Public Sub Ev(ByVal What As String)
    SyncLock Lock1
        If What <> mLast Then Told = Told & " " & What
        mLast = What
    End SyncLock
End Sub

Private Sub Tell(ByVal What As String, Optional ByVal Wait1 As Long = 600)
    Pause Wait1
    SyncLock Lock1
        Console.WriteLine What & ":" & Told
        Told = "": mLast = ""
    End SyncLock
End Sub

Private Sub Tap(ByVal X As Long, ByVal Y As Long)
    Fingers 1, 0, X0 + X, Y0 + Y
    Fingers 1, 2, X0 + X, Y0 + Y
End Sub

Private Sub Drive()
    Dim i As Long, a As Double, r As Double
    Pause 300: Told = "": mLast = ""
    Takes = True
    Tap 200, 150: Tell "tap on the form"
    Tap 40, 20: Tell "tap on the label"
    Tap 40, 60: Tell "tap on the text box"
    Tap 40, 100: Tell "tap on the button, which does not take it"
    Fingers 1, 0, X0 + 200, Y0 + 150
    For i = 1 To 5: Fingers 1, 1, X0 + 200 + i * 20, Y0 + 150: Next
    Fingers 1, 2, 0, 0: Tell "a finger that moves"
    Fingers 1, 0, X0 + 40, Y0 + 20
    Fingers 1, 1, X0 + 200, Y0 + 150
    Fingers 1, 2, 0, 0: Tell "from the label to the form"
    Fingers 3, 0, X0 + 160, Y0 + 60, X0 + 240, Y0 + 60
    Fingers 3, 1, X0 + 150, Y0 + 80, X0 + 250, Y0 + 80
    Fingers 1, 2, 0, 0
    Fingers 2, 2, 0, 0: Tell "two fingers"
    Takes = False
    Tap 200, 150: Tell "tap on the form, not taken"
    Tap 40, 60: Tell "tap on the text box, not taken"
    Fingers 1, 0, X0 + 200, Y0 + 150
    For i = 1 To 5: Fingers 1, 1, X0 + 200 + i * 20, Y0 + 150: Next
    Fingers 1, 2, 0, 0: Tell "a finger that moves, not taken"
    Fingers 3, 0, X0 + 180, Y0 + 100, X0 + 220, Y0 + 100
    For i = 1 To 12: Fingers 3, 1, X0 + 180 - i * 6, Y0 + 100, X0 + 220 + i * 6, Y0 + 100: Next
    Fingers 3, 2, 0, 0, 0, 0: Tell "spread"
    Console.WriteLine "  in all " & Format$(FTouch.Factor, "0.0") & " and " & Format$(FTouch.Turned, "0") & " degrees"
    FTouch.Factor = 1: FTouch.Turned = 0
    Fingers 3, 0, X0 + 140, Y0 + 100, X0 + 260, Y0 + 100
    For i = 1 To 15
        a = i * 3 * 3.14159265 / 180
        Fingers 3, 1, X0 + 200 - 60 * Cos(a), Y0 + 100 - 60 * Sin(a), X0 + 200 + 60 * Cos(a), Y0 + 100 + 60 * Sin(a)
    Next
    Fingers 3, 2, 0, 0, 0, 0: Tell "turned by 45 degrees with the clock"
    Console.WriteLine "  in all " & Format$(FTouch.Factor, "0.0") & " and " & Format$(FTouch.Turned, "0") & " degrees"
    Tap 200, 150: Tell "tap on the form again"
    Takes = True
    PenDoes 3, X0 + 190, Y0 + 140, 0: Tell "the pen comes near"
    PenDoes 0, X0 + 200, Y0 + 150, 0.5
    PenDoes 1, X0 + 220, Y0 + 150, 0.75
    PenDoes 2, X0 + 220, Y0 + 150, 0: Tell "pen on the form"
    Takes = False
    PenDoes 0, X0 + 200, Y0 + 150, 0.5
    PenDoes 1, X0 + 220, Y0 + 150, 0.75
    PenDoes 2, X0 + 220, Y0 + 150, 0: Tell "pen on the form, not taken"
    PenDoes 1, X0 + 40, Y0 + 100, 0
    PenDoes 0, X0 + 40, Y0 + 100, 0.5
    PenDoes 2, X0 + 40, Y0 + 100, 0: Tell "pen on the button"
    PenDoes 1, X0 + 200, Y0 + 100, 0
    PenDoes 4, X0 + 200, Y0 + 100, 0: Tell "the pen goes away"
    #If Linux Then
    FTouch.Factor = 1: FTouch.Turned = 0
    PadDoes 0, 400, 500, 600, 500
    For i = 1 To 15: PadDoes 1, 400 - i * 20, 500, 600 + i * 20, 500: Next
    PadDoes 2, 0, 0, 0, 0: Tell "spread on the touchpad"
    Console.WriteLine "  in all " & Format$(FTouch.Factor, "0.0") & " and " & Format$(FTouch.Turned, "0") & " degrees"
    #End If
    IsOver = True
End Sub
