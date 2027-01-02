Attribute VB_Name = "Focus"
' Where the focus goes and who gets the keys: an open list of a combo box, Enter and Esc with a Default and a Cancel button, Shift+Tab out of a picture box, and what asks
' Validate. The same keys go to a form of UBE's own controls and to one of GTK; focus.txt (expected-focus.txt) has what came of each, once where both say the same.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
#End If

Private mSaid(0 To 1, 0 To 299) As String
Private mCount As Long
Private mSet As Long                  ' 0 the ordinary form, 1 that of GTK
Private mEvents As String
Private F As Object

Public Sub Note(ByVal What As String)
    mEvents = mEvents & ", " & What
End Sub

Private Sub Turn(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds: DoEvents: Loop
End Sub

Private Sub Say(ByVal What As String)
    mSaid(mSet, mCount) = What
    mCount = mCount + 1
    mEvents = ""
End Sub

Private Sub After(ByVal What As String)
    Say "  " & What & ": " & F.ActiveControl.Name & " [" & F.Text1.Text & "] [" & Replace(F.Text2.Text, vbCrLf, "/") & "] " & F.Combo2.ListIndex & " " & F.Combo0.ListIndex & mEvents
End Sub

Private Sub K(ByVal Keys As String)
    SendKeys Keys, True: Turn 0.25
    After Keys
End Sub

' The program moves the focus. (A form of UBE's own tells LostFocus and GotFocus in the next DoEvents.)
Private Sub Goes(ByVal Box As Object)
    Box.SetFocus: Turn 0.05
    After Box.Name & ".SetFocus"
End Sub

' A new scene, from Box.
Private Sub Scene(ByVal What As String, ByVal Box As Object)
    F.Refuses = False
    F.Text1.SetFocus: Turn 0.1
    F.Text1.Text = "": F.Text2.Text = "": F.Check1.Value = 0
    F.Combo2.ListIndex = 0: F.Combo0.ListIndex = 0
    Box.SetFocus: Turn 0.1
    Say "-- " & What
End Sub

Private Sub Lists(ByVal Box As Object)
    Scene Box.Name & ": Enter and Esc close the list, the next one presses the button", Box
    K "{F4}": K "{DOWN}": K "{ENTER}": K "{ENTER}"
    K "{F4}": K "{DOWN}": K "{ESC}": K "{ESC}"
    K "{F4}": K "{ENTER}": K "{F4}": K "{ESC}"
    Scene Box.Name & ": the list closes when the focus goes", Box
    K "{F4}": K "{DOWN}": K "{TAB}": Goes F.Text1: K "x"
    Goes Box: K "{F4}": Goes F.Text2: K "y": K "%k": K "{ESC}"
    Goes Box: K "{F4}": K "%k": Goes F.Text1: K "x"
    Goes Box: K "{F4}": K "+{TAB}": Goes F.Text1: K "x"
    Goes Box: K "{F4}": Box.Enabled = False: Turn 0.05: After "Enabled": Box.Enabled = True: Goes F.Text1: K "x"
    Goes Box: K "{F4}": Box.Visible = False: Box.Visible = True: F.Text1.SetFocus: Turn 0.2: K "x"
End Sub

' (The list of drives of GTK opens with the space bar only.)
Private Sub Opens()
    SendKeys IIf(mSet = 0, "{F4}", " "), True: Turn 0.25
    After "open"
End Sub

Private Sub Scenes()
    Lists F.Combo2
    Lists F.Combo0
    Scene "the list of drives", F.Drive1
    Opens
    K "{ENTER}": Opens: K "{ESC}": Opens: Goes F.Text1: K "x"
    Scene "a picture box with controls in it", F.Text2
    K "+{TAB}": K "+{TAB}": K "+{TAB}": K "+{TAB}": K "{TAB}": K "{TAB}": K "{TAB}": K "{TAB}"
    Goes F.Command3
    Goes F.Picture1
    Goes F.Text3
    K "%i"
    Goes F.Picture1
    Goes F.Text1
    Scene "Validate that says yes", F.Text1
    K "{ENTER}": K "{ESC}": Goes F.Text2: Goes F.Text1: K "{TAB}": Goes F.Text1: K "%k"
    Scene "Validate that says no", F.Text1
    F.Refuses = True
    K "{ENTER}": K "{ESC}": K "{TAB}": K "%k"
    Goes F.Text2
    K "+{TAB}": Goes F.Combo2
    K "{F4}": K "{TAB}": K "{DOWN}": K "{ENTER}": K "{ENTER}"
    Scene "Enter in a text box with lines", F.Text2
    K "a": K "{ENTER}": K "b"
End Sub

' The mouse goes away: an open list of GTK chooses what is below it.
Private Sub MouseAway()
#If Win32 Then
    SetCursorPos 900, 600
#Else
    Dim d As LongPtr
    d = XOpenDisplay(0)
    XTestFakeMotionEvent d, -1, 900, 600, 0
    XCloseDisplay d
#End If
End Sub

Sub Main()
    Dim n As Integer, i As Long, only As String
    MouseAway
    n = FreeFile
    only = Command$
    Open "focus.txt" For Output As #n
    For mSet = 0 To 1
        If mSet = 0 Then Set F = FFocus Else Set F = GFocus
        mCount = 0
        F.Show
        For i = 1 To 3
            F.Combo2.AddItem Choose(i, "apple", "banana", "cherry"): F.Combo0.AddItem Choose(i, "one", "two", "three")
        Next
        Turn 0.7
        AppActivate F.Caption: Turn 0.3
        If only = "show" Then F.Combo2.SetFocus: K "{F4}": Turn 4: F.Text2.SetFocus: Turn 4 Else Scenes
        Unload F
        Turn 0.3
    Next
    If only <> "show" Then
        For i = 0 To mCount - 1
            If mSaid(0, i) = mSaid(1, i) Then Print #n, mSaid(0, i) Else Print #n, mSaid(0, i): Print #n, "  GTK: " & mSaid(1, i)
        Next
    End If
    Print #n, "-- the end"
    Close #n
End Sub
