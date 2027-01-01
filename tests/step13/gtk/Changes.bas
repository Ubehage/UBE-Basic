Attribute VB_Name = "Changes"
' What changes while a program runs: the theme, GTK's font, the size of texts, the size of a window; and what Show does not do. Changes writes changes.txt
' (expected-changes.txt). "show" and "dark" stay open for a picture, "live" stays open for 20 seconds, for changes of the desktop's settings.
Option Explicit
#If Win32 Then
Private Declare Function FindWindowW Lib "user32" (ByVal c As LongPtr, ByVal t As LongPtr) As LongPtr
Private Declare Function GetWindowRect Lib "user32" (ByVal w As LongPtr, ByVal r As LongPtr) As Long
Private Declare Function MoveWindow Lib "user32" (ByVal w As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal p As Long) As Long
#End If
Public Ticks As Long, Paints As Long, Resizes As Long, Loops As Boolean, LoopFrames As LongLong
Private mNotes As String

Public Sub Note(ByVal S As String)
    mNotes = mNotes & " " & S
End Sub

Public Sub Turn(ByVal S As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + S: DoEvents: Loop
End Sub

Private Sub Say(ByVal S As String)
    Open "changes.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

' A whole number (24) or a yes and no (20) of GTK's settings.
Private Sub PutSetting(ByVal Name As String, ByVal Kind As Long, ByVal Value As Long)
    AskGtk "set", Name, Kind, Value
End Sub

Private Function Setting(ByVal Name As String) As Long
    Setting = AskGtk("get", Name)
End Function

' As the user does it with the mouse: more by so many pixels.
Private Sub Grow(ByVal X As Long, ByVal Y As Long)
#If Win32 Then
    Dim r(0 To 3) As Long, w As LongPtr
    w = FindWindowW(0, StrPtr("Changes of GTK"))
    GetWindowRect w, VarPtr(r(0))
    MoveWindow w, r(0), r(1), r(2) - r(0) + X, r(3) - r(1) + Y, 1
#Else
    AskGtk "grow", , X, Y
#End If
End Sub

Private Function Dark(ByVal C As Long) As String
    If (C And 255) + (C \ 256 And 255) + (C \ 65536 And 255) < 384 Then Dark = "dark" Else Dark = "light"
End Function

' The colors of the background, and whether the text in Picture1 can be told from it.
Private Sub Colors(ByVal What As String)
    Dim x As Long, y As Long, b As Long, n As Long, other As Long
    b = GChange.Picture1.Point(2300, 1100)
    For y = 0 To 500 Step 15
        For x = 0 To 2000 Step 15
            If Dark(GChange.Picture1.Point(x, y)) <> Dark(b) Then other = other + 1
        Next
    Next
    Say What & ": form " & Dark(GChange.Point(5500, 4000)) & ", picture box " & Dark(b) & ", its text " & IIf(other > 30, "seen", "not seen") & _
        ", the red one " & IIf(GChange.Picture2.Point(300, 300) = 255, "red", "not red")
End Sub

Private Sub Sizes()
    Dim w As Long, h As Long, wide As Long, high As Long, dots As Long, a As Double
    dots = Setting("gtk-xft-dpi")
    w = GChange.Width: h = GChange.Label1.Width: wide = AskGtk("width"): high = AskGtk("height"): n0
    PutSetting "gtk-xft-dpi", 24, IIf(dots > 0, dots, 98304) * 1.5
    Turn 0.5
    a = AskGtk("width") / wide
    Say "Texts 1.5 times as large: the form in twips " & IIf(Abs(GChange.Width - w) < 30, "stays", "changes") & ", on the screen " & Replace(Format$(a, "0.0"), ",", ".") & _
        " times, the label in twips " & IIf(Abs(GChange.Label1.Width - h) < h / 10, "stays", "changes") & ", Resize came " & Resizes & " times"
    PutSetting "gtk-xft-dpi", 24, dots
    Turn 0.5
    Say "and back: " & IIf(Abs(AskGtk("width") - wide) < 2 And Abs(AskGtk("height") - high) < 2, "as before", "not as before")
End Sub
Private Sub n0()
    Resizes = 0: Paints = 0
End Sub

Private Sub Draw()
    GChange.Picture1.Print "drawn in memory"
    GChange.Picture1.Line (200, 500)-(1500, 1000)
    GChange.Picture2.Line (200, 500)-(1000, 1000)
End Sub

Sub Main()
    Dim i As Long, k As LongLong, h As Long
    If Dir$("changes.txt") <> "" Then Kill "changes.txt"
    GChange.Show
    Draw
    Select Case Command$
    Case "show": Turn 12: Unload GChange: Exit Sub
    Case "dark": PutSetting "gtk-application-prefer-dark-theme", 20, 1: Turn 12: Unload GChange: Exit Sub
    Case "live": Turn 20: Unload GChange: Exit Sub
    End Select
    AppActivate "Changes of GTK"
    Turn 1
    Sizes
    Colors "The theme of the start"
    Paints = 0
    PutSetting "gtk-application-prefer-dark-theme", 20, 1
    Turn 0.7
    Colors "the dark one"
    Say "Paint came " & IIf(Paints > 0, "again", "not")
    PutSetting "gtk-application-prefer-dark-theme", 20, 0
    Turn 0.7
    Colors "the light one"

    h = GChange.ScaleHeight
    n0: Loops = True
    Grow 60, 40
    Turn 1.5
    Say "A loop in Resize, which the user caused: the form " & IIf(LoopFrames > 5, "draws", "stands still") & ", it is " & GChange.ScaleHeight - h & " twips higher, the button " & _
        IIf(GChange.Command1.Top = GChange.ScaleHeight - 800, "is", "is not") & " where Resize put it"
    k = Frames(): GChange.Label1.Caption = "after it": Turn 0.3
    Say "and after it the form " & IIf(Frames() > k, "draws", "stands still")

    Ticks = 0
    GChange.Timer1.Enabled = True
    Turn 0.1
    i = Ticks: mNotes = ""
    GNext.Show
    Say "Show of a GtkForm: timers ran " & IIf(Ticks > i, "meanwhile", "not") & "; events in it:" & mNotes
    mNotes = "": Turn 0.5
    Say "and after it:" & mNotes
    Unload GNext: Turn 0.3
    i = Ticks: mNotes = ""
    FBeside.Show
    Say "Show of a Form: timers ran " & IIf(Ticks > i, "meanwhile", "not") & "; events in it:" & mNotes
    mNotes = "": Turn 0.5
    Say "and after it:" & mNotes
    Unload FBeside
    GChange.Timer1.Enabled = False

    GChange.SetFocus: Turn 0.3
    GChange.Text2.SetFocus: Turn 0.2
    SendKeys "12345678", True: Turn 0.3
    Say "12345678 typed with MaxLength 5: " & GChange.Text2.Text
    GChange.Text2.Text = "": SendKeys "ab{ENTER}cdef", True: Turn 0.3
    Say "ab, Enter, cdef: " & Replace(GChange.Text2.Text, vbCrLf, "|")
    GChange.Text2.SelStart = 1: GChange.Text2.SelLength = 1
    SendKeys "xyz", True: Turn 0.3
    Say "xyz over the b: " & Replace(GChange.Text2.Text, vbCrLf, "|")
    GChange.Text2.Text = "abcdefgh"
    Say "set by code: " & GChange.Text2.Text
    Unload GChange
End Sub
