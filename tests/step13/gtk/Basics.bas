Attribute VB_Name = "Basics"
' The first group of GTK's controls. Basics.exe writes what happens to basics.txt (expected.txt); with "show" it stays open for a picture.
Option Explicit

#If Win32 Then
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
#End If

Private mFile As Integer

Public Sub Tell(ByVal Text As String)
    If mFile <> 0 Then Print #mFile, Text
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Pause 0.3
End Sub

' (The keys would go to another program.)
Private Function IsFront() As Boolean
    Dim i As Long
    For i = 1 To 4
#If Win32 Then
        If GetForegroundWindow() = GMain.hWnd Then IsFront = True: Exit Function
#Else
        If GMain.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Controls of GTK"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Sub Main()
    If Command$ = "show" Or Command$ = "mix" Then
        GMain.Check1.Value = 1
        GMain.Show
        GMain.Text2.Text = "First line" & vbCrLf & "Second line, which is long enough to be broken" & vbCrLf & ChrW$(&H3B1) & ChrW$(&H20AC)
        If Command$ = "mix" Then FOwn.Show
        Exit Sub
    End If
    mFile = FreeFile
    Open "basics.txt" For Output As #mFile
    If Command$ = "missing" Then Missing: Close #mFile: Exit Sub
    Rest
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub

' Without GTK: error 53 that can be caught.
Private Sub Missing()
    On Error Resume Next
    GMain.Show
    Try "Show"
End Sub

Private Sub Rest()
    Dim c As Object, b As GtkCommandButton, f As Object, x As Long
    Tell "Main"
    GMain.Show
    Pause 0.7
    If Not IsFront() Then Tell "The form is not the active window: no keys are sent": Unload GMain: Exit Sub
    Tell "Forms " & Forms.Count & " " & Forms(0).Name & " " & GMain.ActiveControl.Name
    Tell "-- places"
    Tell GMain.Command1.Left & " " & GMain.Command1.Top & " " & GMain.Command1.Width & " " & GMain.Command1.Height
    Tell GMain.ScaleWidth & " " & GMain.ScaleHeight & " " & (GMain.Width >= 6600) & " " & (GMain.Height > 4800)
    GMain.Move 2250, 2400
    Pause 0.8
    Tell "Moved " & GMain.Left & " " & GMain.Top
    GMain.Width = GMain.Width + 300
    Pause 0.4
    Tell "Wider " & GMain.ScaleWidth
    Tell "-- keys"
    Keys "x"
    Keys "ab"
    Keys "{F1}"
    GMain.KeyPreview = True
    Keys "{END}"
    GMain.KeyPreview = False
    Tell GMain.Text1.SelStart & " " & GMain.Text1.SelLength
    Keys "+{HOME}"
    Tell GMain.Text1.SelStart & " " & GMain.Text1.SelLength & " " & GMain.Text1.SelText
    Keys "z"
    GMain.Text1.SelStart = 0
    GMain.Text1.SelLength = 9
    GMain.Text1.SelText = "no"
    Tell "-- Validate keeps the focus"
    Keys "{TAB}"
    Tell GMain.ActiveControl.Name
    GMain.Text1.Text = "yes"
    Tell "-- Tab, Enter and Esc"
    Keys "{TAB}"
    Tell GMain.ActiveControl.Name
    Keys "{TAB}"
    Keys "{ENTER}"
    Keys "{ESC}"
    Keys "{TAB}{TAB}"
    Tell GMain.ActiveControl.Name
    Keys " "
    Keys "{TAB} "
    Keys "{TAB}"
    Tell GMain.ActiveControl.Name & " " & GMain.ActiveControl.Index
    Keys "%s"
    Keys "%n"
    Tell GMain.ActiveControl.Name
    Tell "-- values by code"
    GMain.Check1.Value = 2
    GMain.Option1(1).Value = True
    GMain.Command1.Value = True
    GMain.Text2.Text = "One" & vbCrLf & "Two"
    GMain.Text2.SelStart = 5
    GMain.Text2.SelLength = 3
    Tell GMain.Text2.SelText & " " & GMain.Text2.SelStart
    GMain.Command2.Enabled = False
    GMain.Command2.Visible = False
    Tell "-- control arrays and Controls.Add"
    Load GMain.Option1(2)
    GMain.Option1(2).Caption = "&Huge"
    GMain.Option1(2).Top = 1200
    GMain.Option1(2).Visible = True
    GMain.Option1(2).Value = True
    Tell GMain.Option1.Count & " " & GMain.Option1.UBound & " " & GMain.Option1(2).Container.Name
    Set b = GMain.Controls.Add("VB.GtkCommandButton", "Extra")
    b.Move 240, 3240, 1455, 420
    b.Caption = "Added"
    b.Visible = True
    x = 0
    For Each c In GMain.Controls
        x = x + 1
    Next
    Tell x & " " & GMain.Controls("Extra").Caption & " " & TypeName(GMain.Controls("Option1"))
    Pause 0.3
    On Error Resume Next
    Unload GMain.Option1(0)
    Try "Unload"
    Load GMain.Option1(2)
    Try "Load"
    x = GMain.Option1(7).Value
    Try "Item"
    GMain.Text1.Move -1, 0, -5
    Try "Move"
    GMain.Command2.SetFocus
    Try "SetFocus"
    Set f = New Collection
    Dim own As Form
    Set own = GMain
    Try "As Form"
    On Error GoTo 0
    Unload GMain.Option1(2)
    GMain.Controls.Remove "Extra"
    Tell GMain.Option1.Count & " " & GMain.Controls.Count
    Tell "-- timer"
    GMain.Timer1.Enabled = True
    Pause 0.6
    GMain.Timer1.Enabled = False
    x = GMain.Ticks                         ' at most 12, but the clock of a virtual machine may run slow
    Tell IIf(x >= 5 And x <= 22, "right", "ticks " & x)
    Pause 0.2
    Tell GMain.Ticks = x
    Tell "-- modal"
    GMain.Refuses = True
    Unload GMain
    Tell "Forms " & Forms.Count
    GMain.Timer1.Enabled = True
    GMain.Tag = "asked"
    Later
    GAsk.Show vbModal
    Pause 0.4
    Tell "after it " & (GMain.Ticks > x + 2) & " " & Forms.Count
    GMain.Timer1.Enabled = False
    GMain.Refuses = False
    GMain.Hide
    Tell "Visible " & GMain.Visible
    Unload GMain
    Tell "Forms " & Forms.Count
    Tell GMain.Text1.Text & " " & GMain.Tag & "."
    Unload GMain
End Sub

' Types Enter into the modal form in a moment.
Private Sub Later()
    CallNew Typist
End Sub

Private Sub Typist()
    Dim t As Double
    t = Timer
    Do While Timer < t + 0.7: Loop
    SendKeys "{ENTER}", True
End Sub
