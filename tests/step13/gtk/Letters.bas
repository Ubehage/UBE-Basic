Attribute VB_Name = "Letters"
' Alt with an underlined letter, as in VB6: the control gets the focus when Validate agrees, and a button is clicked. Letters.exe writes letters.txt
' (expected-letters.txt).
Option Explicit

Public Sub Say(ByVal Text As String)
    Dim n As Integer
    n = FreeFile
    Open "letters.txt" For Append As #n
    Print #n, Text
    Close #n
End Sub

Private Sub Turn(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: DoEvents: Loop
End Sub

Private Sub Types(ByVal Keys As String, ByVal Back As Boolean)
    Say "-- " & Keys
    SendKeys Keys, True: Turn 0.4
    Say "the focus: " & GLetters.ActiveControl.Name
    If Back Then GLetters.Text1.SetFocus: Turn 0.1
End Sub

Sub Main()
    Dim n As Integer
    n = FreeFile
    Open "letters.txt" For Output As #n
    Close #n
    GLetters.Show
    Turn 0.3
    AppActivate "Underlined letters": Turn 0.3
    Types "%p", True
    Types "%c", True
    Types "%o", True
    Types "%o", True
    Types "%l", True
    Types "%f", True
    Types "%s", False
    Types "%s", False
    GLetters.Text1.SetFocus: Turn 0.1
    GLetters.Refuses = True
    Types "%p", True
    GLetters.Refuses = False
    GLetters.Command1.Enabled = False
    Types "%p", False
    Say "text: [" & GLetters.Text1.Text & "]"
    Say "-- the end"
    If Command$ = "show" Then Turn 20
    Unload GLetters
End Sub
