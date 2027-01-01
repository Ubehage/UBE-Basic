Attribute VB_Name = "Inputs"
' What an input method gives (Chinese, Japanese, dead keys): characters without a key for each, and keys that are the method's own while it puts one together. The program
' takes the part of the method: it tells GTK's input context of the text the same things. Inputs writes inputs.txt (expected-inputs.txt); "real" (Linux, with
' GTK_IM_MODULE=gtk-im-context-simple) types Ctrl+Shift+U 4e2d as the user does; "show" stays open.
Option Explicit
Public Sees As Boolean

Private Sub Turn(ByVal S As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + S: DoEvents: Loop
End Sub

Public Sub Say(ByVal S As String)
    Open "inputs.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

Public Function Codes(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        Codes = Codes & IIf(i > 1, " ", "") & AscW(Mid$(Text, i, 1))
    Next
End Function

' Text in UTF-8, as bytes in hexadecimal.
Private Sub Gives(ByVal Hexes As String)
    Dim b(0 To 31) As Byte, i As Long
    For i = 1 To Len(Hexes) Step 2: b(i \ 2) = Val("&H" & Mid$(Hexes, i, 2)): Next
    AskGtk "signal", "commit", VarPtr(b(0)): Turn 0.05
End Sub

Private Sub Begins(ByVal Yes As Boolean)
    AskGtk "signal", IIf(Yes, "preedit-start", "preedit-end")
End Sub

Private Sub Each(ByVal c As Object)
    Say "-- " & c.Name
    c.SetFocus: Turn 0.3
    Gives "E4B8ADE69687"                                    ' two Chinese characters
    Gives "F09F9880"                                        ' one that is two units of a String
    Gives "617862"                                          ' axb: the program takes the x out
    c.SelStart = 1: c.SelLength = 3
    Gives "71"                                              ' q in place of three: the program makes another character of it
    c.SelStart = 0: c.SelLength = 2
    Clipboard.Clear: Clipboard.SetText "pp": Turn 0.3
    SendKeys "^v", True: Turn 0.5
    Say "then " & Codes(c.Text) & ", at " & c.SelStart
End Sub

Sub Main()
    If Command$ = "show" Then GInput.Show: Exit Sub
    If Dir$("inputs.txt") <> "" Then Kill "inputs.txt"
    GInput.Show
    AppActivate "Input methods and GTK"
    Turn 1
    If Command$ = "real" Then
        SendKeys "^+u", True: Turn 0.3: SendKeys "4e2d", True: Turn 0.5: SendKeys "{ENTER}", True: Turn 0.5
        SendKeys "a", True: Turn 0.5
        Unload GInput
        Exit Sub
    End If
    Each GInput.Text1
    Each GInput.Text2
    Each GInput.Combo1
    Say "-- the form sees them first"
    Sees = True
    GInput.Text1.Text = ""
    GInput.Text1.SetFocus: Turn 0.3
    Gives "E4B8AD"
    Sees = False
    Say "-- Enter belongs to the input method"
    Begins True
    SendKeys "{ENTER}", True: Turn 0.5
    Begins False
    SendKeys "{ENTER}", True: Turn 0.5
    Say "-- a locked one has no input method, but its keys come"
    GInput.Text1.Locked = True: Turn 0.2
    Say CStr(AskGtk("context") = 0)
    SendKeys "a", True: Turn 0.3
    GInput.Text1.Locked = False: Turn 0.2
    SendKeys "b", True: Turn 0.3
    Unload GInput
End Sub
