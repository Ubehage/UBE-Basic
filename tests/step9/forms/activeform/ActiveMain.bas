Attribute VB_Name = "ActiveMain"
' What Screen.ActiveForm and ActiveControl say right after each way to change the active form, before DoEvents and after it, and when the events come.
Option Explicit
#If Win64 Then
#If Linux Then
#Else
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function SetFocusTo Lib "user32" Alias "SetFocus" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function SetActiveWindow Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
#End If
#Else
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetFocusTo Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function SetActiveWindow Lib "user32" (ByVal hWnd As Long) As Long
#End If
Private mHeard As String

Public Sub Heard(ByVal What As String)
    mHeard = mHeard & " [" & What & ": " & Now1() & "]"
End Sub

' "A.One": the active form and control.
Private Function Now1() As String
    If Screen.ActiveForm Is Nothing Then Now1 = "-" Else Now1 = Right$(Screen.ActiveForm.Caption, 1)
    If Screen.ActiveControl Is Nothing Then Now1 = Now1 & ".-" Else Now1 = Now1 & "." & Screen.ActiveControl.Name
End Function

Private Sub Tell(ByVal Step1 As String)
    Dim s As String, i As Long
    s = Step1 & " | at once " & Now1() & mHeard
    mHeard = ""
    For i = 1 To 5: DoEvents: Next
    Print #1, s & " | then " & Now1() & mHeard
    mHeard = ""
End Sub

Private Sub Rest()
    Dim t As Single
    t = Timer
    Do While Timer < t + 0.4: DoEvents: Loop
    mHeard = ""
End Sub

Sub Main()
    Dim i As Long
    Open "ActiveUse.txt" For Output As #1
    Load FormA: Load FormB
    FormA.Move 600, 600: FormB.Move 5000, 600
    Tell "loaded"
    FormA.Show: Tell "A.Show"
    Rest
    AppActivate "Active form A": Rest
    FormB.Show: Tell "B.Show"
    Rest
    For i = 1 To 2
        AppActivate "Active form A": Tell "AppActivate A": Rest
        AppActivate "Active form B": Tell "AppActivate B": Rest
    Next
    FormA.SetFocus: Tell "A.SetFocus": Rest
    FormB.Two.SetFocus: Tell "B.Two.SetFocus": Rest
    FormB.One.SetFocus: Tell "B.One.SetFocus": Rest
    FormA.ZOrder: Tell "A.ZOrder": Rest
    AppActivate "Active form B": Rest
    FormA.Show: Tell "A.Show again": Rest
#If Linux Then
#Else
    i = SetForegroundWindow(FormB.hWnd): Tell "SetForegroundWindow B": Rest
    If SetActiveWindow(FormA.hWnd) = 0 Then Print #1, "SetActiveWindow 0"
    Tell "SetActiveWindow A": Rest
    If SetFocusTo(FormB.Two.hWnd) = 0 Then Print #1, "SetFocus 0"
    Tell "SetFocus B.Two": Rest
#End If
    AppActivate "Active form A": AppActivate "Active form B": Tell "A and B": Rest
    FormB.ZOrder 1: Tell "B.ZOrder 1, active": Rest
    AppActivate "Active form B": Rest
    FormA.ZOrder 1: Tell "A.ZOrder 1, not active": Rest
    AppActivate "Active form B": Rest
    FormB.Hide: Tell "B.Hide": Rest
    FormB.ZOrder: Tell "B.ZOrder, hidden": Rest
    AppActivate "Active form A": Rest
    FormB.Show: Tell "B.Show again": Rest
    Unload FormB: Tell "Unload B": Rest
    FormM.Move 600, 2600: FormM.Show: Tell "M.Show, empty": Rest
    FormC.Show: Tell "C.Show": Rest
    FormD.Show: Tell "D.Show": Rest
    FormC.SetFocus: Tell "C.SetFocus": Rest
    FormD.ZOrder: Tell "D.ZOrder": Rest
    FormM.Find.SetFocus: Tell "M.Find.SetFocus": Rest
    AppActivate "Active form A": Tell "AppActivate A": Rest
    AppActivate "Active form M": Tell "AppActivate M": Rest
    AppActivate "Active form A": Rest
    FormC.SetFocus: Tell "A to C.SetFocus": Rest
    Unload FormC: Tell "Unload C": Rest
    Unload FormD: Tell "Unload D": Rest
    Unload FormM: Tell "Unload M": Rest
    Unload FormA: Tell "Unload A"
    Print #1, "done"
    Close #1
End Sub
