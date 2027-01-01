Attribute VB_Name = "Loops"
' Two sets of forms in one loop: a program that has nothing to do takes no processor time, and fast keys, MsgBox and modal forms of one set are right while
' the other set works all the time. Loops.exe writes loops.txt (expected-loops.txt).
Option Explicit
#If Win32 Then
Private Declare Function GetProcessTimes Lib "kernel32" (ByVal h As LongPtr, ByVal a As LongPtr, ByVal b As LongPtr, ByVal k As LongPtr, ByVal u As LongPtr) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
#Else
Private Declare Function clock Lib "libc.so.6" () As LongPtr
#End If
Private Const ALL As String = "aBcDeFgHiJkLmNoPqRsTuVwXyZ"
Private mStep As Long, mFrom As Double, mWrong As Long, mFirst As String, mBoxes As String

Public Sub Say(ByVal S As String)
    Dim n As Integer
    n = FreeFile
    Open "loops.txt" For Append As #n
    Print #n, S
    Close #n
End Sub

' Milliseconds of the processor that the program has taken.
Public Function Cpu() As Double
#If Win32 Then
    Dim a As LongLong, b As LongLong, k As LongLong, u As LongLong
    GetProcessTimes GetCurrentProcess(), VarPtr(a), VarPtr(b), VarPtr(k), VarPtr(u)
    Cpu = (k + u) / 10000
#Else
    Cpu = clock() / 1000
#End If
End Function

' (A caret that blinks has frames to be drawn: 3 to 5 of 100 in a virtual machine. A loop that asks again and again takes 100.)
Public Sub Rest(ByVal What As String, ByVal Took As Double, ByVal Of As Double)
    Say What & ": " & IIf(Took < Of * 0.1, "the processor rests", "WRONG, it took " & Format$(Took, "0") & " ms of " & Of)
End Sub

Sub Main()
    If Dir$("loops.txt") <> "" Then Kill "loops.txt"
    LGtk.Show
    LOwn.Show
    If Command$ = "show" Then LOwn.Steps.Enabled = False: LOwn.Works.Enabled = True: LGtk.Works.Enabled = True
End Sub

Private Sub Pause(ByVal S As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + S: DoEvents: Loop
End Sub

' What was typed since the last step.
Private Sub Look(ByVal Box As Object)
    If Box.Text <> ALL Then mWrong = mWrong + 1: mFirst = mFirst & " " & Box.Text
    Box.Text = ""
End Sub

Private Sub Sum(ByVal What As String, ByVal Times As Long)
    Say What & ": " & IIf(mWrong = 0, "all " & Times & " texts right", "WRONG, " & mWrong & " of " & Times & " texts:" & mFirst)
    mWrong = 0: mFirst = ""
End Sub

' Each comes from a timer of LOwn: the program's loop runs between them.
Public Sub NextStep()
    Dim i As Long
    mStep = mStep + 1
    Select Case mStep
    Case 1
        LOwn.SetFocus: LOwn.Text1.SetFocus
    Case 2
        mFrom = Cpu()
    Case 5
        Rest "both forms are shown", Cpu() - mFrom, 3600
        LGtk.Works.Enabled = True
        SendKeys ALL, False
    Case 6 To 10
        Look LOwn.Text1
        SendKeys ALL, False
    Case 11
        Look LOwn.Text1
        Sum "fast keys, the form of GTK works", 6
        For i = 1 To 6
            SendKeys ALL, False
            Pause 0.6
            Look LOwn.Text1
        Next
        Sum "the same in a loop with DoEvents", 6
        LOwn.Works.Enabled = True
    Case 12 To 15
        LGtk.Later.Enabled = True
        mBoxes = mBoxes & " " & MsgBox("Question " & mStep - 11, vbYesNo, "Loops")
    Case 16
        Say "MsgBox, Tab and Enter:" & mBoxes
        mBoxes = ""
        For i = 1 To 2
            LGtk.Later.Enabled = True
            mBoxes = mBoxes & " " & MsgBox("Question in a loop " & i, vbYesNo, "Loops")
            Pause 0.3
        Next
        Say "and again:" & mBoxes
        LGtk.Works.Enabled = False
        LGtk.SetFocus: LGtk.Text1.SetFocus
    Case 17
        SendKeys ALL, False
    Case 18 To 22
        Look LGtk.Text1
        SendKeys ALL, False
    Case 23
        Look LGtk.Text1
        Sum "fast keys in the form of GTK, the other one works", 6
        LOwn.Works.Enabled = False
        LOwn.Steps.Enabled = False
        LGtk.Hide
        LGtk.EndsSoon
        LGtk.Show vbModal
        Say "the end"
        Unload LOwn
    End Select
End Sub
