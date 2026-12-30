Attribute VB_Name = "Main1"
' Every control with today's look (Styles.ube) and with the classic one (Classic.ube): pictures (README.md).
' The argument is how many seconds the form stays; with "dark" after it (Styles only) everything is given the dark look.
Option Explicit
#If Linux Then
Private Declare PtrSafe Function usleep Lib "libc.so.6" (ByVal Micro As Long) As Long
#Else
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Ms As Long)
#End If
Private Declare PtrSafe Function SetWindowTheme Lib "uxtheme" (ByVal hWnd As LongPtr, ByVal App As LongPtr, ByVal Ids As LongPtr) As Long

Sub Main()
    Dim t As Single
    Load Look
    If InStr(Command$, "dark") > 0 Then GoDark
    Look.Show
    t = Timer
    Do While Timer < t + Val(Command$) And Forms.Count > 0
        DoEvents
#If Linux Then
        usleep 10000
#Else
        Sleep 10
#End If
    Loop
    If Forms.Count > 0 Then Unload Look
End Sub

Private Sub GoDark()
    Dim c As Control, s As String
    s = "DarkMode_Explorer"
    SetWindowTheme Look.hWnd, StrPtr(s), 0
    Look.BackColor = &H372E2A: Look.ForeColor = &HF0E6E0
    On Error Resume Next                    ' (some controls have no window, others no such color)
    For Each c In Look.Controls
        c.BackColor = &H372E2A
        c.ForeColor = &HF0E6E0
        s = "DarkMode_Explorer"
        If TypeOf c Is ComboBox Or TypeOf c Is DriveListBox Then s = "DarkMode_CFD"      ' (on Windows; Linux takes either)
        SetWindowTheme c.hWnd, StrPtr(s), 0
    Next
End Sub
