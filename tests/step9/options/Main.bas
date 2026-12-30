Attribute VB_Name = "Main1"
' Several OptionButtons of one group with Value = True in the .frm: which one is on, and which Click events come when (README.md).
Option Explicit
#If Win32 Then
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#If Win64 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal How As Long) As Long
#Else
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal After As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal How As Long) As Long
#End If
#End If
Private mFile As Integer

Public Sub Say(ByVal S As String)
    Print #mFile, S
End Sub

Private Function Group(ByVal First As String) As String
    Dim c As Object, n As String
    For Each c In FA.Controls
        If TypeOf c Is OptionButton Then
            If Left$(c.Name, 1) = First Then
                n = c.Name
                If n = "R" Then n = n & c.Index
                If c.Value Then Group = Group & " " & n
#If Win32 Then
                If n <> "Q2" Then If (SendMessage(c.hWnd, &HF0, 0, 0) <> 0) <> c.Value Then Group = Group & " (" & n & " looks otherwise)"
#End If
            End If
        End If
    Next
    If Group = "" Then Group = " none"
End Function

Public Sub Clicked(ByVal Name As String)
    Say Name & "_Click, on:" & Group(Left$(Name, 1))
End Sub

Public Sub Tell(ByVal What As String)
    Say What & ": A" & Group("A") & " | P" & Group("P") & " | Q" & Group("Q") & " | R" & Group("R") & " | S" & Group("S") & " | U" & Group("U")
End Sub

Private Sub Rest(ByVal Seconds As Single)
    Dim t As Single
    t = Timer
    Do While Timer < t + Seconds: DoEvents: Loop
End Sub

Sub Main()
    mFile = FreeFile
    Open App.Path & "\results.txt" For Output As #mFile
    Say "-- Load"
    Load FA
    Tell "loaded"
    Say "-- Show"
    FA.Show
    Rest 0.5
    Tell "shown"
    If Trim$(Command$) = "show" Then
#If Win32 Then
        SetWindowPos FA.hWnd, -1, 0, 0, 0, 0, 19                  ' in front, not active
#End If
        Rest 6
    End If
    Say "-- Load R(3), like R(0)"
    Load FA.R(3)
    Tell "R(3)"
    FA.R(0).Value = True
    Tell "R(0) = True"
    Load FA.R(4)
    Tell "R(4)"
    Say "-- A1 = True, A1 = True, A1 = False"
    FA.A1.Value = True
    FA.A1.Value = True
    Tell "A1"
    FA.A1.Value = False
    Tell "A1 off"
    Say "-- P2 moves to F3"
    Set FA.P2.Container = FA.F3
    Tell "P2 there"
    FA.S2.Value = True
    Say "P2 " & FA.P2.Value & " S1 " & FA.S1.Value & " S2 " & FA.S2.Value
    Unload FA
    Say "-- again"
    FA.Show
    Rest 0.3
    Tell "shown"
    Unload FA
    Say "end"
    Close #mFile
End Sub
