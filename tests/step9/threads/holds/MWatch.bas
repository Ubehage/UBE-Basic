Attribute VB_Name = "MWatch"
' What the cases need: notes, checks, and a watch that ends the program when it hangs.
Option Explicit
#If Linux Then
Private Declare Function usleep Lib "libc.so.6" (ByVal Us As Long) As Long
#Else
Private Declare Sub SleepW Lib "kernel32" Alias "Sleep" (ByVal Ms As Long)
#End If
Private mPen As New Mutex, mGood As Long, mBad As Long, mOver As Long

Public Sub WatchBegins(ByVal Name As String, ByVal Seconds As Long)
    Open "Holds.txt" For Append As #1
    Note "== " & Name
    CallNew Watch(Seconds)
End Sub

Public Sub WatchOver()
    AtomicExchange mOver, 1
    Note "good " & mGood & ", wrong " & mBad
End Sub

Private Sub Watch(ByVal Seconds As Long)
    Dim i As Long
    For i = 1 To Seconds * 20
        Nap 50
        If AtomicAdd(mOver, 0) = 1 Then Exit Sub
    Next
    Note "HANGS, wrong " & mBad + 1
    App.ExitCode = 3
    End
End Sub

Public Sub Note(ByVal Text As String)
    SyncLock mPen
        Print #1, Text
        Flush #1
    End SyncLock
End Sub

Public Sub Check(ByVal Good As Boolean, ByVal What As String)
    If Good Then AtomicAdd mGood, 1: Exit Sub
    If AtomicAdd(mBad, 1) < 10 Then Note "WRONG: " & What
End Sub

Public Sub CheckIs(ByVal Got As Variant, ByVal Want As Variant, ByVal What As String)
    Check Got = Want, What & ": " & Got & ", and not " & Want
End Sub

' (the system's pause: no thread does anything for others in it)
Public Sub Nap(ByVal Milliseconds As Long)
    If Milliseconds <= 0 Then Exit Sub
    #If Linux Then
        usleep Milliseconds * 1000
    #Else
        SleepW Milliseconds
    #End If
End Sub

Public Sub Burn(ByVal Milliseconds As Long)
    Dim last As Double
    last = Timer
    Do Until Timer - last > Milliseconds / 1000: Loop
End Sub
