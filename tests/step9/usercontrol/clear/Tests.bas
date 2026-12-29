Attribute VB_Name = "Tests"
' UserControls with BackStyle 0: what shows through them, and what the mouse hits (README.md). It moves the mouse.
Option Explicit

Private mSaid As String

#If Linux = 0 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal Flags As Long) As Long
#End If

Public Sub Say(ByVal Text As String)
    mSaid = mSaid & Text & ";"
End Sub

Private Sub Hit(ByVal X As Long, ByVal Y As Long, ByVal Wanted As String)
    Dim edge As Double, t As Double
    mSaid = ""
    edge = (Form1.Width / Screen.TwipsPerPixelX - Form1.ScaleWidth) / 2
    ClickAt 1, Form1.Left / Screen.TwipsPerPixelX + edge + X, (Form1.Top + Form1.Height) / Screen.TwipsPerPixelY - edge - Form1.ScaleHeight + Y
    Rest 0.15
    Console.WriteLine IIf(mSaid = Wanted & ";", "ok    ", "WRONG ") & X & "," & Y & ": " & mSaid & IIf(mSaid = Wanted & ";", "", " (wanted " & Wanted & ")")
End Sub

Public Sub Rest(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds
        DoEvents
    Loop
End Sub

Sub Main()
    Console.Show
    Form1.Show
#If Linux = 0 Then
    SetWindowPos Form1.hWnd, -1, 0, 0, 0, 0, 3          ' (above the windows of other programs)
#End If
    Rest 1
    Console.WriteLine "Ink1's hWnd is 0: " & (Form1.Ink1.Handle = 0)
    Hit 50, 60, "round"
    Hit 24, 24, "form"
    Hit 70, 90, "form"
    Hit 30, 50, "round"
    Hit 31, 45, "label"
    Hit 100, 70, "round"
    Hit 140, 31, "ink 1"
    Hit 140, 80, "picture"
    Hit 225, 150, "picture"
    Hit 226, 25, "asks"
    Hit 270, 30, "ink 2"
    Hit 270, 50, "asks"
    Hit 312, 25, "form"
    Hit 370, 102, "holder"
    Hit 440, 40, "form"
    Hit 420, 75, "form"
    Hit 178, 52, "ink 1"
    Hit 215, 48, "label"
    Rest 1.5
    Form1.Round1.Move 40, 130
    Form1.Ink1.Turn
    Form1.Ink1.Turn
    Form1.Ink2.Move 350, 150
    Form1.Label1.Caption = "changed changed changed"
    Form1.Holder1.Width = 130
    Rest 2.5
    Form1.BackColor = &HFFFFC0
    Form1.Picture1.BackColor = vbGreen
    Rest 2.5
    Unload Form1
End Sub
